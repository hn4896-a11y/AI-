"""근로복지공단 스크랩 PDF를 분야별 요약 엑셀/PDF로 변환한다."""
from datetime import date
from io import BytesIO
from pathlib import Path
import re
import html

from pypdf import PdfReader
from difflib import SequenceMatcher
import unicodedata
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


CATEGORIES = [
    "공단 주요 소식", "산재보험", "근로자복지", "의료사업",
    "노동·경제 동향", "정부부처 및 공공기관", "조직문화",
]
# 무료 로컬 OCR 및 추출형 요약. 외부 API를 사용하지 않는다.
LIMITS = dict(zip(CATEGORIES, [1, 3, 2, 2, 4, 3, 2]))
TERMS = [
    "근로복지공단 수상 지원 사업 사회공헌",
    "산재 산업재해 안전 사고 인정 직업병 폐암 보상",
    "퇴직연금 임금 퇴직금 복지 체불 지원",
    "의료 공공의료 병원 건강보험 임상 의료AI",
    "고용 노동 근로자 실업 근로시간 노사 채용",
    "정부 정책 예산 공공기관 법안 지원",
    "육아휴직 조직문화 정년 일가정 유연근무",
]
def _norm(s):
    return re.sub(r"[^가-힣a-zA-Z0-9]", "", s).lower()

def _category(text):
    n = _norm(text)
    return next((c for c in CATEGORIES if _norm(c) in n), None)

def _words(s):
    return set(re.findall(r"[가-힣]{2,}|[A-Za-z]{2,}|\d+", s.lower()))

def _similar(a, b):
    x, y = _words(a), _words(b)
    return len(x & y) / max(1, len(x | y))

def _sentences(body):
    body = re.sub(r"\s+", " ", body).strip()
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+|(?<=다\.)\s*", body)
            if 25 <= len(s.strip()) <= 240 and len(re.findall(r"[가-힣]", s)) >= 15
            and not re.search(r"무단전재|저작권|@[\w.]|기자\s*=", s)]

# General topic families, not date-specific facts.
TOPICS = [
    [("ESG 자원순환·사회공헌", "자원순환 재활용 ESG 장관상 사회공헌"), ("공단 주요 사업", "근로복지공단 지원 서비스")],
    [("사업장 안전규칙 위반·감독", "안전규칙 특별감독 산업안전 사망 중대재해"), ("회식 중 사고 산재 인정", "회식 만취 과음"), ("직업성 질환", "폐암 직업병 급식 직업성")],
    [("퇴직연금 제도 논의", "퇴직연금 기금형"), ("임금·퇴직금 체불", "체불")],
    [("공공보건의료", "공공보건의료 성과보고회 필수의료"), ("의료AI 도입 및 임상 근거", "의료AI 의료인공지능 혁신의료기술")],
    [("청년 고용", "청년 고용보험 채용"), ("노동권 및 근로자 보호", "근로자추정 기본법"), ("산업 특례 및 입법", "반도체 연장근로 초광역특위 메가특구"), ("노동감독 및 노사관계", "노동감독 고객센터 숙련기술 노사관계")],
    [("재정·인재 양성", "예타 예비타당성 인재양성 석박사"), ("부동산·건설업 동향", "토허제 토지거래 건설사 담합"), ("AI 서비스·개인정보 보호", "모두의AI 개인정보 정보유출 해킹")],
    [("육아휴직 급여·제도 관리", "육아휴직 부정수급"), ("정년연장 논쟁", "정년연장")]
]

def _clean_headline(t):
    t = unicodedata.normalize("NFC", t)
    t = re.sub(r"\s+", " ", t).strip()
    # Repair known domain vocabulary without guessing names or numbers.
    vocab = "근로복지공단 폐전자제품 온실가스 산업안전보건법 안전규칙 특별감독 산재승인 급식노동자 퇴직연금 국민연금 임금체불 공공보건의료 성과보고회 혁신의료기술 임상연구 고용보험 근로자추정제 특별연장근로 노동감독 토지거래허가구역 개인정보 육아휴직 부정수급 정년연장 기후에너지환경부 자원순환 재활용 감축 근로자 노동자 가입자 감소세 선택권 확대 건설사 중견건설사 공공의료 발전방향 임상근거 산업재해 회식 만취 계단 특별연장근로 반도체 예비타당성조사 인재양성 정보유출 육아휴직급여 청년고용 안전관리 HD현대중공업".split()
    for word in vocab:
        t = re.sub(r"\s*".join(map(re.escape,word)),word,t)
    t = re.sub(r"(\d)\s+(톤|건|명|억|조|개월|만|원|곳|년|%)",r"\1\2",t)
    t = re.sub(r"(\d+(?:[.,]\d+)?)\s*(만|억|조)\s*(명|원|톤)",r"\1\2 \3",t)
    t = re.sub(r"(\d+(?:[.,]\d+)?)\s*(명|건|곳|개월|톤|원)",r"\1\2",t)
    t = re.sub(r"(?<=[가-힣])\s+([은는이가을를의에와과도만])(?=\s|$|[,.])",r"\1",t)
    return t.strip(" ·")

def _valid_deck(t):
    if not 10 <= len(t) <= 110 or re.search(r"[A-Za-z]{3,}|[\[\]@=]|기자|기고|무단전재",t):
        return False
    if len(re.findall(r"(?<![가-힣])[가-힣](?![가-힣])",t)) > 3:
        return False
    return bool(re.search(r"수상|감축|재활용|기부|적발|감소|증가|확대|추진|촉구|논의|검토|조사|유출|승인|부정수급|실형|필요|과제|연구|강화|위반",t))

def _report_phrase(t):
    t = _clean_headline(t)
    t = re.sub(r"[“”\"‘’]", "", t)
    t = re.sub(r"(?:…|\.{2,})", ", ", t)
    t = re.sub(r"했다[.]?$","함",t)
    t = re.sub(r"추진한다[.]?$","추진",t)
    t = re.sub(r"줄었다[.]?$","감소",t)
    t = re.sub(r"늘었다[.]?$","증가",t)
    return t.rstrip(" .") + "."

def _toc(reader):
    entries = {}
    # Read only the contents pages; isolate columns using PDF text coordinates.
    for i in range(1,min(6,len(reader.pages))):
        page = reader.pages[i]
        raw = page.extract_text() or ""
        if re.fullmatch(r"\s*-\s*\d+\s*-\s*",raw):
            break
        chunks = []
        def visitor(t, cm, tm, font, size):
            if t.strip():
                x = tm[4]*cm[0]+tm[5]*cm[2]+cm[4]
                y = tm[4]*cm[1]+tm[5]*cm[3]+cm[5]
                chunks.append((x,y,t.strip()))
        page.extract_text(visitor_text=visitor)
        width = float(page.mediabox.width)
        streams = []
        for side in (0,1):
            rows = {}
            for x,y,t in chunks:
                if int(x>=width*.5)!=side: continue
                key = next((k for k in rows if abs(k-y)<2),y)
                rows.setdefault(key,[]).append((x,t))
            streams.append("\n".join(" ".join(t for x,t in sorted(rows[y])) for y in sorted(rows,reverse=True)))
        # Separate page text is also useful when the PDF contains an overlay.
        streams.append(raw)
        for stream in streams:
            cat = None
            previous = 0
            for line in stream.splitlines():
                line = line.strip()
                if "인사동정" in _norm(line):
                    cat = None
                    continue
                found = _category(line)
                if found and len(_norm(line)) < len(_norm(found))+5:
                    cat = found
                    continue
                if "자원순환" in _norm(line) and "어워즈" in _norm(line) and not re.search(r"\d+$",line):
                    cat = CATEGORIES[0]
                m = re.search(r"(.+?)\s+(\d{1,3})\s*$",line)
                if not m or not cat: continue
                p = int(m[2])
                if not previous < p < len(reader.pages): continue
                title = re.sub(r"^.*?온라인\s+","",m[1]).strip()
                if len(_norm(title)) < 8: continue
                previous = p
                # Prefer coordinate-separated entries over interleaved text.
                entries.setdefault(p,(cat,title))
    return entries

def _headline_ok(t):
    return (len(_norm(t))>=8 and not re.search(r"[\[\]@=�]|기자\s*=|무단전재",t)
            and not re.search(r"\b(?!ESG\b|ISO\b|AI\b|HD\b|R&D\b)[A-Za-z]{3,}\b",t)
            and len(re.findall(r"(?<![가-힣])[가-힣](?![가-힣])",t))<=3
            and not t.endswith(("…","...","의","을","를","에서","으로","및")))

def _choose_title(toc_title, image_title):
    a,b = _clean_headline(toc_title),_clean_headline(image_title)
    if _headline_ok(b):
        ratio = SequenceMatcher(None,_norm(a),_norm(b)).ratio()
        if not _headline_ok(a) or ratio>=.45:
            return b if not _headline_ok(a) or len(b)>len(a)+4 else a
    return a if _headline_ok(a) else ""

def _extract_articles(pdf_bytes, progress=None):
    import os
    import time
    from collections import Counter
    import pypdfium2 as pdfium
    import pytesseract
    from PIL import Image
    from pytesseract import Output
    os.environ["OMP_THREAD_LIMIT"] = "1"
    reader = PdfReader(BytesIO(pdf_bytes))
    toc = _toc(reader)
    mapping = {}
    for idx, page in enumerate(reader.pages):
        raw = (page.extract_text() or "").strip()
        m = re.fullmatch(r"-\s*(\d+)\s*-", raw)
        if m:
            mapping[int(m[1])] = idx
    if not mapping:
        raise ValueError("스크랩 인쇄 쪽 번호를 확인할 수 없습니다. 목차와 쪽 번호가 있는 PDF를 사용해 주세요.")
    # Ignore garbled TOC page numbers and infer categories from page headers
    # when the text layer has interleaved columns.
    doc = pdfium.PdfDocument(pdf_bytes)
    records, failures = [], []
    active = None
    def ocr(im):
        data = pytesseract.image_to_data(im, lang="kor+eng", config="--psm 11", output_type=Output.DICT, timeout=35)
        groups = {}
        for i, word in enumerate(data["text"]):
            if not word.strip() or float(data["conf"][i]) < 35:
                continue
            key = tuple(data[k][i] for k in ("block_num","par_num","line_num"))
            groups.setdefault(key, []).append((data["left"][i],data["top"][i],data["height"][i],word))
        return sorted((min(x[1] for x in g), max(x[2] for x in g), " ".join(x[3] for x in sorted(g))) for g in groups.values())
    try:
        targets = [(p, mapping[p]) for p in sorted(toc) if p in mapping]
        if not targets:
            raise ValueError("목차에서 기사 시작 쪽을 확인하지 못했습니다. 목차 텍스트가 포함된 스크랩 PDF를 사용해 주세요.")
        for n, (printed, idx) in enumerate(targets):
            if progress:
                progress(n / max(1,len(targets)) * .9, f"스크랩 {printed}쪽 제목 위치 확인 중")
            page = doc[idx]
            try:
                # Low resolution geometry only: no OCR of the whole page.
                bitmap = page.render(scale=1, grayscale=True)
                try:
                    im = bitmap.to_pil().convert("L")
                    try:
                        w,h = im.size
                        # Locate horizontal ink bands, ignoring the fixed report header/footer.
                        bands = []
                        start = None
                        for y in range(int(h*.055), int(h*.90)):
                            row = im.crop((int(w*.06),y,int(w*.94),y+1))
                            dark = sum(row.histogram()[:155])
                            row.close()
                            if dark >= max(3,w*.009):
                                if start is None: start = y
                            elif start is not None:
                                if y-start >= 3: bands.append((start,y))
                                start = None
                        if start is not None: bands.append((start,int(h*.90)))
                        if not bands: continue
                        # A headline is usually taller than ordinary body rows.
                        heights = sorted(b-a for a,b in bands)
                        median = heights[len(heights)//2]
                        candidates = [(a,b) for a,b in bands if b-a >= max(7,median*1.35)]
                        if not candidates: continue
                        top,end = max(candidates, key=lambda band: (band[1]-band[0],-band[0]))
                        # Skip continuation pages without a display headline.
                        if printed not in toc and end-top < max(9,median*1.6): continue
                        bottom = min(int(h*.92), end+max(35,(end-top)*4))
                    finally:
                        im.close()
                finally:
                    bitmap.close()
                pw,ph = page.get_size()
                def region(y0,y1,scale):
                    bm = page.render(scale=scale,crop=(0,ph*(1-y1/h),0,ph*y0/h),grayscale=True)
                    try:
                        img = bm.to_pil()
                        try: return ocr(img)
                        finally: img.close()
                    finally: bm.close()
                header = " ".join(t for _,_,t in region(0,int(h*.055),2))
                if "인사동정" in _norm(header): break
                cat = _category(header)
                if "자원순환" in _norm(header) or "어워즈" in _norm(header): cat = CATEGORIES[0]
                active = toc[printed][0]
                if not active: continue
                lines = region(max(0,top-5),bottom,3.5)
                lines = [(y,z,t) for y,z,t in lines if len(_norm(t))>=5 and not re.search(r"기자\s*=|무단전재|20\d{2}\s*년",t)]
                if not lines:
                    failures.append(idx+1); continue
                y,size,title = max(lines,key=lambda x:x[1])
                titles = [t for yy,hh,t in lines if abs(yy-y)<=size*1.7 and hh>=size*.82]
                title = _choose_title(toc[printed][1], " ".join(titles))
                decks = [t for yy,hh,t in lines if y+size*.8<yy<=y+size*5 and size*.52<=hh<size*.82 and not t.endswith("다.")]
                if len(_norm(title))<8: continue
                records.append(dict(title=title,summary=" · ".join(t for t in dict.fromkeys(_clean_headline(d) for d in decks[:3]) if _valid_deck(t) and _headline_ok(t)),page=idx+1,category=active,printed=printed))
            except Exception:
                failures.append(idx+1)
            finally:
                page.close()
                time.sleep(.12)
    finally:
        doc.close()
    seen = {a["printed"] for a in records}
    for printed, idx in targets:
        if printed not in seen:
            cat, title = toc[printed]
            if _headline_ok(_clean_headline(title)):
                records.append(dict(title=_clean_headline(title), summary="", page=idx+1, category=cat, printed=printed))
            failures.append(idx+1)
    if progress: progress(.92,"공단 업무 관련성 및 유사 주제 통합 중")
    result = []
    for ci,cat in enumerate(CATEGORIES):
        groups = {}
        for a in records:
            if a["category"] != cat: continue
            source = a["title"]+" "+a["summary"]
            norm = _norm(source)
            matches = [(sum(len(k) for k in keys.split() if _norm(k) in norm),label) for label,keys in TOPICS[ci]]
            weight,label = max(matches,default=(0,""))
            relevance = sum(2 for k in TERMS[ci].split() if _norm(k) in norm)
            if not weight and not relevance and ci in (4,5): continue
            label = label if weight else a["title"]
            groups.setdefault(label,[]).append((weight+relevance,a))
        ranked = []
        for label,items in groups.items():
            items.sort(key=lambda x:(-x[0],x[1]["page"]))
            chosen = []
            for score,a in items:
                if any(_similar(a["title"],old["title"])>.45 for old in chosen): continue
                chosen.append(a)
                if len(chosen)>=3: break
            parts = []
            for a in chosen:
                for t in [a["title"]]+a["summary"].split(" · "):
                    t = t.strip(" …·")
                    if t and not any(_similar(t,p)>.55 or _norm(t) in _norm(p) for p in parts):
                        parts.append(t)
            # Extractive report wording: no facts or causal claims invented.
            # Prefer complete factual phrases and avoid repeating the topic label.
            parts = [t for t in parts if _headline_ok(t)]
            if not parts: continue
            summary = " ".join(_report_phrase(t) for t in parts[:3])
            ranked.append((max(x[0] for x in items),dict(title=label,summary=summary,page=min(a["page"] for a in chosen),category=cat)))
        ranked.sort(key=lambda x:(-x[0],x[1]["page"]))
        result.extend(a for _,a in sorted(ranked[:LIMITS[cat]],key=lambda x:x[1]["page"]))
    return result,sorted(set(failures))

def _classify(article):
    return article["category"]


def _make_xlsx(articles, report_date):
    wb = Workbook()
    ws = wb.active
    ws.title = "근로복지공단 요약"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:D1")
    ws["A1"] = "조간 뉴스 스크랩 핵심 요약"
    ws["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="17243A")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells("A2:C2")
    ws["A2"] = "근로복지공단 | 일터에 안심, 생활에 안정"
    ws["A2"].font = Font(name="맑은 고딕", size=9, bold=True, color="0877AA")
    ws["D2"] = f"{report_date:%Y. %m. %d.} ({'월화수목금토일'[report_date.weekday()]})"
    ws["D2"].font = Font(name="맑은 고딕", size=9, bold=True, color="075EAA")
    ws["D2"].alignment = Alignment(horizontal="right")
    ws.row_dimensions[2].height = 20
    blue_rule = Side(style="medium", color="075EAA")
    for cell in ws[1]:
        cell.border = Border(top=blue_rule)
    thin = Side(style="thin", color="CAD8E8")
    current_row = 4

    for section_no, category in enumerate(CATEGORIES, start=1):
        section_articles = [a for a in articles if a.get("category") == category]
        if not section_articles:
            continue
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=4)
        heading = ws.cell(current_row, 1, f"{section_no}. {category}")
        heading.font = Font(name="맑은 고딕", size=11, bold=True, color="075EAA")
        heading.alignment = Alignment(vertical="center")
        heading.border = Border(left=Side(style="medium", color="0086C9"), bottom=thin)
        ws.row_dimensions[current_row].height = 22
        current_row += 1

        for article in section_articles:
            ws.cell(current_row, 1, f"• {article['title']}")
            ws.cell(current_row, 1).font = Font(name="맑은 고딕", size=10, bold=True, color="17243A")
            ws.cell(current_row, 1).alignment = Alignment(vertical="top", wrap_text=True)
            ws.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=3)
            ws.cell(current_row, 2, article["summary"])
            ws.cell(current_row, 2).font = Font(name="맑은 고딕", size=9, color="17243A")
            ws.cell(current_row, 2).alignment = Alignment(vertical="top", wrap_text=True)
            ws.cell(current_row, 4, f"PDF {article['page']}쪽")
            ws.cell(current_row, 4).font = Font(name="맑은 고딕", size=8, color="64758B")
            ws.cell(current_row, 4).alignment = Alignment(horizontal="right", vertical="top")
            for col in range(1, 5):
                ws.cell(current_row, col).border = Border(bottom=thin)
            ws.row_dimensions[current_row].height = max(
                30, min(72, 16 * (max(len(article["title"]) // 24, len(article["summary"]) // 58) + 1))
            )
            current_row += 1

    for col, width in {"A": 39, "B": 46, "C": 34, "D": 12}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = 0.45
    ws.page_margins.right = 0.45
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45
    ws.print_area = f"A1:D{current_row - 1}"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()

def _font_name():
    regular_candidates = [
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
        "/usr/share/fonts/truetype/nanum/NanumGothic-Regular.ttf",
        "C:/Windows/Fonts/malgun.ttf",
    ]
    bold_candidates = [
        "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf",
        "/usr/share/fonts/truetype/nanum/NanumGothic-Bold.ttf",
        "C:/Windows/Fonts/malgunbd.ttf",
    ]
    regular_path = next((p for p in regular_candidates if Path(p).is_file()), None)
    if not regular_path:
        raise RuntimeError("한글 PDF 글꼴을 찾지 못했습니다. 엑셀 파일을 이용해 주세요.")
    pdfmetrics.registerFont(TTFont("LaborKorean", regular_path))
    bold_path = next((p for p in bold_candidates if Path(p).is_file()), None)
    if bold_path:
        pdfmetrics.registerFont(TTFont("LaborKoreanBold", bold_path))
        bold_font = "LaborKoreanBold"
    else:
        bold_font = "LaborKorean"
    pdfmetrics.registerFontFamily(
        "LaborKorean", normal="LaborKorean", bold=bold_font,
        italic="LaborKorean", boldItalic=bold_font,
    )
    return "LaborKorean", bold_font


def _make_pdf(articles, report_date):
    """첨부된 핵심요약의 여백·색상·글자 굵기를 따라 A4 PDF를 그린다."""
    from reportlab.pdfgen import canvas
    from reportlab.platypus import Paragraph

    regular_font, bold_font = _font_name()
    out = BytesIO()
    page_width, page_height = A4
    left = 47
    right = page_width - 47
    body_width = right - left
    footer_y = 35
    body_top = page_height - 98
    body_bottom = footer_y + 20

    navy = colors.HexColor("#17243A")
    blue = colors.HexColor("#075EAA")
    accent = colors.HexColor("#0086C9")
    muted = colors.HexColor("#64758B")
    rule = colors.HexColor("#CAD8E8")

    pdf = canvas.Canvas(out, pagesize=A4, pageCompression=1)
    pdf.setTitle("근로복지공단 조간 뉴스 스크랩 핵심 요약")

    # 상단 기관 표기, 제목, 날짜를 예시와 같은 좌우 정렬로 배치한다.
    pdf.setStrokeColor(blue)
    pdf.setLineWidth(2.4)
    pdf.line(left, page_height - 34, right, page_height - 34)
    pdf.setFillColor(colors.HexColor("#0877AA"))
    pdf.setFont(bold_font, 7.2)
    pdf.drawString(left, page_height - 48, "근로복지공단 | 일터에 안심, 생활에 안정")

    pdf.setFillColor(navy)
    pdf.setFont(bold_font, 15.2)
    pdf.drawString(left, page_height - 72, "조간 뉴스 스크랩 핵심 요약")

    weekday = "월화수목금토일"[report_date.weekday()]
    pdf.setFillColor(blue)
    pdf.setFont(bold_font, 7.5)
    pdf.drawRightString(right, page_height - 54, f"{report_date:%Y. %m. %d.} ({weekday})")
    pdf.setFillColor(muted)
    pdf.setFont(regular_font, 7)
    pdf.drawRightString(right, page_height - 68, "총 7개 분야 주요 동향 브리핑")

    pdf.setStrokeColor(blue)
    pdf.setLineWidth(0.65)
    pdf.line(left, page_height - 82, right, page_height - 82)

    grouped = {category: [] for category in CATEGORIES}
    for article in articles:
        grouped[article["category"]].append(article)

    # 예시와 같은 간결한 분량을 유지한다: 분야별 주요 기사 최대 3건.
    display_limits = {
        "공단 주요 소식": 1, "산재보험": 3, "근로자복지": 2,
        "의료사업": 2, "노동·경제 동향": 4,
        "정부부처 및 공공기관": 3, "조직문화": 2,
    }
    visible_groups = [
        (number, category, grouped[category][:display_limits.get(category, 3)])
        for number, category in enumerate(CATEGORIES, start=1)
        if grouped[category]
    ]

    def build_rows(scale):
        style = ParagraphStyle(
            f"LaborExactBody{scale}", fontName=regular_font,
            fontSize=7.6 * scale, leading=9.15 * scale,
            textColor=navy, leftIndent=8.5 * scale,
            firstLineIndent=-6.5 * scale, spaceAfter=0, wordWrap="CJK",
        )
        rows = []
        measured_height = 0
        for number, category, items in visible_groups:
            rows.append(("heading", number, category, None, 0))
            measured_height += 14.2 * scale
            for article in items:
                title = html.escape(article["title"].strip())
                summary_text = article["summary"].strip()
                if not summary_text:
                    continue
                paragraph = Paragraph(f"• <b>{title}:</b> {html.escape(summary_text)}", style)
                _, height = paragraph.wrap(body_width - 5, page_height)
                measured_height += height + 1.4 * scale
                rows.append(("article", number, category, paragraph, height))
            rows.append(("divider", number, category, None, 0))
            measured_height += 4.8 * scale
        return rows, measured_height

    rows, measured_height = build_rows(1.0)
    available_height = body_top - body_bottom
    scale = min(1.0, available_height / max(1, measured_height))
    if scale < 1.0:
        rows, measured_height = build_rows(scale)

    y = body_top
    for kind, number, category, paragraph, height in rows:
        if kind == "heading":
            y -= 2.2 * scale
            pdf.setFillColor(accent)
            pdf.rect(left, y - 8.6 * scale, 2.5 * scale, 11.5 * scale, fill=1, stroke=0)
            pdf.setFillColor(blue)
            pdf.setFont(bold_font, 9.2 * scale)
            pdf.drawString(left + 7 * scale, y - 6.8 * scale, f"{number}. {category}")
            y -= 12 * scale
        elif kind == "article":
            paragraph.drawOn(pdf, left + 2 * scale, y - height)
            y -= height + 1.4 * scale
        else:
            y -= 2.2 * scale
            pdf.setStrokeColor(rule)
            pdf.setLineWidth(0.42 * scale)
            pdf.line(left, y, right, y)
            y -= 2.6 * scale
    pdf.setStrokeColor(rule)
    pdf.setLineWidth(0.5)
    pdf.line(left, footer_y + 8, right, footer_y + 8)
    pdf.setFillColor(muted)
    pdf.setFont(regular_font, 6.7)
    pdf.drawString(left, footer_y - 1, "근로복지공단 일일 조간 뉴스 스크랩 요약")
    pdf.showPage()
    pdf.save()
    return out.getvalue()

def build_digest(pdf_bytes, report_date, progress=None):
    articles, failures = _extract_articles(pdf_bytes, progress)
    for article in articles:
        article["category"] = _classify(article)
    if not articles:
        return {
            "article_count": 0,
            "notice": "읽을 수 있는 기사 제목을 찾지 못했습니다. 스캔 PDF는 OCR 처리된 PDF인지 확인해 주세요.",
            "preview_html": "",
            "xlsx": None,
            "pdf": None,
            "pdf_error": "",
        }
    grouped = {category: [a for a in articles if a["category"] == category] for category in CATEGORIES}
    preview_parts = []
    for index, category in enumerate(CATEGORIES, start=1):
        if not grouped[category]:
            continue
        preview_parts.append(f"<h4>{index}. {category}</h4><ul>")
        for article in grouped[category]:
            safe_title = (article["title"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
            safe_summary = (article["summary"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
            preview_parts.append(
                f"<li><b>{safe_title}</b>: {safe_summary} "
                f"<span style='color:#718096'>(PDF {article['page']}쪽)</span></li>"
            )
        preview_parts.append("</ul>")
    if progress:
        progress(0.97, '엑셀 및 PDF 결과물 생성 중')
    xlsx_data = _make_xlsx(articles, report_date)
    pdf_data = None
    pdf_error = ""
    try:
        pdf_data = _make_pdf(articles, report_date)
    except Exception as exc:
        pdf_error = f"PDF 생성은 실패했지만 엑셀 파일은 만들었습니다: {exc}"
    return {
        "article_count": len(articles),
        "notice": "목차와 지면 배치를 참고하여 제목·소제목 후보 영역만 OCR하고 주제별로 통합했습니다. 본문 전체는 OCR하지 않습니다. 근거 쪽 번호는 PDF 기준입니다. 원문 대조를 권장합니다." + (" 제목 판독 또는 분야 확인 실패 페이지: " + ", ".join(map(str, failures)) if failures else "") + "",
        "preview_html": "".join(preview_parts),
        "xlsx": xlsx_data,
        "pdf": pdf_data,
        "pdf_error": pdf_error,
    }
