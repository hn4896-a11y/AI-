"""근로복지공단 스크랩 PDF를 분야별 요약 엑셀/PDF로 변환한다."""
from datetime import date
from io import BytesIO
from pathlib import Path
import re
import html

from pypdf import PdfReader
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
LIMITS = dict(zip(CATEGORIES, [1, 3, 2, 2, 3, 3, 2]))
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

def _extract_articles(pdf_bytes):
    import pypdfium2 as pdfium
    import pytesseract
    from PIL import ImageOps
    reader = PdfReader(BytesIO(pdf_bytes))
    if reader.is_encrypted:
        raise ValueError("암호가 설정된 PDF는 처리할 수 없습니다.")
    doc = pdfium.PdfDocument(pdf_bytes)
    records, failures = [], []
    current = None
    active = None
    try:
        for idx, page in enumerate(reader.pages):
            raw = page.extract_text() or ""
            if idx == 0:
                continue
            # 본문 텍스트가 없는 지면도 개별적으로 OCR한다.
            if len(re.findall(r"[가-힣]", raw)) < 120:
                try:
                    p = doc[idx]
                    bitmap = p.render(scale=3)
                    im = ImageOps.grayscale(bitmap.to_pil())
                    raw = pytesseract.image_to_string(im, lang="kor+eng", config="--psm 3", timeout=90)
                    im.close()
                    bitmap.close()
                    p.close()
                except Exception:
                    failures.append(idx + 1)
                    continue
            lines = [re.sub(r"\s+", " ", x).strip() for x in raw.splitlines() if x.strip()]
            if not lines:
                failures.append(idx + 1)
                continue
            header = " ".join(lines[:4])
            if "목차" in header or "뉴스스크랩" in _norm(header) and not active:
                continue
            if "인사동정" in _norm(header):
                active, current = None, None
                continue
            cat = _category(header)
            if cat and cat != active:
                active, current = cat, None
            if not active:
                continue
            clean = [x for x in lines if not (
                _norm(x) in [_norm(c) for c in CATEGORIES]
                or re.fullmatch(r"[-–\s]*\d+[-–\s]*", x)
                or "worker" in x.lower()
                or _norm(x) == "근로복지공단")]
            if len(" ".join(clean)) < 65:
                failures.append(idx + 1)
                continue
            date_idx = next((i for i,x in enumerate(clean[:12]) if re.search(r"20\d{2}\s*[-년./]\s*\d{1,2}", x)), None)
            candidates = [(i,x) for i,x in enumerate(clean[:12]) if 10 <= len(x) <= 110
                          and not re.search(r"20\d{2}\s*[-년./]|기자\s*=|[.!?]$", x)
                          and len(re.findall(r"[가-힣]", x)) >= 8]
            # 날짜/매체 표기가 있는 페이지를 새 기사로 보고 나머지는 이어 붙인다.
            if current is None or date_idx is not None:
                if not candidates:
                    failures.append(idx + 1)
                    continue
                pos, title = max(candidates, key=lambda v: (len(v[1]), -v[0]))
                current = dict(title=title, body=" ".join(clean), page=idx+1, category=active)
                records.append(current)
            else:
                current["body"] += " " + " ".join(clean)
    finally:
        doc.close()
    output = []
    for cat, terms in zip(CATEGORIES, TERMS):
        keywords = terms.split()
        ranked = []
        for a in records:
            if a["category"] != cat:
                continue
            sentences = _sentences(a["body"])
            if not sentences:
                failures.append(a["page"])
                continue
            def score(sentence):
                return (sum(2 for k in keywords if k in sentence)
                        + min(3, len(re.findall(r"\d+(?:[.,]\d+)?\s*(?:%|명|억|조|건|년|개월|원)", sentence)))
                        + sum(1 for k in ("발표", "확대", "도입", "인정", "추진", "감소", "증가", "결정") if k in sentence)
                        + 2 * _similar(a["title"], sentence))
            best = sorted(enumerate(sentences), key=lambda v: (-score(v[1]), v[0]))
            chosen = [best[0]]
            for item in best[1:]:
                if len(chosen[0][1]) + len(item[1]) <= 220 and _similar(chosen[0][1], item[1]) < .45:
                    chosen.append(item)
                    break
            summary = " ".join(x[1] for x in sorted(chosen))
            ranked.append((score(best[0][1]) + sum(2 for k in keywords if k in a["title"]),
                           dict(title=a["title"], summary=summary, page=a["page"], category=cat)))
        selected = []
        for _, a in sorted(ranked, key=lambda v: -v[0]):
            if any(_similar(a["title"], b["title"]) >= .35 or _similar(a["summary"], b["summary"]) >= .45 for b in selected):
                continue
            selected.append(a)
            if len(selected) >= LIMITS[cat]:
                break
        output.extend(selected)
    return output, sorted(set(failures))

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
        "의료사업": 2, "노동·경제 동향": 3,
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

def build_digest(pdf_bytes, report_date):
    articles, failures = _extract_articles(pdf_bytes)
    for article in articles:
        article["category"] = _classify(article)
    if not articles:
        return {
            "article_count": 0,
            "notice": "읽을 수 있는 기사 본문을 찾지 못했습니다. 스캔 PDF는 OCR 처리된 PDF인지 확인해 주세요.",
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
    xlsx_data = _make_xlsx(articles, report_date)
    pdf_data = None
    pdf_error = ""
    try:
        pdf_data = _make_pdf(articles, report_date)
    except Exception as exc:
        pdf_error = f"PDF 생성은 실패했지만 엑셀 파일은 만들었습니다: {exc}"
    return {
        "article_count": len(articles),
        "notice": "무료 OCR 및 핵심 문장 추출 방식입니다. 근거 쪽 번호는 PDF 기준입니다. 원문 대조를 권장합니다." + (" 판독 또는 문장 추출 실패 페이지: " + ", ".join(map(str, failures)) if failures else "") + "",
        "preview_html": "".join(preview_parts),
        "xlsx": xlsx_data,
        "pdf": pdf_data,
        "pdf_error": pdf_error,
    }
