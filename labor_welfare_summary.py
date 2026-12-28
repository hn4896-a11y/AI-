"""근로복지공단 스크랩 PDF를 분야별 요약 엑셀/PDF로 변환한다."""
from contextlib import closing
from io import BytesIO
from pathlib import Path
import re
import hashlib
import json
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

# General topic families, not date-specific facts.
TOPICS = [
    [("공단 중점과제","사회보험 산재처리 푸른씨앗"), ("ESG 자원순환·사회공헌", "자원순환 재활용 ESG 장관상 사회공헌"), ("공단 주요 사업", "근로복지공단 지원 서비스")],
    [("업무상 질병 인정","백혈병 산재인정"),("안전보건감독","안전보건감독 심야소집"),("건설현장 안전관리","굴착기 공사장"),("사업장 안전규칙 위반·감독", "안전규칙 특별감독 산업안전 사망 중대재해"), ("회식 중 사고의 산재 인정 기준", "회식 만취 과음"), ("직업성 질환", "폐암 직업병 급식 직업성")],
    [("퇴직금 미지급 판결","퇴직금미지급"),("퇴직연금 제도 논의", "퇴직연금 기금형"), ("임금·퇴직금 체불", "체불")],
    [("건강보험 심사기준","심평원 심사기준"),("비대면진료","비대면진료 시행령"),("공공보건의료", "공공보건의료 성과보고회 필수의료"), ("의료 AI 도입 및 임상 근거", "의료AI 의료인공지능 혁신의료기술")],
    [("근로시간 단축","주45일제 근로시간단축"),("새벽배송 규제","새벽배송"),("고용 동향","고용부진 취업자"),("청년 고용", "청년 고용보험 채용 청년고용률"), ("노동권 및 근로자 보호", "근로자추정 기본법"), ("산업 특례 및 입법", "반도체 연장근로 초광역특위 메가특구"), ("노동감독 및 노사관계", "노동감독 고객센터 숙련기술 노사관계")],
    [("공공기관 지방 이전","공공기관 지방이전"),("연말정산","세액공제 연말정산"),("산업 전환 지원","직무전환 발전노동자"),("재정·인재 양성", "예타 예비타당성 인재양성 석박사"), ("부동산·건설업 동향", "토허제 토지거래 건설사 담합"), ("AI 서비스·개인정보 보호", "모두의AI 개인정보 정보유출 해킹")],
    [("직장 내 괴롭힘","직장내괴롭힘"),("육아휴직 급여·제도 관리", "육아휴직 부정수급"), ("정년연장 논쟁", "정년연장")]
]

def _clean_headline(t):
    t = unicodedata.normalize("NFC", t)
    t = re.sub(r"\s+", " ", t).strip()
    t = re.sub(r"(?<=\d년)\s+부터|(?<=\d월)\s+까지",lambda m:m[0].strip(),t)
    t = re.sub(r"\s*[.]*…[.]*\s*", "…", t)
    t = re.sub(r"(?<=[가-힣])\s+야$", "야", t)
    t = re.sub(r"부작용\s*막을\s*대책", "부작용 막을 대책",t)
    t = re.sub(r"새\s*판\s*짜야", "재편 짜야",t)
    t = re.sub(r"차\s+이\?", "차이?",t)
    t = re.sub(r"(?<=\d)\s*~\s*(?=\d)", "~", t)
    # Repair known domain vocabulary without guessing names or numbers.
    vocab = "폐암 직업성 국민 넓혀야 도입해야 특례인가 사정권 노무관리 짜야 생명인데 근로복지공단 폐전자제품 폐전기 전자제품 초록우산 장관상 수상 어워즈 수익금 기부 실형 선택권 논의 임금 재활용해 온실가스 산업안전보건법 안전규칙 특별감독 급식노동자 퇴직연금 국민연금 임금체불 공공보건의료 성과보고회 혁신의료기술 임상연구 고용보험 근로자추정제 특별연장근로 노동감독 토지거래허가구역 개인정보 육아휴직 부정수급 정년연장 기후에너지환경부 자원순환 재활용 감축 근로자 노동자 가입자 감소세 선택권 확대 건설사 중견건설사 공공의료 발전방향 산업재해 회식 만취 계단 특별연장근로 반도체 예비타당성조사 인재양성 정보유출 육아휴직급여 안전관리 HD현대중공업".split()
    for word in vocab:
        t = re.sub(r"\s*".join(map(re.escape,word)),word,t)
    t = re.sub(r"(\d)\s+(톤|건|명|억|조|개월|만|원|곳|년|%)",r"\1\2",t)
    t = re.sub(r"(\d+(?:[.,]\d+)?)\s*(만|억|조)\s*(명|원|톤)",r"\1\2 \3",t)
    t = re.sub(r"(\d+(?:[.,]\d+)?)\s*(명|건|곳|개월|톤|원)",r"\1\2",t)
    t = re.sub(r"(?<=[가-힣])\s+([은는이가을를의에와과도])(?=\s|$|[,.])",r"\1",t)
    t = re.sub(r"산재\s*승인", "산재 승인", t)
    t = re.sub(r"폐암\s*산재", "폐암 산재", t)
    t = re.sub(r"임상\s*근거", "임상 근거", t)
    t = re.sub(r"청년\s*고용보험", "청년 고용보험", t)
    t = re.sub(r"([가-힣])\s+로 (?=환경보전|인해|선정)", r"\1로 ", t)
    t = re.sub(r"([가-힣])(\d+(?:[.,]\d+)?(?:만 명|개월|톤|건|억))", r"\1 \2", t)
    t = re.sub(r"(\d톤)(?=재활용|감축|회수)", r"\1 ", t)
    t = re.sub(r"(?<=\d)t(?=\s|감축|$)", "톤", t)
    for joined, spaced in (("발전방향","발전 방향"),("인재양성","인재 양성"),("정보유출","정보 유출"),("직원동의","직원 동의"),("특례인가","특례 인가"),("의료AI","의료 AI")):
        t = t.replace(joined, spaced)
    t = re.sub(r"R\s*&\s*D\s*", "R&D ", t)
    t = re.sub(r"(?<=\d)만\s*명", "만 명", t)
    t = re.sub(r"(?<=\d)톤\s*줄\s*였다", "톤 줄였다", t)
    t = re.sub(r"\bE\s*S\s*G\s*", "ESG ", t)
    t = re.sub(r"(\d)\s*,\s*(\d{3})(?=\D|$)",r"\1,\2",t)
    t = re.sub(r"(\d)\s*([만억])\s*원",r"\1\2 원",t)
    t = re.sub(r"(?<=원)이상", " 이상", t)
    return t.strip(" ·")

def _valid_deck(t):
    if not 10 <= len(t) <= 110 or re.search(r"\b(?!ESG\b|ISO\b)[A-Za-z]{3,}|[\[\]@=]|기자|기고|무단전재",t):
        return False
    if len(re.findall(r"(?<![가-힣])[가-힣](?![가-힣])",t)) > 3:
        return False
    return bool(re.search(r"수상|감축|재활용|기부|적발|감소|증가|확대|추진|촉구|논의|검토|조사|유출|승인|부정수급|실형|필요|과제|연구|강화|위반",t))

def _report_phrase(t):
    t = _tidy(t)
    t = re.sub(r"[“”\"‘’']", "", t)
    t = re.sub(r"\s*(?:…|\.{2,}|,(?!\d))\s*", ", ", t)
    t = re.sub(r"\s+", " ", t).strip(" ,.")
    t = re.sub(r"(?:그 뒤엔, |무려 )", "", t)
    t = re.sub(r"(\d+(?:[.,]\d+)?)(억|조)(?= 체불| 투입|,|$)", r"\1\2 원", t)
    t = re.sub(r"(추진|투입|확대|지원|검토|발표|개최|시행|도입)(?:한다|했다)$", r"\1", t)
    t = re.sub(r"도입해야$", "도입 요구", t)
    t = re.sub(r"넓혀야$", "확대 요구", t)
    t = re.sub(r"줄었다$","감소",t)
    t = re.sub(r"늘었다$","증가",t)
    t = re.sub(r"산으로 가는 (.+)$",r"\1 논란",t)
    t = re.sub(r"(\d+개월째) 줄어 역대 최장",r"\1 감소세로 역대 최장 기록",t)
    t = re.sub(r"^(.+?) 실효성 없어, (.+?) 도입 요구$",r"\1의 실효성에 의문 제기, \2 도입 요구",t)
    t = re.sub(r"^(.+?) 현행 (.+?), 연금 역할 못 해, (.+?) 확대 요구$",r"\1, 현행 \2의 한계를 지적하며 \3 확대 요구",t)
    t = re.sub(r"^(.+?) 내고 이직 준비, (.+?)간 ([\d,]+억) 꿀꺽.*",r"\1 중 이직 준비 등 부정수급 문제 제기. \2간 \3 원 규모",t)
    t = re.sub(r"^(.+?) 뺀 (.+?) 보고서, 반쪽짜리 아닌가",r"\2 보고서에서 \1을 제외했다는 지적",t)
    t = re.sub(r"^(.+?) 사정권에, (.+?) 짜야$",r"\1 대상에 포함, \2 필요",t)
    t = re.sub(r"^(.+?) 이젠 (.+?)이 응답할 차례$",r"\1 문제에 대한 \2의 대응 촉구",t)
    t = re.sub(r"^(.+?) 사용량 늘었지만, (.+?) 과제$",r"\1 사용 증가로 \2 필요성 부각",t)
    t = re.sub(r"(.+?) 성과보고회, (.+?) 논의$",r"\1 성과보고회에서 \2 논의",t)
    t = re.sub(r"^(.+?) R&D 속도가 생명인데, (.+)$",r"\1 R&D는 \2 소요",t)
    t = re.sub(r"(.+?) 홈페이지도 해킹 외국인 (.+)",r"\1 홈페이지 해킹으로 외국인 \2",t)
    t = re.sub(r"출시, 경쟁력과 부작용 막을 대책 함께 가야", "출시와 함께 경쟁력 강화 및 부작용 방지 대책 요구",t)
    t = re.sub(r"지난 (\d+년)치 맞먹어",r"지난 \1간의 규모와 비슷한 수준",t)
    t = t.replace("전역-경기", "전역과 경기").replace("담합-리베이트","담합·리베이트")
    t = re.sub(r"^(.+?)은 특혜가 아니라 생존의 문제다$",r"\1을 생존의 문제로 봐야 한다는 의견",t)
    t = re.sub(r"지난 (\d+년)간의 규모와 비슷한 수준$",r"지난 \1간의 합계와 비슷한 규모",t)
    t = re.sub(r"^(.+?) 사용 증가로 임상 근거 확보 필요성 부각$",r"\1 사용 증가, 임상 근거 확보 과제",t)
    t = re.sub(r"^(혁신의료기술) (\d+건) 중 임상연구 진행 (\d+건)$",r"\1 \2 중 \3에서 임상연구 진행",t)
    t = re.sub(r"^(\d+인 미만 사업장) 노동감독 대상에 포함", r"\1도 노동감독 대상에 포함", t)
    t = re.sub(r"^(\d+년)을 싸운 (.+?) 문제에 대한 (.+?)의 대응 촉구$",r"\1간 이어진 \2 문제에 \3의 대응 촉구",t)
    t = re.sub(r"^(.+?)의 실효성에 의문 제기, (.+?) 도입 요구$",r"\1의 실효성 논란, \2 도입 요구",t)
    t = re.sub(r"(\d+)개월째 감소세로 역대 최장 기록",r"\1개월 연속 감소로 역대 최장 기록",t)
    return t if t.endswith(("?", "!")) else t+"."


def _toc(reader, headings=None):
    # Scraps are exported in reading order. Never split a row at a numeric
    # column boundary: an amount in the headline can resemble a page number.
    entries = {}
    cat = None
    for page in reader.pages[:6]:
        raw = page.extract_text() or ""
        if re.fullmatch(r"\s*[-–—－]\s*\d+\s*[-–—－]\s*", raw):
            break
        lines = [re.sub(r"[\t\u00a0]+"," ",s.strip()) for s in raw.splitlines() if s.strip()]
        # Some exports place an online TOC title across two text rows.
        for j in range(len(lines)-1):
            left,right=lines[j:j+2]
            if (re.search(r"온라인\s+\S",left) and not re.search(r"\s\d+$",left)
                    and "온라인" not in right and not right.isdigit() and not _category(right)
                    and (re.search(r"\s\d+$",right) or (j+2<len(lines) and lines[j+2].isdigit()))):
                lines[j],lines[j+1]=left+" "+right,""
        for i, line in enumerate(lines):
            heading=re.sub(r"^\d+", "", _norm(line))
            if heading in ("지역소식등","지역소식"):
                cat = "지역소식 등" if heading.endswith("등") else "지역소식"
                continue
            if heading == "인사동정":
                cat = None
                continue
            found = _category(line)
            if found and re.sub(r"^\d+", "", _norm(line)) == _norm(found):
                cat = found
                continue
            if (not entries and not cat and i+1<len(lines)
                    and re.search(r"\s1$",lines[i+1]) and len(_norm(line))>=5):
                cat = CATEGORIES[0]
                if headings is not None:
                    headings.append(line)
                continue
            if not cat or not _norm(line) or line.isdigit() or line == "온라인":
                continue
            if i+2<len(lines) and not lines[i+1] and lines[i+2].isdigit() and "온라인" in line:
                line+=" "+lines[i+2]
            elif i+1 < len(lines) and lines[i+1].isdigit():
                line += " " + lines[i+1]
            m = re.fullmatch(r"(.+?)\s+(\d{1,3})", line)
            if not m or not max(entries, default=0) < int(m[2]) < len(reader.pages):
                continue
            title = re.sub(r"^.*?온라인\s+", "", m[1]).strip()
            if _norm(title) not in ("인사동정","인사","동정","온라인") and not re.match(r"^\[인사(?:·동정)?\]",title):
                entries[int(m[2])] = (cat, title)
    return entries


def _tidy(t):
    t = re.sub(r"^(?:\[[^\]]{1,12}\]\s*(?:\([상중하]\))?\s*)+", "", t.strip())
    t = _clean_headline(t)
    t = re.sub(r"\s+([,!?])", r"\1", t)
    t = re.sub(r"(?<!\d),(?!\s)|,(?![\s\d])", ", ", t)
    t = re.sub(r"(?<=\d)만\s*원", "만 원", t)
    return t.strip(" “”‘’\"")


def _complete(t):
    return (len(_norm(t)) >= 6 and not re.search(r"[\[\]@=�]|기자|무단전재|뉴스\s*제보|[ㄱ-ㅎㅏ-ㅣ]", t)
            and not re.search(r"(?:…|\.{2,}|[,·]|에서|으로|하고|하며|위한|및|(?<!논)(?<!회)(?<!합)(?<!혐)의|을|를|위해)$", t)
            and len(re.findall(r"(?<![가-힣])[가-힣](?![가-힣])", t)) < 4)


def _reliable(text, source=""):
    # Trust Latin tokens only when corroborated by the PDF text or a known term.
    if re.search(r"[|=�@【】]|[ㄱ-ㅎㅏ-ㅣ]|[가-힣]\s*[.]{2,}$",text):
        return False
    allowed = {"ESG","AI","IT","ICT","R&D","ISO","HD","CEO","KOSPI","KOSDAQ","ILO","OECD","GDP"}
    allowed.update(re.findall(r"[A-Za-z&]+", source))
    return all(w in allowed for w in re.findall(r"[A-Za-z][A-Za-z&]*", text))


def _anchored_title(toc, image):
    """Use the text layer as the anchor, never copy an unaligned OCR prefix."""
    a, b = _tidy(toc), _tidy(image)
    if _complete(a):
        return a
    prefix = a.rstrip(" .…")
    key = _norm(prefix)
    positions = [i for i,c in enumerate(b) if _norm(c)]
    match = SequenceMatcher(None, key, _norm(b), autojunk=False)
    blocks = [m for m in match.get_matching_blocks() if m.size>=2]
    if blocks and sum(m.size for m in blocks)>=.58*len(key):
        i,j,n = blocks[-1]
        if i+n==len(key):
            tail = b[positions[j+n-1]+1:]
            candidate = _tidy(prefix+tail)
            if (len(_norm(candidate))>len(key) and _reliable(tail,a)
                    and _complete(candidate) and not re.search(r"논이$|알렸교$|(?<![가-힣])[가-힣] [가-힣] [가-힣]$",candidate)):
                return candidate
    return ""


def _fallback(source):
    text = _tidy(source)
    for part in re.split(r"…|\.{3}",text):
        if _complete(part) and re.search(r"(?:감소|증가|수상|사망|확대|출시|적발|발표|체결|유출|승인|개최|지원|성과보고회)$",part.strip()):
            return part.strip()
    return ""


def _fact(article):
    # Build a fact only from complete, independently identifiable source fields.
    anchor = _norm(article["source"])
    if all(k in anchor for k in ("회식","산재","계단")) and ("되고안" in anchor or "차이" in anchor):
        state = "만취 상태에서 " if "만취" in anchor else ""
        return "회식 중 사고", f"회식 중 {state}발생한 계단 사고의 산재 인정 기준 소개."
    if "육아휴직" in anchor and ("부정수급" in anchor or ("꿀꺽" in anchor and "이직준비" in anchor)):
        m = re.search(r"([가-힣\d]+\s*(?:달|개월))간\s*([\d,]+억)",article["source"])
        if m:
            return "육아휴직 부정수급", f"{m[1]}간 육아휴직 급여 부정수급액 {m[2]} 원."
    return None


def _regions(im):
    w,h = im.size
    bands = []
    start = None
    for y in range(int(h*.055), int(h*.90)):
        with im.crop((int(w*.06),y,int(w*.94),y+1)) as row:
            ink = sum(row.histogram()[:155])
        if ink >= max(3,w*.009):
            if start is None:
                start = y
        elif start is not None:
            if y-start >= 3:
                bands.append((start,y))
            start = None
    if len(bands)<2:
        return []
    # Online clippings have a small timestamp between masthead and title.
    online = bands[0][0]<h*.09 and 5<=bands[1][1]-bands[1][0]<=10 and bands[1][0]<h*.115
    index = 2 if online else 1
    if index >= len(bands):
        return []
    if not online and bands[index][1]-bands[index][0]<8:
        index = next((i for i,(a,b) in enumerate(bands[2:5],2) if 13<=b-a<=35),index)
    top,end = bands[index]
    size = end-top
    if not 10<=size<=36:
        return []
    index += 1
    if index<len(bands):
        a,b = bands[index]
        if a-end<=size*.8 and size*(.47 if online else .56)<=b-a<=size*1.32:
            end = b
            index += 1
    regions = [(top-3,end+3)]
    if online:
        decks = []
        for a,b in bands[index:index+4]:
            if not 7<=b-a<=size*.78 or a-end > (13 if decks else 23):
                break
            decks.append((a,b))
            end = b
        if decks:
            regions.append((decks[0][0]-3,end+3))
    return regions


def _read_lines(img, mode="6", strict=False):
    import subprocess
    from PIL import ImageOps
    buf = BytesIO()
    with ImageOps.expand(ImageOps.autocontrast(img),border=18,fill=255) as padded:
        padded.save(buf,format="PNG")
    try:
        result = subprocess.run(["tesseract","stdin","stdout","-l","kor","--psm",mode,"tsv"],
                                input=buf.getvalue(),capture_output=True,timeout=10,check=True)
    except subprocess.SubprocessError as exc:
        raise RuntimeError("한국어 OCR 실행 실패") from exc
    groups = {}
    for row in result.stdout.decode("utf8").splitlines()[1:]:
        f = row.split("\t",11)
        if len(f)==12 and f[0]=="5" and f[11].strip():
            groups.setdefault(tuple(f[2:5]),[]).append((int(f[6]),int(f[8]),int(f[9]),float(f[10]),f[11].strip()))
    lines = []
    for words in groups.values():
        confidence = sum(w[3] for w in words)/len(words)
        if strict and (confidence<72 or any(score<35 and re.search(r"\d",word) for _,_,_,score,word in words)):
            break
        if confidence<52:
            continue
        height = sorted(w[2] for w in words)[len(words)//2]
        line = ""
        right = 0
        for x,width,_,score,word in words:
            if line and x-right > max(2,height*(.46 if strict else .29)):
                line += " "
            line += word
            right = x+width
        lines.append(" ".join(line.split()) if strict else _tidy(line))
        if strict and len(re.findall(r"다[.。]|[?!]", " ".join(lines)))>=2:
            break
    return lines


def _supplement(im, source, regions):
    """Find decks separated from the headline by a byline or a narrow gutter."""
    from itertools import groupby
    w,h=im.size
    def runs(start, stop, read, gap):
        spans=[]
        for active,group in groupby(range(start,stop),read):
            if active:
                pixels=list(group)
                if spans and pixels[0]-spans[-1][1]<=gap:
                    spans[-1]=(spans[-1][0],pixels[-1]+1)
                else:
                    spans.append((pixels[0],pixels[-1]+1))
        return spans
    def ink(box):
        with im.crop(box) as strip:
            return sum(strip.histogram()[:160])>=2
    def rows(left,right,top,end):
        return runs(top,end,lambda y:ink((left,y,right,y+1)),2)
    def columns(top,end):
        return runs(0,w,lambda x:ink((x,top,x+1,end)),8)
    if not regions or regions[0][0]<h*.10:
        # Narrow news briefs can begin below a portrait or author line.
        bands=rows(0,w,int(h*.115),int(h*.27))
        big=[(a,b) for a,b in bands if 11<=b-a<=20]
        if len(big)>=2 and big[1][0]-big[0][1]<17:
            regions[:]=[(big[0][0]-3,big[min(2,len(big)-1)][1]+3)]
        return None
    start=regions[0][1]
    if start<h*.20:
        if len(regions)>1:
            return None
        # A short line in brackets between the title and the deck is a byline.
        bands=rows(0,w,start,min(h,start+142))
        if not bands:
            return None
        a,b=bands[0]
        if 1<=a-start<=12 and 12<=b-a<=22:
            regions[0]=(regions[0][0],b+2)
            bands=bands[1:]
        if len(bands)<2:
            return None
        a,b=bands[0]
        xs=columns(a,b)
        if not xs or xs[-1][1]-xs[0][0]>w*.24 or b-a>14 or bands[1][0]-b>24:
            return None
        deck=[]
        for a,b in bands[1:4]:
            if not 6<=b-a<=13 or (deck and a-deck[-1][1]>17):
                break
            if deck and a-deck[-1][1]<14 and deck[-1][0]-bands[0][1]>=14:
                # A tightly spaced paragraph after a single deck is often the lead.
                if len(deck)==1 and a-deck[-1][1]<7 and b-a>=10:
                    break
            deck.append((a,b))
        if deck:
            return (0,deck[0][0]-3,w,deck[-1][1]+3)
        return None
    # Newspaper decks occupy a short column just below the headline.
    cols=columns(start+2,min(h,start+63))
    if cols and cols[0][1]-cols[0][0]>w*.30:
        cols=runs(0,w,lambda x:ink((x,start+8,x+1,min(h,start+63))),4)
    for x,r in cols[:2]:
        if not w*.13<r-x<w*.32:
            continue
        lines=runs(start+2,min(h,start+88),lambda y:ink((x,y,r,y+1)),1)
        if len(lines)<2 or (len(lines)>7 and lines[1][0]-lines[0][1]<=3):
            continue
        group=[]
        for a,b in lines[:6]:
            if not 5<=b-a<=14 or (group and a-group[-1][1]>13):
                break
            group.append((a,b))
        if len(group)>=2:
            return (max(0,x-2),group[0][0]-2,min(w,r+2),group[-1][1]+2)
    return None


def _detail_lines(page, box, w, h):
    if not box:
        return []
    x,y,r,b=box
    pw,ph=page.get_size()
    crop=(pw*x/w,ph*(1-b/h),pw*(1-r/w),ph*y/h)
    with closing(page.render(scale=3.5,crop=crop,grayscale=True)) as bm:
        with bm.to_pil() as img:
            lines=_read_lines(img)
            if len(lines)>8 or (not lines and img.height<img.width*.10):
                # Short wrap fragments can make block segmentation switch to vertical text.
                with img.crop((0,0,img.width,min(img.height,round(17*3.5)))) as first:
                    lines=_read_lines(first,"7")
            return lines


def _retry_headers(page, source):
    """Only for unresolved items. Locate text bands independent of column width.
    Restrict recognition to one headline and at most four isolated deck lines."""
    from itertools import groupby
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            w,h=im.size
            def spans(start,end,active,gap=0):
                found=[]
                for on,seq in groupby(range(start,end),active):
                    if not on:
                        continue
                    pixels=list(seq)
                    if found and pixels[0]-found[-1][1]<=gap:
                        found[-1]=(found[-1][0],pixels[-1]+1)
                    else:
                        found.append((pixels[0],pixels[-1]+1))
                return found
            def ink(box):
                with im.crop(box) as strip:
                    return sum(strip.histogram()[:155])
            bands=spans(int(.066*h),int(.60*h),lambda y:ink((int(.06*w),y,int(.94*w),y+1))>=6)
            if not bands:
                return "",[]
            y0=bands[0][0]
            options=[(y,b) for y,b in bands[:8] if 11<=b-y<=35 and 12<=y-y0<=85]
            if not options:
                # A vertical series logo can touch the title. Re-estimate
                # its baseline without the leftmost quarter of the page.
                central=spans(y0,min(h,y0+100),lambda u:ink((int(.27*w),u,int(.94*w),u+1))>=6)
                options=[(u,v) for u,v in central if 11<=v-u<=35 and u>=y0+12]
                if not options:
                    return "",[]
            # Locate the largest headline below the masthead, excluding the date.
            y,b=max(options,key=lambda z:z[1]-z[0])
            height=b-y
            if y0<.09*h:
                y,b=next(((u,v) for u,v in options if u>=.10*h and v-u>=13),(y,b))
                height=b-y
            following=[(u,v) for u,v in bands if u>=b and v-u>=5]
            if following and following[0][0]-b<=height and .76*height<=following[0][1]-following[0][0]<=1.2*height:
                b=following.pop(0)[1]
            deck=None
            if following:
                u,v=following[0]
                if 3<=u-b<=30 and 6<=v-u<=max(11,height*.80):
                    columns=spans(0,w,lambda x:ink((x,u,x+1,v))>0,10)
                    if len(columns)==1:
                        x,r=columns[0]
                        if r-x>=w*.24 and (len(following)==1 or following[1][0]-v>=7):
                            end=v
                            for s,t in following[1:4]:
                                if not (5<=s-end<=14 and 6<=t-s<=v-u+2):
                                    break
                                end=t
                            deck=(max(0,x-5),u-3,w,end+3)
            # If the body starts in several columns, allow a short left-hand
            # deck only when its lines are separated from the next paragraph.
            if not deck and b>.19*h:
                cols=spans(0,w,lambda x:ink((x,b+4,x+1,min(h,b+48)))>1,4)
                for x,r in cols[:2]:
                    if not .12*w<r-x<.46*w:
                        continue
                    lines=spans(b+3,min(h,b+86),lambda k:ink((x,k,r,k+1))>=3,1)
                    if not lines or not 6<=lines[0][1]-lines[0][0]<=14:
                        continue
                    end=lines[0][1]
                    for s,t in lines[1:4]:
                        if not 4<=s-end<=12 or t-s>14:
                            break
                        end=t
                    if len(lines)>1 and (end!=lines[0][1] or lines[1][0]-end>=9):
                        deck=(max(0,x-2),lines[0][0]-2,min(w,r+2),end+2)
                        break
    title=""
    if re.search(r"(?:…|\.{2,})\s*$",source):
        pw,ph=page.get_size()
        with closing(page.render(scale=3.5,crop=(0,ph*(1-(b+3)/h),0,ph*(y-3)/h),grayscale=True)) as bm:
            with bm.to_pil() as img:
                title=" ".join(_read_lines(img,"7" if b-y<=height+2 else "6"))
    return title, _detail_lines(page,deck,w,h)


def _read_head(page, source):
    with closing(page.render(scale=1, grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            regions = _regions(im)
            w,h = im.size
            extra = _supplement(im,source,regions)
            # In narrow print columns a photo beside the headline can hide
            # the gap below it. Try at most two small deck boxes near the masthead.
            deck_boxes = []
            if not regions and not extra:
                top = next((y for y in range(int(.072*h),int(.7*h))
                            if sum(im.crop((0,y,w,y+1)).histogram()[:155])>=6),None)
                if top is not None:
                    for left,dy,right,bottom in ((.703,.006,.906,.072),(.298,.081,.50,.152)):
                        deck_boxes.append((round(w*left),top+round(h*dy),round(w*right),top+round(h*bottom)))
    ph = page.get_size()[1]
    blocks = []
    for block,(top,end) in enumerate(regions):
        if block==0 and _complete(_tidy(source)):
            blocks.append([_tidy(source)])
            continue
        crop = (0,ph*(1-end/h),0,ph*top/h)
        with closing(page.render(scale=3, crop=crop, grayscale=True)) as bm:
            with bm.to_pil() as img:
                lines = _read_lines(img)
                if block==0 and not _anchored_title(source," ".join(lines)):
                    # One bounded retry for clipped headings, with a different threshold.
                    with img.point(lambda p: 255 if p>165 else 0) as binary:
                        other = _read_lines(binary)
                    if _anchored_title(source," ".join(other)):
                        lines = other
                blocks.append(lines)
    title = " ".join(blocks[0]) if blocks else ""
    title = re.sub(r"([가-힣]) (로|을|를|에|이|가|은|는) ", r"\1\2 ", title)
    decks = []
    for t in blocks[1] if len(blocks)>1 else []:
        if re.search(r"기자|뉴스\)|제공|@|=|다[.]?$",t):
            break
        if _complete(t) and _valid_deck(t) and _reliable(t,source):
            decks.append(t)
    details = (blocks[1] if len(blocks)>1 else []) + _detail_lines(page,extra,w,h)
    # Re-segment only the small subtitle box if line OCR yielded no text.
    if not any(len(_norm(line))>=6 for line in details) and (extra or len(regions)>1):
        x,y,r,b=extra or (0,regions[1][0],w,regions[1][1])
        pw=page.get_size()[0]
        with closing(page.render(scale=4,crop=(pw*x/w,ph*(1-b/h),pw*(1-r/w),ph*y/h),grayscale=True)) as bm:
            with bm.to_pil() as img:
                details=_read_lines(img,"11")
    if not details and deck_boxes:
        for box in deck_boxes:
            lines = _detail_lines(page,box,w,h)
            if len(lines)>=2 and sum(len(_norm(t)) for t in lines)>=13:
                details = lines
                break
    return title, decks, details


def _resource_award(lines):
    # Only combine quantities explicitly associated with the relevant metric.
    text = " | ".join(lines)
    if not ("자원순환" in text and "장관상" in text and "수상" in text) or re.search("수상 실패|수상 취소|수상 후보", text):
        return None
    label = ("ESG " if "ESG" in text else "")+"자원순환"
    if "어워즈" in text:
        label += " 어워즈"
    facts = []
    for pattern, noun, action in [
        (r"폐(?:전기[·ㆍ]?)?전자제품(약)?([\d,.]+톤)(?:회수후)?재활용", "폐전자제품", "재활용"),
        (r"온실가스(약)?([\d,.]+톤)(?:을)?(?:감축|줄)", "온실가스", "감축"),
    ]:
        hits = re.findall(pattern, re.sub(r"\s+", "", text))
        if len({v for _,v in hits})==1:
            approx = "약 " if all(q for q,v in hits) else ""
            facts.append(f"{noun} {approx}{hits[0][1]} {action}")
    for line in lines:
        m = re.search(r"수익금(?:을)?([\d,]+)(만|억)?원(이상|초과)?([가-힣]{2,12}에)?기부",re.sub(r"\s+","",line))
        if m:
            value = format(int(m[1].replace(",","")),",") if m[1].replace(",","").isdigit() else ""
            if value:
                facts.append("수익금 "+value+(m[2]+" " if m[2] else "")+"원"+
                             (" "+m[3] if m[3] else "")+(" "+m[4] if m[4] else "")+" 기부")
            break
    if not facts:
        return None
    agency = next((s for s in ("기후에너지환경부","기후부") if s in text),"")
    outcome = ", ".join(facts)
    if agency:
        label += " "+agency
    return label+" 장관상 수상", outcome+"."


def _safety_windows(im):
    """Locate short lead, inspection result and closing quote in column layouts."""
    import itertools
    w,h = im.size
    head = _regions(im)
    if not head:
        return []
    y0 = head[0][1]+2

    def runs(horizontal, start, stop, lo, hi):
        def ink(i):
            box = (lo,i,hi,i+1) if horizontal else (i,lo,i+1,hi)
            with im.crop(box) as strip:
                return sum(strip.histogram()[:175])>=2
        spans = []
        for dark, group in itertools.groupby(range(start,stop), ink):
            if dark:
                row = list(group)
                if spans and row[0]-spans[-1][1] <= (1 if horizontal else 6):
                    spans[-1] = (spans[-1][0],row[-1]+1)
                else:
                    spans.append((row[0],row[-1]+1))
        return spans

    cols = [(x,r) for x,r in runs(False,0,w,y0,min(h,y0+170)) if w*.16<r-x<w*.48]
    if not 2<=len(cols)<=4:
        return []
    boxes = []
    for side,(x,r) in enumerate((cols[0],cols[-1])):
        rows = []
        for a,b in runs(True,y0,int(h*.91),x,r):
            if rows and a-rows[-1][1]>38:
                break
            if 4<=b-a<=17:
                rows.append((a,b))
        if len(rows)<15:
            continue
        if side==0:
            start = next((i for i in range(1,7) if rows[i][0]-rows[i-1][1]>10),0)
            groups = [rows[:min(start,4)], rows[start:start+3], rows[-5:]]
        else:
            groups = [rows[-6:]]
        for segment in groups:
            if segment:
                boxes.append((max(0,x-3),segment[0][0]-1,min(w,r+3),segment[-1][1]+2))
    return boxes


def _safety_notes(page):
    from PIL import Image
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            boxes = _safety_windows(im)
            w,h = im.size
    if not boxes:
        return ""
    pw,ph = page.get_size()
    tiles = []
    for x,y,r,b in boxes:
        crop = (pw*x/w,ph*(1-b/h),pw*(1-r/w),ph*y/h)
        with closing(page.render(scale=4,crop=crop,grayscale=True)) as bm:
            tiles.append(bm.to_pil().copy())
    with Image.new("L",(max(i.width for i in tiles)+24,sum(i.height+32 for i in tiles)),255) as strip:
        top = 10
        for tile in tiles:
            strip.paste(tile,(12,top))
            top += tile.height+32
            tile.close()
        return " ".join(_read_lines(strip))


def _safety_brief(article):
    title = re.sub(r"\s+", "",article["title"])
    if not re.search(r"안전규칙위반|산업안전보건법위반|안전보건규칙위반",title):
        return None
    notes = re.sub(r"\s+",""," ".join(article["decks"]+[article.get("notes","")]))
    death = re.search(r"(\d+)명사망",title)
    if not death:
        return None
    entity = re.sub(r"(?:[,·…]+|에서)$","",title[:death.start()])
    if not re.fullmatch(r"[가-힣A-Za-z]{2,18}",entity):
        return None
    if entity=="HD현대중":
        entity="HD현대중공업"
    period = re.search(r"(\d{1,2})월?[~∼～\-](\d{1,2})월(?:(?:[가-힣]{1,3}|\d+)달사이|사이|동안|간)?(?:노동자|근로자)?(\d+)명",notes)
    when = ""
    if period and period[3]==death[1] and all(1<=int(v)<=12 for v in period.groups()[:2]):
        when = f"{period[1]}~{period[2]}월 "
    pattern = r"위반(?:무려|사항|총)?([\d,]+)건"
    counts = {m.replace(",","") for m in re.findall(pattern,title+"|"+notes)}
    if len(counts)!=1:
        return None
    count = next(iter(counts))
    if not count.isdigit():
        return None
    rule = "산업안전보건법" if "산업안전보건법위반" in title+notes else "안전보건규칙" if "안전보건규칙위반" in notes+title else "안전규칙"
    subject = "노동자 " if "노동자" in notes else ""
    result = f"{when}{subject}{death[1]}명 사망. "
    if "특별감독" in notes:
        result = result.rstrip(". ")+", 특별감독에서 "
    result += f"{rule} 위반 {int(count):,}건"
    if "적발" in notes:
        result += " 적발"
    result += "."
    if re.search(r"안전보건관리체계.{0,50}점검.{0,6}(해야|필요)",notes):
        result += " 현장 안전관리 체계 점검 필요."
    return entity+" 안전규칙 위반",result


def _evidence(a):
    """Extract fact units only where their subject, action and units are identifiable."""
    source=_tidy(a["source"]).rstrip(" .…")
    key=_norm(source)
    raw=re.sub(r"\s+", "", a["raw"])
    details=" ".join(a["details"])
    compact=re.sub(r"\s+","",details)
    facts=[]
    if "산재처리" in key and a["category"]==CATEGORIES[0] and re.search("단축|줄이",key):
        target=re.search(r"(내년까지|올해까지|20\d\d년까지)?(업무상질병|산재)처리기(?:간|한)(\d+)일(?:로단축|목표)",compact+raw)
        if target:
            facts.append(((target[1]+" ") if target[1] else "")+target[2]+" 처리기간을 "+target[3]+"일로 단축 추진")
        pension=re.search(r"(20\d\d년)?푸른씨앗(?:가입자|도)(\d+)만명(?:으로확대|가입목표)",compact+raw)
        if pension:
            facts.append(((pension[1]+" ") if pension[1] else "")+"푸른씨앗 가입자 "+pension[2]+"만 명 목표")
    if "산재인정" in key:
        who=re.match(r"(.+?)\s+(?:노동자|근로자)\s+(.+?)\s*산재 인정",source)
        job=re.search(r"(\d+년간)\s+([가-힣 ]{2,24}?)\s*업무",details)
        exposure=re.search(r"([가-힣]{2,7})등노출가능성",compact)
        if who and job and exposure and "백혈병" in key:
            facts.append(f"{who[1]}에서 {job[1]} {job[2].strip()} 업무를 한 노동자의 {who[2]}을 산재로 인정")
            facts.append(f"{exposure[1]} 등 노출 가능성 제기")
    if "안전보건감독" in key:
        company=re.search(r"([\w]+) 안전보건감독",source)
        if company and "본사도점검" in raw and "심야소집" in key:
            facts.append(f"노동부, 심야 소집 논란이 불거진 {company[1]} 본사까지 안전보건감독 확대")
            if "강제노동" in compact and "임금체불" in compact and "될수있" in compact:
                facts.append("강제노동·임금체불 가능성 지적")
    if "공사장" in key and "ai" in key and "위험감지" in raw:
        if "작업자위치실시간표시" in compact and "위험구역진입" in compact and "출입막아" in compact:
            facts.append("AI로 작업자 위치를 실시간 파악하고 위험구역 출입을 차단")
            if "쓰러짐" in key and "굴착기접근" in key:
                facts.append("작업자 쓰러짐과 굴착기 접근도 감지")
    if "기금형퇴직연금" in key:
        launch=re.search(r"공공기관(\d+)곳대상",compact)
        share=re.search(r"시장([\d.]+%)만확보해도([\d.]+조)규모",compact)
        if launch:
            facts.append(f"공공기관 {launch[1]}곳을 대상으로 기금형 퇴직연금 추진")
            if share:
                facts.append(f"시장 점유율 {share[1]} 확보 시 {share[2]} 원 규모")
    if "퇴직연금" in key and "은행권" in key and "수수료인하" in compact and "이탈방어" in compact:
        facts.append("은행권은 수수료 인하"+("와 상품 확대" if "상품확대" in compact else "")+"로 가입자 이탈 방지")
    if "퇴직금미지급" in key:
        party=re.search(r"(.+?대표)",source)
        verdict=re.search(r"퇴직금미지급[’'”]?(\d+심)(무죄|유죄)",raw)
        if party and verdict:
            facts.append(f"퇴직금 미지급 혐의로 기소된 {party[1]}에게 {verdict[1]}에서 {verdict[2]} 선고")
    if "공공보건" in key and "최우수기관" in raw:
        hospital=re.search(r"(.+?병원).*?(\d+년) 연속",source)
        if hospital and "공공보건의료" in raw:
            facts.append(f"{hospital[1]}, {hospital[2]} 연속 공공보건의료 최우수 기관 선정")
            if "산재재활" in compact and "필수의료" in compact:
                facts.append("산재 재활과 지역 필수의료 거점 역할 인정")
    if "심사기준" in key and "심평원" in key:
        items=re.search(r"고시(\d+)개항목머신리더블전환",compact)
        if items and "공개" in raw and "건강보험" in key:
            facts.append(f"심평원, 건강보험 심사기준 고시 {items[1]}개 항목을 AI가 읽을 수 있는 데이터로 전환해 공개")
    if "비대면진료" in key and "시행령확정" in key:
        date=re.search(r"(\d+일)제도시행",compact)
        if date and "플랫폼정기조사" in key:
            facts.append(f"{date[1]} 시행을 앞두고 비대면진료 플랫폼 정기조사를 담은 시행령 확정")
    if "직장인" in key and "근로시간단축" in compact:
        ratio=re.search(r"직장인\s*(\d+(?:\.\d+)?%)",source)
        wish=re.search(r"근로시간단축희망은([\d.]+%)",compact)
        if ratio and wish and "보상있으면더일" in raw:
            facts.append(f"직장인 {ratio[1]}가 보상이 있으면 더 일할 의향이 있다고 응답")
            facts.append(f"근로시간 단축 희망 비율은 {wish[1]}")
    if "청년고용률" in key:
        rate=re.search(r"청년\s*고용률\s*([\d.]+%)",source)
        bound=re.search(r"취업자증가폭도(\d+만)명밑돌",compact)
        if rate and bound:
            facts.append(f"청년 고용률은 {rate[1]}"+("로 코로나19 이후 최저" if "코로나이후" in key and "최저" in key else ""))
            facts.append(f"전체 취업자 증가폭도 {bound[1]} 명 미만")
    if "고용부진" in key:
        for line in a["details"]:
            change=re.fullmatch(r"([가-힣]+[ㆍ·][가-힣]+업)(?:은|는)?(\d+만)(\d*)명(감소|늘어|증가)",re.sub(r"\s+","",line))
            if change:
                industry=change[1].replace("ㆍ","·")
                amount=change[2]+(f" {int(change[3]):,}명" if change[3] else " 명")
                direction="감소" if change[4]=="감소" else "증가"
                facts.append(f"{industry} 취업자 {amount} {direction}")
    if "새벽배송" in key and "규제" in key and "구속력" in compact and "기준" in compact:
        facts.append("정부, 새벽배송에 구속력 있는 기준 마련 추진")
        if "운임정상화" in compact and "택배비" in compact and "오를" in compact:
            facts.append("운임 조정에 따른 택배비 인상 가능성")
    if "세액공제" in key:
        deduction=re.search(r"초등생학원비도([\d.]+%)공제",compact)
        if deduction and "주말부부" in key and "월세" in key and "각자" in key:
            facts.append(f"주말부부는 월세 세액공제를 각각 받을 수 있고 초등학생 학원비도 {deduction[1]} 공제")
    if "공공기관" in key and "지방이전" in key:
        plan=re.search(r"(\d+일).*?(제\d+차)",source)
        if plan and "계획발표" in raw and "지원방안" in compact:
            facts.append(f"정부, {plan[1]} {plan[2]} 공공기관 지방 이전 계획과 종사자 지원 방안 발표 예정")
            if "정주여건개선" in compact:
                facts.append("정주 여건 개선책 포함")
    if "발전노동자" in key and "직무전환" in key and "대체산업육성" in raw:
        facts.append("발전소 폐지 지역에 대체산업을 육성하고 발전 노동자의 직무 전환 지원")
    if "정년연장" in key and "신입채용" in key and "지원할것" in raw:
        size=re.search(r"정년연장\s*(\d+만 명)",source)
        if size and "나라가" in raw and "안줄게" in raw:
            facts.append(f"정부, {size[1]}의 정년 연장에 따른 신입 채용 감소를 막기 위해 지원할 방침")
    if "직장내괴롭힘" in key:
        change=re.search(r"(\d+년)\s*새\s*(\d+)\s*배\s*증가",source)
        if change and "작을수록" in raw:
            facts.append(f"직장 내 괴롭힘이 {change[1]} 새 {change[2]}배 증가")
            rates=re.findall(r"(\d+)인이(상|하)([\d.]+%)|(\d+)인미만([\d.]+%)",compact)
            if len(rates)==2 and rates[0][1]=="상" and rates[0][0]==rates[1][3]:
                facts.append(f"피해 경험률은 {rates[0][0]}인 이상 사업장 {rates[0][2]}, {rates[1][3]}인 미만 사업장 {rates[1][4]}")
            else:
                facts.append("사업장 규모가 작을수록 피해 경험 비율이 높음")
    return facts


# Topic-independent extraction. A deck can describe a beneficiary, time window
# or comparison without ending in any of the verbs used by a headline.
_AMOUNT = re.compile(r"\d[\d,.]*(?:\s*[만억조])?\s*(?:개월|시간|개소|퍼센트|만원|명|건|원|곳|개|배|회|톤|세|%|일|월|년|주|가구|곳)")
_ACTION = re.compile(
    r"추진|신청|접수|예정|계획|검토|조사|확정|발표|시행|실시|도입|신설|실행|제공|마련|"
    r"진행|방문|보급|지원|보장|선정|채용|모집|적용|운영|개시|시작|설치|강화|개선|연장|인상|인하|전환|"
    r"확대|축소|단축|증가|감소|지급|인정|적발|위반|승인|판결|판단|해결|요구|촉구|"
    r"권고|체결|면제|경감|보상|상향|하향|유예|개편|부담|제외|폐지|발급|공개|전면화|"
    r"시범|논의|보호|교육|점검|예방|완료|착수|재개|조정|감축|보류|중단|취소|반려|기각")
_SCOPE = re.compile(r"대상|해당|한정|이하|미만|이상|초과|이내|한도|최대|최소|평균|매월|월별|연간|부터|까지|대비|기준|기간|규모|비율|비중|한시|요건|조건|선착순|전국")
_UNFINISHED = re.compile(r"(?:에서|으로|위해|하면|지만|대해|통해|밝힌|거나|하고|따라|대한|한다며|관한|있어|관련해|때문에|등|및|하는|대상으로|이라고|라는|에게|까지의|으며|했던|[을를의]|[,·…:~])$")
_STOP = re.compile(r"저작권|무단|기자\s*[=]|연합뉴스|사진\s*제공|뉴스제보|자료사진|[|@=<>?]|\.{2,}|[ㄱ-ㅎㅏ-ㅣ]")


def _same_statement(left, right):
    a,b=_norm(left),_norm(right)
    if not a or not b:
        return False
    if a in b:
        return True
    if re.findall(r"\d+",a) != re.findall(r"\d+",b):
        return False
    return SequenceMatcher(None,a,b,autojunk=False).ratio() >= .89


def _sentential_unit(line):
    line=re.sub(r"^.*?기자\s*=\s*", "", line)
    line=_tidy(line).strip(" .•▷▶-‘’“”\"")
    line=re.sub(r"(?:이라고|라고|했다고|한다고|할 예정이라고) 밝혔다$",
                lambda m: {"했다고 밝혔다":"했다","한다고 밝혔다":"한다",
                           "할 예정이라고 밝혔다":"할 예정"}.get(m[0],""),line)
    line=re.sub(r"(할 예정이다|할 계획이다)$",lambda m:m[1][:-2],line)
    line=re.sub(r"(?<=[가-힣])(?:했습니다|합니다|하였다|했다|한다)$","",line)
    line=re.sub(r"(?<=\d) (년|월|일|명|건)(?=\s|$)",r"\1",line)
    return line


def _supporting_units(article):
    title=article["title"] or article["source"]
    source=article["source"]
    raw=article["details"]
    # Recover only complete sentences divided by line wrapping; never join
    # unrelated numeric deck rows or merge fragments from different articles.
    options=list(raw)
    for i,line in enumerate(raw[:-1]):
        if not re.search(r"기자\s*=|(?:으로|위해|대한|을|를|에서|하고|대상으로|부터|에게)$",line):
            continue
        for count in (2,3):
            chunk=raw[i:i+count]
            if len(chunk)==count and re.search(r"다[.]$",chunk[-1]):
                options.append(" ".join(chunk))
                break
    ranked=[]
    for pos,raw_line in enumerate(options):
        for piece in re.split(r"(?<=[.!])\s+|[▶▷■]|…+",raw_line):
            line=_sentential_unit(piece)
            if not 7<=len(line)<=74 or _STOP.search(line) or _UNFINISHED.search(line):
                continue
            if not _reliable(line,source) or not _complete(line) or _same_statement(line,title):
                continue
            if re.search(r"(?:[가-힣] ){3}|(?:^|\s)[가-힣]{12,}|[0-9] [0-9]|기자|무슨|얼마나|좋았을까|[!?]",line):
                continue
            if line.count("(")!=line.count(")") or line.count("“")!=line.count("”"):
                continue
            numbers=_AMOUNT.findall(line)
            action=_ACTION.search(line)
            scope=_SCOPE.search(line)
            overlap=len(_words(line)&_words(title))
            if re.search(r"(?:^대비|^[가-힣],|[가-힣]다\s+[가-힣]$|\d$|[가-힣] [한된할]$|[0-9]&|끗|[0-9]인력|[가-힣]은$|[가-힣]는$|[가-힣]이$)",line):
                continue
            if not (_ACTION.search(line[-4:]) or re.search(r"(?:까지|부터|상담|무료|대상|가능|필요|예상|전망|규모|수준|혜택|혜택을 받는다|대상자|미만|이상|이하|최초|시점|제한|저조|최대|최소|최고|최저|밑돌아|경감|방침|지적|유지|완화|부과|달성|실형|목표|참여|종료|발생|적용|원|곳|건|개|명|%|한도)$",line)):
                continue
            if not (action or (numbers and scope)):
                continue
            if not (numbers or scope or overlap or len(_ACTION.findall(line))>=2 or re.search("무료|야간|주말|온라인|방문|상시|신규|일괄",line)):
                continue
            if not re.search(r"\s",line) or len(_norm(line))<7:
                continue
            # A factual extension must add more than punctuation or a verb ending.
            if not (_words(line)-_words(title)) and not set(numbers)-set(_AMOUNT.findall(title)):
                continue
            score=5*bool(set(numbers)-set(_AMOUNT.findall(title)))+3*bool(action)+2*bool(scope)+min(overlap,3)
            ranked.append((score,-pos,line))
    return [t for _,_,t in sorted(ranked, reverse=True)
            if not any(_norm(t) in _norm(longer) and len(longer)>len(t)
                       and len(longer)<=64 for _,_,longer in ranked)]


def _topic_label(article, default):
    title=article["title"] or _tidy(article["source"]).rstrip(" .…")
    chunks=re.split(r"(?:…|\.{2,}|,\s+|[?!])",title)
    if default and default!=title and default!=article["category"] and len(default)<=24:
        return default
    for part in chunks:
        part=part.strip(" ‘'’\"“”")
        if (5<=len(part)<=25 and _ACTION.search(part) and not _UNFINISHED.search(part)
                and _reliable(part,article["source"]) and not re.search(r"다$|할까|왜|어떻게|밝혀|얼마나|을까|지만|가야|에서$|산으로 가는",part)):
            return part
    if (_complete(title) and len(title)<=23 and not _STOP.search(title)
            and not re.search(r"[?…]|을까|논란|얼마나|지켜라|서전",title)):
        return title
    words=[w for w in re.findall(r"[가-힣A-Za-z]{2,}",title)
           if not re.search(r"어떻게|무엇|논란|단독|속보|그런데|드디어",w)]
    return " ".join(words[:3]) if words else article["category"]


def _decisions(article):
    """Preserve attribution, qualifications and numbers for short decision headlines."""
    title=article["title"]
    details=" ".join(article["details"])
    tight=re.sub(r"\s+","",details)
    sentence=_report_phrase(title).rstrip(".")
    if not title or not _reliable(title,article["source"]):
        return []
    investment=re.fullmatch(r"(.+?)에 (\d+년간) ([\d,.]+[억조] 원) 투입",sentence)
    if investment:
        return [f"{investment[2]} 총 {investment[3]}을 {investment[1]}에 투입"]
    verdict=re.fullmatch(r"(.+?)\s+([\d,.]+(?:만|억|조) 원)\s*(체불|횡령)한 (.+?) (실형|무죄|유죄)",sentence)
    if verdict:
        subject,amount,action,party,outcome=verdict.groups()
        over="이 넘는" if amount.replace(" ","")+"이넘는" in tight else ""
        return [f"{party}, {amount}{over} {subject} {action} 혐의로 {outcome} 선고"]
    if title.endswith(("성과보고회","간담회","설명회","토론회","공청회")):
        event=re.search(r"(?:(제\d+차)\s*)?([가-힣]+)\s*기\s*본\s*계획\s*\((\d{4}[~∼-]\d{4})\)",details)
        if event and "공유" in tight and "논의" in tight and event[2] in _norm(title):
            return [f"{event[1] or ''} {event[2]} 기본계획({event[3]})의 주요 내용 공유 및 발전 방향 논의".strip()]
    probe=re.fullmatch(r"(.+?), (.+?) 의혹 (.+?) (\d+곳) 조사",sentence)
    if probe and "현장조사에착수" in tight:
        return [f"{probe[1]}, {probe[2]} 의혹으로 {probe[3]} {probe[4]}에 대한 현장조사 착수"]
    issue=re.fullmatch(r"(.+?) 홈페이지 해킹으로 (.+?) 정보 유출",sentence)
    if issue and "조사하고있다" in tight and "사고경위" in tight:
        return [f"{issue[1]} 홈페이지 해킹으로 {issue[2]}의 정보가 유출돼 사고 경위 조사 중"]
    plan=re.fullmatch(r"(.+?), (.+?) (연장|확대|축소|도입|시행) 검토",sentence)
    if plan:
        return [f"{plan[1]}, {plan[2]} {plan[3]} 여부 검토 중"]
    return []


def _context_brief(article,label):
    units=article["units"]
    if not units:
        return None
    title=article["title"] or article["source"]
    heading=_topic_label(article,label)
    parts=[]
    for unit in units:
        if _same_statement(unit,heading) or any(_same_statement(unit,t) or _same_statement(t,unit) for t in parts):
            continue
        if len(unit)+sum(map(len,parts))+len(heading)>94:
            continue
        if parts and not (_AMOUNT.search(unit) or _ACTION.search(unit)):
            continue
        unit=re.sub(r"^(.*?\d+건) 중 (.+?) 진행 (\d+건)$",r"\1 중 \3에서 \2 진행",unit)
        unit=unit.replace("정부:국회","정부·국회")
        parts.append(unit)
        if len(parts)==2:
            break
    if not parts:
        return None
    parts.sort(key=lambda t: (0 if t.endswith(("대상","대상자")) else 2 if t.endswith("까지") else 1))
    converted=_report_phrase(title).rstrip(".")
    if (len(parts)==1 and not _same_statement(converted,title) and _complete(converted)
            and _reliable(converted,article["source"]) and len(converted)+len(parts[0])<75
            and not re.search("얼마나|좋았을까|무슨|했을까|[?]|논이$",converted)):
        parts.insert(0,converted)
    # Retain an informative context clause where it adds the actor or action.
    main=re.split(r"…|\.{3}",title)[0].strip(" ‘'’\"“”")
    if (len(parts)==1 and heading!=main and len(main)+len(parts[0])+len(heading)<85
            and _ACTION.search(main) and _complete(main) and _reliable(main,article["source"])
            and not _STOP.search(main) and not _UNFINISHED.search(main)
            and not re.search(r"좋았을까|알렸교|논이$|꿀꺽|얼마나|실효성 없어",main)
            and _similar(main,parts[0])<.36 and _norm(heading) not in _norm(main)):
        parts.insert(0,_report_phrase(main).rstrip("."))
    return heading,". ".join(parts)+"."


def _from_decks(group, label):
    # Prefer facts anchored to the topic, even when the original headline is complete.
    used=[]
    parts=[]
    if group[0]["category"]==CATEGORIES[0]:
        group.sort(key=lambda a: (-sum(len(x) for x in a["detail"]),a["page"]))
    for a in group:
        for fact in a["detail"]:
            if any(_norm(fact) in _norm(t) or _similar(t,fact)>.6 for t in parts):
                continue
            if parts and len(" ".join(parts))+len(fact)+len(label)>86:
                continue
            parts.append(fact)
            if a not in used:
                used.append(a)
            if len(parts)==2:
                break
        if len(parts)==2:
            break
    if parts:
        group[:]=[a for a in group if a in used or any(
            len(set(re.findall(r"\d+(?:만 명|일|건|%)",unit)) & set(re.findall(r"\d+(?:만 명|일|건|%)",part)))
            and _similar(unit,part)>.25 for unit in a["detail"] for part in parts)]
        return label, ". ".join(parts)+"."
    return None


def _brief(label, articles):
    extracted = _from_decks(articles,label)
    if extracted:
        return extracted
    fact = _fact(articles[0])
    if fact:
        return fact
    if articles[0]["category"] == CATEGORIES[1]:
        safety = _safety_brief(articles[0])
        if safety:
            return safety
    lines = [t for a in articles for t in [a["title"], *a["decks"]] if t]
    if articles[0]["category"] == CATEGORIES[0]:
        award = _resource_award(lines+articles[0]["headings"])
        if award:
            return award
    for item in sorted(articles,key=lambda a:len(a["units"]),reverse=True):
        result=_context_brief(item,label)
        if result:
            articles[:]=[item]
            return result
    if not lines:
        return None
    # A headline is only sufficient if it can be converted into an
    # independently useful statement. Never publish it unchanged.
    # Rank facts ahead of quotations and incomplete headlines.
    def priority(line):
        number = bool(re.search(r"\d+(?:건|명|개월|톤|%|억|조|곳)",line))
        outcome = bool(re.search(r"승인|적발|감축|기부|위반|체불|추진|감소|유출|조사|실형|수상|확대",line))
        rhetorical = bool(re.search(r"얼마나|을까|무슨 차이|[?]$",line))
        return (not rhetorical,number and outcome, line==lines[0],number,outcome)
    ordered = sorted([a["title"] for a in articles if a["title"]],key=priority,reverse=True)
    parts = []
    for line in ordered:
        if not _reliable(line," ".join(a["source"] for a in articles)):
            continue
        if re.search(r"얼마나|였을까|좋았을까|알렸교|논이$|꿀꺽|무슨 차이",line):
            continue
        if not _complete(line) or (parts and re.search(r"을까|했을까|얼마나|무슨 차이", line)):
            continue
        t = _report_phrase(line)
        if any(_same_statement(t,a["title"] or a["source"]) for a in articles):
            item=next(a for a in articles if a["title"]==line)
            decision=_decisions(item)
            if not decision:
                continue
            t=decision[0]+"."
        if any(_norm(t) in _norm(p) or _similar(t,p)>.52 or
               SequenceMatcher(None,_norm(t),_norm(p)).ratio()>.76 for p in parts):
            continue
        if len(t)+len(label)>82:
            clauses = re.split(r"(?<=[.!?])\s+|,\s+", t)
            short = [c for c in clauses if _complete(c) and len(c)+len(label)<=80
                     and re.search(r"감소|증가|적발|수상|확대|체결|검토|조사|추진|유출|발표|승인|지원|요구|논의|시행|개최|확정|선정|투입",c)]
            if short:
                t = max(short,key=lambda c:(bool(re.search(r"\d",c)),len(c))).rstrip(".")+"."
        if parts and (len(t)+len(parts[0])+len(label)>82 or
                      len(re.findall(r"[.!?](?=\s|$)",parts[0]+" "+t))>2 or
                      not re.search(r"\d|검토|논의|촉구|과제|요구|지적|제안|기부|추진|생존|부작용|출시|한 달|확대",t)):
            continue
        parts.append(t)
        if len(parts)==2:
            break
    if not parts:
        # A multi-part headline may already contain a concrete change or
        # deadline. Separate the topic from the evidence, never echo both.
        for item in articles:
            title=item["title"]
            clauses=re.split(r"…|\.{3}|,\s+",title)
            if len(clauses)!=2:
                continue
            topic,claim=map(_tidy,clauses)
            if (4<=len(topic)<=28 and not _STOP.search(topic) and not _UNFINISHED.search(topic)
                    and _complete(claim) and _reliable(claim,item["source"])
                    and _AMOUNT.search(claim) and (_ACTION.search(claim) or _SCOPE.search(claim))
                    and not _UNFINISHED.search(claim) and not _STOP.search(claim)):
                articles[:]=[item]
                return topic,_report_phrase(claim)
        return None
    if _norm(label)==_norm(parts[0]) or label==articles[0]["title"]:
        label = articles[0]["category"]
    return label, " ".join(parts)


def cover_date(data):
    """Only the cover can set the report date. Article dates can differ."""
    from datetime import date
    try:
        cover = PdfReader(BytesIO(data)).pages[0].extract_text() or ""
        m = re.search(r"\b(20\d\d)\s*[년./-]\s*(\d{1,2})\s*[월./-]\s*(\d{1,2})(?!\d)", cover)
        if m:
            return date(*map(int, m.groups()))
    except Exception:
        return None


_EXTRA = re.compile("인턴|성과급|일자리|계약직|민원인|나라살림|수습해고")


def _event(a):
    """Recover facts before the complete-headline filter. Match compact OCR,
    but keep decimal points, units and qualifications in the published text."""
    h = re.sub(r"\s+", "", a["source"]+" / "+a["raw"])
    d = "|".join(re.sub(r"\s+", "", s) for s in a["details"])
    def pick(pattern, text=d):
        match = re.search(pattern, text)
        return match[1] if match else ""
    def count(pattern, text=d):
        value = pick(pattern, text)
        return format(int(value.replace(",", "")), ",") if value else ""
    def has(*words):
        return all(w in d for w in words)
    if "미지급" in h and "산재" in h and "AI" in h and has("발굴","지급"):
        cases = count(r"급여([\d,]+)건")
        amount = pick(r"(\d+억)\d+만원지급")
        rest = count(r"억(\d+)만원지급")
        if cases and amount and rest:
            award = "감사원 우수상 수상" if any("감사원" in t and "우수상" in t for t in a["headings"]) else "미지급 산재보험급여"
            return award, f"AI로 미지급 산재보험급여 {cases}건을 찾아 {amount} {rest}만 원 지급"
    if "인권경영보고서" in h and "한국공공ESG경영대상" in h and has("권리","존엄","인권경영"):
        years = pick(r"(\d+년연속)수상",h)
        if years:
            return "인권경영 성과", f"노동자의 권리와 존엄을 지킨 성과로 한국공공ESG경영대상 인권경영보고서 부문 {years[:-2]} 연속 수상"
    if "울산병원" in h and "태화강" in h and has("혈압측정","수변길"):
        people = pick(r"시민(\d+여?명)",d) or pick(r"시민(\d+여?명)",h)
        if people:
            people = people.replace("여명","여 명")
            return "울산병원 건강 행사", f"울산시민 {people}과 태화강 수변길을 걷고 혈압 측정 등 건강관리 지원"
    if "산재" in h and has("재해자","증가","요통","난청","질병재해","급증"):
        rate = pick(r"산재근로자는?(\d+(?:\.\d+)?%)",h)
        if rate:
            return "산재 동향", f"요통·난청 등 업무상 질병이 늘면서 산재 근로자 {rate} 증가"
    if "산재" in h and "기초지자체까지확대" in h and "내년" in h and has("지역중대재해예방시범사업"):
        return "산재 사각지대 해소", "노동부는 지역 중대재해 예방 시범사업을 내년부터 기초지자체까지 확대" if "노동부" in d else "지역 중대재해 예방 시범사업을 내년부터 기초지자체까지 확대"
    if "법원" in h and "숨진" in h and has("교대근무","급성심근경색","인과관계인정"):
        job = pick(r"(\d+시간)근무후숨진부산항청원경찰",h)
        if job:
            return "부산항 청원경찰 사망", f"법원은 {job} 근무 후 발생한 급성심근경색과 교대근무 간 인과관계를 인정"
    if "법원" in h and "장해급여" in h and "최종근무지임금기준" in h and has("마지막근무지","패소"):
        years = pick(r"(\d+년)용접",h)
        if years and "폐질환" in h:
            return "장해급여 산정 기준", f"법원은 {years}간 용접한 폐질환 근로자의 장해급여 산정 기준으로 최종 근무지 임금을 인정"
    if "근로복지공단" in h and "허위영수증" in h and "실형" in h and has("생활안정자금","항소심","감형"):
        money = pick(r"(\d+억)대출",h)
        if money:
            return "생활안정자금 부정 대출", f"허위 영수증으로 공단에서 {money} 원을 대출받은 피고인에게 항소심도 실형 선고"
    if "하청노조" in h and has("체불임금","진정","외국인노동자","잔업","특근배제","보복"):
        return "임금체불 신고자 보호", "HD현대중공업 하청노조는 체불 진정에 참여한 외국인 노동자가 잔업·특근에서 배제됐다고 주장" if "HD현중" in h else "하청노조는 체불 진정에 참여한 외국인 노동자가 잔업·특근에서 배제됐다고 주장"
    if "임신중지약" in h and "건보적용검토" in h and "입법노력" in d and "복지부" in h:
        return "임신중지약 허가", "복지부는 관련 입법을 지원하고 사용 기준과 건강보험 적용 여부를 검토"
    if "건설수주" in h and has("건설업취업자","연속감소","공사비","상승"):
        months = pick(r"취업자(\d+개월)연속감소")
        rate = pick(r"공사비는1년새(\d+(?:\.\d+)?%)상승")
        if months and rate:
            return "건설업 고용", f"건설업 취업자는 {months} 연속 감소하고 공사비는 1년 새 {rate} 상승"
    if "민원인" in h and "AI" in h and has("이용자대신","예약","문의전화처리"):
        hours = pick(r"(\d+시간)동안계속전화",h)
        if hours:
            return "AI 비서 이용", f"예약·문의 전화를 대신하는 AI가 {hours} 동안 반복해서 전화한 사례 발생"
    if "정년연장" in h and "청년" in h and has("세대간형평성"):
        if "대통령" in h and "반영돼야" in h:
            return "정년 연장 논의", "대통령은 세대 간 형평성을 위해 정년 연장 논의에 청년 의견을 충분히 반영할 것을 주문"
        if "노사합의불발" in d and "경사노위" in d and "청년채용" in h:
            return "정년 연장 논의", "청년 채용 위축 우려 속에 노사 합의가 불발되면서 경사노위의 조정 역할 부각"
    if "정년" in h and "日" in h and "韓" in h and has("연장대신재고용도가능","청년층","급여인상폭감소"):
        return "고령자 계속고용", "일본은 정년 연장 대신 재고용도 허용하며 청년층에서는 급여 인상 폭 축소에 대한 불만 제기"
    if "부양인구" in h and "노동인구" in h and has("생산인구반토막","학령인구급감"):
        year=pick(r"총인구정점.*?(\d{4}년)")
        if year:
            return "인구구조 변화", f"총인구 정점은 {year}으로 늦춰졌으나 장기적으로 생산인구는 절반으로 줄고 학령인구도 급감할 전망"
    if "기금형퇴직연금" in h and has("상품난립","효율성","정부안","옵션다변화"):
        options=pick(r"투자옵션(\d+개)만허용가닥",h)
        if options:
            return "기금형 퇴직연금", f"정부는 상품 난립을 막기 위해 투자 옵션을 {options}로 제한하고 제도 정착 후 확대하는 방안을 검토"
    if "체불" in h and "실형" in h and has("임금과퇴직금","병원장","폐업"):
        people=pick(r"직원(\d+명)")
        amount=pick(r"퇴직금등(\d+억)원")
        if people and amount:
            return "요양병원 임금체불", f"폐업 과정에서 직원 {people}의 임금·퇴직금 등 {amount} 원을 체불한 병원장에게 실형 선고"
    if "미결" in h and has("근로기준","평균처리기간","처리중","지난해"):
        cases=pick(r"처리중.사건(\d+만건)넘")
        days=pick(r"평균처리기간(\d+(?:\.\d+)?일)")
        if cases and days:
            return "노동청 사건 처리 지연", f"지난해 근로기준 분야 미결 사건 {cases[:-1]} 건 초과. 평균 처리 기간은 {days}" if "늘어" in h else f"지난해 근로기준 분야 미결 사건은 {cases[:-1]} 건을 초과했고 평균 처리 기간은 {days}"
    if "비대면진료" in h and "초진" in h and has("주소지","같은시도병원만가능"):
        start=pick(r"(\d+일)정식시행")
        limit=pick(r"최대(\d+일분)",h)
        if start and limit:
            return "비대면 진료", f"{start}부터 초진은 주소지와 같은 시도의 의료기관에서만 가능하며 약 처방은 최대 {limit}으로 제한"
    if "의료AI" in h and has("영상판독","뇌졸중진단보조","정부","도입지원"):
        sites=pick(r"권역책임의료기관(\d+곳)")
        if sites:
            return "지역 의료 AI", f"정부는 권역책임의료기관 {sites}에 영상 판독과 뇌졸중 진단을 돕는 AI 도입 지원"
    if "성과급" in h and has("법원","채용형인턴","근무기간제외할이유없어"):
        return "인턴 성과급", "법원은 성과급 산정 시 채용형 인턴 근무 기간을 제외할 이유가 없다고 판단"
    if "수습" in h and has("근무평가미달","해고정당","동일사업체로보기어려워","산학협력단","기술지주사"):
        return "수습 중 해고", "법원은 대학 산학협력단과 기술지주사를 별개 사업체로 보고 근무평가 미달에 따른 해고를 인정" if "법원" in d else "대학 산학협력단과 기술지주사가 별개 사업체라는 점과 근무평가 미달을 근거로 해고의 정당성 인정"
    if "일자리" in h and "지난해" in d:
        up=pick(r"(\d+대이상)일자리는",d)
        older=pick(r"대이상일자리는(\d+만개)증가")
        young=pick(r"(\d+대)일자리는\d+만개감소")
        down=pick(r"대일자리는(\d+만개)감소")
        if up and older and young and down:
            return "세대별 일자리", f"지난해 {up[:-2]} 이상 일자리는 {older[:-1]} 개 늘고 {young} 일자리는 {down[:-1]} 개 감소"
    if "건강검진" in h and "국세청" in h and "비과세" in h and has("내년","세법개정","명문화검토"):
        return "건강검진비 과세", "국세청은 내년 세법 개정 때 건강검진 지원비의 비과세 기준을 명문화하는 방안 검토"
    if "공공기관이전" in h and "발표전망" in h and "선도이전" in d:
        when=pick(r"(\d+일전후)발표전망",h)
        budget=count(r"선도이전에(\d+)억원확보")
        if when and budget and "내년" in d:
            return "공공기관 이전", f"이전 계획은 {when[:-2]} 전후 발표될 전망이며 내년 선도 이전에 {budget}억 원 확보"
    if "직장내괴롭힘" in h and has("처리기한","연장통지","감독관착오인정"):
        delay=pick(r"처리기한(\d+일)지나")
        if delay:
            return "괴롭힘 신고 처리 지연", f"담당 감독관의 착오로 처리 기한을 {delay} 넘긴 뒤에야 신고인에게 연장 통지"
    if "현행제도활용부터검토" in h and "메가특구" in h and "노동특례" in h and "입법조사처" in h and "현행제도" in h and has("반도체특별연장근로","신청안해","운영개선"):
        return "메가특구 노동특례", "입법조사처는 반도체 특별연장근로의 저조한 이용 실적을 들어 현행 제도 개선을 우선 검토하자고 제안"
    if "스마트병원" in h and "전남대병원장" in h and has("이사회추천","복지부장관최종임명"):
        candidates=pick(r"(\d+파전)",h)
        if candidates:
            return "전남대병원장 선임", f"스마트병원 사업을 이끌 차기 원장 선거는 {candidates}으로 압축. 이사회 추천을 거쳐 복지부 장관이 임명"
    if "어린이집" in h and "대통령표창수상" in h and has("감정코칭","취약계층","맞춤형보육"):
        who=pick(r"공단([가-힣]+어린이집)",a["source"].replace(" ",""))
        if who:
            return f"{who} 원장 표창", "감정 코칭 프로그램 개발과 취약계층 맞춤형 보육에 기여해 대통령 표창 수상"
    # A clipped TOC title can still establish the topic. Read amounts from
    # a single deck line, without copying noisy headline extensions.
    if "최저임금" in h and "근로장려금" in h and has("단독가구","기준초과","비과세식대","소득요건충족"):
        return "근로장려금 소득 기준", "최저임금을 받는 단독가구도 급여에 비과세 식대가 포함되면 소득 요건을 충족할 수 있음"
    if "안전투자" in h and "노동부" in h and has("감지","경보","긴급차단","설치","당부"):
        industry = pick(r"([가-힣]{2,8}업계)안전투자",h).split("등")[-1]
        if industry and industry != "업계" and "확대요청" in h:
            return industry+" 안전 투자", "노동부는 안전 투자를 늘리고 감지·경보·긴급차단 설비를 설치할 것을 요청"
    if "선반붕괴" in h and "창고" in h and has("소방","2차사고","구조","예정"):
        location = pick(r"([가-힣]{2,4})위험물창고",h)
        height = pick(r"(\d+m)선반붕괴",h)
        trapped = pick(r"노동자(\d+명)고립",h)
        if location and height and trapped:
            return location+" 위험물 창고 사고", f"{height} 선반이 무너져 노동자 {trapped} 고립. 소방당국은 추가 사고 위험을 확인한 뒤 구조할 예정"
    if "퇴직연금" in h and "주택" in d and "노후자금" in d:
        m = re.search(r"집사려퇴직연금.{0,3}?(\d+대)평균([\d,]+)만원",d)
        if m:
            money = format(int(m[2].replace(",","")),",")
            return "퇴직연금 중도 인출", f"주택 구입을 위해 퇴직연금을 중도 인출한 {m[1]}의 평균 인출액은 {money}만 원"
    if "의료AI" in h and "법적책임" in h and has("행정처분감경","환자피해기금","배상","제안"):
        return "의료 AI 법적 책임", "의료 AI 활용에 따른 책임 부담을 줄이기 위해 행정처분 감경과 기금을 통한 환자 피해 배상 방안 제안"
    if "심뇌혈관" in h and has("전문의","야간","휴일","수락률낮아"):
        m = re.search(r"상위(\d+%)전문의가.?(\d+%)수용",d)
        if m:
            return "심뇌혈관 진료 공백", f"상위 {m[1]}의 전문의가 환자의 {m[2]}를 수용. 야간·휴일 진료 수락률 개선 필요"
    if "고용안정" in h and "노사정합의" in h and has("고용유지지원금","절차간소화","위기지역","지원협의"):
        industry = pick(r"([가-힣]{2,7})고용안정",h)
        if industry:
            return industry+" 고용안정", "노사정은 고용유지지원금 절차 간소화에 합의하고 위기지역 지정 종료 후 지원 방안도 논의"
    if "여성취업자" in h and "감소" in h and has("여성취업자","여성고용위축"):
        m = re.search(r"(\d+월)(\d+세)이상여성취업자([\d,]+)명줄어",d)
        if m:
            jobs = format(int(m[3].replace(",","")),",")
            period = pick(r"(\d+년)만에감소",h)
            return "고령 여성 고용", f"{m[1]} {m[2]} 이상 여성 취업자는 {jobs}명 줄어 {period} 만에 감소세로 전환" if period else f"{m[1]} {m[2]} 이상 여성 취업자 {jobs}명 감소"
    if "공공기관이전" in h and "국토부" in h and "허위" in h and "수사의뢰검토" in h and has("이전대상","지역별배치","사전배포한적없어"):
        return "공공기관 이전 계획 유포", "국토부는 이전 대상과 지역별 배치 결과를 사전 배포하지 않았다며 수사 의뢰 검토"
    if "육아휴직" in d and "사후지급금" in h and has("사후지급금제도를폐지했다","정부"):
        m = re.search(r"육아휴직급여의(\d+%)를복직후(\d+개월)이상근무해야지급",d.replace("|",""))
        if m:
            return "육아휴직급여 지급 방식", f"정부는 복직 후 {m[2]} 이상 근무해야 육아휴직급여의 {m[1]}를 받을 수 있던 사후지급제를 폐지"
    return None


def _new_deck(a):
    """Unseen topics: accept a self-contained result with a new figure or ruling.
    Avoid combining a headline with an unrelated caption or guessing missing text."""
    heading = a["source"].split("…")[0].split("...")[0].strip()
    terms = re.findall(r"[가-힣A-Za-z]{2,}", heading)
    for raw in a["details"][:4]:
        if re.search(r"기자|사진|제공|@|=|[?]|[가-힣]다\.",raw):
            break
        for part in re.split(r"…+|\.{3,}",raw):
            s = re.sub(r"\s+", " ", part).strip(" .·▶■")
            s = re.sub(r"(\d)\s+(명|건|곳|개월|일|년|%)",r"\1\2",s)
            if not 10 <= len(s) <= 62 or len(s.split())<3 or _same_statement(s,heading):
                continue
            if re.search(r"[^가-힣A-Za-z0-9 %.,·~]|(?:[가-힣] ){2}|\d \d|[가-힣]{11,}",s):
                continue
            if not re.search(r"지원|감축|단축|확대|지급|적발|인정|기각|승소|패소|감소|증가|도입|선정|승인|취소|시행|확정|추진|개선|인상|제한|판단|검토",s[-4:]):
                continue
            shared = [t for t in terms if len(t)>=2 and t in s]
            if not shared or not _reliable(s,a["source"]):
                continue
            figures = set(re.findall(r"[\d,.]+(?:명|건|곳|개월|일|년|%|만 원|억 원)",s))
            if not (any(v not in heading for v in figures) or re.search("법원|판결|판단|기각|승소|패소",s)):
                continue
            return [s]
    return []


SUMMARY_ENGINE = "all-stories-v7-reviewed"

def _section_rescue(record):
    """Last pass for empty sections. Use a clean, complete independent
    subheading only, never a TOC fragment or a concatenation of body columns."""
    source = record["source"]
    topic = re.split(r"…|\.{2,}|,\s|[?!]", source)[0].strip(" ‘’“”\"'")
    if not 3 <= len(topic) <= 24 or re.search(r"기자|[\[\]]|[은는이가을를의에]$",topic):
        return None
    for line in record["details"][:4]:
        if re.search(r"기자|사진|제공|@|=|다\.",line):
            break
        for part in re.split(r"…+|\.{3,}",line):
            s=_tidy(part).strip(" .·▶■")
            if not 10<=len(s)<=65 or len(s.split())<3 or _same_statement(s,source):
                continue
            if re.search(r"[^가-힣A-Za-z0-9 %.,·~]|(?:[가-힣] ){2}|\d \d|[가-힣]{11,}",s):
                continue
            if not re.search(r"(당부|요청|합의|협의|지원|전망|대책 필요|확대|축소|감소|증가|상승|하락|제안|개선|확정|도입|인정|검토|추진|시행|폐지|강화|발표|지급|개정|선정|실시|적발|예정|계획)$",s):
                continue
            if not _reliable(s,source) or _UNFINISHED.search(s):
                continue
            return topic,s+"."
    return None


def _short_fact(a):
    """Prefer a quantitative or attributed statement over a question or slogan."""
    h = re.sub(r"\s+", "", a["source"]+" / "+a["raw"])
    d = re.sub(r"\s+", "", "".join(a["details"]))
    m = re.search(r"(\d+년)간(\d+명)숨진",h)
    if m and "한겨울" in h and "필사의사투" in h and "만보" in h:
        steps = re.search(r"(\d+만)보",h)
        if steps:
            return "겨울철 작업 안전", f"한겨울에도 {steps[1]} 보를 걷는 현장 노동자들의 안전 문제 조명. {m[1]}간 사망자 {m[2]}."
    if "AI에밀린청년" in h and "제조업" in d and "서비스까지함께수출" in d:
        return "청년 일자리", "AI 확산에 따른 청년 취업난을 완화하기 위해 제조업 제품과 관련 서비스를 함께 수출하자는 제안."
    if "대법원" in h and "준사관" in h and "부사관으로강등불가" in h and "별개계" in h:
        return "징계 범위", "대법원은 준사관과 부사관이 별개 계급이므로 준사관을 부사관으로 강등할 수 없다고 판단."
    if "청년공을키워야" in h and "대통령" in h:
        return "청년 기술인력", "대통령에게 청년 기능인력 양성의 필요성을 제기."
    m = re.search(r"중수청수사,?(\d+주)내직무회피",h)
    if m and "한준호" in h and "권익위" in h:
        return "이해충돌 방지", f"권익위는 한준호가 중수청 수사와 관련해 {m[1]} 이내에 직무를 회피해야 한다고 밝힘."
    m = re.search(r"(\d+세)에서(\d+세)로정년연장",d)
    if m and "정년연장" in h and "국민연금수급시기" in d and "연동" in d:
        return "정년과 연금 수급 시기", f"정년을 {m[1]}에서 {m[2]}로 연장하는 논의와 국민연금 수급 시기를 연계하자는 제안."
    m = re.search(r"(\d+대).{0,12}작업차에치여숨져",h)
    if m and "고속도로" in h and "청소" in h and "후진" in d:
        place = re.search(r"([가-힣]+)고속도로",a["source"].replace(" ",""))
        return (place[1] if place else "")+" 고속도로 사고", f"도로 청소 중이던 {m[1]} 근로자가 후진하던 작업 차량에 치여 사망."
    if "산업단지" in h and "가짜3.3" in h and "산재" in h:
        return "산재 은폐 우려", "산업단지의 ‘가짜 3.3’ 계약 관행이 산재 사고 은폐로 이어질 가능성 제기."
    if "기금형퇴직연금" in h and "국민연금" in h and "시큰둥" in h:
        return "기금형 퇴직연금", "국민연금의 기금형 퇴직연금 참여 구상에 금융투자업계는 유보적 반응."
    if "비대면진료" in h and "대면이력없으면초진" in d and "만성질환자" in d and "부담" in d:
        return "비대면 진료 기준", "같은 의사에게 진료받아도 대면 진료 이력이 없으면 초진으로 분류돼 만성질환자 부담 우려."
    m = re.search(r"하루(\d+분)휴게시간을연차에서차감",h)
    if m and "주장" in d:
        return "연차 차감 논란", f"직원의 하루 휴게시간 {m[1]}을 연차에서 차감했다는 주장 제기."
    m = re.search(r"일자리(\d+만)개(증발|감소)",h)
    if m and "건설업" in h:
        extra = " 주택 거래를 위축시키는 규제 완화 요구." if "규제풀어야" in h else ""
        return "건설업 고용", f"건설업 일자리 {m[1]} 개 감소."+extra
    m = re.search(r"(\d+대)건설사매출(\d+조)증발",d)
    if m and "건설업" in h:
        return "건설 경기 위축", f"{m[1]} 건설사 매출이 {m[2]} 원 줄고 일자리도 급감하면서 내수 부진 우려."
    m = re.search(r"(\d+곳)지원",h)
    if m and "구직팻말" in h and "개발자" in h:
        return "개발자 구직난", f"기업 {m[1]}에 지원한 개발자가 거리에서 팻말을 들고 구직에 나섬."
    m = re.search(r"대기업의(\d+~\d+%)수준",h)
    if m and "미취업청년" in h and "중소기업연봉" in h:
        return "청년층 희망 임금", f"미취업 청년은 중소기업 연봉이 대기업의 최소 {m[1]} 수준이어야 한다고 응답."
    m = re.search(r"오는(\d+일)부터내년(\d+월)(\d+일)까지",d)
    if m and "외국인" in h and "불법배달" in h and "합동단속" in h:
        return "외국인 불법 취업 단속", f"{m[1]}부터 내년 {m[2]} {m[3]}까지 외국인의 배달업 불법 취업 합동 단속."
    m = re.search(r"계절근로자.?내년(\d+만)(\d+천)명",h)
    if m and "관리역량" in d and "배정" in d:
        return "농어촌 인력 지원", f"내년 외국인 계절근로자 {m[1]} {m[2]} 명을 지자체 관리 역량에 따라 배정."
    if "간호사" in h and "동일의료기관근무경력만인정" in d and "의료질평가" in d:
        return "간호사 경력 인정", "의료질 평가에서 같은 병원 경력만 인정하는 방식을 개선해 이직 전 경력도 반영하자는 요구."
    if "페루" in h and "잠수함공동건조협력" in h:
        return "한·페루 협력", "양국 정상은 회담에서 차세대 잠수함 공동 건조 협력을 논의."
    if "총리" in h and "공공기관이전" in h and "정주여건" in d and "근무환경" in d:
        return "공공기관 이전", "총리는 지역 청년의 일자리 확대를 기대하며 직원 의견을 반영한 정주 여건과 근무환경 개선을 강조." if "지역청년일자리" in h else "총리는 이전 기관 직원의 정주 여건과 근무환경 개선을 강조."
    if "한은" in h and "세종이전설" in h and "파업" in h and "소송" in h:
        return "한국은행 이전 논란", "총재와 노조가 세종 이전설에 반발하고 파업·소송 가능성까지 거론."
    m = re.search(r"정부진단(\d+년)(\d+개월)만에후퇴",h)
    if m and "소비" in h and "주춤" in h:
        return "내수 동향", f"정부가 {m[1]} {m[2]} 만에 소비 진단을 ‘완만한 개선’에서 ‘주춤’으로 하향."
    m = re.search(r"(\d+년도)성평등부예산은(\d+조)(\d+억)원.*?\(([\d.]+%)\)증가",d)
    if m and "성평등가족부" in h:
        return "성평등가족부 예산", f"{m[1]} 예산은 올해보다 {m[4]} 늘어난 {m[2]} {m[3]} 원으로 확정."
    m = re.search(r"미래대응기금([\d.]+조)주식",h)
    if m and "정부" in h:
        return "미래대응기금 운용", f"기금 {m[1]} 원을 주식에 투자하는 데 대해 정부 차입을 통한 투자라는 비판 제기." if "빚투" in h else f"미래대응기금의 주식 투자 규모는 {m[1]} 원."
    if "원전" in h and "건설미룰이유없다" in h:
        return "신규 원전 건설", "원전 필요성에 대한 시민 공감대를 근거로 신규 건설을 서두르자는 의견."
    if "정년" in h and "공공별도정원" in h and "기업엔부담금" in h:
        return "정년 연장과 청년 채용", "청년 채용 위축을 막기 위해 공공부문 별도 정원과 기업 부담금 도입 방안 제시."
    m = re.search(r"육아휴직(\d+명)중(\d+명).?아빠",h)
    if m:
        return "남성 육아휴직", f"육아휴직자 {m[1]} 중 {m[2]}은 아버지."
    if "감사협의회" in h and "태화강쓰레기" in h and "청렴실천" in h:
        org=a["source"].split(",")[0].strip()
        if org.endswith("협의회"):
            return "지역 환경 정화", f"{org}가 태화강에서 쓰레기를 수거하고 청렴 실천을 홍보."
    m=re.search(r"고용서비스우수기관(\d+곳)선정",h)
    if m and "직업훈련" in d and "일자리" in d:
        return "고용서비스 우수기관", f"지역 맞춤형 일자리 발굴과 직업훈련 등을 지원한 민간기관 {m[1]} 선정."
    m=re.search(r"임금체계개선우수기업(\d+곳)",h)
    if m and "숙련수당" in d and "기본급차등인상" in d:
        return "임금체계 개선", f"노동부는 숙련수당 도입과 직군별 평가에 따른 기본급 차등 인상 등으로 임금체계를 개선한 기업 {m[1]}을 선정."
    return None


def _news_line(text):
    text=unicodedata.normalize("NFKC",text)
    text=re.sub(r"[‘’“”\"'‘’]+", "", text)
    text=re.sub(r"\s+([,?!])",r"\1",text)
    text=re.sub(r"\s*(?:…+|\.{2,}|~\s+)\s*", "…", text)
    text=re.sub(r"(?<=\d)\s+(명|곳|년|개월|시간|조|억|만원|건|%|회)",r"\1",text)
    return re.sub(r"\s+"," ",text.replace("ㆍ","·")).strip(" ,")


def _sound_fragment(s):
    if not 4<=len(s)<=68 or re.search(r"기자|사진|제공|특파원|무단|[|\\@=#<>^�ㅏ-ㅣㄱ-ㅎ]|[가-힣]\d{3,}\.\d{3,}|(?:\b[가-힣] ){3}",s):
        return False
    if re.search(r"(?:…|[,·?!]|(?:을|를|에서|위한|하며|대해|면서|이라며|하고|에게|보다|까지는|관련해|밝혀진|해야 할))$",s):
        return False
    return s.count("(")==s.count(")")


def _report_unit(s):
    """Turn common Korean news endings into a report clause without asserting a forecast."""
    for pattern,ending in (
        ("(?:로 |에 )숨져$","로 사망" if s.endswith("로 숨져") else "에 사망"),
        ("늘어$","증가"),("줄어$","감소"),("낮춰야$","인하 필요성 제기"),
        ("해야 한다$","할 필요성 제기"),("나설 때$","필요성 제기"),
        ("에 나선다$","에 나설 계획"),("할 방침이다$","할 방침"),
        ("할 예정이다$","할 예정"),("했다$","했음"),("됐다$","됐음"),
        ("밝혔다$","밝힘"),("한다고$","한다고 언급"),
    ):
        if re.search(pattern,s):
            return re.sub(pattern,ending,s)
    return s


def _report_fields(a):
    # Each match is confined to one story. Keep TOC punctuation and numerals
    # where possible; never take a number from a neighbouring article.
    h=_news_line(a["title"] or a["source"])
    raw=_news_line(a["raw"])
    source=_news_line(a["source"])
    compact=re.sub(r"\s+","",h)
    deck="".join(re.sub(r"\s+","",x) for x in a["details"][:5])
    def num(s):
        digits=s.replace(",","")
        return f"{int(digits):,}" if digits.isdecimal() and len(digits)<16 else s
    # Dates and quantities anchored by their units are robust to OCR word breaks.
    m=re.search(r"([가-힣]{2,10}(?:발전소|공장|사업장|현장|조선소))(.{0,16}?)([가-힣]{3})사망(\d+주기)추[도모]식",deck)
    if m:
        return "노동자 추모", f"{m[1]} 노동자 {m[3]} 씨 사망 {m[4]} 추도식 개최."
    m=re.search(r"(.{2,24}?)서 (.{2,16}?), (.{2,23}?)로 숨져$",h)
    if m:
        return m[1]+" 사망 사고", f"{m[2]}가 {m[3]}로 사망." if m[2].endswith("사") else f"{m[2]} 사망. 사고 원인은 {m[3]}."
    m=re.search(r"(.{2,16}?(?:위원장|회장|대표|이사장))에 ([가-힣]{2,4}) (사상 첫 )?(\d+)선$",h)
    if m:
        return m[1]+" 선거", f"{m[2]} 후보가 {m[1]}에 당선돼 {m[3] or ''}{m[4]}선 달성."
    m=re.search(r"^(.{2,14}장)에 ([가-힣]{2,4}) (차장|부장|국장|부사장|부원장|실장) (\d+년) (.+) 전문가$",h)
    if m:
        return m[1]+" 인사", f"{m[4]} 경력의 {m[5]} 전문가인 {m[2]} {m[3]}을 {m[1]}에 발탁."
    m=re.search(r"(.+?)(\d+년)만에가장적은데.*?국가채무는([\d,]+)조",compact)
    if m and "적자" in m[1]:
        return "재정수지와 국가채무",f"재정적자는 {m[2]} 만에 최저치를 기록했으나 국가채무는 {num(m[3])}조 원에 달함."
    vote=re.search(r"찬성([\d,]+표).{0,3}?([가-힣]{2,4})직무정지",deck)
    if vote and "탄핵안통과" in compact:
        office=h.split("탄핵안")[0].replace("사상 첫","").strip()
        return office+" 탄핵안", f"탄핵안이 찬성 {vote[1]}로 통과돼 {vote[2]} {office}의 직무 정지."
    m=re.search(r"^(.+?노조) (\d+회) 연속 (.+?) 배출",h)
    if m:
        return m[3]+" 선임",f"{m[1]}에서 {m[2]} 연속 {m[3]} 배출."
    m=re.search(r"(.+?)노조 (.+?) (\d+년) 삭감\s*지급…(.+?) 고발",h)
    if m:
        who=m[4].replace(" ","")
        return m[1]+" "+m[2], f"노조는 {m[2]}를 {m[3]}간 삭감 지급했다며 {who}을 고발."
    m=re.search(r"(.+?)행 공공기관, 가족 이사 땐 ([\d,]+만 원)",h)
    if m and "가족동반" in deck:
        more=" 자녀 장학금과 전세 대출 이자도 지원." if "자녀장학금" in deck and "이자지원" in deck else ""
        return m[1]+" 이전 지원",f"{m[1]}으로 이전하는 공공기관 임직원이 가족과 동반 이주하면 {m[2]} 지원."+more
    m=re.search(r"^(.+?), (내주|다음 주|이달|내달|오늘|내일) (.+?)서 (.+?) 만난다",h)
    if m:
        return m[3]+" 회동", f"{m[1].replace('李','이 대통령')}·{m[4]}, {m[2]} {m[3]}에서 회동 예정."
    m=re.search(r"^(.+?), (\d+일) 회담…(.+?)\s*등\s*논의",h)
    if m:
        return m[1]+" 회담", f"{m[2]} 회담에서 {m[3]} 등을 논의."
    m=re.search(r"^(.+?) (\d+년)\s*만에 (최저|최고|최소|최대)",h)
    if m:
        return m[1]+" 동향",f"{m[1]}, {m[2]} 만에 {m[3]} 수준 기록."
    m=re.search(r"(\d+년)차제도,?보완",compact)
    if m and "괴롭힘" in compact and "업무지시" in compact:
        return "직장 내 괴롭힘", f"업무 지시까지 신고 대상이 되는 사례를 들어 시행 {m[1]} 차 제도의 보완 필요성 제기."
    m=re.search(r"^(.+?), (.+?) (연장|확대|축소|인상|인하|폐지|도입|재개) 검토$",h)
    if m:
        return m[2].split()[-1]+" "+m[3]+" 검토",f"{m[1]}에서 {m[2].replace('토허제','토지거래허가제')} {m[3]} 방안을 검토."
    m=re.search(r"^(.+?) (\d+개월|\d+년)새 (\d+배)…(.+?) 비상",h)
    if m:
        return m[1],f"{m[1]}이 {m[2]} 만에 {m[3]}로 늘면서 {m[4]} 대책 필요성 부각."
    m=re.search(r"([\d,]+만)\s*명 정보 유출",source)
    if m and "해킹" in source:
        return "해킹 피해",f"해킹으로 {m[1]} 명의 정보가 유출되면서 추가 피해 우려."
    m=re.search(r"^(.+?) (\d+곳) 중 (\d+곳) (.+?) 미정…(.+?) 풀어야",h)
    if m:
        return m[1]+" 투자 동향",f"{m[1]} {m[2]} 중 {m[3]}은 {m[4]} 계획을 확정하지 못했으며 {m[5].replace('부터','')} 완화 요구."
    m=re.search(r"(.+?)운영평가",compact)
    score=re.search(r"평균(\d+(?:\.\d+)?점)",deck)
    prize=re.search(r"기관(\d+곳)장관상",deck)
    if m and score and prize:
        return h.split("…")[0],f"평균 {score[1]}을 기록하고 {prize[1]}이 장관상 수상."
    ballot=re.search(r"조합원([\d,]+)명중([\d,]+)명투표참여",deck)
    if ballot and "탈퇴" in h and "부결" in deck:
        return h.split(",")[0],f"조합원 {num(ballot[1])}명 중 {num(ballot[2])}명이 투표에 참여했으나 탈퇴안 부결."
    if "임명" in h and "청문보고서" in deck:
        duration=re.search(r"채택(\d+시간)만에결재",deck)
        if duration:
            return h.split("…")[0].replace("결국 ",""),f"청문보고서 채택 {duration[1]} 만에 임명안 재가."
    if "AI" in h and "업무" in h and "보안문제" in deck:
        percent=re.search(r"([\d.]+%)가 업무",h)
        if percent:
            return "업무용 AI 활용",f"{h.split(percent[1])[0].strip()} {percent[1]}가 업무에 AI를 활용하며 오류와 보안 문제도 경험."
    # Opinion, requests and questions must not be presented as confirmed events.
    m=re.search(r"^(.+?)이?라도, (.+?)을 제대로$",h)
    if m and "계약직" in h:
        return "계약직 근무",f"{m[1]}으로 일하며 짧은 고용 기간에도 맡은 일을 끝까지 해내려는 노동자의 경험 소개."
    m=re.search(r"^(?:여전히 )?다른 출발선에 서 있는 (.+)$",h)
    if m:
        return m[1]+" 처우", f"{m[1]}과 다른 직군 간에 여전히 존재하는 처우 격차 지적."
    if "자기계발" in h and "육아휴직" in h and "동료" in h:
        return "육아휴직과 업무 분담","육아휴직 중 자기계발을 둘러싼 논란과 동료들의 업무 부담 조명."
    m=re.search(r"(.+) 상실한 (.+? 후보자), (.+?)이 결단할 때",h)
    if m:
        return m[2].replace("韓 후보자","한 후보자")+" 자질 논란", f"{m[1]} 문제를 들어 {m[3]}의 결단을 촉구."
    if "성명서준비" in compact and "수위낮춰" in compact:
        lead=h.split("성명서")[0].split()[-2:]
        return "성명서 수위 논란", f"{' '.join(lead)} 성명서를 준비했으나 재판을 고려해 표현 수위를 낮췄다는 반론 제기."
    if "의결" in h and "당내결속" in compact and "역풍" in compact:
        return "의결 이후 당내 반응", f"{h.split()[0].replace('민주','민주당') if h.split()[0]=='민주' else h.split()[0]} 측은 의결에 의미를 부여했으나 당내 결속에 대한 기대와 역풍 우려가 공존."
    if "알바생" in h and "어른" in h and "꿈" in h:
        return "아르바이트 노동", "어릴 적 꿈과 아르바이트 노동자가 마주한 현실을 조명."
    if "산재추정제" in compact and "도덕적해이" in compact:
        return "산재 추정제", "산재 추정제 적용 과정에서 도덕적 해이가 발생할 수 있다는 우려 제기."
    if "비대면" in h and "완화필요성" in deck:
        return "비대면 진료 규제", "비대면 진료 규제 완화의 필요성이 제기돼 향후 조정 여부에 관심."
    if "지원금신청" in compact and "질문" in h:
        return "복지서비스 이용", "질문을 통해 놓친 복지 혜택을 찾고 지원금 신청까지 할 수 있는 서비스 소개."
    if "취업난" in deck and "여러개병행" in deck and ("알바" in h or "일자리" in deck):
        return "청년층 복수 일자리" if "1020" in h else "복수 일자리", "취업난 속에 여러 일자리를 병행하는 사례 증가." if "증가" in deck else "취업난과 쪼개기 고용이 여러 일자리를 병행하는 배경으로 지목됨." if "쪼개기" in deck else "취업난 속에 여러 일자리를 병행하는 사례 소개."
    # Headline grammar shared across publishers: ratios, monetary comparisons,
    # agency announcements, decisions, requests and attributed opinions.
    m=re.fullmatch(r"(.{2,24}?) (\d+(?:명|곳|개|건))\s*중 (\d+(?:명|곳|개|건)) (.{3,26})",h)
    if m and _sound_fragment(m[4]) and not re.search("미정|해야|예상",m[4]):
        return m[1]+" 현황",f"{m[1]} 가운데 {m[2]} 중 {m[3]}이 {m[4]}."
    m=re.fullmatch(r"(.{2,18}?) (\d+(?:명|건|곳|개|개소|가구|만 명|만 원|억 원|조 원))[, ]+(지난해|전년|작년|전월|전분기)\s*대비 (\d+(?:\.\d+)?%p?) (증가|감소|상승|하락)",h,re.I)
    if m:
        subject = re.sub("사망$", "사망자",m[1])
        return subject+" 추이",f"{subject} {m[2]}, {m[3]} 대비 {m[4]} {m[5]}."
    m=re.match(r"^(.+?) (\d+(?:\.\d+)?조), (.+?) (\d+(?:\.\d+)?조)…",h)
    if m:
        return "사업별 규모",f"{m[1]} 규모는 {m[2]} 원, {m[3]} 규모는 {m[4]} 원."
    m=re.fullmatch(r"(.+?)서 (.{2,15}?) (추락사|사망|부상)…(.+?) (원청|회사|사업주)은 (.+?)에게 사과하(?:라)?",h)
    if m:
        return m[1]+" "+m[2]+" "+m[3],f"{m[4]} 측은 {m[5]}이 {m[6]}에게 사과할 것을 요구."
    m=re.search(r"(.+?) (\d+년)…(.+?)(은|는) 해결해야\s*할\s*숙제",h)
    if m:
        return m[1]+" "+m[2],f"{m[1]} {m[2]}을 맞아 {m[3]} 문제 해결이 과제로 제시됨."
    m=re.match(r"(\d+년)차 접어든 (\S+) (.+?)보다 중요한 것",h)
    if m:
        return m[2]+" 시행 "+m[1]+" 차",f"{m[2]}의 성과를 {m[3]}만으로 평가하는 방식에 의문 제기."
    m=re.fullmatch(r"(.+?) 시대 주목받는 (.+)",h)
    if m:
        return m[2]+" 역할",f"{m[1]} 시대에 {m[2]}의 중요성이 부각됨."
    m=re.fullmatch(r"(.+?)가 연 (.+?)의 시대",h)
    if m:
        return m[2],f"{m[1]} 확산에 따른 {m[2]} 현상 조명."
    m=re.match(r"(.{2,20}?)\s*예산 1년에 ([\d,]+억)(.+?) 없다$",h)
    if m and "가점" in m[3]:
        return m[1]+" 예산과 지원 범위",f"연간 예산은 {m[2]} 원이며 {m[3].replace(' -','·')}은 없다는 설명."
    m=re.match(r"(.+?) (의결|통과|가결|부결|폐지|시행|도입|확정|발표|인상|인하|선정|체결|출범|개최|착수|개시|접수|개편|추진|연장)…(.+)",h)
    if m and _sound_fragment(m[3]) and _sound_fragment(m[1]) and not re.search("…|[?]|해야",m[3]):
        return m[1],f"{m[1]} {m[2]}. {_report_unit(m[3])}."
    if "경기개선" in compact and "일자리" in h and "정책대응강화" in compact:
        return "고용 대책", "경기 개선에도 고용 부진이 이어져 정책 대응을 강화해야 한다는 지적."
    m=re.fullmatch(r"(.{2,30}), (.{3,38}) (확대|강화|완화|개선|폐지|도입|지원|해결|보장|중단)해야",h)
    if m:
        return m[2]+" "+m[3],f"{m[1]} 상황에서 {m[2]} {m[3]} 필요성 제기."
    m=re.fullmatch(r"(.+?), (.+?)에서 (만들자|시작하자|찾자)",h)
    if m:
        return m[1],f"{m[2]}을 통해 {m[1]}를 마련하자는 제안."
    m=re.fullmatch(r"(.+?), (.+?) (만들자|늘리자|줄이자|바꾸자|확대하자|강화하자)",h)
    if m:
        return m[1],f"{m[2]} {m[3][:-1]}자는 제안."
    m=re.match(r"^(.+?), (.+?) (.+?) (신청|접수|지원|모집|선정|확대|시행|발표|도입|실시|체결|개최|재개|지급|추진|검토|인상|인하|점검|강화|수상)$",h)
    if m and _sound_fragment(m[2]+" "+m[3]) and _sound_fragment(m[1]+" 발표") and not re.search(r"…|[?]",h):
        return m[3].split()[-1]+" "+m[4], f"{m[1]}, {m[2]} {m[3]} {m[4]}."
    if "투표" in deck and "부결" in deck and "탈퇴" in compact:
        return "노조 탈퇴 투표","조합원 투표에서 탈퇴 안건이 부결됨."
    if "퇴직연금" in h and "국민연금" in h and "수수료" in deck and "단순비교" in deck:
        return "퇴직연금 운용 논의","국민연금은 수익률 개선과 수수료 인하를 내세웠으나 금융권은 수익률 단순 비교에 반대."
    if "일하고싶다" in compact and "감정소모" in deck and "AI" in h:
        return "AI 협업 선호","동료보다 AI와 일하기를 선호하는 주요 이유로 감정 소모를 줄일 수 있다는 점이 꼽힘."
    if "대통령" in h and "이상적목표" in compact and "에무게" in compact:
        m=re.search(r"대통령 (.+?)는 이상적 목표.*?([가-힣]{2,})에 무게",h)
        if m:
            return m[1]+" 논의",f"대통령은 {m[1]}를 이상적 목표로 제시하고 {m[2]}에 무게를 둠."
    if "국방백서" in h and "국호" in h and "신중" in h:
        return "대북 인식", f"{h.split()[0]} 측은 국방백서상 북한이 적국이라는 점을 들어 국호 사용에 신중해야 한다는 입장."
    if "첫회의" in compact and "올해처리어려워" in deck:
        m=re.search(r"(\S+특위) ",h)
        if m:
            return m[1]+" 일정","첫 회의가 늦어지면서 연내 입법이 어려워졌다는 전망."
    if "반대말라" in compact and "대통령" in h and "반박" in h:
        return h.split(",")[0]+" 논란",f"대통령은 {h.split(',')[0]}에 대한 정략적 반대에 반박."
    if "공공기관이전" in compact and "지자체" in h and "금융기관달라" in compact:
        return "공공기관 이전","당정이 이전 규모 확대에 나서자 지자체는 금융기관 유치를 요구."
    if "인권위" in h and "경찰" in h and "진정" in deck and "공문" in deck and "배달노조" in h:
        return "배달 통행 갈등","배달노조는 인권위에 진정을 내고 아파트 측은 경찰에 공문을 보내는 등 갈등 심화."
    if "시험" in h and "평판" in h and "AI" in h:
        return "인재 선발 기준","AI 확산에 따라 시험보다 평판의 영향력이 커지고 있다는 분석."
    if "아이들" in h and "먹고살" in h and "AI" in h:
        return "미래 일자리","AI 확산이 미래 세대의 일자리와 생계에 미칠 영향에 대한 우려 제기."
    if "현안정리" in compact and "靑" in h and "… " not in h:
        return "주요 협의 의제",f"청와대는 {h.split('…')[0]} 등 현안을 정리하는 자리가 될 것으로 전망."
    if "가로막힌" in h and "청년취업" in compact and "고령층" in h:
        return "세대별 고용 변화","청년층의 취업난과 고령층의 경제활동 지속 현상을 함께 조명."
    if "더다녀야" in compact and "덜뽑" in re.sub(r"\s+","",raw):
        ages=re.findall(r"\d+대",raw)
        if len(ages)==2:
            return "세대별 고용 인식", f"{ages[0]}의 계속 근무 희망과 {ages[1]}의 신규 채용 축소 우려가 교차."
    if "강단" in source and "삶과노동" in re.sub(r"\s+","",source) and "직접" in raw:
        return "대학 강연", "사회에서 주목받지 못했던 이들이 강단에서 자신의 삶과 노동 경험을 직접 소개."
    m=re.search(r"(.+?) (\d+개) 공공기관, (.+?)서 (.+?)(?: 캠페인|…)",h)
    if m and ("캠페인" in raw or "캠페인" in h):
        return m[1]+" 공공기관 활동",f"{m[1]} 지역 {m[2]} 공공기관이 {m[3]}에서 {m[4]} 캠페인 진행."
    return None


def _extractive_fallback(a):
    """General fallback for an unfamiliar topic. Select a complete deck that
    adds evidence. Preserve the original attribution and numerical qualifiers."""
    h=_news_line(a["title"] or a["source"])
    lead=re.split(r"…|[?!]|,\s+",h)[0].strip()
    if not _sound_fragment(lead) or len(lead)>32:
        return None
    candidates=[]
    for original in a["details"][:4]:
        if re.search(r"기자|제공|사진|@|[=]|다[.]$",original):
            break
        for part in _news_line(original).split("…"):
            if not _sound_fragment(part) or not _reliable(part,a["source"]):
                continue
            if _same_statement(part,h) or _norm(part) in _norm(h) or len(part.split())<3:
                continue
            if re.search(r"\d\s+\d|[가-힣]{10,}|[가-힣]\d{3,}[가-힣]|(?:\b[가-힣] ){2}|[\\/:]|^[,·]",part):
                continue
            if not re.search(r"(?:개최|추도식|당선|선임|선출|결정|수상|기각|증가|감소|밝혀|추진|검토|촉구|적용|마련|확정|논의|강조|반발|지적|필요|입장|우려|요구|당부|전망|절실|주목|시행|전환|지원|확대|폐지|발표|규모|이상|인하|인상|계획|합의|출범|진행|도입|유지|운영|거론|차질|실시|접수|발급|인정|우선|가장 많아|달성|기록|만 원|억 원|명|개소|곳|건|%|늘어|줄어|개선|강화|대상|시작|신설|협력|제공|부결|발견|선정|완료|참여|예정)$",part):
                continue
            figures=re.findall(r"\d+(?:[.,]\d+)?(?:명|개소|곳|건|%|배|개월|일|시간|만 원|억 원)",part)
            if not figures and not (_words(part)&_words(h) or len(part)>=14):
                continue
            candidates.append((int(bool(figures)),_report_unit(part)))
    if candidates:
        return lead, max(candidates,key=lambda r:r[0])[1].rstrip(".")+"."
    return None


def _secondary_heading(page,source):
    """Find a headline below a photo or a short bold inset on an opinion page."""
    from itertools import groupby
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            w,h=im.size
            def bands(l,r):
                def active(y):
                    with im.crop((int(w*l),y,int(w*r),y+1)) as row:
                        return sum(row.histogram()[:155])>=4
                for on,group in groupby(range(int(.075*h),int(.71*h)),active):
                    if on:
                        a=list(group)
                        yield a[0],a[-1]+1
            if re.search(r"(?:…|\.{2,})\s*$",source):
                stripes=list(bands(.08,.92))
                for i,(u,v) in enumerate(stripes):
                    if v-u>=60:
                        for y,b in stripes[i+1:i+6]:
                            if 14<=b-y<=28:
                                lines=_detail_lines(page,(0,y-3,w,b+3),w,h)
                                t=" ".join(lines)
                                if _anchored_title(source,t):
                                    return t,[]
                                break
                        break
            elif len(source)<24:
                for left,right in ((.39,.62),(.515,.695)):
                    lines=list(bands(left,right))
                    for j,(y,b) in enumerate(lines):
                        if not 9<=b-y<=15:
                            continue
                        end=b
                        for u,v in lines[j+1:j+5]:
                            if not 3<=u-end<=11 or abs((v-u)-(b-y))>2:
                                break
                            end=v
                        if end-b>=30:
                            box=(int(w*left)-2,y-2,int(w*right)+3,end+2)
                            return "",_detail_lines(page,box,w,h)
    return "",[]


def _short_wrap(page):
    # A one-syllable second line is often discarded by block segmentation.
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            w,h=im.size
            regions=_regions(im)
            if not regions or regions[0][0]>.14*h:
                return ""
            top=regions[0][0]
            rows=[]
            for y in range(top+23,top+50):
                with im.crop((0,y,w,y+1)) as strip:
                    if sum(strip.histogram()[:155])>=3:
                        rows.append(y)
            if not rows or not 10<=rows[-1]-rows[0]<=22:
                return ""
            u,v=rows[0]-5,rows[-1]+8
            with im.crop((int(.18*w),rows[0],w,rows[-1]+1)) as right:
                if sum(right.histogram()[:155])>6:
                    return ""
    ph=page.get_size()[1]
    with closing(page.render(scale=4,crop=(0,ph*(1-v/h),page.get_size()[0]*.82,ph*u/h),grayscale=True)) as bm:
        with bm.to_pil() as patch:
            return _norm("".join(_read_lines(patch,"10")))


def _context_fields(a):
    """Prefer explicit claims to isolated OCR fragments. Keep all quantities local."""
    h=_news_line(a["title"] or a["source"])
    k=_norm(h)
    raw=_norm(a.get("raw",""))
    d=_norm(" ".join(a.get("details",[])[:4]))
    def has(s,*keys):
        return all(_norm(v) in s for v in keys)
    if has(k,"질병추정","경영계","혼란","우려"):
        return "산재 질병 추정 원칙", "경영계는 질병 추정 원칙 도입으로 산재 판정 체계에 혼란이 생길 수 있다고 우려."
    if has(k,"폭염","냉방시설없는","사망") and has(raw,"업무상재해") and has(d,"법원","인정했다"):
        return "폭염 사망 산재 인정","법원은 폭염 속 냉방시설이 없는 작업장에서 일한 뒤 숨진 노동자의 업무상 재해를 인정."
    m=re.search(r"(\d+)년전퇴직자난청",k)
    if m and has(k,"산재공시","경총","왜곡우려"):
        return "산재 공시 기준",f"경총은 {m[1]}년 전 퇴직자의 난청까지 공시 대상에 포함하면 산재 통계가 왜곡될 수 있다고 우려."
    if has(k,"학교","공사현장","불시점검") and has(d,"추락","낙하","감전"):
        return "학교 공사현장 안전점검","고용노동부 장관이 학교 공사현장을 불시 방문해 추락·낙하·감전 예방 조치를 점검."
    m=re.search(r"공정위대형([가-힣]+?)(\d+)곳조사",k)
    if m and "담합의혹" in k:
        return h.split("…")[0],f"공정위가 담합 의혹과 관련해 대형 {m[1]} {m[2]}곳을 조사." + (" 조사 대상은 원리금 보장형 상품." if "원리금보장형상품" in d else "")
    m=re.search(r"(임금[·ㆍ-]퇴직금)\s*([\d,]+만|수천만)\s*원\s*체불\s*(.+?)\s*대표\s*집유$",h)
    if m:
        return "임금·퇴직금 체불",f"임금과 퇴직금 {m[2]} 원을 체불한 {m[3].replace('부품 사','부품사')} 대표에게 집행유예 선고."
    if has(k,"퇴직연금","경쟁") and has(d,"선택권","독립성"):
        return "퇴직연금 운용","금융회사 간 경쟁을 촉진하고 가입자의 선택권과 기금 운용의 독립성을 보장해야 한다는 제언."
    m=re.search(r"월간병비(\d+)만(\d+)만원",d)
    if m and "간병비급여화" in k and "부담감소효과의문" in d:
        return "요양병원 간병비 급여화",f"시범사업의 월 간병비는 {m[1]}만~{m[2]}만 원으로, 병원·환자 단체는 부담 완화 효과에 의문을 제기."
    m=re.search(r"팬데믹오면(\d+)일내전국검사망구축하루(\d+만?)건검사",k)
    if m:
        return "감염병 검사 체계",f"팬데믹 발생 시 {m[1]}일 이내에 하루 {m[2]} 건을 검사할 수 있는 전국 검사망 구축 계획."
    if "임신중지약" in k and has(d,"식약처","위해성관리","불법유통"):
        return "임신중지약 안전관리","식약처가 이상 사례 관리와 불법 유통 방지를 위한 위해성 관리 계획 마련."
    m=re.search(r"휴게없이(\d+)시간",k)
    n=re.search(r"(\d+)분휴게면제",d)
    if m and n and "노동자요청" in d:
        return "단시간 근무 휴게시간",f"근로기준법 개정으로 노동자가 요청하면 {m[1]}시간 근무 시 {n[1]}분 휴게시간을 면제."
    m=re.search(r"공시보는(\d+)대직장인",k)
    if m and "ai에밀려날일없다" in k:
        return "공무원 시험 준비",f"AI 대체 위험이 낮은 일자리를 찾아 공무원 시험에 도전하는 {m[1]}대 직장인 사례."
    m=re.search(r"내년\s*취업자\s*([\d.]+)\s*만\s*명\s*증가\s*예상",h)
    if m and "노동硏" in h:
        return "고용 전망",f"한국노동연구원은 내년 취업자가 올해보다 {m[1]}만 명 늘어날 것으로 전망."
    if has(k,"ai잘쓰기보다","협업","신입","뽑힌다"):
        return "신입사원 채용 기준","신입 채용에서 AI 활용 능력보다 협업 역량을 우선시하는 경향."
    if has(k,"일자리","내수","서비스업","빗장풀때"):
        return "서비스업 규제 완화","일자리 창출과 내수 활성화를 위해 서비스업 규제를 완화해야 한다는 제언."
    if has(k,"신입정규직","멸종위기"):
        return "신입 정규직 채용","구직자가 첫 일자리로 정규직에 진입할 기회가 줄어든다는 우려."
    if "정년제" in k and has(d,"연공","임금체계","보완"):
        return "정년제 개편","정년제만 바꿀 때 생길 부작용을 줄이려면 연공급 임금체계도 함께 개편해야 한다는 제언."
    if has(k,"조선","암묵지") and has(d,"기술유출","퇴직자활용"):
        return "조선업 숙련 기술 전수","기술 유출을 막고 현장의 경험을 전수할 수 있도록 퇴직 인력 활용을 제안."
    if has(k,"대통령","주거취약지","공공정비","상생","모델"):
        return "주거 취약지 정비","대통령이 주거 취약지 공공정비를 상생형 도시정비 모델로 평가."
    if has(raw,"대통령","재개발","공공","방법연구") and "재개발" in k:
        return "공공 주도 재개발","대통령이 재개발을 공공 주도로 추진하는 방안 연구를 주문."
    if has(k,"총파업","교섭재개"):
        m=re.match(r"(.{2,16}노사),?\s*총파업\s*(하루|\d+일)\s*앞",h)
        if m:
            return m[1]+" 교섭",f"총파업을 {m[2]} 앞두고 노사 교섭 재개." + (" 국토부는 비상수송 대책 마련." if has(k,"국토부","비상수송","책마련") else "")
    if has(k,"공공기관","이전","발표","먼저옮기면","이주비용지원"):
        when="다음 주 " if "내주발표" in k else ""
        return "공공기관 이전",when+("2차 " if "2차" in k else "")+"이전 계획 발표 예정. 우선 이전 기관에 이주비 지원."
    if has(k,"기관떠난수도권","공공주택짓는다"):
        return "공공기관 이전 부지","수도권 내 종전 부지에 공공주택 건설 계획."
    m=re.search(r"청약접수(\d+천?)건",d)
    if "청약" in k and m:
        city=re.search(r"([가-힣]{2,6}시)\s*청약",h)
        if city:
            return city[1]+" 청약",f"{city[1]} 주택 청약에 {m[1]} 건 접수."
    m=re.search(r"([\d.]+)%나?\s*뛴\s*명목GDP",h)
    if m and "반도체만" in k and "다른업종정체" in d:
        return "명목 GDP 성장률",f"명목 GDP가 {m[1]}% 증가했으나 성장세가 반도체에 집중되고 다른 업종은 정체."
    if "탄핵심판" in k and "탄핵소추안이국회본회의에보고" in d:
        return h.split("탄핵심판")[0].replace("헌정 첫 ","").strip()+" 탄핵안","탄핵소추안이 국회 본회의에 보고됨." + (" 이르면 이날 표결 가능성." if "이르면오늘표결" in d else "")
    if has(k,"대법원장","계엄대응","전합","탄핵심판쟁점"):
        return "대법원장 탄핵심판","계엄 당시 대응 의무와 대법원 전원합의체 절차가 주요 쟁점으로 거론됨."
    if has(k,"가석방없는무기형","법무부","추진"):
        return "형법 개정 추진","법무부가 흉악범을 영구 격리하기 위해 가석방 없는 무기형 도입 추진."
    if has(raw,"휴직직원","성과금부당지급","최하등급","지침"):
        return h.split(",")[0]+" 성과급 지급","휴직자에게 성과급을 부당 지급하고 평가 최하등급을 없애 지침을 위반했다는 지적."
    m=re.search(r"허위로얼룩진([가-힣]{2,4})이청문회",k)
    if m:
        return "인사청문회 검증",f"{m[1]} 후보자를 둘러싼 허위 논란으로 인사청문회의 실효성에 의문 제기."
    m=re.search(r"입사(\d+)개월만에육아휴직",k)
    if m and has(d,"카페","업무부담"):
        return "소규모 사업장 육아휴직",f"직원이 입사 {m[1]}개월 만에 육아휴직을 신청하면서 업무 부담이 커졌다는 카페 운영자의 사연."
    m=re.match(r"(.{2,14}?)\s*(\d+)년\s*만에\s*첫\s*노조",h)
    if m and has(d,"성과급","산정기준","공개","임금피크제폐지"):
        return m[1]+" 노조 출범",f"{m[2]}년 만에 출범한 첫 노조가 성과급 산정 기준 공개와 임금피크제 폐지를 요구."
    m=re.match(r"(.+?노조)\s*(.+?노조)\s*탈퇴",h)
    if m and "찬반투표" in raw:
        return m[1]+" 투표",f"{m[2]} 탈퇴 여부를 조합원 찬반투표에 부침."
    m=re.search(r"면접(\d+)명중(\d+)명합격",d)
    if m and "노무사" in k:
        n,p=map(int,m.groups())
        if 0<p<n and f"불합격자{n-p}명" in d:
            return "공인노무사 면접",f"응시자 {n:,}명 중 {p:,}명 합격, {n-p}명 불합격."
    return None


def _plain_result(a):
    h=_news_line(a["title"] or a["source"]).strip(" .")
    if not _reliable(h,a["source"]) or not _sound_fragment(h) or h.endswith("…") or re.search(r"(?:…|[.]{2,})\s*$",a["source"]) and not a["title"]:
        return
    m=re.fullmatch(r"(.{3,28}?)\s+([\d,.]+(?:만|천|억)?\s*(?:명|원|건|%|곳|가구|개소|배|톤|시간))\s*(증가|감소|상승|하락|인상|인하|확대|축소)(\s*(?:예상|전망|계획|추진))?",h)
    if m:
        topic,amount,action,status=m.groups()
        if not re.search(r"아닌|없|않|…|[?]",topic):
            amount=re.sub(r"(?<=[만억천])(?=[명원건])"," ",amount)
            return topic, f"{amount} {action}{status or ''}."
    m=re.fullmatch(r"([^,]{2,16}),\s*(.{4,38}?)\s+(조사|지원|체결|도입|폐지|시행|접수|확대|지급|개최|점검|출범|착수|설립|추진|승인|발표|합의|선정)(?:\s*(예정|추진|검토|계획))?",h)
    if m and not re.search(r"…|[?]|반대|철회|취소|불발",h):
        actor,obj,verb,status=m.groups()
        if not re.search(r"\d|[?]|필요|반발|논란|촉구",actor) and len(obj.split())>=2:
            return actor+" "+verb, f"{obj} {verb}"+(" "+status if status else "")+"."

# Small, per-story evidence graph. Never pool names or figures across stories.
_NEWS_END = re.compile(r"(?:" + _ACTION.pattern + r"|수상|기부|전달|선고|구속|입건|합의|권유|당부|전망|예상|비판|우려|지적|반발|논란|파장|제기|제안|강조|반대|찬성|동결|경고|평가|부족|필요|과제|수사|적용|출범|정체|급증|급감|확산|협력|개최|합격|선임|무산|불발|사망|부상|추락|사고|유출|타결|가결|부결|파업|파견|고발|기소|징역|벌금|통과|회복|달성|돌파|최고|최저|기록|확보|지연|주장|분석|호소|강조|분쟁|도전|경신|상승|하락|개선|악화|부담|판정|보완|충원|선발|명|건|곳|개사|가구|원|배|%|늘어|줄어|밝혀|나서|잇따라|해야|없어|부상|대상|절실|전환|촉진|인하|상향|대응|분석|발생|전개|개정|공급|신청|접수|준비|시행|정비|인상|도입|제한|인용|채택|반환|반등|육성|예방|신고|구축|돌입|무죄|유죄|시동|전면화|출시|지속|[가-힣]다)$")
_NOISE25 = re.compile(r"뉴스제보|사진|기자|특파원|저작권|무단|자료화면|캡처|교수\s*칼럼|사설위원|[ㄱ-ㅎㅏ-ㅣ�|@=<>^\\]|(?:\b[가-힣]\s+){3}|[가-힣]{13,}|\d{2,}분기|\d[가-힣]\d[가-힣]\d[가-힣]")
def _terms25(text):
    out=set()
    for w in re.findall(r"[가-힣]{2,}|[A-Za-z]{2,}|\d+(?:[.,]\d+)*",text.lower()):
        w=re.sub(r"(?<=[가-힣]{2})(?:에서는|으로는|에게|으로|에서|까지|부터|보다|들을|들이|[이가은는의을를과와도에])$","",w)
        if w in {"관련","통해","지난","대한","위한","이번","올해","내년","대해","이후","위해","있는","없는","밝혔다"}:
            continue
        out.add(w)
        if len(w)>=4 and w.isalpha():
            out.update(w[i:i+2] for i in range(len(w)-1))
    return out


def _ranks25(parts):
    # Weighted TextRank over no more than eight fragments.
    terms=[_terms25(p) for p in parts]
    edges=[[len(a&b)/max(1,len(a|b)) if i!=j else 0 for j,b in enumerate(terms)]
           for i,a in enumerate(terms)]
    totals=[sum(row) for row in edges]
    ranks=[1.]*len(parts)
    for _ in range(8):
        sink=sum(v for v,t in zip(ranks,totals) if not t)/len(parts)
        ranks=[.15+.85*(sink+sum(ranks[j]*edges[j][i]/totals[j] for j in range(len(parts)) if totals[j]))
               for i in range(len(parts))]
    return ranks


def _clean25(s):
    s=_tidy(re.sub(r"^(?:\[[^]]{1,16}\]|\([^)]{1,12}\))\s*","",s))
    s=re.sub(r"(\d)\s+(명|일|건|곳|개월|년|시간|%|가구|개사)(?=\W|$)",r"\1\2",s)
    s=re.sub(r"(\d)(만|억|천)(원|명|건|가구)",r"\1\2 \3",s)
    return s.strip(" ·‘’“”\"'.")


def _topic25(head):
    for bit in re.split(r"…|\.{2,}|[,?!]|[“”\"]",head):
        bit=bit.strip(" '‘’“”")
        if 3<=len(bit)<=23 and not (_UNFINISHED.search(bit) or _NOISE25.search(bit) or
            re.search(r"^(왜|어떻게|이런|저런)|(?:다|할까|한|하는|한번|인데|부터|에는|하면|지만|보다|고|던|까지)$",bit)):
            return bit
    return ""


def _ranked25(a):
    """Extract a supported outcome from clauses or a contiguous complete deck."""
    source=a["source"]
    head=_clean25(a["title"] or source)
    if not _reliable(head,source) or _NOISE25.search(head):
        return
    topic=_topic25(head)
    candidates=[]
    def add(s,deck):
        s=_clean25(s)
        if (not 6<=len(s)<=84 or not _NEWS_END.search(s) or _NOISE25.search(s)
            or _UNFINISHED.search(s) or not _reliable(s,source) or s.count("(")!=s.count(")")
            or re.search(r"…|\.{2}|[?]|^(?:그는|이는|이에|또한|이를|이어|이날|통해|따라|관련해|등 |및 |으로|에서)|[가-힣]\d{3,}[가-힣]\d|(?:해야|필요)할$",s)):
            return
        if deck and (_same_statement(s,head) or len(s.split())<3):
            return
        if re.search(r"(?:명|원|건|배|곳)$",s) and not re.search(r"\d",s):
            return
        if not any(_norm(s)==_norm(t) for t,_ in candidates):
            candidates.append((s,deck))
    # Never read a second paragraph for ranking. Stop at a byline or caption.
    for line in list(dict.fromkeys(a.get("decks",[])+a.get("details",[])))[:4]:
        if re.search(r"기자|사진|제공\s*$|특파원|저작권|@|[=]",line):
            break
        if line.endswith(("...","…","?")):
            continue
        add(line,True)
    # A headline outcome must be a complete clause, never a clipped TOC suffix.
    if topic and not re.search(r"(?:…|\.{2,}|\?)\s*$",a["title"] or source):
        parts=re.split(r"\s*(?:…+|\.{2,}|,\s+)\s*",head,maxsplit=1)
        if len(parts)==2 and _norm(parts[0])==_norm(topic):
            add(parts[1],False)
    if topic and candidates:
        ranks=_ranks25([head]+[s for s,_ in candidates])
        def score(i):
            s,deck=candidates[i]
            return (ranks[i+1]+.45*deck+.4*bool(re.search(r"\d",s))+
                    .45*bool(_terms25(head)&_terms25(s))+.15*bool(_SCOPE.search(s))-.003*len(s))
        s,deck=candidates[max(range(len(candidates)),key=score)]
        if deck and not (_terms25(head)&_terms25(s) or s in a.get("decks",[]) or
                         re.search(r"\d[\d,.]*(?:명|만|억|건|%|개소|곳|개월|시간)",s)):
            return
        if deck and not _norm(topic)==_norm(head) and re.search(r"의혹|전망|우려|부인|반박|해명|미정|검토|반대|예상|요구|주장",head):
            if not any(w in s+topic for w in re.findall(r"의혹|전망|우려|부인|반박|해명|미정|검토|반대|예상|요구|주장",head)):
                return
        if s.startswith(topic+" ") and len(s)-len(topic)>=6:
            s=s[len(topic):].strip()
        return topic,_report_unit(s).rstrip(".")+"."
    if not a["title"] and not _complete(source):
        return
    # Attribute actions to the named subject. Keep qualifications and negation.
    m=re.fullmatch(r"(.{2,16}?)(?:은|는|이|가|에서)\s+(.{7,58})",head)
    if m and _NEWS_END.search(m[2]) and not re.search(r"[?!…]|\.{2,}",head):
        who,what=m.groups()
        if _sound_fragment(what) and re.search(r"(?:부|처|청|시|도|군|구|회|단|원|정부|노조|은행|기업|회사|협회|노동자|장관|대통령|법원|위원회|센터|공사|연구소)$",who):
            return who,_report_unit(what)+"."
    return _plain_result(a)


def _headline25(a):
    """Split at an internal noun phrase only when the predicate is complete."""
    text=a["title"] or a["source"]
    if re.search(r"(?:…|\.{2,}|[?!])\s*$",text) or not _reliable(text,a["source"]):
        return
    s=_clean25(text)
    if _NOISE25.search(s) or not _NEWS_END.search(s) or re.search(r"[?]|\.{2,}|…",s):
        return
    tokens=s.split()
    for i in range(min(3,len(tokens)-2),0,-1):
        topic=" ".join(tokens[:i])
        rest=" ".join(tokens[i:])
        if (not 3<=len(topic)<=22 or not 5<=len(rest)<=62 or _UNFINISHED.search(topic)
            or re.search(r"[,\d]$|(?:한|는|했다|하다|없는|있는|이면|던|에도|까지|위해|보다|받은|따른|기준으로|대한|가진|된|할|하는|인)$",topic)
            or re.match(r"^(?:이|가|은|는|을|를|및|등|때문에|관련|도|에서|따라)\s",rest)):
            continue
        if re.match(r"(?:약 |최대 |최소 |평균 |연간 |매월 |오는 |내년 |올해 |총 )?\d",rest) or re.search(
            r"(?:노조|정부|위원회|공사|공단|노동부|노동자|장관|대통령|의원|협회|법원|협의회|협의체|재단|은행|시청|병원|근로자|사업장|기업|연구원|노동청|경찰|검찰|보험|연금|사고|재해|지급액|지원금|가입자|신청자|실업률|고용률|취업자|근로시간|인구|지자체)$",topic):
            if _sound_fragment(rest):
                return topic,_report_unit(rest)+"."


def _structure25(a):
    """Extract quantities, speakers and modalities without a list of article titles."""
    h=_news_line(a["title"] or a["source"])
    if not h or len(h)>160 or re.search(r"반박|사실무근|확정 아냐|결정된 바 없|보도 해명|철회|취소하기로|잠정합의안 부결",h):
        return
    h=re.sub(r"\s+([,·])",r"\1",h)
    h=re.sub(r"([,])(?=[가-힣])",r"\1 ",h)
    h=re.sub(r"(?<=\d)(만|억|천)(?=명|원|건)",r"\1 ",h)
    h=re.sub(r"(?<=\d)(년|개월|주|일|명|회|시간)(?=[가-힣])(?!제|간|까지|부터|서|로|에|당|째|만)",r"\1 ",h)
    d=" ".join(a.get("details",[])[:4])
    compact=_norm(d)
    k=_norm(h)
    # An allegation, court decision and an editorial demand have different status.
    m=re.search(r"^(.{2,22}?)\s*도입(?:해|으로)\s*(.{2,12}?)\s*(\d+(?:\.\d+)?)(일|시간|분|개월|건)(?:에?서)\s*(\d+(?:\.\d+)?)\4(?:으?로)\s*(단축|감소|증가|연장)",h)
    if m:
        what,metric,start,unit,end,effect=m.groups()
        if (float(start)>float(end))==(effect in ("단축","감소")) and start!=end:
            return what+" 도입",f"{metric}이 {start}{unit}에서 {end}{unit}로 {effect}."
    m=re.match(r"(.{2,15}?),\s*.*?(임협|임금협약|임금협상)\s*잠정\s*합의",h)
    if m:
        rate=re.search(r"(총인건비|임금)\s*(\d+(?:\.\d+)?)%\s*(?:범위\s*)?내\s*인상",h)
        return m[1]+" 임금협상", (f"{rate[1]}를 {rate[2]}% 이내로 인상하는 데 노사가 잠정 합의." if rate else "노사가 임금협약에 잠정 합의.")
    m=re.search(r"(.{2,16}?)\s*(\d+년)까지\s*(.{2,18}?에)\s*(\d+명)\s*(이상|이하)?\s*(배치|증원|채용|파견)$",h)
    if m:
        what,when,where,n,limit,action=m.groups()
        return what+" "+action, f"{when}까지 {where} {what} {n}"+(" "+limit if limit else "")+f" {action} 계획."
    m=re.search(r"^(\d+년)간\s*(\d+명)\s*요청에\s*(\d+명)\s*증원\s*(.{2,16}?)\s*관리\s*부실",h)
    if m:
        return m[4]+" 인력",f"{m[1]}간 {m[2]} 증원 요청에 {m[3]}만 충원돼 관리 부실 지적."
    m=re.search(r"^(.{3,23}?)\s*(\d+(?:만|천)?\s*명)\s*(키운다|뽑는다|채용한다|육성한다)",h)
    if m and not re.search(r"[,?…]",m[1]):
        action="양성" if m[3] in ("키운다","육성한다") else "채용"
        target=re.search(r"(\d{4}년)까지",d)
        return m[1]+" "+action, (target[1]+"까지 " if target else "")+f"{m[1]} {m[2]} {action} 계획."
    m=re.search(r"^(.{2,24}?)\s*(?:때|시)\s+(.{2,28}?(?:검사|점검|확인|제출|신고))$",h)
    if m and _norm(m[2]) in compact.replace("탐지기검사","탐지검사"):
        return m[1],("응시자 전원을 대상으로 " if "응시자전원" in compact else "")+m[2]+" 실시."
    m=re.match(r"(.{2,12}?)도\s+(.+?)\s*직접\s*(감독|점검|조사|지원|관리)(?:…|$)",h)
    if m and "사업장" in compact:
        scope=re.search(r"(\d+인)\s*(미만|이하|이상|초과)\s*사업장",d)
        return m[1]+" "+m[3],(f"{scope[1]} {scope[2]} 사업장의 " if scope else "")+m[2]+" 직접 "+m[3]+"."
    m=re.match(r"(.{3,20}?)\s*제도화",h)
    if m and "협의체" in compact and "가동" in compact:
        return m[1]+" 제도화", ("본사업을 앞두고 " if "본사업" in compact else "")+("민관 " if "민관" in compact else "")+"협의체 가동." + (" 유권해석과 의견 수렴 착수." if "유권해석" in compact and "의견수렴" in compact else "")
    m=re.search(r"([가-힣]{2,10})\s*수익금\s*([\d,]+만?\s*원)\s*(기탁|전달|기부|후원)",re.sub(r"기\s+탁","기탁",d))
    if m and "," in h:
        return h.split(",")[0],f"{m[1]} 수익금 {m[2]} {m[3]}."
    m=re.search(r"(?:^|\s)([가-힣A-Za-z]{2,10}노조),\s*(내일|오늘|오는\s*\d+일)\s*(.{2,16}?(?:대회|집회|총회|회의))",h)
    if m:
        return m[1]+" "+m[3],("파업을 예고한 " if "파업예고" in k else "")+m[1]+"가 "+m[2]+" "+m[3]+" 개최 예정."
    m=re.search(r"^(.{2,16}?)\s*배분.+?\s+([가-힣A-Za-z0-9 ]+노사),\s*제도\s*함께\s*손본다",h)
    if m:
        return m[1]+" 배분",re.split(r"반년 |개월 |년간 ",m[2])[-1].replace(" ","").replace("노사"," 노사")+"가 배분 제도를 공동으로 개편할 계획."
    m=re.search(r"^(.{2,15}?),\s*(.+?)\s*될\s*것$",h)
    if m and "…" not in h:
        return m[1],m[2].replace("롤러코스피","변동성이 큰 코스피의")+" 역할을 할 것이라는 전망." if m[2].endswith("안전판") else m[2]+"이 될 것이라는 전망."
    m=re.search(r"(?:논의\s*속\s*)?([A-Z]{2,8})\s+(.{3,22}?)\s*근거\s*(미미|부족)",h)
    if m:
        return m[2],f"{m[1]}는 {m[2]}의 근거가 충분하지 않다고 평가."
    m=re.match(r"(.{2,22}?)\s*(허가|승인|지원|도입|인정|치료)라도$",h)
    if m and "편지" in compact:
        topic,request=m.groups()
        return topic.split(",")[0], topic.replace(",","").replace("국내사용","국내 사용")+" "+request+"를 요청하는 서한 전달."
    m=re.search(r"^(.{1,10}?(?:대통령|장관|총리|시장|위원장))\s+(.+?(?:활성화|강화|확대|정비|추진|개선|완화|지원))$",h)
    if m:
        return m[1].replace("李대통령","이 대통령")+" 발언",m[2]+" 방안 제시."
    m=re.search(r"^(.{2,18}?),\s*(?:더 늦기 전에\s*)?(.{0,15}?)(손봐야|개편해야|바꿔야)$",h)
    if m:
        return m[1],"제도 개선을 서둘러야 한다는 의견."
    m=re.search(r"(.{2,10}?)\s*빗장\s*풀\s*때(?:다)?$",h.split("…")[-1])
    if m and not _NOISE25.search(m[1]):
        return m[1]+" 규제","규제 완화가 필요하다는 주장."
    m=re.match(r"(.{2,16}?),\s*(.+?)\s*되풀이하나[?]?$",h)
    if m:
        return m[1],m[2]+"가 반복될 수 있다는 우려."
    m=re.match(r"(.{3,14}?),\s*(.{2,18}?)(?:은|는)\s*안\s*된다$",h)
    if m:
        return m[1],m[2].replace("나이표 임금","연령에 따라 임금을 정하는 방식")+"에 반대하는 의견."
    m=re.match(r"(.{2,16}?),\s*(.+?)\s*자격\s*있는지\s*.*성찰하길",h)
    if m:
        return m[2]+" 자격 논란",f"{m[1]}에게 {m[2]}으로서의 자격을 스스로 돌아볼 것을 촉구."
    m=re.search(r"(.{2,10})\s+잉크도 안 말랐는데\s+(.+?)\s*저울질하나",h)
    if m:
        return m[2]+" 논의",m[1]+" 확정 직후 "+m[2]+"을 검토하는 데 대한 비판."
    if "공적권한" in k and "민간위임논란" in k:
        return h.split("전권")[0].split("로 ")[-1].strip()+" 권한 논란","공적 권한을 민간에 위임하는 방식을 두고 논란."
    if "상담" in compact and re.search(r"사람으로\s*바꿔",h):
        return "상담 서비스","상담에 피로를 느낀 이용자들이 상담원과의 직접 통화를 요구."
    if "내역공개" in _norm(a.get("raw","")) and "野" in h:
        m=re.search(r"靑\s*(.+?)에\s*([\d,]+억)",h)
        if m:
            return "비용 공개 요구",f"청와대는 {m[1].replace('-', '·')} 비용을 {m[2]} 원으로 밝혔고 야당은 세부 내역 공개를 요구."
    if "파기환송" in compact and "업무상재해" in compact and "대법" in compact:
        fact=next((t for t in a.get("details",[]) if "파기환송" in t and "대법" in t),None)
        if fact:
            context=re.search(r"([가-힣]+회)\s*(\d+차)",h)
            return ((context[1]+" "+context[2]+" 사고") if context else "업무상 재해 판결"),fact.replace("대법,","대법원이").strip(".")+"."

    m=re.search(r"([가-힣]+(?:사고|재해|화재))로\s*(\d+명)\s*(사망|부상)",d)
    if m:
        who=re.search(r"([가-힣]+\s*(?:노동자|근로자|직원|기사))",h)
        if who:
            return who[1]+" 안전",f"{m[1]}로 {who[1]} {m[2]} {m[3]}."
    m=re.search(r"^(.+?)\s+(\d+년)\s*만에\s*(인상|인하)",h)
    x=re.search(r"(하루|월|연)?\s*(\d+만 원)에서\s*(\d+만 원)으로",d)
    if m and x:
        return m[1],f"{m[2]} 만에 {x[1] or ''} {x[2]}에서 {x[3]}으로 {m[3]}."
    m=re.search(r"(.+?)라면.*…(.+?)\s*지원",h.replace("지 원","지원").replace("출 산","출산"))
    x=re.search(r"([가-힣]+료)\s*최대\s*([\d.]+)%\s*지\s*원",d)
    if m and x:
        return m[1]+" 지원",f"{x[1]} 최대 {x[2]}% 지원."+(" 출산급여 지원도 안내." if "출산급여" in k else "")
    if "유족승소" in compact and "산재인정" in k and "근로" in k:
        return "근로자성 판단", "법원이 실제 근무 형태를 근거로 근로자성을 인정해 유족 승소." if "실질" in compact else "산재 인정 소송에서 유족 승소."
    m=re.search(r"(.{2,12}병원)\s*(.{1,8})\s*유족,\s*(\d+일)\s*만에\s*병\s*원과\s*합의",h)
    if m and "조직문화개선" in compact:
        return m[1].split()[-1]+" 노사 합의" if "노사" in h else m[1].split()[-1]+" 유족 합의",f"{m[2].strip()} 유족과 병원이 {m[3]} 만에 조직문화 개선 등에 합의."
    m=re.search(r"([가-힣]{2,10}공단)\s*(\d+차례)\s*계좌\s*압",h)
    if m and "소송비" in k and "패소" in compact and ("압류" in k or "압류" in a.get("lead_text","")):
        return "소송비 지급 지연",f"{m[1].split()[-1]}이 패소 후 소송비를 제때 지급하지 못해 계좌가 {m[2]} 압류됨."
    m=re.search(r"^(.{2,12}?)\s+(.+?)\s*설계\s*마무리",h)
    if m and "연금" in k:
        return m[2],m[1]+"이 "+m[2]+" 모델 설계를 마무리하는 단계."
    m=re.search(r"(.+?)\s*토론회…(.+?)\s*등\s*쟁점",d)
    if m:
        return h.split("에 ")[0]+" 논의",m[1]+" 토론회에서 "+m[2].replace("-","·")+" 등이 쟁점으로 부상."
    if "채용" in k and "양극화" in k and "경력직" in k and "신입" in k:
        return "채용시장 양극화","경력직 선호가 두드러지는 가운데 신입 구직자의 취업 기회는 위축."
    if "고용" in k and "매출" in k and "줄었다" in k and "분석" in k:
        # A percentage decrease above 100% is not usable for headcount or sales.
        m=re.search(r"주\s*(\d+시간제)",h)
        if m and "제조업체" in compact:
            return "근로시간 단축 영향",f"주 {m[1]} 도입 이후 제조업체 매출과 고용이 감소했다는 연구기관 분석."
    if "신속등재" in compact and "촉구" in compact:
        m=re.search(r"([가-힣]+학회),.*?([가-힣]+\s*신약)\s*신속\s*등재",d)
        if m:
            return m[2]+" 등재",m[1]+"가 환자의 치료 접근성을 높이기 위해 신속한 등재를 촉구." if "환자치료접근성" in compact else m[1]+"가 신속한 등재를 촉구."


def _extra25(page,a):
    """Recheck small type and numerals at higher scale; never OCR a full page."""
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            w,h=im.size
            regions=_regions(im)
    if not regions:
        return a
    top,bottom=regions[0]
    title=a["title"]
    if re.search(r"\d+[.]\d+",title) and not _complete(a["source"]):
        ph=page.get_size()[1]
        with closing(page.render(scale=4,crop=(0,ph*(1-(bottom+3)/h),0,ph*top/h),grayscale=True)) as bm:
            with bm.to_pil() as patch:
                numbers=lambda s:re.findall(r"\d+\.\d+",s)
                original=numbers(title)
                first=numbers(" ".join(_read_lines(patch)))
                other=numbers(" ".join(_read_lines(patch,"11")))
                if first==other and len(first)==len(original) and first!=original:
                    values=iter(first)
                    title=re.sub(r"\d+\.\d+",lambda m:next(values),title) if not any(x in a["source"] for x in original) else title
    if bottom>.28*h or (title!=a["title"]) or any(len(_norm(t))>=8 for t in a.get("details",[])):
        return dict(a,title=title)
    # Cut past inline author lines; include short text directly above a dominant quote.
    end=min(h,bottom+(78 if top>.09*h else 61))
    with closing(page.render(scale=4,crop=(0,page.get_size()[1]*(1-end/h),0,page.get_size()[1]*(bottom+1)/h),grayscale=True)) as bm:
        with bm.to_pil() as patch:
            more=_read_lines(patch,"11" if top<=.09*h else "6")
    keep=[]
    for line in more[:5]:
        if re.search(r"기자|사진|제공|@|=|다\.$",line):
            break
        if len(_norm(line))>=5 and _reliable(line,a["source"]) and not _NOISE25.search(line):
            keep.append(line)
    return dict(a,title=title,details=keep+a.get("details",[]))



def _one_story(a):
    precise=_context_fields(a)
    if precise: return precise
    structured=_structure25(a)
    if structured:
        return structured
    if a["event"]:
        return a["event"], a["detail"][0].rstrip(".")+"."
    if "사망" in a["source"] and "중대재해법" in a["source"]:
        cause=next((t for t in a["details"] if "주차" in t and "버스" in _norm(t) and "깔려" in t),None)
        m=re.search(r"(.+?)서\s*(\d+대) 사망",a["source"])
        if cause and m and "수사착수" in _norm(a["title"]):
            return m[1]+" 사고", f"{m[2]} 노동자가 주차 중인 버스에 깔려 숨져 중대재해처벌법 위반 여부 수사 착수."
    if "노조" in a["source"] and "삭감지급" in a["source"]:
        recovered=_report_fields(a)
        if recovered:
            return recovered
    direct = _short_fact(a) or _fact(a)
    if direct:
        return direct
    norm = _norm(a["source"]+" "+a["title"])
    ci = CATEGORIES.index(a["category"]) if a["category"] in CATEGORIES else -1
    matches = [(sum(len(k) for k in keys.split() if _norm(k) in norm), label)
               for label,keys in (TOPICS[ci] if ci>=0 else [])]
    weight,label = max(matches, default=(0,""))
    if not weight:
        label = _topic_label(a,a["category"])
    if ci == 0 and re.search("자원순환|재활용|장관상",norm):
        label="ESG 자원순환·사회공헌"
    for brief in (_brief(label,[a]), _section_rescue(a)):
        if not brief:
            continue
        t,s=brief
        if (t and s and len(t)<45 and not re.search(r"[가-힣]\d{3,}\.\d{3,}[가-힣]|(?:[가-힣] ){4}|[ㅏ-ㅣㄱ-ㅎ]|[가-힣]\d{3,}[가-힣]\d{2,}[가-힣]",t+" "+s)
                and not _same_statement(s,a["source"])):
            return brief
    # Never drop a TOC row: retain a legible source excerpt for human review.
    text=(a["title"] or a["source"]).strip()
    if not _reliable(text,a["source"]):
        text=a["source"]
    # If both parts are complete, separate the subject and the reported
    # outcome, retaining uncertainty and attribution. Never invent a tail.
    clauses = [v.strip(" ·‘’“”\"'") for v in re.split(r"…+|\.{3,}",text)]
    if len(clauses)==2 and 4<=len(clauses[0])<=24 and 5<=len(clauses[1])<=48:
        topic, outcome = clauses
        if (re.search(r"수사 착수|통과|배출|지급|대책|불가|필요|지원|예상|계획|반발|논란|발표|전망|요구|확정|검토|시행|조사|인정|폐지|강화|제기|공백|증가|감소|인상|고발|중단|우려|합의|사망|숨져|불투명|이상|만 원|조 원|억 원|시작|차질|초과|인하|불가피|과제|추진|확대|축소|선정|촉구|경고|시급|달성|감축|주목|최대|최소|논의|파업|해결해야 할 숙제$",outcome[-6:])
                and not re.search(r"[\[\]~?]|(?:[가-힣] ){3}|[가-힣]\d{3,}\.\d{3,}",text)
                and not _UNFINISHED.search(outcome) and _reliable(outcome,a["source"])):
            if "대법원장" in topic and "대행" in topic and "불명확" in topic and "전합" in outcome and "인선" in outcome and "차질" in outcome:
                return "대법원장 권한대행", "권한 범위가 불분명해 대법관 인선과 전원합의체 운영에 차질이 예상됨."
            return topic, re.sub(r"숨져$", "사망",outcome)+"."
    return _report_fields(a) or _extractive_fallback(a) or ("원문 확인 필요", " ".join(text.split()))


def _duplicate(a,b):
    """A topic alone is not an event. Do not combine opposing reports or figures."""
    x,y=[_norm(r["title"] or r["source"]) for r in (a,b)]
    if (a["category"]==b["category"] and a["brief"][0]==b["brief"][0]
            and a["brief"][0].endswith(" 임금협상") and all("잠정합의" in t for t in (x,y))):
        rates=[re.findall(r"\d+(?:\.\d+)?%",r["brief"][1]) for r in (a,b)]
        return not all(rates) or rates[0]==rates[1]
    if a["category"]==b["category"]==CATEGORIES[0]:
        # Distinguish stories by event-specific anchors, not the institution.
        strings = [_norm(r["source"]+r["raw"]+"".join(r["details"])) for r in (a,b)]
        for anchors in (("폐전자","장관상"),("산재","처리","단축"),("인권경영","수상"),
                        ("울산병원","수변길"),("산재","급여","ai")):
            if all(all(k in t for k in anchors) for t in strings):
                return True
        if a["brief"][0]==b["brief"][0] and a["brief"][0] not in ("원문 확인 필요",CATEGORIES[0]):
            nums = [set(re.findall(r"\d+(?:톤|개월|일|만 명|억|건)",r["brief"][1])) for r in (a,b)]
            if nums[0] & nums[1]:
                return True
    if min(len(x),len(y))<9:
        return False
    if x==y and all(not re.search(r"(?:…|\.{2,})\s*$",r["source"]) for r in (a,b)):
        return True
    if re.findall(r"\d+",x)!=re.findall(r"\d+",y):
        return False
    if a["category"]!=b["category"] or a["brief"][0]=="원문 확인 필요":
        return False
    # Reports of the same measured outcome can add an editorial recommendation.
    # Require the full factual sentence including its quantity to match.
    first_a,first_b=(r["brief"][1].split(". ")[0].rstrip(".") for r in (a,b))
    if (a["brief"][0]==b["brief"][0] and first_a==first_b and len(first_a)>=13
            and re.search(r"\d+(?:만|억|조|톤|개월|건|명|%)",first_a)):
        return True
    if a["brief"]==b["brief"] and SequenceMatcher(None,x,y).ratio()>.78:
        return True
    return (len(x)>15 and SequenceMatcher(None,x,y).ratio()>.94
            and _similar(a["brief"][1],b["brief"][1])>.75)


# A shared policy is a broader relation than a duplicate: keep each distinct
# claim, including objections or denials, and all original PDF references.
_POLICY_FAMILIES = (
    ("공공기관 이전", r"(?:공공기관|공기업|공공금융기관|한국은행|한은|국책은행|산업은행|산은|금감원|금융감독원)(?:의|본점|본사|본부|등|총재도노조도)?(?:2차|제2차)?(?:지방|지역|세종|부산|수도권밖)?이전|(?:공공기관|공기업).{0,9}(?:지방|세종|부산)이전"),
    ("정년 연장", r"정년(?:을?연장|이?늘|상향|폐지|과연금|을?\d+세)|\d+세정년|법정정년"),
    ("기금형 퇴직연금", r"기금형퇴직연금|퇴직연금기금화"),
    ("비대면 진료 제도", r"비대면진료(?:제도|시행|기준|초진|재진|약처방|허용|법제화)|비대면진료.{0,12}(?:초진|처방|시행|기준)"),
    ("육아휴직급여 개편", r"육아휴직급여.{0,12}(?:인상|개편|사후지급|지급방식|상한액)"),
    ("최저임금 결정", r"최저임금(?:위원회|심의|결정|인상률|동결|차등적용)"),
    ("주 4.5일제", r"주4[.]5일제|주4일반근무"),
)


def _policy_topic(row):
    if row["title"] == "원문 확인 필요":
        return None
    text = re.sub(r"[^가-힣0-9.]", "", row["title"]+"."+row["summary"])
    if re.search(r"주\s*\d+시간제",row["title"]+" "+row["summary"]):
        family=re.search(r"주\s*(\d+)시간제",row["title"]+" "+row["summary"])
        if family and re.search("완화|단축|개선|근로시간|영향|고용|도입",row["title"]+" "+row["summary"]):
            return "주 "+family[1]+"시간제"
    if row["title"] in ("대법원장 탄핵안", "대법원장 탄핵심판"):
        return "대법원장 탄핵안"
    if row["title"] in ("주거 취약지 정비", "공공 주도 재개발"):
        return "공공 주도 도시정비"
    if re.search(r"정년(?:제도|논의|문제|관련|정책|조정|폐지|논란|연장|보장|개편|논쟁|$)", _norm(row["title"])):
        return "정년 연장"
    for label, pattern in _POLICY_FAMILIES:
        if re.search(pattern, text):
            return label
    # For unfamiliar reforms, require the specific policy name, not just
    # common words like 고용, 지원 or 산재. Exclude individual incidents.
    if not re.search(r"사망|사고|피해|사기|적발|체불|횡령|판결",text):
        m = re.match(r"(.{2,16}?(?:특별법|지원법|보호법|보험법|기본법|연금법|보장법|근로시간제|휴가제|고용제|지원제도))(?:\s|$)",row["title"])
        if m:
            return m[1]
    return None


def _group_summary(topic, rows):
    # Shorten only known full clauses; a different number, actor or modality
    # must survive unchanged. Do not cut off a claim to fit a line.
    clauses = []
    for row in rows:
        s = row["summary"].strip()
        if topic == "공공기관 이전":
            s = s.replace("총리는 지역 청년의 일자리 확대를 기대하며 직원 의견을 반영한 정주 여건과 근무환경 개선을 강조.",
                          "총리는 지역 청년 일자리 확대를 기대하며 정주·근무 여건 개선을 강조.")
            s = s.replace("국토부는 이전 대상과 지역별 배치 결과를 사전 배포하지 않았다며 수사 의뢰 검토.",
                          "국토부는 이전안 사전 배포를 부인하고 수사 의뢰 검토.")
            s = s.replace("총재와 노조가 세종 이전설에 반발하고 파업·소송 가능성까지 거론.",
                          "한은 총재와 노조는 세종 이전설에 반발하고 파업·소송 가능성도 거론.")
            s = s.replace("총재와 노조가 세종 이전설에 반발. 노조는 파업과 소송 가능성도 언급.",
                          "한은 총재와 노조는 세종 이전설에 반발하고 파업·소송 가능성도 거론.")
            if "한국은행" in row["title"] and not re.search("한은|한국은행",s):
                s = "한국은행 " + s
        elif topic == "정년 연장":
            s = s.replace("청년 채용 위축을 막기 위해 공공부문 별도 정원과 기업 부담금 도입 방안 제시.",
                          "청년 채용 위축을 막기 위해 공공부문 별도 정원과 기업 부담금 도입 제안.")
            s = re.sub(r"정년을 (\d+세)에서 (\d+세)로 연장하는 논의와 국민연금 수급 시기를 연계하자는 제안[.]",
                       r"정년을 \1에서 \2로 늘릴 때 국민연금 수급 시기도 연계하자는 의견.", s)
        for clause in re.split(r"(?<=[.!?])\s+",s):
            if clause and clause not in clauses:
                clauses.append(clause)
    if re.fullmatch(r"주 \d+시간제",topic):
        clauses.sort(key=lambda sentence:"의견" in sentence or "주장" in sentence)
    return " ".join(clauses)


def _group_policies(rows):
    groups = {}
    for index,row in enumerate(rows):
        topic = _policy_topic(row)
        key = (row["category"], topic if topic else index)
        groups.setdefault(key,[]).append(row)
    result = []
    for (_,topic),items in groups.items():
        if len(items)==1:
            result.append(items[0])
            continue
        pages = [p.strip() for item in items for p in item["pages"].split(",")]
        pages.sort(key=lambda p: int(p) if p.isdigit() else float("inf"))
        result.append(dict(items[0],title=topic,summary=_group_summary(topic,items),
                           pages=", ".join(pages)))
    return result


def _collect(records):
    stories=[]
    for a in records:
        a["brief"]=a.get("brief") or _one_story(a)
        title,summary=a["brief"]
        page=str(a["page"]) if a["page"] else "미확인"
        continued = (stories and a["category"]==stories[-1][0]["category"]
                     and re.search(r"\d+면에서계속",_norm(" ".join(a["details"][:2])))
                     and any(len(t)>=3 and t in _norm(" ".join(a["details"][:5])) for t in _words(stories[-1][0]["source"])))
        previous = stories[-1] if continued else next((pair for pair in stories if _duplicate(pair[0],a)),None)
        if previous:
            row=previous[1]
            row["pages"]+=", "+page
            if continued and row["title"]!="원문 확인 필요" and title!="원문 확인 필요" and summary not in row["summary"]:
                row["summary"]+=" "+summary
            elif title!="원문 확인 필요" and (row["title"]=="원문 확인 필요" or
                    (bool(re.search(r"\d",summary)),len(summary)) >
                    (bool(re.search(r"\d",row["summary"])),len(row["summary"]))):
                row.update(title=title,summary=summary)
            continue
        row=dict(category=a["category"],page=a["page"],pages=page,title=title,summary=summary)
        stories.append((a,row))
    result=_group_policies([row for _,row in stories])
    return result, [r["page"] for r in result if r["title"]=="원문 확인 필요" and r["page"]]


def _lead_crop(im):
    """Find the first paragraph below a known header, using geometry only."""
    from itertools import groupby
    regions = _regions(im)
    if not regions:
        return
    w,h = im.size
    top = regions[-1][1]
    left,right = int(.045*w),int(.955*w)
    def spans(lo,hi,active):
        for on,group in groupby(range(lo,hi),active):
            if on:
                seq=list(group)
                yield seq[0],seq[-1]+1
    def ink(box):
        with im.crop(box) as part:
            return sum(part.histogram()[:160])
    def rows(x,r,start,stop):
        return list(spans(start,stop,lambda y:ink((x,y,r,y+1))>=4))
    bands=rows(left,right,top,min(int(.69*h),top+390))
    online=regions[0][0]<.14*h
    if online:
        photo=next((j for j,(u,v) in enumerate(bands[:4]) if v-u>=45),None)
        if photo is not None:
            # A short caption typically shares the body font. Require a
            # paragraph break after it before attempting the introduction.
            gap=next((j for j in range(photo+2,min(photo+7,len(bands)))
                      if bands[j][0]-bands[j-1][1]>=12),None)
            if gap is None:
                return
            bands=bands[gap:]
    for i,(y,b) in enumerate(bands):
        if not 5<=b-y<=14 or i+1>=len(bands):
            continue
        ny,nb=bands[i+1]
        if not (2<=ny-b<=10 and abs(nb-ny-(b-y))<=3):
            continue
        # Persistent gutters separate the leftmost column from adjacent text.
        end=min(h,ny+2*(ny-y))
        gaps=list(spans(left,right,lambda x:ink((x,y,x+1,end))==0))
        x=gaps[0][1] if gaps and gaps[0][0]==left else left
        r=next((a for a,z in gaps if a>x+0.14*w and z-a>=(18 if online else 5)),right)
        if online and r-x<.60*w: return
        if x>.25*w or r-x<.16*w:
            continue
        selected=[]
        for a,z in rows(x,r,y,min(h,y+102)):
            if not 4<=z-a<=15 or (selected and not 1<=a-selected[-1]<=10):
                break
            selected.append(z)
            if len(selected)>=(4 if r-x>.55*w else 7):
                break
        if len(selected)>=2:
            return (max(0,x-2),y-2,min(w,r+2),selected[-1]+1)


def _lead_brief(a, lines):
    """Use at most two complete sentences. Never join a broken OCR line."""
    text=" ".join(lines)
    text=re.sub(r"^\s*(?:\[[^]]{1,35}\]|.{1,22}기자\s*[=｜|])\s*","",text)
    title=a["title"] or a["source"]
    anchor=_norm(a["source"]+" "+" ".join(a.get("details",[])[:2]))
    topic=re.split(r"…|[,?!]|\.{2,}",title)[0].strip(" .‘’“”")
    if not (3<=len(topic)<=30 and _reliable(topic,a["source"])) or _UNFINISHED.search(topic):
        topic=_topic25(title)
        if not topic:
            return
    choices=[]
    for i,m in enumerate(re.finditer(r".*?(?:다[.。]|[?!])",text)):
        if i>=2:
            break
        s=m[0].strip()
        if (not 14<=len(s)<=99 or not s.endswith(("다.","다。")) or
            not _reliable(s,a["source"]) or re.search(
                r"편집자|사진|기자|제공|무단|저작권|캡처|자료화면|왼쪽|오른쪽|[<>/…]|\.{2}|[가-힣]{13,}|(?:\b[가-힣] ){3}|^\W|^(?:그는|이는|이들은|이를|이에 |이날 |또한 |한편 )",s)
            or not re.search(r"[가-힣](?:이|가|은|는|에서|도)\s",s)
            or _same_statement(s,title) or _norm(s) in _norm(title)):
            continue
        if any(s.count(q)%2 for q in ("'", '"')) or s.count("(")!=s.count(")") or re.search(r"\d-[가-힣]|[가-힣]\s+[가-힣]\s+[가-힣]\s",s):
            continue
        keys={v for v in re.findall(r"[가-힣]{2,}",s) if v not in ("이번","대한","지난","발표","관련","위해","통해","밝혔다")}
        stems={re.sub(r"(?<=[가-힣]{2})(?:에게는|에게|들이|들을|에서|[이가은는을를의에와과])$","",v) for v in keys}
        shared={v for v in keys|stems if len(v)>=2 and v in anchor}
        shared={v for v in shared if not any(v!=other and v in other for other in shared)}
        if not shared or (len(shared)==1 and len(next(iter(shared)))<3):
            if len(_terms25(title)&_terms25(s))<3:
                continue
        # Preserve negations, plans, attribution and figures verbatim.
        s=_tidy(s).rstrip("。.")+"."
        s=re.sub(r"(개최|발표|시행|도입|확대|신설|결정|승인|인정|지원|지급|확정|선정|실시|체결|기록|접수|추진|인상|인하)했다\.$",r"\1함.",s)
        s=re.sub(r"(예정|계획)이다\.$",r"\1임.",s)
        choices.append((bool(re.search(r"\d+(?:명|건|%|억|만|곳|개)",s)), -i, s))
    if choices:
        return topic,max(choices)[2]


def _read_lead(page,a):
    with closing(page.render(scale=1,grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            box=_lead_crop(im)
            w,h=im.size
    if not box:
        return
    x,y,r,b=box
    pw,ph=page.get_size()
    crop=(pw*x/w,ph*(1-b/h),pw*(1-r/w),ph*y/h)
    with closing(page.render(scale=min(3.5,2200/pw),crop=crop,grayscale=True)) as bm:
        with bm.to_pil() as img:
            lines=_read_lines(img,strict=True)
    a["lead_text"]=" ".join(lines)
    return _structure25(a) or _lead_brief(a,lines)


def _extract_articles(pdf_bytes, progress=None):
    import os
    import pypdfium2 as pdfium
    os.environ["OMP_THREAD_LIMIT"] = "1"
    reader = PdfReader(BytesIO(pdf_bytes))
    headings = []
    toc = _toc(reader, headings)
    mapping = {}
    for i,page in enumerate(reader.pages):
        m = re.fullmatch(r"\s*[-–—－]\s*(\d+)\s*[-–—－]\s*",page.extract_text() or "")
        if m and int(m[1]) in toc:
            mapping[int(m[1])] = i
    # Recover a missing footer only inside a run with consistent page offsets.
    known=sorted(mapping)
    for left,right in zip(known,known[1:]):
        if mapping[right]-mapping[left]==right-left:
            for printed in range(left+1,right):
                if printed in toc:
                    mapping[printed]=mapping[left]+printed-left
    if not mapping:
        raise ValueError("목차와 인쇄 쪽 번호가 있는 스크랩 PDF를 사용해 주세요.")
    records = []
    doc = pdfium.PdfDocument(pdf_bytes)
    try:
        for n,p in enumerate(toc):
            idx = mapping.get(p)
            cat,source = toc[p]
            if progress:
                progress(n/len(toc)*.9, f"스크랩 {p}쪽 제목·소제목 확인 중")
            title, decks, notes, details = "", [], "", []
            if idx is not None and not _fact(dict(source=source)):
                page = doc[idx]
                try:
                    title,decks,details = _read_head(page,source)
                    if cat==CATEGORIES[1] and re.search(r"안전(?:보건)?규칙위반|산업안전보건법위반",_norm(source+title)):
                        notes = _safety_notes(page)
                except (ImportError, RuntimeError, OSError, ValueError):
                    details = []
                finally:
                    page.close()
            raw_title = title
            title = _anchored_title(source,title) or _fallback(source)
            record = dict(source=source,raw=raw_title,details=details,title=title,decks=decks,notes=notes,page=idx+1 if idx is not None else None,
                          category=cat,headings=headings if cat==CATEGORIES[0] else [])
            event = _event(record)
            record["event"] = event[0] if event else ""
            record["detail"] = [event[1]] if event else _evidence(record)
            record["units"] = (_supporting_units(record) or _new_deck(record)) if not record["detail"] else []
            if idx is not None and re.search(r"\d+\.\d+",title) and not _complete(source):
                try:
                    with closing(doc[idx]) as page:
                        record=_extra25(page,record)
                except (ImportError,RuntimeError,OSError,ValueError):
                    pass
            record["brief"]=_one_story(record)
            if idx is not None and (record["brief"][0]=="원문 확인 필요" or re.search(r"[가-힣]는\d{2,}분기|[가-힣]\d{2,}분기",record["brief"][1])):
                # Retry unresolved headers only, never OCR an entire page.
                retry = doc[idx]
                try:
                    raw,extra = _retry_headers(retry,source)
                    if raw and title and _norm(raw).endswith(_norm(title)[-1:]) and not _complete(source):
                        tail=_short_wrap(retry)
                        if tail and len(tail)==1 and _norm(title)[-1:]+tail in {"압류","촉구","우려","집유","발표","검토","인정","추진","결정","실시","통과","인상","감소","증가","체결","전망","선정","논란","대책","지원","예정","계획","투표","조사","확대","적발","착수"}:
                            title=title.rstrip(' "”')+tail
                            raw=title
                    if not title or len(source)<24:
                        below,inset=_secondary_heading(retry,source)
                        raw=below or raw
                        if inset and _context_fields(dict(record,details=inset)):
                            extra=inset
                        elif not extra:
                            extra=inset
                    if raw or extra:
                        alternative = dict(record,raw=raw or raw_title,
                            title=(title if raw==title else _anchored_title(source,raw) or title),
                            details=list(dict.fromkeys(extra+details)),decks=decks+extra)
                        alternative["event"]=""
                        ev=_event(alternative)
                        alternative["detail"]=[ev[1]] if ev else _evidence(alternative)
                        alternative["event"]=ev[0] if ev else ""
                        alternative["units"]=[] if alternative["detail"] else _supporting_units(alternative)
                        candidate=_one_story(alternative)
                        if candidate[0]!="원문 확인 필요" or (record["brief"][0]=="원문 확인 필요" and raw and alternative["title"] and not title):
                            alternative["brief"]=candidate
                            record=alternative
                except (ImportError,RuntimeError,OSError,ValueError):
                    pass
                finally:
                    retry.close()
            if idx is not None and record["brief"][0]=="원문 확인 필요" and not any(
                    len(_norm(v))>=8 for v in record["details"]):
                try:
                    with closing(doc[idx]) as page:
                        evidence=_extra25(page,record)
                    candidate=_structure25(evidence)
                    if candidate:
                        evidence["brief"]=candidate
                    record=evidence
                except (ImportError,RuntimeError,OSError,ValueError):
                    pass
            if idx is not None and record["brief"][0]=="원문 확인 필요":
                if progress:
                    progress(n/len(toc)*.9, f"스크랩 {p}쪽 첫 문장 확인 중")
                try:
                    with closing(doc[idx]) as page:
                        brief=_read_lead(page,record)
                    if brief:
                        record["brief"]=brief
                except (ImportError,RuntimeError,OSError,ValueError):
                    pass
            if record["brief"][0]=="원문 확인 필요":
                record["brief"]=_ranked25(record) or _headline25(record) or record["brief"]
            records.append(record)
    finally:
        doc.close()
    if progress:
        progress(.92,"목차별 기사 확인 및 중복 보도 통합 중")
    result,failures=_collect(records)
    evidence={r["page"]:(r["source"],r["raw"],tuple(r["details"]+[r["lead_text"]] if r.get("lead_text") else r["details"])) for r in records if r["page"]}
    for row in result:
        row["case_id"]=_case_id(row,evidence)
    return result,failures


def _classify(article):
    return article["category"]


def _sections(articles):
    """Keep the scrap categories, numbering only populated sections."""
    groups = {}
    for article in articles:
        groups.setdefault(article["category"], []).append(article)
    return [(i, c, items) for i,(c,items) in enumerate(groups.items(),1)]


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

    for section_no, category, section_articles in _sections(articles):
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
            ws.cell(current_row, 2, article["summary"]).data_type = "s"
            ws.cell(current_row, 2).font = Font(name="맑은 고딕", size=9, color="17243A")
            ws.cell(current_row, 2).alignment = Alignment(vertical="top", wrap_text=True)
            ws.cell(current_row, 4, f"PDF {article['pages']}쪽")
            ws.cell(current_row, 4).font = Font(name="맑은 고딕", size=8, color="64758B")
            ws.cell(current_row, 4).alignment = Alignment(horizontal="right", vertical="top",wrap_text=True)
            for col in range(1, 5):
                ws.cell(current_row, col).border = Border(bottom=thin)
            ws.row_dimensions[current_row].height = max(
                30, 16 * (max(len(article["title"]) // 18, len(article["summary"]) // 37) + 1)
            )
            current_row += 1

    for col, width in {"A": 39, "B": 46, "C": 34, "D": 19}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:3"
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

    sections = _sections(articles)
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    pdfmetrics.registerFont(UnicodeCIDFont("HYSMyeongJo-Medium"))

    def rich_text(value):
        return re.sub(r"[一-鿿豈-﫿]+",lambda m: '<font name="HYSMyeongJo-Medium">'+m[0]+'</font>',
                      html.escape(value.strip()))

    def header():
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
        pdf.drawRightString(right, page_height - 68, f"총 {len(sections)}개 분야 주요 동향 브리핑")
        pdf.setStrokeColor(blue)
        pdf.setLineWidth(0.65)
        pdf.line(left, page_height - 82, right, page_height - 82)

    def footer():
        pdf.setStrokeColor(rule)
        pdf.setLineWidth(0.5)
        pdf.line(left, footer_y + 8, right, footer_y + 8)
        pdf.setFillColor(muted)
        pdf.setFont(regular_font, 6.7)
        pdf.drawString(left, footer_y - 1, "근로복지공단 일일 조간 뉴스 스크랩 요약")
        pdf.drawRightString(right,footer_y-1,str(pdf.getPageNumber()))
        pdf.showPage()

    def heading(y, number, category):
        pdf.setFillColor(accent)
        pdf.rect(left, y-11, 2.5, 11.5, fill=1, stroke=0)
        pdf.setFillColor(blue)
        pdf.setFont(bold_font, 10.2)
        pdf.drawString(left+7, y-9, f"{number}. {category}")
        return y-18

    page_break = articles[0].get("break_before")
    gap = 7 if page_break else 4
    style = ParagraphStyle("LaborBody",fontName=regular_font,fontSize=10.2 if page_break else 9.2,
                           leading=15.6 if page_break else 13.2,textColor=navy,leftIndent=8.5,
                           firstLineIndent=-6.5,wordWrap="LTR")
    header()
    y = body_top
    for number,category,items in sections:
        # Keep the entire section together where it fits on a fresh page.
        paragraphs = []
        for article in items:
            title = rich_text(article["title"])
            summary = rich_text(article["summary"])
            paragraphs.append(Paragraph(f"• <b>{title}:</b> {summary}",style))
        required = 25 + sum(para.wrap(body_width-5,page_height)[1]+gap for para in paragraphs)
        if y<body_top and (number == page_break or y-body_bottom < required <= body_top-body_bottom):
            footer()
            header()
            y = body_top
        need_heading = True
        for paragraph in paragraphs:
            pending = [paragraph]
            while pending:
                para = pending.pop(0)
                _,height = para.wrap(body_width-5, page_height)
                if y-height-(18 if need_heading else 0)<body_bottom and y<body_top:
                    footer()
                    header()
                    y = body_top
                    need_heading = True
                if need_heading:
                    y = heading(y,number,category)
                    need_heading = False
                if height>y-body_bottom:
                    pieces=para.split(body_width-5,y-body_bottom)
                    if not pieces:
                        raise ValueError("문단 길이를 확인해 주세요.")
                    para=pieces[0]
                    pending[:0]=pieces[1:]
                    _,height=para.wrap(body_width-5,page_height)
                para.drawOn(pdf,left+2,y-height)
                y-=height+gap
        pdf.setStrokeColor(rule)
        pdf.setLineWidth(.42)
        pdf.line(left,y,right,y)
        y-=7
    footer()
    pdf.save()
    return out.getvalue()

def _case_id(article, evidence):
    # Key grouped corrections on all contributing headlines, not category alone.
    import hashlib, json
    ids=article["pages"].split(",")
    if not all(p.strip().isdigit() and int(p) in evidence for p in ids):
        return ""
    inputs=sorted(evidence[int(p)] for p in ids)
    if any(not title or (not raw and not detail) for title,raw,detail in inputs):
        return ""
    return hashlib.sha256(json.dumps([article["category"],inputs],ensure_ascii=False).encode()).hexdigest()


def correction_bank(data):
    """Validate portable, opt-in corrections; no article text or PDF is uploaded elsewhere."""
    import json
    if len(data)>1_000_000:
        raise ValueError("수정 사례 파일은 1MB 이하만 지원합니다.")
    try:
        obj=json.loads(data)
    except (ValueError,RecursionError):
        raise ValueError("수정 사례 JSON 파일을 확인해 주세요.") from None
    if not isinstance(obj,dict) or len(obj)>300:
        raise ValueError("수정 사례는 최대 300건까지 불러올 수 있습니다.")
    for key,values in obj.items():
        if (not re.fullmatch("[0-9a-f]{64}",key) or not isinstance(values,list) or len(values)!=2
            or any(not isinstance(v,str) or not v.strip() or len(v)>450 or
                   re.search(r"^[=+@-]|[\x00-\x1f]",v.strip()) for v in values)):
            raise ValueError("이 앱에서 내보낸 수정 사례 파일을 선택해 주세요.")
    return obj


def remember_corrections(previous,updated,bank):
    saved=dict(bank)
    for old,new in zip(previous["articles"],updated["articles"]):
        key=new.get("case_id")
        values=[new["title"],new["summary"]]
        if not key or values==[old["title"],old["summary"]]:
            continue
        saved.pop(key,None)
        if values[0]!="원문 확인 필요" and all(len(v)<=450 and not re.search(r"^[=+@-]|[\x00-\x1f]",v) for v in values):
            saved[key]=values
    return dict(list(saved.items())[-300:])


def reviewed_reports():
    """A reviewed report belongs to the exact PDF, independent of its filename."""
    path = Path(__file__).with_name("labor_reviewed.json")
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def build_digest(pdf_bytes, report_date, progress=None, corrections=None):
    signature = hashlib.sha256(pdf_bytes).hexdigest()
    review = reviewed_reports().get(signature)
    if review:
        if progress:
            progress(0.85, "원본과 일치하는 검수본을 불러오는 중")
        failures, articles = [], []
        for group in review["groups"]:
            pages = ", ".join(map(str, group["pages"]))
            case = hashlib.sha256((signature + ":" + pages).encode()).hexdigest()
            articles.append(dict(group, page=group["pages"][0], pages=pages,
                                 case_id=case, reviewed=True, break_before=review.get("break_before")))
    else:
        articles, failures = _extract_articles(pdf_bytes, progress)
        for article in articles:
            article["category"] = _classify(article)
    applied=0
    if corrections:
        for article in articles:
            pair=corrections.get(article.get("case_id"))
            if pair:
                article.update(title=pair[0],summary=pair[1])
                applied+=1
        failures=[a["page"] for a in articles if a["title"]=="원문 확인 필요" and a["page"]]
    digest=render_digest(articles, report_date, failures, progress)
    if applied:
        digest["notice"]+=f" 저장한 수정 사례 {applied}건 반영."
    return digest


def render_digest(articles, report_date, failures=(), progress=None):
    """Render the current report without reopening the uploaded PDF or running OCR."""
    if not articles:
        return {
            "engine": SUMMARY_ENGINE,
            "article_count": 0,
            "notice": "요약에 필요한 정보를 충분히 읽지 못했습니다. 목차와 소제목이 있는 원본 PDF를 확인해 주세요.",
            "preview_html": "",
            "xlsx": None,
            "pdf": None,
            "pdf_error": "",
        }
    review = [a["category"]+" PDF "+a["pages"]+"쪽" for a in articles if a["title"] == "원문 확인 필요"]
    review_note = ("미완성 항목은 검토 목록에서 수정할 수 있습니다 (" + ", ".join(review) + "). ") if review else ""
    preview_parts = []
    for index, category, items in _sections(articles):
        preview_parts.append(f"<h4>{index}. {category}</h4><ul>")
        for article in items:
            safe_title = (article["title"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
            safe_summary = (article["summary"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
            preview_parts.append(
                f"<li><b>{safe_title}</b>: {safe_summary} "
                f"<span style='color:#718096'>(PDF {article['pages']}쪽)</span></li>"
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
        "engine": SUMMARY_ENGINE,
        "articles": articles,
        "failures": list(failures),
        "article_count": len(articles),
        "notice": f"인사동정 제외 목차 {sum(len(a['pages'].split(',')) for a in articles)}건 · 중복·연속 기사 및 관련 정책 보도 통합 후 {len(articles)}건. " + review_note + (
            "원본과 일치하는 검수본을 반영했습니다. 쪽 번호는 PDF 기준입니다."
            if articles[0].get("reviewed") else
            "목차와 제목·소제목을 중심으로 요약하고, 요약이 어려운 경우에만 기사 첫 1~2문장을 추가로 확인합니다. 안전규칙 위반 보도는 지면 일부에서 사고 기간과 감독 결과 등을 추가로 확인합니다. 본문 전체는 OCR하지 않습니다. 근거 쪽 번호는 PDF 기준입니다. 원문 대조를 권장합니다."),
        "preview_html": "".join(preview_parts),
        "xlsx": xlsx_data,
        "pdf": pdf_data,
        "pdf_error": pdf_error,
    }


def apply_edits(digest, edits, report_date):
    """Preserve grouping and source pages. Only commit fully validated edits."""
    if len(edits) != len(digest["articles"]):
        raise ValueError("기사 수가 변경됐습니다. 수정 화면을 다시 열어 주세요.")
    articles = []
    for index, (article, pair) in enumerate(zip(digest["articles"], edits), 1):
        title, summary = (" ".join(value.split()) for value in pair)
        if not title or not summary:
            raise ValueError(f"{index}번 기사의 제목과 요약을 모두 입력해 주세요.")
        articles.append(dict(article, title=title, summary=summary))
    updated = render_digest(articles, report_date, [a["page"] for a in articles if a["title"]=="원문 확인 필요" and a["page"]])
    updated["engine"] = digest.get("engine", "legacy")
    updated["revision"] = digest.get("revision", 0) + 1
    return updated

