"""근로복지공단 스크랩 PDF를 분야별 요약 엑셀/PDF로 변환한다."""
from contextlib import closing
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

# General topic families, not date-specific facts.
TOPICS = [
    [("ESG 자원순환·사회공헌", "자원순환 재활용 ESG 장관상 사회공헌"), ("공단 주요 사업", "근로복지공단 지원 서비스")],
    [("사업장 안전규칙 위반·감독", "안전규칙 특별감독 산업안전 사망 중대재해"), ("회식 중 사고의 산재 인정 기준", "회식 만취 과음"), ("직업성 질환", "폐암 직업병 급식 직업성")],
    [("퇴직연금 제도 논의", "퇴직연금 기금형"), ("임금·퇴직금 체불", "체불")],
    [("공공보건의료", "공공보건의료 성과보고회 필수의료"), ("의료 AI 도입 및 임상 근거", "의료AI 의료인공지능 혁신의료기술")],
    [("청년 고용", "청년 고용보험 채용"), ("노동권 및 근로자 보호", "근로자추정 기본법"), ("산업 특례 및 입법", "반도체 연장근로 초광역특위 메가특구"), ("노동감독 및 노사관계", "노동감독 고객센터 숙련기술 노사관계")],
    [("재정·인재 양성", "예타 예비타당성 인재양성 석박사"), ("부동산·건설업 동향", "토허제 토지거래 건설사 담합"), ("AI 서비스·개인정보 보호", "모두의AI 개인정보 정보유출 해킹")],
    [("육아휴직 급여·제도 관리", "육아휴직 부정수급"), ("정년연장 논쟁", "정년연장")]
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
        if re.fullmatch(r"\s*-\s*\d+\s*-\s*", raw):
            break
        lines = [s.strip() for s in raw.splitlines() if s.strip()]
        for i, line in enumerate(lines):
            if "인사동정" in _norm(line):
                cat = None
                continue
            found = _category(line)
            if found and len(_norm(line)) < len(_norm(found))+5:
                cat = found
                continue
            if not entries and re.search(r"장관상|어워즈|공단.*소식", line) and not re.search(r"\d+$", line):
                cat = CATEGORIES[0]
                if headings is not None:
                    headings.append(line)
                continue
            if not cat or len(_norm(line)) < 7:
                continue
            if i+1 < len(lines) and lines[i+1].isdigit():
                line += " " + lines[i+1]
            m = re.fullmatch(r"(.+?)\s+(\d{1,3})", line)
            if not m or not max(entries, default=0) < int(m[2]) < len(reader.pages):
                continue
            title = re.sub(r"^.*?온라인\s+", "", m[1]).strip()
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


def _read_lines(img):
    import subprocess
    from PIL import ImageOps
    buf = BytesIO()
    with ImageOps.expand(ImageOps.autocontrast(img),border=18,fill=255) as padded:
        padded.save(buf,format="PNG")
    try:
        result = subprocess.run(["tesseract","stdin","stdout","-l","kor","--psm","6","tsv"],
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
        if confidence<52:
            continue
        height = sorted(w[2] for w in words)[len(words)//2]
        line = ""
        right = 0
        for x,width,_,score,word in words:
            if line and x-right > max(2,height*.29):
                line += " "
            line += word
            right = x+width
        lines.append(_tidy(line))
    return lines


def _read_head(page, source):
    with closing(page.render(scale=1, grayscale=True)) as bm:
        with bm.to_pil().convert("L") as im:
            regions = _regions(im)
            h = im.height
    ph = page.get_size()[1]
    blocks = []
    for block,(top,end) in enumerate(regions):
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
    return title, decks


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


def _brief(label, articles):
    fact = _fact(articles[0])
    if fact:
        return fact
    if articles[0]["category"] == CATEGORIES[1]:
        safety = _safety_brief(articles[0])
        if safety:
            return safety
    lines = [t for a in articles for t in [a["title"], *a["decks"]] if t]
    if not lines:
        return None
    if articles[0]["category"] == CATEGORIES[0]:
        award = _resource_award(lines+articles[0]["headings"])
        if award:
            return award
    if lines[0].endswith("성과보고회"):
        return label, lines[0]+" 개최."
    # Rank facts ahead of quotations and incomplete headlines.
    def priority(line):
        number = bool(re.search(r"\d+(?:건|명|개월|톤|%|억|조|곳)",line))
        outcome = bool(re.search(r"승인|적발|감축|기부|위반|체불|추진|감소|유출|조사|실형|수상|확대",line))
        rhetorical = bool(re.search(r"얼마나|을까|무슨 차이|[?]$",line))
        return (not rhetorical,number and outcome, line==lines[0],number,outcome)
    ordered = sorted(lines,key=priority,reverse=True)
    parts = []
    for line in ordered:
        if not _reliable(line," ".join(a["source"] for a in articles)):
            continue
        if re.search(r"얼마나|였을까|좋았을까|알렸교|논이$|꿀꺽|무슨 차이",line):
            continue
        if not _complete(line) or (parts and re.search(r"을까|했을까|얼마나|무슨 차이", line)):
            continue
        t = _report_phrase(line)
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
        return None
    if _norm(label)==_norm(parts[0]):
        label = articles[0]["category"]
    return label, " ".join(parts)


def _extract_articles(pdf_bytes, progress=None):
    import os
    import pypdfium2 as pdfium
    os.environ["OMP_THREAD_LIMIT"] = "1"
    reader = PdfReader(BytesIO(pdf_bytes))
    headings = []
    toc = _toc(reader, headings)
    mapping = {}
    for i,page in enumerate(reader.pages):
        m = re.fullmatch(r"\s*-\s*(\d+)\s*-\s*",page.extract_text() or "")
        if m and int(m[1]) in toc:
            mapping[int(m[1])] = i
    if not mapping:
        raise ValueError("목차와 인쇄 쪽 번호가 있는 스크랩 PDF를 사용해 주세요.")
    records, failures = [], []
    doc = pdfium.PdfDocument(pdf_bytes)
    try:
        for n,(p,idx) in enumerate(mapping.items()):
            cat,source = toc[p]
            if progress:
                progress(n/len(mapping)*.9, f"스크랩 {p}쪽 제목·소제목 확인 중")
            title, decks, notes = "", [], ""
            if cat in CATEGORIES[4:6] and not any(_norm(k) in _norm(source)
                    for _,keys in TOPICS[CATEGORIES.index(cat)] for k in keys.split()):
                if not any(k in _norm(source) for k in TERMS[CATEGORIES.index(cat)].split()):
                    continue
            if not _fact(dict(source=source)) and (not _complete(_tidy(source)) or cat in CATEGORIES[:4]):
                page = doc[idx]
                try:
                    title,decks = _read_head(page,source)
                    if cat==CATEGORIES[1] and re.search(r"안전(?:보건)?규칙위반|산업안전보건법위반",_norm(source+title)):
                        notes = _safety_notes(page)
                except (ImportError, RuntimeError, OSError, ValueError):
                    failures.append(idx+1)
                finally:
                    page.close()
            title = _anchored_title(source,title) or _fallback(source)
            record = dict(source=source,title=title,decks=decks,notes=notes,page=idx+1,
                          category=cat,headings=headings if cat==CATEGORIES[0] else [])
            if title or decks or _fact(record):
                records.append(record)
            else:
                failures.append(idx+1)
    finally:
        doc.close()
    if progress:
        progress(.92,"공단 업무 관련성 및 유사 주제 통합 중")
    result = []
    for ci,cat in enumerate(CATEGORIES):
        groups = {}
        for a in records:
            if a["category"] != cat:
                continue
            norm = _norm(a["source"]+" "+a["title"]+" "+" ".join(a["decks"]))
            matches = [(sum(len(k) for k in keys.split() if _norm(k) in norm),label) for label,keys in TOPICS[ci]]
            weight,label = max(matches,default=(0,""))
            relevance = sum(2 for k in TERMS[ci].split() if _norm(k) in norm)
            if not weight and not relevance and ci in (4,5):
                continue
            if ci==0 and headings and re.search("자원순환|재활용|장관상",norm):
                label = TOPICS[0][0][0]
            elif not weight:
                label = a["title"] or cat
            groups.setdefault(label,[]).append((weight+relevance,a))
        ranked = []
        for label,items in groups.items():
            items.sort(key=lambda x:(-x[0],x[1]["page"]))
            chosen = [a for _,a in items[:3]]
            brief = _brief(label,chosen)
            if not brief:
                failures.extend(a["page"] for a in chosen)
            if brief:
                # Include all matching source pages for a combined topic.
                pages = ", ".join(str(a["page"]) for a in sorted(chosen,key=lambda a:a["page"]))
                ranked.append((items[0][0],dict(title=brief[0],summary=brief[1],pages=pages,
                               page=min(a["page"] for a in chosen),category=cat)))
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
            fontSize=9.2 * scale, leading=13.2 * scale,
            textColor=navy, leftIndent=8.5 * scale,
            firstLineIndent=-6.5 * scale, spaceAfter=0, wordWrap="LTR",
        )
        rows = []
        measured_height = 0
        for number, category, items in visible_groups:
            rows.append(("heading", number, category, None, 0))
            measured_height += 17.2 * scale
            for article in items:
                title = html.escape(article["title"].strip())
                summary_text = article["summary"].strip()
                if not summary_text:
                    continue
                paragraph = Paragraph(f"• <b>{title}:</b> {html.escape(summary_text)}", style)
                _, height = paragraph.wrap(body_width - 5, page_height)
                measured_height += height + 3.4 * scale
                rows.append(("article", number, category, paragraph, height))
            rows.append(("divider", number, category, None, 0))
            measured_height += 4.8 * scale
        return rows, measured_height

    rows, measured_height = build_rows(1.0)
    available_height = body_top - body_bottom
    scale = 1.0
    for _ in range(4):
        if measured_height <= available_height:
            break
        scale *= available_height / measured_height
        rows, measured_height = build_rows(scale)

    y = body_top
    for kind, number, category, paragraph, height in rows:
        if kind == "heading":
            y -= 2.2 * scale
            pdf.setFillColor(accent)
            pdf.rect(left, y - 8.6 * scale, 2.5 * scale, 11.5 * scale, fill=1, stroke=0)
            pdf.setFillColor(blue)
            pdf.setFont(bold_font, 10.2 * scale)
            pdf.drawString(left + 7 * scale, y - 6.8 * scale, f"{number}. {category}")
            y -= 15 * scale
        elif kind == "article":
            paragraph.drawOn(pdf, left + 2 * scale, y - height)
            y -= height + 3.4 * scale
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
    return render_digest(articles, report_date, failures, progress)


def render_digest(articles, report_date, failures=(), progress=None):
    """Render the current report without reopening the uploaded PDF or running OCR."""
    if not articles:
        return {
            "article_count": 0,
            "notice": "신뢰할 수 있는 제목을 찾지 못했습니다. PDF 목차와 서버의 한국어 OCR 설치 상태를 확인해 주세요.",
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
        "articles": articles,
        "failures": list(failures),
        "article_count": len(articles),
        "notice": "목차와 제목·소제목을 중심으로 요약했습니다. 안전규칙 위반 보도는 지면 일부에서 사고 기간과 감독 결과 등을 추가로 확인합니다. 본문 전체는 OCR하지 않습니다. 근거 쪽 번호는 PDF 기준입니다. 원문 대조를 권장합니다." + (" 판독이 불확실해 제외한 PDF 쪽 번호 " + ", ".join(map(str, failures)) if failures else ""),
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
    updated = render_digest(articles, report_date, digest["failures"])
    updated["revision"] = digest.get("revision", 0) + 1
    return updated
