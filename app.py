from pathlib import Path
from datetime import datetime, timezone, timedelta
import base64
import json
import io
import re
import zipfile
from decimal import Decimal, ROUND_HALF_UP

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests
from bs4 import BeautifulSoup

import kepco_collect
import kepco_hwp
import kepco_images
import kepco_top
import cheongsong_headline
import goseong_macro
import labor_welfare_summary


from data_services import (
    fetch_keywords,
    fetch_headlines,
    error_message,
)


# ==================================================
# 1. 기본 설정
# ==================================================
st.set_page_config(
    page_title="AI 큐레이터 | 일일브리핑",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).resolve().parent
KST = timezone(timedelta(hours=9))
WEEKDAYS = "월화수목금토일"

HTML_CANDIDATES = [
    BASE_DIR / "briefing.html",
    BASE_DIR / "일일브리핑_통합작성기.html",
    BASE_DIR / "조간브리핑_통합작성기_서버연결.html",
    BASE_DIR / "조간브리핑_통합작성기.html",
    BASE_DIR / "완성본_조간브리핑_통합작성기.html",
    BASE_DIR / "조간브리핑_통합편집_130836.html",
]

HTML_PATH = next(
    (path for path in HTML_CANDIDATES if path.is_file()),
    None,
)

LOGO_PATH = BASE_DIR / "ai_curator_logo.png"

# 한국전력공사 자동보고서 프로그램(Windows용) 압축 파일
KEPCO_ZIP_PATH = BASE_DIR / "KepcoReport_v6.zip"
KEPCO_GUIDE_NAME = "KepcoReport_v6/사용방법.txt"

if "page" not in st.session_state:
    st.session_state.page = "home"

if "eff_subtab" not in st.session_state:
    st.session_state.eff_subtab = "monitoring"

if "sum_subtab" not in st.session_state:
    st.session_state.sum_subtab = "mss"


def today_title():
    """오늘 날짜 제목: '26. 11. 13(금)"""
    now = datetime.now(KST)
    return f"'{now:%y}. {now.month}. {now.day}({WEEKDAYS[now.weekday()]})"


def _monitoring_cell_text(value):
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def _monitoring_report_date(filename):
    match = re.search(r"(?<!\d)(20\d{2})[-_.]?(\d{1,2})[-_.]?(\d{1,2})(?!\d)", str(filename))
    if match:
        try:
            return datetime(int(match.group(1)), int(match.group(2)), int(match.group(3))).date()
        except ValueError:
            pass
    return datetime.now(KST).date()


def build_monitoring_txt(df_articles, uploaded_filename=""):
    """기사 목록 엑셀을 조간 언론보도 TXT 양식으로 변환한다."""
    if df_articles is None or df_articles.empty:
        raise ValueError("기사 목록 시트에 입력된 자료가 없습니다.")

    header_map = {
        re.sub(r"\s+", "", str(column)).lower(): column
        for column in df_articles.columns
    }

    def find_column(*aliases):
        for alias in aliases:
            normalized = re.sub(r"\s+", "", alias).lower()
            if normalized in header_map:
                return header_map[normalized]
        return None

    title_col = find_column("기사제목", "제목", "title")
    press_col = find_column("매체명", "언론사", "신문사", "press")
    page_col = find_column("지면번호", "지면", "page")
    naver_url_col = find_column("naver수집url", "네이버수집url", "수집url", "네이버url")
    article_url_col = find_column("기사url", "기사링크", "url", "링크")

    if title_col is None or press_col is None:
        raise ValueError("엑셀 첫 행에서 '기사 제목'과 '매체명' 열을 찾지 못했습니다.")

    report_date = _monitoring_report_date(uploaded_filename)
    date_label = f"{report_date.month:02d}.{report_date.day:02d}({WEEKDAYS[report_date.weekday()]}) 조간 언론보도 요약입니다"
    has_ministry_header = any(
        _monitoring_cell_text(value) == "<문체부 관련>"
        for value in df_articles[title_col].tolist()
    )
    lines = [date_label, ""]
    if not has_ministry_header:
        lines.extend(["<문체부 관련>", ""])

    article_count = 0
    missing_url_count = 0
    for excel_row, (_, row) in enumerate(df_articles.iterrows(), start=2):
        title = _monitoring_cell_text(row.get(title_col))
        press = _monitoring_cell_text(row.get(press_col))
        page = _monitoring_cell_text(row.get(page_col)) if page_col is not None else ""
        naver_url = _monitoring_cell_text(row.get(naver_url_col)) if naver_url_col is not None else ""
        article_url = _monitoring_cell_text(row.get(article_url_col)) if article_url_col is not None else ""

        if not title:
            continue
        if not press and not page and not naver_url and not article_url and title.startswith(("*", "<")):
            if lines[-1] != "":
                lines.append("")
            lines.extend([title, ""])
            continue
        if not press:
            raise ValueError(f"엑셀 {excel_row}행의 매체명이 비어 있습니다.")

        if lines[-1] != "":
            lines.append("")
        page_text = f", {page}" if page else ""
        lines.append(f"■ {title}({press}{page_text})")
        url = naver_url or article_url
        if url:
            lines.append(url)
        else:
            missing_url_count += 1
        lines.append("")
        article_count += 1

    while lines and lines[-1] == "":
        lines.pop()
    if article_count == 0:
        raise ValueError("TXT로 변환할 기사 행을 찾지 못했습니다.")
    return "\r\n".join(lines), article_count, missing_url_count, report_date


# ==================================================
# 2. 화면 및 서브탭 이동
# ==================================================
def go_home():
    st.session_state.page = "home"


def go_editor():
    st.session_state.editor_ready = False
    st.session_state.page = "editor"


def go_efficiency():
    st.session_state.page = "efficiency"


def _browser_report(payload):
    """Validate browser data before using the existing report templates."""
    if not isinstance(payload, dict) or type(payload.get("total")) is not int:
        raise ValueError("결과 형식을 확인해 주세요.")
    when = datetime.strptime(str(payload.get("date")), "%Y-%m-%d").date()
    groups = payload.get("groups")
    if not isinstance(groups, list) or not 1 <= len(groups) <= payload["total"] <= 300:
        raise ValueError("목차와 결과 건수가 일치하지 않습니다.")
    valid = set(labor_welfare_summary.CATEGORIES) | {"지역소식", "지역소식 등"}
    seen, articles = set(), []
    for g in groups:
        if not isinstance(g, dict) or not isinstance(g.get("category"), str) or g["category"] not in valid:
            raise ValueError("분야 이름을 확인해 주세요.")
        pages = g.get("pages")
        if (not isinstance(pages, list) or not pages or len(pages)>300 or
                any(type(v) is not int or not 1 <= v <= 300 for v in pages) or
                len(set(pages)) != len(pages) or seen.intersection(pages)):
            raise ValueError("원문 쪽 번호가 중복됐거나 범위를 벗어났습니다.")
        seen.update(pages)
        for k,limit in (("title",52),("summary",400)):
            v=g.get(k)
            if (not isinstance(v,str) or not v.strip() or len(v)>limit or
                    re.search(r"^[=+@-]|[\x00-\x08\x0b-\x1f]", v.strip())):
                raise ValueError(f"PDF {pages[0]}쪽의 제목과 요약 길이, 첫 글자를 확인해 주세요.")
        articles.append(dict(category=g["category"], page=pages[0],
                             pages=", ".join(map(str,pages)), title=g["title"].strip(),
                             summary=" ".join(g["summary"].split())))
    if len(seen) != payload["total"]:
        raise ValueError("누락된 목차 기사가 있습니다.")
    return when, articles


def _browser_mode():
    browser = components.declare_component("labor_browser_ai",path=str(Path(__file__).resolve().parent / "browser_ai"))
    value = browser(reviews=labor_welfare_summary.reviewed_reports(), today=datetime.now(KST).date().isoformat(), key="labor_local_browser_v1", default=None)
    if not value or (isinstance(value,dict) and value.get("reset")):
        st.session_state.pop("labor_browser_files",None)
        return
    try:
        day, articles = _browser_report(value)
        review = labor_welfare_summary.reviewed_reports().get(value.get("review_id"))
        if review and [g["pages"] for g in value["groups"]] == [g["pages"] for g in review["groups"]]:
            for article in articles:
                article["break_before"] = review.get("break_before")
        cached = st.session_state.get("labor_browser_files")
        if not cached or cached[0] != value:
            result = labor_welfare_summary.render_digest(articles,day)
            st.session_state["labor_browser_files"] = (value,result)
        else:
            result = cached[1]
    except (TypeError,ValueError) as exc:
        st.error(f"브라우저 요약을 확인해 주세요. {exc}")
        return
    except Exception:
        st.error("파일을 만들지 못했습니다. 문장 길이와 특수 문자를 확인해 주세요.")
        return
    st.success(f"{day:%Y. %m. %d.} · 목차 {value['total']}건 · 통합 요약 {len(articles)}건")
    if result.get("pdf_error"):
        st.warning(result["pdf_error"])
    for ext,label,mime in (("xlsx","엑셀","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                            ("pdf","PDF","application/pdf")):
        if result.get(ext):
            st.download_button(f"요약 {label} 다운로드",result[ext],
                               file_name=f"근로복지공단_핵심요약_{day:%Y%m%d}.{ext}",
                               mime=mime,key="browser_export_"+ext)
    st.markdown(result["preview_html"],unsafe_allow_html=True)


def go_summary():
    st.session_state.page = "summary"


def set_eff_subtab(tab_name):
    st.session_state.eff_subtab = tab_name


def set_sum_subtab(tab_name):
    st.session_state.sum_subtab = tab_name


# ==================================================
# 3. 파일 읽기 및 기사 발췌 로직
# ==================================================
def file_to_base64(path):
    return base64.b64encode(
        path.read_bytes()
    ).decode("ascii")


def read_text_file(path):
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        return path.read_text(
            encoding="cp949",
            errors="replace",
        )


def read_kepco_guide():
    """압축 파일 안의 사용방법.txt를 읽어 화면에 보여 주기 위한 함수"""
    try:
        with zipfile.ZipFile(KEPCO_ZIP_PATH) as zf:
            return zf.read(KEPCO_GUIDE_NAME).decode("utf-8-sig")
    except Exception:
        return None


def extract_article_summary(url):
    """URL에 직접 접근하여 기사 본문 또는 공개 설명문을 발췌하는 함수"""
    if not url or not str(url).startswith("http"):
        return None

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }

    try:
        response = requests.get(url, headers=headers, timeout=5)
        if response.status_code != 200:
            return f"[요약 불가] 페이지 접근 실패 (HTTP 상태 코드: {response.status_code})"

        # 인코딩이 헤더에 없는 언론사 한글 깨짐 방지
        response.encoding = response.apparent_encoding

        soup = BeautifulSoup(response.text, 'html.parser')

        for script in soup.find_all('script', type='application/ld+json'):
            try:
                data = json.loads(script.string)
                if isinstance(data, dict) and data.get('articleBody'):
                    body = data['articleBody'].strip()
                    return body[:300] + "..." if len(body) > 300 else body
            except Exception:
                pass

        article_tags = soup.find_all(
            ['article', 'div'],
            class_=['article_body', 'news_body', 'article-view', 'content'],
        )
        for tag in article_tags:
            text = tag.get_text(strip=True)
            if len(text) > 50:
                return text[:300] + "..." if len(text) > 300 else text

        meta_desc = soup.find('meta', property='og:description') or soup.find('meta', attrs={'name': 'description'})
        if meta_desc and meta_desc.get('content'):
            desc = meta_desc.get('content').strip()
            return f"[설명문 발췌] {desc}"

        return "[요약 불가] 본문 영역을 추출할 수 없습니다 (유료/로그인/차단 페이지 가능성)."

    except requests.exceptions.Timeout:
        return "[요약 불가] 페이지 요청 시간 초과 (Timeout)"
    except Exception as e:
        return f"[요약 불가] 오류 발생: {str(e)}"



# ---------- 한국전력공사 자동보고서 (한글 파일 생성) ----------
KEPCO_TEMPLATE_NAME = "KepcoReport_v6/template.hwp"
DIR_LABELS = {"up": "▲ 상승", "down": "▼ 하락", "flat": "- 보합"}
DIR_KEYS = list(DIR_LABELS.keys())
NUM_RE = re.compile(r"^\d[\d,]*(?:\.\d+)?$")


def load_kepco_template():
    if KEPCO_ZIP_PATH.is_file():
        with zipfile.ZipFile(KEPCO_ZIP_PATH) as zf:
            return zf.read(KEPCO_TEMPLATE_NAME)
    alt = BASE_DIR / "template.hwp"
    if alt.is_file():
        return alt.read_bytes()
    raise FileNotFoundError("KepcoReport_v6.zip(또는 template.hwp)를 찾을 수 없습니다.")


def kepco_collect_cb():
    """[자동 수집] 버튼: 값을 모아 입력칸에 채운다."""
    data = kepco_collect.collect_all()
    status = {}
    for key in ("domestic", "us", "fx", "kospi", "kosdaq"):
        v = data[key]
        ok = v.get("ok")
        status[key] = "" if ok else v.get("reason", "수집 실패")
        st.session_state[f"kp_{key}_price"] = v.get("priceText", "") if ok else ""
        st.session_state[f"kp_{key}_change"] = v.get("changeText", "") if ok else ""
        st.session_state[f"kp_{key}_ratio"] = v.get("ratioText", "") if ok else ""
        st.session_state[f"kp_{key}_dir"] = v.get("direction", "flat") if ok else "flat"
    for key in ("smp", "dubai"):
        v = data[key]
        ok = v.get("ok")
        status[key] = "" if ok else v.get("reason", "수집 실패")
        st.session_state[f"kp_{key}_price"] = v.get("priceText", "") if ok else ""
        st.session_state[f"kp_{key}_date"] = v.get("sourceDate", "") if ok else ""
    st.session_state.kp_status = status
    st.session_state.kp_collected_at = datetime.now(KST).strftime("%H:%M:%S")
    st.session_state.pop("kp_result", None)


def _kp_num(label, text, errors, allow_empty=False):
    t = str(text or "").strip().replace("▲", "").replace("▼", "").lstrip("+-").strip()
    if not t and allow_empty:
        return ""
    if not NUM_RE.match(t):
        errors.append(f"{label}: 숫자를 확인해 주세요 ('{text}')")
        return None
    return t


def _kp_price2(label, text, errors):
    t = _kp_num(label, text, errors)
    if t is None:
        return None
    d = Decimal(t.replace(",", ""))
    return {"price": float(d), "priceText": format(d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP), "f")}


def kepco_generate():
    """입력칸의 값으로 한글 파일을 만들어 session_state에 저장한다."""
    ss = st.session_state
    errors = []
    names = {"domestic": "한국전력(국내)", "us": "한국전력(미국)", "fx": "원/달러 환율"}
    finance = {}
    for key, name in names.items():
        price = _kp_num(name + " 가격", ss.get(f"kp_{key}_price"), errors)
        change = _kp_num(name + " 등락", ss.get(f"kp_{key}_change"), errors)
        finance[key] = {"key": key, "priceText": price, "changeText": change,
                        "direction": ss.get(f"kp_{key}_dir", "flat")}
    energy = {}
    for key, name in (("smp", "SMP"), ("dubai", "두바이유")):
        energy[key] = _kp_price2(name + " 가격", ss.get(f"kp_{key}_price"), errors)
    idx = {}
    for key, name in (("kospi", "코스피"), ("kosdaq", "코스닥")):
        price = _kp_num(name + " 지수", ss.get(f"kp_{key}_price"), errors)
        change = _kp_num(name + " 등락", ss.get(f"kp_{key}_change"), errors)
        ratio = _kp_num(name + " 등락률", ss.get(f"kp_{key}_ratio"), errors)
        idx[key] = {"priceText": price, "changeText": change, "ratioText": ratio,
                    "direction": ss.get(f"kp_{key}_dir", "flat")}
    if errors:
        ss.kp_result = {"errors": errors}
        return

    now = datetime.now(KST)
    kospi_img = kepco_images.render_kospi(idx["kospi"])
    kosdaq_img = kepco_images.render_kosdaq(idx["kosdaq"])
    template = load_kepco_template()
    top_png = kepco_top.from_state(ss, template)
    hwp = kepco_hwp.fill_template(
        template, finance, energy,
        kepco_hwp.to_bmp(kospi_img, 254, 70), kepco_hwp.to_bmp(kosdaq_img, 218, 66),
        now.replace(tzinfo=None), top_png=top_png)

    def b64(im):
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("ascii")

    preview = kepco_hwp.preview_html(finance, energy, now.replace(tzinfo=None),
                                     b64(kospi_img), b64(kosdaq_img))
    ss.kp_result = {
        "errors": [],
        "hwp": hwp,
        "name": "한전_주가지수_%s.hwp" % now.strftime("%Y%m%d_%H%M%S"),
        "preview": preview,
        "texts": kepco_hwp.paragraph_texts(hwp),
    }


# ==================================================
# 4. 폰트와 로고
# ==================================================
FONT_CANDIDATES = [
    (BASE_DIR / "KoPubDotum.woff2", "font/woff2", "woff2"),
    (BASE_DIR / "KoPubDotum.ttf", "font/ttf", "truetype"),
]

font_face_css = ""

for font_path, mime_type, font_format in FONT_CANDIDATES:
    if font_path.is_file():
        encoded_font = file_to_base64(font_path)

        font_face_css = f"""
        @font-face {{
            font-family: "KoPubDotum";
            src: url("data:{mime_type};base64,{encoded_font}")
                     format("{font_format}");
            font-style: normal;
            font-weight: 400;
            font-display: swap;
        }}
        """
        break

if LOGO_PATH.is_file():
    logo_html = (
        '<div class="brief-logo brief-logo-image">'
        f'<img src="data:image/png;base64,{file_to_base64(LOGO_PATH)}" '
        'alt="AI CURATOR">'
        '</div>'
    )
else:
    logo_html = (
        '<div class="brief-logo brief-logo-text">'
        'AI CURATOR'
        '<small>하루를 시작하는 일일브리핑</small>'
        '</div>'
    )

D_ICON_SVG = """
<svg viewBox="0 0 100 100"
     fill="none"
     xmlns="http://www.w3.org/2000/svg"
     style="width:120px;height:120px;
            filter:drop-shadow(0 0 20px rgba(56,189,248,.45));">
    <defs>
        <linearGradient id="grad-d"
                        x1="0%" y1="0%"
                        x2="100%" y2="100%">
            <stop offset="0%" stop-color="#38bdf8"/>
            <stop offset="50%" stop-color="#818cf8"/>
            <stop offset="100%" stop-color="#4f46e5"/>
        </linearGradient>
    </defs>
    <path d="M20 10 H52 C74 10,90 26,90 50
             C90 74,74 90,52 90 H20 Z"
          fill="url(#grad-d)"/>
    <path d="M38 28 H50 C62 28,72 36,72 50
             C72 64,62 72,50 72 H38 Z"
          fill="#0d1c59"/>
    <path d="M46 58 L54 42 L60 48 L48 60 Z"
          fill="url(#grad-d)"/>
    <circle cx="58" cy="44" r="2" fill="#ffffff"/>
</svg>
"""


# ==================================================
# 5. 화면 스타일
# ==================================================
page_css = f"""
<style>
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:hover,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus-visible,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:active {{
    border: 1px solid #000000 !important;
    border-color: #000000 !important;
    outline: 1px solid #000000 !important;
    outline-offset: -2px !important;
    box-shadow: none !important;
}}

{font_face_css}

:root {{
    --navy: #0d1c59;
    --sky: #9be7ff;
}}

html, body, .stApp, .stApp button {{
    font-family: "KoPubDotum", sans-serif !important;
}}

.stApp {{
    min-height: 100vh;
    background: var(--navy);
}}

.block-container {{
    max-width: 100%;
    padding: 0 !important;
}}

header[data-testid="stHeader"] {{
    display: none;
}}

footer {{
    display: none;
}}

.st-key-landing, .st-key-editor_page_container, .st-key-eff_page_container, .st-key-sum_page_container {{
    min-height: 100vh;
    color: #ffffff;
    background: linear-gradient(
        180deg,
        #0d1c59 0%,
        #0d1c59 48%,
        #29477f 77%,
        #7895be 100%
    );
}}

.brief-nav {{
    max-width: 1180px;
    margin: 0 auto;
    padding: 25px 32px;
    display: flex;
    justify-content: space-between;
    align-items: center;
}}

.brief-logo-image {{
    width: min(400px, 45vw);
}}

.brief-logo-image img {{
    width: 100%;
    height: auto;
}}

.brief-logo-text {{
    color: #ffffff;
    font-size: 28px;
    font-weight: 800;
}}

.brief-logo-text small {{
    display: block;
    margin-top: 8px;
    font-size: 12px;
    font-weight: 400;
}}

.brief-hero {{
    max-width: 1000px;
    margin: 0 auto;
    padding: 30px 20px 0;
    text-align: center;
}}

.brief-hero h1 {{
    margin: 0;
    color: #ffffff;
    font-size: clamp(20px, 2.2vw, 26px);
    font-weight: 700;
    line-height: 1.4;
}}

.brief-hero h1 span {{
    color: var(--sky);
}}

.brief-hero p {{
    margin: 16px auto 0;
    color: #f0f4ff;
    font-size: clamp(15px, 1.6vw, 18px);
    line-height: 1.7;
}}

.st-key-main_tabs {{
    max-width: 680px;
    margin: 40px auto 80px;
    padding: 0 20px;
}}

.st-key-main_tabs button {{
    min-height: 54px !important;
    border-radius: 27px !important;
    font-size: 18px !important;
    font-weight: 700 !important;
}}

.st-key-tab_daily button,
.st-key-tab_efficiency button,
.st-key-tab_summary button {{
    background: rgba(255,255,255,.08) !important;
    color: #c2d6ff !important;
    border: 1px solid rgba(255,255,255,.2) !important;
}}

.st-key-tab_daily button p,
.st-key-tab_efficiency button p,
.st-key-tab_summary button p {{
    color: #c2d6ff !important;
}}

.st-key-tab_daily button:hover,
.st-key-tab_efficiency button:hover,
.st-key-tab_summary button:hover {{
    background: rgba(255,255,255,.2) !important;
    border-color: #9be7ff !important;
    color: #ffffff !important;
}}

.st-key-tab_daily button:hover p,
.st-key-tab_efficiency button:hover p,
.st-key-tab_summary button:hover p {{
    color: #ffffff !important;
}}

.st-key-eff_subtabs,
.st-key-sum_subtabs {{
    max-width: 800px;
    margin: 20px auto 30px;
    padding: 0 20px;
}}

.st-key-eff_subtabs button,
.st-key-sum_subtabs button {{
    min-height: 50px !important;
    border-radius: 25px !important;
    font-size: 16px !important;
    font-weight: 700 !important;
}}

.st-key-eff_sub1 button,
.st-key-eff_sub2 button,
.st-key-eff_sub3 button,
.st-key-eff_sub4 button,
.st-key-sum_sub1 button,
.st-key-sum_sub2 button,
.st-key-sum_sub3 button,
.st-key-sum_sub4 button {{
    background: rgba(255,255,255,.08) !important;
    color: #c2d6ff !important;
    border: 1px solid rgba(255,255,255,.2) !important;
}}

.st-key-eff_sub1 button p,
.st-key-eff_sub2 button p,
.st-key-eff_sub3 button p,
.st-key-eff_sub4 button p,
.st-key-sum_sub1 button p,
.st-key-sum_sub2 button p,
.st-key-sum_sub3 button p,
.st-key-sum_sub4 button p {{
    color: #c2d6ff !important;
}}

.st-key-eff_sub1 button:hover,
.st-key-eff_sub2 button:hover,
.st-key-eff_sub3 button:hover,
.st-key-eff_sub4 button:hover,
.st-key-sum_sub1 button:hover,
.st-key-sum_sub2 button:hover,
.st-key-sum_sub3 button:hover,
.st-key-sum_sub4 button:hover {{
    background: rgba(255,255,255,.2) !important;
    border-color: #9be7ff !important;
    color: #ffffff !important;
}}

.st-key-eff_sub1 button:hover p,
.st-key-eff_sub2 button:hover p,
.st-key-eff_sub3 button:hover p,
.st-key-eff_sub4 button:hover p,
.st-key-sum_sub1 button:hover p,
.st-key-sum_sub2 button:hover p,
.st-key-sum_sub3 button:hover p,
.st-key-sum_sub4 button:hover p {{
    color: #ffffff !important;
}}

.sub-page-container {{
    max-width: 1100px;
    margin: 20px auto 60px;
    padding: 40px;
    background: rgba(255,255,255,.05);
    border-radius: 16px;
    border: 1px solid rgba(255,255,255,.1);
    color: #ffffff;
}}

.sub-page-container h2,
.sub-page-container p,
.sub-page-container li,
.sub-page-container label {{
    color: #ffffff !important;
}}

.sub-page-container ol {{
    line-height: 1.9;
    margin: 12px 0 0;
    padding-left: 22px;
}}

.sub-page-container .notice {{
    margin-top: 16px;
    padding: 12px 16px;
    border-radius: 10px;
    background: rgba(155,231,255,.12);
    border: 1px solid rgba(155,231,255,.4);
}}

.stTextArea textarea {{
    color: #0d1c59 !important;
    background-color: #ffffff !important;
    font-weight: 600 !important;
}}

.st-key-editor_home button,
.st-key-eff_home button,
.st-key-sum_home button {{
    min-height: 50px !important;
    padding: 0 28px !important;
    border-radius: 25px !important;
    background: rgba(255,255,255,0.12) !important;
    border: 1px solid #9be7ff !important;
    color: #ffffff !important;
    font-size: 17px !important;
    font-weight: 700 !important;
    box-shadow: 0 0 12px rgba(155,231,255,0.25) !important;
}}

.st-key-editor_home button:hover,
.st-key-eff_home button:hover,
.st-key-sum_home button:hover {{
    background: #ffffff !important;
    color: #0d1c59 !important;
    border-color: #ffffff !important;
}}

.st-key-editor_home button p,
.st-key-editor_home button span,
.st-key-eff_home button p,
.st-key-eff_home button span,
.st-key-sum_home button p,
.st-key-sum_home button span {{
    color: #ffffff !important;
    font-size: 17px !important;
    font-weight: 700 !important;
}}

.st-key-editor_home button:hover p,
.st-key-editor_home button:hover span,
.st-key-eff_home button:hover p,
.st-key-eff_home button:hover span,
.st-key-sum_home button:hover p,
.st-key-sum_home button:hover span {{
    color: #0d1c59 !important;
}}

.st-key-open_final_editor button {{
    background: #174b91 !important;
    border: 1px solid #174b91 !important;
    min-height: 52px !important;
}}

.st-key-open_final_editor button [data-testid="stMarkdownContainer"] p,
.st-key-open_final_editor button p,
.st-key-open_final_editor button span {{
    color: #ffffff !important;
    font-size: 18px !important;
    font-weight: 700 !important;
}}

.st-key-open_final_editor button:hover {{
    background: #10396f !important;
}}

.st-key-kepco_form {{
    max-width: 1100px;
    margin: 0 auto 30px;
    padding: 24px 32px;
    background: rgba(255,255,255,.06);
    border: 1px solid rgba(255,255,255,.12);
    border-radius: 16px;
}}

.st-key-kepco_form label,
.st-key-kepco_form p,
.st-key-kepco_form span,
.st-key-kepco_form h3 {{
    color: #ffffff !important;
}}

.st-key-kepco_form input {{
    color: #0d1c59 !important;
    background: #ffffff !important;
    font-weight: 600 !important;
}}

.st-key-kepco_result {{
    max-width: 1100px;
    margin: 0 auto 60px;
    padding: 0 8px;
}}

.st-key-kepco_result p,
.st-key-kepco_result span {{
    color: #ffffff;
}}

.editor-file-error {{
    margin: 24px;
    padding: 22px;
    border: 1px solid #e3cf82;
    border-radius: 10px;
    background: #fff8dc;
    color: #5a4914;
}}

/* 파일 업로드 흰색 영역의 글자색 */
[data-testid="stFileUploaderDropzone"],
[data-testid="stFileUploaderDropzone"] *,
[data-testid="stFileUploaderFile"],
[data-testid="stFileUploaderFile"] * {{
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
    visibility: visible !important;
}}

[data-testid="stFileUploaderDropzone"] button {{
    min-width: 120px !important;
    min-height: 40px !important;
    background: #ffffff !important;
    border: 1px solid #000000 !important;
}}

[data-testid="stFileUploaderDropzone"] button * {{
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
    visibility: visible !important;
}}
/* 한전 목차의 흰색 보조 버튼과 파일 업로드 글자를 기본 상태부터 검정색으로 표시 */
.st-key-kepco_form button[data-testid="stBaseButton-secondary"],
.st-key-kepco_form button[kind="secondary"],
.st-key-kepco_form button[data-testid="stBaseButton-secondary"] *,
.st-key-kepco_form button[kind="secondary"] *,
.st-key-kepco_form [data-testid="stFileUploaderDropzone"],
.st-key-kepco_form [data-testid="stFileUploaderDropzone"] *,
.st-key-kepco_form [data-testid="stFileUploaderFile"],
.st-key-kepco_form [data-testid="stFileUploaderFile"] * {{
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
    visibility: visible !important;
}}

.st-key-kepco_form button[data-testid="stBaseButton-secondary"],
.st-key-kepco_form button[kind="secondary"] {{
    background: #ffffff !important;
    border: 1px solid #000000 !important;
}}

.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:hover,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus-visible,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:active,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button *,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:hover *,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus *,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus-visible *,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:active * {{
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
    visibility: visible !important;
}}

.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:hover,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:focus-visible,
.st-key-cheongsong_article_workbook [data-testid="stFileUploaderDropzone"] button:active {{
    background: #ffffff !important;
    border: 1px solid #000000 !important;
    outline: 1px solid #000000 !important;
    outline-offset: -2px !important;
    box-shadow: none !important;
}}

/* 근로복지공단 요약 버튼은 배경색과 관계없이 검정 글자를 유지한다. */
.stApp :is(.st-key-labor_edit, .st-key-labor_fields,
           .st-key-labor_start_analysis, .st-key-labor_clear_analysis,
           .st-key-download_labor_summary_xlsx, .st-key-download_labor_summary_pdf) button {{
    background: #ffffff !important;
    border-color: #94a3b8 !important;
    opacity: 1 !important;
}}

.stApp :is(.st-key-labor_edit, .st-key-labor_fields,
           .st-key-labor_start_analysis, .st-key-labor_clear_analysis,
           .st-key-download_labor_summary_xlsx, .st-key-download_labor_summary_pdf)
           :is(button, button *) {{
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    opacity: 1 !important;
}}

.stApp .st-key-labor_start_analysis button:disabled {{
    background: #e2e8f0 !important;
    cursor: not-allowed;
}}

.stApp .st-key-labor_fields :is(input, textarea) {{
    background-color: #fff !important;
    color: #000 !important;
    -webkit-text-fill-color: #000 !important;
    caret-color: #000;
}}

</style>
"""

st.markdown(page_css, unsafe_allow_html=True)


# ==================================================
# 6. 메인 화면
# ==================================================
if st.session_state.page == "home":
    with st.container(key="landing"):
        st.markdown(
            f'<div class="brief-nav">{logo_html}</div>',
            unsafe_allow_html=True,
        )

        hero_html = (
            '<div class="brief-hero">'
            f'<div class="brief-hero-icon">{D_ICON_SVG}</div>'
            '<h1><span>오늘의 뉴스,</span> 한눈에 정리하세요.</h1>'
            '<p>'
            '워드클라우드부터 주요 기사와 정부 동향까지.<br>'
            '필요한 내용을 입력하고 일일브리핑을 완성해 보세요.'
            '</p>'
            '</div>'
        )

        st.markdown(hero_html, unsafe_allow_html=True)

        with st.container(key="main_tabs"):
            col1, col2, col3 = st.columns(3)

            with col1:
                st.button(
                    "일일브리핑",
                    key="tab_daily",
                    on_click=go_editor,
                    use_container_width=True,
                )

            with col2:
                st.button(
                    "효율화",
                    key="tab_efficiency",
                    on_click=go_efficiency,
                    use_container_width=True,
                )

            with col3:
                st.button(
                    "요약",
                    key="tab_summary",
                    on_click=go_summary,
                    use_container_width=True,
                )


# ==================================================
# 7. 일일브리핑 작성기
# ==================================================
elif st.session_state.page == "editor":
    with st.container(key="editor_page_container"):
        col_nav1, col_nav2 = st.columns([8, 2])
        with col_nav1:
            st.markdown(f'<div class="brief-nav" style="padding: 25px 0 25px 32px;">{logo_html}</div>', unsafe_allow_html=True)
        with col_nav2:
            st.markdown('<div style="padding: 26px 32px 0 0; text-align: right;">', unsafe_allow_html=True)
            st.button("← 홈으로", key="editor_home", on_click=go_home)
            st.markdown('</div>', unsafe_allow_html=True)

        if HTML_PATH is None:
            st.markdown(
                '<div class="editor-file-error">'
                '<strong>일일브리핑 HTML 파일을 찾을 수 없습니다.</strong>'
                '<p>app.py와 같은 폴더에 briefing.html을 올려 주세요.</p>'
                '</div>',
                unsafe_allow_html=True,
            )
            st.stop()

        try:
            html_content = read_text_file(HTML_PATH)
        except Exception as exc:
            st.error(f"HTML 파일을 읽을 수 없습니다: {exc}")
            st.stop()

        html_content = (
            html_content
            .replace("조간 브리핑", "일일브리핑")
            .replace("조간브리핑", "일일브리핑")
        )

        if not st.session_state.get("editor_ready", False):
            st.subheader("일일브리핑 자료 준비")

            selected = st.date_input(
                "보고일",
                value=datetime.now(KST).date(),
            )

            collect = st.checkbox(
                "스크랩마스터 키워드·신문 1면 단어쌍·"
                "연합뉴스 07:30 헤드라인 수집",
                value=True,
            )

            st.caption(
                "선택한 날짜로 조회합니다. "
                "신문 1면 단어쌍은 오늘 자료만 제공합니다. "
                "수집에 실패한 자료는 작성기에서 직접 넣을 수 있습니다."
            )

            if st.button(
                "작성기 열기",
                key="open_final_editor",
                type="primary",
            ):
                report_date = selected.strftime("%Y-%m-%d")

                boot = {
                    "version": 1,
                    "date": report_date,
                    "sources": {},
                }

                messages = []

                if collect:
                    with st.spinner(
                        "선택한 날짜의 자료를 수집하고 있습니다…"
                    ):
                        targets = [
                            ("도정 키워드", "words", False),
                            ("신문 1면 단어쌍", "nationalWords", True),
                        ]

                        for label, target, national in targets:
                            try:
                                pairs = fetch_keywords(
                                    report_date,
                                    national=national,
                                )

                                boot[target] = "\n".join(
                                    f"{item['word']},{item['score']:g}"
                                    for item in pairs
                                )

                                source_key = (
                                    "nationalCloud"
                                    if national
                                    else "cloud"
                                )

                                boot["sources"][source_key] = report_date

                                messages.append(
                                    (
                                        True,
                                        f"{label}: {len(pairs)}개 수집"
                                        f" / {report_date}",
                                    )
                                )

                            except Exception as exc:
                                messages.append(
                                    (
                                        False,
                                        label + ": " + error_message(exc),
                                    )
                                )

                        try:
                            text, source_url = fetch_headlines(
                                report_date
                            )

                            boot["headlines"] = text
                            boot["sources"]["headlines"] = report_date
                            boot["sources"]["headline_url"] = source_url

                            messages.append(
                                (
                                    True,
                                    "헤드라인: "
                                    + report_date
                                    + " 07:30 게시시각 검증 완료",
                                )
                            )

                        except Exception as exc:
                            messages.append(
                                (
                                    False,
                                    "헤드라인: " + error_message(exc),
                                )
                            )

                st.session_state.editor_boot = boot
                st.session_state.editor_messages = messages
                st.session_state.editor_ready = True
                st.rerun()

            st.stop()

        for ok, message in st.session_state.get(
            "editor_messages",
            [],
        ):
            if ok:
                st.success(message)
            else:
                st.warning(message)

        st.caption(
            "홈으로 이동하거나 새로고침하기 전에 "
            "작성기 안의 ‘작업 저장’을 눌러 주세요. "
            "입력 내용과 이미지는 작업 JSON으로 보관합니다."
        )

        boot_json = json.dumps(
            st.session_state.get("editor_boot", {}),
            ensure_ascii=False,
        ).replace("<", "\\u003c")

        boot_script = (
            '<script type="application/json" id="boot-data">'
            + boot_json
            + "</script>"
        )

        html_content = html_content.replace(
            "<!--BOOT-->",
            boot_script,
        )

        editor_css = f"""
        <style>
        {font_face_css}

        html, body {{
            font-family: "KoPubDotum", sans-serif !important;
        }}

        body {{
            background: #eef3fb;
            color: #172b48;
        }}

        header.top {{
            background: #0d1c59 !important;
            color: #ffffff !important;
        }}

        header.top h1 {{
            color: #9be7ff !important;
        }}

        header.top p {{
            color: #e5edff !important;
        }}

        aside {{
            background: #0d1c59 !important;
            color: #ffffff !important;
        }}

        aside * {{
            color: #ffffff !important;
        }}

        .card {{
            background: #ffffff !important;
            color: #172b48 !important;
            border-radius: 10px !important;
        }}

        .card h2,
        .card h3,
        .card label {{
            color: #172b48 !important;
        }}

        .hint {{
            color: #425570;
        }}

        textarea, input {{
            background: #ffffff !important;
            color: #102653 !important;
        }}

        button.primary {{
            background: #0d1c59 !important;
            color: #ffffff !important;
        }}

        @media print {{
            body {{
                background: #ffffff;
            }}
        }}
        </style>
        """

        head_end = html_content.lower().find("</head>")

        if head_end != -1:
            html_content = (
                html_content[:head_end]
                + editor_css
                + html_content[head_end:]
            )
        else:
            html_content = editor_css + html_content

        components.html(
            html_content,
            height=1100,
            scrolling=True,
        )


# ==================================================
# 8. 효율화
# ==================================================
elif st.session_state.page == "efficiency":
    with st.container(key="editor_page_container"):
        col_nav1, col_nav2 = st.columns([8, 2])
        with col_nav1:
            st.markdown(f'<div class="brief-nav" style="padding: 25px 0 25px 32px;">{logo_html}</div>', unsafe_allow_html=True)
        with col_nav2:
            st.markdown('<div style="padding: 26px 32px 0 0; text-align: right;">', unsafe_allow_html=True)
            st.button("← 홈으로", key="eff_home", on_click=go_home)
            st.markdown('</div>', unsafe_allow_html=True)

        with st.container(key="eff_subtabs"):
            sc1, sc2, sc3, sc4 = st.columns(4)

            with sc1:
                st.button(
                    "1. 모니터링",
                    key="eff_sub1",
                    on_click=lambda: set_eff_subtab("monitoring"),
                    use_container_width=True,
                )
            with sc2:
                st.button(
                    "2. 한국전력공사 목차",
                    key="eff_sub2",
                    on_click=lambda: set_eff_subtab("kepco"),
                    use_container_width=True,
                )
            with sc3:
                st.button(
                    "3. 청송군청 목차",
                    key="eff_sub3",
                    on_click=lambda: set_eff_subtab("cheongsong"),
                    use_container_width=True,
                )
            with sc4:
                st.button(
                    "4. 고성군청 목차",
                    key="eff_sub4",
                    on_click=lambda: set_eff_subtab("goseong"),
                    use_container_width=True,
                )

        current_sub = st.session_state.get("eff_subtab", "monitoring")

        # ---------- 1. 모니터링 ----------
        if current_sub == "monitoring":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>📊 1. 모니터링 (기사 발췌 및 엑셀 연동 도구)</h2>
                    <p>기사 엑셀 파일(`.xlsx`)을 업로드하면 유효한 URL이 존재하는 기사만 접근하여 본문을 발췌하고 리포트를 생성합니다. (URL이 없는 항목은 자동 제외)</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            with st.container():
                st.markdown("### 📂 기사 엑셀 파일 열기")
                uploaded_article_file = st.file_uploader(
                    "기사 데이터 엑셀 파일 (.xlsx)",
                    type=["xlsx"],
                    key="article_uploader"
                )

                if uploaded_article_file is not None:
                    try:
                        excel_file = pd.ExcelFile(uploaded_article_file)
                        sheet_names = excel_file.sheet_names
                        df_articles = pd.read_excel(uploaded_article_file, sheet_name=sheet_names[0])

                        st.success(f"엑셀 파일 로드 성공! (총 {len(df_articles)}행 감지)")

                        with st.expander("업로드된 엑셀 데이터 미리보기"):
                            st.dataframe(df_articles.head(10))

                        try:
                            monitoring_txt, txt_article_count, missing_txt_urls, report_date = build_monitoring_txt(
                                df_articles,
                                uploaded_article_file.name,
                            )
                            st.success(f"TXT 양식 준비 완료: 기사 {txt_article_count}건")
                            if missing_txt_urls:
                                st.info(f"URL이 없는 기사 {missing_txt_urls}건은 제목·매체명·지면만 출력했습니다.")
                            st.text_area(
                                "조간 언론보도 TXT 미리보기",
                                value=monitoring_txt,
                                height=420,
                                key="monitoring_summary_txt_preview",
                            )
                            st.download_button(
                                label="📥 조간 언론보도 TXT 다운로드",
                                data=monitoring_txt.encode("utf-8"),
                                file_name=f"{report_date:%Y%m%d}_조간언론보도요약.txt",
                                mime="text/plain",
                                key="monitoring_summary_txt_download",
                                type="primary",
                            )
                        except ValueError as txt_exc:
                            st.error(f"TXT 파일을 만들지 못했습니다: {txt_exc}")

                        if st.button("🚀 유효 기사 발췌 및 요약 수행", key="run_article_scraping", type="primary"):
                            with st.spinner("언론사 페이지에 접속하여 유효 기사 본문 발췌 중..."):

                                report_lines = []
                                report_lines.append(f"< {today_title()}, 조간 주요 보도 발췌 >\n\n")
                                report_lines.append("■ 기사 발췌 결과\n\n")

                                url_col = None
                                title_col = None
                                press_col = None

                                for col in df_articles.columns:
                                    col_lower = str(col).lower()
                                    if 'url' in col_lower or '링크' in col_lower:
                                        url_col = col
                                    elif '제목' in col_lower or 'title' in col_lower:
                                        title_col = col
                                    elif '매체' in col_lower or '언론' in col_lower or 'press' in col_lower:
                                        press_col = col

                                if not url_col:
                                    for col in df_articles.columns:
                                        sample_val = str(df_articles[col].iloc[0]) if len(df_articles) > 0 else ""
                                        if sample_val.startswith("http"):
                                            url_col = col
                                            break

                                success_count = 0
                                for idx, row in df_articles.iterrows():
                                    url = str(row[url_col]) if url_col and pd.notna(row[url_col]) else ""

                                    if not url or not url.startswith("http"):
                                        continue

                                    extracted_text = extract_article_summary(url)
                                    if extracted_text:
                                        title = str(row[title_col]) if title_col and pd.notna(row[title_col]) else f"기사 {idx+1}"
                                        press = str(row[press_col]) if press_col and pd.notna(row[press_col]) else "언론사"

                                        report_lines.append(f"ㅇ [{press}] {title}\n")
                                        report_lines.append(f"접속 URL: {url}\n")
                                        report_lines.append(f"발췌 내용: {extracted_text}\n\n")
                                        success_count += 1

                                final_report = "".join(report_lines)

                            st.success(f"발췌 완료! (총 {success_count}건의 유효 기사 반영)")
                            st.text_area("발췌 결과 미리보기", final_report, height=400, key="article_preview")

                            st.download_button(
                                label="📥 발췌 리포트 텍스트 다운로드 (.txt)",
                                data=final_report.encode("utf-8-sig"),
                                file_name="기사_발췌_요약리포트.txt",
                                mime="text/plain",
                                key="download_article_txt"
                            )

                    except Exception as exc:
                        st.error(f"엑셀 파일을 처리하는 도중 오류가 발생했습니다: {exc}")

        # ---------- 2. 한국전력공사 ----------
        elif current_sub == "kepco":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>⚡ 2. 한국전력공사 자동보고서</h2>
                    <p>한전 주가·환율, 코스피·코스닥, SMP(육지), 두바이유 선물 값을 모아
                    한글(.hwp) 보고서 양식에 채우고, 화면에서 확인한 뒤 한글 파일로 내려받습니다.</p>
                    <ol>
                        <li><b>① 자동 수집</b>을 누르면 값이 아래 칸에 채워집니다.</li>
                        <li>비어 있거나 틀린 칸은 직접 고칠 수 있습니다.</li>
                        <li><b>② 한글 보고서 만들기</b>를 누르면 미리보기와 다운로드 버튼이 나옵니다.</li>
                    </ol>
                </div>
                """,
                unsafe_allow_html=True,
            )

            ss = st.session_state
            labels = {
                "domestic": "한국전력 (국내, 원)",
                "us": "한국전력 (미국 NYSE, USD · 등락은 %)",
                "fx": "원/달러 환율 (원)",
            }
            status = ss.get("kp_status", {})

            with st.container(key="kepco_form"):
                st.button("① 자동 수집", key="kp_collect", type="primary",
                          on_click=kepco_collect_cb)
                if ss.get("kp_collected_at"):
                    st.caption(f"마지막 수집 {ss.kp_collected_at} (한국시간) — 수집 시각의 최신 공개값이며 "
                               "실시간 가격을 보장하지 않습니다.")

                st.markdown("### 주가 · 환율")
                for key, label in labels.items():
                    c1, c2, c3 = st.columns([3, 3, 3])
                    c1.text_input(label + " 가격", key=f"kp_{key}_price")
                    c2.text_input("등락 (숫자만)", key=f"kp_{key}_change")
                    c3.radio("방향", DIR_KEYS, key=f"kp_{key}_dir", horizontal=True,
                             format_func=lambda k: DIR_LABELS[k])
                    if status.get(key):
                        st.warning(f"{label}: 자동 수집 실패 — 직접 입력해 주세요. ({status[key]})")

                st.markdown("### 코스피 · 코스닥 (이미지로 그려서 한글에 넣습니다)")
                for key, label in (("kospi", "코스피"), ("kosdaq", "코스닥")):
                    c1, c2, c3, c4 = st.columns([3, 2, 2, 3])
                    c1.text_input(label + " 지수", key=f"kp_{key}_price")
                    c2.text_input("등락", key=f"kp_{key}_change")
                    c3.text_input("등락률(%)", key=f"kp_{key}_ratio")
                    c4.radio("방향 ", DIR_KEYS, key=f"kp_{key}_dir", horizontal=True,
                             format_func=lambda k: DIR_LABELS[k])
                    if status.get(key):
                        st.warning(f"{label}: 자동 수집 실패 — 직접 입력해 주세요. ({status[key]})")

                st.markdown("### SMP · 유가")
                c1, c2 = st.columns(2)
                c1.text_input("SMP 육지 가중평균 (원/kWh)", key="kp_smp_price")
                c2.text_input("두바이유 선물 (USD/bbl)", key="kp_dubai_price")
                for key, label in (("smp", "SMP"), ("dubai", "두바이유")):
                    if status.get(key):
                        st.warning(f"{label}: 자동 수집 실패 — 직접 입력해 주세요. ({status[key]})")
                    elif ss.get(f"kp_{key}_date"):
                        st.caption(f"{label} 자료일: {ss[f'kp_{key}_date']}")

                kepco_top.render_options(st, load_kepco_template())
                if st.button("② 한글 보고서 만들기", key="kp_generate", type="primary"):
                    try:
                        with st.spinner("한글 양식에 값을 채우는 중..."):
                            kepco_generate()
                    except Exception as exc:
                        ss.kp_result = {"errors": [f"보고서 생성 중 오류: {exc}"]}

            result = ss.get("kp_result")
            if result:
                with st.container(key="kepco_result"):
                    if result.get("errors"):
                        for msg in result["errors"]:
                            st.error(msg)
                    else:
                        st.success("한글 보고서를 만들었습니다. 아래 미리보기를 확인하고 내려받으세요.")
                        st.download_button(
                            label="📥 한글 파일(.hwp) 다운로드",
                            data=result["hwp"],
                            file_name=result["name"],
                            mime="application/x-hwp",
                            key="download_kepco_hwp",
                            type="primary",
                        )
                        st.markdown(result["preview"], unsafe_allow_html=True)
                        with st.expander("한글 파일 안의 글자 전체 보기"):
                            st.text("\n".join(result["texts"]))

            with st.expander("💻 PC용 원본 프로그램 (참고)"):
                if KEPCO_ZIP_PATH.is_file():
                    st.download_button(
                        label="📥 KepcoReport_v6.zip 다운로드",
                        data=KEPCO_ZIP_PATH.read_bytes(),
                        file_name="KepcoReport_v6.zip",
                        mime="application/zip",
                        key="download_kepco_zip",
                    )
                    guide_text = read_kepco_guide()
                    if guide_text:
                        st.text(guide_text)
                else:
                    st.warning("KepcoReport_v6.zip 파일을 찾을 수 없습니다.")

        # ---------- 3. 청송군청 ----------
        elif current_sub == "cheongsong":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>🌱 3. 청송군청 목차</h2>
                    <p>청송군청 맞춤형 뉴스 브리핑 및 문서 목차 생성 공간입니다.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            cheongsong_headline.render_cheongsong_ui()

        # ---------- 4. 고성군청 ----------
        elif current_sub == "goseong":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>🌊 4. 고성군청 목차</h2>
                    <p>고성군청 맞춤형 뉴스 브리핑 및 문서 목차 생성 공간입니다.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            goseong_macro.render_goseong_ui()


# ==================================================
# 9. 요약 (중기부 조간 요약 포함)
# ==================================================
elif st.session_state.page == "summary":
    with st.container(key="editor_page_container"):
        col_nav1, col_nav2 = st.columns([8, 2])
        with col_nav1:
            st.markdown(f'<div class="brief-nav" style="padding: 25px 0 25px 32px;">{logo_html}</div>', unsafe_allow_html=True)
        with col_nav2:
            st.markdown('<div style="padding: 26px 32px 0 0; text-align: right;">', unsafe_allow_html=True)
            st.button("← 홈으로", key="sum_home", on_click=go_home)
            st.markdown('</div>', unsafe_allow_html=True)

        with st.container(key="sum_subtabs"):
            sc1, sc2, sc3, sc4 = st.columns(4)

            with sc1:
                st.button(
                    "1. 중기부 조간 요약",
                    key="sum_sub1",
                    on_click=lambda: set_sum_subtab("mss"),
                    use_container_width=True,
                )
            with sc2:
                st.button(
                    "2. 문체부 조간 요약",
                    key="sum_sub2",
                    on_click=lambda: set_sum_subtab("mcst"),
                    use_container_width=True,
                )

            with sc3:
                st.button(
                    "3. 근로복지공단 요약",
                    key="sum_sub3",
                    on_click=lambda: set_sum_subtab("labor"),
                    use_container_width=True,
                )

            with sc4:
                st.button(
                    "4. KDI 목차 요약",
                    key="sum_sub4",
                    on_click=lambda: set_sum_subtab("kdi"),
                    use_container_width=True,
                )

        current_sum_sub = st.session_state.get("sum_subtab", "mss")

        if current_sum_sub == "mss":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>🏢 1. 중기부 조간 요약 (맞춤 양식 변환)</h2>
                    <p>중기부 조간 엑셀 파일(.xlsx)을 올리면 요약 TXT로 바로 변환됩니다.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            def build_mss_text(uploaded_file, include_stats=False):
                """엑셀의 '기사 목록' 시트를 읽어 TXT 문자열과 기사 수를 돌려준다."""
                if hasattr(uploaded_file, "seek"):
                    uploaded_file.seek(0)
                xls = pd.ExcelFile(uploaded_file)
                sheet = "기사 목록" if "기사 목록" in xls.sheet_names else xls.sheet_names[0]
                df = xls.parse(sheet, header=None, dtype=str).fillna("")
                df = df.map(lambda v: str(v).strip())

                # 머리글 줄 찾기
                header_idx = None
                for i in range(len(df)):
                    if any("제목" in v for v in df.iloc[i]):
                        header_idx = i
                        break
                if header_idx is None:
                    raise ValueError("'기사 제목' 머리글이 있는 줄을 찾을 수 없습니다.")

                headers = [str(v).replace(" ", "").lower() for v in df.iloc[header_idx]]

                def find_col(test):
                    for idx, h in enumerate(headers):
                        if test(h):
                            return idx
                    return None

                c_title = find_col(lambda h: "제목" in h)
                c_press = find_col(lambda h: "매체" in h)
                c_page = find_col(lambda h: "지면번호" in h)
                c_url = find_col(lambda h: "url" in h and "naver" not in h)
                c_naver = find_col(lambda h: "naver" in h)

                def cell(row, col):
                    return row.iloc[col] if col is not None else ""

                # 섹션(■ ...)별로 기사 묶기
                sections = []
                current = {"name": "", "items": []}
                for i in range(header_idx + 1, len(df)):
                    row = df.iloc[i]
                    title = cell(row, c_title)
                    if not title:
                        continue
                    others = [v for j, v in enumerate(row) if j != c_title and v]
                    if title.startswith("■") and not others:
                        if current["items"]:
                            sections.append(current)
                        current = {"name": title, "items": []}
                        continue
                    press = cell(row, c_press)
                    page = cell(row, c_page)
                    url = cell(row, c_naver) or cell(row, c_url)
                    current["items"].append((press, page, title, url))
                if current["items"]:
                    sections.append(current)

                # TXT 만들기
                lines = [f"< {today_title()}, 조간 주요 보도 >", ""]
                total = 0
                for sec in sections:
                    if sec["name"]:
                        lines.append(sec["name"])
                        lines.append("")
                    for press, page, title, url in sec["items"]:
                        label = press
                        lines.append(f"ㅇ {label}, {title}" if label else f"ㅇ {title}")
                        if url:
                            lines.append(url)
                        lines.append("")
                        total += 1

                # 선택: 매체별 통계
                if include_stats and "통계" in xls.sheet_names:
                    sdf = xls.parse("통계", header=None, dtype=str).fillna("")
                    lines.append("■ 매체별 보도 현황")
                    lines.append("")
                    for i in range(1, len(sdf)):
                        r = [str(v).strip() for v in sdf.iloc[i]]
                        if len(r) >= 5 and r[0]:
                            lines.append(
                                f"ㅇ {r[0]}: 지면 {r[1]}건 / 온라인 {r[2]}건 / "
                                f"방송 {r[3]}건 / 합계 {r[4]}건"
                            )
                    lines.append("")

                return "\n".join(lines).rstrip() + "\n", total

            st.markdown("### 📂 조간 데이터 파일 업로드")
            uploaded_macro_file = st.file_uploader(
                "중기부 조간 데이터 파일 (.xlsx, .xls)",
                type=["xlsx", "xls"],
                key="mss_uploader",
            )
            include_stats = st.checkbox(
                "하단에 매체별 보도 현황(통계 시트) 포함",
                value=False,
                key="mss_include_stats",
            )

            if uploaded_macro_file is not None:
                try:
                    text_content, article_count = build_mss_text(
                        uploaded_macro_file, include_stats
                    )
                    st.success(f"변환 완료! 기사 {article_count}건")
                    st.text_area(
                        "변환된 텍스트 미리보기",
                        text_content,
                        height=450,
                        key="mss_preview",
                    )
                    st.download_button(
                        label="📥 TXT 파일 다운로드",
                        data=text_content.encode("utf-8-sig"),
                        file_name=f"중기부_조간요약_{datetime.now(KST):%Y%m%d}.txt",
                        mime="text/plain",
                        key="download_mss_txt",
                    )
                except Exception as exc:
                    st.error(f"데이터를 처리하는 도중 오류가 발생했습니다: {exc}")

        elif current_sum_sub == "mcst":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>🏛️ 2. 문체부 조간 요약</h2>
                    <p>문체부 스크랩 엑셀 파일(.xlsx)을 올리면 요약 TXT로 바로 변환됩니다.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            def build_mcst_text(uploaded_file, report_date):
                """엑셀의 '기사 목록' 시트를 읽어 문체부 조간 요약 TXT를 만든다."""
                if hasattr(uploaded_file, "seek"):
                    uploaded_file.seek(0)
                xls = pd.ExcelFile(uploaded_file)
                sheet = "기사 목록" if "기사 목록" in xls.sheet_names else xls.sheet_names[0]
                df = xls.parse(sheet, header=None, dtype=str).fillna("")
                df = df.map(lambda v: str(v).strip())

                # 머리글 줄 찾기
                header_idx = None
                for i in range(len(df)):
                    if any("제목" in v for v in df.iloc[i]):
                        header_idx = i
                        break
                if header_idx is None:
                    raise ValueError("'기사 제목' 머리글이 있는 줄을 찾을 수 없습니다.")

                headers = [str(v).replace(" ", "").lower() for v in df.iloc[header_idx]]

                def find_col(test):
                    for idx, h in enumerate(headers):
                        if test(h):
                            return idx
                    return None

                c_title = find_col(lambda h: "제목" in h)
                c_press = find_col(lambda h: "매체" in h)
                c_page = find_col(lambda h: "지면번호" in h)
                c_url = find_col(lambda h: "url" in h and "naver" not in h)
                c_naver = find_col(lambda h: "naver" in h)

                def cell(row, col):
                    return row.iloc[col] if col is not None else ""

                # 소제목(*문화예술, <국정전반> 등)별로 기사 묶기
                # 같은 제목·같은 매체가 여러 지면이면 지면번호를 합쳐 한 줄로 만든다
                groups = []
                current = None
                merged = 0
                for i in range(header_idx + 1, len(df)):
                    row = df.iloc[i]
                    title = cell(row, c_title)
                    if not title:
                        continue
                    others = [v for j, v in enumerate(row) if j != c_title and v]
                    if not others:
                        current = {"name": title, "items": []}
                        groups.append(current)
                        continue
                    if current is None:
                        current = {"name": "", "items": []}
                        groups.append(current)
                    press = cell(row, c_press)
                    page = cell(row, c_page)
                    url = cell(row, c_naver) or cell(row, c_url)
                    for item in current["items"]:
                        if item["title"] == title and item["press"] == press:
                            if page and page not in item["pages"]:
                                item["pages"].append(page)
                            if not item["url"]:
                                item["url"] = url
                            merged += 1
                            break
                    else:
                        current["items"].append(
                            {
                                "title": title,
                                "press": press,
                                "pages": [page] if page else [],
                                "url": url,
                            }
                        )

                visible = [g for g in groups if g["items"]]

                # TXT 만들기
                weekday = WEEKDAYS[report_date.weekday()]
                lines = [
                    f"{report_date.month}.{report_date.day}({weekday}) 조간 언론보도 요약입니다",
                    "",
                ]
                # 엑셀에 큰제목이 없으면 첫 소제목 앞에 <문체부 관련>을 넣는다
                if visible and not visible[0]["name"].startswith("<"):
                    lines += ["<문체부 관련>", ""]

                total = 0
                for n, g in enumerate(visible):
                    if g["name"]:
                        if g["name"].startswith("<") and n > 0:
                            lines.append("")  # 큰제목 앞은 빈 줄을 한 번 더
                        lines.append(g["name"])
                        lines.append("")
                    for item in g["items"]:
                        tail = ", ".join(x for x in [item["press"]] + item["pages"] if x)
                        if tail:
                            lines.append(f"■ {item['title']}({tail})")
                        else:
                            lines.append(f"■ {item['title']}")
                        if item["url"]:
                            lines.append(item["url"])
                        lines.append("")
                        total += 1

                return "\n".join(lines).rstrip() + "\n", total, merged

            st.markdown("### 📂 문체부 스크랩 파일 업로드")
            mcst_date = st.date_input(
                "보고일",
                value=datetime.now(KST).date(),
                key="mcst_report_date",
            )
            uploaded_mcst_file = st.file_uploader(
                "문체부 스크랩 기사 파일 (.xlsx, .xls)",
                type=["xlsx", "xls"],
                key="mcst_uploader",
            )

            if uploaded_mcst_file is not None:
                try:
                    mcst_text, mcst_count, mcst_merged = build_mcst_text(
                        uploaded_mcst_file, mcst_date
                    )
                    st.success(f"변환 완료! 기사 {mcst_count}건")
                    if mcst_merged:
                        st.caption(
                            f"같은 제목·매체의 여러 지면 {mcst_merged}건은 "
                            "지면번호를 합쳐 한 줄로 표시했습니다."
                        )
                    st.text_area(
                        "변환된 텍스트 미리보기",
                        mcst_text,
                        height=450,
                        key="mcst_preview",
                    )
                    st.download_button(
                        label="📥 TXT 파일 다운로드",
                        data=mcst_text.encode("utf-8-sig"),
                        file_name=f"문체부_조간요약_{mcst_date:%Y%m%d}.txt",
                        mime="text/plain",
                        key="download_mcst_txt",
                    )
                except Exception as exc:
                    st.error(f"데이터를 처리하는 도중 오류가 발생했습니다: {exc}")

        elif current_sum_sub == "kdi":
            import kdi_contents
            kdi_contents.render(st, labor_welfare_summary._font_name)

        elif current_sum_sub == "labor":
            st.markdown(
                """
                <div class="sub-page-container">
                    <h2>🏥 3. 근로복지공단 요약</h2>
                    <p>근로복지공단 뉴스 스크랩 PDF를 올리면 분야별 핵심 요약을 만들고 엑셀·PDF로 내려받습니다.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if st.toggle("브라우저 AI 요약 사용 · 시험판", key="labor_use_browser_ai",
                         help="이 PC에서 분석합니다. 끄면 기존 요약 화면으로 돌아갑니다."):
                _browser_mode()
                st.stop()

            def set_labor_cover_date():
                uploaded = st.session_state.get("labor_pdf_uploader")
                detected = labor_welfare_summary.cover_date(uploaded.getvalue()) if uploaded is not None else None
                st.session_state["labor_report_date"] = detected or datetime.now(KST).date()

            labor_report_date = st.date_input(
                "보고일",
                value=datetime.now(KST).date(),
                key="labor_report_date",
            )
            uploaded_labor_pdf = st.file_uploader(
                "근로복지공단 스크랩 PDF",
                type=["pdf"],
                key="labor_pdf_uploader",
                on_change=set_labor_cover_date,
            )

            import hashlib
            import json as labor_json
            labor_cases = st.session_state.setdefault("labor_cases", {})
            with st.expander(f"내 수정 사례 · {len(labor_cases)}건"):
                st.caption("직접 저장한 수정은 이 세션에서 같은 목차 제목과 판독 내용이 일치할 때만 다시 적용됩니다. 다른 세션에서 쓰려면 JSON으로 보관한 뒤 분석 전에 불러오세요. 수정한 문장이 파일에 포함됩니다.")
                if labor_cases:
                    st.download_button("수정 사례 저장", data=labor_json.dumps(labor_cases, ensure_ascii=False).encode("utf-8"),
                                       file_name="근로복지공단_수정사례.json", mime="application/json", key="labor_cases_export")
                case_file = st.file_uploader("수정 사례 파일", type=["json"], key="labor_cases_file")
                if case_file and st.button("수정 사례 불러오기", key="labor_cases_load"):
                    try:
                        loaded = labor_welfare_summary.correction_bank(case_file.getvalue())
                    except ValueError as exc:
                        st.error(str(exc))
                    else:
                        merged = {**labor_cases, **loaded}
                        if len(merged)>300:
                            st.warning("수정 사례를 합치면 300건이 넘습니다. 기존 사례는 그대로 두었습니다.")
                        else:
                            st.session_state["labor_cases"] = merged
                            st.rerun()
            if uploaded_labor_pdf is not None:
                labor_bytes = uploaded_labor_pdf.getvalue()
                labor_key = (hashlib.sha256(labor_bytes).hexdigest(), labor_report_date.isoformat(), "ocr-v2-edit1")
                cached_labor = st.session_state.get("labor_cached_digest") or {}
                if (st.session_state.get("labor_cached_key") == labor_key
                        and cached_labor.get("engine") == "evidence-v4"
                        and cached_labor.get("articles")
                        and labor_welfare_summary.SUMMARY_ENGINE == "evidence-v4-sections"):
                    # Only the layout changed. Reuse OCR and any saved edits.
                    cached_labor = {**cached_labor, **labor_welfare_summary.render_digest(
                        cached_labor["articles"], labor_report_date, cached_labor.get("failures", [])
                    )}
                    st.session_state["labor_cached_digest"] = cached_labor
                outdated_labor = cached_labor.get("engine") != labor_welfare_summary.SUMMARY_ENGINE
                keep_labor_edits = cached_labor.get("revision") or st.session_state.get("labor_editing")
                if (st.session_state.get("labor_cached_key") != labor_key
                        or (outdated_labor and not keep_labor_edits)):
                    st.session_state.pop("labor_cached_digest", None)
                    st.session_state.pop("labor_cached_key", None)
                    st.session_state.pop("labor_editing", None)
                if st.button("기사 분석 및 요약 시작", key="labor_start_analysis",
                             disabled=st.session_state.get("labor_cached_key") == labor_key):
                    progress_bar = st.progress(0, text="PDF 분석 준비 중")
                    def labor_progress(value, message):
                        progress_bar.progress(float(value), text=message)
                    try:
                        digest = labor_welfare_summary.build_digest(
                            labor_bytes, labor_report_date, progress=labor_progress, corrections=labor_cases
                        )
                        st.session_state["labor_cached_digest"] = digest
                        st.session_state["labor_cached_key"] = labor_key
                        progress_bar.progress(1.0, text="분석 완료")
                    except Exception as exc:
                        progress_bar.empty()
                        st.error(f"PDF를 요약하는 중 오류가 발생했습니다: {exc}")
                digest = st.session_state.get("labor_cached_digest")
                if digest is not None:
                    if digest.get("engine") != labor_welfare_summary.SUMMARY_ENGINE:
                        st.info("이전 버전의 수정 내용을 유지했습니다. 새 방식으로 분석하려면 먼저 수정본을 내려받은 뒤 분석 결과를 지워 주세요.")
                    st.caption("현재 세션에 저장된 분석 결과입니다. 다운로드 시 OCR을 다시 실행하지 않습니다.")
                    if st.button("분석 결과 지우기 / 다시 분석 준비", key="labor_clear_analysis"):
                        st.session_state.pop("labor_cached_digest", None)
                        st.session_state.pop("labor_cached_key", None)
                        st.session_state.pop("labor_editing", None)
                        st.rerun()
                    if digest["article_count"] == 0:
                        st.warning(digest["notice"])
                    else:
                        if digest.get("revision"):
                            st.success(f"수정한 요약이 현재 세션에 저장됐습니다. 기사 {digest['article_count']}건")
                        else:
                            st.success(f"요약을 만들었습니다. 기사 {digest['article_count']}건")
                        if digest.get("notice"):
                            st.caption(digest["notice"])
                        review_ids = {n for n, item in enumerate(digest["articles"], 1)
                                      if item["title"] == "원문 확인 필요"}
                        if review_ids and not st.session_state.get("labor_editing"):
                            with st.expander(f"원문 검토 목록 · {len(review_ids)}건", expanded=True):
                                for n in sorted(review_ids):
                                    item = digest["articles"][n-1]
                                    st.text(f"{n}. {item['category']} · PDF {item['pages']}쪽")
                                    st.text(item["summary"])
                                if st.button("검토 기사만 수정", key="labor_review_edit"):
                                    st.session_state["labor_editing"] = "review"
                                    st.rerun()
                        review_only = st.session_state.get("labor_editing") == "review"
                        if st.session_state.get("labor_editing"):
                            with st.container(key="labor_fields"):
                                st.markdown("#### 원문 검토 기사 수정" if review_only else "#### 요약 수정")
                                if review_only:
                                    st.caption("확인한 기사는 제목의 ‘원문 확인 필요’를 실제 요약 제목으로 바꿔 주세요. 미수정 기사는 목록에 남습니다.")
                                st.caption("제목과 내용을 수정한 뒤 아래에서 저장하세요. 저장하면 미리보기와 엑셀·PDF에 함께 반영됩니다.")
                                with st.form("labor_edit_form"):
                                    edits = []
                                    category = None
                                    section_no = 0
                                    for n, row in enumerate(digest["articles"], 1):
                                        if review_only and n not in review_ids:
                                            edits.append((row["title"], row["summary"]))
                                            continue
                                        if row["category"] != category:
                                            category = row["category"]
                                            section_no += 1
                                            st.markdown(f"##### {category}" if review_only else f"##### {section_no}. {category}")
                                        title = st.text_input(
                                            f"{n}. 제목 · PDF {row['pages']}쪽",
                                            value=row["title"], key=f"labor_title_{n}",
                                        )
                                        summary = st.text_area(
                                            f"{n}. 요약 내용", value=row["summary"],
                                            key=f"labor_summary_{n}", height=90,
                                        )
                                        edits.append((title, summary))
                                    save_col, cancel_col = st.columns(2)
                                    with save_col:
                                        save_edits = st.form_submit_button("수정 내용 저장")
                                    with cancel_col:
                                        cancel_edits = st.form_submit_button("수정 취소")
                                if cancel_edits:
                                    st.session_state.pop("labor_editing", None)
                                    st.rerun()
                                elif save_edits:
                                    try:
                                        updated = labor_welfare_summary.apply_edits(
                                            digest, edits, labor_report_date
                                        )
                                    except ValueError as exc:
                                        st.error(str(exc))
                                    except Exception as exc:
                                        st.error(f"수정 내용을 저장하지 못했습니다. 기존 결과는 유지됩니다. {exc}")
                                    else:
                                        st.session_state["labor_cases"] = labor_welfare_summary.remember_corrections(
                                            digest, updated, labor_cases
                                        )
                                        st.session_state["labor_cached_digest"] = updated
                                        st.session_state.pop("labor_editing", None)
                                        st.rerun()
                        else:
                            if st.button("요약 수정", key="labor_edit"):
                                st.session_state["labor_editing"] = True
                                st.rerun()
                            st.markdown(digest["preview_html"], unsafe_allow_html=True)
                            if digest.get("pdf_error"):
                                st.warning(digest["pdf_error"])
                            st.download_button(
                                "📥 요약 엑셀 다운로드",
                                data=digest["xlsx"],
                                file_name=f"근로복지공단_핵심요약_{labor_report_date:%Y%m%d}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_labor_summary_xlsx",
                            )
                            if digest.get("pdf"):
                                st.download_button(
                                    "📥 요약 PDF 다운로드",
                                    data=digest["pdf"],
                                    file_name=f"근로복지공단_핵심요약_{labor_report_date:%Y%m%d}.pdf",
                                    mime="application/pdf",
                                    key="download_labor_summary_pdf",
                                )
            else:
                st.session_state.pop("labor_cached_digest", None)
                st.session_state.pop("labor_cached_key", None)
                st.session_state.pop("labor_editing", None)
