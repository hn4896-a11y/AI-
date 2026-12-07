from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import re
from urllib.parse import urljoin, urlsplit

import requests
import streamlit as st
from bs4 import BeautifulSoup
from PIL import Image, ImageDraw, ImageFont


MEDIA_ORDER = ["조선일보", "중앙일보", "동아일보", "한겨레", "경향신문", "한국일보", "서울신문"]
SOURCES = {
    "조선일보": ("https://www.chosun.com/", {"chosun.com"}),
    "중앙일보": ("https://www.joongang.co.kr/", {"joongang.co.kr"}),
    "동아일보": ("https://www.donga.com/", {"donga.com"}),
    "한겨레": ("https://www.hani.co.kr/", {"hani.co.kr"}),
    "경향신문": ("https://www.khan.co.kr/", {"khan.co.kr"}),
    "한국일보": ("https://www.hankookilbo.com/", {"hankookilbo.com"}),
    "서울신문": ("https://www.seoul.co.kr/", {"seoul.co.kr"}),
}
KST = timezone(timedelta(hours=9))
EMU_PER_POINT = 12700
CANVAS_CX, CANVAS_CY = 5010150, 7089246
# 상자 위치는 첨부된 엑셀 양식에서 읽은 순서(위에서 아래)입니다.
BOXES_EMU = [
    (1085850, 1077792, 3676650, 361766),
    (1038225, 1839794, 3676650, 361766),
    (1047750, 2487494, 3676650, 672235),
    (1076325, 3401893, 3676650, 361766),
    (1038225, 4163893, 3676650, 361766),
    (1047750, 4954468, 3676650, 361766),
    (1047750, 5602169, 3676650, 672235),
}
SKIP_TITLES = {
    "주요기사", "전체보기", "최신 기사", "실시간 랭킹 기사",
    "속보", "정치", "경제", "사회", "국제", "문화", "스포츠",
    "오피니언", "구독신청", "검색", "메뉴",
}


def _font_path():
    candidates = [
        Path(__file__).with_name("KoPubDotumBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumBarunGothicBold.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"),
        Path("C:/Windows/Fonts/malgunbd.ttf"),
        Path("C:/Windows/Fonts/malgun.ttf"),
    ]
    return next((p for p in candidates if p.is_file()), None)


def _headline_from_page(paper, html, base_url, allowed_domains):
    soup = BeautifulSoup(html, "lxml")
    selectors = (
        "main h1 a[href], main h2 a[href], main h3 a[href], "
        "article h1 a[href], article h2 a[href], article h3 a[href], "
        "h1 a[href], h2 a[href], h3 a[href]"
    )
    seen = set()
    for anchor in soup.select(selectors):
        title = re.sub(r"\s+", " ", anchor.get_text(" ", strip=True))
        if not title or title in SKIP_TITLES or len(title) < 10 or len(title) > 100:
            continue
        if title in seen:
            continue
        href = urljoin(base_url, anchor.get("href", ""))
        parsed = urlsplit(href)
        if parsed.scheme != "https" or not any(
            parsed.hostname == domain or (parsed.hostname or "").endswith("." + domain)
            for domain in allowed_domains
        ):
            continue
        if parsed.path in {"", "/"}:
            continue
        seen.add(title)
        return {"매체명": paper, "기사 제목": title, "원문": href}
    raise ValueError("대표 기사 제목을 찾지 못했습니다. 신문사 홈페이지 구성이 바뀌었을 수 있습니다.")


def _fetch_one(paper):
    url, allowed_domains = SOURCES[paper]
    response = requests.get(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (compatible; CheongsongHeadline/1.0)",
            "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.5",
        },
        timeout=20,
    )
    response.raise_for_status()
    final_url = response.url
    final_host = urlsplit(final_url).hostname or ""
    if not any(final_host == domain or final_host.endswith("." + domain) for domain in allowed_domains):
        raise ValueError("신문사 홈페이지가 아닌 주소로 이동했습니다.")
    return _headline_from_page(paper, response.text, final_url, allowed_domains)


def fetch_central_headlines():
    """신문사 공개 홈페이지에서 대표 기사 제목과 원문 링크를 하나씩 가져옵니다."""
    rows, errors = {}, {}
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(_fetch_one, paper): paper for paper in MEDIA_ORDER}
        for future in as_completed(futures):
            paper = futures[future]
            try:
                rows[paper] = future.result()
            except Exception as exc:
                errors[paper] = str(exc)
    return [rows[p] for p in MEDIA_ORDER if p in rows], errors


def _wrap(draw, text, font, width):
    result, line = [], ""
    for word in re.findall(r"[^\s]+\s*|\s+", text.strip()):
        if line and draw.textlength(line + word, font=font) > width:
            result.append(line.rstrip())
            line = word.lstrip()
        else:
            line += word
    if line:
        result.append(line.rstrip())
    return result or [""]


def _load_background():
    path = Path(__file__).with_name("cheongsong_template.jpeg")
    if not path.is_file():
        raise FileNotFoundError("청송군청 헤드라인 양식 배경 파일이 없습니다.")
    return Image.open(path).convert("RGB")


def render_headline_jpg(rows):
    image = _load_background()
    draw = ImageDraw.Draw(image)
    scale_x = image.width / CANVAS_CX
    scale_y = image.height / CANVAS_CY
    font_path = _font_path()

    for index, paper in enumerate(MEDIA_ORDER):
        row = next((item for item in rows if item["매체명"] == paper), None)
        if not row:
            continue
        ex, ey, ecx, ecy = BOXES_EMU[index]
        x, y = round(ex * scale_x), round(ey * scale_y)
        width, height = round(ecx * scale_x), round(ecy * scale_y)
        font_size = max(18, round(14 * EMU_PER_POINT * scale_x))
        font = ImageFont.truetype(str(font_path), font_size) if font_path else ImageFont.load_default()
        margin_x = round(3 * EMU_PER_POINT * scale_x)
        margin_y = round(2 * EMU_PER_POINT * scale_y)
        lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
        line_height = max(1, font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale_y))
        while len(lines) * line_height > height - 2 * margin_y and font_size > 16:
            font_size -= 1
            font = ImageFont.truetype(str(font_path), font_size) if font_path else ImageFont.load_default()
            lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
            line_height = max(1, font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale_y))
        top = y + max(margin_y, (height - len(lines) * line_height) // 2)
        for line in lines:
            line_width = draw.textlength(line, font=font)
            draw.text((x + (width - line_width) / 2, top), line, fill=(0, 0, 0), font=font)
            top += line_height

    out = BytesIO()
    image.save(out, format="JPEG", quality=94, optimize=True, progressive=True)
    return out.getvalue()


def render_cheongsong_ui():
    st.markdown("### 중앙지 헤드라인 뉴스")
    st.caption(
        "신문사 홈페이지의 온라인 대표 기사를 수집합니다. "
        "인쇄 신문 1면 여부를 확인하는 기능은 아니며, 원문 링크를 함께 표시합니다."
    )

    left, right = st.columns([1, 5])
    with left:
        if st.button("초기화", key="cheongsong_clear"):
            for key in ("cheongsong_rows", "cheongsong_errors", "cheongsong_jpg"):
                st.session_state.pop(key, None)
            st.rerun()
    with right:
        collect = st.button(
            "중앙지 헤드라인 뉴스 수집",
            type="primary",
            key="cheongsong_collect",
        )

    if collect:
        with st.spinner("신문사 홈페이지에서 대표 기사를 가져오는 중입니다."):
            rows, errors = fetch_central_headlines()
        st.session_state["cheongsong_rows"] = rows
        st.session_state["cheongsong_errors"] = errors
        st.session_state.pop("cheongsong_jpg", None)

    rows = st.session_state.get("cheongsong_rows", [])
    errors = st.session_state.get("cheongsong_errors", {})
    for paper in MEDIA_ORDER:
        if paper in errors:
            st.warning(f"{paper}: 수집하지 못했습니다. ({errors[paper]})")
    if not rows:
        return

    st.markdown("#### 수집된 온라인 대표 기사")
    for row in rows:
        st.markdown(f"- **{row['매체명']}**: [{row['기사 제목']}]({row['원문']})")

    if st.button("헤드라인", key="cheongsong_generate"):
        try:
            st.session_state["cheongsong_jpg"] = render_headline_jpg(rows)
        except Exception as exc:
            st.error(f"헤드라인 이미지를 만들지 못했습니다: {exc}")

    jpg = st.session_state.get("cheongsong_jpg")
    if jpg:
        st.image(jpg, caption="청송군청 중앙지 헤드라인 JPG", use_container_width=True)
        st.download_button(
            "JPG 저장",
            data=jpg,
            file_name=datetime.now(KST).strftime("%Y%m%d") + "_신문1면헤드라인.jpg",
            mime="image/jpeg",
            key="cheongsong_jpg_download",
        )
