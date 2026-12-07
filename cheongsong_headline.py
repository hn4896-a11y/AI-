from __future__ import annotations

from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import hashlib
import posixpath
import re
import zipfile

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont


MEDIA_ORDER = ["조선일보", "중앙일보", "동아일보", "한겨레", "경향신문", "한국일보", "서울신문"]
FRONT_PAGES = {"A01면", "001면", "01면", "1면"}
KST = timezone(timedelta(hours=9))
EMU_PER_POINT = 12700
CANVAS_CX, CANVAS_CY = 5010150, 7089246
BOXES_EMU = [
    (1085850, 1077792, 3676650, 361766),
    (1038225, 1839794, 3676650, 361766),
    (1047750, 2487494, 3676650, 672235),
    (1076325, 3401893, 3676650, 361766),
    (1038225, 4163893, 3676650, 361766),
    (1047750, 4954468, 3676650, 361766),
    (1047750, 5602169, 3676650, 672235),
]
UPLOAD_KEY = "cheongsong_article_workbook"
RESULT_KEY = "cheongsong_headline_result"
SIGNATURE_KEY = "cheongsong_article_signature"


def _font_path():
    candidates = [
        Path(__file__).with_name("KoPubDotumBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumBarunGothicBold.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"),
        Path("C:/Windows/Fonts/malgunbd.ttf"),
        Path("C:/Windows/Fonts/malgun.ttf"),
    ]
    return next((path for path in candidates if path.is_file()), None)


def _workbook_bytes(upload):
    raw = upload.getvalue()
    if upload.name.lower().endswith(".zip"):
        with zipfile.ZipFile(BytesIO(raw)) as archive:
            choices = [
                name for name in archive.namelist()
                if name.lower().endswith((".xlsm", ".xlsx"))
                and not name.startswith("__MACOSX/")
            ]
            if len(choices) != 1:
                raise ValueError("압축 파일 안에 XLSM 또는 XLSX 파일이 하나만 있어야 합니다.")
            return archive.read(choices[0])
    return raw


def _read_article_list(upload):
    workbook = _workbook_bytes(upload)
    try:
        rows = pd.read_excel(
            BytesIO(workbook),
            sheet_name="기사 목록",
            header=None,
            skiprows=1,
            usecols="A:C",
            dtype=str,
            engine="openpyxl",
        ).fillna("")
    except ValueError as exc:
        raise ValueError(
            "엑셀 파일에 이름이 '기사 목록'인 시트가 있는지 확인해 주세요."
        ) from exc

    rows.columns = ["기사 제목", "매체명", "지면번호"]
    for column in rows.columns:
        rows[column] = rows[column].astype(str).str.strip()
    return rows


def _select_front_page_articles(table):
    rows = table.copy()
    for column in ("기사 제목", "매체명", "지면번호"):
        if column not in rows.columns:
            raise ValueError("기사 목록 시트의 A열~C열을 확인해 주세요.")
        rows[column] = rows[column].fillna("").astype(str).str.strip()

    rows = rows[
        rows["기사 제목"].ne("")
        & rows["매체명"].isin(MEDIA_ORDER)
        & rows["지면번호"].isin(FRONT_PAGES)
    ]
    # 엑셀 매크로처럼 같은 신문은 마지막으로 나온 1면 제목을 표시합니다.
    return rows.drop_duplicates(subset=["매체명"], keep="last")


def _table_signature(table):
    normalized = table.fillna("").astype(str)
    return hashlib.sha256(normalized.to_csv(index=False).encode("utf-8")).hexdigest()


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


def render_headline_jpg(articles):
    image = _load_background()
    draw = ImageDraw.Draw(image)
    scale_x = image.width / CANVAS_CX
    scale_y = image.height / CANVAS_CY
    font_path = _font_path()

    for index, paper in enumerate(MEDIA_ORDER):
        row = next((item for item in articles if item["매체명"] == paper), None)
        if row is None:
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

    output = BytesIO()
    image.save(output, format="JPEG", quality=94, optimize=True, progressive=True)
    return output.getvalue()


def render_cheongsong_ui():
    st.markdown("### 청송군청 중앙지 헤드라인")
    st.caption(
        "'기사 목록' 시트가 포함된 XLSX, XLSM 또는 ZIP 파일을 첨부하세요. "
        "엑셀 VBA는 실행하지 않고 시트의 제목·매체명·지면번호만 읽습니다."
    )

    if st.button("초기화", key="cheongsong_headline_reset"):
        for key in (UPLOAD_KEY, RESULT_KEY, SIGNATURE_KEY):
            st.session_state.pop(key, None)
        st.rerun()

    upload = st.file_uploader(
        "기사 목록 엑셀 첨부 (.xlsx, .xlsm 또는 .zip)",
        type=["xlsx", "xlsm", "zip"],
        key=UPLOAD_KEY,
    )
    if upload is None:
        return

    try:
        articles = _read_article_list(upload)
    except Exception as exc:
        st.error(f"엑셀 파일을 읽지 못했습니다: {exc}")
        st.session_state.pop(RESULT_KEY, None)
        return

    signature = hashlib.sha256(upload.getvalue()).hexdigest()
    old_signature = st.session_state.get(SIGNATURE_KEY)
    if old_signature and old_signature != signature:
        st.session_state.pop(RESULT_KEY, None)
    st.session_state[SIGNATURE_KEY] = signature

    st.markdown("#### 첨부된 기사 목록")
    st.dataframe(articles, use_container_width=True, hide_index=True)

    if st.button("헤드라인", type="primary", key="cheongsong_headline_generate"):
        try:
            selected = _select_front_page_articles(articles)
            if selected.empty:
                st.warning(
                    "1면 기사를 찾지 못했습니다. 지면번호를 A01면, 001면, 01면 또는 1면으로 입력해 주세요."
                )
                st.session_state.pop(RESULT_KEY, None)
            else:
                st.session_state[RESULT_KEY] = {
                    "image": render_headline_jpg(selected.to_dict("records")),
                    "signature": signature,
                }
        except Exception as exc:
            st.error(f"헤드라인을 만들지 못했습니다: {exc}")
            st.session_state.pop(RESULT_KEY, None)

    result = st.session_state.get(RESULT_KEY)
    if result and result.get("signature") == signature:
        st.markdown("#### 헤드라인 미리보기")
        st.image(
            result["image"],
            caption="청송군청 중앙지 헤드라인",
            use_container_width=True,
        )
        st.download_button(
            "JPG 저장",
            data=result["image"],
            file_name=datetime.now(KST).strftime("%Y%m%d") + "_신문1면헤드라인.jpg",
            mime="image/jpeg",
            key="cheongsong_headline_download",
        )
