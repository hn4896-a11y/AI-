from __future__ import annotations

from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import hashlib
import re

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont


MEDIA_ORDER = ["조선일보", "중앙일보", "동아일보", "한겨레", "경향신문", "한국일보", "서울신문"]
FRONT_PAGES = {"A01면", "001면", "01면", "1면"}
KST = timezone(timedelta(hours=9))
EMU_PER_POINT = 12700
CANVAS_CX, CANVAS_CY = 5010150, 7089246
# 엑셀 양식의 상자 위치를 위에서 아래 순서로 기록했습니다.
BOXES_EMU = [
    (1085850, 1077792, 3676650, 361766),
    (1038225, 1839794, 3676650, 361766),
    (1047750, 2487494, 3676650, 672235),
    (1076325, 3401893, 3676650, 361766),
    (1038225, 4163893, 3676650, 361766),
    (1047750, 4954468, 3676650, 361766),
    (1047750, 5602169, 3676650, 672235),
]
TABLE_KEY = "cheongsong_article_editor"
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


def _default_articles():
    return pd.DataFrame(
        [
            {"기사 제목": "", "매체명": paper, "지면번호": "A01면"}
            for paper in MEDIA_ORDER
        ],
        columns=["기사 제목", "매체명", "지면번호"],
    )


def _table_signature(table):
    normalized = table.fillna("").astype(str)
    return hashlib.sha256(normalized.to_csv(index=False).encode("utf-8")).hexdigest()


def _select_front_page_articles(table):
    rows = table.copy()
    expected = ["기사 제목", "매체명", "지면번호"]
    if any(column not in rows.columns for column in expected):
        raise ValueError("기사 제목, 매체명, 지면번호 열을 확인해 주세요.")

    for column in expected:
        rows[column] = rows[column].fillna("").astype(str).str.strip()

    rows = rows[
        rows["기사 제목"].ne("")
        & rows["매체명"].isin(MEDIA_ORDER)
        & rows["지면번호"].isin(FRONT_PAGES)
    ]
    # 엑셀 매크로처럼 같은 신문이 여러 번 있으면 목록의 마지막 1면 제목을 사용합니다.
    return rows.drop_duplicates(subset=["매체명"], keep="last")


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
        font = (
            ImageFont.truetype(str(font_path), font_size)
            if font_path
            else ImageFont.load_default()
        )
        margin_x = round(3 * EMU_PER_POINT * scale_x)
        margin_y = round(2 * EMU_PER_POINT * scale_y)
        lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
        line_height = max(
            1,
            font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale_y),
        )

        while len(lines) * line_height > height - 2 * margin_y and font_size > 16:
            font_size -= 1
            font = (
                ImageFont.truetype(str(font_path), font_size)
                if font_path
                else ImageFont.load_default()
            )
            lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
            line_height = max(
                1,
                font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale_y),
            )

        top = y + max(margin_y, (height - len(lines) * line_height) // 2)
        for line in lines:
            line_width = draw.textlength(line, font=font)
            draw.text(
                (x + (width - line_width) / 2, top),
                line,
                fill=(0, 0, 0),
                font=font,
            )
            top += line_height

    output = BytesIO()
    image.save(output, format="JPEG", quality=94, optimize=True, progressive=True)
    return output.getvalue()


def render_cheongsong_ui():
    st.markdown("### 청송군청 중앙지 헤드라인")
    st.caption(
        "엑셀의 ‘기사 목록’ 시트처럼 제목, 매체명, 지면번호를 입력한 뒤 "
        "‘헤드라인’을 누르면 양식에 배치합니다."
    )

    if st.button("초기화", key="cheongsong_headline_reset"):
        for key in (TABLE_KEY, RESULT_KEY, SIGNATURE_KEY):
            st.session_state.pop(key, None)
        st.rerun()

    st.markdown("#### 기사목록 입력")
    initial_table = _default_articles()
    edited_table = st.data_editor(
        initial_table,
        key=TABLE_KEY,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "기사 제목": st.column_config.TextColumn(
                "기사 제목",
                help="신문별로 헤드라인에 표시할 제목을 입력하세요.",
            ),
            "매체명": st.column_config.SelectboxColumn(
                "매체명",
                options=MEDIA_ORDER,
                required=True,
            ),
            "지면번호": st.column_config.TextColumn(
                "지면번호",
                help="1면으로 처리할 값: A01면, 001면, 01면 또는 1면",
            ),
        },
    )

    signature = _table_signature(edited_table)
    previous_signature = st.session_state.get(SIGNATURE_KEY)
    if previous_signature and previous_signature != signature:
        st.session_state.pop(RESULT_KEY, None)
    st.session_state[SIGNATURE_KEY] = signature

    if st.button("헤드라인", type="primary", key="cheongsong_headline_generate"):
        try:
            selected = _select_front_page_articles(edited_table)
            if selected.empty:
                st.warning(
                    "1면 기사를 찾지 못했습니다. 제목, 매체명, 지면번호를 확인해 주세요."
                )
                st.session_state.pop(RESULT_KEY, None)
            else:
                image_bytes = render_headline_jpg(selected.to_dict("records"))
                st.session_state[RESULT_KEY] = {
                    "image": image_bytes,
                    "articles": selected.to_dict("records"),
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
