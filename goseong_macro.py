from __future__ import annotations

from datetime import datetime, timedelta, timezone
from io import BytesIO
import re

import pandas as pd
import streamlit as st


KST = timezone(timedelta(hours=9))

CENTRAL_MEDIA = {
    "조선일보", "중앙일보", "동아일보", "한겨레", "경향신문",
    "한국일보", "서울신문", "매일경제", "한국경제", "국민일보",
    "세계일보", "문화일보", "내일신문", "서울경제", "헤럴드경제",
    "아시아경제", "파이낸셜뉴스", "전자신문", "디지털타임스",
    "머니투데이", "연합뉴스", "뉴스1", "뉴시스",
}
GYEONGNAM_MEDIA = {
    "경남도민신문", "경남도민일보", "경남매일", "경남신문",
    "경남연합일보", "경남일보", "국제신문", "뉴스경남", "부산일보",
}


def _clean(value):
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def _normalize_header(value):
    return re.sub(r"\s+", "", _clean(value)).lower()


def _classify_media(press):
    name = re.sub(r"\s+", "", _clean(press))
    if name in GYEONGNAM_MEDIA or "경남" in name:
        return "경남"
    if name in CENTRAL_MEDIA:
        return "중앙지"
    raise ValueError(
        f"매체명 '{press}'의 지역을 자동 분류할 수 없습니다. "
        "중앙지 또는 경남 매체명인지 확인해 주세요."
    )


def _collect_explicit_region_rows(rows):
    if rows.empty:
        raise ValueError("'기사입력' 시트에 입력된 자료가 없습니다.")

    headers = [_normalize_header(value) for value in rows.iloc[0].tolist()]
    expected = {"지역": None, "매체명": None, "기사제목": None}
    for idx, header in enumerate(headers):
        if header == "지역":
            expected["지역"] = idx
        elif header == "매체명":
            expected["매체명"] = idx
        elif header in ("기사제목", "제목"):
            expected["기사제목"] = idx
    if any(index is None for index in expected.values()):
        raise ValueError("첫 행에 '지역, 매체명, 기사제목' 머리글이 있는지 확인해 주세요.")

    default_region = _clean(rows.iloc[1, 5]) if len(rows) > 1 and len(rows.columns) > 5 else ""
    articles = []
    for row_index in range(1, len(rows)):
        row = rows.iloc[row_index]

        def cell(column_name):
            index = expected[column_name]
            return _clean(row.iloc[index]) if index < len(row) else ""

        region = cell("지역") or default_region
        press = cell("매체명")
        title = cell("기사제목")
        if not title:
            continue
        if not region:
            raise ValueError(
                f"엑셀 {row_index + 1}행의 지역이 비어 있습니다. "
                "지역 열이나 기본 지역 F2를 입력해 주세요."
            )
        if not press:
            raise ValueError(f"엑셀 {row_index + 1}행의 매체명이 비어 있습니다.")
        articles.append((region, press, title))
    return articles


def _group_marker(value):
    label = re.sub(r"\\s+", "", _clean(value)).strip("□■")
    if label in {"중앙지", "중앙지그룹", "중앙"}:
        return "중앙지"
    if label in {"경남", "경남지", "경남그룹"}:
        return "경남"
    return ""


def _collect_article_list_rows(rows):
    if rows.empty:
        raise ValueError("'기사 목록' 시트에 입력된 자료가 없습니다.")

    headers = [_normalize_header(value) for value in rows.iloc[0].tolist()]
    title_col = next(
        (idx for idx, header in enumerate(headers) if header in ("기사제목", "제목")),
        None,
    )
    press_col = next(
        (idx for idx, header in enumerate(headers) if header in ("매체명", "언론사", "신문사")),
        None,
    )
    if title_col is None or press_col is None:
        raise ValueError("'기사 목록' 시트의 제목과 매체명 머리글을 확인해 주세요.")

    articles = []
    current_region = ""
    for row_index in range(1, len(rows)):
        row = rows.iloc[row_index]
        title = _clean(row.iloc[title_col]) if title_col < len(row) else ""
        press = _clean(row.iloc[press_col]) if press_col < len(row) else ""

        # 병합된 그룹 행은 A열에 지역명만 있고 매체명이 비어 있습니다.
        group = _group_marker(title) if not press else ""
        if group:
            current_region = group
            continue
        if not title:
            continue
        if not press:
            raise ValueError(f"엑셀 {row_index + 1}행의 매체명이 비어 있습니다.")

        # 엑셀에 그룹 행이 있으면 해당 그룹을 우선 사용하고,
        # 그룹 행이 없는 기사목록은 매체명으로 중앙지/경남을 분류합니다.
        region = current_region or _classify_media(press)
        articles.append((region, press, title))
    return articles


def build_goseong_txt(uploaded_file):
    """기사입력 또는 기사 목록 시트에서 기사출력 형식의 TXT를 만듭니다."""
    try:
        workbook = pd.ExcelFile(BytesIO(uploaded_file.getvalue()), engine="openpyxl")
    except Exception as exc:
        raise ValueError("엑셀 파일을 열 수 없습니다. XLSM/XLSX 파일인지 확인해 주세요.") from exc

    sheet_lookup = {_normalize_header(name): name for name in workbook.sheet_names}
    if "기사입력" in sheet_lookup:
        sheet_name = sheet_lookup["기사입력"]
        rows = workbook.parse(
            sheet_name=sheet_name,
            header=None,
            usecols="A:F",
            dtype=object,
        )
        articles = _collect_explicit_region_rows(rows)
    elif "기사목록" in sheet_lookup:
        sheet_name = sheet_lookup["기사목록"]
        rows = workbook.parse(
            sheet_name=sheet_name,
            header=None,
            usecols="A:C",
            dtype=object,
        )
        articles = _collect_article_list_rows(rows)
    else:
        raise ValueError("'기사입력' 또는 '기사 목록' 시트를 찾을 수 없습니다.")

    if not articles:
        raise ValueError("기사 제목이 있는 입력 행을 찾지 못했습니다.")

    sections = {}
    for region, press, title in articles:
        sections.setdefault(region, []).append((press, title))

    lines = []
    for region, section_articles in sections.items():
        if lines:
            lines.append("")
        lines.append(f"□ {region}")
        for press, title in section_articles:
            lines.append(f"  ▸  {press} = {title}")

    return "\n".join(lines) + "\n", len(articles), len(sections)


def render_goseong_ui():
    st.markdown("### 고성군청 기사출력 TXT 만들기")
    st.caption(
        "'기사입력' 또는 '기사 목록' 시트를 읽어 '기사출력' 형식의 TXT를 만듭니다. "
        "'기사 목록'에 중앙지·경남 그룹 행이 있으면 그 그룹을 적용하고, "
        "그룹 행이 없으면 매체명으로 분류합니다. 엑셀 VBA는 실행하지 않습니다."
    )

    uploaded_file = st.file_uploader(
        "고성군청 매크로 엑셀 첨부 (.xlsm, .xlsx)",
        type=["xlsm", "xlsx"],
        key="goseong_macro_uploader",
    )
    if uploaded_file is None:
        return

    try:
        txt, article_count, section_count = build_goseong_txt(uploaded_file)
    except Exception as exc:
        st.error(f"TXT 파일을 만들지 못했습니다: {exc}")
        return

    st.success(f"변환 완료: 기사 {article_count}건, 지역 {section_count}개")
    st.text_area(
        "기사출력 TXT 미리보기",
        value=txt,
        height=420,
        key="goseong_macro_txt_preview",
    )
    st.download_button(
        "TXT 파일 다운로드",
        data=txt.encode("utf-8-sig"),
        file_name=f"고성군청_기사출력_{datetime.now(KST):%Y%m%d}.txt",
        mime="text/plain",
        key="goseong_macro_txt_download",
        type="primary",
    )
