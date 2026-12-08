from __future__ import annotations

from datetime import datetime, timedelta, timezone
from io import BytesIO
import re

import pandas as pd
import streamlit as st


KST = timezone(timedelta(hours=9))


def _clean(value):
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def build_goseong_txt(uploaded_file):
    """기사입력 시트의 A:C 자료를 기사출력 시트 형식의 TXT로 변환합니다."""
    raw = uploaded_file.getvalue()
    try:
        rows = pd.read_excel(
            BytesIO(raw),
            sheet_name="기사입력",
            header=None,
            usecols="A:F",
            dtype=object,
            engine="openpyxl",
        )
    except ValueError as exc:
        raise ValueError("엑셀에 '기사입력' 시트가 있는지 확인해 주세요.") from exc

    if rows.empty:
        raise ValueError("'기사입력' 시트에 입력된 자료가 없습니다.")

    def value_at(row, column_index):
        return _clean(row.iloc[column_index]) if column_index < len(row) else ""

    headers = [re.sub(r"\s+", "", _clean(v)) for v in rows.iloc[0].tolist()]
    if not any("지역" == h for h in headers) or not any("매체명" == h for h in headers) or not any(
        h in ("기사제목", "제목") for h in headers
    ):
        raise ValueError("첫 행에 '지역, 매체명, 기사제목' 머리글이 있는지 확인해 주세요.")

    default_region = value_at(rows.iloc[1], 5) if len(rows) > 1 else ""
    sections = {}
    article_count = 0

    for row_index in range(1, len(rows)):
        row = rows.iloc[row_index]
        region = value_at(row, 0) or default_region
        press = value_at(row, 1)
        title = value_at(row, 2)

        if not title:
            continue
        if not region:
            raise ValueError(
                f"엑셀 {row_index + 1}행의 지역이 비어 있습니다. A열이나 기본 지역 F2를 입력해 주세요."
            )
        if not press:
            raise ValueError(f"엑셀 {row_index + 1}행의 매체명이 비어 있습니다.")

        sections.setdefault(region, []).append((press, title))
        article_count += 1

    if not article_count:
        raise ValueError("기사 제목이 있는 입력 행을 찾지 못했습니다.")

    lines = []
    for region, articles in sections.items():
        if lines:
            lines.append("")
        lines.append(f"□ {region}")
        for press, title in articles:
            lines.append(f"  ▸  {press} = {title}")

    return "\n".join(lines) + "\n", article_count, len(sections)


def render_goseong_ui():
    st.markdown("### 고성군청 기사출력 TXT 만들기")
    st.caption(
        "'기사입력' 시트의 지역·매체명·기사제목을 읽어 "
        "'기사출력' 시트와 같은 형식으로 TXT 파일을 만듭니다. "
        "엑셀 VBA 매크로는 실행하지 않습니다."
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
