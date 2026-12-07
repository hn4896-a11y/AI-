from __future__ import annotations

from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont


MEDIA_ORDER = ["조선일보", "중앙일보", "동아일보", "한겨레", "경향신문", "한국일보", "서울신문"]
FRONT_PAGES = {"A01면", "001면", "01면", "1면"}
KST = timezone(timedelta(hours=9))
EMU_PER_POINT = 12700
NS = {
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def _workbook_bytes(upload):
    raw = upload.getvalue()
    if upload.name.lower().endswith(".zip"):
        with zipfile.ZipFile(BytesIO(raw)) as archive:
            choices = [name for name in archive.namelist()
                       if name.lower().endswith(".xlsm") and not name.startswith("__MACOSX/")]
            if len(choices) != 1:
                raise ValueError("압축 파일 안에 XLSM 파일이 하나만 있어야 합니다.")
            return archive.read(choices[0])
    return raw


def _articles(data):
    rows = pd.read_excel(BytesIO(data), sheet_name="기사 목록", header=None,
                         skiprows=1, usecols="A:C", dtype=str, engine="openpyxl").fillna("")
    rows.columns = ["기사 제목", "매체명", "지면"]
    for column in rows.columns:
        rows[column] = rows[column].astype(str).str.strip()
    rows = rows[(rows["기사 제목"] != "") & rows["매체명"].isin(MEDIA_ORDER)].copy()
    rows = rows[rows["지면"].isin(FRONT_PAGES)]
    # Excel 매크로가 아래 행으로 갈수록 같은 신문 상자를 덮어쓰므로 마지막 제목을 사용합니다.
    return rows.drop_duplicates(subset=["매체명"], keep="last")


def _font(size):
    candidates = [
        Path(__file__).with_name("KoPubDotumBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
        Path("/usr/share/fonts/truetype/nanum/NanumBarunGothicBold.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"),
        Path("C:/Windows/Fonts/malgunbd.ttf"),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return ImageFont.truetype(str(candidate), size=size)
    return ImageFont.load_default()


def _layout(data):
    with zipfile.ZipFile(BytesIO(data)) as archive:
        drawing = ET.fromstring(archive.read("xl/drawings/drawing1.xml"))
        rels = ET.fromstring(archive.read("xl/drawings/_rels/drawing1.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
        picture = next((node for node in drawing.findall(".//xdr:pic", NS)
                        if node.find(".//xdr:cNvPr", NS) is not None
                        and node.find(".//xdr:cNvPr", NS).attrib.get("name") == "Picture 2"), None)
        if picture is None:
            raise ValueError("헤드라인 배경 그림(Picture 2)을 찾지 못했습니다.")
        blip = picture.find(".//a:blip", NS)
        target = rel_map.get(blip.attrib.get("{%s}embed" % NS["r"])) if blip is not None else None
        if not target:
            raise ValueError("헤드라인 배경 그림 경로를 확인할 수 없습니다.")
        image_path = posixpath.normpath(posixpath.join("xl/drawings", target))
        background = Image.open(BytesIO(archive.read(image_path))).convert("RGBA")
        xfrm = picture.find(".//a:xfrm", NS)
        canvas = xfrm.find("a:ext", NS)
        canvas_cx, canvas_cy = int(canvas.attrib["cx"]), int(canvas.attrib["cy"])
        sx, sy = background.width / canvas_cx, background.height / canvas_cy
        boxes = {}
        for shape in drawing.findall(".//xdr:sp", NS):
            props = shape.find(".//xdr:cNvPr", NS)
            if props is None:
                continue
            name = props.attrib.get("name", "")
            paper = name[3:] if name.startswith("txt") else ""
            if paper not in MEDIA_ORDER:
                continue
            transform = shape.find(".//a:xfrm", NS)
            off, ext = transform.find("a:off", NS), transform.find("a:ext", NS)
            boxes[paper] = tuple(round(v) for v in (
                int(off.attrib["x"]) * sx, int(off.attrib["y"]) * sy,
                int(ext.attrib["cx"]) * sx, int(ext.attrib["cy"]) * sy))
    return background, boxes


def _wrap(draw, text, font, width):
    lines, line = [], ""
    for word in re.findall(r"\S+|\s+", text.strip()):
        candidate = line + word
        if line and draw.textlength(candidate, font=font) > width:
            lines.append(line.rstrip())
            line = word.lstrip()
        else:
            line = candidate
    if line:
        lines.append(line.rstrip())
    return lines or [""]


def _render(data, articles):
    image, boxes = _layout(data)
    scale = image.width / 2480
    font = _font(max(12, round(14 * 96 / 72 * scale)))
    draw = ImageDraw.Draw(image)
    for _, row in articles.iterrows():
        box = boxes.get(row["매체명"])
        if not box:
            continue
        x, y, width, height = box
        margin_x, margin_y = round(3 * 96 / 72 * scale), round(2 * 96 / 72 * scale)
        lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
        line_height = font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale)
        while len(lines) * line_height > height - 2 * margin_y and font.size > 10:
            font = _font(font.size - 1)
            lines = _wrap(draw, row["기사 제목"], font, max(1, width - 2 * margin_x))
            line_height = font.getbbox("가A")[3] - font.getbbox("가A")[1] + round(3 * scale)
        block_h = len(lines) * line_height
        top = y + max(margin_y, (height - block_h) // 2)
        for line in lines:
            line_w = draw.textlength(line, font=font)
            draw.text((x + (width - line_w) / 2, top), line, font=font, fill=(0, 0, 0, 255))
            top += line_height
    output = BytesIO()
    image.convert("RGB").save(output, format="PNG", optimize=True)
    return output.getvalue()


def render_cheongsong_ui():
    st.markdown("### 청송군청 1면 헤드라인")
    st.caption("헤드라인 XLSM 또는 제공된 ZIP을 올리면 엑셀 매크로의 신문별 배치와 PNG 저장을 앱에서 처리합니다.")
    upload = st.file_uploader("청송군청 헤드라인 파일 (.xlsm 또는 .zip)",
                              type=["xlsm", "zip"], key="cheongsong_headline_upload")
    if st.button("초기화", key="cheongsong_headline_reset"):
        st.session_state.pop("cheongsong_result", None)
        st.session_state.pop("cheongsong_input_id", None)
        st.rerun()
    if upload is None:
        return
    digest = (upload.name, len(upload.getvalue()))
    if st.session_state.get("cheongsong_input_id") != digest:
        st.session_state.pop("cheongsong_result", None)
        st.session_state["cheongsong_input_id"] = digest
    if st.button("헤드라인 자동 생성", type="primary", key="cheongsong_headline_generate"):
        try:
            workbook = _workbook_bytes(upload)
            articles = _articles(workbook)
            if articles.empty:
                st.session_state.pop("cheongsong_result", None)
                st.warning("지원하는 신문의 1면 기사를 찾지 못했습니다. 기사 목록의 제목, 매체명, 지면을 확인해 주세요.")
            else:
                png = _render(workbook, articles)
                st.session_state["cheongsong_result"] = {
                    "png": png, "articles": articles.to_dict("records"),
                    "name": datetime.now(KST).strftime("%Y%m%d") + "_신문1면헤드라인.png",
                }
        except Exception as exc:
            st.error(f"헤드라인을 만들지 못했습니다: {exc}")
            st.session_state.pop("cheongsong_result", None)
    result = st.session_state.get("cheongsong_result")
    if result:
        st.markdown("#### 매체별 헤드라인")
        st.dataframe(pd.DataFrame(result["articles"]), use_container_width=True, hide_index=True)
        st.image(result["png"], caption="엑셀 양식에 배치한 헤드라인 미리보기", use_container_width=True)
        st.download_button("헤드라인 PNG 저장", data=result["png"], file_name=result["name"],
                           mime="image/png", key="cheongsong_headline_download")
