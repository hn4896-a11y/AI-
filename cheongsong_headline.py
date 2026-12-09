from __future__ import annotations

from datetime import datetime, timedelta, timezone
import base64
from io import BytesIO
from pathlib import Path
import hashlib
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from copy import deepcopy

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
WORKBOOK_RESULT_KEY = "cheongsong_headline_workbook_result"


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


def _workbook_file(upload):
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
            name = choices[0]
            return archive.read(name), Path(name).suffix.lower()
    return raw, Path(upload.name).suffix.lower()


def _workbook_bytes(upload):
    return _workbook_file(upload)[0]


def _replace_headline_sheet_text(workbook_bytes, articles):
    """업로드 통합문서의 헤드라인 시트 텍스트 상자를 바꾸고 VBA 포함 파일로 반환합니다."""
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    document_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    drawing_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    drawing_text_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("", main_ns)
    ET.register_namespace("r", document_rel_ns)
    ET.register_namespace("xdr", drawing_ns)
    ET.register_namespace("a", drawing_text_ns)
    ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
    ET.register_namespace("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main")
    ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
    ET.register_namespace("a14", "http://schemas.microsoft.com/office/drawing/2010/main")

    def q(namespace, name):
        return f"{{{namespace}}}{name}"

    output = BytesIO()
    with zipfile.ZipFile(BytesIO(workbook_bytes), "r") as original:
        names = set(original.namelist())
        workbook_path = "xl/workbook.xml"
        rels_path = "xl/_rels/workbook.xml.rels"
        workbook_root = ET.fromstring(original.read(workbook_path))
        rels_root = ET.fromstring(original.read(rels_path))
        workbook_rels = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in rels_root.findall(q(package_rel_ns, "Relationship"))
        }
        headline_sheet = next(
            (sheet for sheet in workbook_root.findall(f".//{q(main_ns, 'sheet')}")
             if sheet.attrib.get("name") == "헤드라인"),
            None,
        )
        if headline_sheet is None:
            raise ValueError("엑셀 파일에 '헤드라인' 시트가 없습니다.")
        sheet_rel_id = headline_sheet.attrib.get(q(document_rel_ns, "id"))
        sheet_target = workbook_rels.get(sheet_rel_id)
        if not sheet_target:
            raise ValueError("'헤드라인' 시트 파일 위치를 확인할 수 없습니다.")
        sheet_path = posixpath.normpath(
            sheet_target.lstrip("/") if sheet_target.startswith("/")
            else posixpath.join(posixpath.dirname(workbook_path), sheet_target)
        )
        if sheet_path not in names:
            raise ValueError("'헤드라인' 시트 파일을 찾을 수 없습니다.")

        sheet_root = ET.fromstring(original.read(sheet_path))
        drawing_element = sheet_root.find(q(main_ns, "drawing"))
        if drawing_element is None:
            raise ValueError("'헤드라인' 시트에 편집 가능한 그림 양식이 없습니다.")
        sheet_rels_path = posixpath.join(
            posixpath.dirname(sheet_path),
            "_rels",
            posixpath.basename(sheet_path) + ".rels",
        )
        if sheet_rels_path not in names:
            raise ValueError("'헤드라인' 시트의 양식 연결 정보를 찾을 수 없습니다.")
        sheet_rels_root = ET.fromstring(original.read(sheet_rels_path))
        drawing_target = next(
            (item.attrib.get("Target") for item in sheet_rels_root.findall(q(package_rel_ns, "Relationship"))
             if item.attrib.get("Id") == drawing_element.attrib.get(q(document_rel_ns, "id"))),
            None,
        )
        if not drawing_target:
            raise ValueError("'헤드라인' 시트의 그림 양식을 찾을 수 없습니다.")
        drawing_path = posixpath.normpath(
            drawing_target.lstrip("/") if drawing_target.startswith("/")
            else posixpath.join(posixpath.dirname(sheet_path), drawing_target)
        )
        if drawing_path not in names:
            raise ValueError("'헤드라인' 시트의 그림 파일을 찾을 수 없습니다.")

        title_by_paper = {row["매체명"]: row["기사 제목"] for row in articles}
        drawing_root = ET.fromstring(original.read(drawing_path))
        matched = set()
        for shape in drawing_root.iter(q(drawing_ns, "sp")):
            properties = shape.find(f"{q(drawing_ns, 'nvSpPr')}/{q(drawing_ns, 'cNvPr')}")
            if properties is None:
                continue
            shape_name = properties.attrib.get("name", "")
            if not shape_name.startswith("txt"):
                continue
            paper = shape_name[3:]
            if paper not in MEDIA_ORDER:
                continue
            text_body = shape.find(q(drawing_ns, "txBody"))
            paragraph = text_body.find(q(drawing_text_ns, "p")) if text_body is not None else None
            if paragraph is None:
                continue

            paragraph_properties = paragraph.find(q(drawing_text_ns, "pPr"))
            existing_run = paragraph.find(q(drawing_text_ns, "r"))
            run_properties = existing_run.find(q(drawing_text_ns, "rPr")) if existing_run is not None else None
            for child in list(paragraph):
                if child is not paragraph_properties:
                    paragraph.remove(child)

            run = ET.Element(q(drawing_text_ns, "r"))
            if run_properties is not None:
                run.append(deepcopy(run_properties))
            text = ET.SubElement(run, q(drawing_text_ns, "t"))
            text.text = title_by_paper.get(paper, "")
            if text.text and (text.text.startswith(" ") or text.text.endswith(" ")):
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            paragraph.append(run)
            matched.add(paper)

        missing = set(MEDIA_ORDER) - matched
        if missing:
            raise ValueError(
                "'헤드라인' 시트에서 신문별 제목 상자를 찾지 못했습니다: "
                + ", ".join(sorted(missing))
            )

        replacements = {
            drawing_path: ET.tostring(drawing_root, encoding="utf-8", xml_declaration=True)
        }
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as updated:
            for item in original.infolist():
                updated.writestr(item, replacements.get(item.filename, original.read(item.filename)))

    return output.getvalue()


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
    try:
        return Image.open(path).convert("RGB")
    except (OSError, ValueError) as image_error:
        backup_path = path.with_suffix(path.suffix + ".b64")
        if not backup_path.is_file():
            raise FileNotFoundError(
                "청송군청 헤드라인 양식 배경 파일을 읽을 수 없습니다."
            ) from image_error
        try:
            encoded = backup_path.read_text(encoding="ascii")
            image_bytes = base64.b64decode(encoded, validate=True)
            return Image.open(BytesIO(image_bytes)).convert("RGB")
        except Exception as backup_error:
            raise OSError(
                "청송군청 헤드라인 양식 이미지가 손상되어 JPG를 만들 수 없습니다."
            ) from backup_error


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
    # 업로더의 흰색 배경에 놓이는 모든 안내 글자를 검정색으로 표시합니다.
    st.markdown(
        """
        <style>
        /* 청송군청 파일 업로더의 기본/hover/focus 상태를 모두 검정 글자로 표시 */
        [data-testid="stFileUploaderDropzone"],
        [data-testid="stFileUploaderDropzone"] *,
        [data-testid="stFileUploaderFile"],
        [data-testid="stFileUploaderFile"] * {
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            opacity: 1 !important;
            visibility: visible !important;
        }
        [data-testid="stFileUploaderDropzone"] button,
        [data-testid="stFileUploaderDropzone"] button:hover,
        [data-testid="stFileUploaderDropzone"] button:focus,
        [data-testid="stFileUploaderDropzone"] button:focus-visible,
        [data-testid="stFileUploaderDropzone"] button:active,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"],
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:hover,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:focus,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:focus-visible,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:active {
            min-width: 120px !important;
            min-height: 40px !important;
            padding: 0.35rem 0.8rem !important;
            background: #ffffff !important;
            border: 1px solid #000000 !important;
            border-color: #000000 !important;
            outline: 1px solid #000000 !important;
            outline-offset: -2px !important;
            box-shadow: none !important;
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
        }
        [data-testid="stFileUploaderDropzone"] button *,
        [data-testid="stFileUploaderDropzone"] button:hover *,
        [data-testid="stFileUploaderDropzone"] button:focus *,
        [data-testid="stFileUploaderDropzone"] button:focus-visible *,
        [data-testid="stFileUploaderDropzone"] button:active *,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"] *,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:hover *,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:focus *,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:focus-visible *,
        [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:active * {
            color: #000000 !important;
            -webkit-text-fill-color: #000000 !important;
            opacity: 1 !important;
            visibility: visible !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown("### 청송군청 중앙지 헤드라인")
    st.caption(
        "'기사 목록' 시트가 포함된 XLSX, XLSM 또는 ZIP 파일을 첨부하세요. "
        "엑셀 VBA는 실행하지 않고 시트의 제목·매체명·지면번호만 읽습니다."
    )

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
        st.session_state.pop(WORKBOOK_RESULT_KEY, None)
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
                records = selected.to_dict("records")
                result = {
                    "image": render_headline_jpg(records),
                    "signature": signature,
                    "workbook": None,
                    "workbook_extension": None,
                    "workbook_error": None,
                }
                try:
                    result["workbook"] = _replace_headline_sheet_text(
                        _workbook_bytes(upload), records
                    )
                    result["workbook_extension"] = _workbook_file(upload)[1]
                except Exception as workbook_exc:
                    result["workbook_error"] = str(workbook_exc)
                st.session_state[RESULT_KEY] = result
        except Exception as exc:
            st.error(f"헤드라인 JPG를 만들지 못했습니다: {exc}")
            st.session_state.pop(RESULT_KEY, None)

    result = st.session_state.get(RESULT_KEY)
    if result and result.get("signature") == signature:
        st.markdown("#### 헤드라인 미리보기")
        preview_b64 = base64.b64encode(result["image"]).decode("ascii")
        st.markdown(
            f"""
            <img
                src="data:image/jpeg;base64,{preview_b64}"
                alt="청송군청 중앙지 헤드라인 미리보기"
                style="
                    display: block;
                    margin: 0 auto;
                    width: auto;
                    height: auto;
                    max-width: min(90vw, 500px);
                    max-height: 65vh;
                    object-fit: contain;
                "
            />
            """,
            unsafe_allow_html=True,
        )
        st.download_button(
            "JPG 저장",
            data=result["image"],
            file_name=datetime.now(KST).strftime("%Y%m%d") + "_신문1면헤드라인.jpg",
            mime="image/jpeg",
            key="cheongsong_headline_download",
            type="primary",
        )
        if result.get("workbook"):
            workbook_name = Path(upload.name).stem + "_헤드라인완성" + result["workbook_extension"]
            st.download_button(
                "완성 엑셀 저장",
                data=result["workbook"],
                file_name=workbook_name,
                mime=(
                    "application/vnd.ms-excel.sheet.macroEnabled.12"
                    if result["workbook_extension"] == ".xlsm"
                    else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                ),
                key="cheongsong_workbook_download",
            )
        elif result.get("workbook_error"):
            st.caption("JPG는 만들었지만, 완성 엑셀 저장은 지원되지 않는 양식입니다.")
