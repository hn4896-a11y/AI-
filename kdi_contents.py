"""KDI headline index. Retain every selected source row in workbook order."""
import hashlib
import html
import re
from io import BytesIO
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen.canvas import Canvas


SECTIONS = ("국내", "국제")


def clean(value):
    return " ".join(str(value or "").split())


def link(value):
    url = clean(value)
    try:
        parsed = urlsplit(url)
        if parsed.scheme in ("https", "http") and parsed.hostname and " " not in url:
            return url
    except ValueError:
        pass
    return ""


def read_articles(data):
    book = load_workbook(BytesIO(data), read_only=True, data_only=True)
    aliases = {
        "title": ("기사제목", "제목", "기사명"),
        "media": ("매체명", "언론사", "매체", "신문사"),
        "category": ("카테고리", "분류", "구분", "분야"),
        "url": ("기사url", "url", "원문링크", "기사링크"),
    }
    try:
        for sheet in sorted(book, key=lambda s: s.title.replace(" ", "") != "기사목록"):
            rows = sheet.iter_rows(values_only=True)
            for _ in range(15):
                header = next(rows, None)
                if header is None:
                    break
                names = [clean(v).replace(" ", "").lower() for v in header]
                cols = {k: next((names.index(a) for a in options if a in names), None)
                        for k, options in aliases.items()}
                if cols["title"] is None or cols["media"] is None:
                    continue
                records = []
                for row in rows:
                    def field(key):
                        i = cols[key]
                        return clean(row[i]) if i is not None and i < len(row) else ""
                    title, media = field("title"), field("media")
                    if not title or (title.replace(" ", "") in aliases["title"] and media in aliases["media"]):
                        continue
                    category = field("category")
                    section = "국제" if category.startswith(("국제", "해외", "세계", "글로벌")) else "국내"
                    records.append({"포함": True, "구분": section, "매체명": media or "매체 미상",
                                    "기사 제목": title, "카테고리": category, "url": link(field("url"))})
                if not records:
                    raise ValueError("기사 제목이 입력된 행이 없습니다.")
                return records
        raise ValueError("기사 제목과 매체명 열이 있는 엑셀 파일을 선택해 주세요.")
    finally:
        book.close()


def group_rows(records):
    groups = {name: [] for name in SECTIONS}
    for i, row in enumerate(records, 1):
        if not row["포함"]:
            continue
        title, media = clean(row["기사 제목"]), clean(row["매체명"])
        if not title or not media or row["구분"] not in groups:
            raise ValueError(f"{i}번째 기사의 구분, 매체명, 제목을 확인해 주세요.")
        groups[row["구분"]].append((f"[{media}] {title}", row["url"]))
    return {k: v for k, v in groups.items() if v}


def preview(groups):
    parts = ['<div class="kdi-index">']
    for name, rows in groups.items():
        parts.append(f'<div class="kdi-heading">{name}</div>')
        for title, url in rows:
            text = html.escape(title)
            if url:
                text = f'<a target="_blank" rel="noopener noreferrer" href="{html.escape(url, quote=True)}">{text}</a>'
            parts.append(f'<div class="kdi-line"><span class="kdi-square">■</span><div>{text}</div></div>')
    return "".join(parts) + "</div>"


def excel(groups):
    from unicodedata import east_asian_width
    book = Workbook()
    sheet = book.active
    sheet.title = "KDI 목차 요약"
    sheet.sheet_view.showGridLines = False
    sheet.column_dimensions["A"].width = 4
    sheet.column_dimensions["B"].width = 108
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    n = 1
    for name, rows in groups.items():
        sheet.merge_cells(start_row=n, end_row=n, start_column=1, end_column=2)
        sheet.cell(n, 1, name).font = Font(name="맑은 고딕", size=14, bold=True, color="000000")
        sheet.row_dimensions[n].height = 29
        n += 1
        for title, url in rows:
            dot = sheet.cell(n, 1, "■")
            dot.font = Font(name="맑은 고딕", size=10, color="A6A6A6")
            dot.alignment = Alignment(vertical="center", horizontal="center")
            cell = sheet.cell(n, 2, title)
            if url:
                cell.hyperlink = url
            cell.font = Font(name="맑은 고딕", size=12, color="000000")
            cell.alignment = Alignment(wrap_text=True, vertical="center", indent=0)
            units = sum(2 if east_asian_width(c) in "WFA" else 1 for c in title)
            sheet.row_dimensions[n].height = 24 * (1 + (units-1)//90)
            n += 1
        n += 1
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()


def pdf(groups, fonts):
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph
    regular, bold = fonts
    hanja = "HYSMyeongJo-Medium"
    if hanja not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(UnicodeCIDFont(hanja))
    buf = BytesIO()
    canvas = Canvas(buf, pagesize=A4)
    canvas.setTitle("KDI 목차 요약")
    width, height = A4
    left, top, bottom = 35, height-36, 32
    text_x = left+19
    available = width-text_x-left
    style = ParagraphStyle("KDI", fontName=regular, fontSize=11.4, leading=16, wordWrap="CJK")
    y = top
    for name, rows in groups.items():
        heading = True
        for text, url in rows:
            escaped = re.sub(r"[\u3400-\u9fff]+", lambda m: f'<font name="{hanja}">{m[0]}</font>',
                             html.escape(text))
            para = Paragraph(escaped, style)
            _, h = para.wrap(available, height)
            if y-h-(23 if heading else 0)<bottom:
                canvas.showPage()
                y, heading = top, True
            if heading:
                canvas.setFont(bold, 13)
                canvas.drawString(left, y-12, name)
                y -= 23
                heading = False
            canvas.setFillGray(.65)
            canvas.rect(left+1, y-11, 7, 7, fill=1, stroke=0)
            canvas.setFillGray(0)
            para.drawOn(canvas, text_x, y-h)
            if url:
                canvas.linkURL(url, (text_x, y-h, width-left, y), relative=0, thickness=0)
            y -= h+5
        y -= 9
    canvas.save()
    return buf.getvalue()


def render(st, font_loader):
    st.markdown("""
    <style>
    .st-key-kdi_panel button, .st-key-kdi_panel button * {
        color:#000 !important; -webkit-text-fill-color:#000 !important;
    }
    .st-key-kdi_panel button {background:#fff !important;}
    .st-key-kdi_panel .kdi-index {background:white; padding:16px 18px; border-radius:8px;}
    .st-key-kdi_panel .kdi-index, .st-key-kdi_panel .kdi-index * {
        color:#000 !important; -webkit-text-fill-color:#000 !important;
        font-size:18px; text-align:left; line-height:1.55;
    }
    .kdi-index .kdi-heading {font-weight:800; margin:18px 0 5px;}
    .kdi-index .kdi-heading:first-child {margin-top:0;}
    .kdi-index .kdi-line {display:flex; align-items:baseline; gap:14px; padding:3px 0; overflow-wrap:anywhere;}
    .st-key-kdi_panel .kdi-index .kdi-square {color:#aaa !important; -webkit-text-fill-color:#aaa !important; font-size:14px;}
    .kdi-index a {text-decoration:none !important;}
    .kdi-index a:hover {text-decoration:underline !important;}
    </style>
    <div class="sub-page-container"><h2>4. KDI 목차 요약</h2>
    <p>기사 목록 엑셀을 올리면 국내·국제별로 매체명과 기사 제목을 정리합니다.</p></div>
    """, unsafe_allow_html=True)
    with st.container(key="kdi_panel"):
        upload = st.file_uploader("기사 목록 엑셀", type=["xlsx", "xlsm"], key="kdi_input")
        if upload is None:
            st.session_state.pop("kdi_index_data", None)
            return
        data = upload.getvalue()
        key = hashlib.sha256(data).hexdigest()
        state = st.session_state.get("kdi_index_data")
        if not state or state["key"] != key:
            try:
                state = {"key": key, "rows": read_articles(data)}
            except ValueError as exc:
                st.error(str(exc))
                return
            except Exception:
                st.error("엑셀을 열지 못했습니다. 암호를 해제하고 .xlsx 형식으로 저장한 뒤 다시 올려 주세요.")
                return
            st.session_state["kdi_index_data"] = state
        rows = state["rows"]
        st.caption("국제·해외·세계·글로벌 카테고리는 국제로 분류합니다. 각 구분 안에서는 엑셀 순서를 유지합니다.")
        with st.expander("목차 수정 · 기사 선택"):
            st.caption("포함을 해제하면 해당 기사가 빠집니다. 셀을 수정한 뒤 Enter를 누르면 아래 목차와 다운로드 파일에 반영됩니다.")
            table = [{k:v for k,v in row.items() if k!="url"} for row in rows]
            edited = st.data_editor(
                table, key="kdi_editor_"+key, hide_index=True, use_container_width=True,
                disabled=["카테고리"], num_rows="fixed",
                column_config={
                    "구분": st.column_config.SelectboxColumn("구분", options=list(SECTIONS), required=True),
                    "기사 제목": st.column_config.TextColumn("기사 제목", width="large", required=True),
                    "매체명": st.column_config.TextColumn("매체명", required=True),
                },
            )
        try:
            groups = group_rows([dict(record, url=src["url"]) for record,src in zip(edited,rows)])
        except ValueError as exc:
            st.warning(str(exc))
            return
        if not groups:
            st.info("목차에 포함할 기사를 한 건 이상 선택해 주세요.")
            return
        st.caption(" · ".join([f"총 {sum(map(len,groups.values()))}건"]+
                              [f"{name} {len(items)}건" for name,items in groups.items()]))
        if state.get("groups") != groups:
            state.update(groups=groups, xlsx=excel(groups), pdf=None)
            try:
                state["pdf"] = pdf(groups, font_loader())
            except Exception:
                st.warning("PDF를 만들지 못했습니다. 엑셀 파일을 이용해 주세요.")
        st.download_button("목차 엑셀 다운로드", state["xlsx"], "KDI_목차요약.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",key="kdi_xlsx")
        if state["pdf"]:
            st.download_button("목차 PDF 다운로드", state["pdf"], "KDI_목차요약.pdf", mime="application/pdf",key="kdi_pdf")
        st.html(preview(groups))
