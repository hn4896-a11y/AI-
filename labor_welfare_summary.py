"""근로복지공단 스크랩 PDF를 분야별 요약 엑셀/PDF로 변환한다."""
from datetime import date
from io import BytesIO
from pathlib import Path
import re
import html

from pypdf import PdfReader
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
# 첨부 스크랩 목차의 인쇄 쪽 범위를 기준으로 분야를 지정한다.
TOC_PRINT_PAGE_RANGES = [
    (1, 2, "공단 주요 소식"),
    (3, 14, "산재보험"),
    (15, 19, "근로자복지"),
    (20, 27, "의료사업"),
    (28, 38, "노동·경제 동향"),
    (39, 48, "정부부처 및 공공기관"),
    (49, 51, "조직문화"),
]


def _category_for_pdf_page(pdf_page_number):
    # 제공된 스크랩 PDF는 표지 1쪽과 목차 2쪽 뒤에 본문이 시작된다.
    printed_page = pdf_page_number - 3
    for first_page, last_page, category in TOC_PRINT_PAGE_RANGES:
        if first_page <= printed_page <= last_page:
            return category
    return None
SKIP_LINES = (
    "worker's compensation", "뉴스스크랩", "목차", "http", "www.", "page ",
)


def _clean(text):
    text = (text or "").replace("\x00", " ")
    return re.sub(r"\s+", " ", text).strip()


def _is_noise(line):
    low = line.lower()
    return not line or len(line) < 6 or any(term in low for term in SKIP_LINES)


def _parse_article_page(raw, page_no, seen):
    category = _category_for_pdf_page(page_no)
    if category is None:
        return None
    lines = [_clean(line) for line in (raw or "").splitlines()]
    lines = [line for line in lines if not _is_noise(line)]
    if len(lines) < 2:
        return None
    title_idx = next(
        (i for i, line in enumerate(lines[:12])
         if 12 <= len(line) <= 180 and not line.endswith(("…", "..."))),
        None,
    )
    if title_idx is None:
        return None
    title = lines[title_idx].strip("·•▪■ ")
    if len(title) < 8 or title in seen:
        return None
    body = " ".join(lines[title_idx + 1:])
    body = re.sub(r"\s+", " ", body).strip()
    if len(body) < 35:
        return None
    sentences = re.split(r"(?<=[.!?。])\s+", body)
    summary = " ".join(s for s in sentences if len(s) > 12)[:360].strip()
    if len(summary) < 30:
        summary = body[:300].rsplit(" ", 1)[0]
    if len(summary) > 300:
        summary = summary[:297].rsplit(" ", 1)[0] + "…"
    seen.add(title)
    return {
        "title": title,
        "summary": summary,
        "page": page_no - 3,
        "category": category,
    }


def _extract_articles(pdf_bytes):
    reader = PdfReader(BytesIO(pdf_bytes))
    if reader.is_encrypted:
        raise ValueError("암호가 설정된 PDF는 처리할 수 없습니다.")

    articles = []
    seen = set()
    # 먼저 PDF 안의 텍스트를 읽고, 이미지 PDF이면 OCR을 시도한다.
    for page_no, page in enumerate(reader.pages, start=1):
        if _category_for_pdf_page(page_no) is None:
            continue
        article = _parse_article_page(page.extract_text() or "", page_no, seen)
        if article:
            articles.append(article)

    if articles:
        return articles

    # 스캔본은 한 페이지씩 변환해 OCR하여 메모리 사용량을 제한한다.
    try:
        import pypdfium2 as pdfium
        import pytesseract
    except ImportError:
        return []

    try:
        pdf_document = pdfium.PdfDocument(pdf_bytes)
        for page_index in range(len(pdf_document)):
            page_no = page_index + 1
            if _category_for_pdf_page(page_no) is None:
                continue
            try:
                bitmap = pdf_document[page_index].render(scale=2.0)
                image = bitmap.to_pil()
                raw = pytesseract.image_to_string(
                    image, lang="kor+eng", config="--psm 6"
                )
                article = _parse_article_page(raw, page_no, seen)
                if article:
                    articles.append(article)
            except Exception:
                continue
        pdf_document.close()
    except Exception:
        return []
    return articles

def _classify(article):
    # 키워드 추측 대신 스크랩 목차의 실제 기사 쪽 번호로 분야를 고정한다.
    category = article.get("category")
    return category if category in CATEGORIES else "공단 주요 소식"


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
            ws.cell(current_row, 2, article["summary"])
            ws.cell(current_row, 2).font = Font(name="맑은 고딕", size=9, color="17243A")
            ws.cell(current_row, 2).alignment = Alignment(vertical="top", wrap_text=True)
            ws.cell(current_row, 4, f"{article['page']}쪽")
            ws.cell(current_row, 4).font = Font(name="맑은 고딕", size=8, color="64758B")
            ws.cell(current_row, 4).alignment = Alignment(horizontal="right", vertical="top")
            for col in range(1, 5):
                ws.cell(current_row, col).border = Border(bottom=thin)
            ws.row_dimensions[current_row].height = max(
                30, min(72, 16 * (max(len(article["title"]) // 24, len(article["summary"]) // 58) + 1))
            )
            current_row += 1

    for col, width in {"A": 39, "B": 46, "C": 34, "D": 12}.items():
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
        "의료사업": 2, "노동·경제 동향": 3,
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
            fontSize=7.6 * scale, leading=9.15 * scale,
            textColor=navy, leftIndent=8.5 * scale,
            firstLineIndent=-6.5 * scale, spaceAfter=0, wordWrap="CJK",
        )
        rows = []
        measured_height = 0
        for number, category, items in visible_groups:
            rows.append(("heading", number, category, None, 0))
            measured_height += 14.2 * scale
            for article in items:
                title = html.escape(article["title"].strip())
                summary_text = article["summary"].strip()
                if len(summary_text) > 260:
                    summary_text = summary_text[:257].rsplit(" ", 1)[0] + "…"
                paragraph = Paragraph(f"• <b>{title}:</b> {html.escape(summary_text)}", style)
                _, height = paragraph.wrap(body_width - 5, page_height)
                measured_height += height + 1.4 * scale
                rows.append(("article", number, category, paragraph, height))
            rows.append(("divider", number, category, None, 0))
            measured_height += 4.8 * scale
        return rows, measured_height

    rows, measured_height = build_rows(1.0)
    available_height = body_top - body_bottom
    scale = min(1.0, max(0.65, available_height / max(1, measured_height)))
    if scale < 1.0:
        rows, measured_height = build_rows(scale)

    y = body_top
    for kind, number, category, paragraph, height in rows:
        if kind == "heading":
            y -= 2.2 * scale
            pdf.setFillColor(accent)
            pdf.rect(left, y - 8.6 * scale, 2.5 * scale, 11.5 * scale, fill=1, stroke=0)
            pdf.setFillColor(blue)
            pdf.setFont(bold_font, 9.2 * scale)
            pdf.drawString(left + 7 * scale, y - 6.8 * scale, f"{number}. {category}")
            y -= 12 * scale
        elif kind == "article":
            paragraph.drawOn(pdf, left + 2 * scale, y - height)
            y -= height + 1.4 * scale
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

def build_digest(pdf_bytes, report_date):
    articles = _extract_articles(pdf_bytes)
    for article in articles:
        article["category"] = _classify(article)
    if not articles:
        return {
            "article_count": 0,
            "notice": "읽을 수 있는 기사 본문을 찾지 못했습니다. 스캔 PDF는 OCR 처리된 PDF인지 확인해 주세요.",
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
                f"<span style='color:#718096'>(스크랩 {article['page']}쪽)</span></li>"
            )
        preview_parts.append("</ul>")
    xlsx_data = _make_xlsx(articles, report_date)
    pdf_data = None
    pdf_error = ""
    try:
        pdf_data = _make_pdf(articles, report_date)
    except Exception as exc:
        pdf_error = f"PDF 생성은 실패했지만 엑셀 파일은 만들었습니다: {exc}"
    return {
        "article_count": len(articles),
        "notice": "기사는 스크랩 PDF 목차의 쪽 구간에 따라 분야별로 분류했습니다. 기사가 없는 분야의 목차는 결과에서 제외했습니다.",
        "preview_html": "".join(preview_parts),
        "xlsx": xlsx_data,
        "pdf": pdf_data,
        "pdf_error": pdf_error,
    }
