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
CATEGORY_TERMS = {
    "공단 주요 소식": ("근로복지공단", "공단", "esg", "기후", "자원순환"),
    "산재보험": ("산재", "산업재해", "안전", "사고", "재해", "산업안전"),
    "근로자복지": ("퇴직연금", "기금", "복지", "임금", "생활안정", "저소득"),
    "의료사업": ("병원", "의료", "진료", "공공병원", "건강보험"),
    "노동·경제 동향": ("노동", "근로자", "고용", "임금", "노조", "반도체", "경제"),
    "정부부처 및 공공기관": ("정부", "부처", "고용노동부", "공공기관", "정책", "국회"),
    "조직문화": ("육아", "청년", "직장", "조직문화", "인재", "일·가정"),
}
SKIP_LINES = (
    "worker's compensation", "뉴스스크랩", "목차", "http", "www.", "page ",
)


def _clean(text):
    text = (text or "").replace("\x00", " ")
    return re.sub(r"\s+", " ", text).strip()


def _is_noise(line):
    low = line.lower()
    return not line or len(line) < 6 or any(term in low for term in SKIP_LINES)


def _extract_articles(pdf_bytes):
    reader = PdfReader(BytesIO(pdf_bytes))
    if reader.is_encrypted:
        raise ValueError("암호가 설정된 PDF는 처리할 수 없습니다.")
    articles = []
    seen = set()
    # 표지와 목차를 제외한 본문 페이지에서 기사 제목과 앞부분을 추출한다.
    for page_no, page in enumerate(reader.pages, start=1):
        if page_no <= 2:  # 표지와 목차
            continue
        raw = page.extract_text() or ""
        lines = [_clean(line) for line in raw.splitlines()]
        lines = [line for line in lines if not _is_noise(line)]
        if len(lines) < 2:
            continue
        title_idx = next(
            (i for i, line in enumerate(lines[:12])
             if 12 <= len(line) <= 180 and not line.endswith(("…", "..."))),
            None,
        )
        if title_idx is None:
            continue
        title = lines[title_idx].strip("·•▪■ ")
        if len(title) < 8 or title in seen:
            continue
        # 기사 제목 다음의 본문에서 문장 단위로 요약 근거를 추출한다.
        body = " ".join(lines[title_idx + 1:])
        body = re.sub(r"(\s+)", " ", body).strip()
        if len(body) < 35:
            continue
        sentences = re.split(r"(?<=[.!?。])\s+", body)
        summary = " ".join(s for s in sentences if len(s) > 12)[:360].strip()
        if len(summary) < 30:
            summary = body[:300].rsplit(" ", 1)[0]
        if len(summary) > 300:
            summary = summary[:297].rsplit(" ", 1)[0] + "…"
        seen.add(title)
        articles.append({
            "title": title,
            "summary": summary,
            "page": page_no,
        })
    if not articles:
        raise ValueError(
            "PDF에서 검색 가능한 기사 본문을 찾지 못했습니다. 이미지로만 된 스캔 PDF라면 OCR 처리된 PDF로 저장해 다시 올려 주세요."
        )
    return articles


def _classify(article):
    text = (article["title"] + " " + article["summary"]).lower()
    scores = {
        category: sum(term.lower() in text for term in terms)
        for category, terms in CATEGORY_TERMS.items()
    }
    return max(CATEGORIES, key=lambda category: scores[category])


def _make_xlsx(articles, report_date):
    wb = Workbook()
    ws = wb.active
    ws.title = "근로복지공단 요약"
    ws.merge_cells("A1:D1")
    ws["A1"] = f"근로복지공단 조간 뉴스 스크랩 핵심 요약 ({report_date:%Y. %m. %d.})"
    ws["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color="14233B")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.append(["분야", "기사 제목", "핵심 내용", "스크랩 쪽"])
    for cell in ws[2]:
        cell.font = Font(name="맑은 고딕", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="075EAA")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin", color="D7E2EE")
    for row_idx, article in enumerate(articles, start=3):
        ws.append([article["category"], article["title"], article["summary"], article["page"]])
        for cell in ws[row_idx]:
            cell.font = Font(name="맑은 고딕", size=10, color="202B3C")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin)
        ws.row_dimensions[row_idx].height = max(42, min(88, 18 * (len(article["summary"]) // 52 + 1)))
    for col, width in {"A": 23, "B": 42, "C": 88, "D": 12}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:D{ws.max_row}"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _font_name():
    candidates = [
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
        "/usr/share/fonts/truetype/nanum/NanumGothic-Regular.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "C:/Windows/Fonts/malgun.ttf",
    ]
    for path in candidates:
        if Path(path).is_file():
            try:
                pdfmetrics.registerFont(TTFont("LaborKorean", path, subfontIndex=0 if path.endswith(".ttc") else 0))
                return "LaborKorean"
            except Exception:
                continue
    raise RuntimeError("한글 PDF 글꼴을 찾지 못했습니다. 엑셀 파일을 이용해 주세요.")


def _make_pdf(articles, report_date):
    """첨부된 핵심요약처럼 A4 한 페이지 보고서 PDF를 만든다."""
    from reportlab.platypus import KeepInFrame, HRFlowable

    font = _font_name()
    out = BytesIO()
    page_width, page_height = A4
    left = 15 * mm
    right = 15 * mm
    bottom = 13 * mm
    header_height = 28 * mm

    def draw_header(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#075EAA"))
        canvas.setLineWidth(2.2)
        canvas.line(left, page_height - 12 * mm, page_width - right, page_height - 12 * mm)

        canvas.setFont(font, 7.5)
        canvas.setFillColor(colors.HexColor("#0875B9"))
        canvas.drawString(left, page_height - 20 * mm, "근로복지공단 | 일터에 안심, 생활에 안정")

        canvas.setFont(font, 16)
        canvas.setFillColor(colors.HexColor("#17243A"))
        canvas.drawString(left, page_height - 30 * mm, "조간 뉴스 스크랩 핵심 요약")

        weekday = "월화수목금토일"[report_date.weekday()]
        date_label = f"{report_date:%Y. %m. %d.} ({weekday})"
        canvas.setFont(font, 8)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawRightString(page_width - right, page_height - 20 * mm, date_label)
        canvas.setFont(font, 7.5)
        canvas.drawRightString(page_width - right, page_height - 26 * mm, "주요 분야 동향 브리핑")

        canvas.setStrokeColor(colors.HexColor("#1D65B2"))
        canvas.setLineWidth(0.7)
        canvas.line(left, page_height - 34 * mm, page_width - right, page_height - 34 * mm)

        canvas.setStrokeColor(colors.HexColor("#C8D7E8"))
        canvas.setLineWidth(0.5)
        canvas.line(left, bottom - 2 * mm, page_width - right, bottom - 2 * mm)
        canvas.setFont(font, 7)
        canvas.setFillColor(colors.HexColor("#62758A"))
        canvas.drawString(left, bottom - 7 * mm, "근로복지공단 일일 조간 뉴스 스크랩 요약")
        canvas.restoreState()

    doc = SimpleDocTemplate(
        out, pagesize=A4,
        rightMargin=right, leftMargin=left,
        topMargin=header_height, bottomMargin=bottom + 2 * mm,
        title="근로복지공단 조간 뉴스 스크랩 핵심 요약",
    )
    styles = getSampleStyleSheet()
    section_style = ParagraphStyle(
        "LaborSection", parent=styles["Heading2"], fontName=font,
        fontSize=9.5, leading=12, textColor=colors.HexColor("#075EAA"),
        spaceBefore=2.8 * mm, spaceAfter=1.2 * mm,
    )
    item_style = ParagraphStyle(
        "LaborItem", parent=styles["BodyText"], fontName=font,
        fontSize=7.7, leading=10.2, textColor=colors.HexColor("#17243A"),
        leftIndent=2.2 * mm, firstLineIndent=-2.2 * mm,
        spaceAfter=1.1 * mm, wordWrap="CJK",
    )

    grouped = {category: [] for category in CATEGORIES}
    for article in articles:
        grouped[article["category"]].append(article)

    story = []
    for index, category in enumerate(CATEGORIES, start=1):
        items = grouped[category]
        if not items:
            continue
        heading = Paragraph(f"{index}. {html.escape(category)}", section_style)
        heading_bar = Table([[ "", heading ]], colWidths=[1.2 * mm, page_width - left - right - 1.2 * mm])
        heading_bar.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#0086C9")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (0, 0), 0),
            ("RIGHTPADDING", (0, 0), (0, 0), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ("LEFTPADDING", (1, 0), (1, 0), 2 * mm),
        ]))
        story.append(heading_bar)
        for article in items:
            title = html.escape(article["title"])
            summary = html.escape(article["summary"].strip())
            story.append(Paragraph(f"• <b>{title}:</b> {summary}", item_style))
        story.append(HRFlowable(
            width="100%", thickness=0.4, color=colors.HexColor("#D4DFEA"),
            spaceBefore=0.3 * mm, spaceAfter=0.8 * mm,
        ))

    # 모든 항목을 제공된 예시처럼 한 장에 담고, 분량이 많으면 글자 크기를 함께 줄인다.
    available_width = page_width - left - right
    available_height = page_height - header_height - bottom - 3 * mm
    one_page = KeepInFrame(
        available_width, available_height, story, mode="shrink",
        hAlign="LEFT", vAlign="TOP",
    )
    doc.build([one_page], onFirstPage=draw_header, onLaterPages=draw_header)
    return out.getvalue()

def build_digest(pdf_bytes, report_date):
    articles = _extract_articles(pdf_bytes)
    for article in articles:
        article["category"] = _classify(article)
    grouped = {category: [a for a in articles if a["category"] == category] for category in CATEGORIES}
    preview_parts = []
    for index, category in enumerate(CATEGORIES, start=1):
        if grouped[category]:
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
        "notice": "핵심 내용은 기사 본문 앞부분에서 자동 발췌했으며, 분야는 제목·본문의 단어로 자동 분류했습니다. 다운로드 전 결과를 확인해 주세요.",
        "preview_html": "".join(preview_parts),
        "xlsx": xlsx_data,
        "pdf": pdf_data,
        "pdf_error": pdf_error,
    }
