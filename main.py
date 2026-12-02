from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from pydantic import BaseModel
from openai import OpenAI
from pathlib import Path
from io import BytesIO
from xml.sax.saxutils import escape
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
import re


app = FastAPI(
    title="MUZAFFAR AI",
    description="Shaxsiy sun'iy intellekt yordamchisi",
    version="5.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://muzaffar9595.github.io",
        "http://localhost:5500",
        "http://127.0.0.1:5500"
    ],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)

BASE_DIR = Path(__file__).resolve().parent

# MUZAFFAR AI brend ranglari
NAVY = colors.HexColor("#163A63")
BLUE = colors.HexColor("#2476B8")
LIGHT_BLUE = colors.HexColor("#EAF3FA")
PALE = colors.HexColor("#F5F8FC")
DARK = colors.HexColor("#253447")
GRAY = colors.HexColor("#64748B")
LINE = colors.HexColor("#D8E2EC")
WHITE = colors.white


@app.get("/")
def home():
    index_file = BASE_DIR / "index.html"
    if index_file.exists():
        return FileResponse(str(index_file))
    return HTMLResponse("<h1>MUZAFFAR AI Server Online</h1>")


@app.get("/health")
def health():
    return {
        "status": "online",
        "assistant": "MUZAFFAR AI",
        "version": "5.0.0",
        "chat": "/chat",
        "pdf": "/pdf",
        "docx": "/docx",
        "xlsx": "/xlsx",
        "convert": "/convert-to-pdf"
    }


class ChatRequest(BaseModel):
    message: str


class PDFRequest(BaseModel):
    title: str = "MUZAFFAR AI hujjati"
    content: str


class DOCXRequest(BaseModel):
    title: str = "MUZAFFAR AI hujjati"
    content: str


class ExcelRequest(BaseModel):
    title: str = "MUZAFFAR AI hisoboti"
    headers: list[str]
    rows: list[list[str | int | float]]


def register_pdf_font():
    """Serverda yoki loyiha ichida mavjud Unicode shriftni topadi."""
    font_candidates = [
        BASE_DIR / "fonts" / "DejaVuSans.ttf",
        BASE_DIR / "DejaVuSans.ttf",
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSansCondensed.ttf"),
        Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"),
    ]
    bold_candidates = [
        BASE_DIR / "fonts" / "DejaVuSans-Bold.ttf",
        BASE_DIR / "DejaVuSans-Bold.ttf",
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
    ]

    regular_path = next((p for p in font_candidates if p.exists()), None)
    bold_path = next((p for p in bold_candidates if p.exists()), None)

    if regular_path:
        if "MuzaffarFont" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("MuzaffarFont", str(regular_path)))
        if bold_path:
            if "MuzaffarFont-Bold" not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont("MuzaffarFont-Bold", str(bold_path)))
            pdfmetrics.registerFontFamily(
                "MuzaffarFont",
                normal="MuzaffarFont",
                bold="MuzaffarFont-Bold",
                italic="MuzaffarFont",
                boldItalic="MuzaffarFont-Bold"
            )
        return "MuzaffarFont", (
            "MuzaffarFont-Bold" if bold_path else "MuzaffarFont"
        )

    # Zaxira shrift. O'zbek lotin harflari odatda chiqadi, ammo
    # serverda Unicode shrift bo'lmasa, fonts/DejaVuSans.ttf qo'shish tavsiya etiladi.
    return "Helvetica", "Helvetica-Bold"


def safe_inline_markup(text):
    """Oddiy Markdown bold va inline-code belgilarini PDF formatiga moslaydi."""
    text = escape(text)
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    text = re.sub(r"`(.+?)`", r'<font name="Courier">\1</font>', text)
    return text


def make_pdf_styles(font_regular, font_bold):
    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        name="MAI_Title",
        parent=styles["Title"],
        fontName=font_bold,
        fontSize=22,
        leading=28,
        textColor=NAVY,
        alignment=0,
        spaceBefore=4,
        spaceAfter=12,
        keepWithNext=True
    ))
    styles.add(ParagraphStyle(
        name="MAI_Subtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=9,
        leading=14,
        textColor=GRAY,
        spaceAfter=14
    ))
    styles.add(ParagraphStyle(
        name="MAI_Body",
        parent=styles["BodyText"],
        fontName=font_regular,
        fontSize=10.3,
        leading=16.5,
        textColor=DARK,
        spaceAfter=7,
        wordWrap="CJK"
    ))
    styles.add(ParagraphStyle(
        name="MAI_H1",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=16,
        leading=21,
        textColor=NAVY,
        spaceBefore=15,
        spaceAfter=8,
        keepWithNext=True
    ))
    styles.add(ParagraphStyle(
        name="MAI_H2",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=12.5,
        leading=17,
        textColor=BLUE,
        spaceBefore=11,
        spaceAfter=6,
        keepWithNext=True
    ))
    styles.add(ParagraphStyle(
        name="MAI_H3",
        parent=styles["Heading3"],
        fontName=font_bold,
        fontSize=11,
        leading=15,
        textColor=NAVY,
        spaceBefore=8,
        spaceAfter=5,
        keepWithNext=True
    ))
    styles.add(ParagraphStyle(
        name="MAI_Bullet",
        parent=styles["MAI_Body"],
        leftIndent=14,
        firstLineIndent=-8,
        bulletIndent=0,
        spaceAfter=4
    ))
    styles.add(ParagraphStyle(
        name="MAI_Small",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8,
        leading=11,
        textColor=GRAY
    ))
    return styles


def draw_pdf_page(canvas, doc):
    """Har sahifaga MUZAFFAR AI header/footer va sahifa raqamini chizadi."""
    canvas.saveState()
    page_width, page_height = A4

    # Yuqori brend chizig'i
    canvas.setFillColor(NAVY)
    canvas.rect(0, page_height - 7 * mm, page_width, 7 * mm, fill=1, stroke=0)
    canvas.setFillColor(BLUE)
    canvas.rect(0, page_height - 7 * mm, 35 * mm, 7 * mm, fill=1, stroke=0)

    # Header
    canvas.setFont("Helvetica-Bold", 8.5)
    canvas.setFillColor(NAVY)
    canvas.drawString(20 * mm, page_height - 15 * mm, "MUZAFFAR AI")
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(GRAY)
    canvas.drawRightString(page_width - 20 * mm, page_height - 15 * mm,
                          "PROFESSIONAL DOCUMENT")

    # Footer
    canvas.setStrokeColor(LINE)
    canvas.setLineWidth(0.6)
    canvas.line(20 * mm, 15 * mm, page_width - 20 * mm, 15 * mm)
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(GRAY)
    canvas.drawString(20 * mm, 10 * mm, "MUZAFFAR AI  |  Hujjatlar markazi")
    canvas.drawRightString(page_width - 20 * mm, 10 * mm,
                          f"{doc.page}")

    canvas.restoreState()


def create_pdf(title, content):
    buffer = BytesIO()
    font_regular, font_bold = register_pdf_font()
    styles = make_pdf_styles(font_regular, font_bold)

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=25 * mm,
        bottomMargin=22 * mm,
        title=title[:200],
        author="MUZAFFAR AI",
        subject="Professional hujjat"
    )

    story = []

    # Hujjat sarlavhasi uchun zamonaviy rangli blok
    title_text = safe_inline_markup(title.strip() or "MUZAFFAR AI hujjati")
    title_table = Table(
        [[Paragraph(title_text, styles["MAI_Title"])]],
        colWidths=[doc.width]
    )
    title_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BLUE),
        ("BOX", (0, 0), (-1, -1), 0.8, LINE),
        ("LINEBEFORE", (0, 0), (0, -1), 4, BLUE),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12),
        ("TOPPADDING", (0, 0), (-1, -1), 12),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    story.append(title_table)
    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph(
        "MUZAFFAR AI tomonidan tayyorlangan hujjat",
        styles["MAI_Subtitle"]
    ))

    lines = content.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    table_rows = []

    def flush_table():
        nonlocal table_rows
        if not table_rows:
            return
        cleaned = []
        for row in table_rows:
            cells = [c.strip() for c in row.strip().strip("|").split("|")]
            if cells and all(re.fullmatch(r":?-{3,}:?", c.replace(" ", "")) for c in cells):
                continue
            cleaned.append(cells)
        if cleaned:
            max_cols = max(len(row) for row in cleaned)
            normalized = [row + [""] * (max_cols - len(row)) for row in cleaned]
            data = []
            for ri, row in enumerate(normalized):
                data.append([
                    Paragraph(safe_inline_markup(cell), styles["MAI_Small"])
                    for cell in row
                ])
            widths = [doc.width / max_cols] * max_cols
            tbl = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("GRID", (0, 0), (-1, -1), 0.5, LINE),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, PALE]),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.append(Spacer(1, 3 * mm))
            story.append(tbl)
            story.append(Spacer(1, 3 * mm))
        table_rows = []

    for raw_line in lines:
        line = raw_line.strip()

        if line.startswith("|") and "|" in line[1:]:
            table_rows.append(line)
            continue
        flush_table()

        if not line:
            story.append(Spacer(1, 2.5 * mm))
            continue

        # Markdown headings
        if line.startswith("### "):
            story.append(Paragraph(
                safe_inline_markup(line[4:]), styles["MAI_H3"]
            ))
        elif line.startswith("## "):
            story.append(Paragraph(
                safe_inline_markup(line[3:]), styles["MAI_H2"]
            ))
        elif line.startswith("# "):
            story.append(Paragraph(
                safe_inline_markup(line[2:]), styles["MAI_H1"]
            ))
        elif line in ("---", "***", "___"):
            story.append(HRFlowable(
                width="100%", thickness=0.7, color=LINE,
                spaceBefore=4, spaceAfter=8
            ))
        elif re.match(r"^[-*•]\s+", line):
            bullet_text = re.sub(r"^[-*•]\s+", "", line)
            story.append(Paragraph(
                "• " + safe_inline_markup(bullet_text),
                styles["MAI_Bullet"]
            ))
        elif re.match(r"^\d+[.)]\s+", line):
            story.append(Paragraph(
                safe_inline_markup(line),
                styles["MAI_Bullet"]
            ))
        else:
            story.append(Paragraph(
                safe_inline_markup(line),
                styles["MAI_Body"]
            ))

    flush_table()

    if not content.strip():
        story.append(Paragraph(
            "Hujjat matni kiritilmagan.", styles["MAI_Body"]
        ))

    doc.build(
        story,
        onFirstPage=draw_pdf_page,
        onLaterPages=draw_pdf_page
    )
    buffer.seek(0)
    return buffer


@app.post("/pdf")
def generate_pdf(request: PDFRequest):
    if not request.content.strip():
        raise HTTPException(400, "PDF uchun matn kiritilmadi")

    try:
        pdf_file = create_pdf(request.title, request.content)
        return StreamingResponse(
            pdf_file,
            media_type="application/pdf",
            headers={
                "Content-Disposition":
                'attachment; filename="muzaffar_ai.pdf"'
            }
        )
    except Exception as e:
        print("PDF ERROR:", str(e))
        raise HTTPException(500, "PDF yaratishda xatolik yuz berdi")


@app.post("/docx")
def generate_docx(request: DOCXRequest):
    if not request.content.strip():
        raise HTTPException(400, "Word uchun matn kiritilmadi")

    try:
        document = Document()
        document.add_heading(request.title, level=1)
        for line in request.content.splitlines():
            document.add_paragraph(line)

        buffer = BytesIO()
        document.save(buffer)
        buffer.seek(0)

        return StreamingResponse(
            buffer,
            media_type=(
                "application/vnd.openxmlformats-officedocument."
                "wordprocessingml.document"
            ),
            headers={
                "Content-Disposition":
                'attachment; filename="muzaffar_ai.docx"'
            }
        )
    except Exception as e:
        print("DOCX ERROR:", str(e))
        raise HTTPException(500, "Word yaratishda xatolik yuz berdi")


@app.post("/xlsx")
def generate_excel(request: ExcelRequest):
    if not request.headers:
        raise HTTPException(400, "Excel ustunlari kiritilmadi")
    if len(request.headers) > 100:
        raise HTTPException(400, "Ustunlar soni juda ko'p")
    if len(request.rows) > 10000:
        raise HTTPException(400, "Qatorlar soni juda ko'p")
    if any(len(row) != len(request.headers) for row in request.rows):
        raise HTTPException(
            400, "Har bir qatorda ustunlar soni bir xil bo'lishi kerak"
        )

    try:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "MUZAFFAR AI"
        sheet.append(request.headers)

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                start_color="17365D",
                end_color="17365D",
                fill_type="solid"
            )
            cell.alignment = Alignment(horizontal="center")

        for row in request.rows:
            sheet.append(row)

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for column in sheet.columns:
            max_length = max(len(str(cell.value or "")) for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(
                max_length + 4, 45
            )

        buffer = BytesIO()
        workbook.save(buffer)
        buffer.seek(0)

        return StreamingResponse(
            buffer,
            media_type=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            headers={
                "Content-Disposition":
                'attachment; filename="muzaffar_ai.xlsx"'
            }
        )
    except Exception as e:
        print("EXCEL ERROR:", str(e))
        raise HTTPException(500, "Excel yaratishda xatolik yuz berdi")


@app.post("/convert-to-pdf")
async def convert_to_pdf(file: UploadFile = File(...)):
    filename = (file.filename or "").lower()

    try:
        if filename.endswith(".txt"):
            raw = await file.read()
            content = raw.decode("utf-8-sig")
        elif filename.endswith(".docx"):
            document = Document(file.file)
            content = "\n".join(
                paragraph.text for paragraph in document.paragraphs
            )
        else:
            raise HTTPException(
                400, "Faqat DOCX va TXT fayllar qabul qilinadi"
            )

        if not content.strip():
            raise HTTPException(400, "Hujjat ichida matn topilmadi")

        pdf_file = create_pdf(
            "MUZAFFAR AI - " + Path(filename).stem,
            content
        )
        return StreamingResponse(
            pdf_file,
            media_type="application/pdf",
            headers={
                "Content-Disposition":
                'attachment; filename="muzaffar_ai_converted.pdf"'
            }
        )
    except HTTPException:
        raise
    except Exception as e:
        print("CONVERSION ERROR:", str(e))
        raise HTTPException(
            500, "Hujjatni PDFga aylantirishda xatolik yuz berdi"
        )


@app.post("/chat")
def chat(request: ChatRequest):
    api_key = os.getenv("GROQ_API_KEY")
    if not api_key:
        raise HTTPException(
            500, "GROQ_API_KEY Render sozlamalarida topilmadi"
        )

    message = request.message.strip()
    if not message:
        raise HTTPException(400, "Savol bo'sh bo'lmasligi kerak")

    try:
        client = OpenAI(
            api_key=api_key,
            base_url="https://api.groq.com/openai/v1",
            timeout=60.0,
            max_retries=1
        )

        response = client.chat.completions.create(
            model="openai/gpt-oss-120b",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli shaxsiy sun'iy "
                        "intellekt yordamchisisan. Doimo o'zbek tilida "
                        "javob ber. Savollarga aniq, tushunarli va foydali "
                        "javob ber. Dasturlash, biznes, ta'lim, "
                        "texnologiya va kundalik hayotda yordam ber. "
                        "PDF, Word yoki Excel yaratish so'ralganda "
                        "tegishli xizmat mavjudligini tushuntir. "
                        "Fayl yaratildi deb yolg'on aytma."
                    )
                },
                {"role": "user", "content": message}
            ]
        )

        answer = response.choices[0].message.content
        if not answer:
            raise HTTPException(502, "AI javobi bo'sh qaytdi")

        return {
            "reply": answer,
            "assistant": "MUZAFFAR AI",
            "status": "success"
        }

    except HTTPException:
        raise
    except Exception as e:
        print("MUZAFFAR AI ERROR:", str(e))
        raise HTTPException(502, "AI xizmatida xatolik: " + str(e))
