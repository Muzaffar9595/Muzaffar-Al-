from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from pydantic import BaseModel, Field
from openai import OpenAI
from huggingface_hub import InferenceClient
from pathlib import Path
from io import BytesIO
from xml.sax.saxutils import escape
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
import re
import logging

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("muzaffar-ai")

app = FastAPI(
    title="MUZAFFAR AI",
    description="Professional sun'iy intellekt yordamchisi",
    version="6.0.0"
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
        "version": app.version,
        "endpoints": {
            "chat": "/chat",
            "pdf": "/pdf",
            "docx": "/docx",
            "xlsx": "/xlsx",
            "convert": "/convert-to-pdf",
            "image": "/generate-image",
            "video": "/generate-video"
        },
        "configuration": {
            "groq_token": bool(os.getenv("GROQ_API_KEY")),
            "hf_token": bool(os.getenv("HF_TOKEN")),
            "hf_image_model": os.getenv("HF_IMAGE_MODEL", "black-forest-labs/FLUX.1-schnell"),
            "hf_video_model": os.getenv("HF_VIDEO_MODEL", "Wan-AI/Wan2.2-TI2V-5B")
        }
    }


class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=12000)


class PDFRequest(BaseModel):
    title: str = Field(default="MUZAFFAR AI hujjati", max_length=200)
    content: str = Field(min_length=1, max_length=100000)


class DOCXRequest(BaseModel):
    title: str = Field(default="MUZAFFAR AI hujjati", max_length=200)
    content: str = Field(min_length=1, max_length=100000)


class ExcelRequest(BaseModel):
    title: str = Field(default="MUZAFFAR AI hisoboti", max_length=31)
    headers: list[str]
    rows: list[list[str | int | float]]


class ImageRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=2000)


class VideoRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=2000)


def register_pdf_font():
    regular_candidates = [
        BASE_DIR / "fonts" / "DejaVuSans.ttf",
        BASE_DIR / "DejaVuSans.ttf",
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"),
    ]
    bold_candidates = [
        BASE_DIR / "fonts" / "DejaVuSans-Bold.ttf",
        BASE_DIR / "DejaVuSans-Bold.ttf",
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
    ]
    regular = next((p for p in regular_candidates if p.exists()), None)
    bold = next((p for p in bold_candidates if p.exists()), None)

    if regular:
        if "MuzaffarFont" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("MuzaffarFont", str(regular)))
        if bold and "MuzaffarFont-Bold" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("MuzaffarFont-Bold", str(bold)))
        if bold:
            pdfmetrics.registerFontFamily(
                "MuzaffarFont", normal="MuzaffarFont",
                bold="MuzaffarFont-Bold", italic="MuzaffarFont",
                boldItalic="MuzaffarFont-Bold"
            )
        return "MuzaffarFont", "MuzaffarFont-Bold" if bold else "MuzaffarFont"
    return "Helvetica", "Helvetica-Bold"


def safe_markup(value):
    value = escape(str(value))
    value = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", value)
    value = re.sub(r"`(.+?)`", r'<font name="Courier">\1</font>', value)
    return value


def create_pdf(title, content):
    buffer = BytesIO()
    regular, bold = register_pdf_font()
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="MAITitle", parent=styles["Title"], fontName=bold,
        fontSize=21, leading=27, textColor=NAVY, alignment=0, spaceAfter=10
    ))
    styles.add(ParagraphStyle(
        name="MAIBody", parent=styles["BodyText"], fontName=regular,
        fontSize=10, leading=15, textColor=DARK, spaceAfter=7, wordWrap="CJK"
    ))
    styles.add(ParagraphStyle(
        name="MAIH1", parent=styles["Heading1"], fontName=bold,
        fontSize=16, leading=20, textColor=NAVY, spaceBefore=12, spaceAfter=7
    ))
    styles.add(ParagraphStyle(
        name="MAIH2", parent=styles["Heading2"], fontName=bold,
        fontSize=12, leading=16, textColor=BLUE, spaceBefore=9, spaceAfter=5
    ))
    styles.add(ParagraphStyle(
        name="MAISmall", parent=styles["Normal"], fontName=regular,
        fontSize=8, leading=11, textColor=GRAY
    ))

    doc = SimpleDocTemplate(
        buffer, pagesize=A4, rightMargin=20*mm, leftMargin=20*mm,
        topMargin=24*mm, bottomMargin=22*mm,
        title=(title or "MUZAFFAR AI hujjati")[:200], author="MUZAFFAR AI"
    )
    story = [
        Table([[Paragraph(safe_markup(title or "MUZAFFAR AI hujjati"), styles["MAITitle"])]],
              colWidths=[doc.width],
              style=TableStyle([
                  ("BACKGROUND", (0, 0), (-1, -1), LIGHT_BLUE),
                  ("BOX", (0, 0), (-1, -1), 0.8, LINE),
                  ("LINEBEFORE", (0, 0), (0, -1), 4, BLUE),
                  ("LEFTPADDING", (0, 0), (-1, -1), 12),
                  ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                  ("TOPPADDING", (0, 0), (-1, -1), 12),
                  ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
              ])),
        Spacer(1, 4*mm),
        Paragraph("MUZAFFAR AI tomonidan tayyorlangan hujjat", styles["MAISmall"]),
        Spacer(1, 4*mm)
    ]

    table_lines = []

    def flush_table():
        nonlocal table_lines
        if not table_lines:
            return
        rows = []
        for raw in table_lines:
            cells = [c.strip() for c in raw.strip().strip("|").split("|")]
            if cells and all(re.fullmatch(r":?-{3,}:?", c.replace(" ", "")) for c in cells):
                continue
            rows.append(cells)
        if rows:
            count = max(len(r) for r in rows)
            rows = [r + [""] * (count-len(r)) for r in rows]
            data = [[Paragraph(safe_markup(c), styles["MAISmall"]) for c in r] for r in rows]
            table = Table(data, colWidths=[doc.width/count]*count, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
                ("GRID", (0, 0), (-1, -1), 0.5, LINE),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, PALE]),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            story.extend([Spacer(1, 3*mm), table, Spacer(1, 3*mm)])
        table_lines = []

    for raw in content.replace("\r", "").split("\n"):
        line = raw.strip()
        if line.startswith("|") and "|" in line[1:]:
            table_lines.append(line)
            continue
        flush_table()
        if not line:
            story.append(Spacer(1, 2*mm))
        elif line.startswith("### "):
            story.append(Paragraph(safe_markup(line[4:]), styles["MAIH2"]))
        elif line.startswith("## "):
            story.append(Paragraph(safe_markup(line[3:]), styles["MAIH1"]))
        elif line.startswith("# "):
            story.append(Paragraph(safe_markup(line[2:]), styles["MAIH1"]))
        elif line in ("---", "***", "___"):
            story.append(HRFlowable(width="100%", thickness=0.7, color=LINE))
        elif re.match(r"^[-*•]\s+", line):
            story.append(Paragraph("• " + safe_markup(re.sub(r"^[-*•]\s+", "", line)), styles["MAIBody"]))
        else:
            story.append(Paragraph(safe_markup(line), styles["MAIBody"]))
    flush_table()

    if not content.strip():
        story.append(Paragraph("Hujjat matni kiritilmagan.", styles["MAIBody"]))

    def page_footer(canvas, page_doc):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(NAVY)
        canvas.rect(0, h-7*mm, w, 7*mm, fill=1, stroke=0)
        canvas.setFont("Helvetica-Bold", 8)
        canvas.setFillColor(NAVY)
        canvas.drawString(20*mm, h-15*mm, "MUZAFFAR AI")
        canvas.setStrokeColor(LINE)
        canvas.line(20*mm, 15*mm, w-20*mm, 15*mm)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(GRAY)
        canvas.drawString(20*mm, 10*mm, "MUZAFFAR AI | Hujjatlar markazi")
        canvas.drawRightString(w-20*mm, 10*mm, str(page_doc.page))
        canvas.restoreState()

    doc.build(story, onFirstPage=page_footer, onLaterPages=page_footer)
    buffer.seek(0)
    return buffer


@app.post("/pdf")
def generate_pdf(request: PDFRequest):
    try:
        return StreamingResponse(
            create_pdf(request.title, request.content),
            media_type="application/pdf",
            headers={"Content-Disposition": 'attachment; filename="muzaffar_ai.pdf"'}
        )
    except Exception:
        logger.exception("PDF ERROR")
        raise HTTPException(500, "PDF yaratishda xatolik yuz berdi")


@app.post("/docx")
def generate_docx(request: DOCXRequest):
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
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": 'attachment; filename="muzaffar_ai.docx"'}
        )
    except Exception:
        logger.exception("DOCX ERROR")
        raise HTTPException(500, "Word yaratishda xatolik yuz berdi")


@app.post("/xlsx")
def generate_excel(request: ExcelRequest):
    if not request.headers:
        raise HTTPException(400, "Excel ustunlari kiritilmadi")
    if len(request.headers) > 100 or len(request.rows) > 10000:
        raise HTTPException(400, "Excel ma'lumotlari hajmi juda katta")
    if any(len(row) != len(request.headers) for row in request.rows):
        raise HTTPException(400, "Har bir qatorda ustunlar soni bir xil bo'lishi kerak")
    try:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = request.title[:31] or "MUZAFFAR AI"
        sheet.append(request.headers)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        for row in request.rows:
            sheet.append(row)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns:
            max_length = max(len(str(cell.value or "")) for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(max_length+4, 45)
        buffer = BytesIO()
        workbook.save(buffer)
        buffer.seek(0)
        return StreamingResponse(
            buffer,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": 'attachment; filename="muzaffar_ai.xlsx"'}
        )
    except Exception:
        logger.exception("EXCEL ERROR")
        raise HTTPException(500, "Excel yaratishda xatolik yuz berdi")


@app.post("/convert-to-pdf")
async def convert_to_pdf(file: UploadFile = File(...)):
    filename = (file.filename or "").lower()
    try:
        if filename.endswith(".txt"):
            content = (await file.read()).decode("utf-8-sig")
        elif filename.endswith(".docx"):
            document = Document(file.file)
            content = "\n".join(p.text for p in document.paragraphs)
        else:
            raise HTTPException(400, "Faqat DOCX va TXT fayllar qabul qilinadi")
        if not content.strip():
            raise HTTPException(400, "Hujjat ichida matn topilmadi")
        return StreamingResponse(
            create_pdf("MUZAFFAR AI - " + Path(filename).stem, content),
            media_type="application/pdf",
            headers={"Content-Disposition": 'attachment; filename="muzaffar_ai_converted.pdf"'}
        )
    except HTTPException:
        raise
    except Exception:
        logger.exception("CONVERSION ERROR")
        raise HTTPException(500, "Hujjatni PDFga aylantirishda xatolik yuz berdi")
    finally:
        await file.close()


@app.post("/chat")
def chat(request: ChatRequest):
    api_key = os.getenv("GROQ_API_KEY")
    if not api_key:
        raise HTTPException(500, "GROQ_API_KEY Render sozlamalarida topilmadi")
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
            model=os.getenv("GROQ_MODEL", "openai/gpt-oss-120b"),
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli professional sun'iy intellekt yordamchisisan. "
                        "Doimo o'zbek tilida javob ber. Aniq, tushunarli va foydali javob ber. "
                        "PDF, Word, Excel, rasm yoki video yaratildi deb yolg'on aytma; "
                        "bu xizmatlar uchun tegishli API endpoint ishlatilishi kerak."
                    )
                },
                {"role": "user", "content": message}
            ]
        )
        answer = response.choices[0].message.content
        if not answer:
            raise HTTPException(502, "AI javobi bo'sh qaytdi")
        return {"reply": answer, "assistant": "MUZAFFAR AI", "status": "success"}
    except HTTPException:
        raise
    except Exception:
        logger.exception("CHAT ERROR")
        raise HTTPException(502, "AI xizmatida xatolik yuz berdi")


def get_hf_client(provider="auto"):
    token = os.getenv("HF_TOKEN")
    if not token:
        raise HTTPException(500, "HF_TOKEN Render sozlamalarida topilmadi")
    return InferenceClient(
        provider=provider,
        api_key=token,
        timeout=600
    )


@app.post("/generate-image")
def generate_image(request: ImageRequest):
    prompt = request.prompt.strip()
    if not prompt:
        raise HTTPException(400, "Rasm tavsifi kiritilmadi")
    try:
        client = get_hf_client(os.getenv("HF_IMAGE_PROVIDER", "auto"))
        model = os.getenv("HF_IMAGE_MODEL", "black-forest-labs/FLUX.1-schnell")
        image = client.text_to_image(
            prompt=prompt,
            model=model,
            width=1024,
            height=1024
        )
        output = BytesIO()
        image.save(output, format="PNG")
        output.seek(0)
        return StreamingResponse(
            output,
            media_type="image/png",
            headers={"Content-Disposition": 'inline; filename="muzaffar_ai_image.png"'}
        )
    except HTTPException:
        raise
    except Exception:
        logger.exception("IMAGE GENERATION ERROR")
        raise HTTPException(
            502,
            "Rasm yaratilmadi. HF_TOKEN ruxsati, model va Inference Provider sozlamalarini tekshiring."
        )


@app.post("/generate-video")
def generate_video(request: VideoRequest):
    prompt = request.prompt.strip()
    if not prompt:
        raise HTTPException(400, "Video tavsifi kiritilmadi")
    try:
        provider = os.getenv("HF_VIDEO_PROVIDER", "fal-ai")
        model = os.getenv("HF_VIDEO_MODEL", "Wan-AI/Wan2.2-TI2V-5B")
        client = get_hf_client(provider)
        video_result = client.text_to_video(
            prompt=prompt,
            model=model
        )
        if not video_result:
            raise HTTPException(502, "Video xizmati bo'sh javob qaytardi")

        # Hugging Face InferenceClient odatda video natijasini bytes ko'rinishida qaytaradi.
        if isinstance(video_result, bytes):
            video_bytes = video_result
        elif hasattr(video_result, "read"):
            video_bytes = video_result.read()
        else:
            video_bytes = bytes(video_result)

        return StreamingResponse(
            BytesIO(video_bytes),
            media_type="video/mp4",
            headers={"Content-Disposition": 'attachment; filename="muzaffar_ai_video.mp4"'}
        )
    except HTTPException:
        raise
    except Exception:
        logger.exception("VIDEO GENERATION ERROR")
        raise HTTPException(
            502,
            "Video yaratilmadi. HF token ruxsati, fal-ai provayderi, model mavjudligi va hisob/billing holatini tekshiring."
        )
