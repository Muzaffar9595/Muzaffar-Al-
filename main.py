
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
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from docx import Document
import os

app = FastAPI(
    title="MUZAFFAR AI",
    description="Shaxsiy sun'iy intellekt yordamchisi",
    version="3.0.0"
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
        "chat": "/chat",
        "pdf": "/pdf",
        "convert": "/convert-to-pdf",
        "model": "openai/gpt-oss-120b"
    }


class ChatRequest(BaseModel):
    message: str


class PDFRequest(BaseModel):
    title: str = "MUZAFFAR AI hujjati"
    content: str


def create_pdf(title, content):
    buffer = BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=20 * mm,
        bottomMargin=20 * mm
    )

    styles = getSampleStyleSheet()

    font_name = "Helvetica"
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"

    if os.path.exists(font_path):
        if "DejaVu" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("DejaVu", font_path))
        font_name = "DejaVu"

    title_style = ParagraphStyle(
        "CustomTitle",
        parent=styles["Title"],
        fontName=font_name,
        fontSize=18,
        leading=24,
        spaceAfter=18
    )

    body_style = ParagraphStyle(
        "CustomBody",
        parent=styles["BodyText"],
        fontName=font_name,
        fontSize=10,
        leading=16,
        spaceAfter=7
    )

    story = [
        Paragraph(escape(title), title_style),
        Spacer(1, 8)
    ]

    for line in content.splitlines():
        if line.strip():
            story.append(
                Paragraph(escape(line), body_style)
            )
        else:
            story.append(Spacer(1, 8))

    doc.build(story)
    buffer.seek(0)

    return buffer


@app.post("/pdf")
def generate_pdf(request: PDFRequest):
    if not request.content.strip():
        raise HTTPException(
            status_code=400,
            detail="PDF uchun matn kiritilmadi"
        )

    try:
        pdf_file = create_pdf(
            request.title,
            request.content
        )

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
        raise HTTPException(
            status_code=500,
            detail="PDF yaratishda xatolik yuz berdi"
        )


@app.post("/convert-to-pdf")
async def convert_to_pdf(
    file: UploadFile = File(...)
):
    filename = (file.filename or "").lower()

    try:
        if filename.endswith(".txt"):
            raw = await file.read()
            content = raw.decode("utf-8-sig")

        elif filename.endswith(".docx"):
            document = Document(file.file)
            content = "\n".join(
                paragraph.text
                for paragraph in document.paragraphs
            )

        else:
            raise HTTPException(
                status_code=400,
                detail="Faqat DOCX va TXT fayllar qabul qilinadi"
            )

        if not content.strip():
            raise HTTPException(
                status_code=400,
                detail="Hujjat ichida matn topilmadi"
            )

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
            status_code=500,
            detail="Hujjatni PDFga aylantirishda xatolik yuz berdi"
        )


@app.post("/chat")
def chat(request: ChatRequest):

    api_key = os.getenv("GROQ_API_KEY")

    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="GROQ_API_KEY Render sozlamalarida topilmadi"
        )

    message = request.message.strip()

    if not message:
        raise HTTPException(
            status_code=400,
            detail="Savol bo'sh bo'lmasligi kerak"
        )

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
                        "Sen MUZAFFAR AI nomli shaxsiy "
                        "sun'iy intellekt yordamchisisan. "
                        "Doimo o'zbek tilida javob ber. "
                        "Savollarga aniq, tushunarli va "
                        "foydali javob ber. "
                        "Dasturlash, biznes, ta'lim, "
                        "texnologiya va kundalik hayotda yordam ber."
                    )
                },
                {
                    "role": "user",
                    "content": message
                }
            ]
        )

        answer = response.choices[0].message.content

        if not answer:
            raise HTTPException(
                status_code=502,
                detail="AI javobi bo'sh qaytdi"
            )

        return {
            "reply": answer,
            "assistant": "MUZAFFAR AI",
            "status": "success"
        }

    except HTTPException:
        raise

    except Exception as e:
        print("MUZAFFAR AI ERROR:", str(e))

        raise HTTPException(
            status_code=502,
            detail="AI xizmatida xatolik: " + str(e)
        )
