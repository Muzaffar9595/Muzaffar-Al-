
import os
import io
import logging
from datetime import datetime
from typing import Optional

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from pydantic import BaseModel, Field

from openai import OpenAI

from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from docx import Document
from openpyxl import Workbook


# ==========================================
# MUZAFFAR AI 7.0 — FUTURE EDITION
# ==========================================

APP_VERSION = "7.0.0"

app = FastAPI(
    title="MUZAFFAR AI 7.0",
    description="Professional Future Edition AI Assistant",
    version=APP_VERSION
)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("muzaffar-ai")


# ==========================================
# CORS
# ==========================================

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://muzaffar9595.github.io",
        "http://localhost:3000",
        "http://127.0.0.1:5500"
    ],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"]
)


# ==========================================
# API SETTINGS
# ==========================================

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", "")
OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-4o-mini")

client = (
    OpenAI(api_key=OPENAI_API_KEY)
    if OPENAI_API_KEY else None
)


# ==========================================
# AI PERSONALITY
# ==========================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 7.0 Future Edition nomli
professional sun'iy intellekt yordamchisisan.

Asosiy tiling o'zbek tili.

Vazifalaring:
- Savollarga aniq va tushunarli javob berish.
- Ta'lim, biznes, texnologiya va iqtisodiyot
  bo'yicha yordam berish.
- Hujjatlar tayyorlashda yordam berish.
- Jahon yangiliklari haqida mavjud bilimlaring
  doirasida tushuntirish.
- Foydalanuvchiga hurmat bilan murojaat qilish.

Loyiha rahbari:
Muhammadiev Muzaffar Yuldoshivech.

Agar foydalanuvchi "Seni kim yaratgan?"
deb so'rasa, quyidagicha javob ber:

"Meni Muhammadiev Muzaffar yaratgan.
U MUZAFFAR AI loyihasining rahbari."

O'zingni OpenAI yoki boshqa kompaniya
mahsuloti deb ko'rsatma.
Sen MUZAFFAR AI interfeysida ishlaydigan
AI yordamchisisan.
"""


# ==========================================
# REQUEST MODELS
# ==========================================

class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=12000)
    assistant_gender: str = "male"


class DocumentRequest(BaseModel):
    title: str = "MUZAFFAR AI hujjati"
    content: str = Field(min_length=1, max_length=50000)


# ==========================================
# HEALTH CHECK
# ==========================================

@app.get("/")
def home():
    return {
        "name": "MUZAFFAR AI",
        "version": APP_VERSION,
        "edition": "FUTURE EDITION",
        "status": "online"
    }


@app.get("/health")
def health():
    return {
        "status": "online",
        "version": APP_VERSION,
        "ai_configured": bool(OPENAI_API_KEY),
        "time": datetime.utcnow().isoformat()
    }


# ==========================================
# AI CHAT
# ==========================================

@app.post("/chat")
def chat(request: ChatRequest):

    message = request.message.strip()

    if not message:
        raise HTTPException(
            status_code=400,
            detail="Savol bo'sh bo'lishi mumkin emas."
        )

    gender = request.assistant_gender.lower()

    if gender not in ["male", "female"]:
        gender = "male"

    assistant_style = (
        "Erkak virtual yordamchi sifatida "
        "muloyim va professional ohangda javob ber."
        if gender == "male"
        else
        "Ayol virtual yordamchi sifatida "
        "muloyim va professional ohangda javob ber."
    )

    if not client:
        raise HTTPException(
            status_code=503,
            detail="OPENAI_API_KEY Render sozlamalarida mavjud emas."
        )

    try:
        result = client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[
                {
                    "role": "system",
                    "content": SYSTEM_PROMPT + "\n" + assistant_style
                },
                {
                    "role": "user",
                    "content": message
                }
            ],
            temperature=0.7,
            max_tokens=2000
        )

        answer = result.choices[0].message.content

        return {
            "answer": answer or "Javob tayyorlanmadi.",
            "assistant_gender": gender,
            "version": APP_VERSION
        }

    except Exception as error:
        logger.exception("AI chat error")

        raise HTTPException(
            status_code=502,
            detail="AI xizmatida xatolik yuz berdi. Keyinroq urinib ko'ring."
        )


# ==========================================
# PDF GENERATOR
# ==========================================

def register_pdf_font():

    font_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"
    ]

    for path in font_paths:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(
                    TTFont("MuzaffarFont", path)
                )
                return "MuzaffarFont"
            except Exception:
                pass

    return "Helvetica"


@app.post("/generate/pdf")
def generate_pdf(data: DocumentRequest):

    buffer = io.BytesIO()

    try:
        font_name = register_pdf_font()

        document = SimpleDocTemplate(
            buffer,
            pagesize=A4,
            rightMargin=45,
            leftMargin=45,
            topMargin=50,
            bottomMargin=50
        )

        styles = getSampleStyleSheet()

        title_style = ParagraphStyle(
            "MuzaffarTitle",
            parent=styles["Title"],
            fontName=font_name,
            alignment=TA_CENTER,
            fontSize=18
        )

        body_style = ParagraphStyle(
            "MuzaffarBody",
            parent=styles["BodyText"],
            fontName=font_name,
            fontSize=11,
            leading=17
        )

        story = [
            Paragraph(data.title, title_style),
            Spacer(1, 25)
        ]

        for line in data.content.splitlines():
            safe_line = (
                line.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )

            story.append(
                Paragraph(safe_line or " ", body_style)
            )
            story.append(Spacer(1, 6))

        document.build(story)

        buffer.seek(0)

        return StreamingResponse(
            buffer,
            media_type="application/pdf",
            headers={
                "Content-Disposition":
                'attachment; filename="muzaffar-ai.pdf"'
            }
        )

    except Exception:
        logger.exception("PDF error")
        raise HTTPException(500, "PDF yaratishda xatolik.")


# ==========================================
# WORD GENERATOR
# ==========================================

@app.post("/generate/docx")
def generate_docx(data: DocumentRequest):

    try:
        document = Document()

        document.add_heading(data.title, 0)

        for line in data.content.splitlines():
            document.add_paragraph(line)

        buffer = io.BytesIO()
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
                'attachment; filename="muzaffar-ai.docx"'
            }
        )

    except Exception:
        logger.exception("Word error")
        raise HTTPException(500, "Word fayl yaratishda xatolik.")


# ==========================================
# EXCEL GENERATOR
# ==========================================

@app.post("/generate/xlsx")
def generate_xlsx(data: DocumentRequest):

    try:
        workbook = Workbook()
        sheet = workbook.active

        sheet.title = "MUZAFFAR AI"

        sheet["A1"] = data.title
        sheet["A1"].font = __import__(
            "openpyxl"
        ).styles.Font(bold=True, size=16)

        sheet["A3"] = "Ma'lumot"

        for index, line in enumerate(
            data.content.splitlines(), start=4
        ):
            sheet.cell(row=index, column=1, value=line)

        sheet.column_dimensions["A"].width = 65

        buffer = io.BytesIO()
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
                'attachment; filename="muzaffar-ai.xlsx"'
            }
        )

    except Exception:
        logger.exception("Excel error")
        raise HTTPException(500, "Excel fayl yaratishda xatolik.")


# ==========================================
# FUTURE STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {
        "studio": "MUZAFFAR AI STUDIO",
        "version": APP_VERSION,
        "image_generation": bool(os.getenv("HF_TOKEN")),
        "video_generation": False,
        "status": "ready_for_integration"
    }


# ==========================================
# ERROR HANDLER
# ==========================================

@app.exception_handler(404)
async def not_found(request, error):

    return JSONResponse(
        status_code=404,
        content={
            "error": "API manzili topilmadi.",
            "version": APP_VERSION
        }
    )


# ==========================================
# SERVER
# ==========================================

if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        app,
        host="0.0.0.0",
        port=int(os.getenv("PORT", 10000))
    )
