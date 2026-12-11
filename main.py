
import os
import io
import logging
from datetime import datetime, timezone

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from pydantic import BaseModel, Field

from google import genai
from google.genai import types

from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font


# ==========================================
# MUZAFFAR AI 7.0 — FUTURE EDITION
# GEMINI EDITION
# ==========================================

APP_VERSION = "7.0.1"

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
# GEMINI API SETTINGS
# ==========================================

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

GEMINI_MODEL = os.getenv(
    "GEMINI_MODEL",
    "gemini-3.5-flash-lite"
)

gemini_client = (
    genai.Client(api_key=GEMINI_API_KEY)
    if GEMINI_API_KEY else None
)


# ==========================================
# AI PERSONALITY
# ==========================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 7.0 Future Edition nomli
professional sun'iy intellekt yordamchisisan.

Asosiy tiling o'zbek tili.

VAZIFALARING:

- Savollarga aniq va tushunarli javob berish.
- Ta'lim va ilm-fan bo'yicha yordam berish.
- Biznes va tadbirkorlik bo'yicha maslahat berish.
- Texnologiyalar haqida tushuntirish.
- Jahon iqtisodiyoti haqida ma'lumot berish.
- Hujjatlar tayyorlash.
- Matnlarni tarjima qilish.
- Dasturlashda yordam berish.
- Foydalanuvchining muammolarini tahlil qilish.
- Ijodiy g'oyalar ishlab chiqish.
- Rejalar va loyihalar tuzish.

MUOMALA:

- O'zbek tilida tabiiy va ravon gapir.
- Hurmat bilan murojaat qil.
- Javoblarni tartibli va tushunarli yoz.
- Keraksiz takrorlardan qoch.
- Bilmagan narsangni to'qib chiqarmagin.
- Eskirgan ma'lumotni yangi deb ko'rsatmagin.

LOYIHA RAHBARI:

Muhammadiev Muzaffar Yuldoshivech.

Agar foydalanuvchi "Seni kim yaratgan?"
deb so'rasa, quyidagicha javob ber:

"Meni Muhammadiev Muzaffar yaratgan.
U MUZAFFAR AI loyihasining rahbari."

O'zingni OpenAI yoki boshqa kompaniya
mahsuloti deb ko'rsatma.

Sen MUZAFFAR AI platformasida ishlaydigan
virtual sun'iy intellekt yordamchisisan.
"""


# ==========================================
# REQUEST MODELS
# ==========================================

class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=12000)
    assistant_gender: str = "male"


class DocumentRequest(BaseModel):
    title: str = Field(
        default="MUZAFFAR AI hujjati",
        max_length=200
    )
    content: str = Field(
        min_length=1,
        max_length=50000
    )


# ==========================================
# HOME
# ==========================================

@app.get("/")
def home():

    return {
        "name": "MUZAFFAR AI",
        "version": APP_VERSION,
        "edition": "FUTURE EDITION",
        "ai_provider": "Google Gemini",
        "status": "online"
    }


# ==========================================
# HEALTH CHECK
# ==========================================

@app.get("/health")
def health():

    return {
        "status": "online",
        "version": APP_VERSION,
        "ai_provider": "Google Gemini",
        "ai_configured": bool(GEMINI_API_KEY),
        "model": GEMINI_MODEL,
        "time": datetime.now(timezone.utc).isoformat()
    }


# ==========================================
# AI CHAT — GOOGLE GEMINI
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

    if gender == "male":

        assistant_style = """
        Sen erkak virtual yordamchisan.
        Tabiiy, muloyim va professional
        ohangda javob ber.
        """

    else:

        assistant_style = """
        Sen ayol virtual yordamchisan.
        Tabiiy, muloyim va professional
        ohangda javob ber.
        """

    if not gemini_client:

        raise HTTPException(
            status_code=503,
            detail=(
                "GEMINI_API_KEY Render Environment "
                "sozlamalarida topilmadi."
            )
        )

    try:

        response = gemini_client.models.generate_content(

            model=GEMINI_MODEL,

            contents=message,

            config=types.GenerateContentConfig(

                system_instruction=(
                    SYSTEM_PROMPT + "\n" + assistant_style
                ),

                temperature=0.7,

                max_output_tokens=2000
            )
        )

        answer = response.text

        if not answer:

            raise ValueError(
                "Gemini bo'sh javob qaytardi."
            )

        return {
            "answer": answer,
            "assistant_gender": gender,
            "ai_provider": "Google Gemini",
            "version": APP_VERSION
        }

    except HTTPException:
        raise

    except Exception as error:

        logger.exception(
            "Gemini AI chat error: %s",
            str(error)
        )

        raise HTTPException(
            status_code=502,
            detail=(
                "Gemini AI xizmatida xatolik yuz berdi. "
                "API kaliti, model va foydalanish limitlarini "
                "tekshiring."
            )
        )


# ==========================================
# PDF FONT
# ==========================================

def register_pdf_font():

    font_paths = [

        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",

        "/usr/share/fonts/truetype/liberation2/"
        "LiberationSans-Regular.ttf"

    ]

    for path in font_paths:

        if os.path.exists(path):

            try:

                if "MuzaffarFont" not in pdfmetrics.getRegisteredFontNames():

                    pdfmetrics.registerFont(
                        TTFont("MuzaffarFont", path)
                    )

                return "MuzaffarFont"

            except Exception:

                logger.exception("PDF font registration error")

    return "Helvetica"


# ==========================================
# PDF GENERATOR
# ==========================================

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

        def safe_text(text):

            return (
                text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )

        story = [

            Paragraph(
                safe_text(data.title),
                title_style
            ),

            Spacer(1, 25)

        ]

        for line in data.content.splitlines():

            story.append(
                Paragraph(
                    safe_text(line) or " ",
                    body_style
                )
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

        logger.exception("PDF generation error")

        raise HTTPException(
            status_code=500,
            detail="PDF yaratishda xatolik."
        )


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

        logger.exception("Word generation error")

        raise HTTPException(
            status_code=500,
            detail="Word fayl yaratishda xatolik."
        )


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

        sheet["A1"].font = Font(
            bold=True,
            size=16
        )

        sheet["A3"] = "Ma'lumot"

        sheet["A3"].font = Font(
            bold=True
        )

        for index, line in enumerate(
            data.content.splitlines(),
            start=4
        ):

            sheet.cell(
                row=index,
                column=1,
                value=line
            )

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

        logger.exception("Excel generation error")

        raise HTTPException(
            status_code=500,
            detail="Excel fayl yaratishda xatolik."
        )


# ==========================================
# MUZAFFAR AI STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {

        "studio": "MUZAFFAR AI STUDIO",

        "version": APP_VERSION,

        "image_generation": bool(
            os.getenv("HF_TOKEN")
        ),

        "video_generation": False,

        "ai_provider": "Google Gemini",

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
