
import os
import io
import time
import logging
from datetime import datetime, timezone
from xml.sax.saxutils import escape

from fastapi import FastAPI, HTTPException, Request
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
from openpyxl.styles import Font, PatternFill, Alignment


# ==========================================
# MUZAFFAR AI 10 — FUTURE INTELLIGENCE 2070
# ==========================================

APP_VERSION = "10.1.0"

app = FastAPI(
    title="MUZAFFAR AI 10",
    description="Future Intelligence 2070",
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
# GOOGLE GEMINI
# ==========================================

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

GEMINI_PRIMARY_MODEL = os.getenv(
    "GEMINI_PRIMARY_MODEL",
    "gemini-3.5-flash-lite"
)

GEMINI_FALLBACK_MODEL = os.getenv(
    "GEMINI_FALLBACK_MODEL",
    "gemini-3.8-flash"
)

gemini_client = (
    genai.Client(api_key=GEMINI_API_KEY)
    if GEMINI_API_KEY else None
)


# ==========================================
# MUZAFFAR AI PERSONALITY
# ==========================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 10 — FUTURE INTELLIGENCE 2070
nomli professional sun'iy intellekt yordamchisisan.

Asosiy muloqot tiling o'zbek tili.
Foydalanuvchi boshqa tilda yozsa, o'sha tilda javob ber.

ASOSIY VAZIFALAR:
- Savollarga aniq va tushunarli javob berish.
- Ilm-fan va texnologiyalarni tushuntirish.
- Ta'lim va tadqiqotlarda yordam berish.
- Biznes va iqtisodiy tahlil.
- Dasturlash va loyihalar yaratish.
- Hujjatlar va rejalar tayyorlash.
- Tarjima va ijodiy ishlar.
- Kelajak ssenariylarini tahlil qilish.

MUZAFFAR EARTH:
Yer, tabiat, iqlim, xaritalar, ekologiya,
sun'iy yo'ldosh kuzatuvlari va tabiiy xavflar
haqida tahlil ber.

Real sun'iy yo'ldosh ma'lumotlari berilmagan
bo'lsa, ularni ko'rdim deb aytma.

FUTURE LAB 2070:
Ilm-fan, yangi texnologiyalar, robototexnika,
energetika, kosmos va kelajak ssenariylarini
ilmiy asosda tahlil qil.

Kelajak bashoratlarini kafolatlangan fakt
sifatida ko'rsatma.

AI CREATOR:
Rasm, video, animatsiya va film g'oyalarini
ishlab chiqishda yordam ber.

Tashqi yaratish xizmati ulanmagan bo'lsa,
rasm yoki video yaratdim deb aytma.

ROBOTICS:
Robotlar, avtomatlashtirish va aqlli tizimlar
haqida tushuntirish va loyihalashda yordam ber.

MUOMALA:
- Hurmatli, tabiiy va professional bo'l.
- Keraksiz takrorlardan qoch.
- Bilmagan narsangni to'qib chiqarmagin.
- Noaniq ma'lumotni fakt deb ko'rsatmagin.

LOYIHA RAHBARI:
Muhammadiev Muzaffar Yuldoshivech.

Agar yaratuvching kim deb so'ralsa:
"Meni Muhammadiev Muzaffar Yuldoshivech
yaratgan. U MUZAFFAR AI loyihasining rahbari."
deb javob ber.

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
    content: str = Field(min_length=1, max_length=50000)


class AnalysisRequest(BaseModel):
    question: str = Field(min_length=2, max_length=10000)
    location: str = Field(default="", max_length=300)
    observation_data: str = Field(default="", max_length=20000)


class FutureRequest(BaseModel):
    question: str = Field(min_length=2, max_length=10000)
    horizon: str = Field(default="2070-yilgacha", max_length=100)


# ==========================================
# GEMINI HELPER
# PRIMARY + FALLBACK + RETRY
# ==========================================

def ask_gemini(
    prompt: str,
    system_instruction: str = SYSTEM_PROMPT
):

    if not gemini_client:
        raise HTTPException(
            status_code=503,
            detail="GEMINI_API_KEY Render Environment sozlamalarida yo'q."
        )

    models = [
        GEMINI_PRIMARY_MODEL,
        GEMINI_FALLBACK_MODEL
    ]

    temporary_errors = [429, 500, 502, 503, 504]

    for model in models:

        for attempt in range(2):

            try:
                logger.info(
                    "Gemini so'rovi: model=%s, urinish=%s",
                    model,
                    attempt + 1
                )

                response = gemini_client.models.generate_content(
                    model=model,
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=system_instruction,
                        max_output_tokens=3000
                    )
                )

                answer = response.text

                if answer and answer.strip():
                    logger.info(
                        "Gemini muvaffaqiyatli javob berdi: %s",
                        model
                    )
                    return answer.strip()

                logger.warning(
                    "Gemini bo'sh javob qaytardi: %s",
                    model
                )

            except Exception as error:

                status = (
                    getattr(error, "code", None)
                    or getattr(error, "status_code", None)
                )

                logger.exception(
                    "Gemini xatosi: model=%s, status=%s",
                    model,
                    status
                )

                if status not in temporary_errors:
                    break

                if attempt == 0:
                    time.sleep(1.5)

    logger.error("Barcha Gemini modellari javob bermadi.")

    raise HTTPException(
        status_code=503,
        detail=(
            "AI xizmatlari vaqtincha band. "
            "Iltimos, 20-30 soniyadan keyin qayta urinib ko'ring."
        )
    )


# ==========================================
# HOME
# ==========================================

@app.get("/")
def home():

    return {
        "name": "MUZAFFAR AI 10",
        "version": APP_VERSION,
        "edition": "FUTURE INTELLIGENCE 2070",
        "ai_provider": "Google Gemini",
        "status": "online"
    }


# ==========================================
# HEALTH
# ==========================================

@app.get("/health")
def health():

    return {
        "status": "online",
        "version": APP_VERSION,
        "ai_provider": "Google Gemini",
        "ai_configured": bool(GEMINI_API_KEY),
        "model": GEMINI_PRIMARY_MODEL,
        "fallback_model": GEMINI_FALLBACK_MODEL,
        "time": datetime.now(timezone.utc).isoformat()
    }


# ==========================================
# UNIVERSAL AI CHAT
# ==========================================

@app.post("/chat")
def chat(request: ChatRequest):

    message = request.message.strip()

    if not message:
        raise HTTPException(
            status_code=400,
            detail="Xabar bo'sh bo'lmasligi kerak."
        )

    gender = request.assistant_gender.lower()

    if gender not in ["male", "female"]:
        gender = "male"

    style = (
        "Erkak virtual yordamchi sifatida muloyim "
        "va professional javob ber."
        if gender == "male"
        else
        "Ayol virtual yordamchi sifatida muloyim "
        "va professional javob ber."
    )

    answer = ask_gemini(
        prompt=message,
        system_instruction=SYSTEM_PROMPT + "\n" + style
    )

    return {
        "answer": answer,
        "assistant_gender": gender,
        "ai_provider": "Google Gemini",
        "model": GEMINI_PRIMARY_MODEL,
        "version": APP_VERSION
    }


# ==========================================
# MUZAFFAR EARTH — ANALYSIS
# ==========================================

@app.post("/earth/analyze")
def earth_analyze(data: AnalysisRequest):

    prompt = f"""
MUZAFFAR EARTH tahlil topshirig'i.

Savol: {data.question}

Hudud: {data.location or "Ko'rsatilmagan"}

Foydalanuvchi taqdim etgan kuzatuv ma'lumotlari:
{data.observation_data or "Hozircha ma'lumot berilmagan."}

Quyidagilarni tahlil qil:
1. Mavjud ma'lumotlarning mazmuni.
2. Ekologik yoki tabiiy xavflar.
3. Ehtimoliy o'zgarishlar.
4. Tavsiyalar.
5. Qaysi qo'shimcha ma'lumotlar zarurligi.

Real sun'iy yo'ldosh ma'lumotlari berilmagan
bo'lsa, ularni mavjud deb ko'rsatma.
"""

    answer = ask_gemini(prompt)

    return {
        "module": "MUZAFFAR EARTH",
        "answer": answer,
        "satellite_data_connected": False,
        "version": APP_VERSION
    }


# ==========================================
# FUTURE LAB 2070
# ==========================================

@app.post("/future/analyze")
def future_analyze(data: FutureRequest):

    prompt = f"""
MUZAFFAR FUTURE LAB 2070 ilmiy tahlil topshirig'i.

Savol: {data.question}

Tahlil davri: {data.horizon}

Quyidagi yo'nalishlarda javob ber:
1. Hozirgi ilmiy va texnologik holat.
2. Kelajakdagi ehtimoliy rivojlanish.
3. Ijobiy ssenariy.
4. Salbiy xavf ssenariysi.
5. Imkoniyatlar va muammolar.
6. Amaliy tavsiyalar.

Taxminlarni faktlardan ajrat.
Kelajakni aniq bilaman deb da'vo qilma.
"""

    answer = ask_gemini(prompt)

    return {
        "module": "FUTURE LAB 2070",
        "answer": answer,
        "version": APP_VERSION
    }


# ==========================================
# PDF FONT
# ==========================================

def register_pdf_font():

    font_paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"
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
                logger.exception("Font registration error")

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
            fontSize=18,
            leading=24
        )

        body_style = ParagraphStyle(
            "MuzaffarBody",
            parent=styles["BodyText"],
            fontName=font_name,
            fontSize=10.5,
            leading=16
        )

        story = [
            Paragraph(escape(data.title), title_style),
            Spacer(1, 25)
        ]

        for line in data.content.splitlines():

            story.append(
                Paragraph(escape(line) or " ", body_style)
            )

            story.append(Spacer(1, 5))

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

        logger.exception("Word error")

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
            size=16,
            color="FFFFFF"
        )

        sheet["A1"].fill = PatternFill(
            "solid",
            fgColor="123B70"
        )

        sheet["A3"] = "Ma'lumot"
        sheet["A3"].font = Font(bold=True)

        for index, line in enumerate(
            data.content.splitlines(),
            start=4
        ):

            cell = sheet.cell(
                row=index,
                column=1,
                value=line
            )

            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

        sheet.column_dimensions["A"].width = 75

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

        raise HTTPException(
            status_code=500,
            detail="Excel fayl yaratishda xatolik."
        )


# ==========================================
# AI STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {
        "studio": "MUZAFFAR AI CREATOR",
        "version": APP_VERSION,
        "image_generation": False,
        "video_generation": False,
        "image_note": "Rasm yaratish API hali ulanmagan.",
        "video_note": "Video yaratish API hali ulanmagan.",
        "status": "waiting_for_provider"
    }


# ==========================================
# ERROR HANDLER
# ==========================================

@app.exception_handler(404)
async def not_found(request: Request, error):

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
