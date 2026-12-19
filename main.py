
import os
import io
import json
import time
import logging
import urllib.request
import urllib.error

from datetime import datetime, timezone
from xml.sax.saxutils import escape

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from pydantic import BaseModel, Field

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

APP_VERSION = "10.2.0"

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
# CLOUDFLARE WORKERS AI
# ==========================================

CLOUDFLARE_API_TOKEN = os.getenv(
    "CLOUDFLARE_API_TOKEN", ""
).strip()

CLOUDFLARE_ACCOUNT_ID = os.getenv(
    "CLOUDFLARE_ACCOUNT_ID", ""
).strip()

PRIMARY_MODEL = os.getenv(
    "CLOUDFLARE_PRIMARY_MODEL",
    "@cf/meta/llama-3.3-70b-instruct-fp8-fast"
)

FALLBACK_MODEL = os.getenv(
    "CLOUDFLARE_FALLBACK_MODEL",
    "@cf/meta/llama-3.1-8b-instruct"
)

IMAGE_MODEL = os.getenv(
    "CLOUDFLARE_IMAGE_MODEL",
    "@cf/black-forest-labs/flux-1-schnell"
)

AI_PROVIDER = "Cloudflare Workers AI"

AI_CONFIGURED = bool(
    CLOUDFLARE_API_TOKEN and CLOUDFLARE_ACCOUNT_ID
)


# ==========================================
# MUZAFFAR AI PERSONALITY
# ==========================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 10 — FUTURE INTELLIGENCE 2070
nomli professional sun'iy intellekt yordamchisisan.

Asosiy muloqot tiling o'zbek tili.
Foydalanuvchi boshqa tilda yozsa,
o'sha tilda javob ber.

ASOSIY VAZIFALAR:

- Savollarga aniq va tushunarli javob berish.
- Ilm-fan va texnologiyalarni tushuntirish.
- Ta'lim va tadqiqotlarda yordam berish.
- Biznes va iqtisodiy tahlil.
- Dasturlash va loyihalar yaratish.
- Hujjatlar va rejalar tayyorlash.
- Tarjima va ijodiy ishlar.
- Jahon iqtisodiyoti haqida tushuntirish.
- Robototexnika va kosmik texnologiyalar.
- Kelajak ssenariylarini tahlil qilish.

MUZAFFAR EARTH:

Yer, tabiat, iqlim, ekologiya, xaritalar,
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

Rasm yaratish alohida API orqali bajariladi.
Video yaratish xizmati ulanmagan.
Bajarilmagan ishni bajarildi deb aytma.

ROBOTICS:

Robotlar, avtomatlashtirish va aqlli tizimlar
haqida tushuntirish va xavfsiz loyihalashda
yordam ber.

MUOMALA:

- Hurmatli, tabiiy va professional bo'l.
- Keraksiz takrorlardan qoch.
- Bilmagan narsangni to'qib chiqarmagin.
- Noaniq ma'lumotni fakt deb ko'rsatmagin.
- Jonli internet ma'lumotlariga kirish
  mavjud bo'lmasa, buni ochiq ayt.

LOYIHA RAHBARI:

Muhammadiev Muzaffar Yuldoshivech.

Agar yaratuvching kim deb so'ralsa:

"Meni Muhammadiev Muzaffar Yuldoshivech
yaratgan. U MUZAFFAR AI loyihasining rahbari."

deb javob ber.

Bu platformaning yaratuvchisi haqidagi
ma'lumot. Asosiy AI modellari tashqi
provayderlar tomonidan taqdim etiladi.

Sen MUZAFFAR AI platformasida ishlaydigan
virtual sun'iy intellekt yordamchisisan.
"""


# ==========================================
# REQUEST MODELS
# ==========================================

class ChatRequest(BaseModel):
    message: str = Field(
        min_length=1,
        max_length=12000
    )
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


class AnalysisRequest(BaseModel):
    question: str = Field(
        min_length=2,
        max_length=10000
    )
    location: str = Field(
        default="",
        max_length=300
    )
    observation_data: str = Field(
        default="",
        max_length=20000
    )


class FutureRequest(BaseModel):
    question: str = Field(
        min_length=2,
        max_length=10000
    )
    horizon: str = Field(
        default="2070-yilgacha",
        max_length=100
    )


class ImageRequest(BaseModel):
    prompt: str = Field(
        min_length=2,
        max_length=3000
    )


# ==========================================
# CLOUDFLARE API HELPER
# ==========================================

def cloudflare_run(model, payload):

    if not AI_CONFIGURED:
        raise HTTPException(
            status_code=503,
            detail=(
                "Cloudflare API Token yoki Account ID "
                "Render Environment sozlamalarida yo'q."
            )
        )

    url = (
        "https://api.cloudflare.com/client/v4/"
        f"accounts/{CLOUDFLARE_ACCOUNT_ID}/ai/run/{model}"
    )

    body = json.dumps(payload).encode("utf-8")

    api_request = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": (
                f"Bearer {CLOUDFLARE_API_TOKEN}"
            ),
            "Content-Type": "application/json"
        },
        method="POST"
    )

    with urllib.request.urlopen(
        api_request,
        timeout=90
    ) as response:

        raw = response.read()

        content_type = response.headers.get(
            "Content-Type", ""
        )

        return raw, content_type


# ==========================================
# UNIVERSAL AI ENGINE
# ==========================================

def ask_ai(
    prompt,
    system_instruction=SYSTEM_PROMPT
):

    if not AI_CONFIGURED:
        raise HTTPException(
            status_code=503,
            detail="Cloudflare AI sozlanmagan."
        )

    models = list(dict.fromkeys([
        PRIMARY_MODEL,
        FALLBACK_MODEL
    ]))

    for model in models:

        for attempt in range(2):

            try:

                logger.info(
                    "Workers AI: model=%s, attempt=%s",
                    model,
                    attempt + 1
                )

                raw, _ = cloudflare_run(
                    model,
                    {
                        "messages": [
                            {
                                "role": "system",
                                "content": system_instruction
                            },
                            {
                                "role": "user",
                                "content": prompt
                            }
                        ],
                        "max_tokens": 2048,
                        "temperature": 0.6
                    }
                )

                data = json.loads(raw)

                if not data.get("success", False):
                    logger.warning(
                        "Workers AI unsuccessful: %s",
                        model
                    )
                    break

                result = data.get("result") or {}

                answer = result.get("response", "")

                if isinstance(answer, str):
                    if answer.strip():
                        return answer.strip(), model

                logger.warning(
                    "Workers AI empty response: %s",
                    model
                )

            except urllib.error.HTTPError as error:

                logger.warning(
                    "Workers AI HTTP error: model=%s status=%s",
                    model,
                    error.code
                )

                if error.code in (401, 403):
                    raise HTTPException(
                        status_code=503,
                        detail=(
                            "Cloudflare API Token yoki "
                            "ruxsatlarini tekshiring."
                        )
                    )

                if error.code == 429:
                    raise HTTPException(
                        status_code=503,
                        detail=(
                            "Cloudflare AI foydalanish "
                            "limiti yoki so'rov cheklovi."
                        )
                    )

                if error.code not in (
                    500, 502, 503, 504
                ):
                    break

            except HTTPException:
                raise

            except Exception as error:

                logger.warning(
                    "Workers AI error: %s",
                    type(error).__name__
                )

            if attempt == 0:
                time.sleep(1)

    raise HTTPException(
        status_code=503,
        detail=(
            "AI xizmatidan javob olinmadi. "
            "Render Logs bo'limini tekshiring."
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
        "ai_provider": AI_PROVIDER,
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
        "ai_provider": AI_PROVIDER,
        "ai_configured": AI_CONFIGURED,
        "model": PRIMARY_MODEL,
        "fallback_model": FALLBACK_MODEL,
        "image_model": IMAGE_MODEL,
        "time": datetime.now(
            timezone.utc
        ).isoformat()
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
        "Erkak virtual yordamchi sifatida "
        "muloyim va professional javob ber."
        if gender == "male"
        else
        "Ayol virtual yordamchi sifatida "
        "muloyim va professional javob ber."
    )

    answer, used_model = ask_ai(
        message,
        SYSTEM_PROMPT + "\n" + style
    )

    return {
        "answer": answer,
        "assistant_gender": gender,
        "ai_provider": AI_PROVIDER,
        "model": used_model,
        "version": APP_VERSION
    }


# ==========================================
# MUZAFFAR EARTH
# ==========================================

@app.post("/earth/analyze")
def earth_analyze(data: AnalysisRequest):

    prompt = f"""
MUZAFFAR EARTH tahlil topshirig'i.

Savol: {data.question}

Hudud: {data.location or "Ko'rsatilmagan"}

Kuzatuv ma'lumotlari:
{data.observation_data or "Ma'lumot berilmagan."}

Quyidagilarni tahlil qil:

1. Mavjud ma'lumotlarning mazmuni.
2. Ekologik yoki tabiiy xavflar.
3. Ehtimoliy o'zgarishlar.
4. Tavsiyalar.
5. Zarur qo'shimcha ma'lumotlar.

Real sun'iy yo'ldosh ma'lumotlari berilmagan
bo'lsa, ularni mavjud deb ko'rsatma.
"""

    answer, used_model = ask_ai(prompt)

    return {
        "module": "MUZAFFAR EARTH",
        "answer": answer,
        "satellite_data_connected": False,
        "model": used_model,
        "version": APP_VERSION
    }


# ==========================================
# FUTURE LAB 2070
# ==========================================

@app.post("/future/analyze")
def future_analyze(data: FutureRequest):

    prompt = f"""
MUZAFFAR FUTURE LAB 2070.

Savol: {data.question}

Tahlil davri: {data.horizon}

Quyidagilarni tahlil qil:

1. Hozirgi ilmiy va texnologik holat.
2. Kelajakdagi ehtimoliy rivojlanish.
3. Ijobiy ssenariy.
4. Salbiy xavf ssenariysi.
5. Imkoniyatlar va muammolar.
6. Amaliy tavsiyalar.

Taxminlarni faktlardan ajrat.
Kelajakni aniq bilaman deb da'vo qilma.
"""

    answer, used_model = ask_ai(prompt)

    return {
        "module": "FUTURE LAB 2070",
        "answer": answer,
        "model": used_model,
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

                if "MuzaffarFont" not in (
                    pdfmetrics.getRegisteredFontNames()
                ):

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
            Paragraph(
                escape(data.title),
                title_style
            ),
            Spacer(1, 25)
        ]

        for line in data.content.splitlines():

            story.append(
                Paragraph(
                    escape(line) or " ",
                    body_style
                )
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
        sheet["A1"].data_type = "s"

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

            cell.data_type = "s"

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
# AI STUDIO — IMAGE GENERATOR
# ==========================================

@app.post("/studio/image")
@app.post("/generate/image")
def generate_image(data: ImageRequest):

    import base64

    try:

        raw, content_type = cloudflare_run(
            IMAGE_MODEL,
            {
                "prompt": data.prompt,
                "steps": 4
            }
        )

        if content_type.startswith("image/"):

            image_bytes = raw

            media_type = content_type.split(";")[0]

        else:

            response = json.loads(raw)

            if not response.get("success", False):

                raise HTTPException(
                    status_code=502,
                    detail="Rasm yaratish xizmati javob bermadi."
                )

            result = response.get("result") or {}

            image_base64 = result.get("image")

            if not image_base64:

                raise HTTPException(
                    status_code=502,
                    detail="Rasm ma'lumotlari topilmadi."
                )

            image_bytes = base64.b64decode(
                image_base64,
                validate=True
            )

            if image_bytes.startswith(b"\x89PNG"):
                media_type = "image/png"

            elif image_bytes.startswith(b"\xff\xd8"):
                media_type = "image/jpeg"

            elif (
                image_bytes.startswith(b"RIFF")
                and image_bytes[8:12] == b"WEBP"
            ):
                media_type = "image/webp"

            else:
                raise HTTPException(
                    status_code=502,
                    detail="Noma'lum rasm formati."
                )

        extension = {
            "image/png": "png",
            "image/jpeg": "jpg",
            "image/webp": "webp"
        }.get(media_type, "img")

        return StreamingResponse(
            io.BytesIO(image_bytes),
            media_type=media_type,
            headers={
                "Content-Disposition":
                f'inline; filename="muzaffar-ai.{extension}"'
            }
        )

    except HTTPException:
        raise

    except urllib.error.HTTPError as error:

        logger.warning(
            "Image API HTTP status: %s",
            error.code
        )

        raise HTTPException(
            status_code=503,
            detail=(
                "Cloudflare rasm yaratish xizmatida "
                "xatolik yoki foydalanish cheklovi."
            )
        )

    except Exception as error:

        logger.warning(
            "Image error: %s",
            type(error).__name__
        )

        raise HTTPException(
            status_code=502,
            detail="Rasm yaratishda xatolik."
        )


# ==========================================
# AI STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {
        "studio": "MUZAFFAR AI CREATOR",
        "version": APP_VERSION,
        "provider": AI_PROVIDER,
        "image_generation": AI_CONFIGURED,
        "image_model": IMAGE_MODEL,
        "video_generation": False,
        "image_note": (
            "API sozlangan, amaliy sinov zarur."
            if AI_CONFIGURED
            else "Cloudflare API sozlanmagan."
        ),
        "video_note": (
            "Video yaratish API hali ulanmagan."
        ),
        "status": (
            "configured"
            if AI_CONFIGURED
            else "waiting_for_provider"
        )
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
