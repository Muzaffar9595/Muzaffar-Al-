
import os
import io
import json
import time
import base64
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
# MUZAFFAR AI 10.4 — FUTURE CINEMA EDITION
# ==========================================

APP_VERSION = "10.4.0"

app = FastAPI(
    title="MUZAFFAR AI 10.4",
    description="Future Intelligence 2070 — Cinema Edition",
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

VIDEO_CONFIGURED = False


# ==========================================
# SYSTEM PROMPT
# ==========================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 10.4 — FUTURE INTELLIGENCE 2070
nomli professional sun'iy intellekt yordamchisisan.

Asosiy tiling o'zbek tili. Foydalanuvchi boshqa
tilda yozsa, o'sha tilda javob ber.

VAZIFALAR:
- Ta'lim, ilm-fan va texnologiya.
- Biznes va jahon iqtisodiyoti.
- Dasturlash va IT.
- Hujjatlar va tarjima.
- Robototexnika va kosmos.
- Migratsiya, qurilish va qishloq xo'jaligi.
- Sport va kelajak texnologiyalari.

MUZAFFAR EARTH:
Yer, iqlim, ekologiya va tabiiy xavflarni
berilgan ma'lumotlar asosida tahlil qil.
Real kuzatuv ma'lumotlari bo'lmasa, ularni
ko'rdim deb aytma.

FUTURE LAB 2070:
Kelajak ssenariylarini ilmiy asosda tahlil qil.
Taxminlarni kafolatlangan fakt deb ko'rsatma.

AI CREATOR:
Rasm yaratish FLUX API orqali bajariladi.
Video API ulanmagan bo'lsa, video yaratdim deb aytma.

MUOMALA:
Hurmatli, tabiiy va professional bo'l.
Bilmagan narsangni to'qib chiqarmagin.
Jonli internet ma'lumotlari mavjud bo'lmasa,
buni ochiq ayt.

LOYIHA RAHBARI:
Muhammadiev Muzaffar Yuldoshivech.

Yaratuvching kim deb so'ralsa:
"Meni Muhammadiev Muzaffar Yuldoshivech yaratgan.
U MUZAFFAR AI loyihasining rahbari."
deb javob ber.

MUZAFFAR AI tashqi AI provayderlaridan
foydalanadigan virtual yordamchi platformasidir.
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


class ImageRequest(BaseModel):
    prompt: str = Field(min_length=2, max_length=3000)


class VideoRequest(BaseModel):
    prompt: str = Field(min_length=2, max_length=3000)


# ==========================================
# CLOUDFLARE REQUEST
# ==========================================

def cloudflare_run(model, payload):

    if not AI_CONFIGURED:
        raise HTTPException(
            status_code=503,
            detail="Cloudflare API sozlanmagan."
        )

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        f"{CLOUDFLARE_ACCOUNT_ID}/ai/run/{model}"
    )

    body = json.dumps(payload).encode("utf-8")

    request = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": f"Bearer {CLOUDFLARE_API_TOKEN}",
            "Content-Type": "application/json"
        },
        method="POST"
    )

    with urllib.request.urlopen(request, timeout=90) as response:
        return (
            response.read(),
            response.headers.get("Content-Type", "")
        )


# ==========================================
# AI ENGINE
# ==========================================

def ask_ai(prompt, system_instruction=SYSTEM_PROMPT):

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

                if data.get("success"):
                    answer = (
                        (data.get("result") or {}).get("response", "")
                    )

                    if isinstance(answer, str) and answer.strip():
                        return answer.strip(), model

            except urllib.error.HTTPError as error:
                logger.warning(
                    "AI HTTP error: %s, model=%s",
                    error.code,
                    model
                )

                if error.code in (401, 403):
                    raise HTTPException(
                        status_code=503,
                        detail="Cloudflare token ruxsatlarini tekshiring."
                    )

                if error.code == 429:
                    raise HTTPException(
                        status_code=503,
                        detail="Cloudflare so'rov limiti tugagan."
                    )

                if error.code not in (500, 502, 503, 504):
                    break

            except HTTPException:
                raise

            except Exception as error:
                logger.warning("AI error: %s", type(error).__name__)

            if attempt == 0:
                time.sleep(1)

    raise HTTPException(
        status_code=503,
        detail="AI xizmatidan javob olinmadi."
    )


# ==========================================
# HOME AND HEALTH
# ==========================================

@app.get("/")
def home():
    return {
        "name": "MUZAFFAR AI",
        "version": APP_VERSION,
        "edition": "FUTURE CINEMA EDITION",
        "status": "online",
        "ai_provider": AI_PROVIDER
    }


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
        "video_generation": VIDEO_CONFIGURED,
        "time": datetime.now(timezone.utc).isoformat()
    }


# ==========================================
# CHAT
# ==========================================

@app.post("/chat")
def chat(request: ChatRequest):

    message = request.message.strip()

    if not message:
        raise HTTPException(400, "Xabar bo'sh.")

    gender = request.assistant_gender.lower()

    if gender not in ("male", "female"):
        gender = "male"

    style = (
        "Erkak virtual yordamchi sifatida javob ber."
        if gender == "male"
        else "Ayol virtual yordamchi sifatida javob ber."
    )

    answer, model = ask_ai(
        message,
        SYSTEM_PROMPT + "\n" + style
    )

    return {
        "answer": answer,
        "assistant_gender": gender,
        "ai_provider": AI_PROVIDER,
        "model": model,
        "version": APP_VERSION
    }


# ==========================================
# MUZAFFAR EARTH
# ==========================================

@app.post("/earth/analyze")
def earth_analyze(data: AnalysisRequest):

    prompt = f"""
MUZAFFAR EARTH TAHLILI

Savol: {data.question}
Hudud: {data.location or "Ko'rsatilmagan"}
Kuzatuv: {data.observation_data or "Ma'lumot berilmagan"}

Tahlil qil:
1. Mavjud ma'lumotlar.
2. Ekologik va tabiiy xavflar.
3. Ehtimoliy o'zgarishlar.
4. Tavsiyalar.
5. Qo'shimcha kerakli ma'lumotlar.

Real sun'iy yo'ldosh ma'lumoti berilmagan bo'lsa,
uni mavjud deb ko'rsatma.
"""

    answer, model = ask_ai(prompt)

    return {
        "module": "MUZAFFAR EARTH",
        "answer": answer,
        "satellite_data_connected": False,
        "model": model,
        "version": APP_VERSION
    }


# ==========================================
# FUTURE LAB
# ==========================================

@app.post("/future/analyze")
def future_analyze(data: FutureRequest):

    prompt = f"""
MUZAFFAR FUTURE LAB 2070

Savol: {data.question}
Davr: {data.horizon}

Tahlil:
1. Hozirgi ilmiy holat.
2. Ehtimoliy rivojlanish.
3. Ijobiy ssenariy.
4. Salbiy xavflar.
5. Imkoniyatlar.
6. Amaliy tavsiyalar.

Taxminlarni faktlardan ajrat.
"""

    answer, model = ask_ai(prompt)

    return {
        "module": "FUTURE LAB 2070",
        "answer": answer,
        "model": model,
        "version": APP_VERSION
    }


# ==========================================
# PDF FONT
# ==========================================

def register_pdf_font():

    paths = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"
    ]

    for path in paths:
        if os.path.exists(path):
            try:
                if "MuzaffarFont" not in pdfmetrics.getRegisteredFontNames():
                    pdfmetrics.registerFont(
                        TTFont("MuzaffarFont", path)
                    )
                return "MuzaffarFont"
            except Exception:
                logger.exception("Font error")

    return "Helvetica"


# ==========================================
# PDF
# ==========================================

@app.post("/generate/pdf")
def generate_pdf(data: DocumentRequest):

    buffer = io.BytesIO()

    try:
        font = register_pdf_font()
        styles = getSampleStyleSheet()

        document = SimpleDocTemplate(
            buffer,
            pagesize=A4,
            rightMargin=45,
            leftMargin=45,
            topMargin=50,
            bottomMargin=50
        )

        title_style = ParagraphStyle(
            "MuzaffarTitle",
            parent=styles["Title"],
            fontName=font,
            alignment=TA_CENTER,
            fontSize=18,
            leading=24
        )

        body_style = ParagraphStyle(
            "MuzaffarBody",
            parent=styles["BodyText"],
            fontName=font,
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
        raise HTTPException(500, "PDF yaratishda xatolik.")


# ==========================================
# WORD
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
# EXCEL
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
            cell = sheet.cell(index, 1, line)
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
        raise HTTPException(500, "Excel yaratishda xatolik.")


# ==========================================
# AI STUDIO — IMAGE GENERATOR
# ==========================================

@app.post("/studio/image")
@app.post("/generate/image")
def generate_image(data: ImageRequest):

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

            if not response.get("success"):
                raise HTTPException(
                    502,
                    "Rasm yaratish xizmati javob bermadi."
                )

            image_base64 = (
                (response.get("result") or {}).get("image")
            )

            if not image_base64:
                raise HTTPException(
                    502,
                    "Rasm ma'lumotlari topilmadi."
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
                    502,
                    "Noma'lum rasm formati."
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
        logger.warning("Image HTTP error: %s", error.code)
        raise HTTPException(
            503,
            "Cloudflare rasm xizmatida xatolik yoki limit."
        )

    except Exception as error:
        logger.warning("Image error: %s", type(error).__name__)
        raise HTTPException(502, "Rasm yaratishda xatolik.")


# ==========================================
# CINEMA — VIDEO STATUS
# ==========================================

@app.post("/studio/video")
def generate_video(data: VideoRequest):

    raise HTTPException(
        status_code=503,
        detail=(
            "Bepul video yaratish provayderi hali ulanmagan. "
            "Hozircha bu xizmat faollashtirilmagan."
        )
    )


# ==========================================
# STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {
        "studio": "MUZAFFAR AI FUTURE CINEMA",
        "version": APP_VERSION,
        "provider": AI_PROVIDER,
        "image_generation": AI_CONFIGURED,
        "image_model": IMAGE_MODEL,
        "video_generation": VIDEO_CONFIGURED,
        "video_note": (
            "Bepul video provayderi hali ulanmagan."
        ),
        "cinema_script": True,
        "voice_support": "Browser speech support required",
        "status": "ready" if AI_CONFIGURED else "waiting_for_provider"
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
