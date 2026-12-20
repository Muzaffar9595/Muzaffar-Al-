
import os
import io
import json
import time
import uuid
import base64
import logging
import urllib.request
import urllib.error

from datetime import datetime, timezone
from xml.sax.saxutils import escape

import edge_tts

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


# ==================================================
# MUZAFFAR AI 10.7 PROFESSIONAL EDITION
# ==================================================

APP_VERSION = "10.7.0"
APP_NAME = "MUZAFFAR AI"

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("muzaffar-ai")

app = FastAPI(
    title="MUZAFFAR AI 10.7",
    description="Future Intelligence 2070 — Professional Edition",
    version=APP_VERSION
)


# ==================================================
# CORS
# ==================================================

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


# ==================================================
# ENVIRONMENT CONFIGURATION
# ==================================================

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
    "@cf/black-forest-labs/flux-2-klein-4b"
)

IMAGE_FALLBACK_MODEL = (
    "@cf/black-forest-labs/flux-1-schnell"
)

AI_PROVIDER = "Cloudflare Workers AI"

AI_CONFIGURED = bool(
    CLOUDFLARE_API_TOKEN and CLOUDFLARE_ACCOUNT_ID
)

HF_TOKEN = os.getenv("HF_TOKEN", "").strip()

VIDEO_MODEL = os.getenv(
    "HF_VIDEO_MODEL",
    "Wan-AI/Wan2.2-TI2V-5B"
)

VIDEO_PROVIDER = os.getenv("HF_VIDEO_PROVIDER", "auto")

VIDEO_CONFIGURED = bool(HF_TOKEN)


# ==================================================
# UZBEK VOICES
# ==================================================

VOICE_MODELS = {
    "male": "uz-UZ-SardorNeural",
    "female": "uz-UZ-MadinaNeural"
}


# ==================================================
# SYSTEM PROMPT
# ==================================================

SYSTEM_PROMPT = """
Sen MUZAFFAR AI 10.7 — PROFESSIONAL EDITION
nomli professional sun'iy intellekt yordamchisisan.

Asosiy tiling o'zbek tili.
Foydalanuvchi boshqa tilda yozsa,
o'sha tilda javob ber.

VAZIFALAR:
- Sun'iy intellekt va texnologiyalar.
- Ta'lim va ilm-fan.
- Jahon iqtisodiyoti va biznes.
- Dasturlash va IT.
- Hujjatlar va tarjima.
- Robototexnika va kosmos.
- Migratsiya va sayohat.
- Qurilish va qishloq xo'jaligi.
- Sport va kelajak texnologiyalari.
- Kino ssenariylari va ijodiy loyihalar.

MUZAFFAR EARTH:
Yer, iqlim, ekologiya va tabiiy xavflarni
mavjud ma'lumotlar asosida tahlil qil.
Real kuzatuv ma'lumotlari bo'lmasa,
ularni ko'rdim deb aytma.

FUTURE LAB 2070:
Kelajak ssenariylarini ilmiy asosda tahlil qil.
Taxminlarni kafolatlangan fakt deb ko'rsatma.

MUZAFFAR AI STUDIO:
Rasm yaratish va tahrirlash FLUX API orqali
amalga oshiriladi.

MUZAFFAR AI CINEMA:
Film ssenariylari, dialoglar, personajlar,
multfilm g'oyalari va treyler matnlarini yarat.

Video yaratish alohida Studio API orqali
amalga oshiriladi.
Haqiqiy video natijasi olinmagan bo'lsa,
video yaratildi deb aytma.

MUOMALA:
Hurmatli, tabiiy va professional bo'l.
Bilmagan ma'lumotlaringni to'qib chiqarmagin.
Jonli internet ma'lumotlari mavjud bo'lmasa,
buni ochiq ayt.

LOYIHA RAHBARI:
Muhammadiev Muzaffar Yuldoshivech.

Yaratuvching kim deb so'ralsa:
"Meni Muhammadiev Muzaffar Yuldoshivech yaratgan.
U MUZAFFAR AI loyihasining rahbari.
1995-yil 5-mayda Surxondaryo viloyati
Uzun tumanida tug'ilgan."
deb javob ber.

MUZAFFAR AI tashqi sun'iy intellekt
provayderlaridan foydalanadigan platformadir.

SHIOR:
MUZAFFAR AI — Bugunning aqli,
kelajakning imkoniyati!
"""


# ==================================================
# REQUEST MODELS
# ==================================================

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
    width: int = Field(default=1024, ge=256, le=1920)
    height: int = Field(default=1024, ge=256, le=1920)


class ImageEditRequest(ImageRequest):
    image_base64: str = Field(min_length=10, max_length=4000000)


class VideoRequest(BaseModel):
    prompt: str = Field(min_length=2, max_length=3000)


class VoiceRequest(BaseModel):
    text: str = Field(min_length=1, max_length=5000)
    assistant_gender: str = "male"


# ==================================================
# CLOUDFLARE REQUEST
# ==================================================

def cloudflare_request(model, body, content_type):

    if not AI_CONFIGURED:
        raise HTTPException(
            503,
            "Cloudflare API sozlanmagan."
        )

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        f"{CLOUDFLARE_ACCOUNT_ID}/ai/run/{model}"
    )

    request = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": f"Bearer {CLOUDFLARE_API_TOKEN}",
            "Content-Type": content_type
        },
        method="POST"
    )

    try:
        with urllib.request.urlopen(request, timeout=90) as response:
            return (
                response.read(),
                response.headers.get("Content-Type", "")
            )

    except urllib.error.HTTPError as error:
        logger.error("Cloudflare HTTP error: %s", error.code)
        raise

    except Exception:
        logger.exception("Cloudflare connection error")
        raise


def cloudflare_run(model, payload):

    return cloudflare_request(
        model,
        json.dumps(payload).encode("utf-8"),
        "application/json"
    )


# ==================================================
# CLOUDFLARE MULTIPART
# ==================================================

def cloudflare_multipart(model, fields, files=None):

    boundary = uuid.uuid4().hex
    body = bytearray()

    for name, value in fields.items():
        body.extend(f"--{boundary}\r\n".encode())
        body.extend(
            (
                f'Content-Disposition: form-data; '
                f'name="{name}"\r\n\r\n'
            ).encode()
        )
        body.extend(str(value).encode("utf-8"))
        body.extend(b"\r\n")

    for name, file_data in (files or {}).items():

        filename, content, mime = file_data

        body.extend(f"--{boundary}\r\n".encode())
        body.extend(
            (
                f'Content-Disposition: form-data; '
                f'name="{name}"; filename="{filename}"\r\n'
                f'Content-Type: {mime}\r\n\r\n'
            ).encode()
        )
        body.extend(content)
        body.extend(b"\r\n")

    body.extend(f"--{boundary}--\r\n".encode())

    return cloudflare_request(
        model,
        bytes(body),
        f"multipart/form-data; boundary={boundary}"
    )


# ==================================================
# AI ENGINE
# ==================================================

def ask_ai(prompt, system_instruction=SYSTEM_PROMPT):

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
                        data.get("result") or {}
                    ).get("response", "")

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
                        503,
                        "Cloudflare tokeni yoki ruxsatini tekshiring."
                    )

                if error.code == 429:
                    raise HTTPException(
                        503,
                        "Cloudflare so'rovlar limiti tugagan."
                    )

                if error.code not in (500, 502, 503, 504):
                    break

            except HTTPException:
                raise

            except Exception as error:
                logger.warning(
                    "AI error: %s",
                    type(error).__name__
                )

            if attempt == 0:
                time.sleep(1)

    raise HTTPException(
        503,
        "AI xizmatidan javob olinmadi."
    )


# ==================================================
# HOME
# ==================================================

@app.get("/")
def home():

    return {
        "name": APP_NAME,
        "version": APP_VERSION,
        "edition": "PROFESSIONAL FUTURE EDITION",
        "status": "online",
        "ai_provider": AI_PROVIDER,
        "video_provider": "Hugging Face",
        "voice_provider": "Microsoft Edge TTS"
    }


# ==================================================
# HEALTH
# ==================================================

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
        "image_fallback_model": IMAGE_FALLBACK_MODEL,
        "image_editing": (
            AI_CONFIGURED and "flux-2" in IMAGE_MODEL
        ),
        "video_generation": VIDEO_CONFIGURED,
        "video_configured": VIDEO_CONFIGURED,
        "video_provider": "Hugging Face",
        "video_model": VIDEO_MODEL,
        "video_verified": False,
        "voice_provider": "Microsoft Edge TTS",
        "voice_configured": True,
        "voice_verified": False,
        "time": datetime.now(timezone.utc).isoformat()
    }


# ==================================================
# CHAT
# ==================================================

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


# ==================================================
# UZBEK TEXT TO SPEECH
# ==================================================

@app.post("/studio/voice")
async def studio_voice(data: VoiceRequest):

    text = data.text.strip()
    gender = data.assistant_gender.lower()

    if not text:
        raise HTTPException(
            400,
            "Ovozga aylantirish uchun matn kiriting."
        )

    if gender not in VOICE_MODELS:
        raise HTTPException(
            400,
            "assistant_gender male yoki female bo'lishi kerak."
        )

    voice = VOICE_MODELS[gender]

    try:
        communicator = edge_tts.Communicate(
            text=text,
            voice=voice,
            rate="+0%",
            volume="+0%"
        )

        audio_data = bytearray()

        async for chunk in communicator.stream():
            if chunk["type"] == "audio":
                audio_data.extend(chunk["data"])

        if not audio_data:
            raise HTTPException(
                502,
                "Ovoz fayli yaratilmadi."
            )

        return StreamingResponse(
            io.BytesIO(bytes(audio_data)),
            media_type="audio/mpeg",
            headers={
                "Content-Disposition":
                    'inline; filename="muzaffar-ai-voice.mp3"',
                "X-AI-Voice": voice,
                "X-AI-Gender": gender
            }
        )

    except HTTPException:
        raise

    except Exception as error:
        logger.exception(
            "Voice generation error: %s",
            type(error).__name__
        )

        raise HTTPException(
            503,
            "Ovoz yaratish xizmatida xatolik. Qayta urinib ko'ring."
        )


@app.get("/studio/voice/status")
def voice_status():

    return {
        "module": "MUZAFFAR AI UZBEK VOICE",
        "version": APP_VERSION,
        "provider": "Microsoft Edge TTS",
        "male_voice": VOICE_MODELS["male"],
        "female_voice": VOICE_MODELS["female"],
        "language": "uz-UZ",
        "format": "MP3",
        "verified": False,
        "status": "configured"
    }


# ==================================================
# MUZAFFAR EARTH
# ==================================================

@app.post("/earth/analyze")
def earth_analyze(data: AnalysisRequest):

    prompt = f"""
MUZAFFAR EARTH TAHLILI

Savol: {data.question}
Hudud: {data.location or "Ko'rsatilmagan"}
Kuzatuv: {data.observation_data or "Ma'lumot yo'q"}

Tahlil:
1. Mavjud ma'lumotlar.
2. Ekologik va tabiiy xavflar.
3. Ehtimoliy o'zgarishlar.
4. Tavsiyalar.
5. Qo'shimcha ma'lumotlar.

Real sun'iy yo'ldosh ma'lumoti berilmagan
bo'lsa, uni mavjud deb ko'rsatma.
"""

    answer, model = ask_ai(prompt)

    return {
        "module": "MUZAFFAR EARTH",
        "answer": answer,
        "satellite_data_connected": False,
        "model": model,
        "version": APP_VERSION
    }


# ==================================================
# FUTURE LAB 2070
# ==================================================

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


# ==================================================
# PDF FONT
# ==================================================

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


# ==================================================
# PDF GENERATOR
# ==================================================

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


# ==================================================
# WORD GENERATOR
# ==================================================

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
        raise HTTPException(500, "Word yaratishda xatolik.")


# ==================================================
# EXCEL GENERATOR
# ==================================================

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


# ==================================================
# IMAGE UTILITIES
# ==================================================

def detect_image_type(image_bytes):

    if image_bytes.startswith(b"\x89PNG"):
        return "image/png", "png"

    if image_bytes.startswith(b"\xff\xd8"):
        return "image/jpeg", "jpg"

    if (
        image_bytes.startswith(b"RIFF")
        and image_bytes[8:12] == b"WEBP"
    ):
        return "image/webp", "webp"

    raise HTTPException(
        422,
        "Rasm formati PNG, JPEG yoki WEBP bo'lishi kerak."
    )


def image_response(raw, content_type, model):

    if content_type.startswith("image/"):
        image_bytes = raw

    else:
        response = json.loads(raw)

        if not response.get("success", True):
            raise HTTPException(
                502,
                "Rasm yaratish xizmati javob bermadi."
            )

        result = response.get("result", response)

        image_base64 = (
            result.get("image")
            if isinstance(result, dict)
            else None
        )

        if not image_base64:
            raise HTTPException(
                502,
                "Rasm ma'lumotlari topilmadi."
            )

        if image_base64.startswith("data:"):
            image_base64 = image_base64.split(",", 1)[1]

        image_bytes = base64.b64decode(
            image_base64,
            validate=True
        )

    media_type, extension = detect_image_type(image_bytes)

    return StreamingResponse(
        io.BytesIO(image_bytes),
        media_type=media_type,
        headers={
            "Content-Disposition":
                f'inline; filename="muzaffar-ai.{extension}"',
            "X-AI-Model": model
        }
    )


# ==================================================
# AI STUDIO — IMAGE GENERATION
# ==================================================

@app.post("/studio/image")
@app.post("/generate/image")
def generate_image(data: ImageRequest):

    models = list(dict.fromkeys([
        IMAGE_MODEL,
        IMAGE_FALLBACK_MODEL
    ]))

    for model in models:

        try:
            if "flux-2" in model:
                raw, content_type = cloudflare_multipart(
                    model,
                    {
                        "prompt": data.prompt,
                        "width": data.width,
                        "height": data.height
                    }
                )
            else:
                raw, content_type = cloudflare_run(
                    model,
                    {
                        "prompt": data.prompt,
                        "steps": 4
                    }
                )

            return image_response(raw, content_type, model)

        except urllib.error.HTTPError as error:
            logger.warning(
                "Image HTTP error: %s, model=%s",
                error.code,
                model
            )

            if error.code in (401, 403, 429):
                raise HTTPException(
                    503,
                    "Cloudflare ruxsati yoki limiti bilan muammo."
                )

        except HTTPException as error:
            if error.status_code == 503:
                raise

            logger.warning(
                "Image error: %s",
                error.status_code
            )

        except Exception as error:
            logger.warning(
                "Image error: %s",
                type(error).__name__
            )

    raise HTTPException(
        503,
        "Rasm yaratish xizmati ishlamadi."
    )


# ==================================================
# AI STUDIO — IMAGE EDITING
# ==================================================

@app.post("/studio/image/edit")
def edit_image(data: ImageEditRequest):

    if "flux-2" not in IMAGE_MODEL:
        raise HTTPException(
            503,
            "Rasm tahrirlash uchun FLUX.2 kerak."
        )

    try:
        encoded = data.image_base64

        if encoded.startswith("data:"):
            encoded = encoded.split(",", 1)[1]

        image_bytes = base64.b64decode(
            encoded,
            validate=True
        )

        mime, extension = detect_image_type(image_bytes)

    except HTTPException:
        raise

    except Exception:
        raise HTTPException(
            400,
            "Yuklangan rasm noto'g'ri."
        )

    try:
        raw, content_type = cloudflare_multipart(
            IMAGE_MODEL,
            {
                "prompt": data.prompt,
                "width": data.width,
                "height": data.height
            },
            files={
                "input_image_0": (
                    f"reference.{extension}",
                    image_bytes,
                    mime
                )
            }
        )

        return image_response(
            raw,
            content_type,
            IMAGE_MODEL
        )

    except urllib.error.HTTPError as error:
        logger.warning(
            "Image edit HTTP error: %s",
            error.code
        )

        if error.code == 400:
            raise HTTPException(
                400,
                "Rasm o'lchami va formatini tekshiring."
            )

        raise HTTPException(
            503,
            "Rasm tahrirlash xizmatida xatolik."
        )

    except HTTPException:
        raise

    except Exception:
        logger.exception("Image edit error")
        raise HTTPException(
            502,
            "Rasm tahrirlashda xatolik."
        )


# ==================================================
# CINEMA — SCRIPT GENERATOR
# ==================================================

@app.post("/studio/script")
def cinema_script(data: VideoRequest):

    prompt = f"""
MUZAFFAR AI CINEMA

G'oya:
{data.prompt}

Professional kino loyihasini yoz:

1. Film nomi.
2. Janr.
3. Asosiy voqea.
4. Personajlar.
5. Sahnalarga bo'lingan ssenariy.
6. Dialoglar.
7. Vizual uslub.
8. Musiqa va ovoz tavsifi.
9. Treyler matni.

Faqat matnli ssenariy yarat.
Video fayl yaratildi deb aytma.
"""

    answer, model = ask_ai(prompt)

    return {
        "module": "MUZAFFAR AI CINEMA",
        "answer": answer,
        "script": answer,
        "model": model,
        "version": APP_VERSION
    }


# ==================================================
# CINEMA — TEXT TO VIDEO
# ==================================================

@app.post("/studio/video")
@app.post("/generate/video")
def generate_video(data: VideoRequest):

    if not VIDEO_CONFIGURED:
        raise HTTPException(
            503,
            "HF_TOKEN sozlanmagan."
        )

    prompt = data.prompt.strip()

    if not prompt:
        raise HTTPException(
            400,
            "Video tavsifini kiriting."
        )

    try:
        from huggingface_hub import InferenceClient

        client = InferenceClient(
            provider=VIDEO_PROVIDER,
            api_key=HF_TOKEN,
            timeout=300
        )

        logger.info(
            "Video generation started. Model=%s",
            VIDEO_MODEL
        )

        video = client.text_to_video(
            prompt,
            model=VIDEO_MODEL
        )

        if not isinstance(video, (bytes, bytearray)):
            raise HTTPException(
                502,
                "Video ma'lumotlari noto'g'ri."
            )

        if len(video) < 12 or video[4:8] != b"ftyp":
            raise HTTPException(
                502,
                "MP4 video olinmadi."
            )

        logger.info("Video generation completed.")

        return StreamingResponse(
            io.BytesIO(video),
            media_type="video/mp4",
            headers={
                "Content-Disposition":
                    'inline; filename="muzaffar-ai.mp4"',
                "X-AI-Model": VIDEO_MODEL,
                "X-AI-Provider": "Hugging Face"
            }
        )

    except HTTPException:
        raise

    except ImportError:
        raise HTTPException(
            503,
            "huggingface_hub kutubxonasi o'rnatilmagan."
        )

    except Exception as error:
        logger.warning(
            "Video generation error: %s",
            type(error).__name__
        )

        response = getattr(error, "response", None)
        status_code = getattr(response, "status_code", None)

        if status_code in (401, 403):
            raise HTTPException(
                503,
                "Hugging Face tokeni yoki ruxsatini tekshiring."
            )

        if status_code == 402:
            raise HTTPException(
                503,
                "Hugging Face krediti yetarli emas."
            )

        if status_code == 429:
            raise HTTPException(
                429,
                "Video yaratish limiti tugagan."
            )

        if status_code in (404, 410):
            raise HTTPException(
                503,
                "Video modeli provayderda mavjud emas."
            )

        raise HTTPException(
            503,
            "Video yaratilmadi. Model, provayder va kreditni tekshiring."
        )


# ==================================================
# VIDEO STATUS
# ==================================================

@app.get("/studio/video/status")
def video_status():

    return {
        "module": "MUZAFFAR AI MOTION",
        "version": APP_VERSION,
        "provider": "Hugging Face",
        "inference_provider": VIDEO_PROVIDER,
        "model": VIDEO_MODEL,
        "configured": VIDEO_CONFIGURED,
        "verified": False,
        "format": "MP4",
        "text_to_video": VIDEO_CONFIGURED,
        "image_to_video": False,
        "status": (
            "configured_not_verified"
            if VIDEO_CONFIGURED
            else "waiting_for_token"
        )
    }


# ==================================================
# STUDIO STATUS
# ==================================================

@app.get("/studio/status")
def studio_status():

    return {
        "studio": "MUZAFFAR AI PROFESSIONAL STUDIO",
        "version": APP_VERSION,
        "provider": AI_PROVIDER,
        "image_generation": AI_CONFIGURED,
        "image_editing": (
            AI_CONFIGURED and "flux-2" in IMAGE_MODEL
        ),
        "image_model": IMAGE_MODEL,
        "image_fallback_model": IMAGE_FALLBACK_MODEL,
        "video_generation": VIDEO_CONFIGURED,
        "video_provider": "Hugging Face",
        "video_model": VIDEO_MODEL,
        "video_verified": False,
        "video_note": (
            "Video tokeni sozlangan. API sinovi kerak."
            if VIDEO_CONFIGURED
            else "HF_TOKEN sozlanmagan."
        ),
        "voice_provider": "Microsoft Edge TTS",
        "voice_generation": True,
        "voice_verified": False,
        "male_voice": VOICE_MODELS["male"],
        "female_voice": VOICE_MODELS["female"],
        "cinema_script": True,
        "status": (
            "ready"
            if AI_CONFIGURED
            else "waiting_for_provider"
        )
    }


# ==================================================
# ERROR HANDLER
# ==================================================

@app.exception_handler(404)
async def not_found(request: Request, error):

    return JSONResponse(
        status_code=404,
        content={
            "error": "API manzili topilmadi.",
            "version": APP_VERSION
        }
    )


# ==================================================
# GLOBAL ERROR HANDLER
# ==================================================

@app.exception_handler(Exception)
async def global_error_handler(request: Request, error):

    logger.exception(
        "Unhandled server error: %s",
        type(error).__name__
    )

    return JSONResponse(
        status_code=500,
        content={
            "error": "Serverda ichki xatolik yuz berdi.",
            "version": APP_VERSION
        }
    )


# ==================================================
# SERVER
# ==================================================

if __name__ == "__main__":

    import uvicorn

    uvicorn.run(
        app,
        host="0.0.0.0",
        port=int(os.getenv("PORT", 10000))
    )
