
"""
MUZAFFAR AI 13.0
FUTURE UNIVERSE EDITION
Professional Uzbek AI Backend
"""

from __future__ import annotations

import os
import io
import re
import json
import base64
import logging
from typing import Optional, Any

import requests
from fastapi import FastAPI, HTTPException, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from pydantic import BaseModel, Field

# --------------------------------------------------
# OPTIONAL LIBRARIES
# --------------------------------------------------

try:
    import edge_tts
except Exception:
    edge_tts = None

try:
    from docx import Document
except Exception:
    Document = None

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
except Exception:
    SimpleDocTemplate = None


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

APP_NAME = "MUZAFFAR AI"
APP_VERSION = "13.0.0"
APP_EDITION = "FUTURE UNIVERSE EDITION"

OWNER = "Muhammadiev Muzaffar Yuldoshivech"
SLOGAN = "MUZAFFAR AI — Bugunning aqli, kelajakning imkoniyati!"

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_CHAT_MODEL = os.getenv(
    "GROQ_CHAT_MODEL",
    "openai/gpt-oss-120b"
).strip()

GROQ_STT_MODEL = os.getenv(
    "GROQ_STT_MODEL",
    "whisper-large-v3"
).strip()

CLOUDFLARE_ACCOUNT_ID = os.getenv(
    "CLOUDFLARE_ACCOUNT_ID", ""
).strip()

CLOUDFLARE_API_TOKEN = os.getenv(
    "CLOUDFLARE_API_TOKEN", ""
).strip()

CLOUDFLARE_IMAGE_MODEL = os.getenv(
    "CLOUDFLARE_IMAGE_MODEL",
    "@cf/black-forest-labs/flux-1-schnell"
).strip()

CLOUDFLARE_IMAGE_STEPS = int(
    os.getenv("CLOUDFLARE_IMAGE_STEPS", "8")
)

ALLOWED_ORIGINS = os.getenv(
    "ALLOWED_ORIGINS",
    "https://muzaffar9595.github.io"
).split(",")

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("muzaffar-ai")


# --------------------------------------------------
# FASTAPI
# --------------------------------------------------

app = FastAPI(
    title="MUZAFFAR AI 13.0",
    description="Future Universe — Professional Uzbek AI Platform",
    version=APP_VERSION
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        origin.strip()
        for origin in ALLOWED_ORIGINS
        if origin.strip()
    ] + ["http://localhost:3000", "http://127.0.0.1:5500"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


# --------------------------------------------------
# REQUEST MODELS
# --------------------------------------------------

class ChatRequest(BaseModel):
    message: str = Field(..., min_length=1, max_length=12000)
    language: str = "uz"
    mode: str = "assistant"
    history: list[dict[str, Any]] = []


class ImageRequest(BaseModel):
    prompt: str = Field(..., min_length=2, max_length=4000)
    negative_prompt: Optional[str] = None
    width: int = 1024
    height: int = 1024
    style: str = "realistic"
    location_type: Optional[str] = None


class SpeakRequest(BaseModel):
    text: str = Field(..., min_length=1, max_length=5000)
    voice: str = "female"
    rate: int = 0


class DocumentRequest(BaseModel):
    title: str = "MUZAFFAR AI hujjati"
    content: str = Field(..., min_length=1, max_length=50000)
    filename: Optional[str] = None
    author: str = OWNER
    include_logo_text: bool = True


class ExcelRequest(BaseModel):
    title: str = "MUZAFFAR AI jadvali"
    headers: list[str]
    rows: list[list[Any]]
    sheet_name: str = "Jadval"


class LabRequest(BaseModel):
    prompt: str = Field(..., min_length=1, max_length=10000)
    language: str = "uz"


class ScriptRequest(BaseModel):
    prompt: str = Field(..., min_length=1, max_length=10000)
    language: str = "uz"


# --------------------------------------------------
# AI SYSTEM PROMPTS
# --------------------------------------------------

SYSTEM_PROMPT = f"""
Siz MUZAFFAR AI 13.0 — FUTURE UNIVERSE sun'iy intellekt yordamchisisiz.

Sizning vazifangiz:
- O'zbek tilida aniq, tushunarli va foydali javob berish.
- Savollarga professional va mantiqiy yondashish.
- Kerak bo'lsa bosqichma-bosqich tushuntirish.
- Bilmagan ma'lumotni to'qib chiqarmaslik.
- Foydalanuvchiga hurmat bilan murojaat qilish.

Loyiha rahbari: {OWNER}
Shior: {SLOGAN}

Agar sizdan kim yaratgani so'ralsa:
Loyiha rahbari Muhammadiev Muzaffar Yuldoshivech ekanini ayting.

Uning tug'ilgan sanasi: 1995-yil 5-may.
Tug'ilgan joyi: Surxondaryo viloyati, Uzun tumani.

Siz MUZAFFAR AI platformasining virtual yordamchisisiz.
"""


MODE_PROMPTS = {
    "assistant": "Umumiy professional AI yordamchisi sifatida javob bering.",
    "business": "Biznes, tadbirkorlik, marketing va savdo bo'yicha mutaxassis sifatida javob bering.",
    "education": "Ta'lim, o'qitish va ilmiy tushuntirish bo'yicha yordam bering.",
    "translation": "Tarjimon sifatida mazmunni saqlagan holda to'g'ri tarjima qiling.",
    "code": "Dasturlash mutaxassisi sifatida kod, xatolar va texnik yechimlarni tushuntiring.",
    "career": "Kasb, ish qidirish va karyera bo'yicha yordam bering.",
    "travel": "Sayohat va turizm bo'yicha rejalashtirishga yordam bering.",
    "cosmic": "Koinot, astronomiya va kosmik texnologiyalar bo'yicha javob bering.",
    "robotics": "Robototexnika, mexanika va avtomatlashtirish bo'yicha javob bering.",
    "science": "Ilm-fan va tadqiqotlar bo'yicha tushunarli javob bering.",
    "earth": "Yer sayyorasi, tabiat va ekologiya bo'yicha javob bering.",
    "future": "Kelajak texnologiyalari va 2076-yil istiqbollari haqida ehtiyotkorlik bilan fikr yuriting.",
    "fantasy": "Fantastik va ijodiy g'oyalar yaratishda yordam bering."
}


# --------------------------------------------------
# GROQ AI
# --------------------------------------------------

def groq_chat(
    message: str,
    mode: str = "assistant",
    history: Optional[list] = None
) -> str:

    if not GROQ_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="GROQ_API_KEY sozlanmagan. Render Environment bo'limini tekshiring."
        )

    mode_prompt = MODE_PROMPTS.get(
        mode,
        MODE_PROMPTS["assistant"]
    )

    messages = [
        {
            "role": "system",
            "content": SYSTEM_PROMPT + "\n\n" + mode_prompt
        }
    ]

    if history:
        for item in history[-12:]:
            role = item.get("role")
            content = item.get("content")

            if role not in ("user", "assistant"):
                continue

            if not isinstance(content, str):
                continue

            messages.append({
                "role": role,
                "content": content[:6000]
            })

    messages.append({
        "role": "user",
        "content": message
    })

    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}",
                "Content-Type": "application/json"
            },
            json={
                "model": GROQ_CHAT_MODEL,
                "messages": messages,
                "temperature": 0.65,
                "max_tokens": 3000
            },
            timeout=120
        )

        if response.status_code != 200:
            logger.error(
                "Groq error %s: %s",
                response.status_code,
                response.text[:1000]
            )

            raise HTTPException(
                status_code=502,
                detail=f"Groq AI xatosi: {response.status_code}. API kalit, model yoki limitni tekshiring."
            )

        data = response.json()

        return (
            data["choices"][0]["message"]["content"]
            .strip()
        )

    except HTTPException:
        raise

    except requests.RequestException as exc:
        logger.exception("Groq connection error")
        raise HTTPException(
            status_code=503,
            detail=f"AI serveriga ulanishda xatolik: {str(exc)}"
        )


# --------------------------------------------------
# IMAGE PROMPT ENHANCEMENT
# --------------------------------------------------

def improve_image_prompt(prompt: str, style: str) -> str:

    prompt = prompt.strip()

    if not prompt:
        raise HTTPException(
            status_code=400,
            detail="Rasm tavsifi bo'sh."
        )

    additions = {
        "realistic": "photorealistic, realistic lighting, highly detailed",
        "cinematic": "cinematic composition, dramatic lighting, movie quality",
        "fantasy": "fantasy art, magical atmosphere, imaginative environment",
        "digital art": "professional digital illustration, detailed artwork",
        "3d": "high quality 3D render, realistic materials, 3D lighting",
        "anime": "anime illustration, detailed anime art"
    }

    style_text = additions.get(
        style.lower(),
        additions["realistic"]
    )

    return (
        f"{prompt}. "
        f"{style_text}. "
        "Clear subject, accurate object identity, coherent composition, "
        "high quality, detailed visual."
    )


# --------------------------------------------------
# CLOUDFLARE IMAGE GENERATION
# --------------------------------------------------

def cloudflare_image(prompt: str, width: int, height: int) -> bytes:

    if not CLOUDFLARE_ACCOUNT_ID or not CLOUDFLARE_API_TOKEN:
        raise HTTPException(
            status_code=503,
            detail="Cloudflare Account ID yoki API Token sozlanmagan."
        )

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        f"{CLOUDFLARE_ACCOUNT_ID}/ai/run/"
        f"{CLOUDFLARE_IMAGE_MODEL}"
    )

    payload = {
        "prompt": prompt,
        "width": width,
        "height": height,
        "steps": CLOUDFLARE_IMAGE_STEPS
    }

    try:
        response = requests.post(
            url,
            headers={
                "Authorization": f"Bearer {CLOUDFLARE_API_TOKEN}",
                "Content-Type": "application/json"
            },
            json=payload,
            timeout=180
        )

        if response.status_code != 200:
            logger.error(
                "Cloudflare error %s: %s",
                response.status_code,
                response.text[:1000]
            )

            raise HTTPException(
                status_code=502,
                detail=f"Cloudflare rasm yaratish xatosi: {response.status_code}. Token, model va limitlarni tekshiring."
            )

        content_type = response.headers.get(
            "content-type", ""
        ).lower()

        if "image/" in content_type:
            return response.content

        try:
            data = response.json()

            result = data.get("result", {})

            if isinstance(result, dict):
                image_data = (
                    result.get("image")
                    or result.get("data")
                )

                if image_data:
                    return base64.b64decode(image_data)

            if isinstance(result, str):
                return base64.b64decode(result)

        except Exception:
            pass

        raise HTTPException(
            status_code=502,
            detail="Cloudflare javobidan rasm ma'lumotini olish imkoni bo'lmadi."
        )

    except HTTPException:
        raise

    except requests.RequestException as exc:
        logger.exception("Cloudflare connection error")
        raise HTTPException(
            status_code=503,
            detail=f"Cloudflare bilan aloqa xatosi: {str(exc)}"
        )


# --------------------------------------------------
# BASIC ROUTES
# --------------------------------------------------

@app.get("/")
def home():
    return {
        "name": APP_NAME,
        "version": APP_VERSION,
        "edition": APP_EDITION,
        "owner": OWNER,
        "language": "uz",
        "status": "online",
        "slogan": SLOGAN,
        "message": "MUZAFFAR AI 13.0 backend ishlayapti.",
        "health": "/health",
        "docs": "/docs"
    }


@app.get("/health")
def health():

    return {
        "status": "online",
        "name": APP_NAME,
        "version": APP_VERSION,
        "edition": APP_EDITION,
        "language": "uz",

        "providers": {
            "groq_chat": bool(GROQ_API_KEY),
            "cloudflare_image": bool(
                CLOUDFLARE_ACCOUNT_ID
                and CLOUDFLARE_API_TOKEN
            ),
            "speech_to_text": bool(GROQ_API_KEY),
            "text_to_speech": edge_tts is not None,
            "pdf": SimpleDocTemplate is not None,
            "docx": Document is not None,
            "xlsx": Workbook is not None
        },

        "models": {
            "groq_chat": GROQ_CHAT_MODEL,
            "groq_stt": GROQ_STT_MODEL,
            "cloudflare_image": CLOUDFLARE_IMAGE_MODEL
        },

        "voices": {
            "female": "uz-UZ-MadinaNeural",
            "male": "uz-UZ-SardorNeural"
        },

        "studio": {
            "image_generation": bool(
                CLOUDFLARE_ACCOUNT_ID
                and CLOUDFLARE_API_TOKEN
            ),
            "video_generation": False,
            "video_script": True,
            "live_avatar": False,
            "live_internet": False
        }
    }


@app.get("/services")
def services():

    return {
        "services": [
            "chat",
            "image",
            "pdf",
            "docx",
            "xlsx",
            "robotics",
            "cosmic",
            "science",
            "earth",
            "future",
            "fantasy",
            "script",
            "voice",
            "business",
            "education",
            "translation",
            "code",
            "career",
            "travel"
        ]
    }


# --------------------------------------------------
# CHAT
# --------------------------------------------------

@app.post("/chat")
def chat(request: ChatRequest):

    answer = groq_chat(
        message=request.message,
        mode=request.mode,
        history=request.history
    )

    return {
        "success": True,
        "answer": answer,
        "mode": request.mode,
        "language": request.language,
        "version": APP_VERSION
    }


# --------------------------------------------------
# IMAGE STUDIO
# --------------------------------------------------

@app.post("/studio/prompt")
def studio_prompt(request: ImageRequest):

    enhanced = improve_image_prompt(
        request.prompt,
        request.style
    )

    return {
        "success": True,
        "original_prompt": request.prompt,
        "enhanced_prompt": enhanced,
        "language": "uz",
        "version": APP_VERSION
    }


@app.post("/studio/image")
@app.post("/image/generate")
def studio_image(request: ImageRequest):

    enhanced = improve_image_prompt(
        request.prompt,
        request.style
    )

    width = max(256, min(request.width, 2048))
    height = max(256, min(request.height, 2048))

    image_data = cloudflare_image(
        enhanced,
        width,
        height
    )

    return StreamingResponse(
        io.BytesIO(image_data),
        media_type="image/png",
        headers={
            "Content-Disposition": 'inline; filename="muzaffar-ai-image.png"'
        }
    )


# --------------------------------------------------
# SPEECH TO TEXT
# --------------------------------------------------

@app.post("/voice/transcribe")
async def voice_transcribe(
    file: UploadFile = File(...),
    language: str = Form("uz")
):

    if not GROQ_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="GROQ_API_KEY sozlanmagan."
        )

    audio = await file.read()

    if not audio:
        raise HTTPException(
            status_code=400,
            detail="Audio fayl bo'sh."
        )

    if len(audio) > 25 * 1024 * 1024:
        raise HTTPException(
            status_code=413,
            detail="Audio fayl 25 MB dan katta."
        )

    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}"
            },
            files={
                "file": (
                    file.filename or "audio.webm",
                    audio,
                    file.content_type or "audio/webm"
                )
            },
            data={
                "model": GROQ_STT_MODEL,
                "language": language
            },
            timeout=180
        )

        if response.status_code != 200:
            logger.error("STT error: %s", response.text[:1000])
            raise HTTPException(
                status_code=502,
                detail=f"Nutqni tanish xatosi: {response.status_code}"
            )

        data = response.json()

        return {
            "success": True,
            "text": data.get("text", ""),
            "language": language
        }

    except HTTPException:
        raise

    except requests.RequestException as exc:
        raise HTTPException(
            status_code=503,
            detail=f"Audio xizmatida xatolik: {str(exc)}"
        )


# --------------------------------------------------
# TEXT TO SPEECH
# --------------------------------------------------

@app.post("/voice/speak")
async def voice_speak(request: SpeakRequest):

    if edge_tts is None:
        raise HTTPException(
            status_code=503,
            detail="edge-tts kutubxonasi o'rnatilmagan."
        )

    voice = request.voice.lower().strip()

    if voice in (
        "male", "man", "erkak", "sardor",
        "uz-uz-sardorneural"
    ):
        voice_name = "uz-UZ-SardorNeural"
    else:
        voice_name = "uz-UZ-MadinaNeural"

    rate = max(-50, min(request.rate, 50))
    rate_text = f"{rate:+d}%"

    try:
        communicate = edge_tts.Communicate(
            text=request.text,
            voice=voice_name,
            rate=rate_text
        )

        audio_buffer = io.BytesIO()

        async for chunk in communicate.stream():
            if chunk["type"] == "audio":
                audio_buffer.write(chunk["data"])

        audio_buffer.seek(0)

        if audio_buffer.getbuffer().nbytes == 0:
            raise HTTPException(
                status_code=502,
                detail="Ovoz fayli yaratilmadi."
            )

        return StreamingResponse(
            audio_buffer,
            media_type="audio/mpeg",
            headers={
                "Content-Disposition": 'attachment; filename="muzaffar-ai-voice.mp3"'
            }
        )

    except HTTPException:
        raise

    except Exception as exc:
        logger.exception("TTS error")
        raise HTTPException(
            status_code=503,
            detail=f"Ovoz yaratishda xatolik: {str(exc)}"
        )


# --------------------------------------------------
# PDF DOCUMENT
# --------------------------------------------------

def register_pdf_font():

    possible_fonts = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"
    ]

    for font_path in possible_fonts:
        if os.path.exists(font_path):
            try:
                pdfmetrics.registerFont(
                    TTFont("MuzaffarFont", font_path)
                )
                return "MuzaffarFont"
            except Exception:
                pass

    return "Helvetica"


@app.post("/documents/pdf")
def create_pdf(request: DocumentRequest):

    if SimpleDocTemplate is None:
        raise HTTPException(
            status_code=503,
            detail="PDF kutubxonasi o'rnatilmagan."
        )

    buffer = io.BytesIO()

    try:
        font_name = register_pdf_font()

        document = SimpleDocTemplate(
            buffer,
            pagesize=A4,
            rightMargin=2 * cm,
            leftMargin=2 * cm,
            topMargin=2 * cm,
            bottomMargin=2 * cm
        )

        styles = getSampleStyleSheet()
        title_style = styles["Title"]
        normal_style = styles["BodyText"]
        normal_style.fontName = font_name
        title_style.fontName = font_name

        story = []

        if request.include_logo_text:
            story.append(
                Paragraph("MUZAFFAR AI 13.0", title_style)
            )
            story.append(Spacer(1, 10))

        story.append(
            Paragraph(
                request.title,
                title_style
            )
        )

        story.append(Spacer(1, 15))

        safe_content = (
            request.content
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace("\n", "<br/>")
        )

        story.append(
            Paragraph(
                safe_content,
                normal_style
            )
        )

        story.append(Spacer(1, 25))

        story.append(
            Paragraph(
                f"Muallif: {request.author}",
                normal_style
            )
        )

        document.build(story)

        buffer.seek(0)

        return StreamingResponse(
            buffer,
            media_type="application/pdf",
            headers={
                "Content-Disposition": 'attachment; filename="muzaffar-ai.pdf"'
            }
        )

    except HTTPException:
        raise

    except Exception as exc:
        logger.exception("PDF error")
        raise HTTPException(
            status_code=500,
            detail=f"PDF yaratishda xatolik: {str(exc)}"
        )


# --------------------------------------------------
# WORD DOCUMENT
# --------------------------------------------------

@app.post("/documents/docx")
def create_docx(request: DocumentRequest):

    if Document is None:
        raise HTTPException(
            status_code=503,
            detail="python-docx kutubxonasi o'rnatilmagan."
        )

    try:
        document = Document()

        if request.include_logo_text:
            heading = document.add_heading(
                "MUZAFFAR AI 13.0",
                0
            )

        document.add_heading(
            request.title,
            level=1
        )

        for paragraph in request.content.split("\n"):
            document.add_paragraph(paragraph)

        document.add_paragraph("")
        document.add_paragraph(
            f"Muallif: {request.author}"
        )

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
                "Content-Disposition": 'attachment; filename="muzaffar-ai.docx"'
            }
        )

    except Exception as exc:
        logger.exception("DOCX error")
        raise HTTPException(
            status_code=500,
            detail=f"Word hujjat yaratishda xatolik: {str(exc)}"
        )


# --------------------------------------------------
# EXCEL DOCUMENT
# --------------------------------------------------

@app.post("/documents/xlsx")
def create_xlsx(request: ExcelRequest):

    if Workbook is None:
        raise HTTPException(
            status_code=503,
            detail="openpyxl kutubxonasi o'rnatilmagan."
        )

    try:
        workbook = Workbook()
        sheet = workbook.active

        sheet.title = re.sub(
            r'[\\/*?:\[\]]',
            "",
            request.sheet_name
        )[:31] or "Jadval"

        sheet.append(request.headers)

        for row in request.rows:
            sheet.append(row)

        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter

            for cell in column:
                value = str(cell.value or "")
                max_length = max(max_length, len(value))

            sheet.column_dimensions[column_letter].width = min(
                max_length + 3,
                40
            )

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
                "Content-Disposition": 'attachment; filename="muzaffar-ai.xlsx"'
            }
        )

    except Exception as exc:
        logger.exception("XLSX error")
        raise HTTPException(
            status_code=500,
            detail=f"Excel yaratishda xatolik: {str(exc)}"
        )


# --------------------------------------------------
# LABORATORIES
# --------------------------------------------------

def run_lab(
    prompt: str,
    mode: str,
    language: str = "uz"
):

    answer = groq_chat(
        message=prompt,
        mode=mode,
        history=[]
    )

    return {
        "success": True,
        "answer": answer,
        "mode": mode,
        "language": language,
        "version": APP_VERSION
    }


@app.post("/labs/robotics")
def lab_robotics(request: LabRequest):
    return run_lab(
        request.prompt,
        "robotics",
        request.language
    )


@app.post("/labs/cosmic")
def lab_cosmic(request: LabRequest):
    return run_lab(
        request.prompt,
        "cosmic",
        request.language
    )


@app.post("/labs/science")
def lab_science(request: LabRequest):
    return run_lab(
        request.prompt,
        "science",
        request.language
    )


@app.post("/labs/earth")
def lab_earth(request: LabRequest):
    return run_lab(
        request.prompt,
        "earth",
        request.language
    )


@app.post("/labs/future")
def lab_future(request: LabRequest):
    return run_lab(
        request.prompt,
        "future",
        request.language
    )


@app.post("/labs/fantasy")
def lab_fantasy(request: LabRequest):
    return run_lab(
        request.prompt,
        "fantasy",
        request.language
    )


# --------------------------------------------------
# VIDEO SCRIPT STUDIO
# --------------------------------------------------

@app.post("/studio/script")
@app.post("/studio/video-script")
def create_video_script(request: ScriptRequest):

    prompt = f"""
Quyidagi mavzu asosida professional video ssenariy yarating.

Mavzu:
{request.prompt}

Talablar:
1. Video nomi.
2. Qisqa mazmun.
3. Sahnalar ketma-ketligi.
4. Har bir sahna uchun tasvir tavsifi.
5. Kamera harakati.
6. Dialog va ovoz matni.
7. Yakuniy sahna.

Javobni o'zbek tilida yozing.
"""

    answer = groq_chat(
        message=prompt,
        mode="assistant",
        history=[]
    )

    return {
        "success": True,
        "script": answer,
        "answer": answer,
        "video_generated": False,
        "version": APP_VERSION
    }


# --------------------------------------------------
# OWNER INFORMATION
# --------------------------------------------------

@app.get("/about")
def about():

    return {
        "name": APP_NAME,
        "version": APP_VERSION,
        "edition": APP_EDITION,
        "owner": OWNER,
        "birth_date": "1995-05-05",
        "birth_place": "Surxondaryo viloyati, Uzun tumani",
        "slogan": SLOGAN
    }


# --------------------------------------------------
# ERROR HANDLING
# --------------------------------------------------

@app.exception_handler(Exception)
async def global_exception_handler(request, exc):

    logger.exception(
        "Unhandled error on %s",
        request.url.path
    )

    return JSONResponse(
        status_code=500,
        content={
            "success": False,
            "error": "Ichki server xatosi.",
            "version": APP_VERSION
        }
    )


# --------------------------------------------------
# STARTUP
# --------------------------------------------------

@app.on_event("startup")
async def startup_event():

    logger.info("=" * 55)
    logger.info("MUZAFFAR AI 13.0 STARTING")
    logger.info("Edition: %s", APP_EDITION)
    logger.info("Groq configured: %s", bool(GROQ_API_KEY))
    logger.info(
        "Cloudflare configured: %s",
        bool(CLOUDFLARE_ACCOUNT_ID and CLOUDFLARE_API_TOKEN)
    )
    logger.info("TTS library available: %s", edge_tts is not None)
    logger.info("=" * 55)


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        "main:app",
        host="0.0.0.0",
        port=int(os.getenv("PORT", "10000")),
        reload=False
    )
