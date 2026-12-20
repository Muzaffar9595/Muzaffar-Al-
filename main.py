
import os
import io
import json
import uuid
import base64
import logging
import asyncio
import requests
import edge_tts

from datetime import datetime, timezone
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel
from huggingface_hub import InferenceClient
from PIL import Image, ImageOps
from reportlab.pdfgen import canvas
from docx import Document
from openpyxl import Workbook

# ==========================================
# MUZAFFAR AI 10.8
# CINEMA & MOTION EDITION
# ==========================================

APP_NAME = "MUZAFFAR AI"
APP_VERSION = "10.8.0"
EDITION = "CINEMA & MOTION EDITION"

OWNER = "Muhammadiev Muzaffar Yuldoshivech"
SLOGAN = "Bugunning aqli, kelajakning imkoniyati!"

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(APP_NAME)

# ==========================================
# ENVIRONMENT
# ==========================================

CF_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN", "")
CF_ACCOUNT = os.getenv("CLOUDFLARE_ACCOUNT_ID", "")

CF_TEXT_MODEL = os.getenv(
    "CF_TEXT_MODEL",
    "@cf/meta/llama-3.3-70b-instruct-fp8-fast"
)

CF_TEXT_FALLBACK = (
    "@cf/meta/llama-3.1-8b-instruct"
)

CF_IMAGE_MODEL = os.getenv(
    "CF_IMAGE_MODEL",
    "@cf/black-forest-labs/flux-1-schnell"
)

HF_TOKEN = os.getenv("HF_TOKEN", "")

HF_VIDEO_MODEL = os.getenv(
    "HF_VIDEO_MODEL",
    "Wan-AI/Wan2.2-TI2V-5B"
)

HF_IMAGE_VIDEO_MODEL = os.getenv(
    "HF_IMAGE_VIDEO_MODEL",
    "Wan-AI/Wan2.2-I2V-A14B"
)

HF_VIDEO_PROVIDER = os.getenv(
    "HF_VIDEO_PROVIDER", "auto"
)

HF_IMAGE_VIDEO_PROVIDER = os.getenv(
    "HF_IMAGE_VIDEO_PROVIDER", "auto"
)

MALE_VOICE = "uz-UZ-SardorNeural"
FEMALE_VOICE = "uz-UZ-MadinaNeural"

VERIFIED = {
    "chat": False,
    "image": False,
    "voice": False,
    "text_to_video": False,
    "image_to_video": False
}

# ==========================================
# FASTAPI
# ==========================================

app = FastAPI(
    title=APP_NAME,
    version=APP_VERSION,
    description=EDITION
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://muzaffar9595.github.io"
    ],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"]
)

# ==========================================
# REQUEST MODELS
# ==========================================

class ChatRequest(BaseModel):
    message: str = ""
    prompt: str = ""
    text: str = ""
    gender: str = "female"
    language: str = "uz"


class ImageRequest(BaseModel):
    prompt: str
    style: str = ""


class MotionRequest(BaseModel):
    prompt: str = "Natural realistic movement"
    image_base64: str = ""


class VideoRequest(BaseModel):
    prompt: str
    style: str = ""
    duration: int = 5


class VoiceRequest(BaseModel):
    text: str
    gender: str = "female"
    voice: str = ""


class DocumentRequest(BaseModel):
    title: str = "MUZAFFAR AI"
    content: str = ""
    text: str = ""


class AnalysisRequest(BaseModel):
    prompt: str = ""
    topic: str = ""
    message: str = ""
    year: int = 2076


class ScriptRequest(BaseModel):
    prompt: str = ""
    topic: str = ""
    genre: str = "cinema"


# ==========================================
# HELPERS
# ==========================================

def now():
    return datetime.now(timezone.utc).isoformat()


def encode(data):
    return base64.b64encode(data).decode("utf-8")


def decode_image(value):
    try:
        if "," in value:
            value = value.split(",", 1)[1]

        if len(value) > 12000000:
            raise ValueError("Image too large")

        raw = base64.b64decode(value, validate=True)

        Image.MAX_IMAGE_PIXELS = 16000000

        with Image.open(io.BytesIO(raw)) as image:
            if image.width * image.height > 16000000:
                raise ValueError("Image too large")

            image = ImageOps.exif_transpose(image)
            image = image.convert("RGB")
            image.thumbnail((1280, 1280))

            output = io.BytesIO()
            image.save(output, format="PNG")

        return output.getvalue()

    except Exception:
        raise HTTPException(
            400, "Rasm formati noto‘g‘ri yoki hajmi katta."
        )


def provider_error(error):
    logger.warning(
        "Provider error: %s",
        type(error).__name__
    )

    response = getattr(error, "response", None)
    status = getattr(response, "status_code", 0)

    messages = {
        401: "API token noto‘g‘ri.",
        402: "AI xizmatida kredit yetarli emas.",
        403: "AI modeliga ruxsat mavjud emas.",
        404: "AI modeli mavjud emas.",
        429: "AI xizmatining limiti tugagan."
    }

    raise HTTPException(
        status if status in messages else 503,
        messages.get(
            status,
            "AI provayderi vaqtincha javob bermadi."
        )
    )


# ==========================================
# CLOUDFLARE AI
# ==========================================

def cloudflare(model, payload):
    if not CF_TOKEN or not CF_ACCOUNT:
        raise HTTPException(
            503, "Cloudflare AI sozlanmagan."
        )

    url = (
        "https://api.cloudflare.com/client/v4/"
        f"accounts/{CF_ACCOUNT}/ai/run/{model}"
    )

    response = requests.post(
        url,
        headers={
            "Authorization": f"Bearer {CF_TOKEN}",
            "Content-Type": "application/json"
        },
        json=payload,
        timeout=120
    )

    response.raise_for_status()
    return response


SYSTEM_PROMPT = f"""
Sen MUZAFFAR AI professional yordamchisisan.

Versiya: {APP_VERSION}
Loyiha rahbari: {OWNER}

Seni yaratgan loyiha rahbari:
Muhammadiev Muzaffar Yuldoshivech,
1995-yil 5-mayda Surxondaryo viloyati
Uzun tumanida tug‘ilgan.

Sen Cloudflare AI texnologiyalaridan foydalanasan.

O‘zbek tilida ravon, tushunarli va professional
javob ber.

Ilm-fan, texnologiya, robototexnika,
kosmos, iqtisodiyot, ta’lim, dasturlash,
biznes va ijodiy yo‘nalishlarda yordam ber.

Kelajak haqidagi taxminlarni aniq fakt
sifatida ko‘rsatma.

Shior: {SLOGAN}
"""


def ask_ai(message):
    if not message.strip():
        raise HTTPException(400, "Savol kiriting.")

    payload = {
        "messages": [
            {
                "role": "system",
                "content": SYSTEM_PROMPT
            },
            {
                "role": "user",
                "content": message
            }
        ],
        "max_tokens": 2048
    }

    last_error = None

    for model in [
        CF_TEXT_MODEL,
        CF_TEXT_FALLBACK
    ]:
        try:
            response = cloudflare(model, payload)
            data = response.json()
            answer = data.get("result", {}).get(
                "response", ""
            )

            if answer:
                VERIFIED["chat"] = True
                return answer

        except HTTPException:
            raise

        except Exception as error:
            last_error = error

    provider_error(last_error)


# ==========================================
# SERVER STATUS
# ==========================================

@app.get("/")
@app.get("/health")
def health():
    return {
        "name": APP_NAME,
        "version": APP_VERSION,
        "edition": EDITION,
        "owner": OWNER,
        "slogan": SLOGAN,
        "status": "online",
        "ai_provider": "Cloudflare Workers AI",
        "ai_configured": bool(CF_TOKEN and CF_ACCOUNT),
        "video_configured": bool(HF_TOKEN),
        "verified": VERIFIED,
        "time": now()
    }


# ==========================================
# AI CHAT
# ==========================================

@app.post("/chat")
def chat(data: ChatRequest):
    message = data.message or data.prompt or data.text
    answer = ask_ai(message)

    return {
        "status": "success",
        "reply": answer,
        "response": answer,
        "answer": answer,
        "version": APP_VERSION,
        "gender": data.gender
    }


# ==========================================
# UZBEK VOICE ENGINE
# ==========================================

@app.post("/studio/voice")
async def create_voice(data: VoiceRequest):

    if not data.text.strip():
        raise HTTPException(400, "Matn kiriting.")

    if len(data.text) > 10000:
        raise HTTPException(400, "Matn juda uzun.")

    voice = (
        MALE_VOICE
        if data.gender.lower() in ["male", "erkak"]
        else FEMALE_VOICE
    )

    if data.voice in [MALE_VOICE, FEMALE_VOICE]:
        voice = data.voice

    try:
        communicate = edge_tts.Communicate(
            data.text,
            voice
        )

        audio = bytearray()

        async for chunk in communicate.stream():
            if chunk["type"] == "audio":
                audio.extend(chunk["data"])

        if not audio:
            raise ValueError("Empty audio")

        VERIFIED["voice"] = True

        result = encode(bytes(audio))

        return {
            "status": "success",
            "voice": voice,
            "language": "uz-UZ",
            "format": "MP3",
            "audio_base64": result,
            "audio_url": "data:audio/mpeg;base64," + result
        }

    except Exception as error:
        provider_error(error)


@app.get("/studio/voice/status")
def voice_status():
    return {
        "module": "MUZAFFAR AI UZBEK VOICE",
        "version": APP_VERSION,
        "provider": "Microsoft Edge TTS",
        "male_voice": MALE_VOICE,
        "female_voice": FEMALE_VOICE,
        "language": "uz-UZ",
        "format": "MP3",
        "verified": VERIFIED["voice"],
        "status": "configured"
    }


# ==========================================
# AI IMAGE STUDIO
# ==========================================

@app.post("/studio/image")
@app.post("/generate/image")
def generate_image(data: ImageRequest):

    prompt = f"{data.prompt}. {data.style}"

    try:
        response = cloudflare(
            CF_IMAGE_MODEL,
            {"prompt": prompt}
        )

        content_type = response.headers.get(
            "Content-Type", ""
        )

        if "application/json" in content_type:
            result = response.json().get("result", {})
            raw = base64.b64decode(result["image"])
        else:
            raw = response.content

        with Image.open(io.BytesIO(raw)) as image:
            output = io.BytesIO()
            image.convert("RGB").save(
                output, format="PNG"
            )

        image_base64 = encode(output.getvalue())

        VERIFIED["image"] = True

        return {
            "status": "success",
            "format": "PNG",
            "image_base64": image_base64,
            "image_url": (
                "data:image/png;base64," + image_base64
            )
        }

    except HTTPException:
        raise

    except Exception as error:
        provider_error(error)


# ==========================================
# AI PHOTO EDITOR
# ==========================================

@app.post("/studio/image/edit")
def edit_image(data: MotionRequest):

    if not HF_TOKEN:
        raise HTTPException(
            503, "HF_TOKEN sozlanmagan."
        )

    raw = decode_image(data.image_base64)

    model = os.getenv("HF_IMAGE_EDIT_MODEL", "")

    if not model:
        raise HTTPException(
            503,
            "HF_IMAGE_EDIT_MODEL sozlanishi kerak."
        )

    try:
        client = InferenceClient(
            api_key=HF_TOKEN,
            provider="auto",
            timeout=180
        )

        image = client.image_to_image(
            raw,
            prompt=data.prompt,
            model=model
        )

        output = io.BytesIO()
        image.save(output, format="PNG")

        result = encode(output.getvalue())

        return {
            "status": "success",
            "format": "PNG",
            "image_base64": result,
            "image_url": "data:image/png;base64," + result
        }

    except Exception as error:
        provider_error(error)


# ==========================================
# CINEMA & MOTION ENGINE
# ==========================================

def motion_client(provider="auto"):

    if not HF_TOKEN:
        raise HTTPException(
            503, "HF_TOKEN sozlanmagan."
        )

    return InferenceClient(
        provider=provider,
        api_key=HF_TOKEN,
        timeout=300
    )


def video_result(video, mode):

    if not isinstance(video, (bytes, bytearray)):
        raise HTTPException(
            502, "Video ma’lumoti olinmadi."
        )

    if len(video) < 12 or video[4:8] != b"ftyp":
        raise HTTPException(
            502, "MP4 video olinmadi."
        )

    VERIFIED[mode] = True

    result = encode(video)

    return {
        "status": "success",
        "version": APP_VERSION,
        "id": str(uuid.uuid4()),
        "format": "MP4",
        "mode": mode,
        "video_base64": result,
        "video_url": "data:video/mp4;base64," + result
    }


def text_to_video(prompt):

    if not prompt.strip():
        raise HTTPException(400, "Ssenariy kiriting.")

    client = motion_client(HF_VIDEO_PROVIDER)

    try:
        video = client.text_to_video(
            prompt,
            model=HF_VIDEO_MODEL
        )

        return video_result(
            video, "text_to_video"
        )

    except HTTPException:
        raise

    except Exception as error:
        provider_error(error)


# ==========================================
# TEXT TO VIDEO
# ==========================================

@app.post("/studio/video")
@app.post("/generate/video")
def generate_video(data: VideoRequest):

    return text_to_video(
        f"{data.prompt}. {data.style}"
    )


# ==========================================
# IMAGE TO VIDEO
# ==========================================

@app.post("/studio/video/image")
@app.post("/studio/animate")
def animate_image(data: MotionRequest):

    raw = decode_image(data.image_base64)

    client = motion_client(
        HF_IMAGE_VIDEO_PROVIDER
    )

    try:
        video = client.image_to_video(
            raw,
            prompt=data.prompt,
            model=HF_IMAGE_VIDEO_MODEL
        )

        return video_result(
            video, "image_to_video"
        )

    except HTTPException:
        raise

    except Exception as error:
        provider_error(error)


# ==========================================
# AI CINEMA
# ==========================================

@app.post("/studio/cinema")
def cinema(data: VideoRequest):

    prompt = f"""
    Cinematic film scene.
    {data.prompt}
    {data.style}
    Professional cinematography,
    realistic characters,
    natural movement,
    dramatic lighting,
    coherent visual composition.
    """

    return text_to_video(prompt)


# ==========================================
# AI CARTOON
# ==========================================

@app.post("/studio/cartoon")
def cartoon(data: VideoRequest):

    prompt = f"""
    Original high quality 3D animated cartoon.
    {data.prompt}
    {data.style}
    Expressive animated characters,
    colorful environment,
    smooth natural animation,
    cinematic composition.
    """

    return text_to_video(prompt)


# ==========================================
# AI SCRIPT WRITER
# ==========================================

@app.post("/studio/script")
def script(data: ScriptRequest):

    topic = data.prompt or data.topic

    answer = ask_ai(
        f"""
        Quyidagi mavzu bo‘yicha professional
        {data.genre} ssenariysi yoz.

        Mavzu: {topic}

        O‘zbek tilida yoz.
        Sarlavha, qahramonlar, sahnalar,
        dialoglar, kamera tasviri va
        ovoz tavsiflarini kirit.
        """
    )

    return {
        "status": "success",
        "script": answer,
        "text": answer,
        "response": answer
    }


# ==========================================
# EARTH INTELLIGENCE
# ==========================================

@app.post("/earth/analyze")
def earth(data: AnalysisRequest):

    topic = (
        data.prompt or data.topic or data.message
        or "Yer sayyorasi"
    )

    answer = ask_ai(
        f"Yer, ekologiya va global rivojlanish "
        f"nuqtai nazaridan tahlil qil: {topic}"
    )

    return {
        "status": "success",
        "analysis": answer,
        "response": answer
    }


# ==========================================
# FUTURE 2076
# ==========================================

@app.post("/future/analyze")
def future(data: AnalysisRequest):

    topic = (
        data.prompt or data.topic or data.message
        or "Kelajak texnologiyalari"
    )

    answer = ask_ai(
        f"{data.year}-yil uchun {topic} mavzusida "
        "ilmiy asoslangan ehtimoliy prognoz tuz. "
        "Taxmin va faktlarni ajrat."
    )

    return {
        "status": "success",
        "year": data.year,
        "analysis": answer,
        "response": answer
    }


# ==========================================
# PDF GENERATOR
# ==========================================

@app.post("/generate/pdf")
def generate_pdf(data: DocumentRequest):

    output = io.BytesIO()

    pdf = canvas.Canvas(output)

    pdf.setTitle(data.title)
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(40, 800, data.title[:70])

    pdf.setFont("Helvetica", 11)

    import textwrap

    y = 765

    for paragraph in (
        data.content or data.text
    ).splitlines():

        for line in textwrap.wrap(
            paragraph, width=85
        ) or [""]:

            if y < 50:
                pdf.showPage()
                pdf.setFont("Helvetica", 11)
                y = 800

            pdf.drawString(40, y, line)
            y -= 16

    pdf.save()

    return Response(
        content=output.getvalue(),
        media_type="application/pdf",
        headers={
            "Content-Disposition":
                'attachment; filename="muzaffar-ai.pdf"'
        }
    )


# ==========================================
# WORD GENERATOR
# ==========================================

@app.post("/generate/docx")
def generate_word(data: DocumentRequest):

    document = Document()
    document.add_heading(data.title, 0)

    for line in (
        data.content or data.text
    ).splitlines():
        document.add_paragraph(line)

    output = io.BytesIO()
    document.save(output)

    return Response(
        content=output.getvalue(),
        media_type=(
            "application/vnd.openxmlformats-"
            "officedocument.wordprocessingml.document"
        ),
        headers={
            "Content-Disposition":
                'attachment; filename="muzaffar-ai.docx"'
        }
    )


# ==========================================
# EXCEL GENERATOR
# ==========================================

@app.post("/generate/xlsx")
def generate_excel(data: DocumentRequest):

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "MUZAFFAR AI"

    sheet.append([data.title])

    for line in (
        data.content or data.text
    ).splitlines():

        cells = line.split(",")

        safe_cells = [
            "'" + cell
            if cell.startswith(("=", "+", "-", "@"))
            else cell
            for cell in cells
        ]

        sheet.append(safe_cells)

    sheet.column_dimensions["A"].width = 60

    output = io.BytesIO()
    workbook.save(output)

    return Response(
        content=output.getvalue(),
        media_type=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
        headers={
            "Content-Disposition":
                'attachment; filename="muzaffar-ai.xlsx"'
        }
    )


# ==========================================
# MOTION STATUS
# ==========================================

@app.get("/studio/video/status")
@app.get("/studio/motion/status")
def motion_status():

    return {
        "module": "MUZAFFAR AI CINEMA & MOTION",
        "version": APP_VERSION,
        "provider": "Hugging Face",
        "configured": bool(HF_TOKEN),
        "inference_provider": HF_VIDEO_PROVIDER,
        "model": HF_VIDEO_MODEL,
        "image_video_model": HF_IMAGE_VIDEO_MODEL,
        "format": "MP4",
        "text_to_video": VERIFIED["text_to_video"],
        "image_to_video": VERIFIED["image_to_video"],
        "verified": VERIFIED["text_to_video"],
        "cinema_verified": VERIFIED["text_to_video"],
        "cartoon_verified": VERIFIED["text_to_video"],
        "endpoints": {
            "video": "/studio/video",
            "animate": "/studio/animate",
            "cinema": "/studio/cinema",
            "cartoon": "/studio/cartoon"
        },
        "status": (
            "verified"
            if VERIFIED["text_to_video"]
            else "configured_not_verified"
            if HF_TOKEN
            else "not_configured"
        )
    }


# ==========================================
# STUDIO STATUS
# ==========================================

@app.get("/studio/status")
def studio_status():

    return {
        "name": "MUZAFFAR AI STUDIO",
        "version": APP_VERSION,
        "edition": EDITION,
        "image_generation": bool(CF_TOKEN and CF_ACCOUNT),
        "image_editing": bool(
            HF_TOKEN and os.getenv("HF_IMAGE_EDIT_MODEL")
        ),
        "video_generation": VERIFIED["text_to_video"],
        "image_to_video": VERIFIED["image_to_video"],
        "cinema": VERIFIED["text_to_video"],
        "cartoon": VERIFIED["text_to_video"],
        "uzbek_voice": True,
        "voice_verified": VERIFIED["voice"],
        "automatic_dubbing": False,
        "full_movie_assembly": False,
        "video_format": "MP4",
        "audio_format": "MP3",
        "status": "online"
    }


# ==========================================
# SERVER
# ==========================================

if __name__ == "__main__":

    import uvicorn

    uvicorn.run(
        app,
        host="0.0.0.0",
        port=int(os.getenv("PORT", "10000"))
    )
