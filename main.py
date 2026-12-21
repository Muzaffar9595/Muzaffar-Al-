
"""
MUZAFFAR AI 15.0.0
LIVE HUMAN FUTURE EDITION
"""

from __future__ import annotations

import os
import io
import json
import base64
import logging

import requests
import edge_tts

from PIL import Image
from fastapi import FastAPI, File, Form, UploadFile, HTTPException
from fastapi.responses import Response
from fastapi.middleware.cors import CORSMiddleware
from starlette.concurrency import run_in_threadpool
from pydantic import BaseModel, Field

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4
from xml.sax.saxutils import escape


# ==========================================
# PLATFORM CONFIGURATION
# ==========================================

NAME = "MUZAFFAR AI"
VERSION = "15.0.0"
EDITION = "LIVE HUMAN FUTURE EDITION"

OWNER = "Muhammadiev Muzaffar Yuldoshivech"

SLOGAN = (
    "MUZAFFAR AI — Bugunning aqli, "
    "kelajakning imkoniyati!"
)

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("muzaffar-ai")

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "")

GROQ_CHAT_MODEL = os.getenv(
    "GROQ_CHAT_MODEL",
    "openai/gpt-oss-120b"
)

GROQ_STT_MODEL = os.getenv(
    "GROQ_STT_MODEL",
    "whisper-large-v3"
)

CLOUDFLARE_ACCOUNT_ID = os.getenv(
    "CLOUDFLARE_ACCOUNT_ID", ""
)

CLOUDFLARE_API_TOKEN = os.getenv(
    "CLOUDFLARE_API_TOKEN", ""
)

CLOUDFLARE_IMAGE_MODEL = os.getenv(
    "CLOUDFLARE_IMAGE_MODEL",
    "@cf/black-forest-labs/flux-1-schnell"
)

FRONTEND_URL = os.getenv(
    "FRONTEND_URL",
    "https://muzaffar9595.github.io/Muzaffar-Al-"
).rstrip("/")

MALE_AVATAR_URL = os.getenv(
    "MALE_AVATAR_URL",
    FRONTEND_URL + "/male-avatar.mp4"
)

FEMALE_AVATAR_URL = os.getenv(
    "FEMALE_AVATAR_URL", ""
)

VOICES = {
    "male": "uz-UZ-SardorNeural",
    "female": "uz-UZ-MadinaNeural"
}

SERVICES = {
    "chat": "AI yordamchi",
    "image": "Image Studio",
    "pdf": "PDF Studio",
    "docx": "Word Studio",
    "xlsx": "Excel Studio",
    "voice": "Ovoz laboratoriyasi",
    "robotics": "Robototexnika",
    "cosmic": "Koinot",
    "science": "Ilm-fan",
    "earth": "Yer sayyorasi",
    "future": "Kelajak 2076",
    "fantasy": "Fantastika",
    "script": "Video Studio",
    "business": "Biznes",
    "education": "Ta'lim",
    "translation": "Tarjimon",
    "code": "Dasturlash",
    "career": "Karyera",
    "travel": "Sayohat"
}

LABS = {
    "robotics",
    "cosmic",
    "science",
    "earth",
    "future",
    "fantasy"
}

app = FastAPI(
    title=NAME,
    version=VERSION,
    description=EDITION
)

origins = os.getenv(
    "ALLOWED_ORIGINS",
    "https://muzaffar9595.github.io"
).split(",")

app.add_middleware(
    CORSMiddleware,
    allow_origins=[x.strip() for x in origins],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"]
)


# ==========================================
# REQUEST MODELS
# ==========================================

class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=20000)
    language: str = "uz"
    mode: str = "assistant"
    voice: str = "female"
    history: list = Field(default_factory=list)


class ImageRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=4000)
    style: str = "realistic"
    width: int = 1024
    height: int = 1024


class VoiceRequest(BaseModel):
    text: str = Field(min_length=1, max_length=12000)
    voice: str = "female"
    rate: int = 0


class DocumentRequest(BaseModel):
    title: str = Field(default=NAME, max_length=300)
    content: str = Field(default="", max_length=100000)
    author: str = Field(default="", max_length=300)
    include_logo_text: bool = True


class ExcelRequest(BaseModel):
    title: str = NAME
    headers: list = Field(default_factory=list)
    rows: list = Field(default_factory=list)
    sheet_name: str = "Jadval"


class LabRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=20000)
    language: str = "uz"


# ==========================================
# AVATAR ENGINE
# ==========================================

def normalize_voice(voice):
    if str(voice).lower() in (
        "male",
        "erkak",
        "sardor",
        "uz-uz-sardorneural"
    ):
        return "male"

    return "female"


def avatar_info(voice):

    gender = normalize_voice(voice)

    return {
        "gender": gender,
        "name": "Sardor" if gender == "male" else "Madina",
        "voice": VOICES[gender],
        "image_url": FRONTEND_URL + (
            "/sardor.png" if gender == "male"
            else "/madina.png"
        ),
        "video_url": (
            MALE_AVATAR_URL if gender == "male"
            else FEMALE_AVATAR_URL
        ),
        "live_avatar": False,
        "lip_sync": False
    }


@app.get("/avatars")
def avatars():

    return {
        "male": avatar_info("male"),
        "female": avatar_info("female"),
        "version": VERSION
    }


# ==========================================
# SERVER STATUS
# ==========================================

@app.get("/")
def home():

    return {
        "status": "online",
        "name": NAME,
        "version": VERSION,
        "edition": EDITION,
        "owner": OWNER,
        "slogan": SLOGAN
    }


@app.get("/health")
def health():

    return {
        "status": "online",
        "name": NAME,
        "version": VERSION,
        "edition": EDITION,
        "language": "uz",
        "services_count": len(SERVICES),

        "providers": {
            "groq_chat": bool(GROQ_API_KEY),
            "cloudflare_image": bool(
                CLOUDFLARE_ACCOUNT_ID
                and CLOUDFLARE_API_TOKEN
            ),
            "uzbek_image_prompt": bool(GROQ_API_KEY),
            "speech_to_text": bool(GROQ_API_KEY),
            "text_to_speech": True,
            "pdf": True,
            "docx": True,
            "xlsx": True
        },

        "models": {
            "groq_chat": GROQ_CHAT_MODEL,
            "groq_stt": GROQ_STT_MODEL,
            "cloudflare_image": CLOUDFLARE_IMAGE_MODEL
        },

        "studio": {
            "live_avatar": False,
            "lip_sync": False,
            "video_generation": False,
            "video_script": True
        }
    }


@app.get("/services")
def services():

    return {
        "count": len(SERVICES),
        "services": [
            {"id": key, "name": value}
            for key, value in SERVICES.items()
        ]
    }


# ==========================================
# ARTIFICIAL INTELLIGENCE CORE
# ==========================================

SYSTEM_PROMPT = f"""
Sen MUZAFFAR AI 15.0 professional
sun'iy intellekt yordamchisisan.

Platforma: {NAME}
Versiya: {VERSION}
Nashr: {EDITION}

Loyiha rahbari:
{OWNER}

Tug'ilgan sanasi:
1995-yil 5-may.

Tug'ilgan joyi:
O'zbekiston, Surxondaryo viloyati,
Uzun tumani.

Platforma shiori:
{SLOGAN}

O'zbek tilida tabiiy, savodli va
professional javob ber.

Sardor va Madina bir xil bilimga ega
virtual yordamchilardir.

Platforma rahbari bilan asosiy AI
modelining ishlab chiqaruvchisini
chalkashtirma.

Tasdiqlanmagan ma'lumotlarni to'qima.
Kelajak taxminlarini fakt sifatida aytma.
Jonli internet ma'lumotlari mavjud
bo'lmasa, buni ochiq ayt.

Foydalanuvchiga foydali, tushunarli
va xavfsiz yordam ko'rsat.
"""

MODE_PROMPTS = {
    "robotics": "Robototexnika va avtomatlashtirish mutaxassisi.",
    "cosmic": "Astronomiya va koinot bo'yicha ilmiy yordamchi.",
    "science": "Ilm-fan va zamonaviy texnologiyalar yordamchisi.",
    "earth": "Geografiya, ekologiya va Yer sayyorasi yordamchisi.",
    "future": "2076-yil uchun ehtimoliy kelajak ssenariylarini yarat.",
    "fantasy": "Ijodiy fantastik olamlar va hikoyalar yarat.",
    "business": "Biznes rejalari va iqtisodiy tushunchalarni tushuntir.",
    "education": "Professional ta'lim yordamchisi sifatida ishlagin.",
    "translation": "Matnlarni mazmunini saqlagan holda tarjima qil.",
    "code": "Dasturlash va IT bo'yicha yordam ber.",
    "career": "Kasb, ish va karyera bo'yicha yordam ber.",
    "travel": "Sayohat rejalari va geografik ma'lumotlar ber.",
    "script": "Professional kino va video ssenariylarini yoz."
}


def groq_request(messages, max_tokens=3000):

    if not GROQ_API_KEY:
        raise HTTPException(
            503,
            "GROQ_API_KEY sozlanmagan."
        )

    try:
        r = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",

            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}",
                "Content-Type": "application/json"
            },

            json={
                "model": GROQ_CHAT_MODEL,
                "messages": messages,
                "temperature": 0.6,
                "max_completion_tokens": max_tokens
            },

            timeout=90
        )

    except requests.RequestException:

        raise HTTPException(
            502,
            "Groq serveriga ulanib bo'lmadi."
        )

    if not r.ok:

        logger.warning("Groq HTTP %s", r.status_code)

        raise HTTPException(
            429 if r.status_code == 429 else 502,
            f"Groq AI xatosi: {r.status_code}"
        )

    try:
        answer = r.json()["choices"][0]["message"]["content"]

        if not isinstance(answer, str) or not answer.strip():
            raise ValueError("Empty response")

        return answer.strip()

    except (ValueError, KeyError, IndexError, TypeError):

        raise HTTPException(
            502,
            "AI javobini o'qib bo'lmadi."
        )


def generate_answer(
    message,
    mode="assistant",
    history=None,
    language="uz"
):

    instruction = MODE_PROMPTS.get(mode, "")

    messages = [{
        "role": "system",
        "content": (
            SYSTEM_PROMPT
            + "\nTil: " + language
            + "\n" + instruction
        )
    }]

    for item in (history or [])[-16:]:

        if not isinstance(item, dict):
            continue

        role = item.get("role")
        content = item.get("content")

        if role in ("user", "assistant") and isinstance(content, str):

            messages.append({
                "role": role,
                "content": content[:12000]
            })

    messages.append({
        "role": "user",
        "content": message
    })

    return groq_request(messages)


@app.post("/chat")
def chat(data: ChatRequest):

    answer = generate_answer(
        data.message,
        data.mode,
        data.history,
        data.language
    )

    return {
        "success": True,
        "answer": answer,
        "avatar": avatar_info(data.voice),
        "version": VERSION
    }


# ==========================================
# PROFESSIONAL IMAGE STUDIO
# ==========================================

STYLES = {
    "realistic": "photorealistic, natural lighting",
    "cinematic": "cinematic, dramatic lighting",
    "fantasy": "fantasy, magical atmosphere",
    "futuristic": "futuristic, advanced technology",
    "historical": "historical, authentic period details",
    "3d": "professional 3D render",
    "digital art": "professional digital artwork",
    "anime": "anime illustration",
    "cartoon": "colorful cartoon illustration"
}


def enhance_prompt(prompt, style):

    style_text = STYLES.get(
        style.lower(),
        style[:100]
    )

    try:
        translated = groq_request(
            [
                {
                    "role": "system",
                    "content": (
                        "Translate the user's description into "
                        "a detailed English image generation prompt. "
                        "Preserve the original meaning. "
                        "Return only the image prompt."
                    )
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            max_tokens=700
        )

    except HTTPException:
        translated = prompt

    return (
        f"{translated}, {style_text}, "
        "professional composition, high detail"
    )[:2048]


@app.post("/studio/prompt")
def studio_prompt(data: ImageRequest):

    return {
        "success": True,
        "original_prompt": data.prompt,
        "enhanced_prompt": enhance_prompt(
            data.prompt,
            data.style
        )
    }


@app.post("/studio/image")
def studio_image(data: ImageRequest):

    if not CLOUDFLARE_ACCOUNT_ID or not CLOUDFLARE_API_TOKEN:

        raise HTTPException(
            503,
            "Cloudflare Account ID yoki API Token sozlanmagan."
        )

    prompt = enhance_prompt(
        data.prompt,
        data.style
    )

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        f"{CLOUDFLARE_ACCOUNT_ID}/ai/run/"
        f"{CLOUDFLARE_IMAGE_MODEL}"
    )

    payload = {
        "prompt": prompt,
        "steps": 4
    }

    try:
        r = requests.post(
            url,

            headers={
                "Authorization": (
                    f"Bearer {CLOUDFLARE_API_TOKEN}"
                ),
                "Content-Type": "application/json"
            },

            json=payload,
            timeout=120
        )

    except requests.RequestException:

        raise HTTPException(
            502,
            "Cloudflare serveriga ulanib bo'lmadi."
        )

    if not r.ok:

        error = ""

        try:
            errors = r.json().get("errors", [])

            error = "; ".join(
                str(item.get("message", ""))
                for item in errors
                if isinstance(item, dict)
            )[:500]

        except ValueError:
            pass

        logger.warning(
            "Cloudflare HTTP %s",
            r.status_code
        )

        raise HTTPException(
            429 if r.status_code == 429 else 502,
            f"Cloudflare xatosi: {r.status_code}. {error}"
        )

    try:
        content_type = r.headers.get(
            "Content-Type", ""
        ).lower()

        if "json" in content_type:

            data_json = r.json()

            image_data = data_json.get("result", {})

            if isinstance(image_data, dict):
                image_data = image_data.get("image", "")

            if not isinstance(image_data, str):
                raise ValueError("Invalid image response")

            if image_data.startswith("data:"):
                image_data = image_data.split(",", 1)[1]

            raw = base64.b64decode(image_data)

        else:
            raw = r.content

        with Image.open(io.BytesIO(raw)) as image:

            output = io.BytesIO()

            image.convert("RGB").save(
                output,
                format="PNG"
            )

        return Response(
            content=output.getvalue(),
            media_type="image/png",
            headers={
                "Cache-Control": "no-store"
            }
        )

    except Exception:

        raise HTTPException(
            502,
            "Cloudflare qaytargan rasmni o'qib bo'lmadi."
        )


# ==========================================
# NATURAL UZBEK VOICE ENGINE
# ==========================================

async def create_audio(
    text,
    voice="female",
    rate=0
):

    gender = normalize_voice(voice)

    rate = max(-50, min(50, rate))

    speaker = edge_tts.Communicate(
        text=text[:12000],
        voice=VOICES[gender],
        rate=f"{rate:+d}%"
    )

    audio = bytearray()

    async for chunk in speaker.stream():

        if chunk["type"] == "audio":
            audio.extend(chunk["data"])

    if not audio:
        raise RuntimeError("Audio is empty")

    return bytes(audio)


@app.post("/voice/speak")
async def voice_speak(data: VoiceRequest):

    try:
        audio = await create_audio(
            data.text,
            data.voice,
            data.rate
        )

        return Response(
            content=audio,
            media_type="audio/mpeg",
            headers={
                "Cache-Control": "no-store"
            }
        )

    except Exception:

        logger.exception("Voice generation failed")

        raise HTTPException(
            502,
            "Ovoz yaratishda xatolik yuz berdi."
        )


# ==========================================
# SPEECH TO TEXT
# ==========================================

def transcribe_audio(
    raw,
    filename,
    language="uz"
):

    if not GROQ_API_KEY:

        raise HTTPException(
            503,
            "GROQ_API_KEY sozlanmagan."
        )

    if not raw:
        raise HTTPException(
            400,
            "Audio fayl bo'sh."
        )

    if len(raw) > 20 * 1024 * 1024:

        raise HTTPException(
            413,
            "Audio hajmi 20 MB dan oshmasligi kerak."
        )

    try:
        r = requests.post(
            "https://api.groq.com/openai/v1/audio/transcriptions",

            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}"
            },

            files={
                "file": (filename, raw)
            },

            data={
                "model": GROQ_STT_MODEL,
                "language": language,
                "response_format": "json"
            },

            timeout=120
        )

    except requests.RequestException:

        raise HTTPException(
            502,
            "Nutqni aniqlash serveriga ulanib bo'lmadi."
        )

    if not r.ok:

        raise HTTPException(
            429 if r.status_code == 429 else 502,
            f"Nutqni aniqlash xatosi: {r.status_code}"
        )

    try:
        text = r.json().get("text", "").strip()

    except (ValueError, AttributeError):

        raise HTTPException(
            502,
            "Audio javobini o'qib bo'lmadi."
        )

    if not text:

        raise HTTPException(
            400,
            "Nutq aniqlanmadi. Qayta urinib ko'ring."
        )

    return text


async def read_audio(file):

    try:
        raw = await file.read(
            20 * 1024 * 1024 + 1
        )

        if len(raw) > 20 * 1024 * 1024:

            raise HTTPException(
                413,
                "Audio hajmi 20 MB dan oshmasin."
            )

        return raw

    finally:
        await file.close()


@app.post("/voice/transcribe")
async def voice_transcribe(
    file: UploadFile = File(...),
    language: str = Form("uz")
):

    filename = file.filename or "recording.webm"

    raw = await read_audio(file)

    text = await run_in_threadpool(
        transcribe_audio,
        raw,
        filename,
        language
    )

    return {
        "success": True,
        "text": text,
        "language": language
    }


# ==========================================
# LIVE VOICE CONVERSATION
# ==========================================

@app.post("/voice/conversation")
async def voice_conversation(
    file: UploadFile = File(...),
    voice: str = Form("female"),
    language: str = Form("uz"),
    history: str = Form("[]")
):

    filename = file.filename or "recording.webm"

    raw = await read_audio(file)

    user_text = await run_in_threadpool(
        transcribe_audio,
        raw,
        filename,
        language
    )

    try:
        chat_history = json.loads(history)

        if not isinstance(chat_history, list):
            chat_history = []

    except (ValueError, TypeError):
        chat_history = []

    answer = await run_in_threadpool(
        generate_answer,
        user_text,
        "assistant",
        chat_history,
        language
    )

    audio_base64 = ""
    audio_error = ""

    try:
        audio = await create_audio(
            answer,
            voice
        )

        audio_base64 = base64.b64encode(
            audio
        ).decode("utf-8")

    except Exception:

        logger.exception("Conversation audio failed")

        audio_error = (
            "Matnli javob tayyor, ammo ovoz yaratilmadi."
        )

    return {
        "success": True,
        "user_text": user_text,
        "answer": answer,
        "audio_base64": audio_base64,
        "audio_type": "audio/mpeg",
        "audio_error": audio_error,
        "avatar": avatar_info(voice),
        "version": VERSION
    }


# ==========================================
# DOCUMENT STUDIO
# ==========================================

def file_response(content, filename, media_type):

    return Response(
        content=content,
        media_type=media_type,
        headers={
            "Content-Disposition": (
                f'attachment; filename="{filename}"'
            ),
            "Cache-Control": "no-store"
        }
    )


@app.post("/documents/pdf")
def create_pdf(data: DocumentRequest):

    output = io.BytesIO()

    pdf = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=45,
        leftMargin=45,
        topMargin=45,
        bottomMargin=45
    )

    styles = getSampleStyleSheet()

    story = []

    if data.include_logo_text:

        story.append(
            Paragraph(
                "MUZAFFAR AI 15.0",
                styles["Heading2"]
            )
        )

        story.append(Spacer(1, 12))

    story.append(
        Paragraph(
            escape(data.title),
            styles["Title"]
        )
    )

    story.append(Spacer(1, 15))

    if data.author:

        story.append(
            Paragraph(
                "Muallif: " + escape(data.author),
                styles["Normal"]
            )
        )

        story.append(Spacer(1, 15))

    for line in data.content.splitlines():

        story.append(
            Paragraph(
                escape(line) if line.strip() else " ",
                styles["BodyText"]
            )
        )

        story.append(Spacer(1, 7))

    pdf.build(story)

    return file_response(
        output.getvalue(),
        "muzaffar-ai.pdf",
        "application/pdf"
    )


@app.post("/documents/docx")
def create_docx(data: DocumentRequest):

    document = Document()

    document.core_properties.author = (
        data.author or NAME
    )

    document.core_properties.title = data.title

    if data.include_logo_text:

        document.add_heading(
            "MUZAFFAR AI 15.0",
            level=2
        )

    document.add_heading(
        data.title,
        level=1
    )

    if data.author:

        document.add_paragraph(
            "Muallif: " + data.author
        )

    for line in data.content.splitlines():
        document.add_paragraph(line)

    output = io.BytesIO()

    document.save(output)

    return file_response(
        output.getvalue(),
        "muzaffar-ai.docx",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


# ==========================================
# EXCEL STUDIO
# ==========================================

def safe_cell(value):

    if value is None:
        return ""

    if isinstance(value, (int, float, bool)):
        return value

    text = str(value)[:32767]

    if text.startswith(("=", "+", "-", "@")):
        return "'" + text

    return text


@app.post("/documents/xlsx")
def create_excel(data: ExcelRequest):

    if len(data.headers) > 100:

        raise HTTPException(
            400,
            "Ustunlar soni 100 dan oshmasin."
        )

    if len(data.rows) > 10000:

        raise HTTPException(
            400,
            "Qatorlar soni 10000 dan oshmasin."
        )

    workbook = Workbook()

    sheet = workbook.active

    name = data.sheet_name

    for char in '[]:*?/\\':
        name = name.replace(char, "")

    sheet.title = name[:31] or "Jadval"

    workbook.properties.title = data.title

    workbook.properties.creator = NAME

    if data.headers:

        sheet.append([
            safe_cell(value)
            for value in data.headers
        ])

        for cell in sheet[1]:

            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="17365D"
            )

            cell.font = Font(
                color="FFFFFF",
                bold=True
            )

            cell.alignment = Alignment(
                horizontal="center"
            )

        sheet.freeze_panes = "A2"

    for row in data.rows:

        if not isinstance(row, list):
            continue

        sheet.append([
            safe_cell(value)
            for value in row[:100]
        ])

    for column in sheet.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        letter = get_column_letter(
            column[0].column
        )

        sheet.column_dimensions[letter].width = min(
            max(max_length + 4, 12),
            55
        )

    output = io.BytesIO()

    workbook.save(output)

    return file_response(
        output.getvalue(),
        "muzaffar-ai.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================================
# FUTURE SCIENCE LABORATORIES
# ==========================================

@app.post("/labs/{lab}")
def run_lab(lab: str, data: LabRequest):

    if lab not in LABS:

        raise HTTPException(
            404,
            "Bunday laboratoriya mavjud emas."
        )

    answer = generate_answer(
        data.prompt,
        lab,
        [],
        data.language
    )

    return {
        "success": True,
        "lab": lab,
        "answer": answer,
        "version": VERSION
    }


# ==========================================
# VIDEO AND CINEMA STUDIO
# ==========================================

@app.post("/studio/script")
@app.post("/studio/video-script")
def create_script(data: LabRequest):

    prompt = (
        "Quyidagi mavzu asosida professional video "
        "yoki kino ssenariysi yoz.\n"
        "Sarlavha, janr, qahramonlar, sahnalar, "
        "dialoglar, kamera tasviri va yakun "
        "bo'limlarini kirit.\n\n"
        + data.prompt
    )

    script = generate_answer(
        prompt,
        "script",
        [],
        data.language
    )

    return {
        "success": True,
        "script": script,
        "answer": script,
        "video_generated": False,
        "version": VERSION
    }


# ==========================================
# START SERVER
# ==========================================

if __name__ == "__main__":

    import uvicorn

    uvicorn.run(
        app,
        host="0.0.0.0",
        port=int(os.getenv("PORT", "10000"))
    )
