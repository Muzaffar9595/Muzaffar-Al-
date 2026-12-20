"""
MUZAFFAR AI 11.0 — ULTIMATE FUTURE EDITION
FastAPI backend.

Providers:
- Groq: chat and speech transcription
- Cloudflare Workers AI FLUX.1 Schnell: image generation
- edge-tts: text-to-speech
- ReportLab / python-docx / openpyxl: document generation

Render environment variables:
GROQ_API_KEY
CLOUDFLARE_ACCOUNT_ID
CLOUDFLARE_API_TOKEN

Optional:
GROQ_CHAT_MODEL=llama-3.3-70b-versatile
GROQ_STT_MODEL=whisper-large-v3-turbo
CLOUDFLARE_IMAGE_MODEL=@cf/black-forest-labs/flux-1-schnell
CLOUDFLARE_IMAGE_STEPS=8
ALLOWED_ORIGINS=https://muzaffar9595.github.io
"""

from __future__ import annotations

import base64
import binascii
import html
import io
import logging
import os
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Optional

import requests
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from pydantic import BaseModel, Field

# Optional integrations: the API can still start if a document/TTS package is absent.
try:
    import edge_tts
except Exception:
    edge_tts = None

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
except Exception:
    Document = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except Exception:
    Workbook = None

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
except Exception:
    SimpleDocTemplate = None


# ---------------------------------------------------------------------------
# Application configuration
# ---------------------------------------------------------------------------

APP_NAME = "MUZAFFAR AI"
VERSION = "11.0.1"
EDITION = "ULTIMATE FUTURE EDITION"
OWNER = "Muhammadiev Muzaffar Yuldoshivech"

logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
log = logging.getLogger("muzaffar-ai")

app = FastAPI(
    title=f"{APP_NAME} {VERSION}",
    description="Uzbek-first modular AI assistant backend",
    version=VERSION,
    docs_url="/docs" if os.getenv("ENABLE_API_DOCS", "true").lower() == "true" else None,
    redoc_url=None,
)

default_origins = (
    "https://muzaffar9595.github.io,"
    "https://muzaffar9595.github.io/Muzaffar-Al-,"
    "http://localhost:3000,"
    "http://127.0.0.1:5500"
)
allowed_origins = [
    origin.strip()
    for origin in os.getenv("ALLOWED_ORIGINS", default_origins).split(",")
    if origin.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization"],
)

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_CHAT_MODEL = os.getenv(
    "GROQ_CHAT_MODEL", "llama-3.3-70b-versatile"
).strip()
GROQ_STT_MODEL = os.getenv(
    "GROQ_STT_MODEL", "whisper-large-v3-turbo"
).strip()

CLOUDFLARE_ACCOUNT_ID = os.getenv("CLOUDFLARE_ACCOUNT_ID", "").strip()
CLOUDFLARE_API_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN", "").strip()
CLOUDFLARE_IMAGE_MODEL = os.getenv(
    "CLOUDFLARE_IMAGE_MODEL",
    "@cf/black-forest-labs/flux-1-schnell",
).strip()
CLOUDFLARE_IMAGE_STEPS = min(
    8, max(1, int(os.getenv("CLOUDFLARE_IMAGE_STEPS", "8")))
)

MAX_TEXT_CHARS = min(30000, max(1000, int(os.getenv("MAX_TEXT_CHARS", "12000"))))
MAX_UPLOAD_MB = min(50, max(1, int(os.getenv("MAX_UPLOAD_MB", "18"))))
REQUEST_TIMEOUT = min(180, max(15, int(os.getenv("AI_REQUEST_TIMEOUT", "90"))))

SYSTEM_PROMPT = f"""
You are {APP_NAME} 11.0, a professional Uzbek-first multilingual AI assistant.
Project leader: {OWNER}.
Reply in the language used by the user. Be accurate, useful, respectful and clear.
Do not invent current facts, sources, live data, or completed actions.
Clearly label forecasts as forecasts and distinguish engineering facts from concepts.
For image prompts, preserve the requested subject, location, architecture and composition.
Never claim to have generated an image, video, document or performed an action unless
the relevant endpoint actually returned success.
"""


# ---------------------------------------------------------------------------
# Request models
# ---------------------------------------------------------------------------

class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=MAX_TEXT_CHARS)
    history: list[dict[str, str]] = Field(default_factory=list, max_length=30)
    language: str = "uz"
    mode: str = "assistant"


class ImageRequest(BaseModel):
    prompt: str = Field(min_length=3, max_length=4000)
    negative_prompt: Optional[str] = Field(default=None, max_length=1500)
    # Kept for frontend compatibility. FLUX.1 Schnell on Workers AI does not
    # accept width/height; these values are not sent to Cloudflare.
    width: int = Field(default=1024, ge=256, le=2048)
    height: int = Field(default=1024, ge=256, le=2048)
    style: str = Field(default="photorealistic", max_length=100)
    location_type: Optional[str] = Field(default=None, max_length=150)


class SpeechRequest(BaseModel):
    text: str = Field(min_length=1, max_length=5000)
    voice: str = "uz-UZ-MadinaNeural"
    rate: str = "+0%"


class DocumentRequest(BaseModel):
    title: str = Field(min_length=1, max_length=180)
    content: str = Field(min_length=1, max_length=50000)
    filename: Optional[str] = None
    author: str = "MUZAFFAR AI"
    include_logo_text: bool = True


class SpreadsheetRequest(BaseModel):
    title: str = Field(min_length=1, max_length=180)
    headers: list[str] = Field(min_length=1, max_length=30)
    rows: list[list[Any]] = Field(default_factory=list, max_length=2000)
    sheet_name: str = "Hisobot"


class LabRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=5000)
    language: str = "uz"


# ---------------------------------------------------------------------------
# Shared helpers
# ---------------------------------------------------------------------------

def safe_filename(name: Optional[str], fallback: str) -> str:
    raw = name or fallback
    raw = re.sub(r"[^A-Za-z0-9._-]+", "_", raw).strip("._")
    return (raw[:90] or fallback)


def check_upload_size(data: bytes) -> None:
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(
            status_code=413,
            detail=f"Fayl hajmi {MAX_UPLOAD_MB} MB dan oshmasligi kerak.",
        )


def paragraphs_from_text(value: str) -> list[str]:
    return [line.strip() for line in value.splitlines() if line.strip()]


def groq_chat(messages: list[dict[str, str]], temperature: float = 0.65) -> str:
    if not GROQ_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="GROQ_API_KEY sozlanmagan. Render Environment bo'limini tekshiring.",
        )

    payload = {
        "model": GROQ_CHAT_MODEL,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": 1800,
    }

    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {GROQ_API_KEY}",
                "Content-Type": "application/json",
            },
            json=payload,
            timeout=REQUEST_TIMEOUT,
        )
    except requests.RequestException as exc:
        log.exception("Groq connection failed")
        raise HTTPException(
            status_code=502,
            detail="Groq AI serveriga ulanib bo'lmadi.",
        ) from exc

    if response.status_code >= 400:
        log.error("Groq error %s: %s", response.status_code, response.text[:1200])
        raise HTTPException(
            status_code=502,
            detail=f"Groq AI provayderida xatolik ({response.status_code}).",
        )

    try:
        data = response.json()
        answer = data["choices"][0]["message"]["content"]
        if not isinstance(answer, str) or not answer.strip():
            raise ValueError("Empty AI response")
        return answer.strip()
    except (ValueError, KeyError, IndexError, TypeError) as exc:
        log.exception("Unexpected Groq response")
        raise HTTPException(
            status_code=502,
            detail="Groq xizmatidan noto'g'ri javob keldi.",
        ) from exc


def build_image_prompt(req: ImageRequest) -> str:
    parts = [
        req.prompt.strip(),
        f"Visual style: {req.style}.",
        "Follow the requested subject, setting and composition exactly.",
        "Preserve recognizable city architecture, landmarks, roads, skyline and urban density when specified.",
        "Do not substitute a requested city with a village, farm or countryside.",
        "Professional visual quality, coherent perspective, realistic materials, precise details and cinematic lighting.",
    ]
    if req.location_type:
        parts.append(f"Required environment: {req.location_type}.")
    if req.negative_prompt:
        parts.append(f"Avoid these elements: {req.negative_prompt}.")
    # Cloudflare FLUX.1 Schnell prompt limit is 2048 characters.
    return " ".join(parts)[:2048]


def cloudflare_image(prompt: str) -> bytes:
    if not CLOUDFLARE_ACCOUNT_ID or not CLOUDFLARE_API_TOKEN:
        raise HTTPException(
            status_code=503,
            detail="Cloudflare Account ID yoki API Token sozlanmagan.",
        )

    url = (
        "https://api.cloudflare.com/client/v4/accounts/"
        f"{CLOUDFLARE_ACCOUNT_ID}/ai/run/{CLOUDFLARE_IMAGE_MODEL}"
    )

    # FLUX.1 Schnell accepts prompt and steps. Do NOT send width, height,
    # seed, guidance or negative_prompt to this model.
    payload = {
        "prompt": prompt[:2048],
        "steps": CLOUDFLARE_IMAGE_STEPS,
    }

    try:
        response = requests.post(
            url,
            headers={
                "Authorization": f"Bearer {CLOUDFLARE_API_TOKEN}",
                "Content-Type": "application/json",
            },
            json=payload,
            timeout=180,
        )
    except requests.RequestException as exc:
        log.exception("Cloudflare image connection failed")
        raise HTTPException(
            status_code=502,
            detail="Cloudflare rasm serveriga ulanib bo'lmadi.",
        ) from exc

    if response.status_code >= 400:
        log.error(
            "Cloudflare image error %s: %s",
            response.status_code,
            response.text[:1500],
        )
        raise HTTPException(
            status_code=502,
            detail=f"Cloudflare rasm xatosi ({response.status_code}). API token ruxsatlari va modelni tekshiring.",
        )

    content_type = response.headers.get("content-type", "").lower()

    # Some API configurations may return image bytes directly.
    if content_type.startswith("image/"):
        if not response.content:
            raise HTTPException(502, "Cloudflare bo'sh rasm qaytardi.")
        return response.content

    # Workers AI REST API normally returns JSON with result.image in base64.
    try:
        body = response.json()
        if body.get("success") is False:
            log.error("Cloudflare reported failure: %s", str(body)[:1200])
            raise HTTPException(502, "Cloudflare rasm yaratishni rad etdi.")

        result = body.get("result") or {}
        encoded_image = result.get("image") if isinstance(result, dict) else None
        if not encoded_image or not isinstance(encoded_image, str):
            raise ValueError("Missing result.image")

        image_bytes = base64.b64decode(encoded_image, validate=True)
        if not image_bytes:
            raise ValueError("Decoded image is empty")
        return image_bytes

    except HTTPException:
        raise
    except (ValueError, TypeError, binascii.Error) as exc:
        log.exception("Could not decode Cloudflare image response")
        raise HTTPException(
            status_code=502,
            detail="Cloudflare javobidan rasmni o'qib bo'lmadi.",
        ) from exc


def lab_answer(role_instruction: str, prompt: str) -> str:
    return groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT + "\n\n" + role_instruction},
        {"role": "user", "content": prompt},
    ])


# ---------------------------------------------------------------------------
# Core routes
# ---------------------------------------------------------------------------

@app.get("/")
def root():
    return {
        "name": APP_NAME,
        "version": VERSION,
        "edition": EDITION,
        "owner": OWNER,
        "status": "online",
        "message": "MUZAFFAR AI backend ishlayapti.",
        "health": "/health",
        "docs": "/docs" if app.docs_url else None,
    }


@app.get("/health")
def health():
    return {
        "status": "online",
        "name": APP_NAME,
        "version": VERSION,
        "edition": EDITION,
        "providers": {
            "groq_chat": bool(GROQ_API_KEY),
            "cloudflare_image": bool(CLOUDFLARE_ACCOUNT_ID and CLOUDFLARE_API_TOKEN),
            "speech_to_text": bool(GROQ_API_KEY),
            "text_to_speech": edge_tts is not None,
            "pdf": SimpleDocTemplate is not None,
            "docx": Document is not None,
            "xlsx": Workbook is not None,
        },
        "models": {
            "groq_chat": GROQ_CHAT_MODEL,
            "groq_transcription": GROQ_STT_MODEL,
            "cloudflare_image": CLOUDFLARE_IMAGE_MODEL,
            "cloudflare_steps": CLOUDFLARE_IMAGE_STEPS,
        },
        "timestamp": datetime.now(timezone.utc).isoformat(),
    }


@app.post("/chat")
def chat(req: ChatRequest):
    history: list[dict[str, str]] = []
    for item in req.history[-20:]:
        role = item.get("role", "")
        content = item.get("content", "")
        if role in ("user", "assistant") and isinstance(content, str):
            history.append({
                "role": role,
                "content": content[:MAX_TEXT_CHARS],
            })

    messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    messages.extend(history)
    messages.append({"role": "user", "content": req.message})

    answer = groq_chat(messages)
    return {
        "success": True,
        "answer": answer,
        "provider": "Groq",
        "model": GROQ_CHAT_MODEL,
        "version": VERSION,
    }


# ---------------------------------------------------------------------------
# Image generation
# ---------------------------------------------------------------------------

@app.post("/studio/image")
def create_image(req: ImageRequest):
    prompt = build_image_prompt(req)
    image_bytes = cloudflare_image(prompt)
    return StreamingResponse(
        io.BytesIO(image_bytes),
        media_type="image/jpeg",
        headers={
            "Content-Disposition": 'inline; filename="muzaffar-ai-image.jpg"',
            "Cache-Control": "no-store",
        },
    )


@app.post("/image/generate")
def image_generate_alias(req: ImageRequest):
    return create_image(req)


# ---------------------------------------------------------------------------
# Voice: transcription and text-to-speech
# ---------------------------------------------------------------------------

@app.post("/voice/transcribe")
async def transcribe_audio(
    file: UploadFile = File(...),
    language: str = Form("uz"),
):
    if not GROQ_API_KEY:
        raise HTTPException(
            status_code=503,
            detail="Nutqni matnga aylantirish uchun GROQ_API_KEY kerak.",
        )

    audio = await file.read()
    check_upload_size(audio)
    if not audio:
        raise HTTPException(status_code=400, detail="Audio fayl bo'sh.")

    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            headers={"Authorization": f"Bearer {GROQ_API_KEY}"},
            files={
                "file": (
                    file.filename or "speech.webm",
                    audio,
                    file.content_type or "audio/webm",
                )
            },
            data={
                "model": GROQ_STT_MODEL,
                "language": language,
            },
            timeout=120,
        )
    except requests.RequestException as exc:
        log.exception("Groq transcription connection failed")
        raise HTTPException(502, "Ovoz serveriga ulanib bo'lmadi.") from exc

    if response.status_code >= 400:
        log.error("Groq STT error %s: %s", response.status_code, response.text[:1000])
        raise HTTPException(
            status_code=502,
            detail=f"Ovoz tanish xizmatida xatolik ({response.status_code}).",
        )

    try:
        result = response.json()
    except ValueError as exc:
        raise HTTPException(502, "Ovoz xizmati noto'g'ri javob qaytardi.") from exc

    return {
        "success": True,
        "text": result.get("text", ""),
        "provider": "Groq Whisper",
        "model": GROQ_STT_MODEL,
    }


@app.post("/voice/speak")
async def speak(req: SpeechRequest):
    if edge_tts is None:
        raise HTTPException(
            status_code=503,
            detail="edge-tts kutubxonasi o'rnatilmagan.",
        )

    # Restrict voice/rate values to reasonable lengths; voice names are selected
    # by the frontend from supported Edge TTS voices.
    if len(req.voice) > 80 or len(req.rate) > 12:
        raise HTTPException(400, "Ovoz sozlamalari noto'g'ri.")

    try:
        communicate = edge_tts.Communicate(
            req.text,
            req.voice,
            rate=req.rate,
        )
        audio_buffer = io.BytesIO()
        async for chunk in communicate.stream():
            if chunk.get("type") == "audio":
                audio_buffer.write(chunk["data"])

        if audio_buffer.tell() == 0:
            raise RuntimeError("No audio returned")

        audio_buffer.seek(0)
        return StreamingResponse(
            audio_buffer,
            media_type="audio/mpeg",
            headers={
                "Content-Disposition": 'inline; filename="muzaffar-ai-voice.mp3"',
                "Cache-Control": "no-store",
            },
        )
    except Exception as exc:
        log.exception("TTS failed")
        raise HTTPException(
            status_code=502,
            detail="Ovoz yaratishda xatolik yuz berdi.",
        ) from exc


# ---------------------------------------------------------------------------
# Professional document generation
# ---------------------------------------------------------------------------

@app.post("/documents/pdf")
def create_pdf(req: DocumentRequest):
    if SimpleDocTemplate is None:
        raise HTTPException(503, "PDF uchun reportlab o'rnatilmagan.")

    buffer = io.BytesIO()
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "MuzaffarTitle",
        parent=styles["Title"],
        alignment=TA_CENTER,
        textColor=colors.HexColor("#B68A35"),
        fontSize=20,
        leading=25,
        spaceAfter=18,
    )
    body_style = ParagraphStyle(
        "MuzaffarBody",
        parent=styles["BodyText"],
        fontSize=10.5,
        leading=16,
        textColor=colors.HexColor("#202938"),
        spaceAfter=9,
    )

    story = []
    if req.include_logo_text:
        story.append(Paragraph("MUZAFFAR AI", title_style))
        story.append(Paragraph("FUTURE PROFESSIONAL DOCUMENT", styles["Italic"]))
        story.append(Spacer(1, 14))

    story.append(Paragraph(html.escape(req.title), title_style))
    story.append(Paragraph(
        f"Tayyorlandi: {datetime.now().strftime('%d.%m.%Y')}",
        styles["Normal"],
    ))
    story.append(Spacer(1, 18))

    for paragraph in paragraphs_from_text(req.content):
        story.append(Paragraph(html.escape(paragraph), body_style))

    story.append(Spacer(1, 18))
    story.append(Paragraph(
        html.escape(f"{req.author} | {APP_NAME} {VERSION}"),
        styles["Italic"],
    ))

    document = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=48,
        leftMargin=48,
        topMargin=48,
        bottomMargin=48,
    )
    document.build(story)
    buffer.seek(0)

    filename = safe_filename(req.filename, "muzaffar-ai-document") + ".pdf"
    return StreamingResponse(
        buffer,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/documents/docx")
def create_docx(req: DocumentRequest):
    if Document is None:
        raise HTTPException(503, "DOCX uchun python-docx o'rnatilmagan.")

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)

    if req.include_logo_text:
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run("MUZAFFAR AI")
        run.bold = True
        run.font.size = Pt(20)
        run.font.color.rgb = RGBColor(182, 138, 53)

        subtitle = doc.add_paragraph("FUTURE PROFESSIONAL DOCUMENT")
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

    heading = doc.add_heading(req.title, level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Sana: {datetime.now().strftime('%d.%m.%Y')}")

    for paragraph in paragraphs_from_text(req.content):
        doc.add_paragraph(paragraph)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run(f"{req.author} | {APP_NAME} {VERSION}")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    filename = safe_filename(req.filename, "muzaffar-ai-document") + ".docx"
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/documents/xlsx")
def create_xlsx(req: SpreadsheetRequest):
    if Workbook is None:
        raise HTTPException(503, "XLSX uchun openpyxl o'rnatilmagan.")

    wb = Workbook()
    ws = wb.active
    ws.title = safe_filename(req.sheet_name, "Hisobot")[:31]

    ws.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=len(req.headers),
    )
    title_cell = ws.cell(
        row=1,
        column=1,
        value=f"MUZAFFAR AI | {req.title}",
    )
    title_cell.font = Font(
        name="Aptos Display",
        size=16,
        bold=True,
        color="FFFFFF",
    )
    title_cell.fill = PatternFill("solid", fgColor="17243A")
    title_cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 30

    for column, header in enumerate(req.headers, start=1):
        cell = ws.cell(row=3, column=column, value=str(header))
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="B68A35")
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

    for row_index, row in enumerate(req.rows, start=4):
        for column_index, value in enumerate(
            row[:len(req.headers)],
            start=1,
        ):
            safe_value = (
                value
                if isinstance(value, (str, int, float, bool)) or value is None
                else str(value)
            )
            cell = ws.cell(
                row=row_index,
                column=column_index,
                value=safe_value,
            )
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    thin = Side(style="thin", color="D9E0EA")
    last_row = max(3, 3 + len(req.rows))
    for row in ws.iter_rows(
        min_row=3,
        max_row=last_row,
        min_col=1,
        max_col=len(req.headers),
    ):
        for cell in row:
            cell.border = Border(bottom=thin)

    for column in range(1, len(req.headers) + 1):
        ws.column_dimensions[
            ws.cell(row=3, column=column).column_letter
        ].width = 22

    ws.freeze_panes = "A4"
    if req.rows:
        last_column_letter = ws.cell(
            row=3,
            column=len(req.headers),
        ).column_letter
        ws.auto_filter.ref = f"A3:{last_column_letter}{last_row}"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="muzaffar-ai-report.xlsx"'
        },
    )


# ---------------------------------------------------------------------------
# Future Labs
# ---------------------------------------------------------------------------

@app.post("/labs/robotics")
def robotics_lab(req: LabRequest):
    answer = lab_answer(
        "You are the MUZAFFAR AI Robotics Lab specialist. Explain robot design, "
        "mechanics, sensors, control systems, simulation and safe prototyping. "
        "Clearly distinguish real engineering from fictional concepts.",
        req.prompt,
    )
    return {"success": True, "lab": "ROBOTICS LAB", "answer": answer}


@app.post("/labs/cosmic")
def cosmic_lab(req: LabRequest):
    answer = lab_answer(
        "You are the MUZAFFAR AI Cosmic Orbit Lab specialist. Explain astronomy, "
        "orbital mechanics, satellites and space missions accurately. Do not invent "
        "live telemetry or current mission status.",
        req.prompt,
    )
    return {"success": True, "lab": "COSMIC ORBIT LAB", "answer": answer}


@app.post("/labs/science")
def science_lab(req: LabRequest):
    answer = lab_answer(
        "You are the MUZAFFAR AI Future Science Lab specialist. Explain science, "
        "AI, materials, energy and future technology. Clearly label forecasts as forecasts.",
        req.prompt,
    )
    return {"success": True, "lab": "FUTURE SCIENCE LAB", "answer": answer}


@app.post("/labs/earth")
def earth_lab(req: LabRequest):
    answer = lab_answer(
        "You are the MUZAFFAR AI Earth Digital Lab specialist. Help with geography, "
        "cities, climate concepts and Earth science. Do not claim to have live satellite "
        "imagery or real-time weather unless a live data provider is connected.",
        req.prompt,
    )
    return {"success": True, "lab": "EARTH DIGITAL LAB", "answer": answer}


@app.post("/studio/script")
def create_script(req: LabRequest):
    answer = lab_answer(
        "Create a structured, production-ready video or film script in the requested "
        "language. Include scene headings, visual direction, dialogue and sound notes "
        "when useful. Do not claim to render or export a video.",
        req.prompt,
    )
    return {"success": True, "script": answer}


# ---------------------------------------------------------------------------
# Error handling
# ---------------------------------------------------------------------------

@app.exception_handler(HTTPException)
async def http_error_handler(request, exc: HTTPException):
    return JSONResponse(
        status_code=exc.status_code,
        content={
            "success": False,
            "error": exc.detail,
            "path": request.url.path,
        },
        headers=exc.headers,
    )


@app.exception_handler(Exception)
async def unexpected_error_handler(request, exc):
    log.exception("Unhandled error on %s", request.url.path)
    return JSONResponse(
        status_code=500,
        content={
            "success": False,
            "error": "Ichki server xatosi. Loglarni tekshiring va keyinroq urinib ko'ring.",
        },
    )


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        "main:app",
        host="0.0.0.0",
        port=int(os.getenv("PORT", "10000")),
    )
