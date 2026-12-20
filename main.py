"""
MUZAFFAR AI 11.0 — FUTURE PLATFORM BACKEND
FastAPI backend with:
- Chat via Groq's OpenAI-compatible API
- Speech transcription via Groq Whisper (optional)
- Text-to-speech via edge-tts (optional)
- Image generation via Cloudflare Workers AI FLUX (optional)
- PDF, DOCX, XLSX document generation
- Modular Future Labs endpoints
- CORS, health checks, validation, safe error handling

IMPORTANT:
1. Set secrets as Render environment variables. Never put API keys in frontend code.
2. This backend does not trap users or block leaving the platform.
3. Full duplex live avatar conversation requires a browser WebRTC client and a
   real-time speech provider. This backend provides speech endpoints and a
   clean integration point; it does not pretend that ordinary TTS is real-time.
"""

from __future__ import annotations

import os
import io
import re
import json
import uuid
import time
import logging
from pathlib import Path
from datetime import datetime, timezone
from typing import Optional, Literal, Any

import requests
from fastapi import FastAPI, HTTPException, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from pydantic import BaseModel, Field

# Optional packages are handled gracefully so the service can still start.
try:
    import edge_tts
except Exception:
    edge_tts = None

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except Exception:
    Document = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
except Exception:
    Workbook = None

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfbase import pdfmetrics
except Exception:
    SimpleDocTemplate = None

APP_NAME = "MUZAFFAR AI"
VERSION = "11.0.0"
EDITION = "ULTIMATE FUTURE EDITION"
OWNER = "Muhammadiev Muzaffar Yuldoshivech"

logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
log = logging.getLogger("muzaffar-ai")

app = FastAPI(
    title=f"{APP_NAME} {VERSION}",
    description="Future-ready modular AI platform backend",
    version=VERSION,
    docs_url="/docs" if os.getenv("ENABLE_API_DOCS", "true").lower() == "true" else None,
    redoc_url=None,
)

allowed_origins = [
    x.strip() for x in os.getenv(
        "ALLOWED_ORIGINS",
        "https://muzaffar9595.github.io,http://localhost:3000,http://127.0.0.1:5500"
    ).split(",") if x.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization"],
)

# ----------------------------- Configuration -----------------------------

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_CHAT_MODEL = os.getenv("GROQ_CHAT_MODEL", "llama-3.3-70b-versatile").strip()
GROQ_STT_MODEL = os.getenv("GROQ_STT_MODEL", "whisper-large-v3-turbo").strip()

CLOUDFLARE_ACCOUNT_ID = os.getenv("CLOUDFLARE_ACCOUNT_ID", "").strip()
CLOUDFLARE_API_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN", "").strip()
CLOUDFLARE_IMAGE_MODEL = os.getenv(
    "CLOUDFLARE_IMAGE_MODEL", "@cf/black-forest-labs/flux-1-schnell"
).strip()

MAX_TEXT_CHARS = int(os.getenv("MAX_TEXT_CHARS", "12000"))
MAX_UPLOAD_MB = int(os.getenv("MAX_UPLOAD_MB", "18"))
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", "/tmp/muzaffar_ai"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

SYSTEM_PROMPT = f"""
You are MUZAFFAR AI 11.0, a professional Uzbek-first multilingual AI assistant.
Project leader: {OWNER}.
Be accurate, useful, respectful, and concise. Reply in the user's language.
For image prompts, preserve the requested subject, location, architecture,
objects, camera angle, and style. If a city is requested, do not turn it into
a village or rural landscape. Ask a short clarification only when essential.
Do not claim that you generated a file, image, video, or performed an action
unless the relevant service actually returned success.
"""

# ----------------------------- Data models --------------------------------

class ChatRequest(BaseModel):
    message: str = Field(min_length=1, max_length=MAX_TEXT_CHARS)
    history: list[dict[str, str]] = Field(default_factory=list, max_length=30)
    language: str = "uz"
    mode: str = "assistant"

class ImageRequest(BaseModel):
    prompt: str = Field(min_length=3, max_length=4000)
    negative_prompt: Optional[str] = Field(default=None, max_length=1500)
    width: int = Field(default=1024, ge=256, le=2048)
    height: int = Field(default=1024, ge=256, le=2048)
    style: str = "photorealistic"
    location_type: Optional[str] = None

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

# ----------------------------- Utilities ----------------------------------

def safe_filename(name: Optional[str], fallback: str) -> str:
    raw = name or fallback
    raw = re.sub(r"[^A-Za-z0-9._-]+", "_", raw).strip("._")
    return (raw[:90] or fallback)

def check_upload_size(data: bytes):
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"Fayl hajmi {MAX_UPLOAD_MB} MB dan oshmasligi kerak.")

def groq_chat(messages: list[dict[str, str]], temperature: float = 0.65) -> str:
    if not GROQ_API_KEY:
        raise HTTPException(503, "GROQ_API_KEY sozlanmagan. Render Environment bo'limiga kiriting.")
    payload = {
        "model": GROQ_CHAT_MODEL,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": 1800,
    }
    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"},
            json=payload,
            timeout=90,
        )
        if response.status_code >= 400:
            log.error("Groq error %s: %s", response.status_code, response.text[:1000])
            raise HTTPException(502, f"AI provayder xatosi ({response.status_code}). Keyinroq urinib ko'ring.")
        data = response.json()
        return data["choices"][0]["message"]["content"].strip()
    except requests.RequestException:
        log.exception("Groq request failed")
        raise HTTPException(502, "AI serveriga ulanib bo'lmadi.")

def build_image_prompt(req: ImageRequest) -> str:
    # Explicitly reinforce semantic fidelity to avoid city-to-village drift.
    parts = [
        req.prompt.strip(),
        f"Visual style: {req.style}.",
        "Follow the requested subject and setting exactly.",
        "Preserve the requested city or country identity, recognizable architecture, "
        "urban density, roads, skyline, landmarks, and scene composition when specified.",
        "Do not substitute a city with a village, countryside, farm, or rural scene.",
        "Professional high-end visual quality, coherent perspective, realistic materials, "
        "precise details, cinematic lighting, clean composition.",
        f"Image dimensions: {req.width}x{req.height}.",
    ]
    if req.location_type:
        parts.append(f"Required environment type: {req.location_type}.")
    if req.negative_prompt:
        parts.append(f"Negative prompt: {req.negative_prompt}")
    return " ".join(parts)

def cloudflare_image(prompt: str, width: int, height: int) -> bytes:
    if not CLOUDFLARE_ACCOUNT_ID or not CLOUDFLARE_API_TOKEN:
        raise HTTPException(503, "Cloudflare image API hali sozlanmagan.")
    url = (
        f"https://api.cloudflare.com/client/v4/accounts/{CLOUDFLARE_ACCOUNT_ID}"
        f"/ai/run/{CLOUDFLARE_IMAGE_MODEL}"
    )
    try:
        response = requests.post(
            url,
            headers={"Authorization": f"Bearer {CLOUDFLARE_API_TOKEN}"},
            json={"prompt": prompt, "width": width, "height": height},
            timeout=180,
        )
        if response.status_code >= 400:
            log.error("Cloudflare image error %s: %s", response.status_code, response.text[:1200])
            raise HTTPException(502, "Rasm yaratish provayderida xatolik. Model va API ruxsatlarini tekshiring.")
        content_type = response.headers.get("content-type", "")
        if "image" in content_type:
            return response.content
        # Some API responses wrap the image as JSON/base64.
        try:
            body = response.json()
            result = body.get("result", {})
            if isinstance(result, dict) and result.get("image"):
                import base64
                return base64.b64decode(result["image"])
        except Exception:
            pass
        raise HTTPException(502, "Rasm provayderidan tushunarli rasm javobi kelmadi.")
    except requests.RequestException:
        log.exception("Cloudflare image request failed")
        raise HTTPException(502, "Rasm yaratish serveriga ulanib bo'lmadi.")

def paragraphs_from_text(text: str):
    return [line.strip() for line in text.splitlines() if line.strip()]

# ----------------------------- Core routes --------------------------------

@app.get("/")
def root():
    return {
        "name": APP_NAME,
        "version": VERSION,
        "edition": EDITION,
        "status": "online",
        "message": "MUZAFFAR AI 11.0 backend ishlayapti.",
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
        "timestamp": datetime.now(timezone.utc).isoformat(),
    }

@app.post("/chat")
def chat(req: ChatRequest):
    history = []
    for item in req.history[-20:]:
        role = item.get("role", "")
        content = item.get("content", "")
        if role in ("user", "assistant") and isinstance(content, str):
            history.append({"role": role, "content": content[:MAX_TEXT_CHARS]})
    messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    messages.extend(history)
    messages.append({"role": "user", "content": req.message})
    answer = groq_chat(messages)
    return {"success": True, "answer": answer, "provider": "Groq", "model": GROQ_CHAT_MODEL}

@app.post("/studio/image")
def create_image(req: ImageRequest):
    prompt = build_image_prompt(req)
    image_bytes = cloudflare_image(prompt, req.width, req.height)
    return StreamingResponse(
        io.BytesIO(image_bytes),
        media_type="image/png",
        headers={"Content-Disposition": 'inline; filename="muzaffar-ai-image.png"'}
    )

@app.post("/image/generate")
def image_generate_alias(req: ImageRequest):
    return create_image(req)

# ----------------------------- Voice routes -------------------------------

@app.post("/voice/transcribe")
async def transcribe_audio(file: UploadFile = File(...), language: str = Form("uz")):
    if not GROQ_API_KEY:
        raise HTTPException(503, "Nutqni matnga aylantirish uchun GROQ_API_KEY kerak.")
    audio = await file.read()
    check_upload_size(audio)
    if not audio:
        raise HTTPException(400, "Audio fayl bo'sh.")
    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            headers={"Authorization": f"Bearer {GROQ_API_KEY}"},
            files={"file": (file.filename or "speech.webm", audio, file.content_type or "audio/webm")},
            data={"model": GROQ_STT_MODEL, "language": language},
            timeout=120,
        )
        if response.status_code >= 400:
            log.error("STT error %s: %s", response.status_code, response.text[:1000])
            raise HTTPException(502, "Ovoz tanish xizmatida xatolik.")
        result = response.json()
        return {"success": True, "text": result.get("text", ""), "provider": "Groq"}
    except requests.RequestException:
        raise HTTPException(502, "Ovoz serveriga ulanib bo'lmadi.")

@app.post("/voice/speak")
async def speak(req: SpeechRequest):
    if edge_tts is None:
        raise HTTPException(503, "edge-tts kutubxonasi o'rnatilmagan.")
    try:
        communicate = edge_tts.Communicate(req.text, req.voice, rate=req.rate)
        audio_buffer = io.BytesIO()
        async for chunk in communicate.stream():
            if chunk.get("type") == "audio":
                audio_buffer.write(chunk["data"])
        audio_buffer.seek(0)
        return StreamingResponse(audio_buffer, media_type="audio/mpeg",
                                 headers={"Content-Disposition": 'inline; filename="muzaffar-ai-voice.mp3"'})
    except Exception:
        log.exception("TTS failed")
        raise HTTPException(502, "Ovoz yaratishda xatolik yuz berdi.")

# ----------------------------- Document routes ----------------------------

@app.post("/documents/pdf")
def create_pdf(req: DocumentRequest):
    if SimpleDocTemplate is None:
        raise HTTPException(503, "PDF uchun reportlab o'rnatilmagan.")
    buffer = io.BytesIO()
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "MUZAFFARTitle", parent=styles["Title"], alignment=TA_CENTER,
        textColor=colors.HexColor("#B68A35"), fontSize=20, leading=25, spaceAfter=18
    )
    body_style = ParagraphStyle(
        "MUZAFFARBody", parent=styles["BodyText"], fontSize=10.5, leading=16,
        textColor=colors.HexColor("#202938"), spaceAfter=9
    )
    story = []
    if req.include_logo_text:
        story.append(Paragraph("MUZAFFAR AI", title_style))
        story.append(Paragraph("FUTURE PROFESSIONAL DOCUMENT", styles["Italic"]))
        story.append(Spacer(1, 14))
    story.append(Paragraph(req.title.replace("&", "&amp;"), title_style))
    story.append(Paragraph(f"Tayyorlandi: {datetime.now().strftime('%d.%m.%Y')}", styles["Normal"]))
    story.append(Spacer(1, 18))
    for para in paragraphs_from_text(req.content):
        safe = (para.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))
        story.append(Paragraph(safe, body_style))
    story.append(Spacer(1, 18))
    story.append(Paragraph(f"{req.author}  |  {APP_NAME} {VERSION}", styles["Italic"]))
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=48, leftMargin=48, topMargin=48, bottomMargin=48)
    doc.build(story)
    buffer.seek(0)
    name = safe_filename(req.filename, "muzaffar-ai-document") + ".pdf"
    return StreamingResponse(buffer, media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{name}"'})

@app.post("/documents/docx")
def create_docx(req: DocumentRequest):
    if Document is None:
        raise HTTPException(503, "DOCX uchun python-docx o'rnatilmagan.")
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    if req.include_logo_text:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run("MUZAFFAR AI")
        run.bold = True
        run.font.size = Pt(20)
        run.font.color.rgb = RGBColor(182, 138, 53)
        p2 = doc.add_paragraph("FUTURE PROFESSIONAL DOCUMENT")
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading = doc.add_heading(req.title, level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Sana: {datetime.now().strftime('%d.%m.%Y')}")
    for para in paragraphs_from_text(req.content):
        doc.add_paragraph(para)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run(f"{req.author} | {APP_NAME} {VERSION}")
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    name = safe_filename(req.filename, "muzaffar-ai-document") + ".docx"
    return StreamingResponse(buffer, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{name}"'})

@app.post("/documents/xlsx")
def create_xlsx(req: SpreadsheetRequest):
    if Workbook is None:
        raise HTTPException(503, "XLSX uchun openpyxl o'rnatilmagan.")
    wb = Workbook()
    ws = wb.active
    ws.title = safe_filename(req.sheet_name, "Hisobot")[:31]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(req.headers))
    title_cell = ws.cell(row=1, column=1, value=f"MUZAFFAR AI | {req.title}")
    title_cell.font = Font(name="Aptos Display", size=16, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="17243A")
    title_cell.alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 30
    for col, header in enumerate(req.headers, start=1):
        cell = ws.cell(row=3, column=col, value=str(header))
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="B68A35")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row_index, row in enumerate(req.rows, start=4):
        for col_index, value in enumerate(row[:len(req.headers)], start=1):
            cell = ws.cell(row=row_index, column=col_index, value=value if isinstance(value, (str, int, float, bool)) or value is None else str(value))
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    thin = Side(style="thin", color="D9E0EA")
    for row in ws.iter_rows(min_row=3, max_row=max(3, 3 + len(req.rows)), min_col=1, max_col=len(req.headers)):
        for cell in row:
            cell.border = Border(bottom=thin)
    for col in range(1, len(req.headers) + 1):
        ws.column_dimensions[ws.cell(row=3, column=col).column_letter].width = 22
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{ws.cell(row=3 + len(req.rows), column=len(req.headers)).coordinate}"
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return StreamingResponse(buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="muzaffar-ai-report.xlsx"'})

# ----------------------------- Future Labs --------------------------------

@app.post("/labs/robotics")
def robotics_lab(req: LabRequest):
    prompt = (
        "You are the MUZAFFAR AI Robotics Lab specialist. Explain robot design, "
        "mechanics, sensors, control systems, simulation and safe prototyping. "
        "Clearly distinguish real engineering from fictional concepts.\n\n" + req.prompt
    )
    answer = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ])
    return {"success": True, "lab": "ROBOTICS LAB", "answer": answer}

@app.post("/labs/cosmic")
def cosmic_lab(req: LabRequest):
    prompt = (
        "You are the MUZAFFAR AI Cosmic Orbit Lab specialist. Explain astronomy, "
        "orbital mechanics, satellites and space missions accurately. Do not invent live telemetry.\n\n"
        + req.prompt
    )
    answer = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ])
    return {"success": True, "lab": "COSMIC ORBIT LAB", "answer": answer}

@app.post("/labs/science")
def science_lab(req: LabRequest):
    prompt = (
        "You are the MUZAFFAR AI Future Science Lab specialist. Explain science, "
        "AI, materials, energy and future technology. Mark forecasts as forecasts.\n\n"
        + req.prompt
    )
    answer = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ])
    return {"success": True, "lab": "FUTURE SCIENCE LAB", "answer": answer}

@app.post("/labs/earth")
def earth_lab(req: LabRequest):
    prompt = (
        "You are the MUZAFFAR AI Earth Digital Lab specialist. Help with geography, "
        "cities, climate concepts and Earth science. Do not claim to have live satellite imagery "
        "or real-time weather unless a live data provider is connected.\n\n" + req.prompt
    )
    answer = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ])
    return {"success": True, "lab": "EARTH DIGITAL LAB", "answer": answer}

@app.post("/studio/script")
def create_script(req: LabRequest):
    prompt = "Create a structured, production-ready video or film script in the requested language:\n\n" + req.prompt
    answer = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": prompt},
    ])
    return {"success": True, "script": answer}

# ----------------------------- Error handling -----------------------------

@app.exception_handler(Exception)
async def unexpected_error_handler(request, exc):
    log.exception("Unhandled error on %s", request.url.path)
    return JSONResponse(
        status_code=500,
        content={"success": False, "error": "Ichki server xatosi. Birozdan so'ng qayta urinib ko'ring."},
    )

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=int(os.getenv("PORT", "10000")))
