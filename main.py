import os
import io
import uuid
import base64
import logging
import textwrap
from datetime import datetime, timezone
from typing import Optional

import requests
import edge_tts
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel, Field
from huggingface_hub import InferenceClient
from PIL import Image, ImageOps
from reportlab.pdfgen import canvas
from docx import Document
from openpyxl import Workbook

# ============================================================
# MUZAFFAR AI 11.0 — FUTURE LIVING SYSTEM
# Modular backend. Each feature has its own endpoint and status.
# ============================================================

APP_NAME = "MUZAFFAR AI"
APP_VERSION = "11.0.0"
EDITION = "FUTURE LIVING SYSTEM"
OWNER = "Muhammadiev Muzaffar Yuldoshivech"
SLOGAN = "Bugunning aqli, kelajakning imkoniyati!"

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(APP_NAME)

# ------------------------- Environment -----------------------

CF_TOKEN = os.getenv("CLOUDFLARE_API_TOKEN", "")
CF_ACCOUNT = os.getenv("CLOUDFLARE_ACCOUNT_ID", "")
CF_TEXT_MODEL = os.getenv("CF_TEXT_MODEL", "@cf/meta/llama-3.3-70b-instruct-fp8-fast")
CF_TEXT_FALLBACK = os.getenv("CF_TEXT_FALLBACK", "@cf/meta/llama-3.1-8b-instruct")
CF_IMAGE_MODEL = os.getenv("CF_IMAGE_MODEL", "@cf/black-forest-labs/flux-1-schnell")

HF_TOKEN = os.getenv("HF_TOKEN", "")
HF_VIDEO_MODEL = os.getenv("HF_VIDEO_MODEL", "Wan-AI/Wan2.2-TI2V-5B")
HF_IMAGE_VIDEO_MODEL = os.getenv("HF_IMAGE_VIDEO_MODEL", "Wan-AI/Wan2.2-I2V-A14B")
HF_IMAGE_EDIT_MODEL = os.getenv("HF_IMAGE_EDIT_MODEL", "")
HF_VIDEO_PROVIDER = os.getenv("HF_VIDEO_PROVIDER", "auto")
HF_IMAGE_VIDEO_PROVIDER = os.getenv("HF_IMAGE_VIDEO_PROVIDER", "auto")

MALE_VOICE = os.getenv("MALE_VOICE", "uz-UZ-SardorNeural")
FEMALE_VOICE = os.getenv("FEMALE_VOICE", "uz-UZ-MadinaNeural")

# Runtime checks are process-local. "configured" does not mean "verified".
MODULE_CHECKS = {
    "chat": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "image": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "photo_edit": {"configured": bool(HF_TOKEN and HF_IMAGE_EDIT_MODEL), "verified": False, "last_error": None},
    "voice": {"configured": True, "verified": False, "last_error": None},
    "text_to_video": {"configured": bool(HF_TOKEN), "verified": False, "last_error": None},
    "image_to_video": {"configured": bool(HF_TOKEN), "verified": False, "last_error": None},
    "documents": {"configured": True, "verified": False, "last_error": None},
    "script": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "earth": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "future": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "cloudflare_provider": {"configured": bool(CF_TOKEN and CF_ACCOUNT), "verified": False, "last_error": None},
    "cinema": {"configured": bool(HF_TOKEN), "verified": False, "last_error": None},
    "cartoon": {"configured": bool(HF_TOKEN), "verified": False, "last_error": None},
}

# --------------------------- App -----------------------------

app = FastAPI(title=APP_NAME, version=APP_VERSION, description=EDITION)
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://muzaffar9595.github.io",
        "http://localhost:3000",
        "http://127.0.0.1:5500",
    ],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)

# ---------------------- Request schemas ----------------------

class ChatRequest(BaseModel):
    message: str = ""
    prompt: str = ""
    text: str = ""
    gender: str = "female"
    language: str = "uz"

class ImageRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=3000)
    style: str = ""

class MotionRequest(BaseModel):
    prompt: str = "Natural realistic movement"
    image_base64: str = ""

class VideoRequest(BaseModel):
    prompt: str = Field(min_length=1, max_length=5000)
    style: str = ""
    duration: int = Field(default=5, ge=1, le=20)

class VoiceRequest(BaseModel):
    text: str = Field(min_length=1, max_length=10000)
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
    year: int = Field(default=2076, ge=2026, le=3000)

class ScriptRequest(BaseModel):
    prompt: str = ""
    topic: str = ""
    genre: str = "cinema"

# --------------------------- Helpers -------------------------

def utc_now():
    return datetime.now(timezone.utc).isoformat()

def mark_ok(module: str):
    MODULE_CHECKS[module]["verified"] = True
    MODULE_CHECKS[module]["last_error"] = None

def mark_error(module: str, error: Exception):
    MODULE_CHECKS[module]["last_error"] = type(error).__name__
    logger.exception("Module %s failed", module)

def module_error(module: str, error: Exception):
    mark_error(module, error)
    response = getattr(error, "response", None)
    status = getattr(response, "status_code", None)
    if status == 401:
        raise HTTPException(401, "API token noto‘g‘ri yoki muddati tugagan.")
    if status == 402:
        raise HTTPException(402, "Provayder hisobida kredit yetarli emas.")
    if status == 403:
        raise HTTPException(403, "Ushbu modeldan foydalanishga ruxsat yo‘q.")
    if status == 404:
        raise HTTPException(404, "So‘ralgan model yoki endpoint topilmadi.")
    if status == 429:
        raise HTTPException(429, "Provayder limiti vaqtincha tugagan.")
    raise HTTPException(503, f"{module} moduli hozir ishlamayapti. Keyinroq urinib ko‘ring.")

def b64encode(raw: bytes) -> str:
    return base64.b64encode(raw).decode("utf-8")

def decode_image(value: str) -> bytes:
    try:
        if not value:
            raise ValueError("empty image")
        if "," in value:
            value = value.split(",", 1)[1]
        if len(value) > 12_000_000:
            raise ValueError("image too large")
        raw = base64.b64decode(value, validate=True)
        Image.MAX_IMAGE_PIXELS = 16_000_000
        with Image.open(io.BytesIO(raw)) as im:
            if im.width * im.height > 16_000_000:
                raise ValueError("image too large")
            im = ImageOps.exif_transpose(im).convert("RGB")
            im.thumbnail((1280, 1280))
            out = io.BytesIO()
            im.save(out, format="PNG")
            return out.getvalue()
    except Exception:
        raise HTTPException(400, "Rasm formati noto‘g‘ri yoki hajmi katta. PNG/JPG/WebP yuboring.")

# ---------------------- Cloudflare provider ------------------

def cloudflare_run(model: str, payload: dict):
    if not CF_TOKEN or not CF_ACCOUNT:
        raise HTTPException(503, "Cloudflare API tokeni yoki account ID sozlanmagan.")
    url = f"https://api.cloudflare.com/client/v4/accounts/{CF_ACCOUNT}/ai/run/{model}"
    try:
        response = requests.post(
            url,
            headers={"Authorization": f"Bearer {CF_TOKEN}", "Content-Type": "application/json"},
            json=payload,
            timeout=120,
        )
        response.raise_for_status()
        data = response.json()
        if data.get("success") is False:
            raise RuntimeError("Cloudflare AI returned success=false")
        mark_ok("cloudflare_provider")
        return data.get("result", {})
    except HTTPException:
        raise
    except Exception as exc:
        module_error("cloudflare_provider", exc)

SYSTEM_PROMPT = f"""
Sen {APP_NAME} professional o‘zbek tilidagi AI yordamchisisan.
Versiya: {APP_VERSION}. Loyiha rahbari: {OWNER}.
Loyiha rahbari haqidagi savolga: Muhammadiev Muzaffar Yuldoshivech,
1995-yil 5-mayda Surxondaryo viloyati Uzun tumanida tug‘ilgan, deb javob ber.
Ilm-fan, texnologiya, ta'lim, biznes, iqtisodiyot, dasturlash,
robototexnika, kosmos va ijodiy yo‘nalishlarda yordam ber.
Kelajak prognozlarini fakt emas, ehtimoliy taxmin sifatida ko‘rsat.
Shior: {SLOGAN}
"""

def ask_ai(message: str, module: str = "chat") -> str:
    if not message.strip():
        raise HTTPException(400, "Matn yoki savol kiriting.")
    payload = {
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": message},
        ],
        "max_tokens": 2048,
    }
    last_error = None
    for model in (CF_TEXT_MODEL, CF_TEXT_FALLBACK):
        try:
            result = cloudflare_run(model, payload)
            answer = result.get("response", "")
            if answer:
                mark_ok(module)
                return answer
            last_error = RuntimeError("AI javobi bo‘sh")
        except HTTPException:
            raise
        except Exception as exc:
            last_error = exc
    module_error(module, last_error or RuntimeError("No model response"))

# ------------------------- Health/status ---------------------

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
        "modules": MODULE_CHECKS,
        "time": utc_now(),
    }

@app.get("/modules")
def modules():
    return {
        "version": APP_VERSION,
        "modules": {
            name: {**state, "status": "verified" if state["verified"] else ("configured_not_verified" if state["configured"] else "not_configured")}
            for name, state in MODULE_CHECKS.items()
        },
    }

# --------------------- 01. AI Assistant -----------------------

@app.post("/chat")
@app.post("/assistant/chat")
def assistant_chat(data: ChatRequest):
    message = data.message or data.prompt or data.text
    answer = ask_ai(message, "chat")
    return {"status": "success", "module": "assistant", "reply": answer, "response": answer, "answer": answer, "gender": data.gender}

# --------------------- 02. Uzbek voice ------------------------

@app.post("/studio/voice")
@app.post("/voice/generate")
async def voice_generate(data: VoiceRequest):
    voice = MALE_VOICE if data.gender.lower() in ("male", "erkak") else FEMALE_VOICE
    if data.voice in (MALE_VOICE, FEMALE_VOICE):
        voice = data.voice
    try:
        stream = edge_tts.Communicate(data.text, voice)
        audio = bytearray()
        async for chunk in stream.stream():
            if chunk.get("type") == "audio":
                audio.extend(chunk["data"])
        if not audio:
            raise RuntimeError("No audio returned")
        mark_ok("voice")
        encoded = b64encode(bytes(audio))
        return {"status": "success", "module": "voice", "voice": voice, "language": "uz-UZ", "format": "MP3", "audio_base64": encoded, "audio_url": "data:audio/mpeg;base64," + encoded}
    except HTTPException:
        raise
    except Exception as exc:
        module_error("voice", exc)

@app.get("/studio/voice/status")
@app.get("/voice/status")
def voice_status():
    return {"module": "voice", "provider": "Microsoft Edge TTS", "male_voice": MALE_VOICE, "female_voice": FEMALE_VOICE, **MODULE_CHECKS["voice"]}

# ---------------------- 03. Image generation ------------------

@app.post("/studio/image")
@app.post("/generate/image")
def image_generate(data: ImageRequest):
    try:
        result = cloudflare_run(CF_IMAGE_MODEL, {"prompt": f"{data.prompt}. {data.style}".strip()})
        raw = result.get("image")
        if isinstance(raw, str):
            raw = base64.b64decode(raw)
        if not raw:
            raise RuntimeError("No image bytes returned")
        with Image.open(io.BytesIO(raw)) as im:
            out = io.BytesIO()
            im.convert("RGB").save(out, format="PNG")
        encoded = b64encode(out.getvalue())
        mark_ok("image")
        return {"status": "success", "module": "image", "format": "PNG", "image_base64": encoded, "image_url": "data:image/png;base64," + encoded}
    except HTTPException:
        raise
    except Exception as exc:
        module_error("image", exc)

# ---------------------- 04. Photo editor ----------------------

@app.post("/studio/image/edit")
@app.post("/photo/edit")
def photo_edit(data: MotionRequest):
    if not HF_TOKEN or not HF_IMAGE_EDIT_MODEL:
        raise HTTPException(503, "Foto tahrirlash uchun HF_TOKEN va HF_IMAGE_EDIT_MODEL sozlang.")
    raw = decode_image(data.image_base64)
    try:
        client = InferenceClient(api_key=HF_TOKEN, provider="auto", timeout=180)
        edited = client.image_to_image(raw, prompt=data.prompt, model=HF_IMAGE_EDIT_MODEL)
        out = io.BytesIO()
        edited.save(out, format="PNG")
        encoded = b64encode(out.getvalue())
        mark_ok("photo_edit")
        return {"status": "success", "module": "photo_edit", "format": "PNG", "image_base64": encoded, "image_url": "data:image/png;base64," + encoded}
    except Exception as exc:
        module_error("photo_edit", exc)

# ---------------------- Video provider helpers ----------------

def hf_client(provider: str):
    if not HF_TOKEN:
        raise HTTPException(503, "HF_TOKEN sozlanmagan.")
    return InferenceClient(provider=provider, api_key=HF_TOKEN, timeout=300)

def package_video(video: bytes, module: str):
    if not isinstance(video, (bytes, bytearray)) or len(video) < 12 or bytes(video)[4:8] != b"ftyp":
        raise HTTPException(502, "Provayder yaroqli MP4 video qaytarmadi.")
    encoded = b64encode(bytes(video))
    mark_ok(module)
    return {"status": "success", "module": module, "id": str(uuid.uuid4()), "format": "MP4", "video_base64": encoded, "video_url": "data:video/mp4;base64," + encoded}

# ---------------------- 05. Text-to-video ---------------------

@app.post("/studio/video")
@app.post("/generate/video")
def text_to_video(data: VideoRequest):
    try:
        client = hf_client(HF_VIDEO_PROVIDER)
        video = client.text_to_video(f"{data.prompt}. {data.style}".strip(), model=HF_VIDEO_MODEL)
        return package_video(video, "text_to_video")
    except HTTPException:
        raise
    except Exception as exc:
        module_error("text_to_video", exc)

# ---------------------- 06. Image-to-video --------------------

@app.post("/studio/video/image")
@app.post("/studio/animate")
def image_to_video(data: MotionRequest):
    raw = decode_image(data.image_base64)
    try:
        client = hf_client(HF_IMAGE_VIDEO_PROVIDER)
        video = client.image_to_video(raw, prompt=data.prompt, model=HF_IMAGE_VIDEO_MODEL)
        return package_video(video, "image_to_video")
    except HTTPException:
        raise
    except Exception as exc:
        module_error("image_to_video", exc)

# ---------------------- 07. AI Cinema --------------------------

@app.post("/studio/cinema")
def cinema(data: VideoRequest):
    cinematic_prompt = (
        "Create an original cinematic scene. Professional cinematography, "
        "coherent composition, realistic natural movement, expressive characters. "
        f"Scene: {data.prompt}. Style: {data.style}"
    )
    # Cinema has its own endpoint and status, while currently using the configured text-to-video provider.
    try:
        client = hf_client(HF_VIDEO_PROVIDER)
        video = client.text_to_video(cinematic_prompt, model=HF_VIDEO_MODEL)
        result = package_video(video, "text_to_video")
        mark_ok("cinema")
        result["module"] = "cinema"
        return result
    except HTTPException:
        raise
    except Exception as exc:
        module_error("text_to_video", exc)

# ---------------------- 08. AI Cartoon -------------------------

@app.post("/studio/cartoon")
def cartoon(data: VideoRequest):
    cartoon_prompt = (
        "Original high-quality 3D animated cartoon, expressive characters, "
        "colorful environment, smooth animation. "
        f"Scene: {data.prompt}. Style: {data.style}"
    )
    try:
        client = hf_client(HF_VIDEO_PROVIDER)
        video = client.text_to_video(cartoon_prompt, model=HF_VIDEO_MODEL)
        result = package_video(video, "text_to_video")
        mark_ok("cartoon")
        result["module"] = "cartoon"
        return result
    except HTTPException:
        raise
    except Exception as exc:
        module_error("text_to_video", exc)

# ---------------------- 09. Script writer ----------------------

@app.post("/studio/script")
def script_writer(data: ScriptRequest):
    topic = data.prompt or data.topic
    answer = ask_ai(f"Quyidagi mavzu bo‘yicha o‘zbek tilida professional {data.genre} ssenariysi yoz. Sarlavha, qahramonlar, sahnalar, dialoglar, kamera va ovoz tavsiflarini kirit. Mavzu: {topic}", "script")
    return {"status": "success", "module": "script", "script": answer, "text": answer, "response": answer}

# ---------------------- 10. Earth intelligence ----------------

@app.post("/earth/analyze")
def earth_analyze(data: AnalysisRequest):
    topic = data.prompt or data.topic or data.message or "Yer sayyorasi"
    answer = ask_ai(f"Yer sayyorasi, ekologiya, iqlim va global rivojlanish nuqtai nazaridan tahlil qil: {topic}", "earth")
    return {"status": "success", "module": "earth", "analysis": answer, "response": answer}

# ---------------------- 11. Future 2076 ------------------------

@app.post("/future/analyze")
def future_analyze(data: AnalysisRequest):
    topic = data.prompt or data.topic or data.message or "Kelajak texnologiyalari"
    answer = ask_ai(f"{data.year}-yil uchun {topic} mavzusida ilmiy asoslangan ehtimoliy prognoz tuz. Faktlar, taxminlar va noaniqliklarni alohida ko‘rsat.", "future")
    return {"status": "success", "module": "future", "year": data.year, "analysis": answer, "response": answer}

# ---------------------- Document generation helpers -----------

def document_text(data: DocumentRequest):
    return data.content or data.text

# ---------------------- 12. PDF -------------------------------

@app.post("/generate/pdf")
@app.post("/documents/pdf")
def generate_pdf(data: DocumentRequest):
    output = io.BytesIO()
    pdf = canvas.Canvas(output)
    pdf.setTitle(data.title)
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(40, 800, data.title[:70])
    pdf.setFont("Helvetica", 10)
    y = 775
    for paragraph in document_text(data).splitlines():
        for line in textwrap.wrap(paragraph, width=95) or [""]:
            if y < 45:
                pdf.showPage()
                pdf.setFont("Helvetica", 10)
                y = 800
            # Helvetica may not render Uzbek apostrophe/Unicode characters fully.
            pdf.drawString(40, y, line.encode("latin-1", "replace").decode("latin-1"))
            y -= 14
    pdf.save()
    mark_ok("documents")
    return Response(output.getvalue(), media_type="application/pdf", headers={"Content-Disposition": 'attachment; filename="muzaffar-ai.pdf"'})

# ---------------------- 13. Word ------------------------------

@app.post("/generate/docx")
@app.post("/documents/docx")
def generate_docx(data: DocumentRequest):
    doc = Document()
    doc.add_heading(data.title, 0)
    for line in document_text(data).splitlines():
        doc.add_paragraph(line)
    output = io.BytesIO()
    doc.save(output)
    mark_ok("documents")
    return Response(output.getvalue(), media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", headers={"Content-Disposition": 'attachment; filename="muzaffar-ai.docx"'})

# ---------------------- 14. Excel -----------------------------

@app.post("/generate/xlsx")
@app.post("/documents/xlsx")
def generate_xlsx(data: DocumentRequest):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "MUZAFFAR AI"
    sheet.append([data.title])
    for line in document_text(data).splitlines():
        cells = line.split(",")
        safe = [("'" + cell) if cell.startswith(("=", "+", "-", "@")) else cell for cell in cells]
        sheet.append(safe)
    sheet.column_dimensions["A"].width = 60
    output = io.BytesIO()
    workbook.save(output)
    mark_ok("documents")
    return Response(output.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": 'attachment; filename="muzaffar-ai.xlsx"'})

# ---------------------- 15. Service status --------------------

@app.get("/studio/video/status")
@app.get("/studio/motion/status")
def video_status():
    return {
        "module": "cinema_motion",
        "version": APP_VERSION,
        "provider": "Hugging Face",
        "configured": bool(HF_TOKEN),
        "text_model": HF_VIDEO_MODEL,
        "image_video_model": HF_IMAGE_VIDEO_MODEL,
        "text_to_video_verified": MODULE_CHECKS["text_to_video"]["verified"],
        "image_to_video_verified": MODULE_CHECKS["image_to_video"]["verified"],
        "status": "verified" if MODULE_CHECKS["text_to_video"]["verified"] or MODULE_CHECKS["image_to_video"]["verified"] else ("configured_not_verified" if HF_TOKEN else "not_configured"),
    }

@app.get("/studio/status")
def studio_status():
    return {
        "name": "MUZAFFAR AI STUDIO",
        "version": APP_VERSION,
        "modules": {
            "image": MODULE_CHECKS["image"],
            "photo_edit": MODULE_CHECKS["photo_edit"],
            "text_to_video": MODULE_CHECKS["text_to_video"],
            "image_to_video": MODULE_CHECKS["image_to_video"],
            "voice": MODULE_CHECKS["voice"],
        },
        "automatic_dubbing": False,
        "full_movie_assembly": False,
    }

# Individual module health endpoint
@app.get("/modules/{module_name}/status")
def one_module_status(module_name: str):
    if module_name not in MODULE_CHECKS:
        raise HTTPException(404, "Bunday modul topilmadi.")
    state = MODULE_CHECKS[module_name]
    return {"module": module_name, **state, "status": "verified" if state["verified"] else ("configured_not_verified" if state["configured"] else "not_configured")}

# --------------------------- Server ---------------------------

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.getenv("PORT", "10000")))
