
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from openai import OpenAI
from pathlib import Path
import os

app = FastAPI(
    title="MUZAFFAR AI",
    description="Shaxsiy sun'iy intellekt yordamchisi",
    version="2.0.0"
)

# GitHub Pages va mahalliy saytga ruxsat
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://muzaffar9595.github.io",
        "http://localhost:5500",
        "http://127.0.0.1:5500"
    ],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)

BASE_DIR = Path(__file__).resolve().parent


@app.get("/")
def home():
    index_file = BASE_DIR / "index.html"

    if index_file.exists():
        return FileResponse(str(index_file))

    return HTMLResponse("<h1>MUZAFFAR AI Server Online</h1>")


@app.get("/health")
def health():
    return {
        "status": "online",
        "assistant": "MUZAFFAR AI",
        "chat": "/chat",
        "model": "openai/gpt-oss-120b"
    }


class ChatRequest(BaseModel):
    message: str


@app.post("/chat")
def chat(request: ChatRequest):

    api_key = os.getenv("GROQ_API_KEY")

    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="GROQ_API_KEY Render sozlamalarida topilmadi"
        )

    message = request.message.strip()

    if not message:
        raise HTTPException(
            status_code=400,
            detail="Savol bo'sh bo'lmasligi kerak"
        )

    try:
        client = OpenAI(
            api_key=api_key,
            base_url="https://api.groq.com/openai/v1",
            timeout=60.0,
            max_retries=1
        )

        response = client.chat.completions.create(
            model="openai/gpt-oss-120b",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli shaxsiy "
                        "sun'iy intellekt yordamchisisan. "
                        "Doimo o'zbek tilida javob ber. "
                        "Savollarga aniq, tushunarli va "
                        "foydali javob ber. "
                        "Dasturlash, biznes, ta'lim, "
                        "texnologiya va kundalik hayotda yordam ber."
                    )
                },
                {
                    "role": "user",
                    "content": message
                }
            ]
        )

        answer = response.choices[0].message.content

        if not answer:
            raise HTTPException(
                status_code=502,
                detail="AI javobi bo'sh qaytdi"
            )

        return {
            "reply": answer,
            "assistant": "MUZAFFAR AI",
            "status": "success"
        }

    except HTTPException:
        raise

    except Exception as e:
        print("MUZAFFAR AI ERROR:", str(e))

        raise HTTPException(
            status_code=502,
            detail="AI xizmatida xatolik: " + str(e)
        )
