
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel
from openai import OpenAI
from pathlib import Path
import os

app = FastAPI(
    title="MUZAFFAR AI",
    description="Shaxsiy sun'iy intellekt yordamchisi",
    version="1.0.0"
)

BASE_DIR = Path(__file__).resolve().parent

@app.get("/")
def home():
    index_file = BASE_DIR / "index.html"

    if index_file.exists():
        return FileResponse(str(index_file))

    return HTMLResponse(
        "<h1>MUZAFFAR AI</h1><p>Server ishlayapti!</p>"
    )

@app.get("/health")
def health():
    return {
        "status": "online",
        "assistant": "MUZAFFAR AI"
    }

class ChatRequest(BaseModel):
    message: str

@app.post("/chat")
def chat(request: ChatRequest):
    api_key = os.getenv("OPENAI_API_KEY")

    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="OPENAI_API_KEY sozlanmagan"
        )

    if not request.message.strip():
        raise HTTPException(
            status_code=400,
            detail="Xabar bo'sh bo'lmasligi kerak"
        )

    try:
        client = OpenAI(api_key=api_key)

        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli kuchli "
                        "shaxsiy sun'iy intellekt yordamchisisan. "
                        "O'zbek tilida javob ber. "
                        "Savollarga aniq, tushunarli va foydali "
                        "javoblar ber. Foydalanuvchiga "
                        "dasturlash, biznes, ta'lim, "
                        "texnologiya va kundalik masalalarda yordam ber."
                    )
                },
                {
                    "role": "user",
                    "content": request.message
                }
            ]
        )

        answer = response.choices[0].message.content

        return {
            "assistant": "MUZAFFAR AI",
            "message": answer,
            "status": "success"
        }

    except Exception:
        raise HTTPException(
            status_code=500,
            detail="AI xizmatida xatolik yuz berdi. API kaliti va serverni tekshiring."
        )
