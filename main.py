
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

    return HTMLResponse("<h1>MUZAFFAR AI</h1>")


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
    api_key = os.getenv("GROQ_API_KEY")

    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="GROQ_API_KEY sozlanmagan"
        )

    if not request.message.strip():
        raise HTTPException(
            status_code=400,
            detail="Xabar bo'sh bo'lmasligi kerak"
        )

    try:
        client = OpenAI(
            api_key=api_key,
            base_url="https://api.groq.com/openai/v1"
        )

        response = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli shaxsiy "
                        "sun'iy intellekt yordamchisisan. "
                        "O'zbek tilida javob ber. "
                        "Savollarga aniq va tushunarli "
                        "javob ber. Dasturlash, biznes, "
                        "ta'lim va texnologiyada yordam ber."
                    )
                },
                {
                    "role": "user",
                    "content": request.message
                }
            ]
        )

        answer = response.choices[0].message.content

        return {"reply": answer}

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=str(e)
        )
