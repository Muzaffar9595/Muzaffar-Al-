
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from openai import OpenAI
import os

app = FastAPI(
    title="MUZAFFAR AI",
    description="Shaxsiy sun'iy intellekt yordamchisi"
)

@app.get("/")
def home():
    return FileResponse("index.html")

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
            detail="OpenAI API kaliti topilmadi"
        )

    try:
        client = OpenAI(api_key=api_key)

        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Sen MUZAFFAR AI nomli aqlli "
                        "shaxsiy yordamchisan. "
                        "Foydalanuvchiga o'zbek tilida "
                        "samimiy va foydali javob ber."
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

    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail="AI serverida xatolik yuz berdi: " + str(e)
        )

