
from fastapi import FastAPI
from fastapi.responses import FileResponse
from pydantic import BaseModel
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
        "assistant": "MUZAFFAR AI",
        "message": "Server ishlayapti!"
    }

class ChatRequest(BaseModel):
    message: str

@app.post("/chat")
def chat(request: ChatRequest):
    return {
        "assistant": "MUZAFFAR AI",
        "message": "Xabaringiz qabul qilindi: " + request.message,
        "status": "success"
    }
