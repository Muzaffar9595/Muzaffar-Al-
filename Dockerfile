FROM python:3.12-slim

WORKDIR /app

# Kerakli Python kutubxonalarini o'rnatish
RUN pip install --no-cache-dir \
    openai \
    fastapi \
    uvicorn \
    requests \
    python-dotenv \
    reportlab \
    python-docx \
    openpyxl \
    python-multipart \
    Pillow

# Loyiha fayllarini joylashtirish
COPY . .

# Render porti
EXPOSE 10000

# Serverni ishga tushirish
CMD ["sh", "-c", "uvicorn main:app --host 0.0.0.0 --port ${PORT:-10000}"]
