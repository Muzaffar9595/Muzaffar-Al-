FROM python:3.12-slim

WORKDIR /app

RUN pip install --no-cache-dir openai fastapi uvicorn requests python-dotenv

COPY . .

EXPOSE 10000

CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "10000"]
