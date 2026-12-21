# Dockerfile per Hugging Face Spaces - MENGHINI Bot
FROM python:3.11-slim

# Evita prompt interattivi
ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PIP_NO_CACHE_DIR=1

WORKDIR /app

# Installa le dipendenze
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copia tutti i file del progetto
COPY . .

# Esponi la porta 7860 (default di Hugging Face Spaces)
EXPOSE 7860
ENV PORT=7860

# Avvia il bot
CMD ["python", "app.py"]
