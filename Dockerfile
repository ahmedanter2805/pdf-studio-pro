FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive

# Install LibreOffice (Office->PDF), Chromium (HTML/MD->PDF), Tesseract Arabic+English OCR, and Arabic/Latin fonts
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice \
    chromium \
    tesseract-ocr \
    tesseract-ocr-ara \
    tesseract-ocr-eng \
    fonts-noto-core \
    fonts-liberation \
    libgl1 \
    libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt /app/
RUN pip install --no-cache-dir -r requirements.txt

COPY . /app/
RUN chmod -R a+rX /app

ENV HOME=/tmp \
    PORT=8765
EXPOSE 8765

CMD ["python", "pdf_engine.py", "--no-browser"]
