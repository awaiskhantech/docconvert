# ── DocConvert — Production Dockerfile ──
FROM python:3.11-slim

# System deps for pdfplumber (pdfminer needs no extras on slim)
RUN apt-get update && apt-get install -y --no-install-recommends \
    gcc \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Install Python deps first (layer-cached)
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy app
COPY app.py .
COPY templates/ templates/

# Cloud Run sets PORT env var; default 8080
ENV PORT=8080
EXPOSE 8080

# gunicorn: 2 workers, 120s timeout for large PDFs
CMD ["gunicorn", "--bind", "0.0.0.0:8080", "--workers", "2", "--timeout", "120", "--max-requests", "500", "app:app"]
