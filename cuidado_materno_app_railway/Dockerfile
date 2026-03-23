FROM python:3.11-slim

RUN apt-get update && apt-get install -y --no-install-recommends \
    libfreetype6-dev libjpeg-dev libpng-dev zlib1g-dev \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY gerar_pdf.py .
COPY server.py .
COPY web/ ./web/
COPY assets/ ./assets/

RUN mkdir -p /app/pdfs

EXPOSE 5000

CMD ["python", "server.py"]
