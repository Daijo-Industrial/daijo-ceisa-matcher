# Base image Python minimal
FROM python:3.11-slim

# Mencegah pembuatan file .pyc dan memastikan output log unbuffered
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1
ENV PORT=5000

# Buat direktori aplikasi
WORKDIR /app

# Buat non-root user untuk keamanan container
RUN groupadd -r appuser && useradd -r -g appuser appuser

# Salin dependencies terlebih dahulu untuk caching layer Docker
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Salin source code aplikasi
COPY app.py reconcile_engine.py ./
COPY templates/ ./templates/

# Berikan hak akses ke non-root user
RUN chown -R appuser:appuser /app

# Beralih ke non-root user
USER appuser

# Expose port aplikasi
EXPOSE 5000

# Jalankan menggunakan Gunicorn production server
CMD ["gunicorn", "--bind", "0.0.0.0:5000", "--workers", "2", "--threads", "4", "--timeout", "120", "app:app"]
