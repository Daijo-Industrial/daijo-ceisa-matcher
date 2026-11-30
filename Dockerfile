# Base image Python minimal
FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1
ENV PORT=5000
ENV BIND_HOST=0.0.0.0

WORKDIR /app

# Non-root user untuk keamanan container
RUN groupadd -r appuser && useradd -r -g appuser appuser

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py auth.py reconcile_engine.py gunicorn.conf.py ./
COPY templates/ ./templates/
COPY static/ ./static/

RUN mkdir -p /var/lib/daijo-reconcile/jobs && \
    chown -R appuser:appuser /app /var/lib/daijo-reconcile && \
    chmod 700 /var/lib/daijo-reconcile /var/lib/daijo-reconcile/jobs

USER appuser

EXPOSE 5000

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD ["python3", "-c", "import urllib.request; urllib.request.urlopen('http://127.0.0.1:5000/health', timeout=3).read()"]

CMD ["gunicorn", "-c", "gunicorn.conf.py", "app:app"]
