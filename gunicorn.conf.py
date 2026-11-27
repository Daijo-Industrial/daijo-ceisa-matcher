"""Gunicorn production configuration for daijo-ceisa-matcher."""

import os

bind_host = os.environ.get("BIND_HOST", "127.0.0.1")
port = os.environ.get("PORT", "5000")
bind = f"{bind_host}:{port}"

workers = int(os.environ.get("WEB_CONCURRENCY", "2"))
threads = int(os.environ.get("GUNICORN_THREADS", "4"))
timeout = int(os.environ.get("GUNICORN_TIMEOUT", "120"))
graceful_timeout = 30
keepalive = 5

max_requests = 500
max_requests_jitter = 50
preload_app = True
control_socket_disable = True

accesslog = "-"
errorlog = "-"
loglevel = os.environ.get("LOG_LEVEL", "info")
