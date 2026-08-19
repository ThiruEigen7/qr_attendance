import os

# Render sets PORT environment variable (default fallback to 5000 for local dev)
port = os.environ.get("PORT", "5000")
bind = f"0.0.0.0:{port}"

# Worker processes
workers = int(os.environ.get("WEB_CONCURRENCY", "2"))
threads = int(os.environ.get("PYTHON_THREADS", "2"))
timeout = 120

# Logging
accesslog = "-"
errorlog = "-"
loglevel = os.environ.get("LOG_LEVEL", "info")
