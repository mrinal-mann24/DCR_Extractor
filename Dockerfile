FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    DCR_DATA_DIR=/data

WORKDIR /app

COPY requirements.txt .
RUN pip install -r requirements.txt gunicorn

COPY dcr_extract.py app.py ./
COPY static ./static

# non-root
RUN useradd --system --uid 10001 --no-create-home dcr
USER dcr

EXPOSE 5000

HEALTHCHECK --interval=30s --timeout=5s --start-period=15s --retries=3 \
  CMD python -c "import urllib.request,sys; sys.exit(0 if urllib.request.urlopen('http://127.0.0.1:5000/api/health',timeout=4).status==200 else 1)"

# ONE worker on purpose: upload jobs live in memory, so every request must hit the same process.
# Concurrency comes from threads. Long timeout because a 180-PDF run takes ~35 s plus upload time.
CMD ["gunicorn", "-k", "gthread", "-w", "1", "--threads", "8", "--timeout", "300", \
     "-b", "0.0.0.0:5000", "--access-logfile", "-", "app:app"]
