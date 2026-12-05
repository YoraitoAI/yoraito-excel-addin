FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

WORKDIR /app

# duckdb/pyarrow need libgomp; reportlab uses freetype for PDF text.
RUN apt-get update \
    && apt-get install -y --no-install-recommends libgomp1 libfreetype6 git \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt \
    && python -c "import yoraito_model_diff; print(yoraito_model_diff.__version__)"

COPY app ./app
COPY web ./web
COPY samples ./samples
COPY manifest ./manifest

RUN useradd --create-home --uid 10001 yoraito \
    && chown -R yoraito:yoraito /app
USER yoraito

EXPOSE 8080

# Railway supplies PORT. Proxy headers make request.base_url correct behind TLS.
CMD ["sh", "-c", "uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-8080} --proxy-headers --forwarded-allow-ips=\"*\""]
