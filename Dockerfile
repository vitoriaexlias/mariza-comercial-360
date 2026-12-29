FROM python:3.12-slim
WORKDIR /app
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    COMERCIAL360_PRIVATE_HOSTED=1 \
    COMERCIAL360_ADMIN_ONLINE=1 \
    COMERCIAL360_STOCK_ONLINE=1 \
    COMERCIAL360_TRANSFERS_ONLINE=1 \
    COMERCIAL360_HISTORY_ONLINE=1
RUN pip install --no-cache-dir openpyxl==3.1.5 xlrd==2.0.2 gunicorn==23.0.0 \
    && useradd --create-home appuser
COPY --chown=appuser:appuser . .
USER appuser
CMD ["sh", "-c", "exec gunicorn --bind 0.0.0.0:${PORT:-8080} --workers 1 --threads 2 --timeout 180 wsgi:application"]

