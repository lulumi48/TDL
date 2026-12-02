FROM python:3.13-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt \
    && useradd --system --uid 10001 tdl
COPY app.py drive_store.py excel_import.py kpi_report.py market_project.py market_signals.py report_layout.xltx ./
USER tdl
ENV TDL_PRODUCTION=1 PYTHONUNBUFFERED=1
CMD ["sh", "-c", "exec gunicorn --workers 1 --threads 1 --timeout 100 --bind 0.0.0.0:${PORT:-8080} app:app"]
