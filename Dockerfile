FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 PIP_NO_CACHE_DIR=1
WORKDIR /app

COPY requirements.txt .
RUN pip install -r requirements.txt

COPY . .
RUN useradd -r -u 10001 app && mkdir -p /app/data && chown -R app /app/data
USER app

EXPOSE 8000
# init-db: tạo bảng + admin đầu tiên (chạy 1 lần trước khi các worker khởi động)
CMD ["sh", "-c", "flask --app app init-db && exec gunicorn app:app -b 0.0.0.0:${PORT:-8000} -w ${WORKERS:-3} --timeout 300 --access-logfile -"]
