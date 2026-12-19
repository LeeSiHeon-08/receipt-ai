# 영수증 관리 AI - 클라우드 배포용 (Render, Railway, Fly.io 등)
FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1
RUN apt-get update && apt-get install -y --no-install-recommends libglib2.0-0 && rm -rf /var/lib/apt/lists/*
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
# 데이터는 /var/data (클라우드의 영구 디스크를 여기에 연결)
ENV RECEIPT_DB=/var/data/db.json RECEIPT_RUNS=/var/data/runs
EXPOSE 8000
CMD ["sh", "-c", "uvicorn app:app --host 0.0.0.0 --port ${PORT:-8000}"]
