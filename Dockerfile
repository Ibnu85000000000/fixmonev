FROM python:3.12-slim
ENV PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1 PORT=8000
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
EXPOSE 8000
# 1 worker + beberapa thread: halaman dibangun sekali lalu disimpan di memori
CMD ["sh", "-c", "gunicorn app:app --workers 1 --threads 4 --timeout 300 --bind 0.0.0.0:${PORT}"]
