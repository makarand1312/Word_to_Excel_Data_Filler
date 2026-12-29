FROM python:3.12-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app/ ./app/
COPY web/ ./web/
COPY run.py .

RUN mkdir -p /app/storage

ENV PORT=8080
ENV HOST=0.0.0.0
EXPOSE 8080

CMD ["python", "run.py"]
