FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY clip_review_studio.py .
# Data (videos/transcripts/output) is mounted at /data; see docker-compose.yml
ENV CRS_DATA=/data CRS_HOST=0.0.0.0 CRS_PORT=8000
EXPOSE 8000
CMD ["python", "clip_review_studio.py"]
