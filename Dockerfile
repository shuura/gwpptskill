FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1
WORKDIR /app
COPY server.py /app/server.py
COPY manifest.json /app/manifest.json
COPY payload /app/payload
USER 65532:65532
EXPOSE 8080
CMD ["python", "-u", "/app/server.py"]
