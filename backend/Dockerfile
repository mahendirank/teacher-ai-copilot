FROM python:3.12-slim

# LibreOffice (headless) converts PPT/PPTX/DOC/DOCX/ODP → PDF so Gemini can
# "see" slides, diagrams and images, not just extracted text.
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice-impress libreoffice-writer \
        fonts-dejavu fonts-liberation \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY main.py .
ENV HOME=/tmp
EXPOSE 8095
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8095"]
