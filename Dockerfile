# Build stage
FROM maven:3.9.4-eclipse-temurin-21 AS build
WORKDIR /app
COPY . .
RUN mvn clean install -DskipTests

# Run stage
FROM eclipse-temurin:21-jre
WORKDIR /app

# Install LibreOffice (for watermark-free 1:1 Word/Excel -> PDF), fonts, and Python venv for pdf2docx / pdfplumber / PyMuPDF
RUN apt-get update && apt-get install -y --no-install-recommends \
    libfontconfig1 \
    fonts-dejavu-core \
    fonts-liberation \
    libreoffice-writer \
    libreoffice-calc \
    libreoffice-common \
    python3 \
    python3-venv \
    && rm -rf /var/lib/apt/lists/*

# Pin PyMuPDF < 1.25 for pdf2docx 0.5.8 compatibility
RUN python3 -m venv /opt/venv \
    && /opt/venv/bin/pip install --no-cache-dir --upgrade pip \
    && /opt/venv/bin/pip install --no-cache-dir \
        "PyMuPDF==1.24.14" \
        "pdf2docx==0.5.8" \
        "pdfplumber" \
        "openpyxl"

COPY --from=build /app/Backend/target/pdfai-backend-0.0.1-SNAPSHOT.jar app.jar
COPY Backend/scripts/converters.py /app/converters.py

EXPOSE 8080
ENTRYPOINT ["java", "-Djava.awt.headless=true", "-XX:+UseContainerSupport", "-XX:MaxRAMPercentage=45.0", "-jar", "app.jar"]
