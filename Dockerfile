# SSO'S HUB 변환 서버 — 무료 호스팅(Render)용 이미지
#
#   docker build -t ssos-converter .
#   docker run -p 8000:8000 ssos-converter
#
FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive \
    HOME=/tmp

# LibreOffice(오피스 변환) + 한글 폰트(한국어 PDF가 깨지지 않게)
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice-writer \
        libreoffice-impress \
        libreoffice-calc \
        fonts-noto-cjk \
        fonts-noto-cjk-extra \
        fontconfig \
        ca-certificates \
    && fc-cache -f \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

# 구형 .hwp 까지 바꾸고 싶으면 pyhwp 를 함께 설치해요 (없어도 나머지는 동작)
RUN pip install --no-cache-dir "pyhwp==0.1b15" || echo "pyhwp 설치를 건너뜁니다 — HWPX·오피스는 그대로 동작해요"

# 성분 검색기 모듈까지 함께 넣는다 (v1.5.0)
COPY app.py ingredient_api.py ingredient_data.py ./

EXPOSE 8000
# Render 는 PORT 를 넣어 줘요. 없으면 8000.
CMD ["sh", "-c", "uvicorn app:app --host 0.0.0.0 --port ${PORT:-8000}"]
