# 변환 서버 · converter-server

`SSO'S HUB` → `04 파일 변환기` → **오피스 · 한글** 탭이 쓰는 무료 변환 서버예요.
워드·PPT·엑셀·한글 파일을 받아 **PDF**로 돌려줍니다.
나머지 도구(이미지 · PDF · 문서·데이터)는 브라우저 안에서 끝나므로 이 서버가 필요 없어요.

```
POST /convert   multipart/form-data 의 file 하나  →  application/pdf
GET  /health    {"ok":true, "libreoffice":true, "hwp":false, ...}
```

## 어떤 파일이 되나요

| 형식 | 방법 | 결과 |
| --- | --- | --- |
| `docx` `pptx` `xlsx` `odt` `rtf` `txt` (`doc` `ppt`도 시도) | LibreOffice | 원본 배치 그대로 PDF |
| `hwpx` | LibreOffice 먼저 → 안 되면 XML에서 글자 추출 | 보통 원본과 비슷 · 안 되면 글자만 (배치 달라짐) |
| `hwp` (구형) | pyhwp(`hwp5odt`) → ODT → PDF, 없으면 글자만 | 서식은 원본과 다를 수 있음 |

- 한 파일 최대 **40MB**(`MAX_MB`), 변환 제한 시간 **180초**(`CONVERT_TIMEOUT`).
- 변환은 한 번에 하나씩 처리해요(무료 서버 메모리 보호 + LibreOffice 프로필 잠금 방지).
- 임시 폴더에 받아서 변환하고, 응답을 돌려준 뒤 **바로 지워요**.

## 1. 내 컴퓨터에서 돌리기 (가장 빠름 · 무료)

LibreOffice가 먼저 필요해요.

```bash
# macOS
brew install --cask libreoffice

# Windows · Linux
# https://ko.libreoffice.org/download/ 에서 설치 (soffice 가 PATH 에 있어야 해요)
```

그다음 서버를 켜요.

```bash
cd converter-server
python3 -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
uvicorn app:app --host 0.0.0.0 --port 8000
```

- 허브를 **내 컴퓨터에서 연 경우**: 변환기 서버 주소에 `http://127.0.0.1:8000`
- **같은 와이파이의 아이폰/아이패드**에서 쓰려면: 컴퓨터의 내부 IP를 넣어요.
  `ifconfig`(mac) / `ipconfig`(Windows)로 확인 → 예: `http://192.168.0.7:8000`
  (서버는 위처럼 `--host 0.0.0.0` 으로 켜야 해요)
- ⚠️ 허브를 **https 주소**(Cloudflare Pages 등)로 열었다면 브라우저가 `http://192.168…`
  요청을 막아요(혼합 콘텐츠). 그럴 땐 아래처럼 서버도 https 로 올리거나, 허브를 로컬 파일로 열어요.

## 2. Docker로 돌리기

```bash
cd converter-server
docker build -t ssos-converter .
docker run --rm -p 8000:8000 ssos-converter
```

이미지에 LibreOffice와 한글 폰트(Noto Sans CJK)가 들어 있어요.

## 3. Render 무료 플랜에 올리기 (집에 컴퓨터가 없을 때)

1. GitHub에 이 `converter-server` 폴더를 저장소로 올려요.
2. [render.com](https://render.com) 가입 → **New +** → **Web Service** → 저장소 선택.
3. Render가 `Dockerfile`을 자동으로 찾아요. Instance Type은 **Free**.
4. **Deploy** → 5~10분 뒤 `https://내-서버.onrender.com` 주소가 나와요.
5. 허브 변환기의 `변환 서버 주소` 칸에 붙여넣고 **연결 확인**.

무료 플랜의 한계:

- 메모리 **512MB** — 큰 PPT/스캔 PDF는 실패할 수 있어요.
- 15분 동안 요청이 없으면 잠들어요 → 첫 변환이 **30~60초** 걸릴 수 있어요.
- 한 달 사용 시간 제한이 있어요. 자주 쓴다면 유료(2GB)로 올리는 편이 안정적이에요.

> 다른 무료 대안: Hugging Face Spaces(Docker), Fly.io, Koyeb. 방식은 같아요 —
> Dockerfile이 있는 폴더를 올리고 주소를 받아 오면 돼요.

## 4. API 직접 쓰기

```bash
curl -F "file=@문서.docx" https://내-서버.onrender.com/convert -o 문서.pdf
curl https://내-서버.onrender.com/health
```

## 5. 보안 · 프라이버시

- 서버는 받은 파일을 **임시 폴더에서만** 쓰고 응답 후 지워요. 로그에 파일 내용을 남기지 않아요.
- 로그인 기능이 없어요. **주소를 아는 사람은 누구나 쓸 수 있으니** 주소를 공개하지 마세요.
  필요하면 `ALLOW_ORIGINS` 에 허브 주소만 넣어 다른 사이트에서 못 쓰게 막을 수 있어요.
- 남의 서버 주소는 변환기에 넣지 마세요 — 올린 파일을 그 사람이 볼 수 있어요.

| 환경 변수 | 기본값 | 설명 |
| --- | --- | --- |
| `PORT` | 8000 | 듣는 포트 (Render가 넣어 줘요) |
| `MAX_MB` | 40 | 파일 하나 최대 크기 |
| `CONVERT_TIMEOUT` | 180 | 변환 제한 시간(초) |
| `ALLOW_ORIGINS` | `*` | 허용할 사이트, 쉼표로 여러 개 (예: `https://내허브.pages.dev`) |

## 파일

```
converter-server/
├── app.py            FastAPI 앱 (변환 로직 전부)
├── requirements.txt  fastapi · uvicorn · python-multipart (+ 선택 pyhwp)
├── Dockerfile        LibreOffice + 한글 폰트 포함 이미지
└── README.md         이 문서
```

## 문제가 생기면

- **`연결 실패`** — 주소 끝에 `/` 가 없는지, 서버가 자고 있지는 않은지 확인(한 번 더 누르면 깨어나요).
- **`LibreOffice 가 없어요`** — Docker로 올렸는지 확인. 로컬이면 `soffice` 가 PATH에 있는지 확인.
- **한글이 네모(□)로 보여요** — 서버에 한글 폰트가 없어요. Dockerfile의 `fonts-noto-cjk` 를 쓰면 해결돼요.
- **큰 파일이 실패해요** — 무료 512MB 한계예요. 나눠서 올리거나 유료 플랜·로컬 서버를 써요.
