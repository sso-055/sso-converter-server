"""
SSO'S HUB — 무료 문서 변환 서버
==============================

오피스 문서(DOCX · PPTX · XLSX · ODT · RTF)와 한글(HWPX · HWP)을 PDF로 바꿔 주는
아주 작은 FastAPI 서버예요. SSO'S HUB 의 `04 파일 변환기` → `오피스 · 한글` 탭이
이 서버의 `/convert` 로 파일을 보내고 PDF를 돌려받습니다.

엔드포인트
  GET  /          서버가 살아 있는지 (사람이 보는용)
  GET  /health    {"ok": true, "libreoffice": true, "hwp": true, ...}
  POST /convert   multipart/form-data 의 `file` 하나 → application/pdf

미디어 검색 (2026-12-04 추가 · SSO'S HUB 미디어 플레이어가 씀 · CORS 허용)
  GET /youtube/suggest?q=기      유튜브 검색어 자동완성 (Google/YouTube Suggest)
  GET /youtube/search?q=기차     유튜브 영상 검색 (id·제목·채널·썸네일·길이)
  GET /chzzk/search?q=소녀      치지직 채널·방송·영상 검색
  GET /twitch/search?q=asmr     트위치 채널 검색 (공개 GQL)
  · 외부 응답은 짧게 메모리에 담아 두어(60초) 같은 검색을 다시 빠르게 돌려준다.

가사로 노래 찾기 (2026-12-05 추가 · v1.4.0 · SSO'S HUB 플레이리스트 페이지)
  GET /lyrics/search?q=가사한줄   가사 → 곡 후보 + 실제 등록된 플랫폼 주소만
  · 유튜브 검색으로 후보를 뽑고 LRCLIB 가사 DB로 그 가사가 맞는지 확인한 뒤
    Apple Music(iTunes) · YouTube · YouTube Music · Deezer 에 있는 곳만 links 에 넣는다.
  · v1.4.1: 정확히 맞는 곡이 없고 한글로 적혀 있으면(예: "비커즈 아임 해피 클랩 어롱")
    한글 발음 사전으로 영어 가사로 되살려 다시 찾고 guess: true 로 1~3곡을 추측해 준다.
  · v1.4.2: 1순위를 '가사 본문 검색'(멜론 가사 검색)으로 바꿨다 — 유튜브는 제목만 보므로
    가사로 찾을 때는 쓰지 않는다(공식 영상 주소 확인용으로만). 가사가 딱 맞지 않으면
    가사 일부가 겹치는 후보나 '가사·공식 음원' 영상을 guess: true 로 1~3곡 추측해 준다.

변환 방식
  · DOCX · PPTX · XLSX · ODT · RTF · TXT → LibreOffice(soffice) → PDF  (배치 그대로)
  · HWPX → 안의 XML(hp:t)에서 글을 뽑아 PDF                    (배치는 조금 달라요)
  · HWP  → pyhwp(hwp5odt/hwp5txt)가 있으면 ODT→PDF, 없으면 글만 뽑아 PDF

환경 변수
  PORT              듣는 포트 (Render가 넣어 줘요)
  MAX_MB            파일 하나 최대 MB (기본 40)
  CONVERT_TIMEOUT   변환 제한 시간 초 (기본 180)
  ALLOW_ORIGINS     허용할 사이트 주소, 쉼표로 여러 개 (기본 *)
"""

from __future__ import annotations

import asyncio
import base64
import gzip
import html
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
import unicodedata
import zipfile
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from pydantic import BaseModel
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response

# 성분 검색기 (2026-12-05 추가 · v1.5.0) — /ingredient/* 라우트
from ingredient_api import (api_analyze, api_search_ingredient, api_search_product,
                           api_status, router as ingredient_router)

APP_VERSION = "1.5.0"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/125.0 Safari/537.36")
MAX_MB = int(os.getenv("MAX_MB", "40"))
TIMEOUT = int(os.getenv("CONVERT_TIMEOUT", "180"))

# LibreOffice 가 바로 처리하는 형식
OFFICE_EXTS = {".docx", ".pptx", ".xlsx", ".odt", ".rtf", ".txt", ".doc", ".ppt"}
# 나머지(한글)
HWP_EXTS = {".hwpx", ".hwp"}
SUPPORTED = OFFICE_EXTS | HWP_EXTS

app = FastAPI(title="SSO'S HUB Converter", version=APP_VERSION)

_origins = [o.strip() for o in os.getenv("ALLOW_ORIGINS", "*").split(",") if o.strip()]
try:
    app.include_router(ingredient_router)
except Exception:  # 라우터 등록이 안 되는 환경에서도 아래 개별 라우트가 있어요
    pass

app.add_middleware(
    CORSMiddleware,
    allow_origins=_origins or ["*"],
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"],
)

# LibreOffice 는 한 번에 하나만 돌리는 게 안전해요 (무료 서버 메모리 · 프로필 잠금)
_convert_lock = asyncio.Lock()

# ── 바깥 검색 결과를 60초만 담아 두는 아주 작은 기억 ────────────
_CACHE: dict[str, tuple[float, dict]] = {}
CACHE_TTL = 60


def cache_get(key: str):
    hit = _CACHE.get(key)
    if not hit:
        return None
    at, value = hit
    if time.time() - at > CACHE_TTL:
        _CACHE.pop(key, None)
        return None
    return value


def cache_put(key: str, value: dict) -> dict:
    if len(_CACHE) > 400:          # 무한히 커지지 않게 오래된 것부터 비운다
        for k in list(_CACHE)[:200]:
            _CACHE.pop(k, None)
    _CACHE[key] = (time.time(), value)
    return value


def fetch_text(url: str, timeout: int = 8, headers: dict | None = None) -> str:
    """바깥 페이지를 UTF-8 글자로. gzip 으로 와도 풀어서 돌려준다."""
    req = Request(url, headers={
        "User-Agent": UA,
        "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.6",
        "Accept": "*/*",
        **(headers or {}),
    })
    with urlopen(req, timeout=timeout) as res:
        raw = res.read()
        if res.headers.get("Content-Encoding") == "gzip":
            raw = gzip.decompress(raw)
        charset = res.headers.get_content_charset() or "utf-8"
        try:
            return raw.decode("utf-8")
        except UnicodeDecodeError:
            return raw.decode(charset, "replace")


def fetch_json(url: str, timeout: int = 8, headers: dict | None = None):
    return json.loads(fetch_text(url, timeout, headers))


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    for path in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice"):
        if Path(path).exists():
            return path
    return None


def has_pyhwp() -> bool:
    return bool(shutil.which("hwp5odt") or shutil.which("hwp5txt"))


def run(cmd: list[str], timeout: int = TIMEOUT) -> subprocess.CompletedProcess:
    return subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=timeout,
        check=False,
        env={**os.environ, "HOME": os.getenv("HOME", "/tmp")},
    )


def soffice_to_pdf(src: Path, outdir: Path) -> Path | None:
    """LibreOffice 로 PDF를 만든다. 실패하면 None."""
    soffice = find_soffice()
    if not soffice:
        return None
    outdir.mkdir(parents=True, exist_ok=True)
    profile = tempfile.mkdtemp(prefix="lo-profile-")
    try:
        run(
            [
                soffice,
                "--headless",
                "--norestore",
                "--nologo",
                "--nolockcheck",
                "--nodefault",
                "--nofirststartwizard",
                f"-env:UserInstallation={Path(profile).as_uri()}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(outdir),
                str(src),
            ]
        )
    finally:
        shutil.rmtree(profile, ignore_errors=True)

    exact = outdir / (src.stem + ".pdf")
    if exact.exists() and exact.stat().st_size > 0:
        return exact
    for p in sorted(outdir.glob("*.pdf")):
        if p.stat().st_size > 0:
            return p
    return None


def text_to_pdf(text: str, outdir: Path, stem: str) -> Path | None:
    """글만 있는 PDF — LibreOffice 에 UTF-8 텍스트를 넘겨 만든다."""
    if not text.strip():
        return None
    outdir.mkdir(parents=True, exist_ok=True)
    src = outdir / (stem + ".txt")
    # LibreOffice 가 인코딩을 확실히 알도록 BOM 을 붙인다
    src.write_text(text, encoding="utf-8-sig")
    return soffice_to_pdf(src, outdir)


def hwpx_text(src: Path) -> str:
    """HWPX(zip+XML)에서 문단 글자를 뽑는다."""
    chunks: list[str] = []
    with zipfile.ZipFile(src) as z:
        names = [n for n in z.namelist() if re.match(r"Contents/section\d+\.xml$", n, re.I)]
        names.sort(key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        for name in names:
            xml = z.read(name).decode("utf-8", "replace")
            for para in re.findall(r"<hp:p[ >].*?</hp:p>", xml, flags=re.S):
                texts = re.findall(r"<hp:t[^>]*>(.*?)</hp:t>", para, flags=re.S)
                if texts:
                    line = html.unescape("".join(texts)).strip()
                    if line:
                        chunks.append(line)
    return "\n".join(chunks)


def hwp_to_pdf(src: Path, outdir: Path, stem: str) -> Path | None:
    """구형 HWP — pyhwp 가 있으면 ODT 로, 없으면 글만 뽑아 PDF 로."""
    odt_tool = shutil.which("hwp5odt")
    txt_tool = shutil.which("hwp5txt")

    if odt_tool:
        odt = outdir / (stem + ".odt")
        outdir.mkdir(parents=True, exist_ok=True)
        for args in ([str(src), "-o", str(odt)], [str(src), "--output", str(odt)]):
            try:
                run([odt_tool, *args])
            except Exception:
                continue
            if odt.exists() and odt.stat().st_size > 0:
                pdf = soffice_to_pdf(odt, outdir)
                if pdf:
                    return pdf

    if txt_tool:
        try:
            res = run([txt_tool, str(src)])
            text = res.stdout.decode("utf-8", "replace")
        except Exception:
            text = ""
        if text.strip():
            return text_to_pdf(text, outdir, stem)

    return None


def convert_sync(data: bytes, ext: str, stem: str) -> tuple[bytes, str]:
    """실제 변환 (블로킹). (pdf bytes, 내려줄 파일 이름) 을 돌려준다."""
    if not data:
        raise HTTPException(status_code=400, detail="빈 파일이에요.")
    if len(data) > MAX_MB * 1024 * 1024:
        raise HTTPException(status_code=413, detail=f"{MAX_MB}MB 가 넘는 파일은 바꿀 수 없어요.")

    with tempfile.TemporaryDirectory(prefix="cvt-") as tmp:
        tmpdir = Path(tmp)
        src = tmpdir / ("input" + ext)
        src.write_bytes(data)
        outdir = tmpdir / "out"
        outdir.mkdir(exist_ok=True)

        pdf: Path | None = None
        note = ""

        if ext in OFFICE_EXTS:
            pdf = soffice_to_pdf(src, outdir)
            if pdf is None:
                raise HTTPException(
                    status_code=503,
                    detail="LibreOffice 가 없거나 변환에 실패했어요. 서버 로그를 확인해 주세요.",
                )
        elif ext == ".hwpx":
            # 1) LibreOffice 가 최신이면 바로, 2) 아니면 글을 뽑아 PDF
            pdf = soffice_to_pdf(src, outdir)
            if pdf is None:
                text = hwpx_text(src)
                if not text.strip():
                    raise HTTPException(status_code=422, detail="HWPX 안에서 글을 찾지 못했어요.")
                pdf = text_to_pdf(text, outdir, "hwpx")
                note = " (글자만 추출 · 서식은 원본과 달라요)"
        elif ext == ".hwp":
            pdf = hwp_to_pdf(src, outdir, "hwp")
            if pdf is None:
                raise HTTPException(
                    status_code=422,
                    detail="구형 HWP 를 바꾸지 못했어요. 한글에서 PDF나 HWPX로 저장해 다시 올려 주세요.",
                )
            note = " (한글 서식은 원본과 다를 수 있어요)"
        else:
            raise HTTPException(status_code=415, detail="지원하지 않는 형식이에요.")

        if pdf is None or not pdf.exists():
            raise HTTPException(status_code=500, detail="PDF를 만들지 못했어요.")

        out = pdf.read_bytes()
        if not out:
            raise HTTPException(status_code=500, detail="빈 PDF가 만들어졌어요.")
        return out, f"{stem}.pdf"


@app.get("/")
def root():
    return {
        "name": "SSO'S HUB Converter",
        "version": APP_VERSION,
        "convert": "POST /convert (multipart `file`)",
        "health": "/health",
        "search": ["/youtube/suggest?q=", "/youtube/search?q=",
                   "/chzzk/search?q=", "/twitch/search?q="],
        "lyrics": ["/lyrics/search?q="],
        "ingredient": ["/ingredient/search-product?q=&field=", "/ingredient/search-by-ingredient?q=&field=",
                       "/ingredient/analyze", "/ingredient/status"],
        "ai": ["/ai/transcribe", "/ai/transcribe-summarize", "/ai/summarize-text", "/ai/quiz", "/ai/grade"],
    }


@app.get("/health")
def health():
    return {
        "ok": True,
        "version": APP_VERSION,
        "libreoffice": find_soffice() is not None,
        "hwp": has_pyhwp(),
        "max_mb": MAX_MB,
        "timeout": TIMEOUT,
        "ingredient": True,
        "ai": {"groq": bool(GROQ_API_KEY), "gemini": bool(GEMINI_API_KEY),
               "groq_model": GROQ_MODEL, "groq_chain": GROQ_CHAT_MODELS,
               "groq_light": GROQ_LIGHT_MODELS, "gemini_model": GEMINI_MODEL},
    }


@app.post("/convert")
async def convert(file: UploadFile = File(...)):
    ext = Path(file.filename or "").suffix.lower()
    if ext not in SUPPORTED:
        raise HTTPException(
            status_code=415,
            detail="지원하지 않는 형식이에요 · " + ", ".join(sorted(x.lstrip(".") for x in SUPPORTED)),
        )

    chunks: list[bytes] = []
    size = 0
    while True:
        chunk = await file.read(1024 * 1024)
        if not chunk:
            break
        size += len(chunk)
        if size > MAX_MB * 1024 * 1024:
            raise HTTPException(status_code=413, detail=f"{MAX_MB}MB 가 넘는 파일은 바꿀 수 없어요.")
        chunks.append(chunk)
    data = b"".join(chunks)
    stem = re.sub(r"[\\/:*?\"<>|\r\n]+", "_", Path(file.filename or "document").stem).strip() or "document"

    try:
        async with _convert_lock:
            pdf_bytes, name = await asyncio.to_thread(convert_sync, data, ext, stem)
    except HTTPException:
        raise
    except subprocess.TimeoutExpired:
        raise HTTPException(status_code=504, detail="변환이 너무 오래 걸려서 멈췄어요. 파일이 큰지 확인해 주세요.")
    except Exception as exc:  # pragma: no cover - 예상 못 한 오류
        raise HTTPException(status_code=500, detail=f"변환 중 문제가 생겼어요: {exc}") from exc

    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}",
            "Cache-Control": "no-store",
        },
    )


# =========================================================
# 미디어 검색 — 유튜브 · 치지직 · 트위치 공개 검색을 대신 불러 준다
# =========================================================


def yt_suggest_sync(q: str) -> list[str]:
    """Google/YouTube Suggest(JSONP) → 추천 검색어 목록"""
    url = ("https://suggestqueries.google.com/complete/search?client=youtube&ds=yt"
           "&hl=ko&ie=UTF-8&oe=UTF-8&q=" + quote(q))
    text = fetch_text(url, timeout=6)
    start, end = text.find("["), text.rfind("]")
    if start < 0 or end < start:
        return []
    data = json.loads(text[start:end + 1])
    out: list[str] = []
    if len(data) > 1 and isinstance(data[1], list):
        for row in data[1]:
            word = row[0] if isinstance(row, list) and row else (row if isinstance(row, str) else "")
            word = html.unescape(str(word)).strip()
            if word and word not in out:
                out.append(word)
    return out[:10]


def _walk(node, key: str):
    """응답 JSON 안에서 이름이 key 인 덩어리를 전부 찾아낸다."""
    if isinstance(node, dict):
        for k, v in node.items():
            if k == key and isinstance(v, dict):
                yield v
            else:
                yield from _walk(v, key)
    elif isinstance(node, list):
        for v in node:
            yield from _walk(v, key)


# ── 유튜브 검색 ──────────────────────────────────────────────
#  2026-12-04 고침: 예전에는 https://www.youtube.com/results HTML 을 긁었다.
#  그런데 데이터센터 IP(Render)에서 그 주소를 열면 유튜브가 302 로
#  google.com/sorry(로봇 확인)로 튕기고, 그 화면이 다시 원래 주소로 되돌려
#  보내서 urllib 이 "HTTP Error 302 ... infinite loop" 로 죽었다. (유튜브
#  자동완성은 suggestqueries.google.com 이라 멀쩡했고, 검색만 실패했다.)
#  그래서 유튜브 웹 스스로 쓰는 JSON 검색 API(InnerTube)를 직접 부른다.
#  쿠키·로그인·추가 패키지(yt-dlp 등) 없이 표준 라이브러리만 쓴다.
#  /youtube/suggest 의 추천검색어 경로는 그대로 둔다.
YT_IT_URL = "https://www.youtube.com/youtubei/v1/search?prettyPrint=false"
YT_IT_KEY = "AIzaSyAO_FJ2SlqU8Q4STEHLGCilw_Y9_11qcW8"   # 유튜브 웹이 공개로 쓰는 키
YT_VIDEO_ONLY = "EgIQAQ%3D%3D"                            # 검색 필터: 동영상만
YT_CLIENTS = (
    {"clientName": "WEB", "clientVersion": "2.20261201.00.00", "hl": "ko", "gl": "KR"},
    {"clientName": "WEB", "clientVersion": "2.20241204.01.00", "hl": "ko", "gl": "KR"},
)


def _yt_item(vid: str, title: str, channel: str, dur: str, thumb: str) -> dict:
    if thumb.startswith("//"):
        thumb = "https:" + thumb
    return {
        "id": vid, "title": html.unescape(title or "").strip(),
        "channel": html.unescape(channel or "").strip(),
        "thumbnail": thumb or "", "duration": dur or "",
        "url": "https://www.youtube.com/watch?v=" + vid,
    }


def _yt_from_renderer(v: dict) -> dict | None:
    """videoRenderer 한 덩어리 → 목록 항목"""
    vid = v.get("videoId") or ""
    if not vid:
        return None
    tr = v.get("title") or {}
    title = ""
    if isinstance(tr.get("runs"), list) and tr["runs"]:
        title = tr["runs"][0].get("text", "")
    elif tr.get("simpleText"):
        title = tr["simpleText"]
    owner = v.get("ownerText") or v.get("longBylineText") or {}
    channel = ""
    if isinstance(owner.get("runs"), list) and owner["runs"]:
        channel = owner["runs"][0].get("text", "")
    dur = (v.get("lengthText") or {}).get("simpleText", "")
    thumbs = (((v.get("thumbnail") or {}).get("thumbnails")) or [])
    thumb = thumbs[-1].get("url", "") if thumbs else ""
    return _yt_item(vid, title, channel, dur, thumb)


def _yt_from_lockup(v: dict) -> dict | None:
    """lockupViewModel 한 덩어리 → 목록 항목 (유튜브가 새로 쓰는 카드 모양)"""
    vid = (v.get("contentId") or "").strip()
    if not re.fullmatch(r"[A-Za-z0-9_-]{11}", vid):
        return None
    kind = v.get("contentType") or ""
    if kind and kind != "LOCKUP_CONTENT_TYPE_VIDEO":
        return None
    md = ((v.get("metadata") or {}).get("lockupMetadataViewModel") or {})
    title = ((md.get("title") or {}).get("content") or "").strip()
    channel = ""
    rows = (((md.get("metadata") or {}).get("contentMetadataViewModel") or {}).get("metadataRows")) or []
    for row in rows:
        for part in (row.get("metadataParts") or []):
            txt = ((part.get("text") or {}).get("content") or "").strip()
            if txt:
                channel = txt
                break
        if channel:
            break
    thumb = ""
    for tv in _walk(v.get("contentImage") or {}, "thumbnailViewModel"):
        sources = (((tv.get("image") or {}).get("sources")) or [])
        if sources:
            thumb = sources[-1].get("url") or sources[0].get("url") or ""
            break
    return _yt_item(vid, title, channel, "", thumb)


def _yt_collect(data: dict, limit: int) -> list[dict]:
    """검색 응답 JSON → 영상 목록 (videoRenderer 우선, 없으면 lockupViewModel)"""
    out: list[dict] = []
    seen: set[str] = set()
    for v in _walk(data, "videoRenderer"):
        item = _yt_from_renderer(v)
        if item and item["id"] not in seen:
            seen.add(item["id"])
            out.append(item)
        if len(out) >= limit:
            return out
    if out:
        return out
    for v in _walk(data, "lockupViewModel"):
        item = _yt_from_lockup(v)
        if item and item["id"] not in seen:
            seen.add(item["id"])
            out.append(item)
        if len(out) >= limit:
            break
    return out


def _yt_innertube(q: str, limit: int, params: str | None, client: dict) -> list[dict]:
    payload: dict = {"context": {"client": dict(client)}, "query": q}
    if params:
        payload["params"] = params
    req = Request(
        YT_IT_URL + "&key=" + YT_IT_KEY,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "User-Agent": UA,
            "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.6",
            "Origin": "https://www.youtube.com",
            "X-YouTube-Client-Name": "1",
            "X-YouTube-Client-Version": client["clientVersion"],
        },
        method="POST",
    )
    with urlopen(req, timeout=10) as res:
        data = json.loads(res.read().decode("utf-8", "replace"))
    if isinstance(data, dict) and data.get("error"):
        raise RuntimeError("유튜브 응답 오류: " + str((data.get("error") or {}).get("message"))[:80])
    return _yt_collect(data, limit)


def yt_search_sync(q: str, limit: int) -> list[dict]:
    """유튜브 영상 검색 — InnerTube JSON API.

    짧은 시간에 여러 번 부르면 유튜브가 '빈 껍데기'(검색 칸만 있고 결과 카드가
    하나도 없는 응답)를 슬쩍 돌려줄 때가 있다. 그래서 결과가 비면 바로 포기하지
    않고 클라이언트 판·필터를 바꿔 잠깐 쉬며 다시 묻는다(최대 3번).
    """
    tries = (
        (YT_CLIENTS[0], YT_VIDEO_ONLY, 0.0),
        (YT_CLIENTS[1], YT_VIDEO_ONLY, 0.35),
        (YT_CLIENTS[0], None, 0.7),
    )
    last_exc: Exception | None = None
    for client, params, pause in tries:
        if pause:
            time.sleep(pause)
        try:
            items = _yt_innertube(q, limit, params, client)
        except Exception as exc:      # 네트워크·차단·형식 변경 → 다음 방법
            last_exc = exc
            continue
        if items:
            return items
    if last_exc is not None:
        raise last_exc
    return []


def chzzk_search_sync(q: str, limit: int) -> list[dict]:
    """치지직 공개 검색 — 채널 · 라이브 · 영상을 한 목록으로"""
    out: list[dict] = []
    seen: set[str] = set()
    base = "https://api.chzzk.naver.com/service/v1/search/"
    qs = "?keyword=" + quote(q) + "&offset=0&size=" + str(max(1, limit))

    try:
        data = fetch_json(base + "channels" + qs, timeout=7)
        for row in (data.get("content") or {}).get("data") or []:
            ch = row.get("channel") or {}
            cid = ch.get("channelId") or ""
            if not cid or cid in seen:
                continue
            seen.add(cid)
            out.append({
                "type": "channel", "id": cid,
                "title": ch.get("channelName") or "",
                "sub": "팔로워 " + f"{int(ch.get('followerCount') or 0):,}" if ch.get("followerCount") else "채널",
                "thumbnail": ch.get("channelImageUrl") or "",
                "url": "https://chzzk.naver.com/" + cid,
            })
    except Exception:
        pass

    try:
        data = fetch_json(base + "lives" + qs, timeout=7)
        for row in (data.get("content") or {}).get("data") or []:
            lv = row.get("live") or {}
            cid = lv.get("channelId") or ""
            if not cid:
                continue
            out.insert(0, {
                "type": "live", "id": cid,
                "title": lv.get("liveTitle") or "",
                "sub": "LIVE · " + (lv.get("channelName") or "") if lv.get("channelName") else "LIVE",
                "thumbnail": (lv.get("liveImageUrl") or "").replace("{type}", "480"),
                "url": "https://chzzk.naver.com/live/" + cid,
            })
    except Exception:
        pass

    if len(out) < limit:
        try:
            data = fetch_json(base + "videos" + qs, timeout=7)
            for row in (data.get("content") or {}).get("data") or []:
                vd = row.get("video") or {}
                no = vd.get("videoNo")
                if not no:
                    continue
                out.append({
                    "type": "video", "id": str(no),
                    "title": vd.get("videoTitle") or "",
                    "sub": (vd.get("channel") or {}).get("channelName") or "영상",
                    "thumbnail": (vd.get("thumbnailImageUrl") or "").replace("{type}", "480"),
                    "url": "https://chzzk.naver.com/video/" + str(no),
                })
        except Exception:
            pass

    return out[:limit]


TWITCH_GQL = "https://gql.twitch.tv/gql"
TWITCH_CLIENT = "kimne78kx3ncx6brgo4mv6wki5h1ko"   # 트위치 웹이 공개로 쓰는 클라이언트 ID
TWITCH_Q = ("query Search($q: String!){ searchFor(userQuery:$q, platform:\"web\", target:null)"
            "{ channels { items { ... on User { login displayName stream { viewersCount game { name } } } } } } }")


def twitch_search_sync(q: str, limit: int) -> list[dict]:
    body = json.dumps({"query": TWITCH_Q, "variables": {"q": q}}).encode("utf-8")
    req = Request(TWITCH_GQL, data=body, headers={
        "Client-ID": TWITCH_CLIENT, "Content-Type": "application/json", "User-Agent": UA,
    })
    with urlopen(req, timeout=8) as res:
        data = json.loads(res.read().decode("utf-8", "replace"))
    items = (((data.get("data") or {}).get("searchFor") or {}).get("channels") or {}).get("items") or []
    out: list[dict] = []
    for u in items:
        login = u.get("login") or ""
        if not login:
            continue
        st = u.get("stream") or None
        out.append({
            "id": login, "title": u.get("displayName") or login,
            "live": bool(st),
            "sub": (("LIVE · " + f"{int(st.get('viewersCount') or 0):,}" + "명") if st else "오프라인"),
            "game": ((st or {}).get("game") or {}).get("name") or "",
            "thumbnail": ("https://static-cdn.jtvnw.net/previews-ttv/live_user_" + login + "-320x180.jpg") if st else "",
            "url": "https://www.twitch.tv/" + login,
        })
        if len(out) >= limit:
            break
    return out


def _need_q(q: str) -> str:
    q = (q or "").strip()
    if not q:
        raise HTTPException(status_code=400, detail="검색어(q)를 넣어 주세요.")
    return q[:80]


@app.get("/youtube/suggest")
async def youtube_suggest(q: str = Query("")):
    word = _need_q(q)
    key = "yts:" + word
    hit = cache_get(key)
    if hit is None:
        try:
            hit = {"ok": True, "q": word,
                   "items": await asyncio.to_thread(yt_suggest_sync, word)}
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"유튜브 자동완성을 불러오지 못했어요: {exc}") from exc
        cache_put(key, hit)
    return hit


@app.get("/youtube/search")
async def youtube_search(q: str = Query(""), limit: int = Query(8, ge=1, le=20)):
    word = _need_q(q)
    key = f"yty:{word}:{limit}"
    hit = cache_get(key)
    if hit is None:
        try:
            items = await asyncio.to_thread(yt_search_sync, word, limit)
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"유튜브 검색에 실패했어요: {exc}") from exc
        hit = cache_put(key, {"ok": True, "q": word, "items": items})
    return hit


@app.get("/chzzk/search")
async def chzzk_search(q: str = Query(""), limit: int = Query(8, ge=1, le=20)):
    word = _need_q(q)
    key = f"cz:{word}:{limit}"
    hit = cache_get(key)
    if hit is None:
        try:
            items = await asyncio.to_thread(chzzk_search_sync, word, limit)
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"치지직 검색에 실패했어요: {exc}") from exc
        hit = cache_put(key, {"ok": True, "q": word, "items": items})
    return hit


@app.get("/twitch/search")
async def twitch_search(q: str = Query(""), limit: int = Query(8, ge=1, le=20)):
    word = _need_q(q)
    key = f"tw:{word}:{limit}"
    hit = cache_get(key)
    if hit is None:
        try:
            items = await asyncio.to_thread(twitch_search_sync, word, limit)
        except Exception as exc:
            raise HTTPException(status_code=502, detail=f"트위치 검색에 실패했어요: {exc}") from exc
        hit = cache_put(key, {"ok": True, "q": word, "items": items})
    return hit


# =========================================================
# 가사로 노래 찾기 — GET /lyrics/search  (v1.4.3)
# ---------------------------------------------------------
# 가사 한 줄(한국어·영어)만 넣으면 곡을 찾아 준다.
#   1) 유튜브에서 그 가사를 검색해 '가수 - 곡' 후보를 만들고 같은 곡은 묶는다
#   2) LRCLIB(공개 가사 DB)로 그 가사가 정말 그 곡의 것인지 확인한다
#   3) Apple Music · YouTube · YouTube Music · Deezer 에 실제로 있는 곳만
#      links 에 넣는다 — 없는 곳은 키 자체를 만들지 않아 버튼이 뜨지 않는다
#   · 바깥 응답은 6시간 담아 둬서 같은 가사를 다시 찾을 때 바로 돌려준다
# =========================================================

LYR_CACHE: dict[str, tuple[float, dict]] = {}
LYR_TTL = 6 * 3600
LYR_UA = "SSOHubLyrics/1.4 (https://ssos-hub.pages.dev)"

# 제목 끝에 붙는 꼬리표 — 지워도 곡 이름은 그대로인 말들
LYR_NOISE_WORDS = (
    "official", "공식", "뮤직비디오", "music video", "m/v", "mv", "lyrics", "lyric",
    "가사", "해석", "번역", "자막", "sub", "audio", "visualizer", "performance",
    "dance practice", "live", "라이브", "remaster", "version", "ver", "4k", "hd",
    "무대", "직캠", "fan cam", "full album", "playlist", "재생목록", "1시간", "ost",
    "original", "teaser", "티저", "stage", "color coded",
)
# 이런 말이 있으면 그 곡의 음원이 아니라 다른 영상이라 건너뛴다
_LYR_JUNK_RE = re.compile(
    r"\b(karaoke|inst|instrumental|cover|reaction|tutorial|slowed|shorts)\b|"
    r"노래방|금영|리메이크|리액션|강좌|플레이리스트|모음|1시간|sped\s*up|8d\s*audio",
    re.I,
)
# 노래가 아니라 여행 브이로그 · 다큐 · 광고 같은 영상 — 유튜브 보조 검색에서만 걸러 낸다
_LYR_OFFTOPIC_RE = re.compile(
    r"브이로그|vlog|제주\s*여행|여행\s*(코스|일기|브이로그|영상)|travel\s*vlog|풍경|드론|"
    r"다큐|documentary|예능|뉴스|\bnews\b|광고|홍보|언박싱|unboxing|리뷰|\breview\b|먹방|레시피|"
    r"강연|인터뷰|interview|공포라디오|괴담|라디오\s*사연|\basmr\b|힐링\s*영상|walking\s*tour",
    re.I,
)


def _lyr_norm(s: str) -> str:
    s = unicodedata.normalize("NFKC", str(s or "")).lower()
    return re.sub(r"[^0-9a-z가-힣]+", "", s)


def _lyr_words(s: str) -> list[str]:
    s = unicodedata.normalize("NFKC", str(s or "")).lower()
    return [w for w in re.split(r"[^0-9a-z가-힣]+", s) if len(w) > 1]


def _lyr_hangul(s: str) -> bool:
    return bool(re.search(r"[가-힣]", str(s or "")))


def _lyr_junk(name: str) -> bool:
    return bool(_LYR_JUNK_RE.search(str(name or "")))


def _lyr_offtopic(name: str) -> bool:
    return bool(_LYR_OFFTOPIC_RE.search(str(name or "")))


def _lyr_noise_text(s: str) -> bool:
    low = str(s or "").lower()
    return any(w in low for w in LYR_NOISE_WORDS)


def _lyr_strip_tail(s: str) -> str:
    """끝에 붙은 [가사/Lyrics] · (Official Video) · (… OST) 같은 꼬리표를 뗀다.
    '(밤편지)' 처럼 곡의 다른 이름은 남겨 둔다."""
    s = str(s or "").strip()
    for _ in range(5):
        if not s or s[-1] not in ")]】":
            break
        close_ch = s[-1]
        open_ch = {")": "(", "]": "[", "】": "【"}[close_ch]
        depth, idx = 0, -1
        for i in range(len(s) - 1, -1, -1):
            if s[i] == close_ch:
                depth += 1
            elif s[i] == open_ch:
                depth -= 1
                if depth == 0:
                    idx = i
                    break
        if idx < 0:
            break
        if idx > 0 and _lyr_noise_text(s[idx + 1:-1]):
            s = s[:idx].strip()
            continue
        break
    return s.strip()


def _lyr_split(raw: str) -> tuple[str, str]:
    """유튜브 제목 → (가수, 곡). 못 나누면 ('', 제목)."""
    t = re.sub(r"^\s*(?:[\[\(【][^\]\)】]{0,60}[\]\)】]\s*)+", "", str(raw or "")).strip()
    t = re.sub(r"\s*[|｜]\s*[^|｜]*$", "", t).strip()      # | 채널 이름 꼬리
    t = re.sub(r"\s*::.*$", "", t).strip()
    t = _lyr_strip_tail(t)
    for sep in (" _ ", " – ", " — ", " - ", " ~ "):
        if sep in t:
            a, b = t.split(sep, 1)
            a, b = _lyr_strip_tail(a.strip()), _lyr_strip_tail(b.strip())
            if a and b:
                return a, b
    return "", t


def _lyr_variants(part: str) -> list[str]:
    """'IU(아이유)' → ['IU', '아이유'] / '밤편지' → ['밤편지']"""
    part = _lyr_strip_tail(str(part or "").strip())
    out: list[str] = []
    m = re.match(r"^(?P<main>[^\(\[\{]+?)\s*[\(\[\{]\s*(?P<alt>[^\)\]\}]+?)\s*[\)\]\}]", part)
    if m:
        for i, v in enumerate((m.group("main").strip(), m.group("alt").strip())):
            v = re.sub(r"^\d{1,2}[\.\)]\s*", "", v).strip()
            if not v or _lyr_noise_text(v):
                continue
            # '(유희열의 스케치북/You Heeyeol's Sketchbook)' 처럼 긴 주석은 곡 이름이 아니다
            if i == 1 and (len(v) > 28 or "/" in v or "·" in v or "|" in v):
                continue
            if v not in out:
                out.append(v)
        return out
    part = re.sub(r"^\d{1,2}[\.\)]\s*", "", part).strip()
    if part and not _lyr_noise_text(part):
        out.append(part)
    return out


def _lyr_base(s: str) -> str:
    """'Happy (From "Despicable Me 2")' → 'happy' — 비교용으로 꼬리표를 뗀 이름"""
    s = re.sub(r"\s*[\(\[](?:[^\(\)\[\]]|\([^\)]*\))*[\)\]]", " ", str(s or ""))
    s = re.sub(r"\b(feat\.?|ft\.?|with)\b.*$", " ", s, flags=re.I)
    return _lyr_norm(s)


def _lyr_same(a: str, b: str) -> bool:
    na, nb = _lyr_base(a), _lyr_base(b)
    return bool(na) and na == nb


def _lyr_penalty(name: str) -> int:
    low = str(name or "").lower()
    p = 0
    for k in ("live", "라이브", "remix", "리믹스", "inst", "karaoke", "cover", "piano"):
        if k in low:
            p -= 2
    return p


def _lyr_clusters(videos: list[dict]) -> list[dict]:
    """유튜브 결과 → 곡 덩어리. 같은 곡(다른 언어 제목 포함)은 하나로 묶는다."""
    groups: list[dict] = []
    for i, v in enumerate(videos):
        raw = v.get("title") or ""
        if not raw or _lyr_junk(raw) or _lyr_offtopic(raw):
            continue
        a_raw, t_raw = _lyr_split(raw)
        titles = _lyr_variants(t_raw)
        artists = _lyr_variants(a_raw) if a_raw else []
        if not titles:
            continue
        if not artists:
            ch = re.sub(r"\s*[-–]\s*topic$", "", v.get("channel") or "", flags=re.I)
            ch = _lyr_strip_tail(ch)
            if ch and not re.search(
                    r"(official|공식|\btv\b|music|뮤직|채널|records|ent\.|media|1thek|kbs|mbc|sbs|mnet|stone|genie|벅스|playlist)",
                    ch, re.I) and not _lyr_junk(ch):
                artists = [ch]
        hit = None
        for g in groups:
            if any(_lyr_same(t, gt) for t in titles for gt in g["titles"]):
                hit = g
                break
        if hit is None:
            groups.append({"rank": i, "titles": titles, "artists": artists, "videos": [v]})
            continue
        for t in titles:
            if not any(_lyr_same(t, x) for x in hit["titles"]):
                hit["titles"].append(t)
        for a in artists:
            if not any(_lyr_same(a, x) for x in hit["artists"]):
                hit["artists"].append(a)
        hit["videos"].append(v)
        hit["rank"] = min(hit["rank"], i)
    return groups


def _lyr_lrclib(title: str, artist: str):
    """LRCLIB 공개 가사 DB에서 그 곡의 가사 한 벌을 가져온다."""
    if not title:
        return None
    qs = "track_name=" + quote(title)
    if artist:
        qs += "&artist_name=" + quote(artist)
    try:
        rows = fetch_json("https://lrclib.net/api/search?" + qs, timeout=8,
                          headers={"User-Agent": LYR_UA, "Accept": "application/json"})
    except Exception:
        return None
    if not isinstance(rows, list):
        return None
    for r in rows:
        if not isinstance(r, dict):
            continue
        lyr = (r.get("plainLyrics") or r.get("syncedLyrics") or "").strip()
        if lyr:
            return r
    return None


def _lyr_score(query: str, lyrics: str) -> float:
    """넣은 가사가 그 곡 가사 안에 얼마나 들어 있는지 (0~1).
    'a · the · 나를' 같은 짧은 낱말이 우연히 겹치는 것을 막으려고
    2~3 낱말 연속 덩어리(붙여 쓴 글자)로 견준다."""
    if not lyrics:
        return 0.0
    nq, nl = _lyr_norm(query), _lyr_norm(lyrics)
    if nq and nq in nl:
        return 1.0
    words = [w for w in (_lyr_norm(x) for x in _lyr_words(query)) if w]
    if not words:
        return 0.0
    grams: list[str] = []
    for n in (3, 2):
        for i in range(len(words) - n + 1):
            g = "".join(words[i:i + n])
            if len(g) >= 4:
                grams.append(g)
    if grams:
        hit = sum(1 for g in grams if g in nl)
        return round(hit / len(grams), 3)
    return 1.0 if words[0] in nl else 0.0


def _lyr_verify(group: dict, query: str) -> tuple[float, dict | None]:
    """그 곡의 가사에 넣은 줄이 실제로 있는지 확인한다."""
    combos: list[tuple[str, str]] = []
    for t in group["titles"][:2]:
        for a in (group["artists"][:2] or [""]):
            if (t, a) not in combos:
                combos.append((t, a))
    best: tuple[float, dict | None] = (0.0, None)
    for t, a in combos[:4]:
        rec = _lyr_lrclib(t, a)
        if not rec:
            continue
        sc = _lyr_score(query, rec.get("plainLyrics") or rec.get("syncedLyrics") or "")
        if sc > best[0] or (best[1] is None and sc > 0):
            best = (sc, rec)
        if sc >= 0.999:
            break
    return best


def _lyr_terms(titles: list[str], artists: list[str], maxn: int = 3) -> list[str]:
    terms: list[str] = []
    for t in titles[:2]:
        for a in (artists[:2] or [""]):
            term = (t + " " + a).strip() if a else t
            if term and term not in terms:
                terms.append(term)
    return terms[:maxn]


def _lyr_apple(titles: list[str], artists: list[str]):
    """iTunes(무료)에서 진짜 음원을 찾는다 — Apple Music 주소·앨범 아트까지.
    한국 곡은 미국 스토어에 없을 수 있어 kr 스토어도 한 번 더 본다."""
    best, best_score = None, 0
    for country in ("us", "kr"):
        for term in _lyr_terms(titles, artists, 3):
            try:
                d = fetch_json("https://itunes.apple.com/search?term=" + quote(term) +
                               "&media=music&entity=song&limit=10&country=" + country, timeout=8)
            except Exception:
                continue
            for r in (d.get("results") or []):
                name = r.get("trackName") or ""
                art = r.get("artistName") or ""
                url = r.get("trackViewUrl") or ""
                if not name or not url or _lyr_junk(name):
                    continue
                hit_t = any(_lyr_same(name, t) for t in titles)
                hit_a = any(_lyr_same(art, a) for a in artists)
                if not hit_t and not hit_a:
                    continue
                score = (3 if hit_t else 0) + (2 if hit_a else 0) + _lyr_penalty(name)
                if score > best_score:
                    best, best_score = r, score
            if best_score >= 5:
                break
        if best_score >= 5:
            break
    return best


def _lyr_deezer(titles: list[str], artists: list[str]):
    best, best_score = None, 0
    for term in _lyr_terms(titles, artists, 2):
        try:
            d = fetch_json("https://api.deezer.com/search?q=" + quote(term) + "&limit=10", timeout=8)
        except Exception:
            continue
        for r in (d.get("data") or []):
            name = r.get("title") or ""
            art = (r.get("artist") or {}).get("name") or ""
            url = r.get("link") or ""
            if not name or not url or _lyr_junk(name):
                continue
            hit_t = any(_lyr_same(name, t) for t in titles)
            hit_a = any(_lyr_same(art, a) for a in artists)
            if not hit_t:
                continue
            score = 3 + (2 if hit_a else 0) + _lyr_penalty(name)
            if score > best_score:
                best, best_score = r, score
        if best_score >= 5:
            break
    return best


def _lyr_ytmusic(titles: list[str], artists: list[str]):
    """YouTube Music 검색 — 실제로 그 곡이 있는지 확인하고 주소를 만든다."""
    term = " ".join([titles[0]] + artists[:1]).strip()
    if not term:
        return None
    client = {"clientName": "WEB_REMIX", "clientVersion": "1.20241201.01.00", "hl": "ko", "gl": "KR"}
    payload = {"context": {"client": client}, "query": term}
    url = YT_IT_URL.replace("www.youtube.com", "music.youtube.com") + "&key=" + YT_IT_KEY
    try:
        req = Request(url, data=json.dumps(payload, ensure_ascii=False).encode("utf-8"), headers={
            "Content-Type": "application/json", "User-Agent": UA,
            "Accept-Language": "ko-KR,ko;q=0.9,en;q=0.6",
            "Origin": "https://music.youtube.com",
            "X-YouTube-Client-Name": "67",
            "X-YouTube-Client-Version": client["clientVersion"],
        }, method="POST")
        with urlopen(req, timeout=10) as res:
            data = json.loads(res.read().decode("utf-8", "replace"))
    except Exception:
        return None
    for r in _walk(data, "musicResponsiveListItemRenderer"):
        vid = ""
        for pl in _walk(r, "playlistItemData"):
            vid = pl.get("videoId") or ""
            break
        if not vid:
            continue
        cols = []
        for c in (r.get("flexColumns") or []):
            runs = ((((c.get("musicResponsiveListItemFlexColumnRenderer") or {}).get("text") or {})
                     .get("runs")) or [])
            cols.append("".join(x.get("text", "") for x in runs))
        name = cols[0] if cols else ""
        who = cols[1] if len(cols) > 1 else ""
        if not name or _lyr_junk(name):
            continue
        if not any(_lyr_same(name, t) for t in titles):
            continue
        if who and artists and not any(_lyr_same(who, a) or _lyr_norm(a) in _lyr_norm(who) for a in artists):
            continue
        return {"videoId": vid, "url": "https://music.youtube.com/watch?v=" + vid}
    return None


def _lyr_best_video(group: dict) -> dict | None:
    """그 곡의 유튜브 영상 중 가장 '공식 음원'에 가까운 것"""
    vids = group.get("videos") or []
    if not vids:
        return None

    def score(v):
        ch = (v.get("channel") or "").lower()
        s = 0
        if ch.endswith("- topic"):
            s += 4
        if any(a and a.lower() in ch for a in group["artists"] if len(a) > 1):
            s += 3
        if "official" in ch or "공식" in ch:
            s += 1
        if re.search(r"(1thek|hybe|smtown|jyp|yg|stone music|genie|kakao|워너|wanner)", ch):
            s += 1
        return s
    return sorted(vids, key=lambda v: (-score(v), vids.index(v)))[0]


def _lyr_pick(names: list[str], query: str) -> str:
    """보여 줄 이름 — 넣은 가사와 같은 글자(한글/영문)를 먼저 고른다"""
    if not names:
        return ""
    want_ko = _lyr_hangul(query)
    for n in names:
        if _lyr_hangul(n) == want_ko and n.strip():
            return n.strip()
    return names[0].strip()


def _lyr_platforms(group: dict, query: str) -> dict:
    titles = list(group["titles"])
    artists = list(group["artists"])
    rec = group.get("lrc") or {}
    for extra in _lyr_variants(rec.get("trackName") or ""):
        if not any(_lyr_same(extra, t) for t in titles):
            titles.append(extra)
    for extra in _lyr_variants(rec.get("artistName") or ""):
        if not any(_lyr_same(extra, a) for a in artists):
            artists.append(extra)
    if not titles:
        return {}
    apple = _lyr_apple(titles, artists)
    deezer = _lyr_deezer(titles, artists)
    ytm = _lyr_ytmusic(titles, artists)
    video = _lyr_best_video(group)

    links: dict[str, str] = {}
    if apple and apple.get("trackViewUrl"):
        links["appleMusic"] = apple["trackViewUrl"]
    if video and video.get("id"):
        links["youtube"] = "https://www.youtube.com/watch?v=" + video["id"]
    elif ytm and ytm.get("videoId"):
        links["youtube"] = "https://www.youtube.com/watch?v=" + ytm["videoId"]
    if ytm and ytm.get("url"):
        links["youtubeMusic"] = ytm["url"]
    if deezer and deezer.get("link"):
        links["deezer"] = deezer["link"]

    art = ""
    if apple:
        art = (apple.get("artworkUrl100") or "").replace("100x100bb", "600x600bb").replace("100x100", "600x600")
    if not art and deezer:
        art = ((deezer.get("album") or {}).get("cover_xl") or
               (deezer.get("album") or {}).get("cover_big") or "")
    if not art and video and video.get("id"):
        art = "https://i.ytimg.com/vi/" + video["id"] + "/hqdefault.jpg"

    album = ""
    year = ""
    if apple:
        album = apple.get("collectionName") or ""
        year = (apple.get("releaseDate") or "")[:4]
    if not album and deezer:
        album = ((deezer.get("album") or {}).get("title") or "")
    if not album:
        album = rec.get("albumName") or ""

    title = _lyr_pick(titles, query)
    artist = _lyr_pick(artists, query)
    others = [t for t in titles
              if t.strip() and t.strip() != title and _lyr_hangul(t) != _lyr_hangul(title)]

    return {
        "title": title,
        "artist": artist,
        "titles": [t for t in titles if t.strip()],
        "artists": [a for a in artists if a.strip()],
        "otherTitle": others[0] if others else "",
        "album": album,
        "year": year,
        "art": art,
        "links": links,
        "lyricMatch": group.get("lyricScore", 0.0) >= 0.5,
        "score": round(float(group.get("lyricScore") or 0.0), 2),
    }


# ── 한글로 적은 영어 발음 → 영어 가사 (v1.4.1 추측 검색) ────────────
#  "비커즈 아임 해피 클랩 어롱" 처럼 영어 가사를 한글 발음으로 적어 넣는 경우가 있다.
#  정확 검색(1차)이 아무것도 못 찾았을 때만 이 사전으로 영어 낱말을 되살리고,
#  그 영어 문장을 유튜브에 다시 물어 LRCLIB 가사와 대조해 1~3곡을 '추측'으로 낸다.
#  사전에 없는 낱말은 한글 자모를 로마자로 옮겨(개정 로마자) 비슷하게 써 본다.
KO_EN_LIST = """
아이 i
아임 i'm
아이엠 i am
미 me
마이 my
마인 mine
유 you
유어 your
요 you
위 we
아워 our
어스 us
데이 they|day
뎀 them
디어 their
히 he
힘 him
시 she|see
허 her
잇 it
이츠 it's
잇츠 it's
디스 this
댓 that
댓츠 that's
디즈 these
도즈 those
미셀프 myself
유어셀프 yourself
셀프 self
피플 people
에브리바디 everybody
썸바디 somebody
노바디 nobody
썸원 someone
에브리원 everyone
애니원 anyone
맨 man
우먼 woman
걸 girl
보이 boy
베이비 baby
달링 darling
허니 honey
프렌드 friend
프렌즈 friends
브라더 brother
시스터 sister
마마 mama
파파 papa
맘 mom
대디 daddy
패밀리 family
러버 lover
키즈 kids
칠드런 children
엔젤 angel
데빌 devil
비 be
이즈 is
아 are
워즈 was
워 were
빈 been
해브 have
해즈 has
해드 had
두 do
더즈 does
디드 did
돈 don't
두잇 do it
캔 can
캔트 can't
윌 will
우드 would
쿠드 could
슈드 should
고 go
고잉 going
컴 come
컴잉 coming
갓 got
갓투 gotta
겟 get
기브 give
테이크 take
메이크 make
노 know|no
씽크 think
원트 want
니드 need
필 feel
필링 feeling
필즈 feels
터치 touch
홀드 hold
키스 kiss
미스 miss
러브 love
러빙 loving
헤이트 hate
크라이 cry
크라잉 crying
스마일 smile
스마일링 smiling
댄스 dance
댄싱 dancing
싱 sing
싱잉 singing
플레이 play
스톱 stop
스타트 start
스탠드 stand
워크 walk
런 run
플라이 fly
플라잉 flying
라이드 ride
드라이브 drive
무브 move
셰이크 shake
클랩 clap
점프 jump
샤인 shine
샤이닝 shining
번 burn
번잉 burning
브레이크 break
파이트 fight
웨이트 wait
스테이 stay
리브 leave
세이 say
세드 said
텔 tell
톡 talk
히어 hear
리슨 listen
룩 look
왓치 watch
리멤버 remember
포겟 forget
드림 dream
위시 wish
프레이 pray
빌리브 believe
트라이 try
트라잉 trying
다잉 dying
쇼 show
세이브 save
렛 let
렛츠 let's
레츠 let's
워너 wanna
고나 gonna
컴온 come on
오픈 open
클로즈 close
라이즈 rise
페이드 fade
브링 bring
캐리 carry
풀 pull
푸시 push
빌드 build
테이킹 taking
메이킹 making
기빙 giving
커밍 coming
리빙 living
러닝 running
워킹 working
스탠딩 standing
슬립 sleep
슬리핑 sleeping
웨이크 wake
드링크 drink
이팅 eating
해피 happy
새드 sad
로널리 lonely
하트 heart
소울 soul
마인드 mind
바디 body
헤드 head
핸드 hand
핸즈 hands
페이스 face
아이즈 eyes
티어스 tears
라이프 life
타임 time
나이트 night
투나잇 tonight
투데이 today
투모로우 tomorrow
예스터데이 yesterday
모닝 morning
이브닝 evening
선 sun
문 moon
스타 star
스타즈 stars
스카이 sky
레인 rain
파이어 fire
윈드 wind
썸머 summer
윈터 winter
스프링 spring
폴 fall
웨이브 wave
월드 world
시티 city
로드 road
스트리트 street
홈 home
하우스 house
룸 room
도어 door
윈도우 window
라이트 light
다크 dark
블루 blue
레드 red
블랙 black
화이트 white
핑크 pink
골드 gold
컬러 color
송 song
뮤직 music
사운드 sound
보이스 voice
워드 word
스토리 story
트러블 trouble
트러블즈 troubles
페인 pain
헤븐 heaven
헬 hell
파라다이스 paradise
프리덤 freedom
트루 true
트루스 truth
트러스트 trust
미러클 miracle
매직 magic
멜로디 melody
리듬 rhythm
그래비티 gravity
스페이스 space
플래닛 planet
파워 power
글로리 glory
위너 winner
드림즈 dreams
메모리 memory
모먼트 moment
세컨드 second
미닛 minute
위크 week
먼스 month
이어 year
웨폰 weapon
아미 army
솔저 soldier
퀸 queen
킹 king
크라운 crown
다이아몬드 diamond
실버 silver
머니 money
워터 water
오션 ocean
씨 sea
비치 beach
아일랜드 island
마운틴 mountain
리버 river
플라워 flower
로즈 rose
가든 garden
트리 tree
리프 leaf
스톤 stone
월 wall
브릿지 bridge
타워 tower
스쿨 school
클래스 class
북 book
페이지 page
페이퍼 paper
레터 letter
메시지 message
콜 call
폰 phone
라디오 radio
무비 movie
스크린 screen
카메라 camera
픽처 picture
포토 photo
셰도우 shadow
스피릿 spirit
고스트 ghost
몬스터 monster
슈퍼 super
히어로 hero
윙 wing
윙스 wings
페더 feather
클라우드 cloud
썬더 thunder
스톰 storm
스노우 snow
아이스 ice
굿 good
배드 bad
비터 bitter
스위트 sweet
콜드 cold
핫 hot
웜 warm
쿨 cool
영 young
올드 old
뉴 new
빅 big
스몰 small
하이 high
로우 low
패스트 fast
슬로우 slow
롱 long
쇼트 short
리틀 little
매니 many
머치 much
애니 any
섬 some
프리 free
풀 full
엠프티 empty
스트롱 strong
브레이브 brave
크레이지 crazy
샤이 shy
프라우드 proud
뷰티풀 beautiful
프리티 pretty
큐트 cute
리얼 real
클리어 clear
브라이트 bright
딥 deep
와이드 wide
리치 rich
푸어 poor
헤비 heavy
파서블 possible
더 the
어 a
언 an
앤드 and
앤 and
벗 but
오어 or
소 so
커즈 cause
비커즈 because
올 all
올웨이즈 always
네버 never
에버 ever
포에버 forever
온리 only
저스트 just
모어 more
모스트 most
베리 very
리얼리 really
이븐 even
스틸 still
어게인 again
어라운드 around
어바웃 about
어웨이 away
업 up
다운 down
오버 over
언더 under
쓰루 through
인투 into
아웃 out
오프 off
온 on
인 in
앳 at
투 to
포 for|four
프롬 from
위드 with
위다웃 without
비포 before
애프터 after
틸 till
언틸 until
비사이드 beside
비하인드 behind
비트윈 between
어롱 along
어크로스 across
어보브 above
빌로우 below
라이크 like
원 one
쓰리 three
파이브 five
텐 ten
헌드레드 hundred
사우전드 thousand
밀리언 million
예스 yes
오 oh
예아 yeah
헤이 hey
왓 what
왓츠 what's
와이 why
하우 how
웬 when
웨어 where
후 who
위치 which
나우 now
덴 then
오브 of
투게더 together
어론 alone
어게인스트 against
메이비 maybe
어리 early
레이트 late
히얼 here
데어 there
에브리웨어 everywhere
섬웨어 somewhere
노웨어 nowhere
"""
KO_EN_WORDS: dict[str, tuple[str, ...]] = {}
for _ko_line in KO_EN_LIST.strip().splitlines():
    _ko_line = _ko_line.strip()
    if not _ko_line:
        continue
    _ko_word, _, _ko_en = _ko_line.partition(" ")
    _ko_opts = tuple(x.strip() for x in _ko_en.split("|") if x.strip())
    if _ko_word and _ko_opts and _ko_word not in KO_EN_WORDS:
        KO_EN_WORDS[_ko_word] = _ko_opts
del _ko_line, _ko_word, _ko_en, _ko_opts

_KO_ROMA_INITIAL = ("g", "kk", "n", "d", "tt", "r", "m", "b", "pp", "s", "ss", "", "j", "jj",
                    "ch", "k", "t", "p", "h")
_KO_ROMA_MEDIAL = ("a", "ae", "ya", "yae", "eo", "e", "yeo", "ye", "o", "wa", "wae", "oe",
                   "yo", "u", "wo", "we", "wi", "yu", "eu", "ui", "i")
_KO_ROMA_FINAL = ("", "k", "k", "k", "n", "n", "n", "t", "l", "k", "m", "p", "l", "l", "p",
                  "l", "m", "p", "p", "t", "t", "ng", "t", "t", "k", "t", "p", "t")


def _ko_roman(word: str) -> str:
    """한글 낱말 → 로마자 (개정 로마자 표기). 사전에 없는 낱말의 마지막 수단."""
    out: list[str] = []
    for ch in str(word or ""):
        code = ord(ch) - 0xAC00
        if 0 <= code < 11172:
            out.append(_KO_ROMA_INITIAL[code // 588] +
                       _KO_ROMA_MEDIAL[(code % 588) // 28] +
                       _KO_ROMA_FINAL[code % 28])
        elif ch.isalnum():
            out.append(ch.lower())
    return "".join(out)


def _ko_segment(word: str) -> list[str]:
    """'비커즈아임' 처럼 붙여 쓴 한글을 사전 낱말로 나눈다 (긴 낱말부터)."""
    n = len(word)
    parts: list[str] = []
    i = 0
    while i < n:
        hit = ""
        for size in range(min(6, n - i), 1, -1):
            if word[i:i + size] in KO_EN_WORDS:
                hit = word[i:i + size]
                break
        if hit:
            parts.append(hit)
            i += len(hit)
            continue
        j = i + 1                       # 사전 낱말이 다시 시작되는 곳까지 묶는다
        while j < n and not any(word[j:j + s] in KO_EN_WORDS
                                for s in range(2, min(6, n - j) + 1)):
            j += 1
        parts.append(word[i:j])
        i = j
    return parts


def _ko_english(word: str) -> list[str]:
    """한글 발음 낱말 하나 → 영어 낱말 후보들. 모르면 로마자 하나."""
    w = str(word or "").strip().lower()
    if not w:
        return []
    if w in KO_EN_WORDS:
        return list(KO_EN_WORDS[w])
    if not _lyr_hangul(w):
        return [w]
    parts = _ko_segment(w)
    if len(parts) > 1:
        out: list[str] = []
        for p in parts:
            got = _ko_english(p)
            out.append(got[0] if got else _ko_roman(p))
        return [" ".join(out)]
    return [_ko_roman(w)]


def _ko_guess_queries(query: str) -> list[str]:
    """한글로 적은 가사 → 영어 가사 후보 문장 (사전 표기 우선, 최대 4개)."""
    tokens = re.findall(r"[가-힣]+|[A-Za-z']+", str(query or ""))
    if not tokens or not any(_lyr_hangul(t) for t in tokens):
        return []
    opts: list[list[str]] = []
    known = total = 0
    for t in tokens:
        if _lyr_hangul(t):
            total += 1
            if t in KO_EN_WORDS:
                known += 1
            opts.append(_ko_english(t) or [_ko_roman(t)])
        else:
            opts.append([t.lower()])
    base = [o[0] for o in opts]
    cands = [" ".join(base).strip()]
    for idx, o in enumerate(opts):        # 두 번째 표기가 있는 낱말은 하나씩 바꿔 본다
        if len(cands) >= 3:
            break
        if len(o) > 1:
            alt = list(base)
            alt[idx] = o[1]
            c = " ".join(alt).strip()
            if c and c not in cands:
                cands.append(c)
    roma = " ".join(_ko_roman(t) if _lyr_hangul(t) else t.lower() for t in tokens).strip()
    if known < total and roma and roma not in cands:
        cands.append(roma)
    out: list[str] = []
    for c in cands:
        c = re.sub(r"\s+", " ", c).strip()
        if len(c) > 1 and c not in out:
            out.append(c)
    return out[:4]


def _lyr_phon_score(said: str, lyrics: str) -> float:
    """영어로 되살린 가사가 그 곡 가사 안에 얼마나 들어 있는지 (0~1)"""
    if not said or not lyrics:
        return 0.0
    nl = _lyr_norm(lyrics)
    norm = [_lyr_norm(t) for t in re.split(r"[^A-Za-z0-9']+", str(said))]
    norm = [t for t in norm if t]
    if not norm:
        return 0.0
    hit = sum(1 for t in norm if t in nl)
    pairs = sum(1 for a, b in zip(norm, norm[1:]) if a and b and (a + b) in nl)
    sc = hit / len(norm)
    if pairs:
        sc = min(1.0, sc + 0.1 * min(pairs, 3))
    return round(sc, 3)


def _lyr_guess_verify(group: dict, cands: list[str]) -> tuple[float, dict | None, str]:
    """추측 후보 곡의 가사에 '영어로 되살린 문장'이 실제로 있는지 확인한다."""
    combos: list[tuple[str, str]] = []
    for t in group["titles"][:2]:
        for a in (group["artists"][:2] or [""]):
            if (t, a) not in combos:
                combos.append((t, a))
    best: tuple[float, dict | None, str] = (0.0, None, "")
    for t, a in combos[:2]:
        rec = _lyr_lrclib(t, a)
        if not rec:
            continue
        lyr = rec.get("plainLyrics") or rec.get("syncedLyrics") or ""
        for cand in cands:
            sc = _lyr_phon_score(cand, lyr)
            if sc > best[0]:
                best = (sc, rec, cand)
        if best[0] >= 0.999:
            break
    return best


def _lyr_guess_items(query: str, limit: int = 3) -> list[dict]:
    """한글 발음으로 적힌 영어 가사 → 유력한 곡 1~3개 (guess: true)"""
    from concurrent.futures import ThreadPoolExecutor

    cands = _ko_guess_queries(query)
    if not cands:
        return []
    groups: list[dict] = []
    seen: set[str] = set()
    terms = [c + " lyrics" for c in cands[:2]] + [query + " 가사"]
    for term in terms:
        try:
            vids = yt_search_sync(term, 12)
        except Exception:
            continue
        for g in _lyr_clusters(vids)[:6]:
            key = _lyr_base(g["titles"][0])
            if not key or key in seen:
                continue
            seen.add(key)
            groups.append(g)
        if len(groups) >= 8:
            break
    if not groups:
        return []
    groups = groups[:8]
    with ThreadPoolExecutor(max_workers=6) as pool:
        checked = list(pool.map(lambda g: _lyr_guess_verify(g, cands), groups))
    scored: list[dict] = []
    for g, (sc, rec, cand) in zip(groups, checked):
        if not rec or sc < 0.8:
            continue
        g["lyricScore"] = sc
        g["lrc"] = rec
        g["heardAs"] = cand
        scored.append(g)
    if not scored:
        return []
    scored.sort(key=lambda g: (-round(float(g["lyricScore"]), 3), g["rank"]))
    picked = scored[:limit]
    with ThreadPoolExecutor(max_workers=6) as pool:
        items = list(pool.map(lambda g: _lyr_platforms(g, g.get("heardAs") or query), picked))
    out: list[dict] = []
    for g, it in zip(picked, items):
        if not it or not it.get("links"):
            continue
        # 'Happy - Pharrell Williams' 가 'Pharrell Williams - Happy' 로 한 번 더 온 경우
        if any(_lyr_same(it["title"], o["artist"]) and _lyr_same(it["artist"], o["title"])
               for o in out):
            continue
        it["guess"] = True
        it["matchNote"] = "확실하진 않지만 이 노래로 추측돼요"
        it["heardAs"] = g.get("heardAs") or ""
        it["score"] = round(float(g["lyricScore"]), 2)
        out.append(it)
    return out


# ── 가사 본문 검색 (v1.4.2 · 유튜브 제목 검색 대신) ─────────────────
#  유튜브 검색은 '영상 제목'만 보므로 가사 본문에 있는 곡을 찾지 못한다
#  (예: "푸른빛을따라" → 여행 브이로그·동명 영상). 그래서 1순위를
#  멜론의 '가사 검색'(가사 본문을 실제로 훑는 검색)으로 바꾼다.
#  유튜브는 이미 찾은 곡의 '공식 영상 주소'를 확인하는 용도로만 쓴다.
MELON_LYRIC_URL = "https://www.melon.com/search/lyric/index.htm?q="


def _lyr_melon_rows(query: str, limit: int = 8) -> list[dict]:
    """멜론 가사 검색 — 가사 본문에 그 말이 들어간 곡을 찾는다."""
    q = str(query or "").strip()
    if not q:
        return []
    try:
        page = fetch_text(MELON_LYRIC_URL + quote(q), timeout=10,
                          headers={"Referer": "https://www.melon.com/"})
    except Exception:
        return []
    rows: list[dict] = []
    for m in re.finditer(r'<dl class="cntt_lyric">(.*?)</dl>', page, re.S):
        blk = m.group(1)
        t = re.search(r'class="odd_span">(.*?)</span>', blk, re.S)
        a = re.search(r'class="atist">\s*<a[^>]*>(.*?)</a>', blk, re.S)
        snip = re.search(r'<dd class="lyric">\s*<a[^>]*title="(.*?)- 페이지 이동"', blk, re.S)
        title = re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", t.group(1)))).strip() if t else ""
        artist = re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", a.group(1)))).strip() if a else ""
        snippet = html.unescape(snip.group(1)) if snip else ""
        if not title or _lyr_junk(title):
            continue
        rows.append({"title": title, "artist": artist, "snippet": snippet})
        if len(rows) >= limit:
            break
    return rows


def _lyr_rows_groups(rows: list[dict]) -> list[dict]:
    groups: list[dict] = []
    for i, r in enumerate(rows):
        titles = _lyr_variants(r["title"]) or [r["title"]]
        artists = _lyr_variants(r["artist"]) if r.get("artist") else []
        groups.append({"rank": i, "titles": titles, "artists": artists,
                       "videos": [], "snippet": r.get("snippet") or ""})
    return groups


def _lyr_score_rows(groups: list[dict], query: str) -> list[dict]:
    """멜론이 찾은 곡을 LRCLIB 가사 + 멜론이 보여 준 가사 조각으로 확인한다."""
    from concurrent.futures import ThreadPoolExecutor

    if not groups:
        return groups
    with ThreadPoolExecutor(max_workers=6) as pool:
        checked = list(pool.map(lambda g: _lyr_verify(g, query), groups))
    qn = _lyr_norm(query)
    for g, (sc, rec) in zip(groups, checked):
        sn = _lyr_norm(g.get("snippet") or "")
        if any(_lyr_norm(t) == qn for t in g["titles"]):
            sc = max(sc, 0.95)             # 곡 이름이 그대로 맞음
        elif qn and len(qn) >= 4 and qn in sn:
            sc = max(sc, 0.9)              # 멜론이 보여 준 가사 조각 안에 그대로 있음
        g["lyricScore"] = sc
        g["lrc"] = rec
    return groups


def _lyr_clean_items(items: list[dict]) -> list[dict]:
    """제목·가수가 뒤집혀 한 번 더 들어온 것, 링크 없는 것을 뺀다."""
    out: list[dict] = []
    for it in items:
        if not it or not it.get("links"):
            continue
        if any(_lyr_same(it["title"], o["artist"]) and _lyr_same(it["artist"], o["title"])
               for o in out):
            continue
        if any(_lyr_same(it["title"], o["title"]) for o in out):
            continue                       # 같은 제목의 다른 버전·커버는 첫 곡만
        out.append(it)
    return out


def _lyr_guess_reply_from_items(query: str, items: list[dict], how: str = "") -> dict | None:
    """이미 만든 카드에 '추측' 표시를 붙여 응답으로."""
    out: list[dict] = []
    for it in items:
        if not it or not it.get("links"):
            continue
        if any(_lyr_same(it["title"], o["artist"]) and _lyr_same(it["artist"], o["title"])
               for o in out):
            continue
        sc = float(it.get("score") or 0.0)
        it["guess"] = True
        it["matchNote"] = "확실하진 않지만 이 노래로 추측돼요"
        it["guessHow"] = ("가사가 " + str(int(round(sc * 100))) + "% 겹쳐요") if sc >= 0.2 \
            else (how or "가사·공식 음원 영상으로 찾았어요")
        out.append(it)
    if not out:
        return None
    return {"ok": True, "q": query, "count": len(out), "items": out, "guess": True,
            "note": "가사가 딱 맞는 곡을 찾지 못해서 유력한 후보를 골랐어요. "
                    "확실하진 않지만 이 노래로 추측돼요."}


def _lyr_youtube_guess_response(query: str, limit: int) -> dict | None:
    """마지막 수단 — 유튜브에서 '가사·공식 음원' 영상만 골라 추측한다."""
    from concurrent.futures import ThreadPoolExecutor

    groups: list[dict] = []
    seen: set[str] = set()
    suffix = " 가사" if _lyr_hangul(query) else " lyrics"
    for term in (query, query + suffix):
        try:
            vids = yt_search_sync(term, 12)
        except Exception:
            continue
        for g in _lyr_clusters(vids)[:6]:
            key = _lyr_base(g["titles"][0])
            if not key or key in seen:
                continue
            seen.add(key)
            groups.append(g)
        if len(groups) >= 8:
            break
    if not groups:
        return None
    groups = _lyr_check_groups(groups[:8], query)
    try:
        items = _lyr_partial_guess(query, groups, min(3, max(1, limit)))
    except Exception:
        return None
    if not items:
        return None
    return {"ok": True, "q": query, "count": len(items), "items": items, "guess": True,
            "note": "정확히 맞는 가사를 찾지 못해서 유력한 후보를 골랐어요. "
                    "확실하진 않지만 이 노래로 추측돼요."}


def _lyr_check_groups(groups: list[dict], query: str) -> list[dict]:
    """묶음마다 LRCLIB 가사와 대조해 lyricScore·lrc 를 채운다."""
    from concurrent.futures import ThreadPoolExecutor

    if not groups:
        return groups
    with ThreadPoolExecutor(max_workers=6) as pool:
        checked = list(pool.map(lambda g: _lyr_verify(g, query), groups))
    for g, (sc, rec) in zip(groups, checked):
        g["lyricScore"] = sc
        g["lrc"] = rec
    return groups


def _lyr_video_signal(group: dict) -> int:
    """그 곡의 영상이 '가사·공식 음원·뮤직비디오' 쪽이면 높은 점수 (0~3)"""
    best = 0
    for v in group.get("videos") or []:
        t = (v.get("title") or "").lower()
        ch = (v.get("channel") or "").lower()
        if ch.endswith("- topic"):
            best = max(best, 3)
        if any(k in t for k in ("가사", "lyrics", "자막", "lyric")):
            best = max(best, 3)
        if any(k in t for k in ("official", "공식", "뮤직비디오", "music video", "m/v", " mv")):
            best = max(best, 2)
        if any(k in t for k in ("audio", "음원")):
            best = max(best, 1)
    return best


def _lyr_partial_guess(query: str, groups: list[dict], limit: int = 3) -> list[dict]:
    """정확 일치가 없을 때 — 가사 일부가 겹치거나 '가사·공식 음원' 영상인 유력 후보를 추측한다."""
    from concurrent.futures import ThreadPoolExecutor

    ranked: list[tuple[float, float, int, dict]] = []
    for g in groups or []:
        if not g.get("titles"):
            continue
        sc = float(g.get("lyricScore") or 0.0)
        sig = _lyr_video_signal(g)
        if sc < 0.2:                       # 가사가 조금도 안 겹치면 후보로 쓰지 않는다
            continue
        ranked.append((round(sc * 10 + sig, 3), sc, sig, g))
    if not ranked:
        return []
    ranked.sort(key=lambda r: (-r[0], r[3].get("rank", 99)))
    picked = ranked[:max(1, min(3, limit))]
    with ThreadPoolExecutor(max_workers=3) as pool:
        items = list(pool.map(lambda r: _lyr_platforms(r[3], query), picked))
    out: list[dict] = []
    for (total, sc, sig, g), it in zip(picked, items):
        if not it or not it.get("links"):
            continue
        if any(_lyr_same(it["title"], o["artist"]) and _lyr_same(it["artist"], o["title"])
               for o in out):
            continue
        it["guess"] = True
        it["matchNote"] = "확실하진 않지만 이 노래로 추측돼요"
        it["score"] = round(sc, 2)
        if sc >= 0.2:
            it["guessHow"] = "가사가 " + str(int(round(sc * 100))) + "% 겹쳐요"
        else:
            it["guessHow"] = "가사·공식 음원 영상으로 찾았어요"
        out.append(it)
    return out


def _lyr_general_response(query: str, groups: list[dict], limit: int) -> dict | None:
    """부분 일치·유력 후보 추측 결과를 응답 모양으로. 추측이 없으면 None."""
    try:
        items = _lyr_partial_guess(query, groups, min(3, max(1, limit)))
    except Exception:
        return None
    if not items:
        return None
    note = ("정확히 맞는 가사를 찾지 못해서 유력한 후보를 골랐어요. "
            "확실하진 않지만 이 노래로 추측돼요.")
    return {"ok": True, "q": query, "count": len(items), "items": items,
            "guess": True, "note": note}


def _lyr_guess_response(query: str, limit: int) -> dict | None:
    """한글 발음 추측 결과를 응답 모양으로. 추측이 없으면 None."""
    try:
        guesses = _lyr_guess_items(query, min(3, max(1, limit)))
    except Exception:
        return None
    if not guesses:
        return None
    heard = guesses[0].get("heardAs") or ""
    note = "확실하진 않지만 이 노래로 추측돼요."
    if heard:
        note = "한글로 적은 영어 발음으로 보고 ‘" + heard + "’ 쪽으로 찾아봤어요. " + note
    return {"ok": True, "q": query, "count": len(guesses), "items": guesses,
            "guess": True, "heardAs": heard, "note": note}


def lyrics_search_sync(query: str, limit: int = 4) -> dict:
    """가사 → 곡. 1순위는 '가사 본문'을 실제로 검색하는 곳(멜론 가사 검색),
    유튜브는 (a) 한글 발음 추측 (b) 마지막 수단일 때만 쓴다."""
    from concurrent.futures import ThreadPoolExecutor

    rows = _lyr_melon_rows(query, 8)
    groups = _lyr_score_rows(_lyr_rows_groups(rows), query) if rows else []
    if groups:
        groups.sort(key=lambda g: (-round(float(g["lyricScore"]), 3), g["rank"]))
    exact = [g for g in groups if float(g.get("lyricScore") or 0.0) >= 0.6]

    if exact:
        with ThreadPoolExecutor(max_workers=6) as pool:
            items = list(pool.map(lambda g: _lyr_platforms(g, query), exact[:limit]))
        items = _lyr_clean_items(items)
        if items:
            return {"ok": True, "q": query, "count": len(items), "items": items, "note": ""}

    # 가사가 딱 맞는 곡이 없을 때만 추측 (확실하진 않다고 화면에 표시된다)
    guess = _lyr_guess_response(query, limit) if _lyr_hangul(query) else None
    if not guess and groups:
        picked = [g for g in groups if float(g.get("lyricScore") or 0.0) >= 0.2][:limit]
        if picked:
            with ThreadPoolExecutor(max_workers=6) as pool:
                items = list(pool.map(lambda g: _lyr_platforms(g, query), picked))
            guess = _lyr_guess_reply_from_items(query, items)
    if not guess:
        guess = _lyr_youtube_guess_response(query, limit)
    if guess:
        return guess
    return {"ok": True, "q": query, "count": 0, "items": [],
            "note": "가사로 곡을 찾지 못했어요. 다른 한 줄로 다시 시도해 보세요."}


@app.get("/lyrics/search")
async def lyrics_search(q: str = Query(""), limit: int = Query(4, ge=1, le=8)):
    word = _need_q(q)
    key = "lyr:" + _lyr_norm(word) + ":" + str(limit)
    hit = LYR_CACHE.get(key)
    if hit and time.time() - hit[0] <= LYR_TTL:
        return hit[1]
    try:
        data = await asyncio.to_thread(lyrics_search_sync, word, limit)
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=502,
                            detail=f"가사로 곡을 찾지 못했어요: {str(exc)[:120]}") from exc
    if len(LYR_CACHE) > 200:
        for k in list(LYR_CACHE)[:100]:
            LYR_CACHE.pop(k, None)
    LYR_CACHE[key] = (time.time(), data)
    return data


# =========================================================
# AI 노트 — 받아쓰기 · 요약 · 모의시험 · 채점 (v1.2.0)
# ---------------------------------------------------------
#  · POST /ai/transcribe-summarize : 오디오 파일 → 받아쓰기 + 구조화 요약
#  · POST /ai/summarize-text       : 텍스트(속기) → 같은 모양의 구조화 요약
#  · POST /ai/quiz                 : 노트 → 고른 유형만 모의시험 문항
#  · POST /ai/grade                : 답안 → 점수·빠진 키워드·피드백
#
#  키는 코드에 넣지 않는다. Render 대시보드 Environment 의
#  GROQ_API_KEY · GEMINI_API_KEY 를 그때그때 읽는다.
# =========================================================

GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-120b")
# TPM(분당 토큰) 한도가 작은 모델이 있어, 실패하면 다음 모델로 자동으로 넘어간다
GROQ_CHAT_MODELS = [m.strip() for m in os.getenv(
    "GROQ_MODEL_CHAIN",
    "openai/gpt-oss-120b,openai/gpt-oss-20b,qwen/qwen3.8-27b,allam-2-7b").split(",") if m.strip()]
# 실시간 자막 교정용 — 짧고 빠른 모델만
GROQ_LIGHT_MODELS = [m.strip() for m in os.getenv(
    "GROQ_LIGHT_CHAIN", "openai/gpt-oss-20b,allam-2-7b").split(",") if m.strip()]
GROQ_WHISPER = os.getenv("GROQ_WHISPER", "whisper-large-v3")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
AI_MAX_MB = int(os.getenv("AI_MAX_MB", "24"))
AI_TIMEOUT = int(os.getenv("AI_TIMEOUT", "150"))

QUIZ_TYPES = ("선다형", "단답형", "서답형", "서술형", "논술형")
MODES = ("lecture", "meeting")


def _post_json_retry(url: str, payload: dict, headers: dict | None = None, timeout: int | None = None):
    """무료 플랜의 429·일시 5xx 는 1.2초 쉬고 한 번만 더 시도한다."""
    try:
        return _post_json(url, payload, headers, timeout)
    except HTTPError as exc:
        if exc.code in (429, 500, 502, 503, 504):
            time.sleep(1.2)
            return _post_json(url, payload, headers, timeout)
        raise


def _post_json(url: str, payload: dict, headers: dict | None = None, timeout: int | None = None):
    """JSON POST — 표준 라이브러리만 쓴다(서버에 새 패키지를 늘리지 않게)."""
    req = Request(
        url,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={"Content-Type": "application/json", "User-Agent": UA,
                 "Accept": "application/json", **(headers or {})},
        method="POST",
    )
    with urlopen(req, timeout=timeout or AI_TIMEOUT) as res:
        return json.loads(res.read().decode("utf-8", "replace"))


def _post_multipart(url: str, fields: dict, filename: str, content: bytes,
                    content_type: str, headers: dict | None = None, timeout: int | None = None):
    """파일 하나 + 글자 필드들 → multipart/form-data POST (Groq 받아쓰기용)."""
    boundary = "----ssos" + str(int(time.time() * 1000))
    lines: list[bytes] = []
    for k, v in fields.items():
        if v is None or v == "":
            continue
        lines.append(("--" + boundary).encode())
        lines.append(('Content-Disposition: form-data; name="%s"' % k).encode())
        lines.append(b"")
        lines.append(str(v).encode("utf-8"))
    lines.append(("--" + boundary).encode())
    lines.append(('Content-Disposition: form-data; name="file"; filename="%s"' % filename).encode())
    lines.append(("Content-Type: " + content_type).encode())
    lines.append(b"")
    lines.append(content)
    lines.append(("--" + boundary + "--").encode())
    lines.append(b"")
    body = b"\r\n".join(lines)
    req = Request(
        url, data=body,
        headers={"Content-Type": "multipart/form-data; boundary=" + boundary,
                 "User-Agent": UA, "Accept": "application/json", **(headers or {})},
        method="POST",
    )
    with urlopen(req, timeout=timeout or AI_TIMEOUT) as res:
        raw = res.read()
        if res.headers.get("Content-Encoding") == "gzip":
            raw = gzip.decompress(raw)
        return json.loads(raw.decode("utf-8", "replace"))


def _strip_json(text: str) -> dict:
    """모델이 ```json 울타리나 앞뒤 설명을 붙여도 JSON 만 뽑아 낸다."""
    s = str(text or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s)
    s = re.sub(r"\s*```$", "", s).strip()
    try:
        return json.loads(s)
    except Exception:
        pass
    start = s.find("{")
    end = s.rfind("}")
    if start >= 0 and end > start:
        try:
            return json.loads(s[start:end + 1])
        except Exception:
            pass
    raise HTTPException(status_code=502, detail="AI 응답을 JSON 으로 읽지 못했어요. 다시 한 번 시도해 주세요.")


def _need_provider(provider: str) -> str:
    """groq · gemini · both(통합). both 는 둘 중 하나만 살아 있어도 동작한다."""
    p = (provider or "groq").strip().lower()
    if p not in ("groq", "gemini", "both"):
        raise HTTPException(status_code=400, detail="provider 는 groq · gemini · both 중 하나여야 해요.")
    if p == "groq" and not GROQ_API_KEY:
        raise HTTPException(status_code=503, detail="서버에 GROQ_API_KEY 가 등록되지 않았어요.")
    if p == "gemini" and not GEMINI_API_KEY:
        raise HTTPException(status_code=503, detail="서버에 GEMINI_API_KEY 가 등록되지 않았어요.")
    if p == "both" and not (GROQ_API_KEY or GEMINI_API_KEY):
        raise HTTPException(status_code=503, detail="서버에 AI 키가 하나도 없어요.")
    return p


def _need_mode(mode: str) -> str:
    m = (mode or "lecture").strip().lower()
    if m not in MODES:
        raise HTTPException(status_code=400, detail="mode 는 lecture 또는 meeting 이어야 해요.")
    return m


def _friendly_ai_error(raw: str, code: int = 0) -> str:
    """영어 JSON 오류를 사용자에게 그대로 보여 주지 않는다."""
    low = (raw or "").lower()
    if code == 429 or "rate limit" in low or "rate_limit" in low or "tokens per minute" in low:
        return "AI가 잠시 붐비네요(무료 한도). 30초쯤 뒤에 다시 시도해 주세요."
    if code == 413 or "too large" in low or "request too large" in low:
        return "한 번에 보낸 내용이 너무 많아요. 자료를 조금 줄이거나 나눠서 해 주세요."
    if code in (401, 403):
        return "AI 키가 만료됐거나 권한이 없어요. 서버 환경변수를 확인해 주세요."
    if code == 404:
        return "이 AI 모델을 지금 쓸 수 없어요. 다른 AI를 골라 주세요."
    if code in (500, 502, 503, 504):
        return "AI 서버가 잠시 불안정해요. 조금 뒤 다시 시도해 주세요."
    return "AI 요청이 실패했어요. 잠시 뒤 다시 시도해 주세요."


def _groq_once(model: str, system: str, user: str, json_mode: bool, temperature: float) -> str:
    payload = {
        "model": model,
        "temperature": temperature,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}
    try:
        try:
            data = _post_json_retry(
                "https://api.groq.com/openai/v1/chat/completions", payload,
                {"Authorization": "Bearer " + GROQ_API_KEY})
        except HTTPError as exc:
            if json_mode and exc.code == 400:
                payload.pop("response_format", None)
                data = _post_json_retry(
                    "https://api.groq.com/openai/v1/chat/completions", payload,
                    {"Authorization": "Bearer " + GROQ_API_KEY})
            else:
                raise
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=_friendly_ai_error(detail, exc.code)) from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=_friendly_ai_error(str(exc))) from exc
    try:
        return data["choices"][0]["message"]["content"]
    except Exception as exc:
        raise HTTPException(status_code=502, detail="AI 응답에 글이 없어요. 다시 시도해 주세요.") from exc


def groq_chat(system: str, user: str, json_mode: bool = True, temperature: float = 0.3,
              models: list[str] | None = None) -> str:
    """모델 체인을 차례로 시도 — 429(TPM)·404(모델 없음)면 다음 모델로."""
    chain = models or ([GROQ_MODEL] + [m for m in GROQ_CHAT_MODELS if m != GROQ_MODEL])
    last = None
    for model in chain:
        try:
            return _groq_once(model, system, user, json_mode, temperature)
        except HTTPException as exc:
            last = exc
            msg = str(exc.detail)
            if "붐비" in msg or "쓸 수 없" in msg or "너무 많" in msg:
                continue                    # 다음 모델로
            raise
    raise last or HTTPException(status_code=502, detail="AI 요청이 실패했어요. 잠시 뒤 다시 시도해 주세요.")


def gemini_chat(system: str, user: str, temperature: float = 0.3) -> str:
    payload = {
        "systemInstruction": {"parts": [{"text": system}]},
        "contents": [{"role": "user", "parts": [{"text": user}]}],
        "generationConfig": {"temperature": temperature, "responseMimeType": "application/json"},
    }
    url = ("https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent?key=%s"
           % (GEMINI_MODEL, quote(GEMINI_API_KEY, safe="")))
    try:
        data = _post_json_retry(url, payload)
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=_friendly_ai_error(detail, exc.code)) from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=_friendly_ai_error(str(exc))) from exc
    try:
        parts = data["candidates"][0]["content"]["parts"]
        return "".join(p.get("text", "") for p in parts)
    except Exception as exc:
        raise HTTPException(status_code=502, detail="Gemini 응답에 글이 없어요.") from exc


def gemini_audio(path: Path, mime: str, prompt: str, temperature: float = 0.2) -> str:
    """오디오를 inline_data 로 보내 받아쓰기 + 요약을 한 번에 받는다."""
    raw = path.read_bytes()
    payload = {
        "contents": [{
            "role": "user",
            "parts": [
                {"text": prompt},
                {"inline_data": {"mime_type": mime, "data": base64.b64encode(raw).decode("ascii")}},
            ],
        }],
        "generationConfig": {"temperature": temperature, "responseMimeType": "application/json"},
    }
    url = ("https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent?key=%s"
           % (GEMINI_MODEL, quote(GEMINI_API_KEY, safe="")))
    try:
        data = _post_json_retry(url, payload)
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=_friendly_ai_error(detail, exc.code)) from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=_friendly_ai_error(str(exc))) from exc
    try:
        parts = data["candidates"][0]["content"]["parts"]
        return "".join(p.get("text", "") for p in parts)
    except Exception as exc:
        raise HTTPException(status_code=502, detail="Gemini 응답에 글이 없어요.") from exc


def groq_transcribe(path: Path, filename: str, mime: str, language: str = "ko", prompt: str = "") -> dict:
    try:
        return _post_multipart(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            {"model": GROQ_WHISPER, "language": language, "response_format": "verbose_json",
             "temperature": "0", "prompt": (prompt or "")[:800]},
            filename, path.read_bytes(), mime,
            {"Authorization": "Bearer " + GROQ_API_KEY},
        )
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=f"Groq 받아쓰기가 실패했어요 ({exc.code}) {detail}") from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Groq 받아쓰기가 실패했어요: {exc}") from exc


# ── 요약 프롬프트 ───────────────────────────────────────────
SUMMARY_SCHEMA = """{
  "title": "한 줄 제목",
  "overview": "3~5문장 요약",
  "key_points": [{"title": "핵심 개념", "detail": "설명"}],
  "exam_points": ["시험에 나올 만한 포인트"],
  "notices": ["과제·공지·일정"],
  "decisions": ["확정(결정)된 사항"],
  "actions": [{"task": "할 일", "owner": "담당자", "due": "마감일"}],
  "keywords": ["핵심 키워드"]
}"""


def summary_prompt(mode: str, context_text: str, transcript_label: str = "") -> tuple[str, str]:
    """(system, 앞부분) — 뒤에 받아쓴 글/붙여넣은 글을 붙여서 쓴다."""
    context = (context_text or "").strip()[:6000]
    if mode == "meeting":
        system = ("너는 회의록을 정리하는 비서다. 받아쓴 회의 내용을 한국어로 구조화해 "
                  "확정된 결정과 담당자·마감일이 분명한 할 일을 뽑아낸다. "
                  "내용에 없는 것은 지어내지 말고 빈 배열로 둔다. 반드시 JSON 만 출력한다.")
        user = (
            "아래 회의 내용을 정리해 JSON 으로만 답해라.\n"
            f"스키마: {SUMMARY_SCHEMA}\n"
            "규칙: mode=meeting 이므로 exam_points 와 notices 는 빈 배열. "
            "decisions 에는 실제로 정해진 것만, actions 에는 담당자와 마감일을 최대한 채운다. "
            "key_points 는 논의된 안건별 정리(3~6개), keywords 는 5~10개.\n\n"
            + (f"[회의 사전 키워드·자료]\n{context}\n\n" if context else "")
            + "[받아쓴 회의]\n"
        )
        return system, user
    system = ("너는 대학생의 강의 노트를 정리해 주는 조교다. 받아쓴 강의를 한국어로 구조화해 "
              "핵심 개념, 시험 포인트, 과제·공지를 뽑아낸다. 내용에 없는 것은 지어내지 말고 빈 배열로 둔다. "
              "반드시 JSON 만 출력한다.")
    user = (
        "아래 강의를 정리해 JSON 으로만 답해라.\n"
        f"스키마: {SUMMARY_SCHEMA}\n"
        "규칙: mode=lecture 이므로 decisions 와 actions 는 빈 배열. "
        "key_points 는 3~8개(개념 이름 + 쉽게 풀어 쓴 설명), exam_points 는 2~6개, "
        "notices 는 과제·공지·일정만, keywords 는 5~12개.\n\n"
        + (f"[강의자료·사전 텍스트]\n{context}\n\n" if context else "")
        + "[받아쓴 강의]\n"
    )
    return system, user


def _blank_summary(title: str = "") -> dict:
    return {"title": title, "overview": "", "key_points": [], "exam_points": [],
            "notices": [], "decisions": [], "actions": [], "keywords": []}


def _norm_summary(raw: dict, fallback_title: str = "") -> dict:
    out = _blank_summary(fallback_title)

    def as_list(v):
        return v if isinstance(v, list) else ([] if v in (None, "") else [v])

    if not isinstance(raw, dict):
        return out
    for k in ("title", "overview"):
        if isinstance(raw.get(k), str):
            out[k] = raw[k].strip()
    kp = []
    for item in as_list(raw.get("key_points")):
        if isinstance(item, dict):
            kp.append({"title": str(item.get("title", "")).strip(),
                       "detail": str(item.get("detail", "")).strip()})
        elif isinstance(item, str) and item.strip():
            kp.append({"title": item.strip(), "detail": ""})
    out["key_points"] = [x for x in kp if x["title"] or x["detail"]][:12]
    for k in ("exam_points", "notices", "decisions", "keywords"):
        out[k] = [str(x).strip() for x in as_list(raw.get(k)) if str(x).strip()][:20]
    acts = []
    for item in as_list(raw.get("actions")):
        if isinstance(item, dict):
            t = str(item.get("task", "")).strip()
            if t:
                acts.append({"task": t, "owner": str(item.get("owner", "")).strip(),
                             "due": str(item.get("due", "")).strip()})
        elif isinstance(item, str) and item.strip():
            acts.append({"task": item.strip(), "owner": "", "due": ""})
    out["actions"] = acts[:20]
    if not out["title"]:
        out["title"] = fallback_title or "AI 요약"
    return out


def _read_upload(file: UploadFile) -> tuple[bytes, str, str]:
    name = file.filename or "audio.m4a"
    ext = Path(name).suffix.lower() or ".m4a"
    chunks: list[bytes] = []
    size = 0
    while True:
        chunk = file.file.read(1024 * 1024)
        if not chunk:
            break
        size += len(chunk)
        if size > AI_MAX_MB * 1024 * 1024:
            raise HTTPException(status_code=413, detail=f"녹음 파일은 {AI_MAX_MB}MB 까지 올릴 수 있어요.")
        chunks.append(chunk)
    return b"".join(chunks), name, ext


AUDIO_MIME = {
    ".m4a": "audio/mp4", ".mp4": "audio/mp4", ".aac": "audio/aac", ".mp3": "audio/mpeg",
    ".wav": "audio/wav", ".webm": "audio/webm", ".ogg": "audio/ogg", ".oga": "audio/ogg",
    ".flac": "audio/flac", ".amr": "audio/amr", ".caf": "audio/x-caf",
}


@app.post("/ai/transcribe-summarize")
async def ai_transcribe_summarize(
    file: UploadFile = File(...),
    provider: str = Form("groq"),
    mode: str = Form("lecture"),
    context_text: str = Form(""),
    prev_text: str = Form(""),
):
    """오디오 → 받아쓰기 → 문맥 교정 → 구조화 요약.
    provider=both 면 Groq 가 받아쓰고 Gemini 가 교정, 요약은 Groq 1차 → Gemini 보완."""
    p = _need_provider(provider)
    m = _need_mode(mode)
    data, name, ext = _read_upload(file)
    if not data:
        raise HTTPException(status_code=400, detail="녹음 파일이 비어 있어요.")
    mime = AUDIO_MIME.get(ext, file.content_type or "audio/mp4")
    system, head = summary_prompt(m, context_text)
    duration = None

    if p in ("groq", "both") and GROQ_API_KEY:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / ("audio" + ext)
            path.write_bytes(data)
            try:
                tr = await asyncio.to_thread(groq_transcribe, path, name, mime)
                text = str(tr.get("text", "")).strip()
                duration = tr.get("duration")
            except HTTPException:
                if p == "groq":
                    raise
                text = ""
    else:
        text = ""

    if not text and GEMINI_API_KEY:
        if len(data) > 16 * 1024 * 1024:
            raise HTTPException(status_code=413,
                                detail="Gemini 는 16MB 까지 한 번에 보낼 수 있어요. 더 긴 녹음은 Groq 를 골라 주세요.")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / ("audio" + ext)
            path.write_bytes(data)
            prompt = ("다음 오디오를 한국어로 받아써서 JSON 으로만 답해라. 요약하지 말고 들린 그대로. "
                      "형식: {\"text\": \"받아쓴 글\"}"
                      + ((" 참고 낱말: " + context_text[:600]) if context_text else ""))
            raw = await asyncio.to_thread(gemini_audio, path, mime, prompt, 0.0)
        try:
            text = str(_strip_json(raw).get("text", "")).strip()
        except HTTPException:
            text = str(raw or "").strip()

    if not text:
        raise HTTPException(status_code=422, detail="받아쓴 내용이 비어 있어요. 녹음이 너무 짧거나 소리가 작았을 수 있어요.")

    raw_text = text
    fix_provider = "gemini" if p == "both" else p
    text = await asyncio.to_thread(correct_transcript, fix_provider, text, prev_text, context_text)
    summary, meta = await asyncio.to_thread(summarize_pipeline, p, system, head, text, name)
    return JSONResponse({"ok": True, "provider": p, "mode": m, "text": text, "raw_text": raw_text,
                         "corrected": text != raw_text, "duration": duration, "summary": summary,
                         "model": (meta["models"] or [""])[-1], "models": meta["models"],
                         "steps": meta["steps"]})


class SummarizeIn(BaseModel):
    text: str = ""
    provider: str = "groq"
    mode: str = "lecture"
    context_text: str = ""


def _correct_prompt(raw: str, prev_text: str, context_text: str) -> tuple[str, str]:
    system = ("너는 한국어 받아쓰기 교정기다. 발음이 비슷해 잘못 인식된 단어, 전공·전문 용어, "
              "문맥상 어색한 단어를 바로잡는다. 특히 화자가 경상도 등 지역 사투리·억양·방언 어미"
              "('~했나', '~카더라', '~하노', '~데이', '~댔데이' 등)를 섞어 말해서 오인식된 경우에도, "
              "앞뒤 문맥과 사전 자료를 바탕으로 화자의 의도에 맞는 표준어로 정확히 고친다. "
              "사투리 어미는 표준어로만 바꾸고('~하데이'→'~한다', '~카더라'→'~라고 한다', '~했나'→'~했다', "
              "'~하노'→'~한다'), 말의 뜻이나 사실 관계는 절대 바꾸지 않는다. "
              "내용을 더하거나 줄이거나 요약하지 않고, 들린 문장만 깔끔하게 고친다. "
              "확신이 없으면 그대로 둔다. 반드시 JSON 만 출력한다.")
    user = (
        "아래 받아쓴 글을 교정해 JSON 으로만 답해라. 형식: {\"text\": \"교정한 글\"}\n\n"
        + (("[앞 문장 문맥]\n" + prev_text[-1200:] + "\n\n") if prev_text else "")
        + (("[사전 자료·키워드]\n" + context_text[:1600] + "\n\n") if context_text else "")
        + "[받아쓴 글]\n" + raw[:2500]
    )
    return system, user


def correct_transcript(provider: str, raw: str, prev_text: str = "", context_text: str = "") -> str:
    """받아쓰기 결과를 LLM 으로 문맥 교정. 실패하면 원문 그대로 돌려준다(자막이 끊기지 않게)."""
    raw = (raw or "").strip()
    if not raw or len(raw) < 4:
        return raw
    system, user = _correct_prompt(raw, prev_text or "", context_text or "")
    if provider == "both":
        for prov in ("gemini", "groq"):
            if (prov == "gemini" and GEMINI_API_KEY) or (prov == "groq" and GROQ_API_KEY):
                fixed = correct_transcript(prov, raw, prev_text, context_text)
                if fixed != raw:
                    return fixed
        return raw
    try:
        if provider == "gemini" and GEMINI_API_KEY:
            out = gemini_chat(system, user, 0.1)
        elif GROQ_API_KEY:
            out = groq_chat(system, user, True, 0.1, GROQ_LIGHT_MODELS)
        else:
            return raw
        fixed = str(_strip_json(out).get("text", "")).strip()
    except Exception:
        return raw
    if not fixed:
        return raw
    a, b = len(raw), len(fixed)
    if b < a * 0.5 or b > a * 1.8:          # 너무 달라지면 요약·창작으로 보고 원문 유지
        return raw
    return fixed


@app.post("/ai/transcribe")
async def ai_transcribe(
    file: UploadFile = File(...),
    provider: str = Form("groq"),
    context_text: str = Form(""),
    prev_text: str = Form(""),
):
    """짧은 오디오 조각 하나만 빠르게 받아쓰기 — 실시간 자막의 4~5초 정밀 교정용.
    요약·문제 출제 없이 글자만 돌려주므로 가볍다."""
    p = _need_provider(provider)
    data, name, ext = _read_upload(file)
    if not data:
        raise HTTPException(status_code=400, detail="오디오가 비어 있어요.")
    mime = AUDIO_MIME.get(ext, file.content_type or "audio/mp4")

    if p in ("groq", "both") and GROQ_API_KEY:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / ("chunk" + ext)
            path.write_bytes(data)
            tr = await asyncio.to_thread(groq_transcribe, path, name, mime, "ko", context_text or "")
        text = str(tr.get("text", "")).strip()
        fixed = await asyncio.to_thread(correct_transcript, "gemini" if p == "both" else p,
                                        text, prev_text, context_text)
        return JSONResponse({"ok": True, "provider": p, "text": fixed, "raw_text": text,
                             "corrected": fixed != text, "model": GROQ_WHISPER,
                             "duration": tr.get("duration")})

    if len(data) > 12 * 1024 * 1024:
        raise HTTPException(status_code=413, detail="자막 조각은 12MB 까지예요.")
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / ("chunk" + ext)
        path.write_bytes(data)
        prompt = ("다음 오디오를 한국어로 받아써서 글자만 JSON 으로 돌려줘라. 요약하지 말고 들린 그대로. "
                  "형식: {\"text\": \"받아쓴 글\"}."
                  + ((" 앞 문맥: " + prev_text[-600:]) if prev_text else "")
                  + ((" 참고 낱말: " + context_text[:600]) if context_text else ""))
        raw = await asyncio.to_thread(gemini_audio, path, mime, prompt, 0.0)
    try:
        text = str(_strip_json(raw).get("text", "")).strip()
    except HTTPException:
        text = str(raw or "").strip()
    fixed = await asyncio.to_thread(correct_transcript, p, text, prev_text, context_text)
    return JSONResponse({"ok": True, "provider": p, "text": fixed, "raw_text": text,
                         "corrected": fixed != text, "model": GEMINI_MODEL})


def _norm_provider_models(p: str) -> list[str]:
    out = []
    if p in ("groq", "both") and GROQ_API_KEY:
        out.append(GROQ_MODEL)
    if p in ("gemini", "both") and GEMINI_API_KEY:
        out.append(GEMINI_MODEL)
    return out


def _gemini_refine_summary(system: str, user_text: str, first: dict) -> dict:
    """1차(Groq) 요약을 Gemini 가 원문과 대조해 빠진 디테일을 보완한다."""
    sys2 = ("너는 요약 감수자다. 원문과 1차 요약을 함께 보고, 1차 요약에서 빠졌거나 어색한 핵심·디테일을 "
            "보완해 최종 요약을 만든다. 원문에 없는 내용은 절대 만들지 않는다. 반드시 JSON 만 출력한다.")
    usr2 = (
        "아래 스키마 그대로, 원문을 반영한 최종 요약을 JSON 으로만 답해라.\n"
        f"스키마: {SUMMARY_SCHEMA}\n\n"
        "[원문]\n" + user_text[:12000] + "\n\n"
        "[1차 요약]\n" + json.dumps(first, ensure_ascii=False)[:8000]
    )
    out = gemini_chat(sys2, usr2, 0.2)
    return _norm_summary(_strip_json(out))


def summarize_pipeline(p: str, system: str, head: str, text: str, name: str) -> tuple[dict, dict]:
    """(요약, meta) — both 는 Groq 1차 → Gemini 보완, 한쪽이 죽으면 살아 있는 쪽으로 폴백."""
    meta = {"provider": p, "models": [], "steps": []}
    first = None
    if p in ("groq", "both") and GROQ_API_KEY:
        try:
            raw = groq_chat(system, head + text)
            first = _norm_summary(_strip_json(raw), name)
            meta["models"].append(GROQ_MODEL)
            meta["steps"].append("groq:1차 요약")
        except HTTPException as exc:
            if p == "groq" and not GEMINI_API_KEY:
                raise
            meta["steps"].append("groq 실패 → gemini: " + str(exc.detail)[:80])
    if p == "gemini" or first is None:
        if not GEMINI_API_KEY:
            raise HTTPException(status_code=503, detail="서버에 GEMINI_API_KEY 가 등록되지 않았어요.")
        prompt = (system + "\n\n" + head + text + "\n(위 글을 정리해 스키마대로 JSON 만 출력해라.)")
        raw = gemini_chat(system, prompt)
        meta["models"].append(GEMINI_MODEL)
        meta["steps"].append("gemini:요약")
        return _norm_summary(_strip_json(raw), name), meta
    if p == "both" and first is not None:
        if GEMINI_API_KEY:
            try:
                refined = _gemini_refine_summary(system, head + text, first)
                meta["models"].append(GEMINI_MODEL)
                meta["steps"].append("gemini:보완")
                if refined and (refined.get("overview") or refined.get("key_points")):
                    return refined, meta
            except HTTPException as exc:
                meta["steps"].append("gemini 보완 실패 → groq 결과: " + str(exc.detail)[:120])
        return first, meta
    return first, meta


def _parse_questions(parsed, types: list[str], count: int) -> list[dict]:
    qs = parsed.get("questions") if isinstance(parsed, dict) else None
    if not isinstance(qs, list) or not qs:
        return []
    out = []
    for i, q in enumerate(qs[:count], 1):
        if not isinstance(q, dict):
            continue
        t = str(q.get("type", "")).strip()
        if t not in types:
            t = types[0]
        opts = q.get("options") if isinstance(q.get("options"), list) else []
        opts = [str(o).strip() for o in opts if str(o).strip()]
        idx = q.get("answer_index")
        try:
            idx = int(idx) if idx is not None else None
        except Exception:
            idx = None
        if t == "선다형" and not (idx and 1 <= idx <= len(opts)):
            idx = 1
        out.append({
            "no": i, "type": t,
            "question": str(q.get("question", "")).strip(),
            "options": opts if t == "선다형" else [],
            "answer_index": idx if t == "선다형" else None,
            "answer": str(q.get("answer", "")).strip(),
            "keywords": [str(k).strip() for k in (q.get("keywords") or []) if str(k).strip()][:8],
        })
    return [q for q in out if q["question"]]


def quiz_pipeline(p: str, system: str, user: str, types: list[str], count: int,
                  text: str, context_text: str) -> tuple[list[dict], dict]:
    """문제 출제 — both 는 Groq 초안 → Gemini 보완(중복·오류·유형 균형)."""
    meta = {"provider": p, "models": [], "steps": []}
    raw = None
    if p in ("groq", "both") and GROQ_API_KEY:
        try:
            raw = groq_chat(system, user, True, 0.5)
            meta["models"].append(GROQ_MODEL)
            meta["steps"].append("groq:초안 문제")
        except HTTPException as exc:
            if p == "groq" and not GEMINI_API_KEY:
                raise
            meta["steps"].append("groq 실패 → gemini: " + str(exc.detail)[:80])
    if p == "gemini" or raw is None:
        if not GEMINI_API_KEY:
            raise HTTPException(status_code=502, detail="AI가 잠시 붐비네요. 조금 뒤 다시 시도해 주세요.")
        raw = gemini_chat(system, user, 0.5)
        meta["models"].append(GEMINI_MODEL)
        meta["steps"].append("gemini:문제")
        return _parse_questions(_strip_json(raw), types, count), meta

    draft = _parse_questions(_strip_json(raw), types, count)
    if p == "both" and GEMINI_API_KEY and draft:
        try:
            sys2 = ("너는 시험 출제 감수자다. 초안 문제에서 중복·오류·너무 쉬운 문제를 고치고, "
                    "빠진 핵심을 더해 최종 문제 세트를 만든다. 원문에 없는 내용은 내지 않는다. JSON 만 출력한다.")
            usr2 = (
                f"아래 강의 노트와 초안 문제로 최종 {count}문항을 만들어 JSON 으로만 답해라.\n"
                f"유형은 이 안에서만: {', '.join(types)}\n"
                f"스키마: {QUIZ_SCHEMA}\n\n"
                "[강의 노트]\n" + text[:15000] + "\n\n"
                + (("[참고 자료]\n" + context_text[:8000] + "\n\n") if context_text else "")
                + "[초안 문제]\n" + json.dumps(draft, ensure_ascii=False)[:9000]
            )
            out = gemini_chat(sys2, usr2, 0.4)
            final = _parse_questions(_strip_json(out), types, count)
            meta["models"].append(GEMINI_MODEL)
            meta["steps"].append("gemini:보완")
            if final:
                return final, meta
        except HTTPException as exc:
            meta["steps"].append("gemini 보완 실패 → groq 초안: " + str(exc.detail)[:120])
    return draft, meta


@app.post("/ai/summarize-text")
async def ai_summarize_text(body: SummarizeIn):
    """녹음 없이 속기·붙여넣기 텍스트만으로 같은 모양의 요약. provider=both 면 Groq → Gemini 보완."""
    p = _need_provider(body.provider)
    m = _need_mode(body.mode)
    text = (body.text or "").strip()
    if not text:
        raise HTTPException(status_code=400, detail="요약할 텍스트가 비어 있어요.")
    if len(text) > 60000:
        text = text[:60000]
    system, head = summary_prompt(m, body.context_text)
    summary, meta = await asyncio.to_thread(summarize_pipeline, p, system, head, text, "")
    return JSONResponse({"ok": True, "provider": p, "mode": m, "text": text,
                         "summary": summary, "model": (meta["models"] or [""])[-1],
                         "models": meta["models"], "steps": meta["steps"]})


class QuizIn(BaseModel):
    text: str = ""
    context_text: str = ""
    provider: str = "groq"
    types: list[str] = ["선다형", "단답형"]
    count: int = 5


QUIZ_SCHEMA = """{
  "questions": [
    {"no": 1, "type": "선다형", "question": "문제", "options": ["보기1","보기2","보기3","보기4"],
     "answer_index": 1, "answer": "모범답안", "keywords": ["채점 키워드"]}
  ]
}"""


@app.post("/ai/quiz")
async def ai_quiz(body: QuizIn):
    """사용자가 고른 유형만, 고른 문항 수만큼 출제한다. provider=both 면 Groq 초안 → Gemini 보완."""
    p = _need_provider(body.provider)
    text = (body.text or "").strip()
    if not text:
        raise HTTPException(status_code=400, detail="문제를 낼 노트 내용이 비어 있어요.")
    types = [t for t in (body.types or []) if t in QUIZ_TYPES]
    if not types:
        raise HTTPException(status_code=400, detail="유형은 " + " · ".join(QUIZ_TYPES) + " 중에서 골라 주세요.")
    count = int(body.count or 5)
    if count < 1 or count > 50:
        raise HTTPException(status_code=400, detail="문항 수는 1~50 사이로 정해 주세요.")
    system = ("너는 대학 교수다. 강의 내용으로 시험 문제를 낸다. 문제는 한국어, "
              "정답이 하나로 분명하게, 노트에 없는 내용은 내지 않는다. 반드시 JSON 만 출력한다.")
    user = (
        f"아래 강의 노트로 모의시험 {count}문항을 내라.\n"
        f"유형은 반드시 이 안에서만, 골고루: {', '.join(types)}\n"
        f"스키마: {QUIZ_SCHEMA}\n"
        "규칙: 선다형은 options 4개와 answer_index(1부터), 나머지 유형은 options 를 빈 배열로. "
        "answer 에는 모범답안(서술형·논술형은 3~6문장), keywords 에는 채점 때 볼 핵심 키워드 2~5개. "
        "no 는 1부터 차례대로.\n\n"
        + (f"[참고 자료]\n{(body.context_text or '')[:10000]}\n\n" if body.context_text else "")
        + "[강의 노트]\n" + text[:18000]
    )
    questions, meta = await asyncio.to_thread(quiz_pipeline, p, system, user, types, count, text, body.context_text or "")
    if not questions:
        raise HTTPException(status_code=502, detail="문제를 만들지 못했어요. 다시 시도해 주세요.")
    return JSONResponse({"ok": True, "provider": p, "model": (meta["models"] or [""])[-1],
                         "models": meta["models"], "steps": meta["steps"], "questions": questions})


class GradeIn(BaseModel):
    question: str = ""
    type: str = "서술형"
    model_answer: str = ""
    user_answer: str = ""
    keywords: list[str] = []
    provider: str = "groq"


@app.post("/ai/grade")
async def ai_grade(body: GradeIn):
    """답안 채점 — 점수·정오·빠진 핵심 키워드·피드백."""
    p = _need_provider(body.provider)
    ua = (body.user_answer or "").strip()
    if not ua:
        raise HTTPException(status_code=400, detail="내 답안이 비어 있어요.")
    system = ("너는 대학 시험 채점 조교다. 모범답안과 핵심 키워드를 기준으로 학생 답안을 채점한다. "
              "점수는 0~100 정수, 빠진 키워드를 분명히 짚고, 따뜻하지만 정확하게 피드백한다. JSON 만 출력한다.")
    user = (
        "아래 답안을 채점해 JSON 으로만 답해라.\n"
        '{"score": 0, "verdict": "정답|부분정답|오답", "correct": true, '
        '"missing_keywords": ["빠진 키워드"], "feedback": "2~4문장 피드백", "better_answer": "더 나은 답안 요약"}\n'
        f"문항 유형: {body.type}\n"
        f"문항: {body.question[:3000]}\n"
        f"모범답안: {(body.model_answer or '')[:4000]}\n"
        f"핵심 키워드: {', '.join(body.keywords or [])[:600]}\n"
        f"학생 답안: {ua[:4000]}\n"
    )
    if p == "groq":
        raw = await asyncio.to_thread(groq_chat, system, user, True, 0.2)
        model = GROQ_MODEL
    else:
        raw = await asyncio.to_thread(gemini_chat, system, user, 0.2)
        model = GEMINI_MODEL
    g = _strip_json(raw)
    try:
        score = max(0, min(100, int(round(float(g.get("score", 0))))))
    except Exception:
        score = 0
    verdict = str(g.get("verdict", "")).strip() or ("정답" if score >= 90 else ("부분정답" if score >= 40 else "오답"))
    correct = g.get("correct")
    if not isinstance(correct, bool):
        correct = score >= 90
    missing = [str(x).strip() for x in (g.get("missing_keywords") or []) if str(x).strip()][:10]
    return JSONResponse({
        "ok": True, "provider": p, "model": model,
        "score": score, "verdict": verdict, "correct": correct,
        "missing_keywords": missing,
        "feedback": str(g.get("feedback", "")).strip(),
        "better_answer": str(g.get("better_answer", "")).strip(),
    })


# ── 성분 검색기 (v1.5.0) ──────────────────────────────────────
@app.get("/ingredient/search-product")
def ingredient_search_product(q: str = Query("", max_length=60),
                              field: str = Query("cosmetic"),
                              limit: int = Query(6, ge=1, le=12)):
    return JSONResponse(api_search_product(q, field, limit))


@app.get("/ingredient/search-by-ingredient")
def ingredient_search_by_ingredient(q: str = Query("", max_length=60),
                                    field: str = Query("cosmetic"),
                                    limit: int = Query(8, ge=1, le=12)):
    try:
        return JSONResponse(api_search_ingredient(q, field, limit))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.get("/ingredient/analyze")
def ingredient_analyze_get(text: str = Query("", max_length=8000),
                           field: str = Query("cosmetic")):
    if not (text or "").strip():
        raise HTTPException(status_code=400, detail="분석할 전성분을 붙여넣어 주세요.")
    return JSONResponse(api_analyze(text, field))


@app.post("/ingredient/analyze")
async def ingredient_analyze_post(body: dict):
    text = str((body or {}).get("text") or "")
    field = str((body or {}).get("field") or "cosmetic")
    if not text.strip():
        raise HTTPException(status_code=400, detail="분석할 전성분을 붙여넣어 주세요.")
    return JSONResponse(api_analyze(text, field))


@app.get("/ingredient/status")
def ingredient_status():
    return JSONResponse(api_status())


@app.exception_handler(HTTPException)
async def http_error(_request, exc: HTTPException):
    return JSONResponse(status_code=exc.status_code, content={"ok": False, "detail": exc.detail})
