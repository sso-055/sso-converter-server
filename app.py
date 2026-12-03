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
import zipfile
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from pydantic import BaseModel
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response

APP_VERSION = "1.2.0"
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
        "ai": ["/ai/transcribe-summarize", "/ai/summarize-text", "/ai/quiz", "/ai/grade"],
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
        "ai": {"groq": bool(GROQ_API_KEY), "gemini": bool(GEMINI_API_KEY),
               "groq_model": GROQ_MODEL, "gemini_model": GEMINI_MODEL},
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
    """ytInitialData 안에서 videoRenderer 를 전부 찾아낸다."""
    if isinstance(node, dict):
        for k, v in node.items():
            if k == key and isinstance(v, dict):
                yield v
            else:
                yield from _walk(v, key)
    elif isinstance(node, list):
        for v in node:
            yield from _walk(v, key)


def yt_search_sync(q: str, limit: int) -> list[dict]:
    """유튜브 검색 페이지의 ytInitialData 를 읽어 영상 목록으로"""
    url = "https://www.youtube.com/results?hl=ko&search_query=" + quote(q)
    page = fetch_text(url, timeout=9)
    m = re.search(r"var\s+ytInitialData\s*=\s*(\{.*?\});</script>", page, re.S)
    if not m:
        m = re.search(r"ytInitialData\s*=\s*(\{.*?\});", page, re.S)
    if not m:
        return []
    data = json.loads(m.group(1))
    out: list[dict] = []
    seen: set[str] = set()
    for v in _walk(data, "videoRenderer"):
        vid = v.get("videoId") or ""
        if not vid or vid in seen:
            continue
        title = ""
        tr = v.get("title") or {}
        if isinstance(tr.get("runs"), list) and tr["runs"]:
            title = tr["runs"][0].get("text", "")
        elif tr.get("simpleText"):
            title = tr["simpleText"]
        channel = ""
        owner = v.get("ownerText") or v.get("longBylineText") or {}
        if isinstance(owner.get("runs"), list) and owner["runs"]:
            channel = owner["runs"][0].get("text", "")
        dur = (v.get("lengthText") or {}).get("simpleText", "")
        thumbs = (((v.get("thumbnail") or {}).get("thumbnails")) or [])
        thumb = thumbs[-1].get("url", "") if thumbs else ""
        if thumb.startswith("//"):
            thumb = "https:" + thumb
        seen.add(vid)
        out.append({
            "id": vid, "title": html.unescape(title), "channel": html.unescape(channel),
            "thumbnail": thumb, "duration": dur,
            "url": "https://www.youtube.com/watch?v=" + vid,
        })
        if len(out) >= limit:
            break
    return out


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
GROQ_WHISPER = os.getenv("GROQ_WHISPER", "whisper-large-v3")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
AI_MAX_MB = int(os.getenv("AI_MAX_MB", "24"))
AI_TIMEOUT = int(os.getenv("AI_TIMEOUT", "150"))

QUIZ_TYPES = ("선다형", "단답형", "서답형", "서술형", "논술형")
MODES = ("lecture", "meeting")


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
    p = (provider or "groq").strip().lower()
    if p not in ("groq", "gemini"):
        raise HTTPException(status_code=400, detail="provider 는 groq 또는 gemini 여야 해요.")
    if p == "groq" and not GROQ_API_KEY:
        raise HTTPException(status_code=503, detail="서버에 GROQ_API_KEY 가 등록되지 않았어요.")
    if p == "gemini" and not GEMINI_API_KEY:
        raise HTTPException(status_code=503, detail="서버에 GEMINI_API_KEY 가 등록되지 않았어요.")
    return p


def _need_mode(mode: str) -> str:
    m = (mode or "lecture").strip().lower()
    if m not in MODES:
        raise HTTPException(status_code=400, detail="mode 는 lecture 또는 meeting 이어야 해요.")
    return m


def groq_chat(system: str, user: str, json_mode: bool = True, temperature: float = 0.3) -> str:
    payload = {
        "model": GROQ_MODEL,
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
            data = _post_json(
                "https://api.groq.com/openai/v1/chat/completions",
                payload,
                {"Authorization": "Bearer " + GROQ_API_KEY},
            )
        except HTTPError as exc:
            if json_mode and exc.code == 400:      # response_format 을 모르는 모델이면 빼고 다시
                payload.pop("response_format", None)
                data = _post_json(
                    "https://api.groq.com/openai/v1/chat/completions",
                    payload,
                    {"Authorization": "Bearer " + GROQ_API_KEY},
                )
            else:
                raise
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=f"Groq 요청이 실패했어요 ({exc.code}) {detail}") from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Groq 요청이 실패했어요: {exc}") from exc
    try:
        return data["choices"][0]["message"]["content"]
    except Exception as exc:
        raise HTTPException(status_code=502, detail="Groq 응답에 글이 없어요.") from exc


def gemini_chat(system: str, user: str, temperature: float = 0.3) -> str:
    payload = {
        "systemInstruction": {"parts": [{"text": system}]},
        "contents": [{"role": "user", "parts": [{"text": user}]}],
        "generationConfig": {"temperature": temperature, "responseMimeType": "application/json"},
    }
    url = ("https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent?key=%s"
           % (GEMINI_MODEL, quote(GEMINI_API_KEY, safe="")))
    try:
        data = _post_json(url, payload)
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=f"Gemini 요청이 실패했어요 ({exc.code}) {detail}") from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Gemini 요청이 실패했어요: {exc}") from exc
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
        data = _post_json(url, payload)
    except HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", "replace")[:300]
        except Exception:
            pass
        raise HTTPException(status_code=502, detail=f"Gemini 요청이 실패했어요 ({exc.code}) {detail}") from exc
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Gemini 요청이 실패했어요: {exc}") from exc
    try:
        parts = data["candidates"][0]["content"]["parts"]
        return "".join(p.get("text", "") for p in parts)
    except Exception as exc:
        raise HTTPException(status_code=502, detail="Gemini 응답에 글이 없어요.") from exc


def groq_transcribe(path: Path, filename: str, mime: str, language: str = "ko") -> dict:
    try:
        return _post_multipart(
            "https://api.groq.com/openai/v1/audio/transcriptions",
            {"model": GROQ_WHISPER, "language": language, "response_format": "verbose_json",
             "temperature": "0"},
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
    context = (context_text or "").strip()[:14000]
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
):
    """오디오 → 받아쓰기 → 구조화 요약. 파일은 메모리에서만 다루고 저장하지 않는다."""
    p = _need_provider(provider)
    m = _need_mode(mode)
    data, name, ext = _read_upload(file)
    if not data:
        raise HTTPException(status_code=400, detail="녹음 파일이 비어 있어요.")
    mime = AUDIO_MIME.get(ext, file.content_type or "audio/mp4")
    system, user_head = summary_prompt(m, context_text)

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / ("audio" + ext)
        path.write_bytes(data)

        if p == "groq":
            tr = await asyncio.to_thread(groq_transcribe, path, name, mime)
            text = str(tr.get("text", "")).strip()
            duration = tr.get("duration")
        else:
            if len(data) > 16 * 1024 * 1024:
                raise HTTPException(status_code=413,
                                    detail="Gemini 는 16MB 까지 한 번에 보낼 수 있어요. 더 긴 녹음은 Groq 를 골라 주세요.")
            prompt = (system + "\n\n" + user_head +
                      "\n(위 오디오를 받아써서 그 내용으로 채워라. transcript 에는 받아쓴 글을 그대로 넣는다.)\n"
                      "스키마에 transcript 라는 글자 항목을 하나 더 넣어라.")
            raw = await asyncio.to_thread(gemini_audio, path, mime, prompt)
            parsed = _strip_json(raw)
            text = str(parsed.pop("transcript", "") or "").strip()
            duration = None
            summary = _norm_summary(parsed, name)
            return JSONResponse({"ok": True, "provider": p, "mode": m, "text": text,
                                 "duration": duration, "summary": summary,
                                 "model": GEMINI_MODEL})

    if not text:
        raise HTTPException(status_code=422, detail="받아쓴 내용이 비어 있어요. 녹음이 너무 짧거나 소리가 작았을 수 있어요.")
    raw = await asyncio.to_thread(groq_chat, system, user_head + text)
    summary = _norm_summary(_strip_json(raw), name)
    return JSONResponse({"ok": True, "provider": p, "mode": m, "text": text,
                         "duration": duration, "summary": summary, "model": GROQ_MODEL})


class SummarizeIn(BaseModel):
    text: str = ""
    provider: str = "groq"
    mode: str = "lecture"
    context_text: str = ""


@app.post("/ai/summarize-text")
async def ai_summarize_text(body: SummarizeIn):
    """녹음 없이 속기·붙여넣기 텍스트만으로 같은 모양의 요약."""
    p = _need_provider(body.provider)
    m = _need_mode(body.mode)
    text = (body.text or "").strip()
    if not text:
        raise HTTPException(status_code=400, detail="요약할 텍스트가 비어 있어요.")
    if len(text) > 60000:
        text = text[:60000]
    system, head = summary_prompt(m, body.context_text)
    if p == "groq":
        raw = await asyncio.to_thread(groq_chat, system, head + text)
        model = GROQ_MODEL
    else:
        prompt = (system + "\n\n" + head + text +
                  "\n(위 글을 정리해 스키마대로 JSON 만 출력해라. transcript 항목은 넣지 않는다.)")
        raw = await asyncio.to_thread(gemini_chat, system, prompt)
        model = GEMINI_MODEL
    return JSONResponse({"ok": True, "provider": p, "mode": m, "text": text,
                         "summary": _norm_summary(_strip_json(raw)), "model": model})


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
    """사용자가 고른 유형만, 고른 문항 수만큼 출제한다."""
    p = _need_provider(body.provider)
    text = (body.text or "").strip()
    if not text:
        raise HTTPException(status_code=400, detail="문제를 낼 노트 내용이 비어 있어요.")
    types = [t for t in (body.types or []) if t in QUIZ_TYPES]
    if not types:
        raise HTTPException(status_code=400, detail="유형은 " + " · ".join(QUIZ_TYPES) + " 중에서 골라 주세요.")
    count = int(body.count or 5)
    if count < 1 or count > 20:
        raise HTTPException(status_code=400, detail="문항 수는 1~20 사이로 정해 주세요.")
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
        + "[강의 노트]\n" + text[:45000]
    )
    if p == "groq":
        raw = await asyncio.to_thread(groq_chat, system, user, True, 0.5)
        model = GROQ_MODEL
    else:
        raw = await asyncio.to_thread(gemini_chat, system, user, 0.5)
        model = GEMINI_MODEL
    parsed = _strip_json(raw)
    qs = parsed.get("questions") if isinstance(parsed, dict) else None
    if not isinstance(qs, list) or not qs:
        raise HTTPException(status_code=502, detail="문제를 만들지 못했어요. 다시 시도해 주세요.")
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
    out = [q for q in out if q["question"]]
    if not out:
        raise HTTPException(status_code=502, detail="문제를 만들지 못했어요. 다시 시도해 주세요.")
    return JSONResponse({"ok": True, "provider": p, "model": model, "questions": out})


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


@app.exception_handler(HTTPException)
async def http_error(_request, exc: HTTPException):
    return JSONResponse(status_code=exc.status_code, content={"ok": False, "detail": exc.detail})
