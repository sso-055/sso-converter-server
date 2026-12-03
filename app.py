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
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response

APP_VERSION = "1.1.0"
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


@app.exception_handler(HTTPException)
async def http_error(_request, exc: HTTPException):
    return JSONResponse(status_code=exc.status_code, content={"ok": False, "detail": exc.detail})
