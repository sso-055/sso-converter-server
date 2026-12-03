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
import html
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response

APP_VERSION = "1.0.0"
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


@app.exception_handler(HTTPException)
async def http_error(_request, exc: HTTPException):
    return JSONResponse(status_code=exc.status_code, content={"ok": False, "detail": exc.detail})
