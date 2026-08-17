from __future__ import annotations

import asyncio
import io
import os
import re
import shutil
import subprocess
import tempfile
import urllib.parse
from pathlib import Path
from typing import Final

import pymupdf
from docx import Document
from docx.shared import Inches, Pt
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import Response
from fastapi.staticfiles import StaticFiles

APP_NAME: Final = "PrivConvert"
MAX_FILE_BYTES: Final = int(os.getenv("MAX_FILE_BYTES", 25 * 1024 * 1024))
CONVERSION_TIMEOUT_SECONDS: Final = int(os.getenv("CONVERSION_TIMEOUT_SECONDS", 45))
CONVERSION_CONCURRENCY: Final = max(1, int(os.getenv("CONVERSION_CONCURRENCY", 2)))
RAM_TMP: Final = Path("/dev/shm") if Path("/dev/shm").is_dir() else Path(tempfile.gettempdir())
STATIC_DIR: Final = Path(__file__).resolve().parent / "static"

ALLOWED_INPUTS: Final = {"pdf", "docx", "doc", "odt", "rtf", "txt"}
MODERN_OUTPUTS: Final = {"pdf", "docx", "odt", "rtf", "txt"}
PDF_OUTPUTS: Final = {"docx", "txt"}
OFFICE_OUTPUTS: Final = MODERN_OUTPUTS

MIME_BY_EXT: Final = {
    "pdf": "application/pdf",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "odt": "application/vnd.oasis.opendocument.text",
    "rtf": "application/rtf",
    "txt": "text/plain; charset=utf-8",
}

app = FastAPI(title=APP_NAME, docs_url=None, redoc_url=None, openapi_url=None)
conversion_slots = asyncio.Semaphore(CONVERSION_CONCURRENCY)


@app.middleware("http")
async def security_headers(request: Request, call_next):
    response = await call_next(request)
    headers = response.headers
    headers["Cache-Control"] = "no-store, max-age=0"
    headers["Pragma"] = "no-cache"
    headers["X-Content-Type-Options"] = "nosniff"
    headers["Referrer-Policy"] = "no-referrer"
    headers["X-Frame-Options"] = "DENY"
    headers["Cross-Origin-Opener-Policy"] = "same-origin"
    headers["Cross-Origin-Resource-Policy"] = "same-origin"
    headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=(), payment=(), usb=()"
    headers["Content-Security-Policy"] = (
        "default-src 'self'; "
        "script-src 'self'; "
        "style-src 'self'; "
        "img-src 'self' data:; "
        "font-src 'self'; "
        "connect-src 'self'; "
        "object-src 'none'; "
        "base-uri 'none'; "
        "frame-ancestors 'none'; "
        "form-action 'self'"
    )
    if request.url.scheme == "https":
        headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return response


def clean_filename(value: str) -> str:
    decoded = urllib.parse.unquote(value).replace("\\", "/").split("/")[-1]
    decoded = re.sub(r"[\x00-\x1f\x7f]", "", decoded).strip()
    if not decoded or len(decoded) > 180:
        raise HTTPException(status_code=400, detail="Invalid filename.")
    return decoded


def validate_signature(ext: str, data: bytes) -> None:
    if not data:
        raise HTTPException(status_code=400, detail="The uploaded file is empty.")

    if ext == "pdf":
        if not data.startswith(b"%PDF-"):
            raise HTTPException(status_code=415, detail="File content does not match a PDF.")
        return

    if ext == "doc":
        if not data.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
            raise HTTPException(status_code=415, detail="File content does not match a legacy Word document.")
        return

    if ext == "rtf":
        if not data.lstrip().startswith(b"{\\rtf"):
            raise HTTPException(status_code=415, detail="File content does not match RTF.")
        return

    if ext in {"docx", "odt"}:
        import zipfile

        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = set(zf.namelist())
                if ext == "docx" and "word/document.xml" not in names:
                    raise HTTPException(status_code=415, detail="File content does not match DOCX.")
                if ext == "odt" and "mimetype" not in names:
                    raise HTTPException(status_code=415, detail="File content does not match ODT.")
                if ext == "odt":
                    mimetype = zf.read("mimetype")[:120]
                    if b"application/vnd.oasis.opendocument.text" not in mimetype:
                        raise HTTPException(status_code=415, detail="File content does not match ODT.")
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(status_code=415, detail="The document archive is invalid.") from exc
        return

    if ext == "txt":
        if b"\x00" in data[:8192]:
            # UTF-16 text can contain NULs; allow only if it decodes cleanly.
            for encoding in ("utf-16", "utf-16-le", "utf-16-be"):
                try:
                    data.decode(encoding)
                    return
                except UnicodeDecodeError:
                    pass
            raise HTTPException(status_code=415, detail="The text file appears to contain binary data.")
        try:
            data.decode("utf-8")
        except UnicodeDecodeError:
            try:
                data.decode("latin-1")
            except UnicodeDecodeError as exc:
                raise HTTPException(status_code=415, detail="Unsupported text encoding.") from exc
        return

    raise HTTPException(status_code=415, detail="Unsupported file type.")


def conversion_allowed(source: str, target: str) -> bool:
    if target not in MODERN_OUTPUTS or target == source:
        return False
    if source == "pdf":
        return target in PDF_OUTPUTS
    return source in ALLOWED_INPUTS and target in OFFICE_OUTPUTS


def decode_text(data: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-16", "latin-1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def pdf_to_txt(data: bytes) -> bytes:
    try:
        with pymupdf.open(stream=data, filetype="pdf") as pdf:
            pages = [page.get_text("text", sort=True).rstrip() for page in pdf]
    except Exception as exc:
        raise HTTPException(status_code=422, detail="The PDF could not be read or may be encrypted/corrupted.") from exc
    return ("\n\n--- Page break ---\n\n".join(pages).strip() + "\n").encode("utf-8")


def pdf_to_docx(data: bytes) -> bytes:
    """Create an editable DOCX, prioritizing text readability over pixel-perfect layout."""
    try:
        pdf = pymupdf.open(stream=data, filetype="pdf")
    except Exception as exc:
        raise HTTPException(status_code=422, detail="The PDF could not be read or may be encrypted/corrupted.") from exc

    if pdf.needs_pass:
        pdf.close()
        raise HTTPException(status_code=422, detail="Password-protected PDFs are not supported.")

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)

    for page_index, page in enumerate(pdf):
        blocks = page.get_text("dict", sort=True).get("blocks", [])
        text_found = False
        for block in blocks:
            if block.get("type") == 0:
                for line in block.get("lines", []):
                    spans = line.get("spans", [])
                    if not spans:
                        continue
                    paragraph = doc.add_paragraph()
                    text_found = True
                    for span in spans:
                        text = span.get("text", "")
                        if not text:
                            continue
                        run = paragraph.add_run(text)
                        size = float(span.get("size", 10.5))
                        run.font.size = Pt(min(max(size, 7.0), 28.0))
                        font_name = str(span.get("font", ""))
                        lower_font = font_name.lower()
                        run.bold = "bold" in lower_font or "black" in lower_font
                        run.italic = "italic" in lower_font or "oblique" in lower_font
                    paragraph.paragraph_format.space_after = Pt(1.5)
            elif block.get("type") == 1 and block.get("image"):
                try:
                    image_stream = io.BytesIO(block["image"])
                    width_pt = max(72, min(page.rect.width - 72, block["bbox"][2] - block["bbox"][0]))
                    doc.add_picture(image_stream, width=Inches(width_pt / 72.0))
                except Exception:
                    pass

        if not text_found:
            # Scanned/image-only page fallback: preserve the visible page.
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1.35, 1.35), alpha=False)
            image_stream = io.BytesIO(pix.tobytes("png"))
            doc.add_picture(image_stream, width=Inches(6.5))

        if page_index < len(pdf) - 1:
            doc.add_page_break()

    pdf.close()
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def libreoffice_convert(data: bytes, source_ext: str, target_ext: str) -> bytes:
    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice:
        raise HTTPException(status_code=503, detail="LibreOffice is not installed on this server.")

    target_filters = {
        "pdf": "pdf:writer_pdf_Export",
        "docx": 'docx:Office Open XML Text',
        "odt": "odt:writer8",
        "rtf": "rtf:Rich Text Format",
        "txt": "txt:Text",
    }
    convert_to = target_filters[target_ext]

    try:
        with tempfile.TemporaryDirectory(prefix="privconvert-", dir=str(RAM_TMP)) as tmp:
            root = Path(tmp)
            input_path = root / f"input.{source_ext}"
            output_dir = root / "out"
            profile_dir = root / "profile"
            output_dir.mkdir()
            profile_dir.mkdir()
            input_path.write_bytes(data)

            cmd = [
                soffice,
                "--headless",
                "--nologo",
                "--nodefault",
                "--nolockcheck",
                "--norestore",
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--convert-to",
                convert_to,
                "--outdir",
                str(output_dir),
                str(input_path),
            ]
            completed = subprocess.run(
                cmd,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=CONVERSION_TIMEOUT_SECONDS,
                check=False,
                env={**os.environ, "HOME": str(root), "TMPDIR": str(root)},
            )
            candidates = list(output_dir.glob(f"*.{target_ext}"))
            if completed.returncode != 0 or not candidates:
                raise HTTPException(status_code=422, detail="LibreOffice could not convert this document.")
            result = candidates[0].read_bytes()
            if not result:
                raise HTTPException(status_code=422, detail="Conversion produced an empty file.")
            return result
    except subprocess.TimeoutExpired as exc:
        raise HTTPException(status_code=408, detail="Conversion timed out. Try a smaller or simpler document.") from exc


def safe_download_name(original: str, target_ext: str) -> str:
    stem = Path(original).stem
    stem = re.sub(r"[^A-Za-z0-9._ -]", "_", stem).strip(" ._") or "converted"
    return f"{stem}.{target_ext}"


@app.get("/api/capabilities")
async def capabilities():
    return {
        "maxFileBytes": MAX_FILE_BYTES,
        "inputs": sorted(ALLOWED_INPUTS),
        "outputs": {
            "pdf": sorted(PDF_OUTPUTS),
            "docx": sorted(MODERN_OUTPUTS - {"docx"}),
            "doc": sorted(MODERN_OUTPUTS),
            "odt": sorted(MODERN_OUTPUTS - {"odt"}),
            "rtf": sorted(MODERN_OUTPUTS - {"rtf"}),
            "txt": sorted(MODERN_OUTPUTS - {"txt"}),
        },
        "privacy": {
            "persistentStorage": False,
            "database": False,
            "analytics": False,
            "strictRamTempInDocker": True,
        },
    }


@app.get("/api/health")
async def health():
    return {"status": "ok", "libreoffice": bool(shutil.which("libreoffice") or shutil.which("soffice"))}


@app.post("/api/convert")
async def convert(request: Request, to: str):
    target = to.lower().strip(".")
    raw_name = request.headers.get("x-filename", "")
    if not raw_name:
        raise HTTPException(status_code=400, detail="Missing X-Filename header.")
    filename = clean_filename(raw_name)
    source = Path(filename).suffix.lower().lstrip(".")

    if source not in ALLOWED_INPUTS:
        raise HTTPException(status_code=415, detail="Unsupported input format.")
    if not conversion_allowed(source, target):
        raise HTTPException(status_code=400, detail=f"Conversion from {source.upper()} to {target.upper()} is not supported.")

    length_header = request.headers.get("content-length")
    if length_header:
        try:
            if int(length_header) > MAX_FILE_BYTES:
                raise HTTPException(status_code=413, detail=f"File exceeds the {MAX_FILE_BYTES // (1024 * 1024)} MB limit.")
        except ValueError:
            raise HTTPException(status_code=400, detail="Invalid Content-Length header.")

    data = await request.body()
    if len(data) > MAX_FILE_BYTES:
        raise HTTPException(status_code=413, detail=f"File exceeds the {MAX_FILE_BYTES // (1024 * 1024)} MB limit.")
    validate_signature(source, data)

    async with conversion_slots:
        if source == "pdf" and target == "txt":
            result = await asyncio.to_thread(pdf_to_txt, data)
        elif source == "pdf" and target == "docx":
            result = await asyncio.to_thread(pdf_to_docx, data)
        else:
            result = await asyncio.to_thread(libreoffice_convert, data, source, target)

    download_name = safe_download_name(filename, target)
    response = Response(content=result, media_type=MIME_BY_EXT[target])
    response.headers["Content-Disposition"] = f'attachment; filename="{download_name}"'
    response.headers["X-Converted-Filename"] = urllib.parse.quote(download_name)
    response.headers["X-Privacy"] = "not-persisted"
    return response


app.mount("/", StaticFiles(directory=STATIC_DIR, html=True), name="static")
