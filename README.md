# PrivConvert

A polished self-hosted PDF and document converter built with FastAPI, PyMuPDF, python-docx, and LibreOffice Writer.

## Supported conversions

- PDF → DOCX
- PDF → TXT
- DOCX / DOC / ODT / RTF / TXT → PDF
- DOCX / DOC / ODT / RTF / TXT → other supported modern document formats (DOCX, ODT, RTF, TXT)

PDF → DOCX aims for an editable, readable result. Fixed-layout PDFs with complex columns, forms, embedded fonts, or unusual graphics can require manual cleanup. Scanned/image-only pages are inserted visually into the Word result; OCR is intentionally not included in this privacy-focused baseline.

## Privacy and security choices

- No database and no permanent upload directory.
- Browser sends raw file bytes instead of multipart form data.
- Docker uses RAM-backed `/dev/shm` for LibreOffice workspaces.
- Temporary workspaces are destroyed after each conversion.
- File extension allowlist plus content-signature checks.
- 25 MB default file-size limit.
- Conversion concurrency limit and 45-second timeout.
- Generated internal filenames for temporary processing.
- Strict same-origin Content Security Policy and browser security headers.
- `Cache-Control: no-store` on responses.
- No external fonts, scripts, analytics, ads, or tracking pixels.
- Docker container runs as a non-root user, drops Linux capabilities, uses a read-only root filesystem, and sets process/memory/CPU limits.

## Run with Docker Compose (recommended)

```bash
docker compose up --build
```

Open `http://localhost:8000`.

This is the recommended mode when the no-persistent-storage promise matters because the Compose configuration makes the conversion temp directory RAM-backed.

## Run directly for development

Install LibreOffice Writer first, then:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn main:app --reload --no-access-log
```

Direct local mode deletes temporary workspaces but your OS temp directory may be disk-backed. See `PRIVACY.md`.

## Production notes

Place the app behind an HTTPS reverse proxy (Caddy, nginx, a load balancer, etc.). Keep upload/body logging disabled at every layer. If a reverse proxy has its own request-size limit, configure it to match or be slightly above `MAX_FILE_BYTES`.

Useful environment variables:

- `MAX_FILE_BYTES` — default `26214400` (25 MiB)
- `CONVERSION_TIMEOUT_SECONDS` — default `45`
- `CONVERSION_CONCURRENCY` — default `2`

## Conversion engine notes

LibreOffice's command-line conversion is used for office document formats. PDF parsing and text extraction use PyMuPDF. Word output is created with python-docx.

Before commercial deployment, review the licenses of every dependency and your chosen LibreOffice/PyMuPDF distribution for your use case.
