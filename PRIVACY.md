# PrivConvert privacy design

PrivConvert is designed around **data minimization** rather than an upload-and-cleanup model.

## What the application does not include

- No database.
- No user accounts.
- No upload-history feature.
- No analytics SDK, advertising pixel, or external JavaScript.
- No permanent upload directory.
- Uvicorn access logging is disabled in the supplied Docker image.

## File handling

The browser sends the selected file directly as the request body. The application validates its declared extension against basic content signatures and enforces a maximum request size.

PDF-to-DOCX and PDF-to-TXT processing is performed from in-memory bytes.

LibreOffice requires filesystem paths for office-document conversion. The Docker deployment mounts `/dev/shm` as `tmpfs` and points `TMPDIR` there. A unique temporary directory is created per conversion, read back into memory, and destroyed before the HTTP response is returned.

**Important:** running `uvicorn` directly outside the supplied Docker configuration still cleans temporary files after each conversion, but the operating system's temporary directory may be disk-backed. Use the Docker/Compose configuration when RAM-only temporary processing is a strict requirement.

## Operational privacy

For a public deployment, terminate TLS at a trusted reverse proxy and configure that proxy/CDN so it does not log request bodies or headers containing filenames. Do not add request-body logging, APM payload capture, or upload tracing unless you intentionally change the privacy promise displayed in the UI.
