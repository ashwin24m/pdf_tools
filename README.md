# PDF Tools

A Python toolkit and FastAPI service for common PDF workflows. The current implementation supports PDF-to-Excel, PDF-to-Word, PDF-to-PowerPoint, compression, password protection/removal, and OCR for scanned documents.

> **Project status:** early-stage project. Review the deployment and security notes before exposing the API publicly.

## Features

| Tool | Output | Notes |
| --- | --- | --- |
| PDF to Excel | `.xlsx` | Extracts detected tables; falls back to page text when no tables are found |
| PDF to Word | `.docx` | Uses `pdf2docx`; complex layouts may need manual review |
| PDF to PowerPoint | `.pptx` | Renders each PDF page as a slide image |
| Compress PDF | `.pdf` | Uses PDF optimization; compression gains depend on source content |
| Protect PDF | `.pdf` | Encrypts with a user-provided password |
| Unlock PDF | `.pdf` | Requires the correct password and permission to remove encryption |
| OCR PDF | `.docx` | Uses Tesseract; English is the default OCR language |

## Requirements

- Python 3.10+
- Tesseract OCR installed separately for OCR support
- Python packages in `requirements.txt`

## Local setup

```bash
git clone https://github.com/ashwin24m/pdf_tools.git
cd pdf_tools
python -m venv .venv

# Windows
.venv\\Scripts\\activate

# macOS / Linux
source .venv/bin/activate

pip install -r requirements.txt
```

## Run the API

```bash
uvicorn api:app --reload
```

Interactive API documentation: `http://127.0.0.1:8000/docs`.

### Convert endpoint

`POST /convert` accepts multipart form data:

- `file`: PDF file (maximum 50 MB by default; configurable with `MAX_UPLOAD_MB`)
- `output`: `auto`, `excel`, `word`, `ppt`, `compress`, `protect`, `unprotect`, or `ocr`
- `password`: required for `protect` and `unprotect`

Example:

```bash
curl -X POST http://127.0.0.1:8000/convert \
  -F "file=@sample.pdf" \
  -F "output=excel" \
  --output converted.xlsx
```

### CLI

```bash
python convert.py sample.pdf --output=excel
python convert.py sample.pdf --output=protect --password='use-a-strong-password'
```

## Configuration

| Environment variable | Default | Purpose |
| --- | --- | --- |
| `ALLOWED_ORIGINS` | `http://localhost:3000,http://127.0.0.1:3000` | Comma-separated CORS allowlist |
| `MAX_UPLOAD_MB` | `50` | Maximum accepted PDF upload size |
| `TESSERACT_CMD` | System PATH | Optional path to the Tesseract executable |

## Security and deployment

- Do not expose an unrestricted file-conversion API publicly without rate limiting, abuse controls, and resource limits.
- Set `ALLOWED_ORIGINS` to the exact frontend origins that need access.
- Uploaded files are treated as untrusted input and processed in isolated per-request temporary directories.
- Consider worker/container isolation for public production workloads. Set CPU, memory, and request time limits at the hosting layer.
- OCR requires a system Tesseract installation; installing the Python package alone is insufficient.

## Roadmap

- [x] Per-request temporary storage and cleanup
- [x] Configurable CORS and upload limits
- [x] Portable Tesseract configuration
- [ ] Automated conversion tests and CI
- [ ] Merge, split, rotate, reorder, watermark and page extraction
- [ ] Accessible, mobile-first web frontend

## Contributing

Issues and pull requests are welcome. For substantial changes, open an issue first. Include reproducible steps and tests where practical.

## License

No license file is currently included. Until an explicit license is added, normal copyright restrictions apply. Add an open-source license before inviting reuse and contributions.
