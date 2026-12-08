import os
import shutil
import tempfile
from pathlib import Path
from typing import Callable

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from starlette.background import BackgroundTask
from starlette.concurrency import run_in_threadpool

from convert import (
    compress_pdf,
    detect_mode,
    ocr_pdf,
    pdf_to_excel,
    pdf_to_ppt,
    pdf_to_word,
    protect_pdf,
    unprotect_pdf,
)

app = FastAPI(
    title="PDF Tools API",
    description="PDF conversion, optimization, security and OCR utilities.",
    version="1.0.0",
)

allowed_origins = [
    origin.strip()
    for origin in os.getenv(
        "ALLOWED_ORIGINS",
        "http://localhost:3000,http://127.0.0.1:3000",
    ).split(",")
    if origin.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=True,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "Authorization"],
)

MAX_UPLOAD_MB = max(1, int(os.getenv("MAX_UPLOAD_MB", "50")))
CHUNK_SIZE = 1024 * 1024

CONVERTERS: dict[str, tuple[str, Callable]] = {
    "excel": ("converted.xlsx", pdf_to_excel),
    "word": ("converted.docx", pdf_to_word),
    "ppt": ("converted.pptx", pdf_to_ppt),
    "compress": ("compressed.pdf", compress_pdf),
    "protect": ("protected.pdf", protect_pdf),
    "unprotect": ("unprotected.pdf", unprotect_pdf),
    "ocr": ("ocr_output.docx", ocr_pdf),
}


@app.get("/health")
async def health():
    return {"status": "ok", "service": "pdf-tools-api"}


@app.post("/convert")
async def convert_pdf(
    file: UploadFile = File(...),
    output: str = Form("auto"),
    password: str | None = Form(None),
):
    """Convert an uploaded PDF and return the generated file."""
    requested_output = output.strip().lower()
    if requested_output != "auto" and requested_output not in CONVERTERS:
        raise HTTPException(status_code=400, detail="Unsupported output type.")

    if requested_output in {"protect", "unprotect"} and not password:
        raise HTTPException(
            status_code=400,
            detail="A password is required for this operation.",
        )

    work_dir = tempfile.mkdtemp(prefix="pdf-tools-")
    input_path = Path(work_dir) / "input.pdf"

    try:
        total_bytes = 0
        with input_path.open("wb") as destination:
            while chunk := await file.read(CHUNK_SIZE):
                total_bytes += len(chunk)
                if total_bytes > MAX_UPLOAD_MB * 1024 * 1024:
                    raise HTTPException(
                        status_code=413,
                        detail=f"File exceeds the {MAX_UPLOAD_MB} MB upload limit.",
                    )
                destination.write(chunk)

        if total_bytes == 0:
            raise HTTPException(status_code=400, detail="The uploaded file is empty.")

        with input_path.open("rb") as source:
            if source.read(5) != b"%PDF-":
                raise HTTPException(
                    status_code=415,
                    detail="The uploaded file does not appear to be a valid PDF.",
                )

        selected_output = requested_output
        if selected_output == "auto":
            selected_output = await run_in_threadpool(detect_mode, str(input_path))

        output_name, converter = CONVERTERS[selected_output]
        output_path = Path(work_dir) / output_name

        if selected_output in {"protect", "unprotect"}:
            await run_in_threadpool(
                converter, str(input_path), str(output_path), password
            )
        else:
            await run_in_threadpool(converter, str(input_path), str(output_path))

        if not output_path.is_file():
            raise RuntimeError("The conversion did not produce an output file.")

        return FileResponse(
            path=output_path,
            filename=output_name,
            background=BackgroundTask(shutil.rmtree, work_dir, ignore_errors=True),
        )

    except HTTPException:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise
    except ValueError as exc:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise HTTPException(
            status_code=500,
            detail="PDF processing failed. Check that the file is valid and supported.",
        ) from exc
    finally:
        await file.close()
