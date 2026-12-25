"""FastAPI web server for the all-in-one File Converter Studio."""

from __future__ import annotations

import os
import re
import secrets
import shutil
import tempfile
import threading
import time
import unicodedata
import zipfile
from pathlib import Path
from typing import List, Union
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from starlette.background import BackgroundTask

from converters import (
    ConversionError,
    excel_to_pdf,
    get_libreoffice_version,
    inspect_pdf,
    jpg_to_png,
    merge_pdfs,
    pdf_to_excel,
    pdf_to_word,
    png_to_jpg,
    word_to_pdf,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
DOWNLOAD_DIR = Path(os.environ.get("FORMATFLOW_DOWNLOAD_DIR", str(BASE_DIR / "downloads"))).resolve()
DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
BUNDLE_FOLDER_NAME = "formatflow_converted"

MAX_FILE_SIZE_BYTES = 50 * 1024 * 1024  # 50 MB per uploaded file
DOWNLOAD_TTL_SECONDS = 30 * 60  # Keep converted files downloadable for 30 minutes
MAX_STORED_DOWNLOADS = 100

_registry_lock = threading.Lock()
_download_registry: dict[str, dict] = {}

app = FastAPI(title="FormatFlow — File Converter Studio", version="1.2.0")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


class BundleRequest(BaseModel):
    tokens: List[str] = []


def _safe_filename(name: str, fallback: str = "file") -> str:
    """Strip directory components and unsafe characters from filenames."""
    base = Path(name or fallback).name
    cleaned = re.sub(r"[^\w.\- ()]", "_", base).strip()
    return cleaned or fallback


def _ascii_filename(name: str, fallback: str = "converted") -> str:
    """Build an ASCII-only filename fallback safe for HTTP header latin-1 encoding."""
    normalized = unicodedata.normalize("NFKD", name or fallback).encode("ascii", "ignore").decode("ascii")
    cleaned = re.sub(r'[^A-Za-z0-9._\- ()]', "_", normalized).strip()
    if not cleaned or cleaned in (".", ".."):
        suffix = Path(name or "").suffix
        ascii_suffix = re.sub(r"[^A-Za-z0-9.]", "", suffix)
        return f"{fallback}{ascii_suffix}"
    return cleaned


def _content_disposition(safe_name: str, inline: bool = False) -> str:
    disposition = "inline" if inline else "attachment"
    ascii_name = _ascii_filename(safe_name)
    encoded = quote(safe_name, safe="")
    return f'{disposition}; filename="{ascii_name}"; filename*=UTF-8\'\'{encoded}'


def _unique_path(directory: Path, filename: str) -> Path:
    """Return a non-colliding path inside directory using _2, _3 suffixes."""
    candidate = directory / filename
    if not candidate.exists():
        return candidate
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 2
    while (directory / f"{stem}_{counter}{suffix}").exists():
        counter += 1
    return directory / f"{stem}_{counter}{suffix}"


def _unique_arcname(filename: str, used: set[str]) -> str:
    """Ensure unique member names inside a ZIP folder."""
    if filename not in used:
        used.add(filename)
        return filename
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 2
    while f"{stem}_{counter}{suffix}" in used:
        counter += 1
    unique = f"{stem}_{counter}{suffix}"
    used.add(unique)
    return unique


def _validate_extension(filename: str, allowed: tuple[str, ...]) -> str:
    ext = Path(filename or "").suffix.lower()
    if ext not in allowed:
        allowed_str = ", ".join(allowed)
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext or 'unknown'}'. Expected: {allowed_str}.",
        )
    return ext


async def _save_upload(upload: UploadFile, target_path: Path) -> int:
    """Stream an UploadFile to disk while enforcing the size limit."""
    total = 0
    with open(target_path, "wb") as dst:
        while True:
            chunk = await upload.read(1024 * 1024)
            if not chunk:
                break
            total += len(chunk)
            if total > MAX_FILE_SIZE_BYTES:
                raise HTTPException(
                    status_code=413,
                    detail=f"'{upload.filename}' exceeds the 50 MB file size limit.",
                )
            dst.write(chunk)
    if total == 0:
        raise HTTPException(status_code=400, detail=f"'{upload.filename}' is empty.")
    return total


def _cleanup_dir(path: Path) -> None:
    shutil.rmtree(path, ignore_errors=True)


def _remove_entry_files(meta: dict) -> None:
    try:
        Path(meta["file_path"]).unlink(missing_ok=True)
    except OSError:
        pass
    if meta.get("temp_dir"):
        _cleanup_dir(meta["temp_dir"])


def _prune_downloads_unlocked(now: float) -> None:
    """Remove expired or overflow entries from the download registry (caller holds lock)."""
    expired = [
        tok
        for tok, meta in _download_registry.items()
        if (now - meta["created_at"]) > DOWNLOAD_TTL_SECONDS or not Path(meta["file_path"]).exists()
    ]
    for tok in expired:
        meta = _download_registry.pop(tok, None)
        if meta:
            _remove_entry_files(meta)

    if len(_download_registry) > MAX_STORED_DOWNLOADS:
        oldest = sorted(_download_registry.items(), key=lambda kv: kv[1]["created_at"])
        to_remove = len(_download_registry) - MAX_STORED_DOWNLOADS
        for tok, meta in oldest[:to_remove]:
            _download_registry.pop(tok, None)
            _remove_entry_files(meta)


def _store_download(file_path: Path, safe_name: str, media_type: str, temp_dir: Path, is_bundle: bool = False) -> str:
    """Move a converted file into DOWNLOAD_DIR, clean up working temp_dir, and return its token."""
    token = secrets.token_urlsafe(18)
    now = time.time()
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    with _registry_lock:
        _prune_downloads_unlocked(now)
        dest_path = _unique_path(DOWNLOAD_DIR, safe_name)
        shutil.move(str(file_path), str(dest_path))
        size = dest_path.stat().st_size
        _download_registry[token] = {
            "temp_dir": None,
            "file_path": dest_path,
            "filename": safe_name,
            "media_type": media_type,
            "size": size,
            "created_at": now,
            "is_bundle": is_bundle,
        }
    _cleanup_dir(temp_dir)
    return token


def _build_bundle_zip(entries: List[dict], target_zip: Path) -> int:
    """Create a ZIP containing all provided files inside one root folder."""
    used_names: set[str] = set()
    added = 0
    with zipfile.ZipFile(target_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for meta in entries:
            file_path = Path(meta["file_path"])
            if not file_path.exists():
                continue
            member_name = _unique_arcname(meta["filename"], used_names)
            zf.write(file_path, arcname=f"{BUNDLE_FOLDER_NAME}/{member_name}")
            added += 1
    return added


def _build_download_response(
    request: Request,
    file_path: Path,
    download_name: str,
    media_type: str,
    summary: str,
    elapsed_ms: int,
    temp_dir: Path,
) -> Union[FileResponse, JSONResponse]:
    safe_name = _safe_filename(download_name, "converted")
    size = file_path.stat().st_size
    wants_link = (
        request.headers.get("X-Response-Mode", "").lower() == "link"
        or request.query_params.get("response", "").lower() == "link"
    )

    if wants_link:
        token = _store_download(file_path, safe_name, media_type, temp_dir)
        encoded_name = quote(safe_name, safe="")
        ext = safe_name.rsplit(".", 1)[-1].upper() if "." in safe_name else ""
        return JSONResponse(
            {
                "token": token,
                "download_url": f"api/download/{token}/{encoded_name}",
                "preview_url": f"api/download/{token}/{encoded_name}?inline=1",
                "filename": safe_name,
                "summary": summary,
                "size": size,
                "elapsed_ms": elapsed_ms,
                "format": ext,
                "media_type": media_type,
                "can_preview": media_type in ("application/pdf", "image/png", "image/jpeg"),
                "expires_in_seconds": DOWNLOAD_TTL_SECONDS,
            }
        )

    ascii_header_name = _ascii_filename(safe_name)
    headers = {
        "Content-Disposition": _content_disposition(safe_name, inline=False),
        "X-Output-Filename": ascii_header_name,
        "X-Conversion-Summary": summary,
        "X-Output-Size": str(size),
        "X-Elapsed-Ms": str(elapsed_ms),
        "X-Content-Type-Options": "nosniff",
        "Access-Control-Expose-Headers": "X-Output-Filename, X-Conversion-Summary, X-Output-Size, X-Elapsed-Ms",
    }
    return FileResponse(
        path=str(file_path),
        media_type=media_type,
        headers=headers,
        background=BackgroundTask(_cleanup_dir, temp_dir),
    )


@app.post("/api/download-bundle")
async def create_download_bundle(payload: BundleRequest) -> JSONResponse:
    """Bundle selected converted files into one folder inside a downloadable ZIP."""
    now = time.time()
    with _registry_lock:
        _prune_downloads_unlocked(now)
        if payload.tokens:
            entries = [
                _download_registry[tok]
                for tok in payload.tokens
                if tok in _download_registry and not _download_registry[tok].get("is_bundle")
            ]
        else:
            entries = [m for m in _download_registry.values() if not m.get("is_bundle")]

    if not entries:
        raise HTTPException(
            status_code=404,
            detail="No active converted files found to bundle. Please convert a file first.",
        )

    temp_dir = Path(tempfile.mkdtemp(prefix="conv_bundle_"))
    zip_name = f"{BUNDLE_FOLDER_NAME}.zip"
    zip_path = temp_dir / zip_name
    count = _build_bundle_zip(entries, zip_path)
    if count == 0:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=404, detail="Converted files are no longer available.")

    token = _store_download(zip_path, zip_name, "application/zip", temp_dir, is_bundle=True)
    with _registry_lock:
        size = _download_registry[token]["size"]
    encoded_name = quote(zip_name, safe="")
    return JSONResponse(
        {
            "token": token,
            "download_url": f"api/download/{token}/{encoded_name}",
            "filename": zip_name,
            "folder": BUNDLE_FOLDER_NAME,
            "count": count,
            "size": size,
        }
    )


@app.api_route("/api/download-all", methods=["GET", "HEAD"])
async def download_all_files():
    """Download every active converted file inside a single folder ZIP archive."""
    now = time.time()
    with _registry_lock:
        _prune_downloads_unlocked(now)
        entries = [m for m in _download_registry.values() if not m.get("is_bundle")]

    if not entries:
        raise HTTPException(
            status_code=404,
            detail="No converted files are currently available. Please convert a file first.",
        )

    temp_dir = Path(tempfile.mkdtemp(prefix="conv_bundle_all_"))
    zip_name = f"{BUNDLE_FOLDER_NAME}.zip"
    zip_path = temp_dir / zip_name
    count = _build_bundle_zip(entries, zip_path)
    if count == 0:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=404, detail="Converted files are no longer available.")

    headers = {
        "Content-Disposition": _content_disposition(zip_name, inline=False),
        "Cache-Control": "no-store",
        "X-Content-Type-Options": "nosniff",
    }
    return FileResponse(
        path=str(zip_path),
        media_type="application/zip",
        headers=headers,
        background=BackgroundTask(_cleanup_dir, temp_dir),
    )


@app.api_route("/api/download/{token}", methods=["GET", "HEAD"])
@app.api_route("/api/download/{token}/{filename}", methods=["GET", "HEAD"])
async def download_converted_file(token: str, filename: str = "", inline: int = 0):
    """Serve a previously converted file via a real HTTP download URL."""
    now = time.time()
    with _registry_lock:
        _prune_downloads_unlocked(now)
        meta = _download_registry.get(token)

    if not meta:
        raise HTTPException(
            status_code=404,
            detail="This download link has expired or was cleared. Please convert the file again.",
        )

    file_path: Path = meta["file_path"]
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="Converted file is no longer available.")

    safe_name = meta["filename"]
    media_type = meta["media_type"]
    headers = {
        "Content-Disposition": _content_disposition(safe_name, inline=bool(inline)),
        "Cache-Control": "no-store",
        "X-Content-Type-Options": "nosniff",
    }
    return FileResponse(
        path=str(file_path),
        media_type=media_type,
        headers=headers,
    )


@app.delete("/api/download/{token}")
async def delete_converted_file(token: str) -> dict:
    """Manually purge a stored converted file."""
    with _registry_lock:
        meta = _download_registry.pop(token, None)
    if meta:
        _remove_entry_files(meta)
    return {"deleted": bool(meta)}


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    index_path = STATIC_DIR / "index.html"
    return HTMLResponse(index_path.read_text(encoding="utf-8"))


@app.get("/favicon.ico", include_in_schema=False)
async def favicon() -> Response:
    return Response(status_code=204)


@app.get("/api/health")
async def health() -> dict:
    lo_version = get_libreoffice_version()
    return {
        "status": "ok",
        "libreoffice_available": lo_version is not None,
        "libreoffice_version": lo_version,
        "tools": [
            "pdf-to-word",
            "word-to-pdf",
            "pdf-to-excel",
            "excel-to-pdf",
            "jpg-to-png",
            "png-to-jpg",
            "merge-pdf",
        ],
    }


@app.post("/api/inspect-pdf")
async def inspect_pdf_endpoint(file: UploadFile = File(...)) -> dict:
    _validate_extension(file.filename or "", (".pdf",))
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_inspect_"))
    try:
        src = temp_dir / "input.pdf"
        size = await _save_upload(file, src)
        info = inspect_pdf(src)
        return {
            "filename": _safe_filename(file.filename or "document.pdf"),
            "size": size,
            "pages": info["pages"],
        }
    except ConversionError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        _cleanup_dir(temp_dir)


@app.post("/api/convert/pdf-to-word")
async def convert_pdf_to_word(
    request: Request,
    file: UploadFile = File(...),
    page_range: str = Form(default=""),
):
    _validate_extension(file.filename or "", (".pdf",))
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_pdf2word_"))
    started = time.perf_counter()
    try:
        src = temp_dir / "input.pdf"
        await _save_upload(file, src)
        stem = Path(_safe_filename(file.filename or "document.pdf")).stem
        dst = temp_dir / f"{stem}.docx"
        out_path, summary = pdf_to_word(src, dst, page_range=page_range)
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request,
            out_path,
            f"{stem}.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            summary,
            elapsed_ms,
            temp_dir,
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/word-to-pdf")
async def convert_word_to_pdf(request: Request, file: UploadFile = File(...)):
    ext = _validate_extension(file.filename or "", (".doc", ".docx", ".odt", ".rtf"))
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_word2pdf_"))
    started = time.perf_counter()
    try:
        src = temp_dir / f"input{ext}"
        await _save_upload(file, src)
        stem = Path(_safe_filename(file.filename or "document.docx")).stem
        out_path, summary = word_to_pdf(src, temp_dir / "out")
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request,
            out_path,
            f"{stem}.pdf",
            "application/pdf",
            summary,
            elapsed_ms,
            temp_dir,
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/pdf-to-excel")
async def convert_pdf_to_excel(
    request: Request,
    file: UploadFile = File(...),
    mode: str = Form(default="auto"),
):
    _validate_extension(file.filename or "", (".pdf",))
    if mode not in ("auto", "tables", "lines"):
        mode = "auto"
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_pdf2xlsx_"))
    started = time.perf_counter()
    try:
        src = temp_dir / "input.pdf"
        await _save_upload(file, src)
        stem = Path(_safe_filename(file.filename or "document.pdf")).stem
        dst = temp_dir / f"{stem}.xlsx"
        out_path, summary = pdf_to_excel(src, dst, mode=mode)
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request,
            out_path,
            f"{stem}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            summary,
            elapsed_ms,
            temp_dir,
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/excel-to-pdf")
async def convert_excel_to_pdf(
    request: Request,
    file: UploadFile = File(...),
    fit_to_width: bool = Form(default=True),
    orientation: str = Form(default="auto"),
):
    ext = _validate_extension(file.filename or "", (".xlsx", ".xls", ".csv", ".ods"))
    if orientation not in ("auto", "portrait", "landscape"):
        orientation = "auto"
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_xlsx2pdf_"))
    started = time.perf_counter()
    try:
        src = temp_dir / f"input{ext}"
        await _save_upload(file, src)
        stem = Path(_safe_filename(file.filename or "spreadsheet.xlsx")).stem
        out_path, summary = excel_to_pdf(
            src,
            temp_dir / "out",
            fit_to_width=fit_to_width,
            orientation=orientation,
        )
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request,
            out_path,
            f"{stem}.pdf",
            "application/pdf",
            summary,
            elapsed_ms,
            temp_dir,
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/jpg-to-png")
async def convert_jpg_to_png(
    request: Request,
    files: List[UploadFile] = File(...),
    optimize: bool = Form(default=True),
):
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_jpg2png_"))
    started = time.perf_counter()
    try:
        paths: List[Path] = []
        names: List[str] = []
        for idx, upload in enumerate(files):
            ext = _validate_extension(upload.filename or "", (".jpg", ".jpeg", ".jfif"))
            src = temp_dir / f"img_{idx}{ext}"
            await _save_upload(upload, src)
            paths.append(src)
            names.append(_safe_filename(upload.filename or f"image_{idx}.jpg"))

        out_path, download_name, media_type, summary = jpg_to_png(
            paths, names, temp_dir / "out", optimize=optimize
        )
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request, out_path, download_name, media_type, summary, elapsed_ms, temp_dir
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/png-to-jpg")
async def convert_png_to_jpg(
    request: Request,
    files: List[UploadFile] = File(...),
    quality: int = Form(default=90),
    background: str = Form(default="#FFFFFF"),
):
    temp_dir = Path(tempfile.mkdtemp(prefix="conv_png2jpg_"))
    started = time.perf_counter()
    try:
        paths: List[Path] = []
        names: List[str] = []
        for idx, upload in enumerate(files):
            ext = _validate_extension(upload.filename or "", (".png",))
            src = temp_dir / f"img_{idx}{ext}"
            await _save_upload(upload, src)
            paths.append(src)
            names.append(_safe_filename(upload.filename or f"image_{idx}.png"))

        out_path, download_name, media_type, summary = png_to_jpg(
            paths, names, temp_dir / "out", quality=quality, background=background
        )
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request, out_path, download_name, media_type, summary, elapsed_ms, temp_dir
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc


@app.post("/api/convert/merge-pdf")
async def convert_merge_pdf(
    request: Request,
    files: List[UploadFile] = File(...),
    output_name: str = Form(default="merged.pdf"),
):
    if len(files) < 2:
        raise HTTPException(status_code=400, detail="Please upload at least 2 PDF files to merge.")

    temp_dir = Path(tempfile.mkdtemp(prefix="conv_mergepdf_"))
    started = time.perf_counter()
    try:
        paths: List[Path] = []
        names: List[str] = []
        for idx, upload in enumerate(files):
            _validate_extension(upload.filename or "", (".pdf",))
            src = temp_dir / f"doc_{idx}.pdf"
            await _save_upload(upload, src)
            paths.append(src)
            names.append(_safe_filename(upload.filename or f"document_{idx}.pdf"))

        clean_name = _safe_filename(output_name.strip() or "merged.pdf", "merged.pdf")
        if not clean_name.lower().endswith(".pdf"):
            clean_name = f"{clean_name}.pdf"

        dst = temp_dir / clean_name
        out_path, summary = merge_pdfs(paths, names, dst)
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        return _build_download_response(
            request, out_path, clean_name, "application/pdf", summary, elapsed_ms, temp_dir
        )
    except HTTPException:
        _cleanup_dir(temp_dir)
        raise
    except ConversionError as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        _cleanup_dir(temp_dir)
        raise HTTPException(status_code=500, detail=f"Unexpected error: {exc}") from exc
