"""FastAPI server for OfficeDoc — Internal Office PDF to Word Converter."""

from __future__ import annotations

import asyncio
import shutil
import time
import urllib.parse
import uuid
import zipfile
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from .config import (
    AUTO_CLEANUP_MINUTES,
    BASE_DIR,
    DEFAULT_AI_MODEL,
    MAX_FILE_SIZE_MB,
    PORT,
    STANDARD_THAI_FONTS,
    SUPPORTED_AI_MODELS,
    TEMP_JOBS_DIR,
    detect_tesseract_status,
    get_lan_ip,
    get_server_gemini_key,
)
from .converter.ai_converter import convert_with_ai
from .converter.offline_converter import convert_offline
from .converter.pdf_analyzer import analyze_pdf

# In-memory job metadata (files live in TEMP_JOBS_DIR/<job_id> and auto-expire)
JOBS: dict[str, dict] = {}
MAX_BYTES = MAX_FILE_SIZE_MB * 1024 * 1024


def _purge_job(job_id: str) -> bool:
    job_dir = TEMP_JOBS_DIR / job_id
    existed = job_id in JOBS or job_dir.exists()
    JOBS.pop(job_id, None)
    if job_dir.exists():
        shutil.rmtree(job_dir, ignore_errors=True)
    return existed


async def _cleanup_loop() -> None:
    """Periodically remove expired job folders for office document privacy."""
    ttl_seconds = AUTO_CLEANUP_MINUTES * 60
    while True:
        await asyncio.sleep(120)
        now = time.time()
        expired = [
            jid for jid, meta in list(JOBS.items()) if now - meta.get("created_at", now) > ttl_seconds
        ]
        for jid in expired:
            _purge_job(jid)
        # Also sweep orphaned directories on disk
        if TEMP_JOBS_DIR.exists():
            for child in TEMP_JOBS_DIR.iterdir():
                if child.is_dir() and child.name not in JOBS:
                    try:
                        age = now - child.stat().st_mtime
                        if age > ttl_seconds:
                            shutil.rmtree(child, ignore_errors=True)
                    except OSError:
                        pass


@asynccontextmanager
async def lifespan(_app: FastAPI):
    cleanup_task = asyncio.create_task(_cleanup_loop())
    try:
        yield
    finally:
        cleanup_task.cancel()


app = FastAPI(
    title="RE Tools",
    description="RE Tools — ศูนย์รวมเครื่องมือเอกสารสำหรับสำนักงาน (PDF → Word และเครื่องมืออื่นๆ)",
    version="2.0.0",
    lifespan=lifespan,
)

STATIC_DIR = BASE_DIR / "static"
STATIC_DIR.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def _safe_stem(filename: str) -> str:
    name = Path(filename or "document.pdf").stem.strip()
    # Keep Thai/Unicode letters, numbers, spaces, hyphens, underscores
    cleaned = "".join(ch for ch in name if ch not in '/\\:*?"<>|\r\n')
    return cleaned or "document"


def _content_disposition_utf8(filename: str) -> str:
    ascii_fallback = "".join(ch if 32 <= ord(ch) < 127 and ch not in '"\\' else "_" for ch in filename)
    if not ascii_fallback.strip("_."):
        ascii_fallback = "converted.docx" if filename.endswith(".docx") else "converted_files.zip"
    encoded = urllib.parse.quote(filename, safe="")
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'


async def _save_upload_pdf(upload: UploadFile, dest: Path) -> int:
    if not (upload.filename or "").lower().endswith(".pdf"):
        raise HTTPException(
            status_code=400,
            detail=f"ไฟล์ '{upload.filename}' ไม่ใช่ไฟล์ PDF กรุณาอัปโหลดเฉพาะไฟล์ .pdf",
        )
    total = 0
    with dest.open("wb") as out:
        while True:
            chunk = await upload.read(1024 * 512)
            if not chunk:
                break
            total += len(chunk)
            if total > MAX_BYTES:
                dest.unlink(missing_ok=True)
                raise HTTPException(
                    status_code=413,
                    detail=f"ไฟล์ '{upload.filename}' มีขนาดเกิน {MAX_FILE_SIZE_MB} MB",
                )
            out.write(chunk)
    # Validate PDF magic header
    with dest.open("rb") as f:
        head = f.read(5)
    if head != b"%PDF-":
        dest.unlink(missing_ok=True)
        raise HTTPException(
            status_code=400,
            detail=f"ไฟล์ '{upload.filename}' ไม่ใช่โครงสร้าง PDF ที่ถูกต้อง",
        )
    return total


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        return HTMLResponse("<h1>OfficeDoc UI not found</h1>", status_code=404)
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/api/status")
async def get_status() -> dict:
    tess = detect_tesseract_status()
    lan_ip = get_lan_ip()
    return {
        "app_name": "RE Tools",
        "offline_ready": True,
        "tesseract": tess,
        "ai_server_key_configured": bool(get_server_gemini_key()),
        "ai_models": SUPPORTED_AI_MODELS,
        "default_ai_model": DEFAULT_AI_MODEL,
        "standard_fonts": STANDARD_THAI_FONTS,
        "lan_url": f"http://{lan_ip}:{PORT}",
        "auto_cleanup_minutes": AUTO_CLEANUP_MINUTES,
        "max_file_size_mb": MAX_FILE_SIZE_MB,
    }


@app.post("/api/analyze")
async def analyze_pdfs(files: list[UploadFile] = File(...)) -> dict:
    """Inspect uploaded PDFs for fonts, scanned pages, and Thai PUA/encoding health."""
    if not files:
        raise HTTPException(status_code=400, detail="กรุณาเลือกไฟล์ PDF อย่างน้อย 1 ไฟล์")

    tmp_dir = TEMP_JOBS_DIR / f"inspect_{uuid.uuid4().hex[:10]}"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    reports = []
    try:
        for idx, up in enumerate(files):
            pdf_path = tmp_dir / f"in_{idx}.pdf"
            await _save_upload_pdf(up, pdf_path)
            diag = await asyncio.to_thread(analyze_pdf, pdf_path, up.filename)
            reports.append(diag.to_dict())
            pdf_path.unlink(missing_ok=True)
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    return {"files": reports}


@app.post("/api/convert")
async def convert_pdfs(
    files: list[UploadFile] = File(...),
    mode: str = Form("smart_auto"),
    font_policy: str = Form("keep"),
    fix_thai: bool = Form(True),
    ai_model: str = Form(DEFAULT_AI_MODEL),
) -> dict:
    """
    Convert one or multiple PDF files to Word (.docx).
    API key is read strictly from server-side .env / environment variables (never exposed to browser).
    """
    if not files:
        raise HTTPException(status_code=400, detail="กรุณาเลือกไฟล์ PDF อย่างน้อย 1 ไฟล์")

    valid_modes = {"smart_auto", "offline_auto", "offline_layout", "offline_ocr", "ai_gemini", "ai_hybrid"}
    if mode not in valid_modes:
        raise HTTPException(status_code=400, detail=f"ไม่รองรับโหมด '{mode}'")

    effective_key = get_server_gemini_key()
    is_explicit_ai = mode in ("ai_gemini", "ai_hybrid")
    if is_explicit_ai and not effective_key:
        raise HTTPException(
            status_code=400,
            detail="ยังไม่ได้ตั้งค่า GEMINI_API_KEY ในไฟล์ .env ของเซิร์ฟเวอร์",
        )

    use_smart_ai = (mode == "smart_auto" and bool(effective_key))
    is_ai_mode = is_explicit_ai or use_smart_ai
    ai_mode_arg = "ai_hybrid" if mode == "smart_auto" else mode
    model_to_use = (ai_model or "").strip() or DEFAULT_AI_MODEL

    job_id = uuid.uuid4().hex[:14]
    job_dir = TEMP_JOBS_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    results_meta = []
    output_entries = []

    try:
        for idx, upload in enumerate(files):
            orig_name = upload.filename or f"document_{idx + 1}.pdf"
            stem = _safe_stem(orig_name)
            in_pdf = job_dir / f"src_{idx:02d}.pdf"
            out_docx = job_dir / f"out_{idx:02d}_{stem}.docx"
            download_name = f"{stem}.docx"

            await _save_upload_pdf(upload, in_pdf)

            try:
                diag = await asyncio.to_thread(analyze_pdf, in_pdf, orig_name)
                if is_ai_mode:
                    try:
                        conv = await asyncio.to_thread(
                            convert_with_ai,
                            in_pdf,
                            out_docx,
                            effective_key,
                            model_to_use,
                            ai_mode_arg,
                            font_policy,
                            fix_thai,
                            diag,
                        )
                    except Exception as ai_exc:
                        if mode == "smart_auto":
                            # Graceful automatic fallback to Offline Auto if free-tier API quota is temporarily full
                            print(f"[RE Tools] AI fallback to Offline Auto due to: {ai_exc}", flush=True)
                            conv = await asyncio.to_thread(
                                convert_offline,
                                in_pdf,
                                out_docx,
                                "offline_auto",
                                font_policy,
                                fix_thai,
                                diag,
                            )
                            conv.warnings.append(
                                "โควต้า AI API ชั่วคราวเต็ม ระบบจึงสลับมาแปลงแบบ Offline อัตโนมัติให้แทน"
                            )
                        else:
                            raise
                else:
                    offline_arg = "offline_auto" if mode == "smart_auto" else mode
                    conv = await asyncio.to_thread(
                        convert_offline,
                        in_pdf,
                        out_docx,
                        offline_arg,
                        font_policy,
                        fix_thai,
                        diag,
                    )
            finally:
                # Immediately delete source PDF after conversion for office document security
                in_pdf.unlink(missing_ok=True)

            conv_dict = conv.to_dict()
            conv_dict.pop("output_path", None)
            conv_dict["index"] = idx
            conv_dict["original_filename"] = orig_name
            conv_dict["output_filename"] = download_name
            conv_dict["output_size_bytes"] = out_docx.stat().st_size if out_docx.exists() else 0
            conv_dict["download_url"] = f"/api/download/{job_id}/{idx}"
            conv_dict["detected_fonts"] = diag.detected_fonts
            results_meta.append(conv_dict)

            output_entries.append({"path": out_docx, "filename": download_name})

        # Create a ZIP bundle if multiple files were converted
        zip_path: Path | None = None
        if len(output_entries) > 1:
            zip_path = job_dir / "OfficeDoc_Converted.zip"
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                seen_names: set[str] = set()
                for entry in output_entries:
                    arcname = entry["filename"]
                    counter = 2
                    while arcname in seen_names:
                        base = Path(entry["filename"]).stem
                        arcname = f"{base}_{counter}.docx"
                        counter += 1
                    seen_names.add(arcname)
                    zf.write(entry["path"], arcname=arcname)

        JOBS[job_id] = {
            "created_at": time.time(),
            "files": output_entries,
            "zip_path": zip_path,
        }

        return {
            "job_id": job_id,
            "expires_in_minutes": AUTO_CLEANUP_MINUTES,
            "is_batch": len(output_entries) > 1,
            "bundle_download_url": f"/api/download/{job_id}" if len(output_entries) > 1 else None,
            "results": results_meta,
        }
    except HTTPException:
        _purge_job(job_id)
        raise
    except Exception as exc:
        _purge_job(job_id)
        raise HTTPException(status_code=500, detail=f"เกิดข้อผิดพลาดระหว่างแปลงไฟล์: {exc}")


@app.get("/api/download/{job_id}")
async def download_bundle(job_id: str) -> FileResponse:
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="ไม่พบไฟล์ หรือไฟล์ถูกลบออกอัตโนมัติแล้ว")

    if job.get("zip_path") and Path(job["zip_path"]).exists():
        filename = "OfficeDoc_Word_Files.zip"
        return FileResponse(
            path=str(job["zip_path"]),
            media_type="application/zip",
            headers={"Content-Disposition": _content_disposition_utf8(filename)},
        )

    first = job["files"][0]
    if not Path(first["path"]).exists():
        raise HTTPException(status_code=404, detail="ไม่พบไฟล์ผลลัพธ์")
    return FileResponse(
        path=str(first["path"]),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": _content_disposition_utf8(first["filename"])},
    )


@app.get("/api/download/{job_id}/{file_index}")
async def download_single(job_id: str, file_index: int) -> FileResponse:
    job = JOBS.get(job_id)
    if not job or file_index < 0 or file_index >= len(job["files"]):
        raise HTTPException(status_code=404, detail="ไม่พบไฟล์ หรือไฟล์ถูกลบออกอัตโนมัติแล้ว")
    entry = job["files"][file_index]
    if not Path(entry["path"]).exists():
        raise HTTPException(status_code=404, detail="ไม่พบไฟล์ผลลัพธ์")
    return FileResponse(
        path=str(entry["path"]),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": _content_disposition_utf8(entry["filename"])},
    )


@app.delete("/api/jobs/{job_id}")
async def delete_job(job_id: str) -> dict:
    """Allow users to immediately erase converted files from the office server."""
    removed = _purge_job(job_id)
    return {"deleted": removed, "job_id": job_id}
