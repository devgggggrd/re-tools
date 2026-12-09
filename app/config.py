"""Application settings and runtime capability detection."""

from __future__ import annotations

import os
import shutil
import socket
import subprocess
from pathlib import Path
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
load_dotenv(BASE_DIR / ".env")

TEMP_JOBS_DIR = BASE_DIR / ".tmp_jobs"
TEMP_JOBS_DIR.mkdir(parents=True, exist_ok=True)

HOST = os.getenv("HOST", "0.0.0.0")
PORT = int(os.getenv("PORT", "8090"))
AUTO_CLEANUP_MINUTES = int(os.getenv("AUTO_CLEANUP_MINUTES", "15"))
MAX_FILE_SIZE_MB = int(os.getenv("MAX_FILE_SIZE_MB", "50"))
DEFAULT_AI_MODEL = os.getenv("DEFAULT_AI_MODEL", "gemini-3.5-flash-lite")
AI_FALLBACK_MODELS = [
    m.strip()
    for m in os.getenv(
        "AI_FALLBACK_MODELS",
        "gemini-3.5-flash-lite,gemini-4-hydrogen,gemini-3.1-flash-lite",
    ).split(",")
    if m.strip()
]

SUPPORTED_AI_MODELS = [
    {
        "id": "gemini-4-hydrogen",
        "label": "Gemini 4 Hydrogen (แนะนำ — สมดุล & รวดเร็ว)",
        "description": "เหมาะกับเอกสารสำนักงานทั่วไป หนังสือราชการ และตาราง",
    },
    {
        "id": "gemini-4-neon",
        "label": "Gemini 4 Neon (ความละเอียดสูงสุด)",
        "description": "เหมาะกับตารางซับซ้อน เอกสารหลายคอลัมน์ หรือภาพสแกนไม่ชัด",
    },
    {
        "id": "gemini-3.5-flash-lite",
        "label": "Gemini 3.5 Flash-Lite (เร็วมาก & ประหยัดสุด)",
        "description": "เหมาะกับเอกสารจำนวนหลายหน้าและข้อความทั่วไป",
    },
]

STANDARD_THAI_FONTS = [
    {"id": "keep", "label": "คงฟอนต์เดิมจาก PDF (+ แก้ระบบฟอนต์ไทย Word)"},
    {"id": "TH Sarabun New", "label": "TH Sarabun New (มาตรฐานราชการไทย)"},
    {"id": "TH SarabunPSK", "label": "TH SarabunPSK"},
    {"id": "Sarabun", "label": "Sarabun (Google Fonts / ข้ามแพลตฟอร์ม)"},
    {"id": "Angsana New", "label": "Angsana New"},
    {"id": "Cordia New", "label": "Cordia New"},
    {"id": "Browallia New", "label": "Browallia New"},
]


def get_server_gemini_key() -> str:
    """Return configured GEMINI_API_KEY strictly from server .env / environment variables."""
    load_dotenv(BASE_DIR / ".env", override=True)
    return (os.getenv("GEMINI_API_KEY") or "").strip()


def get_lan_ip() -> str:
    """Best-effort LAN IP detection so coworkers can open the web app on the office network."""
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("8.8.8.8", 80))
            return s.getsockname()[0]
    except OSError:
        try:
            return socket.gethostbyname(socket.gethostname())
        except OSError:
            return "127.0.0.1"


def detect_tesseract_status() -> dict:
    """Check if Tesseract CLI and Thai language data (tha) are available."""
    tess_path = shutil.which("tesseract")
    if not tess_path:
        for candidate in ("/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract", "/usr/bin/tesseract"):
            if Path(candidate).exists():
                tess_path = candidate
                break

    if not tess_path:
        return {"installed": False, "thai_ready": False, "path": None, "langs": []}

    langs: list[str] = []
    try:
        proc = subprocess.run(
            [tess_path, "--list-langs"],
            capture_output=True,
            text=True,
            timeout=5,
            check=False,
        )
        lines = (proc.stdout + "\n" + proc.stderr).splitlines()
        langs = [line.strip() for line in lines[1:] if line.strip() and not line.startswith("List of")]
    except Exception:
        langs = []

    return {
        "installed": True,
        "thai_ready": "tha" in langs,
        "path": tess_path,
        "langs": langs,
    }
