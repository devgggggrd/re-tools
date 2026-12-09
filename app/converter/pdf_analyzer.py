"""PDF diagnostics using PyMuPDF to detect fonts, scanned pages, and Thai encoding issues."""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from pathlib import Path
import pymupdf

from .pdf_cmap_repair import detect_ascii_thai_corruption_in_text
from .thai_normalizer import assess_text_quality, normalize_pdf_font_name


@dataclass
class PageDiagnostic:
    page_number: int
    width_pt: float
    height_pt: float
    total_chars: int
    thai_chars: int
    pua_chars: int
    cmap_corrupt_words: int
    image_count: int
    status: str  # clean | needs_thai_fix | scanned | garbled
    needs_ocr: bool


@dataclass
class PdfDiagnosticReport:
    filename: str
    page_count: int
    file_size_bytes: int
    detected_fonts: list[str] = field(default_factory=list)
    raw_fonts: list[str] = field(default_factory=list)
    clean_pages: int = 0
    thai_fix_pages: int = 0
    cmap_corrupt_pages: int = 0
    scanned_pages: int = 0
    garbled_pages: int = 0
    has_thai_text: bool = False
    sample_corrupt_words: list[str] = field(default_factory=list)
    recommended_mode: str = "offline_auto"
    recommended_reason: str = ""
    pages: list[PageDiagnostic] = field(default_factory=list)

    def to_dict(self) -> dict:
        data = asdict(self)
        return data


def analyze_pdf(pdf_path: Path, filename: str | None = None) -> PdfDiagnosticReport:
    """Analyze a PDF file and produce per-page diagnostics and mode recommendations."""
    doc = pymupdf.open(str(pdf_path))
    try:
        raw_fonts_set: set[str] = set()
        clean_fonts_set: set[str] = set()
        pages_diag: list[PageDiagnostic] = []

        clean_pages = 0
        thai_fix_pages = 0
        cmap_corrupt_pages = 0
        scanned_pages = 0
        garbled_pages = 0
        total_thai_chars = 0
        sample_corrupt_words: list[str] = []

        for idx, page in enumerate(doc):
            text = page.get_text("text") or ""
            quality = assess_text_quality(text)
            corrupt_words = detect_ascii_thai_corruption_in_text(text) if quality["thai_chars"] > 0 else []
            images = page.get_images(full=False)

            for font_tuple in page.get_fonts(full=False):
                # tuple: (xref, ext, type, basefont, name, encoding)
                raw_name = font_tuple[3] if len(font_tuple) > 3 else ""
                if raw_name:
                    raw_fonts_set.add(raw_name)
                    mapped = normalize_pdf_font_name(raw_name)
                    if mapped:
                        clean_fonts_set.add(mapped)

            # Determine if page is effectively scanned (little/no text + image present)
            status = quality["status"]
            if quality["total_chars"] < 15 and len(images) > 0:
                status = "scanned"
            elif status == "clean" and len(corrupt_words) >= 2:
                status = "needs_thai_fix"

            if len(corrupt_words) >= 1:
                cmap_corrupt_pages += 1
                for cw in corrupt_words:
                    if cw not in sample_corrupt_words and len(sample_corrupt_words) < 5:
                        sample_corrupt_words.append(cw)

            needs_ocr = status in ("scanned", "garbled")
            if status == "clean":
                clean_pages += 1
            elif status == "needs_thai_fix":
                thai_fix_pages += 1
            elif status == "scanned":
                scanned_pages += 1
            elif status == "garbled":
                garbled_pages += 1

            total_thai_chars += quality["thai_chars"] + quality["pua_chars"]

            rect = page.rect
            pages_diag.append(
                PageDiagnostic(
                    page_number=idx + 1,
                    width_pt=round(rect.width, 1),
                    height_pt=round(rect.height, 1),
                    total_chars=quality["total_chars"],
                    thai_chars=quality["thai_chars"],
                    pua_chars=quality["pua_chars"],
                    cmap_corrupt_words=len(corrupt_words),
                    image_count=len(images),
                    status=status,
                    needs_ocr=needs_ocr,
                )
            )

        page_count = len(doc)
        if garbled_pages > 0:
            recommended_mode = "ai_gemini"
            recommended_reason = (
                f"พบ {garbled_pages} หน้าที่รหัสฟอนต์ต้นฉบับเสียหาย (ต่างดาว/ToUnicode ไม่สมบูรณ์) "
                "แนะนำใช้โหมด Offline อัตโนมัติ (OCR) หรือ AI Gemini เพื่ออ่านข้อความใหม่ให้แม่นยำ"
            )
        elif cmap_corrupt_pages > 0:
            ex = ", ".join(sample_corrupt_words[:3])
            recommended_mode = "offline_auto"
            recommended_reason = (
                f"พบฟอนต์ไทยที่สระ/วรรณยุกต์เพี้ยนเป็นสัญลักษณ์ ASCII ใน {cmap_corrupt_pages} หน้า "
                f"(เช่น {ex}) — ระบบจะซ่อมตาราง CMap ภาษาไทยอัตโนมัติพร้อมรักษาตารางเดิม (หรือเลือก AI Gemini เพื่อความแม่นยำสูงสุด)"
            )
        elif scanned_pages == page_count and page_count > 0:
            recommended_mode = "offline_auto"
            recommended_reason = (
                f"ไฟล์นี้เป็นภาพสแกนทั้ง {page_count} หน้า ระบบจะใช้ OCR อ่านข้อความภาษาไทยให้อัตโนมัติ "
                "(หรือเลือก AI Gemini หากมีตารางซับซ้อน)"
            )
        elif scanned_pages > 0:
            recommended_mode = "offline_auto"
            recommended_reason = (
                f"พบหน้าข้อความปกติ {clean_pages + thai_fix_pages} หน้า และหน้าสแกน {scanned_pages} หน้า "
                "แนะนำโหมด Offline อัตโนมัติแบบผสม"
            )
        elif thai_fix_pages > 0:
            recommended_mode = "offline_auto"
            recommended_reason = (
                f"พบอักขระภาษาไทยแบบ PUA ใน {thai_fix_pages} หน้า ระบบจะแปลงและแก้สระลอยให้อัตโนมัติแบบ Offline 100%"
            )
        else:
            recommended_mode = "offline_auto"
            recommended_reason = (
                "ไฟล์มีข้อความและรหัส Unicode สมบูรณ์ สามารถแปลงแบบ Offline 100% ได้ทันทีโดยรักษาโครงสร้างหน้าเดิม"
            )

        return PdfDiagnosticReport(
            filename=filename or pdf_path.name,
            page_count=page_count,
            file_size_bytes=pdf_path.stat().st_size,
            detected_fonts=sorted(clean_fonts_set),
            raw_fonts=sorted(raw_fonts_set),
            clean_pages=clean_pages,
            thai_fix_pages=thai_fix_pages,
            cmap_corrupt_pages=cmap_corrupt_pages,
            scanned_pages=scanned_pages,
            garbled_pages=garbled_pages,
            has_thai_text=total_thai_chars > 0,
            sample_corrupt_words=sample_corrupt_words,
            recommended_mode=recommended_mode,
            recommended_reason=recommended_reason,
            pages=pages_diag,
        )
    finally:
        doc.close()
