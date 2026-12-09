"""Offline PDF to Word converters: Layout-preserving (pdf2docx), Offline OCR (Tesseract), and Auto Hybrid."""

from __future__ import annotations

import io
import shutil
import tempfile
import time
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Callable

import pymupdf
from PIL import Image, ImageOps
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from pdf2docx import Converter

from ..config import detect_tesseract_status
from .docx_postprocessor import postprocess_docx, set_run_fonts_xml
from .pdf_analyzer import PdfDiagnosticReport, analyze_pdf
from .pdf_cmap_repair import CmapRepairReport, repair_pdf_thai_cmap
from .thai_normalizer import normalize_thai_text


@dataclass
class ConversionResult:
    output_path: str
    mode_used: str
    engine_summary: str
    page_count: int
    ocr_pages: list[int] = field(default_factory=list)
    layout_pages: list[int] = field(default_factory=list)
    ai_pages: list[int] = field(default_factory=list)
    thai_fixes: int = 0
    pua_fixed: int = 0
    cmap_glyphs_repaired: int = 0
    cmap_sample_fixes: list[str] = field(default_factory=list)
    split_marks_rejoined: int = 0
    cs_runs_fixed: int = 0
    fonts_mapped: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    elapsed_seconds: float = 0.0

    def to_dict(self) -> dict:
        return asdict(self)


def _configure_page_geometry(section, width_pt: float, height_pt: float) -> None:
    """Match Word section page size to PDF page dimensions (defaulting to A4 if invalid)."""
    if width_pt > 100 and height_pt > 100:
        section.page_width = Pt(width_pt)
        section.page_height = Pt(height_pt)
    else:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.85)


def _apply_run_style(run, font_name: str, font_size_pt: float = 16.0, bold: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    set_run_fonts_xml(rPr, font_name)


def _ocr_page_to_blocks(
    page: pymupdf.Page,
    tesseract_path: str,
    lang: str,
    dpi: int = 280,
) -> list[dict]:
    """
    Render a PDF page to an image and run Tesseract OCR with block/line structure preservation.
    Returns a list of paragraphs with inferred alignment and text.
    """
    import pytesseract

    pytesseract.pytesseract.tesseract_cmd = tesseract_path

    zoom = dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    img_width = img.width

    # Light grayscale + autocontrast improves Thai diacritic recognition on office scans
    gray = ImageOps.grayscale(img)
    gray = ImageOps.autocontrast(gray, cutoff=1)

    data = pytesseract.image_to_data(
        gray,
        lang=lang,
        config="--oem 1 --psm 6",
        output_type=pytesseract.Output.DICT,
    )

    # Group words into (block_num, par_num, line_num)
    lines_map: dict[tuple[int, int, int], list[dict]] = {}
    n = len(data["text"])
    for i in range(n):
        word = (data["text"][i] or "").strip()
        try:
            conf = float(data["conf"][i])
        except (ValueError, TypeError):
            conf = -1.0
        if not word or conf < 15:
            continue
        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        lines_map.setdefault(key, []).append(
            {
                "text": word,
                "left": data["left"][i],
                "top": data["top"][i],
                "width": data["width"][i],
                "height": data["height"][i],
            }
        )

    # Assemble paragraphs per (block_num, par_num)
    para_map: dict[tuple[int, int], list[dict]] = {}
    for (block_num, par_num, line_num), words in sorted(lines_map.items()):
        words.sort(key=lambda w: w["left"])
        # Join Thai words cleanly: avoid unnecessary spaces between consecutive Thai segments
        line_text = _join_ocr_tokens([w["text"] for w in words])
        left = min(w["left"] for w in words)
        right = max(w["left"] + w["width"] for w in words)
        avg_h = sum(w["height"] for w in words) / max(len(words), 1)
        para_map.setdefault((block_num, par_num), []).append(
            {
                "text": line_text,
                "left": left,
                "right": right,
                "height": avg_h,
            }
        )

    paragraphs: list[dict] = []
    for (_, _), lines in sorted(para_map.items()):
        combined = "\n".join(ln["text"] for ln in lines if ln["text"].strip())
        if not combined.strip():
            continue

        left_min = min(ln["left"] for ln in lines)
        right_max = max(ln["right"] for ln in lines)
        line_span = right_max - left_min
        center_offset = abs(((left_min + right_max) / 2.0) - (img_width / 2.0))
        avg_height = sum(ln["height"] for ln in lines) / max(len(lines), 1)

        # Estimate alignment
        if line_span < img_width * 0.65 and center_offset < img_width * 0.08:
            align = "center"
        elif left_min > img_width * 0.55:
            align = "right"
        else:
            align = "left"

        # Estimate point size roughly from pixel height at given DPI
        est_pt = max(11.0, min(24.0, round((avg_height / dpi) * 72.0 * 1.45, 1)))
        paragraphs.append(
            {
                "text": combined,
                "align": align,
                "font_size_pt": est_pt,
                "is_heading": est_pt >= 18.0 and len(lines) == 1,
            }
        )

    return paragraphs


def _join_ocr_tokens(tokens: list[str]) -> str:
    """Join Tesseract word tokens intelligently (no artificial gap between adjacent Thai characters)."""
    if not tokens:
        return ""
    out = [tokens[0]]
    for tok in tokens[1:]:
        prev = out[-1]
        prev_is_thai = bool(prev) and ("\u0e00" <= prev[-1] <= "\u0e7f")
        curr_is_thai = bool(tok) and ("\u0e00" <= tok[0] <= "\u0e7f")
        if prev_is_thai and curr_is_thai:
            out.append(tok)
        else:
            out.append(" " + tok)
    return "".join(out)


def _add_ocr_page_to_doc(
    doc: Document,
    blocks: list[dict],
    font_name: str,
    fix_thai: bool,
    add_page_break_before: bool = False,
) -> int:
    """Append OCR-extracted paragraphs for one page into a python-docx Document."""
    if add_page_break_before:
        doc.add_page_break()

    total_fixes = 0
    if not blocks:
        p = doc.add_paragraph("")
        run = p.add_run("[ไม่พบข้อความที่อ่านได้ในหน้านี้]")
        _apply_run_style(run, font_name, font_size_pt=14.0)
        return 0

    for blk in blocks:
        txt = blk["text"]
        if fix_thai:
            rep = normalize_thai_text(txt)
            txt = rep.text
            total_fixes += rep.total_fixes

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15

        align = blk.get("align", "left")
        if align == "center":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "right":
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT

        font_size = blk.get("font_size_pt", 16.0)
        # Thai Sarabun looks standard at 16pt (Thai government standard)
        if font_name in ("TH Sarabun New", "TH SarabunPSK", "Angsana New", "Cordia New"):
            font_size = max(15.0, min(22.0, font_size))
        else:
            font_size = max(11.0, min(18.0, font_size * 0.85))

        run = p.add_run(txt)
        _apply_run_style(run, font_name, font_size_pt=font_size, bold=bool(blk.get("is_heading")))

    return total_fixes


def _convert_pages_with_pdf2docx(
    pdf_path: Path,
    docx_out: Path,
    page_indices: list[int] | None = None,
) -> None:
    """Run pdf2docx on either all pages or a specific 0-based list of pages."""
    cv = Converter(str(pdf_path))
    try:
        if page_indices is None:
            cv.convert(str(docx_out))
        else:
            cv.convert(str(docx_out), pages=page_indices)
    finally:
        cv.close()


def _merge_docx_files(part_paths: list[Path], output_path: Path) -> None:
    """
    Combine multiple single/multi-page DOCX files in order, inserting page breaks between segments.
    Preserves tables, paragraphs, and formatting from each segment.
    """
    if not part_paths:
        Document().save(str(output_path))
        return
    if len(part_paths) == 1:
        shutil.copy2(part_paths[0], output_path)
        return

    base_doc = Document(str(part_paths[0]))
    base_body = base_doc.element.body
    sectPr = base_body.find(qn("w:sectPr"))

    for part_path in part_paths[1:]:
        # Insert page break before appending next part
        br_p = OxmlElement("w:p")
        br_r = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        br_r.append(br)
        br_p.append(br_r)
        if sectPr is not None:
            sectPr.addprevious(br_p)
        else:
            base_body.append(br_p)

        sub_doc = Document(str(part_path))
        for child in list(sub_doc.element.body):
            if child.tag == qn("w:sectPr"):
                continue
            if sectPr is not None:
                sectPr.addprevious(child)
            else:
                base_body.append(child)

    base_doc.save(str(output_path))


def convert_offline(
    pdf_path: Path,
    output_path: Path,
    mode: str = "offline_auto",
    font_policy: str = "keep",
    fix_thai: bool = True,
    diagnostic: PdfDiagnosticReport | None = None,
    progress_cb: Callable[[str], None] | None = None,
    ai_cmap_api_key: str | None = None,
    ai_cmap_model: str = "gemini-4-hydrogen",
) -> ConversionResult:
    """
    Convert a PDF to DOCX completely offline:
    - offline_layout: Layout-preserving pdf2docx + Thai typography & w:cs XML repair
    - offline_ocr: Tesseract Thai+English OCR on every page
    - offline_auto: Per-page smart routing (layout for clean pages, OCR for scanned/garbled pages)
    """
    t0 = time.perf_counter()
    diag = diagnostic or analyze_pdf(pdf_path)
    warnings: list[str] = []

    tess_info = detect_tesseract_status()
    ocr_lang = "tha+eng" if tess_info["thai_ready"] else "eng"
    ocr_font = font_policy if (font_policy and font_policy != "keep") else "TH Sarabun New"

    def notify(msg: str) -> None:
        if progress_cb:
            progress_cb(msg)

    # Determine per-page strategy
    if mode == "offline_layout":
        layout_pages = [p.page_number for p in diag.pages]
        ocr_pages: list[int] = []
    elif mode == "offline_ocr":
        layout_pages = []
        ocr_pages = [p.page_number for p in diag.pages]
    else:
        # offline_auto
        layout_pages = [p.page_number for p in diag.pages if not p.needs_ocr]
        ocr_pages = [p.page_number for p in diag.pages if p.needs_ocr]

    if ocr_pages and not tess_info["installed"]:
        warnings.append(
            "ไม่พบโปรแกรม Tesseract OCR ในเครื่อง ระบบจึงแปลงแบบรักษาโครงสร้างเดิมแทน "
            "(แนะนำติดตั้ง Tesseract หรือใช้โหมด AI Gemini สำหรับหน้าสแกน)"
        )
        layout_pages = [p.page_number for p in diag.pages]
        ocr_pages = []
    elif ocr_pages and not tess_info["thai_ready"]:
        warnings.append(
            "พบ Tesseract แต่ยังไม่พบชุดภาษาไทย (tha.traineddata) ผลลัพธ์ OCR ภาษาไทยอาจไม่สมบูรณ์"
        )

    ocr_thai_fixes = 0
    cmap_report = CmapRepairReport()
    effective_pdf_path = pdf_path

    # Pre-conversion step: detect & repair broken Thai /ToUnicode CMaps (e.g. 'กาฬสินธุ>' -> 'กาฬสินธุ์')
    # before pdf2docx extracts text, so tables/logos stay 100% intact AND Thai diacritics are restored!
    with tempfile.TemporaryDirectory() as repair_tmp:
        if fix_thai and layout_pages:
            notify("กำลังตรวจสอบและซ่อมตารางรหัสฟอนต์ภาษาไทย (ToUnicode CMap)...")
            repaired_candidate = Path(repair_tmp) / "repaired.pdf"
            cmap_report = repair_pdf_thai_cmap(
                pdf_path,
                repaired_candidate,
                ai_api_key=ai_cmap_api_key,
                ai_model=ai_cmap_model,
            )
            if cmap_report.repaired_pdf_path and Path(cmap_report.repaired_pdf_path).exists():
                effective_pdf_path = Path(cmap_report.repaired_pdf_path)

        # Case 1: Pure layout-preserving conversion (fastest & best layout fidelity)
        if layout_pages and not ocr_pages:
            notify("กำลังแปลงโครงสร้างหน้า ตาราง และรูปภาพ (Offline)...")
            _convert_pages_with_pdf2docx(effective_pdf_path, output_path)
            engine_summary = (
                "Offline Layout + ซ่อม Thai CMap"
                if (
                    cmap_report.cmap_entries_patched > 0
                    or cmap_report.contextual_rules
                    or cmap_report.global_rules
                )
                else "Offline Layout (pdf2docx + Thai Font Guard)"
            )

        # Case 2: Pure Offline OCR conversion
        elif ocr_pages and not layout_pages:
            notify(f"กำลังอ่านข้อความด้วย Offline OCR ({ocr_lang}) จำนวน {len(ocr_pages)} หน้า...")
            pdf_doc = pymupdf.open(str(pdf_path))
            try:
                word_doc = Document()
                first_rect = pdf_doc[0].rect if len(pdf_doc) > 0 else pymupdf.Rect(0, 0, 595, 842)
                _configure_page_geometry(word_doc.sections[0], first_rect.width, first_rect.height)

                for idx, page in enumerate(pdf_doc):
                    notify(f"กำลังทำ Offline OCR หน้าที่ {idx + 1}/{len(pdf_doc)}...")
                    blocks = _ocr_page_to_blocks(page, tess_info["path"], ocr_lang)
                    ocr_thai_fixes += _add_ocr_page_to_doc(
                        word_doc,
                        blocks,
                        font_name=ocr_font,
                        fix_thai=fix_thai,
                        add_page_break_before=(idx > 0),
                    )
                word_doc.save(str(output_path))
            finally:
                pdf_doc.close()
            engine_summary = f"Offline OCR (Tesseract {ocr_lang})"

        # Case 3: Mixed document — combine contiguous layout runs and OCR pages in exact page order
        else:
            notify("ตรวจพบทั้งหน้าข้อความและหน้าสแกน กำลังแปลงแบบผสม (Offline Hybrid)...")
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp = Path(tmpdir)
                part_files: list[Path] = []
                ocr_set = set(ocr_pages)

                # Group contiguous runs of same type
                runs: list[tuple[str, list[int]]] = []
                for p in diag.pages:
                    kind = "ocr" if p.page_number in ocr_set else "layout"
                    if runs and runs[-1][0] == kind:
                        runs[-1][1].append(p.page_number)
                    else:
                        runs.append((kind, [p.page_number]))

                pdf_doc = pymupdf.open(str(pdf_path))
                try:
                    for run_idx, (kind, pnums) in enumerate(runs):
                        part_out = tmp / f"part_{run_idx:03d}.docx"
                        if kind == "layout":
                            notify(f"กำลังแปลงหน้าข้อความ ({pnums[0]}–{pnums[-1]})...")
                            _convert_pages_with_pdf2docx(
                                effective_pdf_path,
                                part_out,
                                page_indices=[n - 1 for n in pnums],
                            )
                        else:
                            word_doc = Document()
                            first_rect = pdf_doc[pnums[0] - 1].rect
                            _configure_page_geometry(
                                word_doc.sections[0], first_rect.width, first_rect.height
                            )
                            for j, pnum in enumerate(pnums):
                                notify(f"กำลังทำ Offline OCR หน้าที่ {pnum}...")
                                blocks = _ocr_page_to_blocks(
                                    pdf_doc[pnum - 1], tess_info["path"], ocr_lang
                                )
                                ocr_thai_fixes += _add_ocr_page_to_doc(
                                    word_doc,
                                    blocks,
                                    font_name=ocr_font,
                                    fix_thai=fix_thai,
                                    add_page_break_before=(j > 0),
                                )
                            word_doc.save(str(part_out))
                        part_files.append(part_out)
                finally:
                    pdf_doc.close()

                _merge_docx_files(part_files, output_path)
            engine_summary = f"Offline Hybrid (Layout {len(layout_pages)} หน้า + OCR {len(ocr_pages)} หน้า)"

    # Always run DOCX post-processor to fix Thai PUA, tone order, split runs, and Word w:cs fonts
    notify("กำลังปรับแต่งฟอนต์ภาษาไทย (Complex Script w:cs) และตรวจสระลอย...")
    pp_stats = postprocess_docx(
        output_path,
        font_policy=font_policy,
        fix_thai=fix_thai,
        contextual_rules=cmap_report.contextual_rules if fix_thai else None,
        style_rules=cmap_report.style_rules if fix_thai else None,
        global_rules=cmap_report.global_rules if fix_thai else None,
    )

    cmap_total_fixed = cmap_report.cmap_entries_patched + pp_stats.contextual_cmap_fixed
    elapsed = round(time.perf_counter() - t0, 2)
    return ConversionResult(
        output_path=str(output_path),
        mode_used=mode,
        engine_summary=engine_summary,
        page_count=diag.page_count,
        ocr_pages=ocr_pages,
        layout_pages=layout_pages,
        ai_pages=[],
        thai_fixes=pp_stats.total_thai_fixes + ocr_thai_fixes,
        pua_fixed=pp_stats.pua_fixed,
        cmap_glyphs_repaired=cmap_total_fixed,
        cmap_sample_fixes=cmap_report.sample_fixes,
        split_marks_rejoined=pp_stats.split_marks_rejoined,
        cs_runs_fixed=pp_stats.cs_runs_fixed,
        fonts_mapped=pp_stats.fonts_mapped,
        warnings=warnings,
        elapsed_seconds=elapsed,
    )
