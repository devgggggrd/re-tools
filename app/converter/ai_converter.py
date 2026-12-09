"""AI-powered PDF to Word converter using Google Gemini Interactions API (google-genai >= 3.5.0)."""

from __future__ import annotations

import base64
import tempfile
import time
from pathlib import Path
from typing import Callable, Literal, Optional

import pymupdf
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from pydantic import BaseModel, Field

from ..config import DEFAULT_AI_MODEL
from .docx_postprocessor import postprocess_docx, set_run_fonts_xml
from .offline_converter import (
    ConversionResult,
    _configure_page_geometry,
    _convert_pages_with_pdf2docx,
    _merge_docx_files,
    convert_offline,
)
from .pdf_analyzer import PdfDiagnosticReport, analyze_pdf
from .thai_normalizer import normalize_thai_text


# ===== Structured Output Schema for Gemini Document Understanding =====
class TextRunSpec(BaseModel):
    text: str = Field(description="Exact text content of this run in Thai/English.")
    bold: bool = Field(default=False, description="Whether this text run is bold.")
    italic: bool = Field(default=False, description="Whether this text run is italic.")
    underline: bool = Field(default=False, description="Whether this text run is underlined.")


class TableRowSpec(BaseModel):
    cells: list[str] = Field(description="Cell texts from left to right in this table row.")
    is_header: bool = Field(default=False, description="True if this row is a table header row.")


class ContentBlockSpec(BaseModel):
    kind: Literal["heading", "paragraph", "bullet_list", "numbered_list", "table", "divider"] = Field(
        description="Type of document block."
    )
    level: Optional[int] = Field(
        default=None,
        description="Heading level 1-3 if kind is 'heading'.",
    )
    alignment: Literal["left", "center", "right", "justify"] = Field(
        default="left",
        description="Horizontal text alignment matching the PDF.",
    )
    font_size_pt: Optional[float] = Field(
        default=None,
        description="Approximate font size in pt (e.g. 16 for standard Thai body, 18-22 for headings).",
    )
    runs: list[TextRunSpec] = Field(
        default_factory=list,
        description="Formatted text runs for heading or paragraph blocks.",
    )
    list_items: list[str] = Field(
        default_factory=list,
        description="List item strings if kind is 'bullet_list' or 'numbered_list'.",
    )
    table_rows: list[TableRowSpec] = Field(
        default_factory=list,
        description="Table rows if kind is 'table'.",
    )


class ExtractedPageSpec(BaseModel):
    page_number: int = Field(description="1-based page number within this PDF slice.")
    blocks: list[ContentBlockSpec] = Field(
        default_factory=list,
        description="Ordered top-to-bottom blocks on this page.",
    )


class ExtractedDocumentSpec(BaseModel):
    pages: list[ExtractedPageSpec] = Field(
        default_factory=list,
        description="Extracted pages in order.",
    )


SYSTEM_PROMPT = """คุณคือผู้เชี่ยวชาญด้านการถอดความและแปลงเอกสารสำนักงาน (PDF เป็น Word) ที่แม่นยำสูงสุด
หน้าที่ของคุณคืออ่านเอกสาร PDF ที่แนบมาทีละหน้าและถอดโครงสร้างทั้งหมดออกมาเป็น JSON ตาม Schema ที่กำหนด:
1. คงข้อความภาษาไทยและภาษาอังกฤษให้ครบถ้วน 100% ทุกตัวอักษร ตัวเลข วันที่ เลขที่หนังสือ ชื่อ-นามสกุล และเครื่องหมายวรรคตอน ห้ามสรุปหรือตัดทอนข้อความ
2. ตรวจสอบสระและวรรณยุกต์ภาษาไทยให้ถูกต้องตามมาตรฐาน Unicode ไม่มีสระลอยหรือคำเพี้ยน
3. รักษาโครงสร้างเอกสาร: หัวเรื่อง (heading), ย่อหน้า (paragraph), รายการย่อย (bullet_list / numbered_list), ตาราง (table พร้อมหัวตาราง is_header=true), เส้นคั่น (divider), และการจัดตำแหน่ง (left / center / right / justify)
4. หากเป็นตาราง ให้จัดแถวและคอลัมน์ให้จำนวนคอลัมน์สอดคล้องกันในแต่ละแถว
5. หากเป็นบันทึกข้อความหรือหนังสือราชการไทย ให้รักษาตำแหน่งชิดซ้าย/กึ่งกลาง/ชิดขวา และส่วนลงชื่อให้ใกล้เคียงต้นฉบับที่สุด"""


def _slice_pdf_bytes(pdf_doc: pymupdf.Document, start_idx: int, end_idx: int) -> bytes:
    """Create an in-memory PDF containing 0-based pages [start_idx, end_idx]."""
    sub = pymupdf.open()
    try:
        sub.insert_pdf(pdf_doc, from_page=start_idx, to_page=end_idx)
        return sub.tobytes(garbage=3, deflate=True)
    finally:
        sub.close()


def _call_gemini_on_pdf_bytes(
    pdf_bytes: bytes,
    api_key: str,
    model_name: str,
    page_range_label: str,
) -> ExtractedDocumentSpec:
    """
    Call the Gemini Interactions API (google-genai >= 3.5.0) with inline PDF document input
    and strict JSON Schema structured output. Sets store=False for office privacy.
    """
    from google import genai
    from ..config import AI_FALLBACK_MODELS

    client = genai.Client(api_key=api_key)
    b64_pdf = base64.b64encode(pdf_bytes).decode("ascii")
    candidate_models = [model_name] + [m for m in AI_FALLBACK_MODELS if m != model_name]

    raw_json = ""
    last_err: Exception | None = None
    for cand_model in candidate_models:
        try:
            interaction = client.interactions.create(
                model=cand_model,
                store=False,
                system_instruction=SYSTEM_PROMPT,
                input=[
                    {
                        "type": "document",
                        "data": b64_pdf,
                        "mime_type": "application/pdf",
                        "resolution": "high",
                    },
                    {
                        "type": "text",
                        "text": (
                            f"กรุณาถอดข้อความและโครงสร้างทั้งหมดของเอกสารหน้า {page_range_label} "
                            "ออกมาเป็น JSON อย่างละเอียดครบถ้วนทุกตัวอักษร"
                        ),
                    },
                ],
                response_format={
                    "type": "text",
                    "mime_type": "application/json",
                    "schema": ExtractedDocumentSpec.model_json_schema(),
                },
            )
            raw_json = interaction.output_text or ""
            if raw_json:
                break
        except Exception as exc:
            last_err = exc
            err_txt = str(exc).lower()
            if "429" in err_txt or "quota" in err_txt or "resource_exhausted" in err_txt or "rate" in err_txt:
                print(f"[RE Tools AI] {cand_model} rate-limited, trying fallback model...", flush=True)
                continue
            raise

    if not raw_json:
        if last_err:
            raise last_err
        raise RuntimeError("Gemini API ไม่ได้ส่งข้อมูล JSON กลับมา กรุณาลองใหม่อีกครั้ง")

    return ExtractedDocumentSpec.model_validate_json(raw_json)


def _set_cell_borders_and_shading(cell, is_header: bool = False) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '  <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '  <w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '  <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        "</w:tcBorders>"
    )
    tcPr.append(borders)

    margins = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        '  <w:top w:w="80" w:type="dxa"/>'
        '  <w:bottom w:w="80" w:type="dxa"/>'
        '  <w:left w:w="120" w:type="dxa"/>'
        '  <w:right w:w="120" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tcPr.append(margins)

    if is_header:
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F1F5F9"/>')
        tcPr.append(shd)


def _align_enum(align_str: str) -> WD_ALIGN_PARAGRAPH:
    mapping = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    return mapping.get(align_str, WD_ALIGN_PARAGRAPH.LEFT)


def _render_extracted_pages_to_docx(
    pages: list[ExtractedPageSpec],
    output_path: Path,
    font_name: str,
    width_pt: float,
    height_pt: float,
    fix_thai: bool,
) -> int:
    """Build a crisp, editable Word DOCX from structured AI extraction output."""
    doc = Document()
    _configure_page_geometry(doc.sections[0], width_pt, height_pt)

    is_thai_tall_font = font_name in (
        "TH Sarabun New",
        "TH SarabunPSK",
        "Angsana New",
        "Cordia New",
        "Browallia New",
    )
    base_body_pt = 16.0 if is_thai_tall_font else 11.5
    thai_fixes = 0

    def clean(text: str) -> str:
        nonlocal thai_fixes
        if not fix_thai:
            return text
        rep = normalize_thai_text(text)
        thai_fixes += rep.total_fixes
        return rep.text

    def style_run(run, size_pt: float, bold: bool = False, italic: bool = False, underline: bool = False):
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.italic = italic
        run.underline = underline
        run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
        rPr = run._r.get_or_add_rPr()
        set_run_fonts_xml(rPr, font_name)

    for page_idx, page in enumerate(pages):
        if page_idx > 0:
            doc.add_page_break()

        for block in page.blocks:
            if block.kind == "divider":
                p = doc.add_paragraph()
                pPr = p._p.get_or_add_pPr()
                pBdr = parse_xml(
                    f'<w:pBdr {nsdecls("w")}>'
                    '  <w:bottom w:val="single" w:sz="6" w:space="1" w:color="94A3B8"/>'
                    "</w:pBdr>"
                )
                pPr.append(pBdr)
                continue

            if block.kind == "table" and block.table_rows:
                num_cols = max(len(r.cells) for r in block.table_rows)
                if num_cols == 0:
                    continue
                table = doc.add_table(rows=len(block.table_rows), cols=num_cols)
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                table.autofit = True
                for r_idx, row_spec in enumerate(block.table_rows):
                    row = table.rows[r_idx]
                    for c_idx in range(num_cols):
                        cell_text = row_spec.cells[c_idx] if c_idx < len(row_spec.cells) else ""
                        cell = row.cells[c_idx]
                        _set_cell_borders_and_shading(cell, is_header=row_spec.is_header)
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_before = Pt(1)
                        p.paragraph_format.space_after = Pt(1)
                        run = p.add_run(clean(cell_text))
                        style_run(
                            run,
                            size_pt=max(14.0, base_body_pt - 1.0) if is_thai_tall_font else 10.5,
                            bold=row_spec.is_header,
                        )
                spacer = doc.add_paragraph()
                spacer.paragraph_format.space_before = Pt(0)
                spacer.paragraph_format.space_after = Pt(4)
                continue

            if block.kind in ("bullet_list", "numbered_list") and block.list_items:
                list_style = "List Bullet" if block.kind == "bullet_list" else "List Number"
                for item in block.list_items:
                    try:
                        p = doc.add_paragraph(style=list_style)
                    except KeyError:
                        p = doc.add_paragraph()
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(3)
                    run = p.add_run(clean(item))
                    style_run(run, size_pt=base_body_pt)
                continue

            # Heading or paragraph
            p = doc.add_paragraph()
            p.alignment = _align_enum(block.alignment)
            if block.kind == "heading":
                lvl = block.level or 1
                size_pt = (
                    (base_body_pt + 4.0)
                    if lvl == 1
                    else ((base_body_pt + 2.0) if lvl == 2 else (base_body_pt + 1.0))
                )
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(4)
                runs = block.runs or []
                for r_spec in runs:
                    run = p.add_run(clean(r_spec.text))
                    style_run(run, size_pt=size_pt, bold=True, italic=r_spec.italic, underline=r_spec.underline)
            else:
                size_pt = block.font_size_pt or base_body_pt
                if is_thai_tall_font:
                    size_pt = max(14.0, min(22.0, size_pt))
                else:
                    size_pt = max(9.5, min(18.0, size_pt))
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(5)
                p.paragraph_format.line_spacing = 1.15
                for r_spec in block.runs:
                    run = p.add_run(clean(r_spec.text))
                    style_run(
                        run,
                        size_pt=size_pt,
                        bold=r_spec.bold,
                        italic=r_spec.italic,
                        underline=r_spec.underline,
                    )

    doc.save(str(output_path))
    return thai_fixes


def convert_with_ai(
    pdf_path: Path,
    output_path: Path,
    api_key: str,
    model_name: str = DEFAULT_AI_MODEL,
    mode: str = "ai_gemini",
    font_policy: str = "TH Sarabun New",
    fix_thai: bool = True,
    diagnostic: PdfDiagnosticReport | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> ConversionResult:
    """
    Convert PDF to DOCX using Gemini AI Vision + Structured Output.
    - ai_gemini: Converts all pages with Gemini Interactions API (store=False).
    - ai_hybrid: Keeps clean text pages offline (pdf2docx) and sends ONLY scanned/garbled pages to Gemini.
    """
    if not api_key or not api_key.strip():
        raise ValueError(
            "ยังไม่ได้ตั้งค่า Gemini API Key กรุณาใส่ API Key ในหน้าตั้งค่าหรือไฟล์ .env ก่อนใช้โหมด AI"
        )

    t0 = time.perf_counter()
    diag = diagnostic or analyze_pdf(pdf_path)
    target_font = font_policy if (font_policy and font_policy != "keep") else "TH Sarabun New"
    warnings: list[str] = []

    def notify(msg: str) -> None:
        if progress_cb:
            progress_cb(msg)

    if mode == "ai_hybrid":
        ai_pages = [p.page_number for p in diag.pages if p.needs_ocr]
        layout_pages = [p.page_number for p in diag.pages if not p.needs_ocr]
        if not ai_pages:
            # All pages are text pages: preserve 100% of original PDF logos & tables with pdf2docx,
            # and use 1 fast Gemini Vision call ONLY if broken Thai CMap diacritics are detected!
            notify("กำลังแปลงรักษาตารางและโลโก้เดิม พร้อมใช้ Gemini AI ซ่อมสระ/วรรณยุกต์ที่เพี้ยน (store=False)...")
            offline_res = convert_offline(
                pdf_path,
                output_path,
                mode="offline_layout",
                font_policy=font_policy,
                fix_thai=fix_thai,
                diagnostic=diag,
                progress_cb=progress_cb,
                ai_cmap_api_key=api_key,
                ai_cmap_model=model_name,
            )
            offline_res.mode_used = "ai_hybrid"
            if offline_res.cmap_glyphs_repaired > 0:
                offline_res.engine_summary = f"AI Hybrid (คงตาราง/โลโก้เดิม + {model_name} ซ่อมสระไทย)"
            else:
                offline_res.engine_summary = f"AI Hybrid ({offline_res.engine_summary} — ไม่เสียค่า API)"
            return offline_res
    else:
        ai_pages = [p.page_number for p in diag.pages]
        layout_pages = []

    pdf_doc = pymupdf.open(str(pdf_path))
    ai_thai_fixes = 0
    try:
        first_rect = pdf_doc[0].rect if len(pdf_doc) > 0 else pymupdf.Rect(0, 0, 595, 842)
        chunk_size = 5  # 5 pages per Gemini call keeps JSON output crisp and reliable

        if not layout_pages:
            # Pure AI conversion across all pages in 5-page chunks
            all_extracted: list[ExtractedPageSpec] = []
            for start in range(0, len(pdf_doc), chunk_size):
                end = min(start + chunk_size - 1, len(pdf_doc) - 1)
                label = f"{start + 1}–{end + 1}" if start != end else f"{start + 1}"
                notify(f"กำลังให้ {model_name} วิเคราะห์เอกสารหน้า {label}/{len(pdf_doc)}...")
                slice_bytes = _slice_pdf_bytes(pdf_doc, start, end)
                extracted = _call_gemini_on_pdf_bytes(slice_bytes, api_key.strip(), model_name, label)
                all_extracted.extend(extracted.pages)

            notify("กำลังสร้างไฟล์ Word (.docx) พร้อมจัดฟอนต์ไทยและตาราง...")
            ai_thai_fixes = _render_extracted_pages_to_docx(
                all_extracted,
                output_path,
                font_name=target_font,
                width_pt=first_rect.width,
                height_pt=first_rect.height,
                fix_thai=fix_thai,
            )
            engine_summary = f"AI Gemini ({model_name}, store=False)"
        else:
            # Mixed AI Hybrid: merge contiguous offline layout runs and AI-extracted page runs
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp = Path(tmpdir)
                ai_set = set(ai_pages)
                runs: list[tuple[str, list[int]]] = []
                for p in diag.pages:
                    kind = "ai" if p.page_number in ai_set else "layout"
                    if runs and runs[-1][0] == kind:
                        runs[-1][1].append(p.page_number)
                    else:
                        runs.append((kind, [p.page_number]))

                part_files: list[Path] = []
                for r_idx, (kind, pnums) in enumerate(runs):
                    part_out = tmp / f"part_{r_idx:03d}.docx"
                    if kind == "layout":
                        notify(f"กำลังแปลงหน้าข้อความ ({pnums[0]}–{pnums[-1]}) แบบ Offline...")
                        _convert_pages_with_pdf2docx(
                            pdf_path,
                            part_out,
                            page_indices=[n - 1 for n in pnums],
                        )
                    else:
                        extracted_pages: list[ExtractedPageSpec] = []
                        for i in range(0, len(pnums), chunk_size):
                            batch = pnums[i : i + chunk_size]
                            label = f"{batch[0]}–{batch[-1]}" if len(batch) > 1 else f"{batch[0]}"
                            notify(f"กำลังส่งหน้าสแกน/ฟอนต์เพี้ยน ({label}) ให้ {model_name}...")
                            slice_bytes = _slice_pdf_bytes(pdf_doc, batch[0] - 1, batch[-1] - 1)
                            res = _call_gemini_on_pdf_bytes(
                                slice_bytes, api_key.strip(), model_name, label
                            )
                            extracted_pages.extend(res.pages)

                        rect = pdf_doc[pnums[0] - 1].rect
                        ai_thai_fixes += _render_extracted_pages_to_docx(
                            extracted_pages,
                            part_out,
                            font_name=target_font,
                            width_pt=rect.width,
                            height_pt=rect.height,
                            fix_thai=fix_thai,
                        )
                    part_files.append(part_out)

                _merge_docx_files(part_files, output_path)
            engine_summary = (
                f"AI Hybrid (Offline {len(layout_pages)} หน้า + {model_name} {len(ai_pages)} หน้า)"
            )
    finally:
        pdf_doc.close()

    pp_stats = postprocess_docx(
        output_path,
        font_policy=font_policy if font_policy != "keep" else target_font,
        fix_thai=fix_thai,
    )

    return ConversionResult(
        output_path=str(output_path),
        mode_used=mode,
        engine_summary=engine_summary,
        page_count=diag.page_count,
        ocr_pages=[],
        layout_pages=layout_pages,
        ai_pages=ai_pages,
        thai_fixes=pp_stats.total_thai_fixes + ai_thai_fixes,
        pua_fixed=pp_stats.pua_fixed,
        split_marks_rejoined=pp_stats.split_marks_rejoined,
        cs_runs_fixed=pp_stats.cs_runs_fixed,
        fonts_mapped=pp_stats.fonts_mapped,
        warnings=warnings,
        elapsed_seconds=round(time.perf_counter() - t0, 2),
    )
