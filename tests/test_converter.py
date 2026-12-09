"""End-to-end verification tests for OfficeDoc PDF-to-Word converter (Thai typography, Offline, OCR, AI schema, API)."""

from __future__ import annotations

import io
import sys
import tempfile
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.oxml.ns import qn
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app.converter.ai_converter import (
    ContentBlockSpec,
    ExtractedPageSpec,
    TableRowSpec,
    TextRunSpec,
    _render_extracted_pages_to_docx,
)
from app.converter.offline_converter import convert_offline
from app.converter.pdf_analyzer import analyze_pdf
from app.converter.pdf_cmap_repair import (
    _build_tounicode_cmap,
    _parse_tounicode_cmap,
    repair_pdf_thai_cmap,
)
from app.converter.thai_normalizer import (
    assess_text_quality,
    normalize_pdf_font_name,
    normalize_thai_text,
)
from app.main import app


def _find_thai_ttf() -> Path:
    candidates = [
        Path.home() / "Library/Fonts/Kanit-Regular.ttf",
        Path("/Library/Fonts/Kanit-Regular.ttf"),
        Path("/System/Library/Fonts/ThonburiUI.ttc"),
        Path("/System/Library/Fonts/Supplemental/Thonburi.ttc"),
    ]
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError("No Thai font found on this machine for test PDF generation")


def _create_clean_thai_office_pdf(pdf_path: Path, font_path: Path) -> None:
    """Generate a realistic Thai office memo PDF with headings, body text, and a table."""
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)  # A4
    page.insert_font(fontname="thai", fontfile=str(font_path))

    page.insert_text((210, 72), "บันทึกข้อความสำนักงาน", fontname="thai", fontsize=20)
    page.insert_text((56, 118), "ส่วนราชการ: ฝ่ายเทคโนโลยีสารสนเทศและเอกสารอิเล็กทรอนิกส์", fontname="thai", fontsize=13)
    page.insert_text((56, 142), "เรื่อง: ทดสอบการแปลงไฟล์ PDF เป็น Microsoft Word โดยฟอนต์ไม่เพี้ยน", fontname="thai", fontsize=13)
    page.insert_text(
        (56, 178),
        "เรียน ผู้อำนวยการสำนักงาน เพื่อให้การใช้งานเอกสารภาษาไทยมีสระและวรรณยุกต์ถูกต้อง",
        fontname="thai",
        fontsize=12,
    )

    # Draw a simple 2-column table
    x0, x1, x2 = 56, 330, 535
    rows = [
        ("รายการเอกสาร", "สถานะการทดสอบ"),
        ("หนังสือราชการภาษาไทย", "พร้อมใช้งาน"),
        ("รายงานสรุปประจำเดือน", "ตรวจสอบแล้ว"),
    ]
    y = 225
    row_h = 30
    for r_idx, (c1, c2) in enumerate(rows):
        rect1 = pymupdf.Rect(x0, y, x1, y + row_h)
        rect2 = pymupdf.Rect(x1, y, x2, y + row_h)
        page.draw_rect(rect1, color=(0.3, 0.3, 0.3), width=0.8)
        page.draw_rect(rect2, color=(0.3, 0.3, 0.3), width=0.8)
        page.insert_text((x0 + 8, y + 20), c1, fontname="thai", fontsize=12)
        page.insert_text((x1 + 8, y + 20), c2, fontname="thai", fontsize=12)
        y += row_h

    doc.save(str(pdf_path))
    doc.close()


def _create_scanned_thai_pdf(pdf_path: Path, font_path: Path) -> None:
    """Render Thai text to an image and embed it as an image-only scanned PDF."""
    img = Image.new("RGB", (1240, 1754), "white")
    draw = ImageDraw.Draw(img)
    font_title = ImageFont.truetype(str(font_path), 48)
    font_body = ImageFont.truetype(str(font_path), 36)

    draw.text((120, 140), "เอกสารสแกนทดสอบระบบ", fill="black", font=font_title)
    draw.text((120, 260), "สำนักงานพัฒนาเอกสารดิจิทัล ประเทศไทย", fill="black", font=font_body)
    draw.text((120, 340), "ทดสอบการอ่านข้อความภาษาไทยแบบ Offline OCR", fill="black", font=font_body)
    draw.text((120, 420), "Document Code: OFF-2026-001", fill="black", font=font_body)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    img_bytes = buf.getvalue()

    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=img_bytes)
    doc.save(str(pdf_path))
    doc.close()


def test_thai_normalizer() -> None:
    # 1) PUA glyphs -> standard Thai Unicode
    broken_pua = "ส\uf701ทธ\uf701ก\uf70aารท\uf713ดสอบ"
    rep = normalize_thai_text(broken_pua)
    assert rep.pua_fixed == 4, f"Expected 4 PUA fixes, got {rep.pua_fixed}"
    assert "\uf701" not in rep.text and "\uf70a" not in rep.text

    # 2) Double Sara E (เเ -> แ) and Sara Am (ํ + า -> ำ, ำ + ่ -> ่ + ำ)
    rep2 = normalize_thai_text("เเบบทดสอบค\u0e4d\u0e32น\u0e33\u0e48")
    assert rep2.text == "แบบทดสอบคำน่ำ", f"Got {rep2.text!r}"

    # 3) Tone before upper vowel (่ + ี -> ี + ่)
    rep3 = normalize_thai_text("ท\u0e48\u0e35")
    assert rep3.text == "ที่", f"Got {rep3.text!r}"

    # 4) PDF font name normalization
    assert normalize_pdf_font_name("BCDFEE+THSarabunNew-Bold") == "TH Sarabun New"
    assert normalize_pdf_font_name("XYZABC+THSarabunPSK") == "TH SarabunPSK"
    assert normalize_pdf_font_name("AngsanaNew-Italic") == "Angsana New"

    # 5) Encoding quality detector
    assert assess_text_quality("")["status"] == "scanned"
    assert assess_text_quality("สวัสดีประเทศไทย")["status"] == "clean"
    assert assess_text_quality("ทดสอบ\uf70a")["status"] == "needs_thai_fix"
    assert assess_text_quality("\ufffd\ufffd\ufffd\ufffd\ufffd")["status"] == "garbled"
    print("[PASS] test_thai_normalizer")


def test_offline_text_and_scanned_conversion() -> None:
    font_path = _find_thai_ttf()
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)

        # 1) Clean Thai PDF -> offline_auto + TH Sarabun New font policy
        clean_pdf = tmp / "thai_memo.pdf"
        clean_docx = tmp / "thai_memo.docx"
        _create_clean_thai_office_pdf(clean_pdf, font_path)

        diag = analyze_pdf(clean_pdf)
        assert diag.page_count == 1
        assert diag.has_thai_text is True
        assert diag.scanned_pages == 0

        res = convert_offline(
            clean_pdf,
            clean_docx,
            mode="offline_auto",
            font_policy="TH Sarabun New",
            fix_thai=True,
            diagnostic=diag,
        )
        assert clean_docx.exists() and clean_docx.stat().st_size > 2000
        assert res.cs_runs_fixed > 0

        # Verify DOCX XML contains Thai text and proper w:cs="TH Sarabun New"
        doc = Document(str(clean_docx))
        all_text = "\n".join(p.text for p in doc.paragraphs)
        for tbl in doc.tables:
            for row in tbl.rows:
                all_text += "\n" + " ".join(c.text for c in row.cells)
        assert "บันทึกข้อความสำนักงาน" in all_text, f"Missing Thai heading in: {all_text!r}"

        cs_fonts = [
            el.get(qn("w:cs"))
            for el in doc.element.body.iter(qn("w:rFonts"))
            if el.get(qn("w:cs"))
        ]
        assert "TH Sarabun New" in cs_fonts, f"Expected w:cs='TH Sarabun New', got {cs_fonts[:5]}"
        print(f"[PASS] test_offline_text_conversion (w:cs runs fixed={res.cs_runs_fixed})")

        # 2) Scanned Thai PDF -> offline_auto triggers Tesseract tha+eng OCR
        scanned_pdf = tmp / "scanned_thai.pdf"
        scanned_docx = tmp / "scanned_thai.docx"
        _create_scanned_thai_pdf(scanned_pdf, font_path)

        diag_scan = analyze_pdf(scanned_pdf)
        assert diag_scan.scanned_pages == 1, f"Expected scanned page, got {diag_scan}"

        res_scan = convert_offline(
            scanned_pdf,
            scanned_docx,
            mode="offline_auto",
            font_policy="TH Sarabun New",
            fix_thai=True,
            diagnostic=diag_scan,
        )
        assert scanned_docx.exists()
        assert res_scan.ocr_pages == [1]

        doc_scan = Document(str(scanned_docx))
        ocr_text = "\n".join(p.text for p in doc_scan.paragraphs)
        assert "OFF-2026-001" in ocr_text or "เอกสาร" in ocr_text or "ไทย" in ocr_text, (
            f"OCR output unexpectedly empty/mismatched: {ocr_text!r}"
        )
        print(f"[PASS] test_offline_ocr_conversion (OCR excerpt: {ocr_text.splitlines()[0]!r})")


def test_ai_renderer_schema() -> None:
    with tempfile.TemporaryDirectory() as tmpdir:
        out_docx = Path(tmpdir) / "ai_rendered.docx"
        pages = [
            ExtractedPageSpec(
                page_number=1,
                blocks=[
                    ContentBlockSpec(
                        kind="heading",
                        level=1,
                        alignment="center",
                        runs=[TextRunSpec(text="บันทึกข้อความ", bold=True)],
                    ),
                    ContentBlockSpec(
                        kind="paragraph",
                        alignment="left",
                        runs=[TextRunSpec(text="ทดสอบการสร้างตารางและข้อความภาษาไทยจาก AI JSON Schema")],
                    ),
                    ContentBlockSpec(
                        kind="table",
                        table_rows=[
                            TableRowSpec(cells=["ลำดับ", "รายการ", "จำนวนเงิน"], is_header=True),
                            TableRowSpec(cells=["1", "ค่าอุปกรณ์สำนักงาน", "3,500.00"]),
                        ],
                    ),
                ],
            )
        ]
        _render_extracted_pages_to_docx(
            pages, out_docx, font_name="TH Sarabun New", width_pt=595, height_pt=842, fix_thai=True
        )
        doc = Document(str(out_docx))
        assert len(doc.tables) == 1
        assert doc.tables[0].rows[1].cells[1].text == "ค่าอุปกรณ์สำนักงาน"
        cs_fonts = [
            el.get(qn("w:cs"))
            for el in doc.element.body.iter(qn("w:rFonts"))
            if el.get(qn("w:cs"))
        ]
        assert "TH Sarabun New" in cs_fonts
        print("[PASS] test_ai_renderer_schema")


def test_fastapi_endpoints() -> None:
    font_path = _find_thai_ttf()
    client = TestClient(app)

    # 1) /api/status
    r = client.get("/api/status")
    assert r.status_code == 200
    status = r.json()
    assert status["offline_ready"] is True
    assert status["tesseract"]["installed"] is True
    assert status["tesseract"]["thai_ready"] is True

    with tempfile.TemporaryDirectory() as tmpdir:
        pdf_path = Path(tmpdir) / "รายงานสำนักงาน.pdf"
        _create_clean_thai_office_pdf(pdf_path, font_path)
        pdf_bytes = pdf_path.read_bytes()

        # 2) /api/analyze
        r_an = client.post(
            "/api/analyze",
            files={"files": ("รายงานสำนักงาน.pdf", pdf_bytes, "application/pdf")},
        )
        assert r_an.status_code == 200, r_an.text
        assert r_an.json()["files"][0]["page_count"] == 1

        # 3) /api/convert (offline_auto)
        r_cv = client.post(
            "/api/convert",
            files={"files": ("รายงานสำนักงาน.pdf", pdf_bytes, "application/pdf")},
            data={"mode": "offline_auto", "font_policy": "TH Sarabun New", "fix_thai": "true"},
        )
        assert r_cv.status_code == 200, r_cv.text
        body = r_cv.json()
        job_id = body["job_id"]
        dl_url = body["results"][0]["download_url"]

        # 4) Download converted DOCX with UTF-8 Thai filename
        r_dl = client.get(dl_url)
        assert r_dl.status_code == 200
        assert r_dl.content[:2] == b"PK"  # Valid ZIP/DOCX container
        assert "UTF-8''" in r_dl.headers.get("content-disposition", "")

        # 5) Immediate purge
        r_del = client.delete(f"/api/jobs/{job_id}")
        assert r_del.status_code == 200
        assert r_del.json()["deleted"] is True
        assert client.get(dl_url).status_code == 404

        # 6) AI mode without API key returns clear 400 error (unless server has env key)
        if not status["ai_server_key_configured"]:
            r_ai = client.post(
                "/api/convert",
                files={"files": ("รายงานสำนักงาน.pdf", pdf_bytes, "application/pdf")},
                data={"mode": "ai_gemini", "font_policy": "TH Sarabun New", "fix_thai": "true"},
            )
            assert r_ai.status_code == 400

    print("[PASS] test_fastapi_endpoints")


def test_broken_thai_tounicode_cmap_repair() -> None:
    """
    Simulate the exact real-world Word/macOS Thai PDF bug where GSUB diacritics
    (์ ่ ้ ิ ั ็) are mapped in /ToUnicode to ASCII symbols (> V c W ^ ?),
    while real digits (ม.4, 0800000001) coexist in the same table.
    Tests BOTH glyph-name repair AND stripped-glyph-name Micro-OCR repair!
    """
    import re
    from unittest.mock import patch

    font_path = _find_thai_ttf()
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        clean_pdf = tmp / "clean_source.pdf"
        broken_pdf = tmp / "broken_cmap.pdf"
        out_docx_1 = tmp / "repaired_layer1.docx"
        out_docx_2 = tmp / "repaired_micro_ocr.docx"

        # 1) Generate a Thai table PDF with the exact words from a real office list
        doc = pymupdf.open()
        page = doc.new_page(width=595, height=842)
        page.insert_font(fontname="thai", fontfile=str(font_path))

        page.insert_text(
            (48, 72),
            "รายชื่อนักเรียนที่ประสงค์เข้าร่วมโครงการ สานฝันฉันอยากเป็นครู",
            fontname="thai",
            fontsize=15,
        )
        rows = [
            ("ที่", "ชื่อ-สกุล", "ชั้น", "หมายเลขโทรศัพท์", "โรงเรียน"),
            ("1", "นางสาวปิยธิดา ตัวอย่าง", "ม.4", "0800000001", "กาฬสินธุ์พิทยาสรรพ์"),
            ("2", "นางสาวลภาภัทร ทดสอบสิงห์", "ม.4", "0800000002", "แก่งนาจารย์พิทยาคม"),
            ("3", "นางสาวสุภัชชา แก้วทดสอบ", "ม.5", "0800000003", "คำม่วง"),
            ("4", "นายปัญญาวุธ ใจดี", "ม.4", "0800000004", "ร่องคำ"),
            ("5", "นายวุฒิกรณ์ ปิ่นทดสอบ", "ม.5", "0800000005", "รุ่งนภา"),
        ]
        xs = [40, 72, 225, 265, 375, 555]
        y = 110
        row_h = 28
        for row in rows:
            for c_idx, cell_txt in enumerate(row):
                rect = pymupdf.Rect(xs[c_idx], y, xs[c_idx + 1], y + row_h)
                page.draw_rect(rect, color=(0.3, 0.3, 0.3), width=0.7)
                page.insert_text((xs[c_idx] + 5, y + 19), cell_txt, fontname="thai", fontsize=11.5)
            y += row_h

        doc.save(str(clean_pdf))
        doc.close()

        # 2) Deliberately corrupt the PDF's /ToUnicode CMap (exact same pattern as user's broken PDF!)
        corrupt_map = {
            "\u0e4c": ">",  # ์ -> >
            "\u0e48": "V",  # ่ -> V
            "\u0e49": "c",  # ้ -> c
            "\u0e34": "W",  # ิ -> W
            "\u0e31": "^",  # ั -> ^
            "\u0e47": "?",  # ็ -> ?
        }
        doc2 = pymupdf.open(str(clean_pdf))
        for ftuple in doc2[0].get_fonts(full=True):
            xref = ftuple[0]
            obj = doc2.xref_object(xref, compressed=False) or ""
            m = re.search(r"/ToUnicode\s+(\d+)\s+0\s+R", obj)
            if not m:
                continue
            tu_xref = int(m.group(1))
            raw_cmap = doc2.xref_stream(tu_xref)
            parsed = _parse_tounicode_cmap(raw_cmap)
            corrupted = {cid: corrupt_map.get(u, u) for cid, u in parsed.items()}
            doc2.update_stream(tu_xref, _build_tounicode_cmap(corrupted, 4))
        doc2.save(str(broken_pdf))
        doc2.close()

        # Confirm the broken PDF really extracts corrupted ASCII text before repair!
        check_doc = pymupdf.open(str(broken_pdf))
        broken_text = check_doc[0].get_text("text")
        check_doc.close()
        assert "กาฬสWนธุ>พWทยาสรรพ>" in broken_text, f"Expected corrupted PDF text, got: {broken_text}"
        assert "แกVงนาจารย>พWทยาคม" in broken_text
        assert "คำมVวง" in broken_text

        # Confirm analyzer flags it as CMap-corrupted
        diag = analyze_pdf(broken_pdf)
        assert diag.cmap_corrupt_pages == 1, f"Analyzer missed CMap corruption: {diag}"

        # 3A) Test Full Offline Conversion (Layer 1 glyph names + CMap patch)
        res1 = convert_offline(
            broken_pdf, out_docx_1, mode="offline_auto", font_policy="TH Sarabun New", fix_thai=True
        )
        d1 = Document(str(out_docx_1))
        txt1 = "\n".join(p.text for p in d1.paragraphs)
        for tbl in d1.tables:
            for r in tbl.rows:
                txt1 += "\n" + " ".join(c.text for c in r.cells)
        for expected in (
            "ประสงค์เข้าร่วมโครงการ",
            "สานฝันฉันอยากเป็นครู",
            "หมายเลขโทรศัพท์",
            "กาฬสินธุ์พิทยาสรรพ์",
            "แก่งนาจารย์พิทยาคม",
            "ปิยธิดา",
            "คำม่วง",
            "แก้วทดสอบ",
            "ปัญญาวุธ",
            "ร่องคำ",
            "ปิ่นทดสอบ",
            "ม.4",
            "0800000001",
        ):
            assert expected in txt1, f"[Layer1] Missing '{expected}' in:\n{txt1}"
        print(f"[PASS] test_broken_cmap_layer1 (patched={res1.cmap_glyphs_repaired})")

        # 3B) Test WITH glyph names disabled (simulating macOS Quartz post format 3.0!)
        # Forces Layer 2 + Layer 3 Vector-Rendered Micro-OCR + Alignment to recover every mark!
        with patch("app.converter.pdf_cmap_repair.glyph_name_to_thai_char", return_value=None):
            res2 = convert_offline(
                broken_pdf, out_docx_2, mode="offline_auto", font_policy="TH Sarabun New", fix_thai=True
            )
        d2 = Document(str(out_docx_2))
        txt2 = "\n".join(p.text for p in d2.paragraphs)
        for tbl in d2.tables:
            for r in tbl.rows:
                txt2 += "\n" + " ".join(c.text for c in r.cells)
        for expected in (
            "ประสงค์เข้าร่วมโครงการ",
            "สานฝันฉันอยากเป็นครู",
            "หมายเลขโทรศัพท์",
            "กาฬสินธุ์พิทยาสรรพ์",
            "แก่งนาจารย์พิทยาคม",
            "ปิยธิดา",
            "คำม่วง",
            "แก้วทดสอบ",
            "ปัญญาวุธ",
            "ร่องคำ",
            "ปิ่นทดสอบ",
            "ม.4",
            "0800000001",
        ):
            assert expected in txt2, f"[Micro-OCR] Missing '{expected}' in:\n{txt2}"
        print(f"[PASS] test_broken_cmap_micro_ocr (patched={res2.cmap_glyphs_repaired}, samples={res2.cmap_sample_fixes[:3]})")


def test_empty_font_docx_contextual_repair() -> None:
    """
    Reproduce the exact user PDF scenario where pdf2docx emits empty font names (w:ascii=''),
    no /ToUnicode patch was possible, and Heading/Header/Body use different ASCII symbols
    (4 6 7 = ? : > V W ^ b c d) alongside real numbers (ม.4, 0800000001).
    """
    from app.converter.docx_postprocessor import postprocess_docx
    from docx.oxml import OxmlElement

    with tempfile.TemporaryDirectory() as tmpdir:
        p = Path(tmpdir) / "empty_font_doc.docx"
        doc = Document()
        para = doc.add_paragraph()
        r = para.add_run('รายชื่อนักเรียนที่ประสงค4เข6าร7วมโครงการ “สานฝ=นฉันอยากเป?นครู” กาฬสินธุ4 ร7วมกับ มหาวิทยาลัยกาฬสินธุ4')
        r.bold = True
        rPr = r._r.get_or_add_rPr()
        rf = OxmlElement("w:rFonts")
        rf.set(qn("w:ascii"), "")
        rf.set(qn("w:hAnsi"), "")
        rPr.append(rf)

        tbl = doc.add_table(rows=4, cols=5)
        rows_data = [
            ["ที่", "ชื่อ-สกุล", "ชั้น", "หมายเลขโทรศัพท:", "โรงเรียน"],
            ["1", "นางสาวปWยธิดา ตัวอย่าง", "ม.4", "0800000001", "กาฬสินธุ>พิทยาสรรพ>"],
            ["2", "นางสาวสุภัชชา แกcวทดสอบ", "ม.5", "0800000002", "แกVงนาจารย>พิทยาคม"],
            ["3", "นายวุฒิกรณ> ปWdนทดสอบ ตbะ ป^ญญาวุธ", "ม.6", "0800000003", "คำมVวง"],
        ]
        for r_idx, row_vals in enumerate(rows_data):
            for c_idx, val in enumerate(row_vals):
                cell_r = tbl.rows[r_idx].cells[c_idx].paragraphs[0].add_run(val)
                if r_idx == 0:
                    cell_r.bold = True
                crPr = cell_r._r.get_or_add_rPr()
                crf = OxmlElement("w:rFonts")
                crf.set(qn("w:ascii"), "")
                crf.set(qn("w:hAnsi"), "")
                crPr.append(crf)
        doc.save(str(p))

        global_rules = {
            "4": "์", "6": "้", "7": "่", "=": "ั", "?": "็",
            ":": "์", ">": "์", "V": "่", "W": "ิ", "^": "ั", "b": "๊", "c": "้", "d": "่",
        }
        stats = postprocess_docx(p, font_policy="keep", fix_thai=True, global_rules=global_rules)
        assert stats.contextual_cmap_fixed >= 18

        fixed = Document(str(p))
        heading_txt = fixed.paragraphs[0].text
        assert heading_txt == 'รายชื่อนักเรียนที่ประสงค์เข้าร่วมโครงการ “สานฝันฉันอยากเป็นครู” กาฬสินธุ์ ร่วมกับ มหาวิทยาลัยกาฬสินธุ์', heading_txt
        assert fixed.tables[0].rows[0].cells[3].text == "หมายเลขโทรศัพท์"
        assert fixed.tables[0].rows[1].cells[1].text == "นางสาวปิยธิดา ตัวอย่าง"
        assert fixed.tables[0].rows[1].cells[2].text == "ม.4"
        assert fixed.tables[0].rows[1].cells[3].text == "0800000001"
        assert fixed.tables[0].rows[1].cells[4].text == "กาฬสินธุ์พิทยาสรรพ์"
        assert fixed.tables[0].rows[2].cells[1].text == "นางสาวสุภัชชา แก้วทดสอบ"
        assert fixed.tables[0].rows[2].cells[4].text == "แก่งนาจารย์พิทยาคม"
        assert fixed.tables[0].rows[3].cells[1].text == "นายวุฒิกรณ์ ปิ่นทดสอบ ต๊ะ ปัญญาวุธ"
        assert fixed.tables[0].rows[3].cells[4].text == "คำม่วง"

        # Verify empty font '' was upgraded to TH Sarabun New w:cs
        cs_fonts = [el.get(qn("w:cs")) for el in fixed.element.body.iter(qn("w:rFonts")) if el.get(qn("w:cs"))]
        assert "TH Sarabun New" in cs_fonts
        print(f"[PASS] test_empty_font_docx_contextual_repair (fixes={stats.contextual_cmap_fixed})")


if __name__ == "__main__":
    test_thai_normalizer()
    test_offline_text_and_scanned_conversion()
    test_broken_thai_tounicode_cmap_repair()
    test_empty_font_docx_contextual_repair()
    test_ai_renderer_schema()
    test_fastapi_endpoints()
    print("\nALL TESTS PASSED SUCCESSFULLY!")
