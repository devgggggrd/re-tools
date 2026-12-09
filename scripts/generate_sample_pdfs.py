"""Generate sample Thai PDFs (text memo + scanned document) for quick testing in the OfficeDoc Web UI."""

from __future__ import annotations

import io
from pathlib import Path
import pymupdf
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
SAMPLES_DIR = ROOT / "sample_pdfs"


def _find_thai_font() -> Path:
    candidates = [
        Path.home() / "Library/Fonts/Kanit-Regular.ttf",
        Path("/Library/Fonts/Kanit-Regular.ttf"),
        Path("/System/Library/Fonts/ThonburiUI.ttc"),
        Path("/System/Library/Fonts/Supplemental/Thonburi.ttc"),
    ]
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError("ไม่พบฟอนต์ภาษาไทยในเครื่องสำหรับสร้างไฟล์ตัวอย่าง")


def main() -> None:
    SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    font_path = _find_thai_font()

    # 1) Text PDF with Thai memo + table
    memo_path = SAMPLES_DIR / "ตัวอย่าง_บันทึกข้อความ.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_font(fontname="thai", fontfile=str(font_path))

    page.insert_text((215, 72), "บันทึกข้อความ", fontname="thai", fontsize=22)
    page.insert_text((56, 118), "ส่วนราชการ: ฝ่ายธุรการและเทคโนโลยีสารสนเทศ สำนักงานกลาง", fontname="thai", fontsize=13)
    page.insert_text((56, 142), "ที่: สนง. 0104/2569   วันที่: 9 ธันวาคม 2569", fontname="thai", fontsize=13)
    page.insert_text((56, 168), "เรื่อง: ขอความอนุเคราะห์ทดสอบระบบแปลงไฟล์ PDF เป็น Microsoft Word", fontname="thai", fontsize=13)
    page.insert_text((56, 206), "เรียน ผู้อำนวยการสำนักงาน", fontname="thai", fontsize=13)
    page.insert_text(
        (84, 234),
        "ฝ่ายเทคโนโลยีสารสนเทศได้จัดทำเว็บแอปแปลงไฟล์ PDF เป็น Word เพื่อใช้งานภายในสำนักงาน",
        fontname="thai",
        fontsize=12.5,
    )
    page.insert_text(
        (56, 256),
        "รองรับทั้งการทำงานแบบ Offline 100% และการเสริมด้วย AI API พร้อมระบบแก้สระลอยและฟอนต์ไทย",
        fontname="thai",
        fontsize=12.5,
    )

    # Table
    x0, x1, x2 = 56, 350, 535
    rows = [
        ("รายการทดสอบ", "ผลที่คาดหวัง"),
        ("1. ข้อความภาษาไทย (สระ/วรรณยุกต์)", "แสดงผลถูกต้อง ไม่มีสระลอย"),
        ("2. ตารางและโครงสร้างหน้ากระดาษ", "แก้ไขใน Word ได้ทันที"),
        ("3. เอกสารสแกนภาษาไทย", "อ่านด้วย Offline OCR หรือ AI"),
    ]
    y = 295
    row_h = 30
    for c1, c2 in rows:
        page.draw_rect(pymupdf.Rect(x0, y, x1, y + row_h), color=(0.35, 0.35, 0.35), width=0.8)
        page.draw_rect(pymupdf.Rect(x1, y, x2, y + row_h), color=(0.35, 0.35, 0.35), width=0.8)
        page.insert_text((x0 + 8, y + 20), c1, fontname="thai", fontsize=12)
        page.insert_text((x1 + 8, y + 20), c2, fontname="thai", fontsize=12)
        y += row_h

    doc.save(str(memo_path))
    doc.close()

    # 2) Scanned image-only Thai PDF
    scanned_path = SAMPLES_DIR / "ตัวอย่าง_เอกสารสแกน.pdf"
    img = Image.new("RGB", (1240, 1754), "white")
    draw = ImageDraw.Draw(img)
    f_title = ImageFont.truetype(str(font_path), 48)
    f_body = ImageFont.truetype(str(font_path), 34)
    draw.text((120, 140), "เอกสารสแกนทดสอบระบบ OfficeDoc", fill="black", font=f_title)
    draw.text((120, 260), "หน่วยงาน: สำนักงานบริหารงานทั่วไป", fill="black", font=f_body)
    draw.text((120, 330), "เอกสารฉบับนี้เป็นภาพสแกน (ไม่มี Text Layer)", fill="black", font=f_body)
    draw.text((120, 400), "ใช้ทดสอบโหมด Offline OCR และโหมด AI Gemini", fill="black", font=f_body)
    draw.text((120, 470), "รหัสอ้างอิงเอกสาร: DOC-2026-009", fill="black", font=f_body)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    doc2 = pymupdf.open()
    page2 = doc2.new_page(width=595, height=842)
    page2.insert_image(page2.rect, stream=buf.getvalue())
    doc2.save(str(scanned_path))
    doc2.close()

    print(f"Created sample PDFs in {SAMPLES_DIR}:")
    print(f" - {memo_path.name}")
    print(f" - {scanned_path.name}")


if __name__ == "__main__":
    main()
