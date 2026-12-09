"""Post-process generated DOCX files to repair Thai typography and Word Complex Script (w:cs) fonts."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .thai_normalizer import normalize_pdf_font_name, normalize_thai_text

THAI_COMBINING_MARKS = set(
    "\u0e31\u0e34\u0e35\u0e36\u0e37\u0e38\u0e39\u0e3a"
    "\u0e47\u0e48\u0e49\u0e4a\u0e4b\u0e4c\u0e4d\u0e4e"
    "\uf701\uf702\uf703\uf704\uf705\uf706\uf707\uf708\uf709"
    "\uf70a\uf70b\uf70c\uf70d\uf70e\uf710\uf711\uf712\uf713"
    "\uf714\uf715\uf716\uf717\uf718\uf719\uf71a"
)


@dataclass
class DocxPostProcessStats:
    pua_fixed: int = 0
    order_fixed: int = 0
    sara_am_fixed: int = 0
    double_sara_e_fixed: int = 0
    split_marks_rejoined: int = 0
    contextual_cmap_fixed: int = 0
    fonts_mapped: dict[str, str] = field(default_factory=dict)
    cs_runs_fixed: int = 0

    @property
    def total_thai_fixes(self) -> int:
        return (
            self.pua_fixed
            + self.order_fixed
            + self.sara_am_fixed
            + self.double_sara_e_fixed
            + self.split_marks_rejoined
            + self.contextual_cmap_fixed
        )


def set_run_fonts_xml(rPr: OxmlElement, font_name: str) -> None:
    """
    Set ascii, hAnsi, cs (Complex Script — required for Thai in MS Word!), and eastAsia
    on a <w:rPr> element, and synchronize <w:szCs> with <w:sz>.
    """
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)

    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    # Remove theme font overrides so Word never falls back to Calibri/Cordia theme defaults
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if qn(theme_attr) in rFonts.attrib:
            del rFonts.attrib[qn(theme_attr)]

    # Sync Complex Script font size (<w:szCs>) with Latin font size (<w:sz>)
    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        val = sz.get(qn("w:val"))
        if val:
            szCs = rPr.find(qn("w:szCs"))
            if szCs is None:
                szCs = OxmlElement("w:szCs")
                rPr.append(szCs)
            szCs.set(qn("w:val"), val)


def _get_run_current_font(rPr: OxmlElement | None) -> str | None:
    if rPr is None:
        return None
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return None
    for attr in ("w:cs", "w:ascii", "w:hAnsi"):
        val = rFonts.get(qn(attr))
        if val:
            return val
    return None


def _rejoin_split_thai_runs(p_elem: OxmlElement, stats: DocxPostProcessStats) -> None:
    """
    PDF-to-DOCX converters frequently split a Thai consonant and its combining vowel/tone mark
    into two separate <w:r> elements, causing floating tone marks ('สระลอย') in Microsoft Word.
    Pull leading combining marks back into the preceding text run.
    """
    runs = list(p_elem.findall(qn("w:r")))
    prev_t: OxmlElement | None = None

    for r in runs:
        t_elems = r.findall(qn("w:t"))
        if not t_elems:
            # Non-text run (drawing, break, tab) breaks adjacency
            prev_t = None
            continue

        first_t = t_elems[0]
        txt = first_t.text or ""
        if prev_t is not None and txt and txt[0] in THAI_COMBINING_MARKS:
            idx = 0
            while idx < len(txt) and txt[idx] in THAI_COMBINING_MARKS:
                idx += 1
            moved = txt[:idx]
            prev_t.text = (prev_t.text or "") + moved
            prev_t.set(qn("xml:space"), "preserve")
            first_t.text = txt[idx:]
            if first_t.text:
                first_t.set(qn("xml:space"), "preserve")
            stats.split_marks_rejoined += len(moved)

        last_t = t_elems[-1]
        if last_t.text:
            prev_t = last_t


def _get_run_size_pt(rPr: OxmlElement | None) -> float:
    if rPr is None:
        return 0.0
    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        val = sz.get(qn("w:val"))
        if val and val.isdigit():
            return int(val) / 2.0
    return 0.0


def _lookup_font_rules(
    current_font: str | None,
    size_pt: float,
    is_bold: bool,
    contextual_rules: dict[str, dict[str, str]] | None,
    style_rules: dict[str, dict[str, str]] | None = None,
    global_rules: dict[str, str] | None = None,
) -> dict[str, str]:
    """
    Match a DOCX run against CMap repair rules in strict priority order:
    1) Exact/canonical font name (contextual_rules)
    2) Run size + bold style key (style_rules — works even when pdf2docx emits empty font '')
    3) Document-wide fallback (global_rules)
    """
    merged: dict[str, str] = {}
    if global_rules:
        merged.update(global_rules)

    # Layer 2: style_rules override global_rules if same size+bold exists
    if style_rules and size_pt > 0:
        skey = f"{round(size_pt * 2) / 2:.1f}|{1 if is_bold else 0}"
        if skey in style_rules:
            merged.update(style_rules[skey])
        else:
            # Allow ±0.5pt rounding difference between PyMuPDF and pdf2docx
            for delta in (-0.5, 0.5, -1.0, 1.0):
                alt = f"{round((size_pt + delta) * 2) / 2:.1f}|{1 if is_bold else 0}"
                if alt in style_rules:
                    merged.update(style_rules[alt])
                    break

    # Layer 1: font-name match overrides both
    if contextual_rules and current_font:
        if current_font in contextual_rules:
            merged.update(contextual_rules[current_font])
            return merged
        stripped = current_font.split("+", 1)[1] if "+" in current_font else current_font
        if stripped in contextual_rules:
            merged.update(contextual_rules[stripped])
            return merged

        import re
        canon_run = re.sub(r"[^a-z0-9]", "", stripped.lower())
        for k, rules in contextual_rules.items():
            ks = k.split("+", 1)[1] if "+" in k else k
            if re.sub(r"[^a-z0-9]", "", ks.lower()) == canon_run:
                merged.update(rules)
                return merged

        norm_run = (normalize_pdf_font_name(current_font) or current_font).lower()
        for k, rules in contextual_rules.items():
            k_bold = "bold" in k.lower()
            k_norm = (normalize_pdf_font_name(k) or k).lower()
            if k_norm == norm_run and k_bold == is_bold:
                merged.update(rules)

    return merged


def _apply_contextual_thai_fix(text: str, rules: dict[str, str], prev_char: str) -> tuple[str, int]:
    """
    Replace corrupted ASCII diacritics ONLY when immediately preceded by a Thai consonant/vowel.
    Never touches standalone numbers (e.g. phone numbers '0800000001', 'ม.4') or English text.
    """
    if not text or not rules:
        return text, 0
    out_chars: list[str] = []
    fixes = 0
    last_ch = prev_char
    n = len(text)
    for idx, ch in enumerate(text):
        if ch in rules and last_ch and ("\u0e01" <= last_ch <= "\u0e4e"):
            # Guard legitimate multi-digit sequences like 'ปี2569'
            if ch.isdigit() and idx + 1 < n and text[idx + 1].isdigit():
                out_chars.append(ch)
                last_ch = ch
                continue
            # Guard legitimate Thai label colon like 'เรื่อง:'
            if ch == ":" and (idx + 1 == n or text[idx + 1].isspace()):
                prefix = "".join(out_chars).rsplit(None, 1)[-1] if out_chars else ""
                if prefix in {
                    "เรื่อง", "วันที่", "ส่วนราชการ", "ที่", "เรียน", "หมายเหตุ",
                    "หน่วยงาน", "ชื่อ", "สกุล", "โทร", "โทรศัพท์", "อีเมล", "ที่อยู่", "รหัส",
                }:
                    out_chars.append(ch)
                    last_ch = ch
                    continue
            rep = rules[ch]
            out_chars.append(rep)
            last_ch = rep
            fixes += 1
        else:
            out_chars.append(ch)
            last_ch = ch
    return "".join(out_chars), fixes


def _process_paragraph_element(
    p_elem: OxmlElement,
    font_policy: str,
    fix_thai: bool,
    stats: DocxPostProcessStats,
    contextual_rules: dict[str, dict[str, str]] | None = None,
    style_rules: dict[str, dict[str, str]] | None = None,
    global_rules: dict[str, str] | None = None,
) -> None:
    if fix_thai:
        _rejoin_split_thai_runs(p_elem, stats)

    prev_para_char = ""
    for r in p_elem.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        current_font = _get_run_current_font(rPr)
        is_bold = rPr is not None and rPr.find(qn("w:b")) is not None
        size_pt = _get_run_size_pt(rPr)
        run_rules = _lookup_font_rules(
            current_font, size_pt, is_bold, contextual_rules, style_rules, global_rules
        )

        # 1) Apply contextual CMap safety-net fixes & normalize Thai text inside every <w:t>
        if fix_thai:
            for t in r.findall(qn("w:t")):
                if t.text:
                    txt = t.text
                    if run_rules:
                        txt, c_fixes = _apply_contextual_thai_fix(txt, run_rules, prev_para_char)
                        stats.contextual_cmap_fixed += c_fixes
                    rep = normalize_thai_text(txt)
                    if rep.total_fixes > 0 or rep.text != t.text:
                        t.text = rep.text
                        t.set(qn("xml:space"), "preserve")
                        stats.pua_fixed += rep.pua_fixed
                        stats.order_fixed += rep.order_fixed
                        stats.sara_am_fixed += rep.sara_am_fixed
                        stats.double_sara_e_fixed += rep.double_sara_e_fixed
                    if t.text:
                        prev_para_char = t.text[-1]

        # 2) Fix font mapping and Word Complex Script (w:cs) font properties
        if font_policy and font_policy != "keep":
            target_font = font_policy
        else:
            cleaned = normalize_pdf_font_name(current_font) or current_font
            # If pdf2docx emitted an empty font name '' on Thai text, provide TH Sarabun New
            # so Microsoft Word never falls back to a broken blank font entry!
            if not cleaned:
                run_text = "".join(t.text or "" for t in r.findall(qn("w:t")))
                if any("\u0e00" <= ch <= "\u0e7f" for ch in run_text):
                    cleaned = "TH Sarabun New"
            target_font = cleaned

        if target_font:
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            set_run_fonts_xml(rPr, target_font)
            stats.cs_runs_fixed += 1
            if current_font and current_font != target_font:
                stats.fonts_mapped[current_font] = target_font
            elif not current_font:
                stats.fonts_mapped["(ไม่ระบุใน PDF)"] = target_font


def _set_document_default_font(doc: Document, font_name: str) -> None:
    """Update document-level Normal style and docDefaults so newly typed Thai text uses the target font."""
    styles_elem = doc.styles.element
    doc_defaults = styles_elem.find(qn("w:docDefaults"))
    if doc_defaults is not None:
        rPrDefault = doc_defaults.find(qn("w:rPrDefault"))
        if rPrDefault is not None:
            rPr = rPrDefault.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                rPrDefault.append(rPr)
            set_run_fonts_xml(rPr, font_name)

    try:
        normal_style = doc.styles["Normal"]
        rPr = normal_style.element.get_or_add_rPr()
        set_run_fonts_xml(rPr, font_name)
    except KeyError:
        pass


def postprocess_docx(
    docx_path: Path,
    font_policy: str = "keep",
    fix_thai: bool = True,
    contextual_rules: dict[str, dict[str, str]] | None = None,
    style_rules: dict[str, dict[str, str]] | None = None,
    global_rules: dict[str, str] | None = None,
) -> DocxPostProcessStats:
    """
    Open a DOCX file, repair Thai text (PUA, tone order, split marks) across body, tables,
    headers, footers, and text boxes, and apply proper MS Word Complex Script font bindings.
    """
    doc = Document(str(docx_path))
    stats = DocxPostProcessStats()

    # Walk EVERY <w:p> in body (covers normal paragraphs, nested tables, and text boxes!)
    for p_elem in doc.element.body.iter(qn("w:p")):
        _process_paragraph_element(
            p_elem, font_policy, fix_thai, stats, contextual_rules, style_rules, global_rules
        )

    # Walk headers & footers in all sections
    for section in doc.sections:
        for part in (
            section.header,
            section.first_page_header,
            section.even_page_header,
            section.footer,
            section.first_page_footer,
            section.even_page_footer,
        ):
            if part is not None and part._element is not None:
                for p_elem in part._element.iter(qn("w:p")):
                    _process_paragraph_element(
                        p_elem, font_policy, fix_thai, stats, contextual_rules, style_rules, global_rules
                    )

    if font_policy and font_policy != "keep":
        _set_document_default_font(doc, font_policy)
    else:
        # Ensure Normal style has a sensible Thai fallback if none specified
        try:
            normal_style = doc.styles["Normal"]
            rPr = normal_style.element.get_or_add_rPr()
            existing = _get_run_current_font(rPr)
            if existing:
                cleaned = normalize_pdf_font_name(existing) or existing
                set_run_fonts_xml(rPr, cleaned)
        except KeyError:
            pass

    doc.save(str(docx_path))
    return stats
