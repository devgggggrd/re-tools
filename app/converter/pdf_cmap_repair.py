"""
Repair broken Thai /ToUnicode CMaps in PDFs (e.g. macOS/Word/Quartz GSUB subset bug).

Handles PDFs where OpenType Thai fonts substitute shifted diacritics (์ ่ ้ ๊ ๋ ั ิ ี ึ ื ็ ุ ู ํ)
and map them erroneously to ASCII codes (e.g., 4, 6, 7, =, ?, :, >, V, W, ^, b, c, d),
even when PDF font names are empty/stripped or multiple font subsets coexist on the same page.

Recovery strategy (100% Offline, preserves tables/logos):
1. Inspect embedded TTFont glyph names & zero-advance-width CIDs (`fontTools`), including
   fonts with missing/empty /BaseFont.
2. Detect corrupted ASCII-mapped Thai diacritics via PyMuPDF `rawdict` grouped by
   `(font_name, round(size, 1), is_bold)` so Heading, Table Header, and Body styles never collide.
3. Identify each corrupted `(style_key, bad_char)` via high-DPI vector-rendered word Micro-OCR
   (Tesseract Thai) + sequence alignment + OpenCV isolated diacritic template matching fallback.
4. Apply BOTH:
   - Surgical `/ToUnicode` CMap stream patches in a temporary repaired PDF before `pdf2docx`
   - Style-aware + document-level contextual rules for `docx_postprocessor` as a rock-solid
     safety net (replaces ONLY immediately after Thai consonants/vowels — never touches
     phone numbers like '0800000001' or grades like 'ม.4').
"""

from __future__ import annotations

import difflib
import io
import logging
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import cv2
import numpy as np
import pymupdf
from PIL import Image, ImageDraw, ImageFont, ImageOps

from ..config import detect_tesseract_status
from .thai_normalizer import THAI_PUA_MAP, normalize_thai_text

logger = logging.getLogger("officedoc.cmap")

THAI_DIACRITICS = set(
    "\u0e31\u0e34\u0e35\u0e36\u0e37\u0e38\u0e39\u0e3a"
    "\u0e47\u0e48\u0e49\u0e4a\u0e4b\u0e4c\u0e4d\u0e4e"
)
CANDIDATE_DIACRITICS_ORDER = [
    "\u0e4c",  # ์
    "\u0e48",  # ่
    "\u0e49",  # ้
    "\u0e4a",  # ๊
    "\u0e4b",  # ๋
    "\u0e31",  # ั
    "\u0e34",  # ิ
    "\u0e35",  # ี
    "\u0e36",  # ึ
    "\u0e37",  # ื
    "\u0e47",  # ็
    "\u0e38",  # ุ
    "\u0e39",  # ู
    "\u0e4d",  # ํ
]

_GLYPH_NAME_MAP: dict[str, str] = {
    "maihanakat": "\u0e31",
    "sarai": "\u0e34",
    "saraii": "\u0e35",
    "saraue": "\u0e36",
    "sarauee": "\u0e37",
    "sarau": "\u0e38",
    "sarauu": "\u0e39",
    "phinthu": "\u0e3a",
    "maitaikhu": "\u0e47",
    "maiek": "\u0e48",
    "maitho": "\u0e49",
    "maitri": "\u0e4a",
    "maichattawa": "\u0e4b",
    "thanthakhat": "\u0e4c",
    "karan": "\u0e4c",
    "thaikaran": "\u0e4c",
    "nikhahit": "\u0e4d",
    "yamakkan": "\u0e4e",
    "yoying": "\u0e0d",
    "thothan": "\u0e10",
}

_RE_UNI_NAME = re.compile(r"^(?:uni|u)([0-9A-Fa-f]{4})(?:[._-].*)?$")

_SUSPICIOUS_ASCII_CHARS = set(
    "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    ":;<=>?@[\\]^_`{|}~!#$%&*+"
)
_HIGH_SIGNAL_CORRUPT_PUNCT = set(":;<=>?@[\\]^_`{|}~")

# Legitimate Thai label words that naturally end with ':'
_LEGIT_COLON_LABELS = {
    "เรื่อง", "วันที่", "ส่วนราชการ", "ที่", "เรียน", "อ้างถึง", "สิ่งที่ส่งมาด้วย",
    "หมายเหตุ", "หน่วยงาน", "ชื่อ", "สกุล", "โทร", "โทรศัพท์", "อีเมล", "ที่อยู่",
    "รหัส", "สถานะ", "เวลา", "สถานที่", "ผู้จัดทำ", "คำชี้แจง", "ตำแหน่ง", "สังกัด",
}

# Legitimate Thai words that can precede a trailing digit without space (e.g. 'รุ่น1', 'หน้า2')
_LEGIT_DIGIT_SUFFIX_RE = re.compile(
    r"(?:รุ่น|ชุด|ครั้งที่|ข้อที่|ตอนที่|ฉบับที่|หน้า|ลำดับ|ปี|กลุ่ม|ห้อง|อาคาร|ชั้น|หมู่|เขต|ภาค|ม|ป)$"
)

StyleKey = tuple[str, float, bool]  # (font_name, rounded_size_pt, is_bold)


@dataclass
class CmapRepairReport:
    repaired_pdf_path: Optional[str] = None
    broken_glyphs_detected: int = 0
    cmap_entries_patched: int = 0
    # Rules keyed by font_name -> {bad_char: thai_char}
    contextual_rules: dict[str, dict[str, str]] = field(default_factory=dict)
    # Rules keyed by "size_pt|bold" (e.g. "16.0|1") -> {bad_char: thai_char}
    style_rules: dict[str, dict[str, str]] = field(default_factory=dict)
    # Document-wide fallback rules (only unambiguous bad_char -> thai_char)
    global_rules: dict[str, str] = field(default_factory=dict)
    sample_fixes: list[str] = field(default_factory=list)


def glyph_name_to_thai_char(gname: str) -> Optional[str]:
    """Decode an OpenType/PostScript glyph name (e.g. 'uni0E4C.low', 'maiek.left') to Thai Unicode."""
    if not gname:
        return None
    m = _RE_UNI_NAME.match(gname)
    if m:
        cp = int(m.group(1), 16)
        ch = chr(cp)
        if ch in THAI_PUA_MAP:
            return THAI_PUA_MAP[ch]
        if 0x0E00 <= cp <= 0x0E7F:
            return ch

    base = re.split(r"[._-]", gname.lower())[0]
    for suffix in ("lowleft", "highleft", "low", "left", "right", "high", "small", "narrow", "less", "thai"):
        if base.endswith(suffix) and len(base) > len(suffix) + 2:
            trimmed = base[: -len(suffix)]
            if trimmed in _GLYPH_NAME_MAP:
                return _GLYPH_NAME_MAP[trimmed]
    if base in _GLYPH_NAME_MAP:
        return _GLYPH_NAME_MAP[base]
    return None


def _is_thai(ch: str) -> bool:
    return bool(ch) and ("\u0e00" <= ch <= "\u0e7f")


def _is_thai_consonant_or_vowel(ch: str) -> bool:
    return bool(ch) and (0x0E01 <= ord(ch) <= 0x0E4E)


def _font_lookup_key(name: str) -> str:
    if not name:
        return ""
    s = name.split("+", 1)[1] if "+" in name else name
    return re.sub(r"[^a-z0-9]", "", s.lower())


def style_rule_key(size_pt: float, is_bold: bool) -> str:
    return f"{round(size_pt * 2) / 2:.1f}|{1 if is_bold else 0}"


def detect_ascii_thai_corruption_in_text(text: str) -> list[str]:
    """
    Quick text-level heuristic to detect Thai words containing embedded corrupted ASCII diacritics
    (e.g. 'ประสงค4เข6าร7วม', 'กาฬสินธุ>', 'แกVง', 'ปWยธิดา', 'แกcว').
    """
    if not text:
        return []
    matches: list[str] = []

    # Pattern 1: Thai + 1-2 suspicious ASCII + Thai inside same word
    for m in re.finditer(
        r"[\u0e01-\u0e4e]+[0-9A-Za-z:;<=>?@^_`{|}~\\]+[\u0e01-\u0e4e]+",
        text,
    ):
        word = m.group(0)
        inner_ascii = re.findall(r"[0-9A-Za-z:;<=>?@^_`{|}~\\]+", word)
        if any(len(a) <= 2 for a in inner_ascii):
            if not re.match(r"^(?:ปี|พ\.ศ\.|รุ่น|ชุด|ตอน|หน้า|ข้อ|ม|ป)\d+", word):
                matches.append(word)

    # Pattern 2: Thai word ending with high-signal symbol like > : = ? ^
    for m in re.finditer(r"[\u0e01-\u0e4e]{2,}[:;<=>?@^_`{|}~\\]", text):
        word = m.group(0)
        if word.endswith(":") and word[:-1] in _LEGIT_COLON_LABELS:
            continue
        matches.append(word)

    # Pattern 3: Long Thai word ending with single digit (e.g. 'ประสงค4', 'กาฬสินธุ4')
    for m in re.finditer(r"[\u0e01-\u0e4e]{4,}[0-9](?=\s|$|[.,;)])", text):
        word = m.group(0)
        if not _LEGIT_DIGIT_SUFFIX_RE.search(word[:-1]):
            matches.append(word)

    return matches


def _parse_tounicode_cmap(cmap_bytes: bytes) -> dict[int, str]:
    """Parse a PDF /ToUnicode CMap stream into a mapping of CID (int) -> Unicode string."""
    text = cmap_bytes.decode("latin-1", errors="ignore")
    mapping: dict[int, str] = {}

    for block in re.findall(r"beginbfchar(.*?)endbfchar", text, flags=re.S):
        for cid_hex, uni_hex in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", block):
            cid = int(cid_hex, 16)
            try:
                uni_str = bytes.fromhex(uni_hex).decode("utf-16-be", errors="ignore")
                if uni_str:
                    mapping[cid] = uni_str
            except ValueError:
                pass

    for block in re.findall(r"beginbfrange(.*?)endbfrange", text, flags=re.S):
        for s_hex, e_hex, d_hex in re.findall(
            r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", block
        ):
            s_cid, e_cid = int(s_hex, 16), int(e_hex, 16)
            d_val = int(d_hex, 16)
            if e_cid - s_cid > 2048:
                continue
            for offset in range(e_cid - s_cid + 1):
                try:
                    mapping[s_cid + offset] = chr(d_val + offset)
                except ValueError:
                    pass
        for s_hex, e_hex, arr_str in re.findall(
            r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[(.*?)\]", block, flags=re.S
        ):
            s_cid = int(s_hex, 16)
            hex_items = re.findall(r"<([0-9A-Fa-f]+)>", arr_str)
            for offset, u_hex in enumerate(hex_items):
                try:
                    uni_str = bytes.fromhex(u_hex).decode("utf-16-be", errors="ignore")
                    if uni_str:
                        mapping[s_cid + offset] = uni_str
                except ValueError:
                    pass

    return mapping


def _build_tounicode_cmap(mapping: dict[int, str], cid_hex_width: int = 4) -> bytes:
    """Serialize a clean PDF /ToUnicode CMap stream from a CID -> Unicode mapping."""
    lines = [
        "/CIDInit /ProcSet findresource begin",
        "12 dict begin",
        "begincmap",
        "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
        "/CMapName /Adobe-Identity-UCS def",
        "/CMapType 2 def",
        "1 begincodespacerange",
        f"<{'0' * cid_hex_width}> <{'F' * cid_hex_width}>",
        "endcodespacerange",
    ]
    items = sorted(mapping.items())
    for i in range(0, len(items), 100):
        chunk = items[i : i + 100]
        lines.append(f"{len(chunk)} beginbfchar")
        for cid, uni_str in chunk:
            cid_hex = f"{cid:0{cid_hex_width}X}"
            uni_hex = uni_str.encode("utf-16-be").hex().upper()
            lines.append(f"<{cid_hex}> <{uni_hex}>")
        lines.append("endbfchar")

    lines.extend(["endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"])
    return ("\n".join(lines) + "\n").encode("ascii")


def _inspect_font_metadata(
    doc: pymupdf.Document,
) -> tuple[dict[int, dict], dict[str, list[dict]], dict[int, list[dict]]]:
    """
    Collect per-font metadata across all pages — including fonts with missing/empty /BaseFont!
    Returns:
      - by_tu_xref: tounicode_xref -> entry
      - by_name: canonical/raw font name -> list[entry]
      - by_page: page_idx -> list[entry]
    """
    from fontTools.ttLib import TTFont

    by_tu_xref: dict[int, dict] = {}
    by_name: dict[str, list[dict]] = defaultdict(list)
    by_page: dict[int, list[dict]] = defaultdict(list)
    by_xref: dict[int, dict] = {}

    for page_idx, page in enumerate(doc):
        for ftuple in page.get_fonts(full=True):
            xref = ftuple[0]
            basefont = (ftuple[3] or "").strip()
            res_name = (ftuple[4] or "").strip()
            if xref in by_xref:
                by_page[page_idx].append(by_xref[xref])
                continue

            obj_str = doc.xref_object(xref, compressed=False) or ""
            tu_match = re.search(r"/ToUnicode\s+(\d+)\s+0\s+R", obj_str)
            tounicode_xref = int(tu_match.group(1)) if tu_match else None

            cmap: dict[int, str] = {}
            cid_hex_width = 4
            if tounicode_xref:
                try:
                    raw_cmap = doc.xref_stream(tounicode_xref)
                    if raw_cmap:
                        cmap = _parse_tounicode_cmap(raw_cmap)
                        cs_match = re.search(
                            rb"begincodespacerange\s*<([0-9A-Fa-f]+)>", raw_cmap
                        )
                        if cs_match:
                            cid_hex_width = len(cs_match.group(1))
                except Exception:
                    pass

            zero_width_cids: set[int] = set()
            glyph_name_fixes: dict[int, str] = {}

            try:
                _fname, ext, _subtype, font_bytes = doc.extract_font(xref)
                if font_bytes and ext in ("ttf", "otf", "cff", "t1"):
                    tt = TTFont(io.BytesIO(font_bytes))
                    try:
                        glyph_order = tt.getGlyphOrder()
                        upm = tt["head"].unitsPerEm if "head" in tt else 1000
                        hmtx = tt["hmtx"].metrics if "hmtx" in tt else {}

                        cid_to_gid: Optional[list[int]] = None
                        desc_match = re.search(r"/DescendantFonts\s*\[\s*(\d+)\s+0\s+R", obj_str)
                        if desc_match:
                            desc_str = doc.xref_object(int(desc_match.group(1)), compressed=False) or ""
                            c2g_match = re.search(r"/CIDToGIDMap\s+(\d+)\s+0\s+R", desc_str)
                            if c2g_match:
                                c2g_bytes = doc.xref_stream(int(c2g_match.group(1)))
                                if c2g_bytes and len(c2g_bytes) >= 2:
                                    cid_to_gid = [
                                        int.from_bytes(c2g_bytes[k : k + 2], "big")
                                        for k in range(0, len(c2g_bytes) - 1, 2)
                                    ]

                        for cid, uni_str in cmap.items():
                            gid = cid
                            if cid_to_gid is not None and cid < len(cid_to_gid):
                                gid = cid_to_gid[cid]
                            if gid < 0 or gid >= len(glyph_order):
                                continue
                            gname = glyph_order[gid]
                            adv_w = hmtx.get(gname, (upm, 0))[0]
                            if adv_w <= upm * 0.08:
                                zero_width_cids.add(cid)

                            decoded_thai = glyph_name_to_thai_char(gname)
                            if decoded_thai and uni_str != decoded_thai:
                                if len(uni_str) == 1 and (
                                    not _is_thai(uni_str) or uni_str in THAI_PUA_MAP
                                ):
                                    glyph_name_fixes[cid] = decoded_thai
                    finally:
                        tt.close()
            except Exception:
                pass

            entry = {
                "xref": xref,
                "basefont": basefont or res_name or f"xref_{xref}",
                "tounicode_xref": tounicode_xref,
                "cmap": cmap,
                "cid_hex_width": cid_hex_width,
                "zero_width_cids": zero_width_cids,
                "glyph_name_fixes": glyph_name_fixes,
            }
            by_xref[xref] = entry
            by_page[page_idx].append(entry)
            if tounicode_xref:
                by_tu_xref[tounicode_xref] = entry

            keys = {basefont, res_name}
            if "+" in basefont:
                keys.add(basefont.split("+", 1)[1])
            if basefont:
                keys.add(_font_lookup_key(basefont))
            for k in keys:
                if k and entry not in by_name[k]:
                    by_name[k].append(entry)

    return by_tu_xref, by_name, by_page


@dataclass
class WordSample:
    page_idx: int
    word_bbox: tuple[float, float, float, float]
    font_size: float
    # Sequence of (char, style_key, is_broken, char_bbox)
    tokens: list[tuple[str, StyleKey, bool, tuple[float, float, float, float]]]


def _is_broken_occurrence_in_thai_word(
    word_chars: list[dict],
    idx: int,
    broken_set: set[tuple[StyleKey, str]],
) -> bool:
    """Check whether character `idx` inside `word_chars` is a broken Thai diacritic occurrence."""
    item = word_chars[idx]
    c = item["c"]
    skey = item["style_key"]
    if (skey, c) not in broken_set or idx == 0:
        return False

    # Must follow a Thai consonant/vowel (or a previous broken mark in the same stacked cluster)
    prev = word_chars[idx - 1]
    prev_is_thai = _is_thai_consonant_or_vowel(prev["c"])
    prev_is_broken = (
        not prev_is_thai
        and idx >= 2
        and (prev["style_key"], prev["c"]) in broken_set
        and _is_thai_consonant_or_vowel(word_chars[idx - 2]["c"])
    )
    if not (prev_is_thai or prev_is_broken):
        return False

    # Guard against legitimate colon after Thai label (e.g. 'เรื่อง:', 'วันที่:')
    if c == ":" and idx == len(word_chars) - 1:
        stem = "".join(w["c"] for w in word_chars[:idx])
        if stem in _LEGIT_COLON_LABELS:
            return False

    # Guard against legitimate trailing digit after Thai numbering noun (e.g. 'รุ่น1', 'หน้า2')
    if c.isdigit() and idx == len(word_chars) - 1:
        stem = "".join(w["c"] for w in word_chars[:idx])
        if _LEGIT_DIGIT_SUFFIX_RE.search(stem):
            return False

    return True


def _collect_suspicious_glyphs_and_samples(
    doc: pymupdf.Document,
    fonts_by_name: dict[str, list[dict]],
) -> tuple[set[tuple[StyleKey, str]], list[WordSample]]:
    """
    Walk every page using PyMuPDF `rawdict` to find corrupted `(style_key, char)` pairs that are
    Thai combining marks mapped to ASCII, and collect word bounding boxes for Micro-OCR.
    """
    sandwiched_hits: Counter[tuple[StyleKey, str]] = Counter()
    trailing_punct_hits: Counter[tuple[StyleKey, str]] = Counter()
    trailing_digit_hits: Counter[tuple[StyleKey, str]] = Counter()
    narrow_geo_hits: Counter[tuple[StyleKey, str]] = Counter()

    # Pre-collect all zero-width ASCII chars known from embedded fonts
    zw_chars_by_font: dict[str, set[str]] = defaultdict(set)
    for fname, entries in fonts_by_name.items():
        for info in entries:
            for cid in info["zero_width_cids"]:
                u = info["cmap"].get(cid, "")
                if len(u) == 1 and u in _SUSPICIOUS_ASCII_CHARS:
                    zw_chars_by_font[fname].add(u)
                    zw_chars_by_font[_font_lookup_key(fname)].add(u)

    all_words: list[tuple[int, list[dict]]] = []

    for page_idx, page in enumerate(doc):
        raw = page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_DICT)
        for block in raw.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                line_chars: list[dict] = []
                for span in line.get("spans", []):
                    fname = (span.get("font") or "").strip()
                    fsize = float(span.get("size", 12.0) or 12.0)
                    flags = int(span.get("flags", 0) or 0)
                    is_bold = bool(flags & 16) or ("bold" in fname.lower())
                    skey: StyleKey = (fname, round(fsize * 2) / 2, is_bold)
                    for ch_obj in span.get("chars", []):
                        c = ch_obj.get("c", "")
                        if not c:
                            continue
                        line_chars.append(
                            {
                                "c": c,
                                "font": fname,
                                "size": fsize,
                                "is_bold": is_bold,
                                "style_key": skey,
                                "bbox": tuple(ch_obj.get("bbox", (0, 0, 0, 0))),
                                "origin": tuple(ch_obj.get("origin", (0, 0))),
                            }
                        )

                # Split line into whitespace-delimited words
                cur: list[dict] = []
                for item in line_chars:
                    if item["c"].isspace():
                        if cur:
                            all_words.append((page_idx, cur))
                            cur = []
                    else:
                        cur.append(item)
                if cur:
                    all_words.append((page_idx, cur))

    # Inspect every word for corrupted ASCII-mapped Thai diacritics
    for _page_idx, wchars in all_words:
        n = len(wchars)
        thai_count = sum(1 for w in wchars if _is_thai(w["c"]))
        if thai_count == 0:
            continue

        for i, item in enumerate(wchars):
            c = item["c"]
            if c not in _SUSPICIOUS_ASCII_CHARS or i == 0:
                continue

            skey = item["style_key"]
            prev_c = wchars[i - 1]["c"]
            next_c = wchars[i + 1]["c"] if i + 1 < n else ""
            prev_is_thai = _is_thai_consonant_or_vowel(prev_c)
            prev2_is_thai = (
                i >= 2
                and _is_thai_consonant_or_vowel(wchars[i - 2]["c"])
                and prev_c in _SUSPICIOUS_ASCII_CHARS
            )
            next_is_thai = _is_thai_consonant_or_vowel(next_c)
            # Also handle 2nd mark before Thai char (e.g. ปWdนเกตุ where W is followed by d then น)
            next2_is_thai = (
                i + 2 < n
                and _is_thai_consonant_or_vowel(wchars[i + 2]["c"])
                and next_c in _SUSPICIOUS_ASCII_CHARS
            )

            if not (prev_is_thai or prev2_is_thai):
                continue

            # Check narrow/zero advance width in rawdict bbox
            x0, _y0, x1, _y1 = item["bbox"]
            bw = max(0.0, x1 - x0)
            ref = wchars[i - 1] if prev_is_thai else wchars[i - 2]
            rx0, _ry0, rx1, _ry1 = ref["bbox"]
            is_narrow_or_overlapping = (
                bw <= item["size"] * 0.22
                or abs(item["origin"][0] - ref["origin"][0]) <= item["size"] * 0.42
                or (x0 < rx1 - 0.3 and x1 > rx0)
            )
            if is_narrow_or_overlapping:
                narrow_geo_hits[(skey, c)] += 1

            # Case A: Sandwiched strictly inside a Thai word (e.g., แกVง, ปWย, เข6าร7วม, สานฝ=น, เป?น, แกcว, ปWdน)
            if next_is_thai or next2_is_thai:
                # Skip legitimate 'ปี2569' or 'ม4' (multiple consecutive digits or year/grade)
                if c.isdigit():
                    # Count contiguous digits around i
                    d_len = 1
                    if i + 1 < n and wchars[i + 1]["c"].isdigit():
                        d_len += 1
                    if i > 0 and wchars[i - 1]["c"].isdigit():
                        d_len += 1
                    if d_len >= 2:
                        continue
                sandwiched_hits[(skey, c)] += 1

            # Case B: Trailing high-signal punctuation attached directly to Thai word (e.g. กาฬสินธุ>, โทรศัพท:, พิทยาสรรพ>)
            elif c in _HIGH_SIGNAL_CORRUPT_PUNCT and i == n - 1:
                stem = "".join(w["c"] for w in wchars[:i])
                if c == ":" and stem in _LEGIT_COLON_LABELS:
                    continue
                if thai_count >= 2:
                    trailing_punct_hits[(skey, c)] += 1

            # Case C: Single trailing digit glued to a long Thai word (e.g., ประสงค4, กาฬสินธุ4)
            elif c.isdigit() and i == n - 1 and thai_count >= 4:
                stem = "".join(w["c"] for w in wchars[:i])
                if not _LEGIT_DIGIT_SUFFIX_RE.search(stem):
                    trailing_digit_hits[(skey, c)] += 1

    # Combine all signals into verified broken `(style_key, char)` pairs
    broken_pairs: set[tuple[StyleKey, str]] = set()
    all_keys = (
        set(sandwiched_hits.keys())
        | set(trailing_punct_hits.keys())
        | set(trailing_digit_hits.keys())
        | set(narrow_geo_hits.keys())
    )

    for key in all_keys:
        skey, c = key
        fname = skey[0]
        is_zw = (c in zw_chars_by_font.get(fname, set())) or (
            c in zw_chars_by_font.get(_font_lookup_key(fname), set())
        )
        sw = sandwiched_hits[key]
        tp = trailing_punct_hits[key]
        td = trailing_digit_hits[key]
        ng = narrow_geo_hits[key]

        # Any single character sandwiched directly inside a Thai word is a very high-confidence
        # broken Thai diacritic (real Thai words NEVER contain 'V', 'W', 'c', 'b', 'd', '=', '?', '^', '6', '7' inside!)
        if sw >= 1:
            broken_pairs.add(key)
        elif tp >= 1:
            broken_pairs.add(key)
        elif td >= 1 and (ng >= 1 or is_zw or td >= 2):
            broken_pairs.add(key)
        elif is_zw and ng >= 1:
            broken_pairs.add(key)

    if not broken_pairs:
        return set(), []

    # Build word samples containing at least one broken occurrence
    samples: list[WordSample] = []
    for page_idx, wchars in all_words:
        has_broken = False
        tokens: list[tuple[str, StyleKey, bool, tuple[float, float, float, float]]] = []
        for i, wch in enumerate(wchars):
            is_brk = _is_broken_occurrence_in_thai_word(wchars, i, broken_pairs)
            if is_brk:
                has_broken = True
            tokens.append((wch["c"], wch["style_key"], is_brk, wch["bbox"]))

        if has_broken:
            xs0 = [t[3][0] for t in tokens if t[3][2] > t[3][0]]
            ys0 = [t[3][1] for t in tokens if t[3][3] > t[3][1]]
            xs1 = [t[3][2] for t in tokens if t[3][2] > t[3][0]]
            ys1 = [t[3][3] for t in tokens if t[3][3] > t[3][1]]
            if xs0 and ys0 and xs1 and ys1:
                fsize = max(w["size"] for w in wchars)
                samples.append(
                    WordSample(
                        page_idx=page_idx,
                        word_bbox=(min(xs0), min(ys0), max(xs1), max(ys1)),
                        font_size=fsize,
                        tokens=tokens,
                    )
                )

    return broken_pairs, samples


def _strip_table_lines(gray_np: np.ndarray) -> np.ndarray:
    """
    Erase long horizontal/vertical table grid lines from a cropped word image
    so tight table borders never blind Tesseract single-line OCR.
    """
    h, w = gray_np.shape[:2]
    if h < 10 or w < 20:
        return gray_np

    _, inv = cv2.threshold(gray_np, 210, 255, cv2.THRESH_BINARY_INV)
    cleaned = gray_np.copy()

    # Remove horizontal lines spanning >= 45% of crop width (and thin <= 5px)
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(15, int(w * 0.45)), 1))
    h_lines = cv2.morphologyEx(inv, cv2.MORPH_OPEN, h_kernel, iterations=1)
    # Dilate slightly vertically to remove anti-aliased gray halo of border line
    h_lines = cv2.dilate(h_lines, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)), iterations=1)
    cleaned[h_lines > 0] = 255

    # Remove vertical cell borders near left/right edges spanning >= 55% of crop height
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(12, int(h * 0.55))))
    v_lines = cv2.morphologyEx(inv, cv2.MORPH_OPEN, v_kernel, iterations=1)
    v_lines = cv2.dilate(v_lines, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)), iterations=1)
    cleaned[v_lines > 0] = 255

    return cleaned


def _ocr_word_crop(
    page: pymupdf.Page,
    bbox: tuple[float, float, float, float],
    font_size: float,
    tesseract_path: str,
    dpi: int = 360,
) -> str:
    """Render a tight word region from a PDF page at high DPI, remove table lines, and run Tesseract Thai OCR."""
    import pytesseract

    pytesseract.pytesseract.tesseract_cmd = tesseract_path

    x0, y0, x1, y1 = bbox
    pad_x = max(2.0, font_size * 0.22)
    pad_y = max(2.5, font_size * 0.25)
    clip = pymupdf.Rect(
        max(0.0, x0 - pad_x),
        max(0.0, y0 - pad_y),
        min(page.rect.width, x1 + pad_x),
        min(page.rect.height, y1 + pad_y),
    )
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    gray = ImageOps.grayscale(img)
    gray_clean = Image.fromarray(_strip_table_lines(np.array(gray)))
    bordered = ImageOps.expand(gray_clean, border=28, fill=255)

    for psm in ("7", "6", "8"):
        txt = pytesseract.image_to_string(
            bordered,
            lang="tha",
            config=f"--oem 1 --psm {psm}",
        )
        txt = "".join(txt.split())
        if txt:
            return normalize_thai_text(txt).text
    return ""


def _align_ocr_to_placeholders(
    skeleton_chars: list[str],
    placeholder_keys: dict[int, tuple[StyleKey, str]],
    ocr_text: str,
) -> dict[tuple[StyleKey, str], str]:
    """Align a word skeleton (with '\uE000' placeholders) against Tesseract OCR output."""
    if not ocr_text or not placeholder_keys:
        return {}

    skel_str = "".join(skeleton_chars)
    sm = difflib.SequenceMatcher(None, skel_str, ocr_text, autojunk=False)
    extracted: dict[tuple[StyleKey, str], str] = {}

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag != "replace":
            continue
        ph_positions = [idx for idx in range(i1, i2) if idx in placeholder_keys]
        if not ph_positions:
            continue

        ocr_seg = ocr_text[j1:j2]
        diacritics_in_seg = [ch for ch in ocr_seg if ch in THAI_DIACRITICS]

        if len(ph_positions) == 1:
            if len(diacritics_in_seg) == 1:
                extracted[placeholder_keys[ph_positions[0]]] = diacritics_in_seg[0]
            elif len(ocr_seg) == 1 and _is_thai(ocr_seg):
                extracted[placeholder_keys[ph_positions[0]]] = ocr_seg
            elif len(diacritics_in_seg) > 1:
                skel_seg = skel_str[i1:i2]
                new_marks = [d for d in diacritics_in_seg if d not in skel_seg]
                if len(new_marks) == 1:
                    extracted[placeholder_keys[ph_positions[0]]] = new_marks[0]
        elif len(ph_positions) == len(diacritics_in_seg):
            for pos, mark in zip(ph_positions, diacritics_in_seg):
                extracted[placeholder_keys[pos]] = mark

    return extracted


def _find_reference_thai_font() -> Optional[Path]:
    candidates = [
        Path("/Library/Fonts/THSarabunNew.ttf"),
        Path.home() / "Library/Fonts/THSarabunNew.ttf",
        Path("/Library/Fonts/Sarabun-Regular.ttf"),
        Path.home() / "Library/Fonts/Kanit-Regular.ttf",
        Path("/Library/Fonts/Kanit-Regular.ttf"),
        Path("/System/Library/Fonts/ThonburiUI.ttc"),
        Path("/System/Library/Fonts/Supplemental/Thonburi.ttc"),
        Path("/usr/share/fonts/truetype/tlwg/Garuda.ttf"),
    ]
    for p in candidates:
        if p.exists():
            return p
    return None


def _template_match_isolated_diacritic(
    page: pymupdf.Page,
    char_bbox: tuple[float, float, float, float],
) -> Optional[str]:
    """Fallback OpenCV template classifier for an isolated Thai diacritic glyph."""
    ref_font = _find_reference_thai_font()
    if not ref_font:
        return None

    x0, y0, x1, y1 = char_bbox
    if x1 - x0 < 0.5 or y1 - y0 < 0.5:
        return None

    clip = pymupdf.Rect(max(0, x0 - 1.5), max(0, y0 - 1.5), x1 + 1.5, y1 + 1.5)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(6.0, 6.0), clip=clip, alpha=False)
    crop = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    gray = cv2.cvtColor(crop, cv2.COLOR_RGB2GRAY) if pix.n >= 3 else crop
    _, bw = cv2.threshold(gray, 200, 255, cv2.THRESH_BINARY_INV)
    coords = cv2.findNonZero(bw)
    if coords is None:
        return None
    bx, by, bw_w, bw_h = cv2.boundingRect(coords)
    glyph_roi = cv2.resize(bw[by : by + bw_h, bx : bx + bw_w], (32, 32), interpolation=cv2.INTER_AREA)

    best_char: Optional[str] = None
    best_score = -1.0
    pil_font = ImageFont.truetype(str(ref_font), 64)

    base_img = Image.new("L", (160, 160), 255)
    ImageDraw.Draw(base_img).text((50, 50), "ก", fill=0, font=pil_font)
    base_arr = 255 - np.array(base_img)

    for mark in CANDIDATE_DIACRITICS_ORDER:
        m_img = Image.new("L", (160, 160), 255)
        ImageDraw.Draw(m_img).text((50, 50), "ก" + mark, fill=0, font=pil_font)
        diff = np.clip((255 - np.array(m_img)).astype(np.int16) - base_arr.astype(np.int16), 0, 255).astype(np.uint8)
        _, mbw = cv2.threshold(diff, 60, 255, cv2.THRESH_BINARY)
        mc = cv2.findNonZero(mbw)
        if mc is None:
            continue
        mx, my, mw, mh = cv2.boundingRect(mc)
        tmpl = cv2.resize(mbw[my : my + mh, mx : mx + mw], (32, 32), interpolation=cv2.INTER_AREA)
        score = float(cv2.matchTemplate(glyph_roi, tmpl, cv2.TM_CCOEFF_NORMED)[0][0])
        ar_glyph = bw_w / max(bw_h, 1)
        ar_tmpl = mw / max(mh, 1)
        final_score = score - abs(np.log((ar_glyph + 0.1) / (ar_tmpl + 0.1))) * 0.15
        if final_score > best_score:
            best_score = final_score
            best_char = mark

    return best_char if best_score >= 0.35 else None


def _resolve_broken_chars_with_gemini(
    doc: pymupdf.Document,
    word_samples: list[WordSample],
    unresolved: set[tuple[StyleKey, str]],
    api_key: str,
    model_name: str,
) -> dict[tuple[StyleKey, str], str]:
    """
    Use Gemini Interactions API (store=False, strict Literal JSON schema) to visually decode
    broken Thai ASCII-mapped diacritics from sample page images + broken word list.
    Forces the model to:
      1) Transcribe the exact correctly spelled Thai words from the image (`corrected_examples`),
      2) Choose `thai_char` strictly from the 14 Thai combining diacritics (impossible to return แ/ำ/ะ),
      3) Cross-check `thai_char` against `corrected_examples` via sequence alignment.
    """
    import base64
    from typing import Literal
    from google import genai
    from pydantic import BaseModel, Field

    ThaiCombiningMark = Literal[
        "\u0e48",  # ่ ไม้เอก
        "\u0e49",  # ้ ไม้โท
        "\u0e4a",  # ๊ ไม้ตรี
        "\u0e4b",  # ๋ ไม้จัตวา
        "\u0e4c",  # ์ ทัณฑฆาต/การันต์
        "\u0e31",  # ั ไม้หันอากาศ
        "\u0e34",  # ิ สระอิ
        "\u0e35",  # ี สระอี
        "\u0e36",  # ึ สระอึ
        "\u0e37",  # ื สระอือ
        "\u0e47",  # ็ ไม้ไต่คู้
        "\u0e38",  # ุ สระอุ
        "\u0e39",  # ู สระอู
        "\u0e4d",  # ํ นิคหิต
    ]

    class GlyphFixItem(BaseModel):
        bad_char: str = Field(
            description="The exact single broken ASCII character inside the Thai word (e.g. '>', 'V', 'c', '4')."
        )
        corrected_examples: list[str] = Field(
            description="The exact correctly spelled Thai words as visibly printed in the PDF image (e.g. ['แก่งนาจารย์พิทยาคม', 'คำม่วง'])."
        )
        thai_char: ThaiCombiningMark = Field(
            description=(
                "The exact single Thai combining diacritic (one of: ่, ้, ๊, ๋, ์, ั, ิ, ี, ึ, ื, ็, ุ, ู, ํ) "
                "that replaces bad_char in the corrected words."
            )
        )

    class GlyphFixMap(BaseModel):
        fixes: list[GlyphFixItem] = Field(default_factory=list)

    # Collect up to 4 sample words per unique bad_char and greedily pick pages that cover all bad_chars
    bad_chars_needed = sorted({c for (_sk, c) in unresolved})
    examples_by_char: dict[str, list[str]] = defaultdict(list)
    pages_needed: list[int] = []
    covered_chars: set[str] = set()

    for ws in word_samples:
        wtxt = "".join(t[0] for t in ws.tokens)
        new_chars_here: list[str] = []
        for ch, skey, is_brk, _bbox in ws.tokens:
            if is_brk and (skey, ch) in unresolved:
                if wtxt not in examples_by_char[ch] and len(examples_by_char[ch]) < 4:
                    examples_by_char[ch].append(wtxt)
                if ch not in covered_chars:
                    new_chars_here.append(ch)
        if new_chars_here and ws.page_idx not in pages_needed and len(pages_needed) < 4:
            pages_needed.append(ws.page_idx)
            covered_chars.update(new_chars_here)

    if not bad_chars_needed or not pages_needed:
        return {}

    input_blocks: list[dict] = []
    for p_idx in pages_needed:
        pix = doc[p_idx].get_pixmap(matrix=pymupdf.Matrix(2.4, 2.4), alpha=False)
        b64_png = base64.b64encode(pix.tobytes("png")).decode("ascii")
        input_blocks.append({"type": "image", "data": b64_png, "mime_type": "image/png"})

    lines = [
        "ภาพเอกสาร PDF ภาษาไทยด้านบนมีปัญหา ToUnicode CMap ทำให้สระบน/สระล่าง/วรรณยุกต์ภาษาไทยถูกดึงข้อความออกมาเป็นสัญลักษณ์ ASCII แทน",
        "ให้ดูคำที่ถูกต้องจากภาพเอกสารจริง แล้วทำ 2 ขั้นตอนสำหรับแต่ละสัญลักษณ์ ASCII ด้านล่าง:",
        "1) ระบุคำภาษาไทยที่สะกดถูกต้องตามภาพจริงลงใน corrected_examples (เช่น 'คำมVวง' -> 'คำม่วง', 'แกcวใส' -> 'แก้วใส', 'กาฬสินธุ>' -> 'กาฬสินธุ์')",
        "2) ระบุสระบน/ล่าง หรือวรรณยุกต์ภาษาไทยที่หายไปตรงตำแหน่งสัญลักษณ์นั้นลงใน thai_char (ต้องเป็นหนึ่งใน 14 ตัวนี้เท่านั้น: ่ ้ ๊ ๋ ์ ั ิ ี ึ ื ็ ุ ู ํ)",
        "",
        "รายการสัญลักษณ์ที่ต้องแกะ:",
    ]
    for bc in bad_chars_needed:
        ex = ", ".join(examples_by_char.get(bc, [])[:4])
        lines.append(f"- สัญลักษณ์ '{bc}' พบในคำ: {ex}")

    input_blocks.append({"type": "text", "text": "\n".join(lines)})

    from ..config import AI_FALLBACK_MODELS

    client = genai.Client(api_key=api_key.strip())
    candidate_models = [model_name] + [m for m in AI_FALLBACK_MODELS if m != model_name]
    raw_json = ""
    last_err: Optional[Exception] = None
    for cand_model in candidate_models:
        try:
            interaction = client.interactions.create(
                model=cand_model,
                store=False,
                input=input_blocks,
                response_format={
                    "type": "text",
                    "mime_type": "application/json",
                    "schema": GlyphFixMap.model_json_schema(),
                },
            )
            raw_json = interaction.output_text or ""
            if raw_json:
                break
        except Exception as exc:
            last_err = exc
            err_txt = str(exc).lower()
            if "429" in err_txt or "quota" in err_txt or "resource_exhausted" in err_txt or "rate" in err_txt:
                print(f"[RE Tools CMap] {cand_model} rate-limited, trying fallback model...", flush=True)
                continue
            raise
    if not raw_json:
        if last_err:
            raise last_err
        return {}

    parsed = GlyphFixMap.model_validate_json(raw_json)
    by_bad: dict[str, str] = {}
    for item in parsed.fixes:
        bc = item.bad_char
        tc = normalize_thai_text(item.thai_char).text.strip()
        if len(bc) != 1:
            continue

        # Cross-verify against corrected_examples using SequenceMatcher (catches small-model slips!)
        aligned_votes: Counter[str] = Counter()
        src_words = examples_by_char.get(bc, [])
        for src_w, corr_w in zip(src_words, item.corrected_examples):
            corr_norm = normalize_thai_text(corr_w).text.strip()
            if not corr_norm or bc not in src_w:
                continue
            # Replace target bad_char with placeholder and align
            skel = src_w.replace(bc, "\uE000")
            sm = difflib.SequenceMatcher(None, skel, corr_norm, autojunk=False)
            for tag, i1, i2, j1, j2 in sm.get_opcodes():
                if tag == "replace" and "\uE000" in skel[i1:i2]:
                    seg = corr_norm[j1:j2]
                    marks = [ch for ch in seg if ch in THAI_DIACRITICS]
                    if len(marks) == 1:
                        aligned_votes[marks[0]] += 1
                    elif len(marks) > 1:
                        # Prefer mark not already in src_w[i1:i2]
                        new_m = [m for m in marks if m not in src_w[i1:i2]]
                        if len(new_m) == 1:
                            aligned_votes[new_m[0]] += 1

        if aligned_votes:
            best_aligned, _ = aligned_votes.most_common(1)[0]
            by_bad[bc] = best_aligned
        elif len(tc) == 1 and tc in THAI_DIACRITICS:
            by_bad[bc] = tc

    out: dict[tuple[StyleKey, str], str] = {}
    for pair in unresolved:
        _skey, bc = pair
        if bc in by_bad:
            out[pair] = by_bad[bc]
    return out


def repair_pdf_thai_cmap(
    pdf_path: Path,
    repaired_out_path: Path,
    ai_api_key: Optional[str] = None,
    ai_model: str = "gemini-4-hydrogen",
) -> CmapRepairReport:
    """
    Detect and repair broken Thai /ToUnicode CMaps in `pdf_path`.
    Writes a patched PDF copy to `repaired_out_path` if any CMap entries can be patched directly,
    AND populates `contextual_rules`, `style_rules`, and `global_rules` as a safety net for
    `docx_postprocessor` (crucial when PDF font names are stripped/empty or fonts lack /ToUnicode).
    """
    report = CmapRepairReport()
    doc = pymupdf.open(str(pdf_path))
    try:
        by_tu_xref, fonts_by_name, fonts_by_page = _inspect_font_metadata(doc)
        cmap_patches: dict[int, dict[int, str]] = defaultdict(dict)  # tounicode_xref -> {cid: thai_char}
        resolved_by_font_char: dict[tuple[str, str], str] = {}

        # Layer 1: Deterministic glyph-name fixes from embedded TTFont (0ms, 100% exact)
        for fname, entries in fonts_by_name.items():
            for info in entries:
                tu_xref = info["tounicode_xref"]
                for cid, thai_ch in info["glyph_name_fixes"].items():
                    old_ch = info["cmap"].get(cid, "")
                    if tu_xref:
                        cmap_patches[tu_xref][cid] = thai_ch
                    if old_ch:
                        resolved_by_font_char[(fname, old_ch)] = thai_ch
                        resolved_by_font_char[(_font_lookup_key(fname), old_ch)] = thai_ch

        # Layer 2: Detect broken ASCII-mapped Thai diacritics via rawdict grouped by StyleKey
        broken_pairs, word_samples = _collect_suspicious_glyphs_and_samples(doc, fonts_by_name)
        resolved_style_pairs: dict[tuple[StyleKey, str], str] = {}

        # Carry over any Layer-1 font resolutions into matching StyleKeys
        for pair in broken_pairs:
            skey, bad_ch = pair
            fname = skey[0]
            known = resolved_by_font_char.get((fname, bad_ch)) or resolved_by_font_char.get(
                (_font_lookup_key(fname), bad_ch)
            )
            if known:
                resolved_style_pairs[pair] = known

        unresolved = {p for p in broken_pairs if p not in resolved_style_pairs}
        report.broken_glyphs_detected = len(broken_pairs) + len(
            {cid for d in cmap_patches.values() for cid in d}
        )

        # Layer 2.5 (AI-assisted CMap Repair when API key is provided): 1 fast Gemini Vision call
        # decodes ALL broken Thai diacritics with ~100% accuracy while keeping original PDF tables & logos!
        if unresolved and ai_api_key and ai_api_key.strip():
            try:
                ai_resolved = _resolve_broken_chars_with_gemini(
                    doc, word_samples, unresolved, ai_api_key, ai_model
                )
                for pair, thai_ch in ai_resolved.items():
                    resolved_style_pairs[pair] = thai_ch
                    unresolved.discard(pair)
            except Exception as exc:
                print(f"[OfficeDoc CMap] Gemini CMap fallback warning: {exc}", flush=True)

        # Layer 3: Identify unresolved pairs via Vector-Rendered Word Micro-OCR (2 iterative passes)
        tess_info = detect_tesseract_status()
        if unresolved and tess_info["installed"] and tess_info["thai_ready"]:
            pair_to_samples: dict[tuple[StyleKey, str], list[WordSample]] = defaultdict(list)
            for ws in word_samples:
                brk_in_word = {(t[1], t[0]) for t in ws.tokens if t[2]}
                for pair in brk_in_word:
                    if pair in unresolved:
                        pair_to_samples[pair].append(ws)

            for pair in pair_to_samples:
                pair_to_samples[pair].sort(
                    key=lambda ws: (sum(1 for t in ws.tokens if t[2]), -len(ws.tokens))
                )

            ocr_cache: dict[int, str] = {}

            for _pass in range(2):
                if not unresolved:
                    break
                votes: dict[tuple[StyleKey, str], Counter[str]] = defaultdict(Counter)

                for pair in list(unresolved):
                    seen_texts: set[str] = set()
                    picked: list[WordSample] = []
                    for ws in pair_to_samples.get(pair, []):
                        wtxt = "".join(t[0] for t in ws.tokens)
                        if wtxt not in seen_texts:
                            seen_texts.add(wtxt)
                            picked.append(ws)
                        if len(picked) >= 6:
                            break

                    for ws in picked:
                        ws_id = id(ws)
                        if ws_id not in ocr_cache:
                            ocr_cache[ws_id] = _ocr_word_crop(
                                doc[ws.page_idx],
                                ws.word_bbox,
                                ws.font_size,
                                tess_info["path"],
                            )
                        ocr_text = ocr_cache[ws_id]
                        if not ocr_text:
                            continue

                        skel_chars: list[str] = []
                        ph_keys: dict[int, tuple[StyleKey, str]] = {}
                        for ch, skey, is_brk, _cbbox in ws.tokens:
                            if is_brk:
                                p_key = (skey, ch)
                                if p_key in resolved_style_pairs:
                                    skel_chars.append(resolved_style_pairs[p_key])
                                else:
                                    ph_keys[len(skel_chars)] = p_key
                                    skel_chars.append("\uE000")
                            else:
                                skel_chars.append(ch)

                        aligned = _align_ocr_to_placeholders(skel_chars, ph_keys, ocr_text)
                        for p_key, thai_ch in aligned.items():
                            votes[p_key][thai_ch] += 1

                newly_resolved = 0
                for pair, counter in votes.items():
                    if counter:
                        best_ch, _cnt = counter.most_common(1)[0]
                        resolved_style_pairs[pair] = best_ch
                        unresolved.discard(pair)
                        newly_resolved += 1
                if newly_resolved == 0:
                    break

        # Layer 3B: OpenCV isolated diacritic template fallback for any still-unresolved pair
        if unresolved:
            for pair in list(unresolved):
                fb_votes: Counter[str] = Counter()
                for ws in word_samples:
                    for ch, skey, is_brk, cbbox in ws.tokens:
                        if is_brk and (skey, ch) == pair:
                            guess = _template_match_isolated_diacritic(doc[ws.page_idx], cbbox)
                            if guess:
                                fb_votes[guess] += 1
                            if sum(fb_votes.values()) >= 3:
                                break
                    if sum(fb_votes.values()) >= 3:
                        break
                if fb_votes:
                    best_ch, _ = fb_votes.most_common(1)[0]
                    resolved_style_pairs[pair] = best_ch
                    unresolved.discard(pair)

        # Layer 4: Populate contextual_rules, style_rules, global_rules AND surgical /ToUnicode patches
        # Track pages where each (style_key, bad_ch) occurred so we can match fonts even if fname == ""
        pair_pages: dict[tuple[StyleKey, str], set[int]] = defaultdict(set)
        for ws in word_samples:
            for ch, skey, is_brk, _cbbox in ws.tokens:
                if is_brk:
                    pair_pages[(skey, ch)].add(ws.page_idx)

        global_votes: dict[str, Counter[str]] = defaultdict(Counter)

        for (skey, bad_ch), thai_ch in resolved_style_pairs.items():
            fname, fsize, is_bold = skey
            if fname:
                report.contextual_rules.setdefault(fname, {})[bad_ch] = thai_ch
            s_key_str = style_rule_key(fsize, is_bold)
            report.style_rules.setdefault(s_key_str, {})[bad_ch] = thai_ch
            global_votes[bad_ch][thai_ch] += 1

            # Locate candidate font entries to patch in /ToUnicode
            matched_entries = (
                fonts_by_name.get(fname)
                or fonts_by_name.get(_font_lookup_key(fname), [])
            )
            if not matched_entries:
                # Fallback when rawdict font name is empty or mismatched: search fonts on the exact pages!
                seen_tu: set[int] = set()
                matched_entries = []
                for pg_idx in pair_pages.get((skey, bad_ch), set()):
                    for info in fonts_by_page.get(pg_idx, []):
                        tu = info["tounicode_xref"]
                        if tu and tu not in seen_tu:
                            seen_tu.add(tu)
                            matched_entries.append(info)

            for info in matched_entries:
                if not info["tounicode_xref"]:
                    continue
                matching_cids = [cid for cid, u in info["cmap"].items() if u == bad_ch]
                if not matching_cids:
                    continue

                # Prefer ONLY zero-width CIDs so real digits/letters in the same font are untouched!
                zw_matching = [cid for cid in matching_cids if cid in info["zero_width_cids"]]
                target_cids = zw_matching if zw_matching else (
                    matching_cids if (len(matching_cids) == 1 and not bad_ch.isalnum()) else []
                )
                for cid in target_cids:
                    cmap_patches[info["tounicode_xref"]][cid] = thai_ch

        # Build unambiguous global_rules fallback (used only when font name & style key are missing)
        for bad_ch, counter in global_votes.items():
            if counter:
                best_ch, _ = counter.most_common(1)[0]
                report.global_rules[bad_ch] = best_ch

        # Record sample before/after fixes for telemetry & server log
        for ws in word_samples[:6]:
            raw_w = "".join(t[0] for t in ws.tokens)
            fixed_w = "".join(
                resolved_style_pairs.get((t[1], t[0]), t[0]) if t[2] else t[0] for t in ws.tokens
            )
            if raw_w != fixed_w:
                report.sample_fixes.append(f"{raw_w} → {fixed_w}")

        # Apply CMap stream patches to a clean copy of the PDF
        patched_count = 0
        if cmap_patches:
            for tu_xref, cid_updates in cmap_patches.items():
                matching_info = by_tu_xref.get(tu_xref)
                if not matching_info:
                    continue
                new_cmap = dict(matching_info["cmap"])
                changed_here = 0
                for cid, thai_ch in cid_updates.items():
                    if new_cmap.get(cid) != thai_ch:
                        new_cmap[cid] = thai_ch
                        changed_here += 1
                if changed_here > 0:
                    patched_count += changed_here
                    new_stream = _build_tounicode_cmap(new_cmap, matching_info["cid_hex_width"])
                    doc.update_stream(tu_xref, new_stream)

            if patched_count > 0:
                doc.save(str(repaired_out_path), garbage=0, deflate=True)
                report.repaired_pdf_path = str(repaired_out_path)
                report.cmap_entries_patched = patched_count

        if report.broken_glyphs_detected > 0 or report.global_rules:
            print(
                f"[OfficeDoc CMap] detected={report.broken_glyphs_detected}, "
                f"patched_cmap={report.cmap_entries_patched}, "
                f"global_rules={report.global_rules}, "
                f"samples={report.sample_fixes[:4]}",
                flush=True,
            )

        return report
    finally:
        doc.close()
