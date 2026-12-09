"""Thai text normalization, PUA glyph recovery, encoding health detection, and font mapping."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

# Common Thai Private Use Area (PUA) glyph mappings produced by Adobe/Apple/PSL/DB/TH Sarabun PDFs.
# Many Thai PDF generators shift tone marks and vowels into U+F700-U+F71A for optical positioning.
THAI_PUA_MAP: dict[str, str] = {
    "\uf700": "\u0e10",  # ฐ (base without descender)
    "\uf701": "\u0e34",  # ิ (shifted left)
    "\uf702": "\u0e35",  # ี (shifted left)
    "\uf703": "\u0e36",  # ึ (shifted left)
    "\uf704": "\u0e37",  # ื (shifted left)
    "\uf705": "\u0e48",  # ่ (low-left)
    "\uf706": "\u0e49",  # ้ (low-left)
    "\uf707": "\u0e4a",  # ๊ (low-left)
    "\uf708": "\u0e4b",  # ๋ (low-left)
    "\uf709": "\u0e4c",  # ์ (low-left)
    "\uf70a": "\u0e48",  # ่ (low)
    "\uf70b": "\u0e49",  # ้ (low)
    "\uf70c": "\u0e4a",  # ๊ (low)
    "\uf70d": "\u0e4b",  # ๋ (low)
    "\uf70e": "\u0e4c",  # ์ (low)
    "\uf70f": "\u0e0d",  # ญ (base without descender)
    "\uf710": "\u0e31",  # ั (shifted left)
    "\uf711": "\u0e4d",  # ํ (shifted left)
    "\uf712": "\u0e47",  # ็ (shifted left)
    "\uf713": "\u0e48",  # ่ (high-left)
    "\uf714": "\u0e49",  # ้ (high-left)
    "\uf715": "\u0e4a",  # ๊ (high-left)
    "\uf716": "\u0e4b",  # ๋ (high-left)
    "\uf717": "\u0e4c",  # ์ (high-left)
    "\uf718": "\u0e38",  # ุ (low)
    "\uf719": "\u0e39",  # ู (low)
    "\uf71a": "\u0e3a",  # ฺ (low)
}

_PUA_TRANS = str.maketrans(THAI_PUA_MAP)

# Thai character classes
_UPPER_LOWER_VOWELS = "\u0e31\u0e34\u0e35\u0e36\u0e37\u0e38\u0e39\u0e3a"
_TONES_AND_MARKS = "\u0e47\u0e48\u0e49\u0e4a\u0e4b\u0e4c\u0e4d\u0e4e"

# Patterns for common Thai PDF encoding defects
_RE_DOUBLE_SARA_E = re.compile("\u0e40\u0e40")  # เ + เ -> แ
_RE_NIKHAHIT_SARA_AA = re.compile("\u0e4d\u0e32")  # ํ + า -> ำ
_RE_TONE_BEFORE_NIKHAHIT_AA = re.compile(r"([\u0e48-\u0e4b])\u0e4d\u0e32")  # ่ + ํ + า -> ่ + ำ
_RE_SARA_AM_BEFORE_TONE = re.compile(r"\u0e33([\u0e48-\u0e4b])")  # ำ + ่ -> ่ + ำ
_RE_TONE_BEFORE_VOWEL = re.compile(
    rf"([{_TONES_AND_MARKS}])([{_UPPER_LOWER_VOWELS}])"
)
_RE_DUPLICATE_MARK = re.compile(r"([\u0e31\u0e34-\u0e3a\u0e47-\u0e4e])\1+")
_RE_ZERO_WIDTH = re.compile(r"[\u200b\u200c\u200d\ufeff]")

# Known Thai & office PDF font aliases -> clean Microsoft Word font names
FONT_ALIAS_MAP: dict[str, str] = {
    "thsarabunnew": "TH Sarabun New",
    "thsarabunpsk": "TH SarabunPSK",
    "thsarabunit9": "TH Sarabun IT๙",
    "sarabun": "Sarabun",
    "angsana": "Angsana New",
    "angsananew": "Angsana New",
    "angsanaupc": "AngsanaUPC",
    "cordia": "Cordia New",
    "cordianew": "Cordia New",
    "cordiaupc": "CordiaUPC",
    "browallia": "Browallia New",
    "browallianew": "Browallia New",
    "browalliaupc": "BrowalliaUPC",
    "dilleniaupc": "DilleniaUPC",
    "eucrosiaupc": "EucrosiaUPC",
    "freesiaupc": "FreesiaUPC",
    "irisupc": "IrisUPC",
    "jasmineupc": "JasmineUPC",
    "kodchiangupc": "KodchiangUPC",
    "lilyupc": "LilyUPC",
    "tahoma": "Tahoma",
    "kanit": "Kanit",
    "prompt": "Prompt",
    "notosansthai": "Noto Sans Thai",
    "notoserifthai": "Noto Serif Thai",
    "sukhumvitset": "Sukhumvit Set",
    "thonburi": "Thonburi",
    "leelawadee": "Leelawadee UI",
    "leelawadeeui": "Leelawadee UI",
    "dbheavent": "DB Heavent",
    "dbadmanx": "DB Adman X",
    "arial": "Arial",
    "arialmt": "Arial",
    "calibri": "Calibri",
    "cambria": "Cambria",
    "timesnewroman": "Times New Roman",
    "timesnewromanpsmt": "Times New Roman",
    "helvetica": "Arial",
    "garuda": "Garuda",
    "norasi": "Norasi",
    "waree": "Waree",
    "loma": "Loma",
    "tlwgtypo": "Tlwg Typo",
}


@dataclass
class NormalizationReport:
    text: str
    pua_fixed: int = 0
    order_fixed: int = 0
    sara_am_fixed: int = 0
    double_sara_e_fixed: int = 0

    @property
    def total_fixes(self) -> int:
        return (
            self.pua_fixed
            + self.order_fixed
            + self.sara_am_fixed
            + self.double_sara_e_fixed
        )


def count_thai_pua(text: str) -> int:
    """Count characters in the Thai PUA range U+F700-U+F71A."""
    return sum(1 for ch in text if ch in THAI_PUA_MAP)


def normalize_thai_text(text: str) -> NormalizationReport:
    """Repair common Thai PDF extraction defects and normalize combining mark order."""
    if not text:
        return NormalizationReport(text="")

    pua_count = count_thai_pua(text)
    out = text.translate(_PUA_TRANS)

    # Remove invisible zero-width joiners/BOM often injected by PDF engines between syllables
    out = _RE_ZERO_WIDTH.sub("", out)

    # Normalize composed forms cleanly without breaking Thai characters
    out = unicodedata.normalize("NFC", out)

    # Fix เ + เ encoded as two single glyphs instead of แ
    out, double_e_count = _RE_DOUBLE_SARA_E.subn("\u0e41", out)

    # Fix decomposed Sara Am (ํ + า) and misplaced tone mark around ำ
    sara_am_count = 0
    out, n1 = _RE_TONE_BEFORE_NIKHAHIT_AA.subn("\\1\u0e33", out)
    sara_am_count += n1
    out, n2 = _RE_NIKHAHIT_SARA_AA.subn("\u0e33", out)
    sara_am_count += n2
    out, n3 = _RE_SARA_AM_BEFORE_TONE.subn("\\1\u0e33", out)
    sara_am_count += n3

    # Fix combining order: vowel (upper/lower) must precede tone mark
    order_count = 0
    for _ in range(3):
        out, swapped = _RE_TONE_BEFORE_VOWEL.subn(r"\2\1", out)
        order_count += swapped
        if swapped == 0:
            break

    # Deduplicate accidentally doubled identical Thai diacritics
    out, dedup = _RE_DUPLICATE_MARK.subn(r"\1", out)
    order_count += dedup

    return NormalizationReport(
        text=out,
        pua_fixed=pua_count,
        order_fixed=order_count,
        sara_am_fixed=sara_am_count,
        double_sara_e_fixed=double_e_count,
    )


def normalize_pdf_font_name(raw_font: str | None) -> str | None:
    """Clean a raw PDF font identifier (e.g. 'BCDFEE+THSarabunNew-Bold') into a Word font name."""
    if not raw_font:
        return None

    name = raw_font.strip()
    # Strip 6-letter PDF subset prefix like "ABCDEF+"
    if "+" in name:
        prefix, rest = name.split("+", 1)
        if len(prefix) == 6 and prefix.isalpha():
            name = rest

    # Strip PostScript style suffixes
    base = re.split(r"[-,_]", name)[0]
    base = re.sub(
        r"(BoldItalic|BoldOblique|Bold|Italic|Oblique|Regular|Medium|Light|SemiBold|ExtraBold|PSMT|MT)$",
        "",
        base,
        flags=re.IGNORECASE,
    ).strip()

    key = re.sub(r"[^a-z0-9]", "", base.lower())
    if key in FONT_ALIAS_MAP:
        return FONT_ALIAS_MAP[key]

    full_key = re.sub(r"[^a-z0-9]", "", name.lower())
    for alias, clean_name in FONT_ALIAS_MAP.items():
        if full_key.startswith(alias):
            return clean_name

    # Fallback: add readable spacing if CamelCase (e.g. "THSarabunNew" -> "TH Sarabun New")
    return base or name


def assess_text_quality(text: str) -> dict:
    """
    Evaluate extracted PDF text quality to detect:
    - empty/scanned pages
    - broken ToUnicode CMap (replacement chars, CID/PUA garbage, Latin-1 mojibake)
    - healthy Thai/English text
    """
    stripped = "".join(text.split())
    total_chars = len(stripped)
    if total_chars == 0:
        return {
            "total_chars": 0,
            "thai_chars": 0,
            "pua_chars": 0,
            "bad_chars": 0,
            "is_empty": True,
            "is_garbled": False,
            "status": "scanned",
        }

    thai_chars = sum(1 for ch in stripped if "\u0e00" <= ch <= "\u0e7f")
    pua_chars = count_thai_pua(stripped)
    # Count replacement chars, non-Thai private-use chars, control chars, or suspicious symbols
    bad_chars = 0
    for ch in stripped:
        code = ord(ch)
        if ch == "\ufffd":
            bad_chars += 1
        elif 0xE000 <= code <= 0xF8FF and ch not in THAI_PUA_MAP:
            bad_chars += 1
        elif code < 0x20:
            bad_chars += 1

    # Detect Thai-encoded-as-TIS620/Windows-874-interpreted-as-Latin-1 mojibake
    # e.g., high density of U+00A1..U+00FB without real Thai or normal European words
    latin_ext_high = sum(1 for ch in stripped if 0x00A1 <= ord(ch) <= 0x00FB)
    mojibake_ratio = latin_ext_high / total_chars if total_chars else 0.0
    bad_ratio = bad_chars / total_chars if total_chars else 0.0

    # Also detect broken CMap where characters are mostly isolated ASCII symbols/boxes
    is_garbled = (
        bad_ratio >= 0.08
        or (mojibake_ratio >= 0.25 and thai_chars == 0)
    )

    if is_garbled:
        status = "garbled"
    elif pua_chars > 0:
        status = "needs_thai_fix"
    else:
        status = "clean"

    return {
        "total_chars": total_chars,
        "thai_chars": thai_chars,
        "pua_chars": pua_chars,
        "bad_chars": bad_chars,
        "is_empty": False,
        "is_garbled": is_garbled,
        "status": status,
    }
