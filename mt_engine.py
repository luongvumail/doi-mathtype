"""Chuyen cong thuc Word (OMML) trong file .docx thanh doi tuong MathType (Equation.DSMT4).

Quy trinh:  OMML -> cay trung gian -> (1) MTEF v5 trong OLE  (2) anh xem truoc WMF.
Hai dau ra cung sinh tu mot cay nen anh xem truoc khop voi noi dung MathType mo ra.
"""
import posixpath
import re
import struct
import unicodedata
import zipfile
from pathlib import Path

from lxml import etree

import mt_preview as pv

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

OLE_REL_TYPE = R_NS + "/oleObject"
IMG_REL_TYPE = R_NS + "/image"

TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)

# ══════════════════════════════════════════════════════════════════════════════
# 1. BANG MA KY TU
# ══════════════════════════════════════════════════════════════════════════════

TF_TEXT = 1       # Times New Roman (upright)
TF_FUNCTION = 2   # Times New Roman (upright: sin, cos, dau phay, dau hai cham)
TF_VARIABLE = 3   # Times New Roman (italic)
TF_LCGREEK = 4    # Symbol (italic)
TF_UCGREEK = 5    # Symbol (upright)
TF_SYMBOL = 6     # Symbol (upright)
TF_VECTOR = 7     # Times New Roman (bold)
TF_NUMBER = 8     # Times New Roman (upright)
TF_MTEXTRA = 11   # MT Extra

# 30 thong so gian cach theo % lay nguyen tu EQN_PREFS cua MathType 7.4 chuan (61 bytes)
_STD_SPACING_HEX = (
    "1e 41 50 f4 15 0f 41 00 f4 45 f4 25 f4 8f 42 5f "
    "41 00 f4 10 0f 43 5f 41 00 f4 8f 45 f4 2a 5f 48 "
    "f4 8f 41 00 f4 10 0f 40 f4 8f 41 7f 48 f4 10 0f "
    "41 2a 5f 44 5f 45 f4 5f 45 f4 5f 41 0f"
)
_STD_SPACING_NIBBLES = [
    int(c, 16) for c in _STD_SPACING_HEX.replace(" ", "")
]

_STD_STYLES = bytes.fromhex(
    "0c 01 00 01 00 01 02 02 02 02 00 02 00 01 01 01 00 03 00 01 00 04 00 00"
)

# Ky tu co ma 8-bit xac minh theo bang ma Symbol / MT Extra / MathType chuan
_EXACT_CHAR8: dict[str, tuple[int, int, int | None]] = {
    "=": (TF_SYMBOL, 0x003D, 0x3D),
    "+": (TF_SYMBOL, 0x002B, 0x2B),
    "-": (TF_SYMBOL, 0x2212, 0x2D),
    "−": (TF_SYMBOL, 0x2212, 0x2D),
    "–": (TF_SYMBOL, 0x2212, 0x2D),
    "⋅": (TF_SYMBOL, 0x22C5, 0xD7),
    "·": (TF_SYMBOL, 0x22C5, 0xD7),
    "±": (TF_SYMBOL, 0x00B1, 0xB1),
    "∓": (TF_MTEXTRA, 0x2213, 0x6D),
    "<": (TF_SYMBOL, 0x003C, 0x3C),
    ">": (TF_SYMBOL, 0x003E, 0x3E),
    "≤": (TF_SYMBOL, 0x2264, 0xA3),
    "≥": (TF_SYMBOL, 0x2265, 0xB3),
    "≠": (TF_SYMBOL, 0x2260, 0xB9),
    "⇒": (TF_SYMBOL, 0x21D2, 0xDE),
    "⇔": (TF_SYMBOL, 0x21D4, 0xDB),
    "∈": (TF_SYMBOL, 0x2208, 0xCE),
    "⋯": (TF_MTEXTRA, 0x22EF, 0x4C),
    "⋮": (TF_MTEXTRA, 0x22EE, 0x4D),
    "Δ": (TF_UCGREEK, 0x0394, 0x44),
    "∆": (TF_UCGREEK, 0x0394, 0x44),
    "δ": (TF_LCGREEK, 0x03B4, 0x64),
    "×": (TF_SYMBOL, 0x00D7, 0xB4),
    "÷": (TF_SYMBOL, 0x00F7, 0xB8),
    "≈": (TF_SYMBOL, 0x2248, 0xBB),
    "≡": (TF_SYMBOL, 0x2261, 0xBA),
    "∞": (TF_SYMBOL, 0x221E, 0xA5),
    "°": (TF_SYMBOL, 0x00B0, 0xB0),
    "→": (TF_SYMBOL, 0x2192, 0xAE),
    "←": (TF_SYMBOL, 0x2190, 0xAC),
    "↔": (TF_SYMBOL, 0x2194, 0xAB),
    "⇐": (TF_SYMBOL, 0x21D0, 0xDC),
    "∉": (TF_SYMBOL, 0x2209, 0xCF),
    "⊂": (TF_SYMBOL, 0x2282, 0xCC),
    "⊆": (TF_SYMBOL, 0x2286, 0xCD),
    "⊃": (TF_SYMBOL, 0x2283, 0xC9),
    "⊇": (TF_SYMBOL, 0x2287, 0xCA),
    "∪": (TF_SYMBOL, 0x222A, 0xC8),
    "∩": (TF_SYMBOL, 0x2229, 0xC7),
    "∅": (TF_SYMBOL, 0x2205, 0xC6),
    "∀": (TF_SYMBOL, 0x2200, 0x22),
    "∃": (TF_SYMBOL, 0x2203, 0x24),
    "⊥": (TF_SYMBOL, 0x22A5, 0x5E),
    "∠": (TF_SYMBOL, 0x2220, 0xD0),
    "…": (TF_SYMBOL, 0x2026, 0xBC),
    "∂": (TF_SYMBOL, 0x2202, 0xB6),
    "∇": (TF_SYMBOL, 0x2207, 0xD1),
    "∧": (TF_SYMBOL, 0x2227, 0xD9),
    "∨": (TF_SYMBOL, 0x2228, 0xDA),
    "α": (TF_LCGREEK, 0x03B1, 0x61),
    "β": (TF_LCGREEK, 0x03B2, 0x62),
    "γ": (TF_LCGREEK, 0x03B3, 0x67),
    "ε": (TF_LCGREEK, 0x03B5, 0x65),
    "ϵ": (TF_LCGREEK, 0x03B5, 0x65),
    "ζ": (TF_LCGREEK, 0x03B6, 0x7A),
    "η": (TF_LCGREEK, 0x03B7, 0x68),
    "θ": (TF_LCGREEK, 0x03B8, 0x71),
    "ι": (TF_LCGREEK, 0x03B9, 0x69),
    "κ": (TF_LCGREEK, 0x03BA, 0x6B),
    "λ": (TF_LCGREEK, 0x03BB, 0x6C),
    "μ": (TF_LCGREEK, 0x03BC, 0x6D),
    "ν": (TF_LCGREEK, 0x03BD, 0x6E),
    "ξ": (TF_LCGREEK, 0x03BE, 0x78),
    "π": (TF_LCGREEK, 0x03C0, 0x70),
    "ρ": (TF_LCGREEK, 0x03C1, 0x72),
    "σ": (TF_LCGREEK, 0x03C3, 0x73),
    "τ": (TF_LCGREEK, 0x03C4, 0x74),
    "υ": (TF_LCGREEK, 0x03C5, 0x75),
    "φ": (TF_LCGREEK, 0x03C6, 0x66),
    "ϕ": (TF_LCGREEK, 0x03C6, 0x66),
    "χ": (TF_LCGREEK, 0x03C7, 0x63),
    "ψ": (TF_LCGREEK, 0x03C8, 0x79),
    "ω": (TF_LCGREEK, 0x03C9, 0x77),
    "Α": (TF_UCGREEK, 0x0391, 0x41),
    "Β": (TF_UCGREEK, 0x0392, 0x42),
    "Γ": (TF_UCGREEK, 0x0393, 0x47),
    "Ε": (TF_UCGREEK, 0x0395, 0x45),
    "Ζ": (TF_UCGREEK, 0x0396, 0x5A),
    "Η": (TF_UCGREEK, 0x0397, 0x48),
    "Θ": (TF_UCGREEK, 0x0398, 0x51),
    "Ι": (TF_UCGREEK, 0x0399, 0x49),
    "Κ": (TF_UCGREEK, 0x039A, 0x4B),
    "Λ": (TF_UCGREEK, 0x039B, 0x4C),
    "Μ": (TF_UCGREEK, 0x039C, 0x4D),
    "Ν": (TF_UCGREEK, 0x039D, 0x4E),
    "Ξ": (TF_UCGREEK, 0x039E, 0x58),
    "Ο": (TF_UCGREEK, 0x039F, 0x4F),
    "Π": (TF_UCGREEK, 0x03A0, 0x50),
    "Ρ": (TF_UCGREEK, 0x03A1, 0x52),
    "Σ": (TF_UCGREEK, 0x03A3, 0x53),
    "Τ": (TF_UCGREEK, 0x03A4, 0x54),
    "Υ": (TF_UCGREEK, 0x03A5, 0x55),
    "Φ": (TF_UCGREEK, 0x03A6, 0x46),
    "Χ": (TF_UCGREEK, 0x03A7, 0x43),
    "Ψ": (TF_UCGREEK, 0x03A8, 0x59),
    "Ω": (TF_UCGREEK, 0x03A9, 0x57),
    "∥": (TF_SYMBOL, 0x2225, None),
    "△": (TF_UCGREEK, 0x0394, 0x44),
    "∽": (None, 0x223D, None),
    "≅": (TF_SYMBOL, 0x2245, 0x40),
    "∼": (TF_SYMBOL, 0x223C, 0x7E),
    "∝": (TF_SYMBOL, 0x221D, 0xB5),
    "⊄": (TF_SYMBOL, 0x2284, 0xCB),
    "′": (TF_SYMBOL, 0x2032, 0xA2),
    "″": (TF_SYMBOL, 0x2033, 0xB2),
    "∑": (TF_SYMBOL, 0x2211, 0xE5),
    "∏": (TF_SYMBOL, 0x220F, 0xD5),
    "∫": (TF_SYMBOL, 0x222B, 0xF2),
    "⟨": (TF_SYMBOL, 0x2329, 0xE1),
    "⟩": (TF_SYMBOL, 0x232A, 0xF1),
    "↑": (TF_SYMBOL, 0x2191, 0xAD),
    "↓": (TF_SYMBOL, 0x2193, 0xAF),
    "¬": (TF_SYMBOL, 0x00AC, 0xD8),
    "∋": (TF_SYMBOL, 0x220B, 0x27),
    "∴": (TF_SYMBOL, 0x2234, 0x5C),
    "•": (TF_SYMBOL, 0x2022, 0xB7),
    "≃": (TF_SYMBOL, 0x2245, 0x40),
    "↦": (TF_SYMBOL, 0x2192, 0xAE),
    "⋱": (TF_MTEXTRA, 0x22F1, 0x4E),
    "∦": (TF_SYMBOL, 0x2226, None),
    "∵": (TF_SYMBOL, 0x2235, None),
    "∄": (TF_SYMBOL, 0x2204, None),
    "≢": (TF_SYMBOL, 0x2262, None),
    "ℓ": (TF_MTEXTRA, 0x2113, 0x6C),
    "ℏ": (TF_MTEXTRA, 0x210F, 0x68),
    "‖": (TF_SYMBOL, 0x2016, None),
    "⌊": (TF_SYMBOL, 0x230A, None),
    "⌋": (TF_SYMBOL, 0x230B, None),
    "⌈": (TF_SYMBOL, 0x2308, None),
    "⌉": (TF_SYMBOL, 0x2309, None),
}

_BB = {"ℕ": "N", "ℤ": "Z", "ℚ": "Q", "ℝ": "R", "ℂ": "C"}
_KNOWN_FUNCS = (
    "arcsin", "arccos", "arctan", "cotg", "sin", "cos", "tan", "cot", "tg",
    "log", "ln", "lg", "lim", "max", "min", "exp", "det", "mod",
)
_VN_TEXT_WORDS = {"BCNN", "UCLN"}
_ALIASES = {"∘": "°", "˚": "°", "’": "′", "'": "′", "∆": "Δ", "–": "−", "-": "−", "—": "−", "·": "⋅", "⟹": "⇒", "⟸": "⇐", "⟺": "⇔", "⟶": "→", "⟵": "←", "⟷": "↔", "⩽": "≤", "⩾": "≥", "∡": "∠", "∗": "*", "∙": "⋅", "⋆": "*", "∖": "\\", "ᔕ": "∽"}
_SPACES = {" ", "\u00a0", "\u2002", "\u2003", "\u2004", "\u2005", "\u2006", "\u2009", "\u200a", "\u205f"}
_SPACES |= {chr(c) for c in range(0x2000, 0x200B)} | {"\u3000"}
_QUADS = {"\u2001", "\u2003", "\u3000"}
_EN_SPACES = {"\u2000", "\u2002"}
_INVISIBLE = {"\u200b", "\u2061", "\u2062", "\u2063", "\u2064", "&"}

_BIN = set("+−±∓×÷⋅∩∪")
_REL = set("=≠<>≤≥≈≡≢≅≃∼∽∝⇒⇐⇔→←↔↦∈∉∋⊂⊆⊃⊇⊄⊥∥∦")


class Ch:
    """Mot ky tu trong cay cong thuc."""
    __slots__ = ("ch", "tf", "mtcode", "f8", "style")

    def __init__(self, ch, tf, mtcode, f8=None, style=""):
        self.ch, self.tf, self.mtcode, self.f8, self.style = ch, tf, mtcode, f8, style


def _make_space(style: str) -> Ch:
    """Dau cach sach dung Times New Roman (0x0020) giong het MathType chuan."""
    return Ch(" ", TF_TEXT, 0x0020, None, style)


def _is_greek(ch: str) -> bool:
    return "\u0370" <= ch <= "\u03FF"


def _has_vn_diacritic(word: str) -> bool:
    return any(ord(c) > 127 and c.isalpha() and not _is_greek(c) and c not in _BB for c in word)


_TEXT_PUNCT_KEEP = {"–", "—", "’", "‘", "“", "”"}


def _classify(ch, mode):
    """mode: 'math' (nghieng), 'plain', 'bold', 'text', 'func', 'bb'."""
    if mode == "text":
        if ch in _SPACES:
            return _make_space("space_text")
        if ch in _BB:
            letter = _BB[ch]
            code = {"N": 0x2115, "Z": 0x2124, "Q": 0x211A, "R": 0x211D, "C": 0x2102}[letter]
            return Ch(letter, None, code, ord(letter), "bb")
        if ord(ch) > 127 and ch not in _TEXT_PUNCT_KEEP:
            mapped = _ALIASES.get(ch, ch)
            if mapped == "∽":
                return Ch("∽", None, 0x223D, None, "yu")
            if mapped in _EXACT_CHAR8:
                tf, mt, f8 = _EXACT_CHAR8[mapped]
                return Ch(mapped, tf, mt, f8)
            if mapped != ch:
                return Ch(mapped, TF_TEXT, ord(mapped), None)
        return Ch(ch, TF_TEXT, ord(ch), None)
    if ch in _SPACES:
        return _make_space("space_math")
    ch = _ALIASES.get(ch, ch)
    if ch in _BB or (mode == "bb" and ch in "NZQRC"):
        letter = _BB.get(ch, ch)
        code = {"N": 0x2115, "Z": 0x2124, "Q": 0x211A, "R": 0x211D, "C": 0x2102}[letter]
        return Ch(letter, None, code, ord(letter), "bb")
    if ch == "∽":
        return Ch("∽", None, 0x223D, None, "yu")
    if ch in _EXACT_CHAR8:
        tf, mt, f8 = _EXACT_CHAR8[ch]
        return Ch(ch, tf, mt, f8)
    if ch.isdigit():
        return Ch(ch, TF_NUMBER, ord(ch))
    if mode == "func":
        return Ch(ch, TF_FUNCTION, ord(ch))
    if ch.isascii() and ch.isalpha():
        tf = {"plain": TF_TEXT, "bold": TF_VECTOR}.get(mode, TF_VARIABLE)
        return Ch(ch, tf, ord(ch))
    if ch in ",:;.":
        return Ch(ch, TF_FUNCTION, ord(ch))
    if ch in "()[]{}|/":
        f8 = ord(ch)
        return Ch(ch, TF_SYMBOL, ord(ch), f8)
    return Ch(ch, TF_TEXT, ord(ch))


def _chars(text, mode):
    text = "".join(c for c in text if c not in _INVISIBLE or mode == "text")
    text = "".join(unicodedata.normalize("NFKC", c) if 0x1D400 <= ord(c) <= 0x1D7FF else c for c in text)
    out, i = [], 0
    while i < len(text):
        ch = text[i]
        if ch in _SPACES:
            if mode == "text":
                out.append(_make_space("space_text"))
            elif ch in _QUADS:
                out.extend(_make_space("space_keep") for _ in range(3))
            elif ch in _EN_SPACES:
                out.extend(_make_space("space_keep") for _ in range(2))
            else:
                out.append(_make_space("space_math"))
            i += 1
            continue

        if mode in ("math", "plain") and ch.isalpha() and not _is_greek(ch) and ch not in _BB:
            j = i
            while j < len(text) and text[j].isalpha() and not _is_greek(text[j]) and text[j] not in _BB:
                j += 1
            word = text[i:j]
            if _has_vn_diacritic(word) or word in _VN_TEXT_WORDS:
                out.extend(_classify(c, "text") for c in word)
                i = j
                continue
            fn = next((f for f in _KNOWN_FUNCS if text.startswith(f, i)), None)
            if fn:
                out.extend(_classify(c, "func") for c in fn)
                i += len(fn)
                continue

        out.append(_classify(ch, mode))
        i += 1
    return out


# ══════════════════════════════════════════════════════════════════════════════
# 2. OMML -> CAY TRUNG GIAN + DON KHOANG TRANG THUA
# ══════════════════════════════════════════════════════════════════════════════

def _m(local):
    return f"{{{M_NS}}}{local}"


def _prop(node, pr, name, default=None):
    el = node.find(f"{_m(pr)}/{_m(name)}")
    if el is None:
        return default
    return el.get(_m("val"), "")


def _on(value):
    return value is not None and value not in ("0", "off", "false")


def _arg(node, name):
    el = node.find(_m(name))
    return _parse_row_raw(el) if el is not None else []


def _parse_row_raw(node):
    row = []
    for child in node:
        if not isinstance(child.tag, str):
            continue
        row.extend(_parse_node(child))
    return row


def _is_space(node) -> bool:
    return isinstance(node, Ch) and node.ch == " "


def _is_op(node) -> bool:
    return isinstance(node, Ch) and node.tf != TF_TEXT and (node.ch in _BIN or node.ch in _REL)


def _is_text_char(node) -> bool:
    return isinstance(node, Ch) and node.tf == TF_TEXT and node.ch != " "


def _is_condition_fence(node) -> bool:
    """Nhan dien cum dieu kien dang (a != 0), (A, B >= 0), (n thua so a, ...) de giu khoang tho."""
    if not (isinstance(node, tuple) and node[0] == "fence" and node[1] == "(" and node[2] == ")"):
        return False
    for it in node[3]:
        if isinstance(it, Ch) and (it.ch in _REL or (it.tf == TF_TEXT and it.ch.isalpha())):
            return True
    return False


def _clean_spaces(row):
    """Loai bo khoang trang thua quanh toan tu/dau cau de MathType tu dan cach chuan."""
    cleaned = []
    for node in row:
        if isinstance(node, Ch):
            cleaned.append(node)
        else:
            kind = node[0]
            if kind == "frac":
                cleaned.append(("frac", _clean_spaces(node[1]), _clean_spaces(node[2])))
            elif kind == "root":
                cleaned.append(("root", _clean_spaces(node[1]), _clean_spaces(node[2]) if node[2] else None))
            elif kind == "script":
                cleaned.append((
                    "script",
                    _clean_spaces(node[1]) if node[1] else None,
                    _clean_spaces(node[2]) if node[2] else None,
                ))
            elif kind == "fence":
                cleaned.append(("fence", node[1], node[2], _clean_spaces(node[3])))
            elif kind == "matrix":
                cleaned.append(("matrix", [[_clean_spaces(c) for c in r] for r in node[1]], node[2]))
            elif kind == "pile":
                cleaned.append(("pile", [_clean_spaces(r) for r in node[1]]))
            elif kind == "over":
                cleaned.append(("over", node[1], _clean_spaces(node[2])))
            elif kind == "big":
                cleaned.append((
                    "big", node[1],
                    _clean_spaces(node[2]) if node[2] else None,
                    _clean_spaces(node[3]) if node[3] else None,
                    _clean_spaces(node[4]),
                ))
            elif kind == "lim":
                cleaned.append((
                    "lim",
                    _clean_spaces(node[1]),
                    _clean_spaces(node[2]) if node[2] else None,
                    _clean_spaces(node[3]) if node[3] else None,
                ))
            else:
                cleaned.append(node)

    while cleaned and _is_space(cleaned[0]):
        cleaned.pop(0)
    while cleaned and _is_space(cleaned[-1]):
        cleaned.pop()

    out = []
    i = 0
    n = len(cleaned)
    while i < n:
        if not _is_space(cleaned[i]):
            out.append(cleaned[i])
            i += 1
            continue

        j = i
        while j < n and _is_space(cleaned[j]):
            j += 1
        run = cleaned[i:j]
        prev = out[-1] if out else None
        nxt = cleaned[j] if j < n else None
        i = j

        has_keep = any(c.style == "space_keep" for c in run)
        has_text = any(c.style == "space_text" for c in run)
        explicit_gap = has_keep or len(run) >= 2

        if not has_keep and (_is_op(prev) or _is_op(nxt)):
            continue

        if has_text or _is_text_char(prev) or _is_text_char(nxt):
            count = min(len(run), 3) if has_keep else 1
            out.extend(_make_space("space_text") for _ in range(count))
            continue

        if isinstance(nxt, tuple) and nxt[0] == "script":
            continue

        if _is_condition_fence(nxt):
            count = max(len(run), 3)
            out.extend(_make_space("space_keep") for _ in range(min(count, 3)))
            continue

        if not explicit_gap:
            if isinstance(prev, Ch) and prev.ch in "([{":
                continue
            if isinstance(nxt, Ch) and nxt.ch in ")]},;:.":
                continue
            if isinstance(prev, Ch) and prev.tf == TF_FUNCTION and prev.ch in ",;:":
                continue
            if isinstance(prev, Ch) and prev.tf == TF_FUNCTION and prev.ch.isalpha():
                continue

        count = min(len(run), 3) if explicit_gap else 1
        out.extend(_make_space("space_keep") for _ in range(count))

    return out


def parse_row(node):
    return _clean_spaces(_parse_row_raw(node))


_ACCENTS = {
    "\u0302": "hat", "^": "hat", "ˆ": "hat",
    "\u0304": "bar", "\u0305": "bar", "¯": "bar", "ˉ": "bar",
    "\u20d7": "vec", "→": "vec", "\u20d1": "vec",
    "\u0303": "tilde", "~": "tilde",
    "\u0311": "arc", "\u23dc": "arc", "⌒": "arc", "⌢": "arc", "\u0361": "arc",
}


def _parse_node(node):
    ns, local = etree.QName(node).namespace, etree.QName(node).localname
    if ns != M_NS:
        return [] if local in ("rPr", "del", "moveFrom") else _parse_row_raw(node)
    if local.endswith("Pr") or local == "phant":
        return []
    if local == "r":
        rpr = node.find(_m("rPr"))
        mode = "math"
        if rpr is not None:
            sty = _prop(node, "rPr", "sty")
            if _on(_prop(node, "rPr", "nor")):
                mode = "text"
            elif _prop(node, "rPr", "scr") == "double-struck":
                mode = "bb"
            elif sty == "p":
                mode = "plain"
            elif sty in ("b", "bi"):
                mode = "bold"
        text = "".join(t.text or "" for t in node if etree.QName(t).localname == "t")
        return _chars(text, mode)
    if local == "t":
        return _chars(node.text or "", "math")
    if local == "f":
        kind = _prop(node, "fPr", "type", "bar")
        num, den = _arg(node, "num"), _arg(node, "den")
        if kind == "lin":
            return num + _chars("/", "math") + den
        if kind == "noBar":
            return [("matrix", [[num], [den]], ["center"])]
        return [("frac", num, den)]
    if local == "rad":
        index = [] if _on(_prop(node, "radPr", "degHide")) else _arg(node, "deg")
        return [("root", _arg(node, "e"), index or None)]
    if local in ("sSup", "sSub", "sSubSup", "sPre"):
        base = _arg(node, "e")
        sub = _arg(node, "sub") if local != "sSup" else None
        sup = _arg(node, "sup") if local != "sSub" else None
        if local == "sSup" and len(sup) == 1 and isinstance(sup[0], Ch) and sup[0].ch == "°":
            return base + sup
        script = ("script", sub or None, sup or None)
        return [script] + base if local == "sPre" else base + [script]
    if local == "d":
        beg = _prop(node, "dPr", "begChr", "(")
        end = _prop(node, "dPr", "endChr", ")")
        sep = _prop(node, "dPr", "sepChr", "|")
        body = []
        for i, e in enumerate(node.findall(_m("e"))):
            if i and sep:
                body += _chars(sep, "plain")
            body += _parse_row_raw(e)
        return [("fence", beg, end, body)]
    if local == "m":
        aligns = []
        for mc in node.findall(f"{_m('mPr')}/{_m('mcs')}/{_m('mc')}"):
            count = int(_prop(mc, "mcPr", "count", "1") or 1)
            aligns += [_prop(mc, "mcPr", "mcJc", "center")] * count
        rows = [[_parse_row_raw(e) for e in mr.findall(_m("e"))] for mr in node.findall(_m("mr"))]
        rows = [r for r in rows if r]
        return [("matrix", rows, aligns or ["center"] * max(len(r) for r in rows))] if rows else []
    if local == "eqArr":
        rows = [_parse_row_raw(e) for e in node.findall(_m("e"))]
        return [("pile", rows)] if rows else []
    if local == "func":
        name = _arg(node, "fName")
        return name + _arg(node, "e")
    if local == "nary":
        op = _prop(node, "naryPr", "chr", "∫") or "∫"
        lower = [] if _on(_prop(node, "naryPr", "subHide")) else _arg(node, "sub")
        upper = [] if _on(_prop(node, "naryPr", "supHide")) else _arg(node, "sup")
        if op in "∫∑∏":
            return [("big", op, lower or None, upper or None, _arg(node, "e"))]
        return _chars(op, "math") + [("script", lower or None, upper or None)] + _arg(node, "e")
    if local in ("limLow", "limUpp"):
        lim = _arg(node, "lim")
        return [("lim", _arg(node, "e"), lim if local == "limLow" else None, lim if local == "limUpp" else None)]
    if local == "acc":
        ch = _prop(node, "accPr", "chr", "\u0302")
        kind = _ACCENTS.get(ch)
        if kind is None:
            raise ValueError(f"chua ho tro dau mu U+{ord(ch[:1] or ' '):04X}")
        return [("over", kind, _arg(node, "e"))]
    if local == "bar":
        kind = "under" if _prop(node, "barPr", "pos", "bot") == "bot" else "bar"
        return [("over", kind, _arg(node, "e"))]
    if local == "groupChr":
        ch = _prop(node, "groupChrPr", "chr", "\u23df")
        kind = _ACCENTS.get(ch)
        if kind is None:
            raise ValueError("chua ho tro ngoac nhom ngang")
        return [("over", kind, _arg(node, "e"))]
    return _parse_row_raw(node)


# ══════════════════════════════════════════════════════════════════════════════
# 3. CAY -> ANH XEM TRUOC (WMF) — HIEU CHINH THEO MATHTYPE 7.4 CHUAN
# ══════════════════════════════════════════════════════════════════════════════

def _symbol_box(c, size):
    if c.ch == " ":
        return pv.space(0.25 * size)
    if c.style == "bb":
        return pv.double_struck(c.ch, size)
    if c.style == "yu":
        return pv.yugothic_symbol(c.ch, size)
    if c.tf == TF_MTEXTRA:
        drawn = pv.drawn_symbol(c.ch, size)
        if drawn:
            return drawn
        g = pv.glyph("X", c.f8, size)
        if c.ch == "⋯":
            return pv.hbox([pv.space(0.08 * size), g, pv.space(0.08 * size)])
        return g
    if c.tf in (TF_SYMBOL, TF_LCGREEK, TF_UCGREEK):
        drawn = pv.drawn_symbol(c.ch, size)
        if drawn:
            return drawn
        if c.f8 is not None:
            return pv.glyph("SI" if c.tf == TF_LCGREEK else "S", c.f8, size)
        return pv.glyph("R", c.ch, size)
    face = {TF_VARIABLE: "I", TF_VECTOR: "B"}.get(c.tf, "R")
    return pv.glyph(face, c.ch, size)


# Bu do nghieng phia tren-phai cua chu Times New Roman Italic truoc dau phay (′, ″), don vi em
_PRIME_ITALIC_GAP = {
    "f": 0.16, "d": 0.115, "V": 0.115, "Y": 0.11, "W": 0.10, "T": 0.095, "F": 0.09,
    "C": 0.08, "U": 0.085, "N": 0.08, "M": 0.08, "H": 0.08, "K": 0.08, "l": 0.08,
    "I": 0.075, "J": 0.075, "X": 0.075, "Z": 0.07, "E": 0.065, "P": 0.065, "S": 0.065,
    "G": 0.065, "O": 0.06, "Q": 0.06, "t": 0.06, "B": 0.05, "D": 0.055, "R": 0.05,
    "k": 0.055, "r": 0.055, "y": 0.05, "v": 0.05, "w": 0.05, "i": 0.05, "j": 0.05,
    "A": 0.015, "L": 0.02,
}


def layout(row, size, full, level=0):
    boxes = []
    prev = None
    n_row = len(row)
    for idx_n, node in enumerate(row):
        if isinstance(node, Ch):
            box = _symbol_box(node, size)
            if node.tf != TF_TEXT and (node.ch in _REL or node.ch in _BIN):
                unary = node.ch in "+−±∓" and (
                    prev is None
                    or (isinstance(prev, Ch) and (prev.ch in _REL or prev.ch in _BIN or prev.ch in "([{,;: "))
                )
                if not unary:
                    if level == 0:
                        if node.ch == "∽":
                            gap = 0.06 * size
                        elif node.ch in _REL:
                            gap = 0.23 * size
                        elif node.ch == "⋅":
                            gap = 0.14 * size
                        else:
                            gap = 0.19 * size
                    else:
                        gap = (0.09 if node.ch in _REL else 0.07) * size
                    boxes += [pv.space(gap), box, pv.space(gap)]
                    prev = node
                    continue
                elif idx_n + 1 < n_row:
                    # Dau mot ngoi (-7, -8, (-2)^3, -7/5): them khoang tho nhe sau dau de khong sat so/phan so
                    nxt_node = row[idx_n + 1]
                    if not (isinstance(nxt_node, Ch) and nxt_node.ch in " )]},;:."):
                        u_gap = (0.085 if level == 0 else 0.05) * size
                        boxes += [box, pv.space(u_gap)]
                        prev = node
                        continue

            if node.tf == TF_FUNCTION and node.ch in ",;" and level == 0:
                boxes += [box, pv.space(0.22 * size)]
                prev = node
                continue

            if node.tf == TF_FUNCTION and node.ch == ":" and level == 0:
                boxes += [pv.space(0.15 * size), box, pv.space(0.18 * size)]
                prev = node
                continue

            if node.ch != " " and isinstance(prev, Ch) and prev.ch != " ":
                if node.ch in ("′", "″"):
                    # Bu do nghieng (italic correction) truoc dau phay de khong cham dinh chu nghieng (d', C', f', V'...)
                    if prev.tf in (TF_VARIABLE, TF_LCGREEK):
                        ic = _PRIME_ITALIC_GAP.get(prev.ch, 0.045)
                        if ic > 0:
                            boxes.append(pv.space(ic * size))
                    elif prev.tf in (TF_TEXT, TF_FUNCTION, TF_UCGREEK, TF_VECTOR, TF_NUMBER):
                        boxes.append(pv.space(0.03 * size))
                elif prev.ch in ("′", "″") and node.tf in (TF_VARIABLE, TF_LCGREEK, TF_UCGREEK, TF_NUMBER, TF_TEXT):
                    # Khoang tho nhe sau dau phay truoc ky tu tiep theo (vd A'B', B'C', C'A', a'x)
                    boxes.append(pv.space(0.04 * size))
                elif node.tf == TF_FUNCTION and node.ch.isalpha() and prev.tf != TF_FUNCTION:
                    boxes.append(pv.space(0.13 * size))
                elif prev.tf == TF_FUNCTION and prev.ch.isalpha() and node.tf != TF_FUNCTION:
                    if node.ch not in "([":
                        boxes.append(pv.space(0.14 * size))
                elif prev.tf == TF_NUMBER and node.tf in (TF_VARIABLE, TF_LCGREEK, TF_UCGREEK):
                    boxes.append(pv.space(0.03 * size))
                elif prev.tf in (TF_VARIABLE, TF_LCGREEK) and node.tf in (TF_VARIABLE, TF_LCGREEK):
                    boxes.append(pv.space(0.025 * size))
                elif prev.tf in (TF_VARIABLE, TF_LCGREEK) and node.ch in ")]}|":
                    boxes.append(pv.space(0.04 * size))
            elif (
                node.ch != " "
                and isinstance(prev, tuple)
                and prev[0] == "frac"
                and node.tf == TF_TEXT
                and node.ch.isalpha()
            ):
                boxes.append(pv.space(0.08 * size))
            elif (
                node.ch != " "
                and isinstance(prev, tuple)
                and prev[0] == "script"
                and node.ch not in ")]},;:.!?"
            ):
                # Them khoang tho sau chi so duoi/tren (vd x_2 y_2, d_1 d_2, A^2 B)
                # Dac biet chu in nghieng co duoi nho sang trai (y, f, j, p, g, q) de tranh cham chi so duoi
                has_sub = bool(prev[1])
                if has_sub and node.tf == TF_VARIABLE and node.ch in "fjpqy":
                    boxes.append(pv.space(0.11 * size))
                elif has_sub and node.tf == TF_VARIABLE and node.ch in "g":
                    boxes.append(pv.space(0.06 * size))
                elif node.tf in (TF_VARIABLE, TF_LCGREEK, TF_UCGREEK, TF_NUMBER, TF_TEXT):
                    boxes.append(pv.space(0.035 * size))

            boxes.append(box)
        elif node[0] == "script":
            base = boxes.pop() if boxes else pv.Box()
            italic_base = isinstance(prev, Ch) and prev.tf in (TF_VARIABLE, TF_LCGREEK)
            small = full * (0.58 if level == 0 else 0.42)
            sub = layout(node[1], small, full, level + 1) if node[1] else None
            sup = layout(node[2], small, full, level + 1) if node[2] else None
            boxes.append(pv.scripts(base, sub, sup, size, italic_base=italic_base))
        else:
            if isinstance(prev, Ch) and prev.ch != " ":
                if prev.tf == TF_FUNCTION and prev.ch.isalpha():
                    if not (node[0] == "fence" and node[1] == "("):
                        boxes.append(pv.space(0.14 * size))
                elif prev.tf == TF_TEXT and prev.ch.isalpha() and node[0] in ("over", "frac", "root"):
                    boxes.append(pv.space(0.09 * size))
                elif prev.tf in (TF_VARIABLE, TF_LCGREEK) and node[0] in ("frac", "root", "fence", "over"):
                    boxes.append(pv.space(0.03 * size))
            boxes.append(_layout_struct(node, size, full, level))
        prev = node

    out = pv.hbox(boxes)
    if level > 0 and boxes:
        # Khung dong cua chi so tren/duoi (58% / 42%) theo font Times New Roman
        out.a = max(out.a, 0.92 * size)
        out.d = max(out.d, 0.30 * size)
    return out


def _layout_struct(node, size, full, level):
    kind = node[0]
    sub = lambda row: layout(row, size, full, level)
    small = lambda row: layout(row, full * (0.58 if level == 0 else 0.42), full, level + 1)
    slot = lambda row: sub(row) if row else pv.Box(0.5 * size, 0.6 * size, 0)
    if kind == "frac":
        return pv.fraction(slot(node[1]), slot(node[2]), size)
    if kind == "root":
        return pv.root(slot(node[1]), small(node[2]) if node[2] else None, size)
    if kind == "fence":
        return pv.fenced(sub(node[3]), node[1], node[2], size)
    if kind == "matrix":
        return pv.grid([[sub(c) for c in r] for r in node[1]], node[2], size)
    if kind == "pile":
        return pv.grid([[sub(r)] for r in node[1]], ["left"], size)
    if kind == "over":
        return pv.over_mark(sub(node[2]), node[1], size)
    if kind == "big":
        op = _EXACT_CHAR8[node[1]][2]
        lo = small(node[2]) if node[2] else None
        up = small(node[3]) if node[3] else None
        return pv.hbox([pv.big_operator(op, lo, up, node[1] == "∫", size), pv.space(0.12 * size), sub(node[4])])
    if kind == "lim":
        base = sub(node[1])
        lo = small(node[2]) if node[2] else None
        up = small(node[3]) if node[3] else None
        w = max(base.w, lo.w if lo else 0, up.w if up else 0)
        out = pv.Box(w)
        out.put(base, (w - base.w) / 2, 0)
        if lo:
            out.put(lo, (w - lo.w) / 2, base.d + 0.08 * size + lo.a)
        if up:
            out.put(up, (w - up.w) / 2, -base.a - 0.08 * size - up.d)
        return out
    raise ValueError(f"nut khong ho tro: {kind}")


def _has_line_descender(row) -> bool:
    for node in row:
        if isinstance(node, Ch) and node.ch in "gjpqy,;":
            return True
        if isinstance(node, Ch) and "\u0323" in unicodedata.normalize("NFD", node.ch):
            return True
    return False


def render_preview(row, font_pt):
    """Tra ve (wmf_bytes, rong_pt, cao_pt, phan_duoi_pt)."""
    s = float(font_pt)
    box = layout(row, s, s)
    # Khung dong toi thieu cua dong cong thuc MathType (khop 14pt, pos=-6; co descender -> pos=-10)
    box.a = max(box.a, 0.85 * s)
    if _has_line_descender(row):
        box.d = max(box.d, 0.35 * s)
    else:
        box.d = max(box.d, 0.19 * s)
    return pv.to_wmf(box)


# ══════════════════════════════════════════════════════════════════════════════
# 4. CAY -> MTEF v5
# ══════════════════════════════════════════════════════════════════════════════

def _build_eqn_prefs(full_pt: int) -> bytes:
    def enc_num(unit: int, digits: str) -> list[int]:
        arr = [unit]
        for ch in digits:
            arr.append(0x0A if ch == "." else int(ch))
        arr.append(0x0F)
        return arr

    # Ty le chuan lay nguyen tu MathType 7.4 (Full=pt, Sub=58%, Sub2=42%, Sym=150%, SubSym=100%)
    nibbles: list[int] = []
    nibbles += enc_num(2, str(full_pt))
    nibbles += enc_num(4, "58")
    nibbles += enc_num(4, "42")
    nibbles += enc_num(4, "150")
    nibbles += enc_num(4, "100")
    nibbles += enc_num(4, "75")
    nibbles += enc_num(4, "150")
    nibbles += enc_num(2, "1")
    if len(nibbles) % 2 == 1:
        nibbles.append(0x0F)
    nibbles += _STD_SPACING_NIBBLES
    if len(nibbles) % 2 == 1:
        nibbles.append(0x0F)
    packed = bytes((nibbles[i] << 4) | nibbles[i + 1] for i in range(0, len(nibbles), 2))
    return b"\x12\x00\x08" + packed


_END = b"\x00"
_LINE = b"\x01\x00"
_LINE_NULL = b"\x01\x01"
_SIZE = (b"\x0a", b"\x0b", b"\x0c")   # FULL, SUB, SUB2
_SIZE_SYM = b"\x0d"

_PREAMBLE_FONTS_BASE = (
    b"\x13WinAllBasicCodePages\x00"
    b"\x11\x05Times New Roman\x00"      # font def 1
    b"\x11\x03Symbol\x00"               # font def 2
    b"\x11\x05Courier New\x00"          # font def 3
    b"\x11\x04MT Extra\x00"             # font def 4
)
def _char(c, extra_tf=None):
    if c.style == "bb":
        tf_byte = (extra_tf or {}).get("bb", 0x7F)
        return struct.pack("<BBBHB", 0x02, 0x04, tf_byte, c.mtcode, c.f8)
    if c.style == "yu":
        tf_byte = (extra_tf or {}).get("yu", 0x7F)
        return struct.pack("<BBBH", 0x02, 0x00, tf_byte, c.mtcode)
    tf = c.tf + 128
    if c.f8 is None:
        return struct.pack("<BBBH", 0x02, 0x00, tf, c.mtcode)
    return struct.pack("<BBBHB", 0x02, 0x04, tf, c.mtcode, c.f8)


def _tmpl(selector, variation=0):
    if variation > 0x7F:
        var = bytes([(variation & 0x7F) | 0x80, variation >> 8])
    else:
        var = bytes([variation])
    return bytes([0x03, 0x00, selector]) + var + b"\x00"


def _line(row, level, extra_tf=None):
    return _LINE + _emit(row, level, extra_tf) + _END


def _fence_char(ch, mtcode):
    return struct.pack("<BBBH", 0x02, 0x00, 22 + 128, mtcode)


_FENCES = {
    ("⟨", "⟩"): (0, 0x2329, 0x232A),
    ("(", ")"): (1, 0x0028, 0x0029),
    ("{", "}"): (2, 0x007B, 0x007D),
    ("[", "]"): (3, 0x005B, 0x005D),
    ("|", "|"): (4, 0xEC07, 0xEC08),
    ("‖", "‖"): (5, 0xEC09, 0xEC0A),
    ("⌊", "⌋"): (6, 0x230A, 0x230B),
    ("⌈", "⌉"): (7, 0x2308, 0x2309),
}

_OVER = {
    "bar": (13, 0, None),
    "under": (12, 0, None),
    "vec": (31, 0x02, 0x20D7),
    "tilde": (32, 0, 0x0303),
    "hat": (33, 0, 0x0302),
    "arc": (34, 0, 0x2322),
}


def _emit(row, level, extra_tf=None):
    """Sinh chuoi record cho mot hang, o co chu level (0 = day du)."""
    out = bytearray()
    cur = _SIZE[min(level, 2)]
    nxt = _SIZE[min(level + 1, 2)]
    for node in row:
        if isinstance(node, Ch):
            out += _char(node, extra_tf)
            continue
        kind = node[0]
        if kind == "frac":
            out += _tmpl(11) + _line(node[1], level, extra_tf) + _line(node[2], level, extra_tf) + _END
        elif kind == "root":
            out += _tmpl(10, 1 if node[2] else 0) + _line(node[1], level, extra_tf)
            out += nxt + (_line(node[2], level + 1, extra_tf) if node[2] else _LINE_NULL) + _END + cur
        elif kind == "script":
            sub, sup = node[1], node[2]
            selector = 29 if sub and sup else (28 if sup else 27)
            out += _tmpl(selector) + nxt
            out += _line(sub, level + 1, extra_tf) if sub else _LINE_NULL
            out += _line(sup, level + 1, extra_tf) if sup else _LINE_NULL
            out += _END + cur
        elif kind == "fence":
            beg, end, body = node[1], node[2], node[3]
            pair = next((k for k in _FENCES if (beg and beg == k[0]) or (not beg and end == k[1])), None)
            if pair and (not beg or not end or (beg, end) == pair):
                selector, left, right = _FENCES[pair]
                out += _tmpl(selector, (1 if beg else 0) | (2 if end else 0)) + _line(body, level, extra_tf)
                if beg:
                    out += _fence_char(beg, left)
                if end:
                    out += _fence_char(end, right)
                out += _END
            elif beg + end in ("(]", "[)", "[[", "]]", "]["):
                code = {"(": 0, ")": 1, "[": 2, "]": 3}
                out += _tmpl(9, code[beg] | (code[end] << 4)) + _line(body, level, extra_tf)
                out += _fence_char(beg, ord(beg)) + _fence_char(end, ord(end)) + _END
            elif not beg and not end:
                out += _emit(body, level, extra_tf)
            else:
                raise ValueError(f"chua ho tro cap ngoac {beg!r} {end!r}")
        elif kind == "matrix":
            rows, aligns = node[1], node[2]
            ncols = max(len(r) for r in rows)
            if len(rows) > 255 or ncols > 255:
                raise ValueError("ma tran qua lon")
            just = {"left": 0, "center": 1, "right": 2}.get(aligns[0] if aligns else "center", 1)
            out += bytes([0x05, 0x00, 0x01, just, 0x01, len(rows), ncols])
            out += bytes((2 * (len(rows) + 1) + 7) // 8) + bytes((2 * (ncols + 1) + 7) // 8)
            for r in rows:
                for i in range(ncols):
                    out += _line(r[i] if i < len(r) else [], level, extra_tf)
            out += _END
        elif kind == "pile":
            out += bytes([0x04, 0x00, 0x01, 0x01])
            for r in node[1]:
                out += _line(r, level, extra_tf)
            out += _END
        elif kind == "over":
            selector, variation, mark = _OVER[node[1]]
            out += _tmpl(selector, variation) + _line(node[2], level, extra_tf)
            if mark:
                out += _fence_char("", mark)
            out += _END
        elif kind == "big":
            op, lower, upper, body = node[1:]
            selector = {"∫": 15, "∑": 16, "∏": 17}[op]
            variation = (0x10 if lower else 0) | (0x20 if upper else 0)
            variation |= 0x01 if op == "∫" else 0x40
            tf, mtcode, f8 = _EXACT_CHAR8[op]
            out += _tmpl(selector, variation) + _line(body, level, extra_tf) + nxt
            out += _line(lower, level + 1, extra_tf) if lower else _LINE_NULL
            out += _line(upper, level + 1, extra_tf) if upper else _LINE_NULL
            out += _SIZE_SYM + _char(Ch(op, tf, mtcode, f8), extra_tf) + _END + cur
        elif kind == "lim":
            base, lower, upper = node[1:]
            variation = (1 if lower else 0) | (2 if upper else 0)
            out += _tmpl(23, variation) + _line(base, level, extra_tf) + nxt
            out += _line(lower, level + 1, extra_tf) if lower else _LINE_NULL
            out += _line(upper, level + 1, extra_tf) if upper else _LINE_NULL
            out += _END + cur
    return bytes(out)


def encode_mtef(row, font_pt):
    header = bytes([0x05, 0x01, 0x00, 0x06, 0x00]) + b"DSMT6\x00" + b"\x01"
    preamble = bytearray(_PREAMBLE_FONTS_BASE + _build_eqn_prefs(font_pt) + _STD_STYLES)
    extra_tf = {}
    next_enc = 6
    next_font = 5
    next_style = 1
    if _has_style(row, "bb"):
        preamble += b"\x13EuclidMath2\x00"
        preamble += bytes([0x11, next_enc]) + b"Euclid Math Two\x00"
        preamble += bytes([0x08, next_font, 0x00])
        extra_tf["bb"] = 128 - next_style
        next_enc += 1
        next_font += 1
        next_style += 1
    if _has_style(row, "yu"):
        preamble += b"\x13WinAllCodePages\x00"
        preamble += bytes([0x11, next_enc]) + b"Yu Gothic\x00"
        preamble += bytes([0x08, next_font, 0x00])
        extra_tf["yu"] = 128 - next_style
        next_enc += 1
        next_font += 1
        next_style += 1
    return header + bytes(preamble) + _SIZE[0] + _line(row, 0, extra_tf) + _END


def _has_style(obj, style_name):
    if isinstance(obj, Ch):
        return obj.style == style_name
    if isinstance(obj, (list, tuple)):
        return any(_has_style(x, style_name) for x in obj)
    return False


# ══════════════════════════════════════════════════════════════════════════════
# 5. DONG GOI OLE2 COMPOUND FILE
# ══════════════════════════════════════════════════════════════════════════════

_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREESECT = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_FATSECT = 0xFFFFFFFD

_MT_CLSID = bytes([
    0x03, 0xCE, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00,
    0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
])

_STREAM_OLE = bytes.fromhex("01 00 00 02 08 00 00 00" + " 00" * 12)
_STREAM_OBJINFO = bytes.fromhex("00 00 03 00 04 00")


def _build_compobj() -> bytes:
    def lpstr(s: bytes) -> bytes:
        return struct.pack("<I", len(s)) + s

    return (
        bytes.fromhex("01 00 fe ff 03 0a 00 00 ff ff ff ff")
        + _MT_CLSID
        + lpstr(b"MathType 6.0 Equation\x00")
        + lpstr(b"MathType EF\x00")
        + lpstr(b"Equation.DSMT4\x00")
        + bytes.fromhex("f4 39 b2 71 00 00 00 00 00 00 00 00 00 00 00 00")
    )


_STREAM_COMPOBJ = _build_compobj()


def _pad(data: bytes, align: int) -> bytes:
    rem = len(data) % align
    return data + bytes(align - rem) if rem else data


def _dir_entry(
    name: str,
    entry_type: int,
    color: int,
    left: int,
    right: int,
    child: int,
    start_sect: int,
    size: int,
    clsid: bytes = b"\x00" * 16,
) -> bytes:
    name_u16 = name.encode("utf-16-le") + b"\x00\x00"
    entry = bytearray(128)
    entry[: len(name_u16)] = name_u16
    struct.pack_into("<H", entry, 64, len(name_u16))
    entry[66] = entry_type
    entry[67] = color
    struct.pack_into("<III", entry, 68, left, right, child)
    entry[80:96] = clsid
    struct.pack_into("<II", entry, 116, start_sect, size)
    return bytes(entry)


def make_mathtype_ole(mtef_bytes: bytes) -> bytes:
    eq_native = struct.pack("<IHHI", 28, 2, 0, len(mtef_bytes)) + bytes(16) + mtef_bytes
    mini_cutoff = 4096
    sec_size = 512
    mini_size = 64

    use_mini_for_eq = len(eq_native) < mini_cutoff
    mini_streams = [
        ("ole", _STREAM_OLE),
        ("compobj", _STREAM_COMPOBJ),
        ("objinfo", _STREAM_OBJINFO),
    ]
    if use_mini_for_eq:
        mini_streams.append(("eq", eq_native))

    ministream = bytearray()
    minifat: list[int] = []
    mini_starts: dict[str, int] = {}
    for key, sdata in mini_streams:
        start_m = len(minifat)
        mini_starts[key] = start_m
        padded = _pad(sdata, mini_size)
        n_m = len(padded) // mini_size
        for i in range(n_m):
            minifat.append(start_m + i + 1 if i < n_m - 1 else _ENDOFCHAIN)
        ministream.extend(padded)

    minifat_bytes = _pad(struct.pack(f"<{len(minifat)}I", *minifat), sec_size)
    ministream_bytes = _pad(bytes(ministream), sec_size)
    eq_reg_bytes = b"" if use_mini_for_eq else _pad(eq_native, sec_size)

    n_dir_secs = 2
    n_minifat_secs = len(minifat_bytes) // sec_size
    n_ministream_secs = len(ministream_bytes) // sec_size
    n_eq_reg_secs = len(eq_reg_bytes) // sec_size

    n_non_fat = n_dir_secs + n_minifat_secs + n_ministream_secs + n_eq_reg_secs
    n_fat_secs = 1
    while True:
        needed = (n_fat_secs + n_non_fat + 127) // 128
        if needed == n_fat_secs:
            break
        n_fat_secs = needed

    fat = [_FREESECT] * (n_fat_secs * 128)
    for i in range(n_fat_secs):
        fat[i] = _FATSECT

    def alloc_chain(start_sid: int, count: int) -> int:
        for i in range(count):
            fat[start_sid + i] = start_sid + i + 1 if i < count - 1 else _ENDOFCHAIN
        return start_sid + count

    cursor = n_fat_secs
    dir_start = cursor
    cursor = alloc_chain(cursor, n_dir_secs)
    minifat_start = cursor
    cursor = alloc_chain(cursor, n_minifat_secs)
    ministream_start = cursor
    cursor = alloc_chain(cursor, n_ministream_secs)
    eq_start = mini_starts["eq"] if use_mini_for_eq else cursor
    if not use_mini_for_eq:
        cursor = alloc_chain(cursor, n_eq_reg_secs)

    e0 = _dir_entry("Root Entry", 5, 1, _FREESECT, _FREESECT, 2, ministream_start, len(ministream), _MT_CLSID)
    e1 = _dir_entry("\x01Ole", 2, 1, _FREESECT, _FREESECT, _FREESECT, mini_starts["ole"], len(_STREAM_OLE))
    e2 = _dir_entry("\x01CompObj", 2, 1, 1, 3, _FREESECT, mini_starts["compobj"], len(_STREAM_COMPOBJ))
    e3 = _dir_entry("\x03ObjInfo", 2, 1, _FREESECT, 4, _FREESECT, mini_starts["objinfo"], len(_STREAM_OBJINFO))
    e4 = _dir_entry("Equation Native", 2, 0, _FREESECT, _FREESECT, _FREESECT, eq_start, len(eq_native))
    dir_bytes = e0 + e1 + e2 + e3 + e4 + bytes(3 * 128)

    header = bytearray(512)
    header[:8] = _CFB_MAGIC
    struct.pack_into("<H", header, 24, 0x003E)
    struct.pack_into("<H", header, 26, 0x0003)
    struct.pack_into("<H", header, 28, 0xFFFE)
    struct.pack_into("<H", header, 30, 9)
    struct.pack_into("<H", header, 32, 6)
    struct.pack_into("<I", header, 44, n_fat_secs)
    struct.pack_into("<I", header, 48, dir_start)
    struct.pack_into("<I", header, 56, mini_cutoff)
    struct.pack_into("<I", header, 60, minifat_start)
    struct.pack_into("<I", header, 64, n_minifat_secs)
    struct.pack_into("<I", header, 68, _ENDOFCHAIN)
    struct.pack_into("<I", header, 72, 0)
    for i in range(109):
        struct.pack_into("<I", header, 76 + i * 4, i if i < n_fat_secs else _FREESECT)

    fat_bytes = struct.pack(f"<{len(fat)}I", *fat)
    return bytes(header) + fat_bytes + dir_bytes + minifat_bytes + ministream_bytes + eq_reg_bytes


# ══════════════════════════════════════════════════════════════════════════════
# 6. CHUYEN DOI TOAN BO FILE .DOCX
# ══════════════════════════════════════════════════════════════════════════════

def _w(local):
    return f"{{{W_NS}}}{local}"


def _rels_path_for(xml_name):
    return posixpath.join(posixpath.dirname(xml_name), "_rels", posixpath.basename(xml_name) + ".rels")


def _ensure_default_ct(ct_root, ext, content_type):
    for el in ct_root:
        if el.tag.endswith("Default") and el.get("Extension", "").lower() == ext:
            return
    ct_root.insert(0, ct_root.makeelement(f"{{{CT_NS}}}Default", Extension=ext, ContentType=content_type))


def _in_fallback(elem):
    return any(a.tag == f"{{{MC_NS}}}Fallback" for a in elem.iterancestors())


_SHAPETYPE_XML = (
    f'<v:shapetype xmlns:v="{V_NS}" xmlns:o="{O_NS}" id="_x0000_t75" coordsize="21600,21600" '
    'o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
    '<v:stroke joinstyle="miter"/><v:formulas>'
    + "".join(f'<v:f eqn="{e}"/>' for e in (
        "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2",
        "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight", "sum @0 0 1", "prod @6 1 2",
        "prod @7 21600 pixelWidth", "sum @8 21600 0", "prod @7 21600 pixelHeight", "sum @10 21600 0"))
    + '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
)


def _shapetype():
    return etree.fromstring(_SHAPETYPE_XML)


def _make_ole_run(ole_rid, img_rid, seq, width_pt, height_pt, descent_pt, add_shapetype):
    nsmap = {"w": W_NS, "v": V_NS, "o": O_NS, "r": R_NS}
    run = etree.Element(_w("r"), nsmap=nsmap)
    rpr = etree.SubElement(run, _w("rPr"))
    pos = round(-descent_pt * 2.0)
    if pos:
        etree.SubElement(rpr, _w("position")).set(_w("val"), str(pos))

    obj = etree.SubElement(run, _w("object"))
    obj.set(_w("dxaOrig"), str(round(width_pt * 20)))
    obj.set(_w("dyaOrig"), str(round(height_pt * 20)))
    if add_shapetype:
        obj.append(_shapetype())
    shape_id = f"_x0000_i{seq}"
    shape = etree.SubElement(obj, f"{{{V_NS}}}shape")
    shape.set("id", shape_id)
    shape.set("type", "#_x0000_t75")
    shape.set("style", f"width:{width_pt:.2f}pt;height:{height_pt:.2f}pt")
    shape.set(f"{{{O_NS}}}ole", "")
    image = etree.SubElement(shape, f"{{{V_NS}}}imagedata")
    image.set(f"{{{R_NS}}}id", img_rid)
    image.set(f"{{{O_NS}}}title", "")
    ole = etree.SubElement(obj, f"{{{O_NS}}}OLEObject")
    for key, value in (("Type", "Embed"), ("ProgID", "Equation.DSMT4"), ("ShapeID", shape_id),
                       ("DrawAspect", "Content"), ("ObjectID", f"_{1860162412 + seq}")):
        ole.set(key, value)
    ole.set(f"{{{R_NS}}}id", ole_rid)
    return run


def _center_paragraph(para, jc):
    if para is None or para.tag != _w("p"):
        return
    ppr = para.find(_w("pPr"))
    if ppr is None:
        ppr = etree.Element(_w("pPr"))
        para.insert(0, ppr)
    if ppr.find(_w("jc")) is not None:
        return
    el = etree.Element(_w("jc"))
    el.set(_w("val"), jc)
    after = {_w(n) for n in ("textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
                             "divId", "cnfStyle", "rPr", "sectPr", "pPrChange")}
    for i, child in enumerate(ppr):
        if child.tag in after:
            ppr.insert(i, el)
            return
    ppr.append(el)


def _replace(old, new_nodes):
    parent = old.getparent()
    idx = parent.index(old)
    tail = old.tail
    parent.remove(old)
    for offset, node in enumerate(new_nodes):
        parent.insert(idx + offset, node)
    if new_nodes:
        new_nodes[-1].tail = tail


def convert_docx(input_path: Path, output_path: Path, font_pt: int = 12) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    stats = {"omml_before": 0, "mt_added": 0, "images_added": 0, "errors": 0, "skipped": 0,
             "messages": []}
    ct_path = "[Content_Types].xml"
    ct_root = etree.fromstring(entries[ct_path], parser=parser)

    used_shape_ids = set()
    for name, data in entries.items():
        if TARGET_XML_RE.match(name):
            used_shape_ids.update(int(n) for n in re.findall(rb"_x0000_[is](\d+)", data))
    seq = max(used_shape_ids | {1024})
    file_idx = 0
    cache = {}

    def next_free(pattern):
        nonlocal file_idx
        while True:
            file_idx += 1
            if pattern.format(file_idx) not in entries:
                return pattern.format(file_idx)

    for xml_name in list(entries):
        if not TARGET_XML_RE.match(xml_name):
            continue
        try:
            root = etree.fromstring(entries[xml_name], parser=parser)
        except etree.XMLSyntaxError:
            continue
        equations = [om for om in root.iter(_m("oMath")) if not _in_fallback(om)]
        if not equations:
            continue

        rels_name = _rels_path_for(xml_name)
        if rels_name in entries:
            rels = etree.fromstring(entries[rels_name], parser=parser)
        else:
            rels = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
        used_rids = {el.get("Id") for el in rels}
        part_rids = {}
        need_shapetype = b'id="_x0000_t75"' not in entries[xml_name]
        changed = False
        display_paras = []

        def add_rel(rel_type, path):
            if path in part_rids:
                return part_rids[path]
            n = len(used_rids) + 1
            while f"rIdMt{n}" in used_rids:
                n += 1
            rid = f"rIdMt{n}"
            used_rids.add(rid)
            part_rids[path] = rid
            etree.SubElement(rels, f"{{{REL_NS}}}Relationship", Id=rid, Type=rel_type,
                             Target=posixpath.relpath(path, posixpath.dirname(xml_name)))
            return rid

        for om in equations:
            stats["omml_before"] += 1
            try:
                row = parse_row(om)
                if not row:
                    stats["skipped"] += 1
                    continue
                mtef = encode_mtef(row, font_pt)
                if mtef not in cache:
                    wmf, width, height, descent = render_preview(row, font_pt)
                    ole_path = next_free("word/embeddings/oleObject{}.bin")
                    entries[ole_path] = make_mathtype_ole(mtef)
                    img_path = next_free("word/media/mt_preview_{}.wmf")
                    entries[img_path] = wmf
                    cache[mtef] = (ole_path, img_path, width, height, descent)
                    stats["images_added"] += 1
                ole_path, img_path, width, height, descent = cache[mtef]
                seq += 1
                run = _make_ole_run(add_rel(OLE_REL_TYPE, ole_path), add_rel(IMG_REL_TYPE, img_path),
                                    seq, width, height, descent, need_shapetype)
                need_shapetype = False
                parent = om.getparent()
                if parent.tag == _m("oMathPara") and parent not in [p for p, _ in display_paras]:
                    display_paras.append((parent, _prop(parent, "oMathParaPr", "jc", "center")))
                _replace(om, [run])
                stats["mt_added"] += 1
                changed = True
            except Exception as exc:
                stats["errors"] += 1
                if len(stats["messages"]) < 10:
                    stats["messages"].append(f"cong thuc {stats['omml_before']}: {exc}")

        for para_node, jc in display_paras:
            if any(True for _ in para_node.iter(_m("oMath"))):
                continue
            holder = para_node.getparent()
            keep = [c for c in para_node if c.tag != _m("oMathParaPr")]
            only_math = not "".join(t.text or "" for t in holder.iter(_w("t"))).strip()
            _replace(para_node, keep)
            if only_math:
                _center_paragraph(holder, {"centerGroup": "center"}.get(jc, jc or "center"))

        if changed:
            entries[xml_name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            entries[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    if stats["mt_added"]:
        _ensure_default_ct(ct_root, "bin", "application/vnd.openxmlformats-officedocument.oleObject")
        _ensure_default_ct(ct_root, "wmf", "image/x-wmf")
        entries[ct_path] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    return stats