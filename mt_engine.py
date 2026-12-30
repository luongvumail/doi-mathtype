import io
import math
import posixpath
import re
import struct
import zipfile
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
matplotlib.rcParams["mathtext.fontset"] = "stix"
matplotlib.rcParams["figure.max_open_warning"] = 0

import numpy as np
from lxml import etree
from matplotlib import font_manager as _fm
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PIL import Image, ImageDraw

PREVIEW_DPI = 600
MAX_PREVIEW_W = 16000
MAX_PREVIEW_H = 4000

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

OLE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)

_LANCZOS = getattr(Image, "Resampling", Image).LANCZOS


def _pick_font(candidates: tuple[str, ...], fallback: str) -> str:
    avail = {f.name for f in _fm.fontManager.ttflist}
    for name in candidates:
        if name in avail:
            return name
    return fallback


# Font uu tien co du dau tieng Viet cho van ban va gan giong Times New Roman nhat
TEXT_FONT = _pick_font(("Times New Roman", "Liberation Serif", "DejaVu Serif"), "DejaVu Serif")
MATH_SERIF_FONT = _pick_font(("Times New Roman", "Liberation Serif", "STIXGeneral", "DejaVu Serif"), "DejaVu Serif")

# ══════════════════════════════════════════════════════════════════════════════
# 1. BANG MA MTEF v5 (doi chieu truc tiep tu file MathType 7.4 chuan)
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

# Khoang cach chuan lay nguyen tu EQN_PREFS cua file MathType chuan (62 bytes)
_STD_SPACING_HEX = (
    "1e 41 50 f4 15 0f 41 00 f4 45 f4 25 f4 8f 42 5f "
    "41 00 f4 10 0f 43 5f 41 00 f2 1f 20 a5 f2 0a 25 "
    "f4 8f 21 f4 10 0f 41 00 f4 0f 48 f4 17 f4 8f 41 "
    "00 f2 1a 5f 44 5f 45 f4 5f 45 f4 5f 41 0f"
)
_STD_SPACING_NIBBLES = [
    int(c, 16) for c in _STD_SPACING_HEX.replace(" ", "")
]

_STD_STYLES = bytes.fromhex(
    "0c 01 00 01 00 01 02 02 02 02 00 02 00 01 01 01 00 03 00 01 00 04 00 00"
)

# Ky tu co ma 8-bit xac minh theo bang ma Symbol / MT Extra / MathType chuan
_EXACT_CHAR8: dict[str, tuple[int, int, int]] = {
    # Tu file std (MathType 7.4) - khop tung byte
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
    # Khoang trang mong / rong trong cong thuc (MT Extra FFFD / 0x6E)
    "\u2009": (TF_MTEXTRA, 0xFFFD, 0x6E),
    "\u2005": (TF_MTEXTRA, 0xFFFD, 0x6E),
    "\u2004": (TF_MTEXTRA, 0xFFFD, 0x6E),
    "\u2003": (TF_MTEXTRA, 0xFFFD, 0x6E),
    "\u2002": (TF_MTEXTRA, 0xFFFD, 0x6E),
    "\u200a": (TF_MTEXTRA, 0xFFFD, 0x6E),
    # Bang Symbol Windows chuan cho cac ky hieu Toan THCS con lai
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
    "Χ": (TF_UCGREEK, 0x03A7, 0x58),
    "Ψ": (TF_UCGREEK, 0x03A8, 0x59),
    "Ω": (TF_UCGREEK, 0x03A9, 0x57),
}

# Cac ky hieu Unicode dac biet de MathType tu anh xa qua MTCode
_MTCODE_ONLY_SYMBOLS = set("∥△≅∼∽∝∫∑∏√⟨⟩‖≠≤≥⊄⊅")

_BB_MAP = {
    "N": (0x2115, 0x4E),
    "Z": (0x2124, 0x5A),
    "Q": (0x211A, 0x51),
    "R": (0x211D, 0x52),
    "C": (0x2102, 0x43),
    "ℕ": (0x2115, 0x4E),
    "ℤ": (0x2124, 0x5A),
    "ℚ": (0x211A, 0x51),
    "ℝ": (0x211D, 0x52),
    "ℂ": (0x2102, 0x43),
}

_KNOWN_FUNCS = {
    "sin", "cos", "tan", "cot", "tg", "cotg", "arcsin", "arccos", "arctan",
    "log", "ln", "lg", "lim", "max", "min", "exp", "det", "mod",
}

_MT_SPACE_CHARS = {"\u2009", "\u2005", "\u2004", "\u2003", "\u2002", "\u200a", "\u2006"}

_END = b"\x00"
_LINE = b"\x01\x00"
_LINE_NULL = b"\x01\x01"
_SZ_FULL = b"\x0a"
_SZ_SUB = b"\x0b"
_SZ_SUB2 = b"\x0c"


def _ch_mt(tf: int, mtcode: int) -> bytes:
    return bytes([0x02, 0x00, tf + 128, mtcode & 0xFF, (mtcode >> 8) & 0xFF])


def _ch_enc8(tf: int, mtcode: int, font8: int) -> bytes:
    return bytes([0x02, 0x04, tf + 128, mtcode & 0xFF, (mtcode >> 8) & 0xFF, font8 & 0xFF])


def _tmpl(sel: int, var: int = 0, opts: int = 0) -> bytes:
    return bytes([0x03, 0x00, sel, var, opts])


def _build_eqn_prefs(full_pt: int) -> bytes:
    scr_pt = max(5, round(full_pt * 7 / 12))
    sub_pt = max(4, round(full_pt * 5 / 12))
    sym_pt = max(10, round(full_pt * 18 / 12))

    def enc_num(unit: int, digits: str) -> list[int]:
        arr = [unit]
        for ch in digits:
            arr.append(0x0A if ch == "." else int(ch))
        arr.append(0x0F)
        return arr

    nibbles: list[int] = []
    nibbles += enc_num(2, str(full_pt))
    nibbles += enc_num(2, str(scr_pt))
    nibbles += enc_num(2, str(sub_pt))
    nibbles += enc_num(2, str(sym_pt))
    nibbles += enc_num(2, str(full_pt))
    nibbles += enc_num(4, "75")
    nibbles += enc_num(4, "150")
    nibbles += enc_num(2, "1")
    nibbles += _STD_SPACING_NIBBLES
    if len(nibbles) % 2 == 1:
        nibbles.append(0x0F)
    packed = bytes((nibbles[i] << 4) | nibbles[i + 1] for i in range(0, len(nibbles), 2))
    return b"\x12\x00\x08" + packed


def _m_tag(local: str) -> str:
    return f"{{{M_NS}}}{local}"


def _m_val(node, child_local: str, default=None):
    if node is None:
        return default
    el = node.find(_m_tag(child_local))
    if el is None:
        return default
    return el.get(_m_tag("val"), default)


class MtefEncoder:
    def __init__(self, full_pt: int = 12):
        self.full_pt = full_pt
        self._euclid_declared = False

    def encode_omml(self, omml_node) -> bytes:
        body = self._enc_children(omml_node, depth=0)
        if not body:
            return b""
        # DSMT6 (MathType 6.0) mo muot tren ca MathType 6.9 lan MathType 7.x
        header = bytes([
            0x05, 0x01, 0x00, 0x06, 0x00,
            0x44, 0x53, 0x4D, 0x54, 0x36, 0x00,
            0x01,  # eqn_opts = 1 (inline)
        ])
        preamble = (
            b"\x13WinAllBasicCodePages\x00"
            b"\x11\x05Times New Roman\x00"
            b"\x11\x03Symbol\x00"
            b"\x11\x05Courier New\x00"
            b"\x11\x04MT Extra\x00"
            + _build_eqn_prefs(self.full_pt)
            + _STD_STYLES
        )
        return header + preamble + _SZ_FULL + _LINE + body + _END

    def _cur_size_cmd(self, depth: int) -> bytes:
        if depth <= 0:
            return _SZ_FULL
        if depth == 1:
            return _SZ_SUB
        return _SZ_SUB2

    def _enc_bb_char(self, ch: str) -> bytes:
        mtcode, font8 = _BB_MAP[ch]
        prefix = b""
        if not self._euclid_declared:
            prefix = (
                b"\x13EuclidMath2\x00"
                b"\x11\x06Euclid Math Two\x00"
            )
            self._euclid_declared = True
        return prefix + b"\x08\x05\x00" + bytes([
            0x02, 0x04, 0x7F, mtcode & 0xFF, (mtcode >> 8) & 0xFF, font8
        ])

    def _enc_children(self, node, depth: int) -> bytes:
        out = bytearray()
        for ch in node:
            out.extend(self._enc_node(ch, depth))
        return bytes(out)

    def _enc_node(self, node, depth: int) -> bytes:
        local = etree.QName(node).localname
        if local in (
            "rPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "naryPr",
            "dPr", "accPr", "barPr", "funcPr", "mPr", "eqArrPr", "ctrlPr",
            "argPr", "groupChrPr", "boxPr", "borderBoxPr", "phantPr",
            "limLowPr", "limUppPr", "oMathParaPr", "sPrePr",
        ):
            return b""
        if local in ("oMath", "oMathPara", "e", "num", "den", "sub", "sup", "deg", "fName", "lim"):
            return self._enc_children(node, depth)
        if local == "r":
            return self._enc_r(node)
        if local == "t":
            return self._enc_text(node.text or "", is_normal=False, is_plain=False, is_bold=False, is_bb=False)
        if local == "f":
            return self._enc_f(node, depth)
        if local == "rad":
            return self._enc_rad(node, depth)
        if local == "sSup":
            return self._enc_sup(node, depth)
        if local == "sSub":
            return self._enc_sub(node, depth)
        if local == "sSubSup":
            return self._enc_subsup(node, depth)
        if local == "d":
            return self._enc_d(node, depth)
        if local == "m":
            return self._enc_m(node, depth)
        if local == "eqArr":
            return self._enc_eqarr(node, depth)
        if local == "func":
            return self._enc_func(node, depth)
        if local == "nary":
            return self._enc_nary(node, depth)
        if local == "limLow":
            return self._enc_lim_low(node, depth)
        if local == "limUpp":
            return self._enc_lim_upp(node, depth)
        if local == "acc":
            return self._enc_acc(node, depth)
        if local == "bar":
            return self._enc_bar(node, depth)
        if local == "groupChr":
            return self._enc_group_chr(node, depth)
        if local in ("box", "borderBox"):
            e = node.find(_m_tag("e"))
            return self._enc_children(e, depth) if e is not None else b""
        if local == "phant":
            return b""
        if local == "sPre":
            sub = node.find(_m_tag("sub"))
            sup = node.find(_m_tag("sup"))
            e = node.find(_m_tag("e"))
            out = b""
            if sub is not None or sup is not None:
                sb = self._enc_children(sub, depth + 1) if sub is not None else b""
                sp = self._enc_children(sup, depth + 1) if sup is not None else b""
                out += self._wrap_script(sb, sp, depth)
            if e is not None:
                out += self._enc_children(e, depth)
            return out
        return self._enc_children(node, depth)

    def _enc_r(self, node) -> bytes:
        rpr = node.find(_m_tag("rPr"))
        is_normal = False
        is_plain = False
        is_bold = False
        is_bb = False
        if rpr is not None:
            is_normal = rpr.find(_m_tag("nor")) is not None
            sty = _m_val(rpr, "sty")
            scr = _m_val(rpr, "scr")
            if sty == "p":
                is_plain = True
            elif sty in ("b", "bi"):
                is_bold = True
            if scr == "double-struck":
                is_bb = True
        raw = "".join(c.text for c in node if etree.QName(c).localname == "t" and c.text)
        if not raw:
            return b""
        return self._enc_text(raw, is_normal, is_plain, is_bold, is_bb)

    def _enc_text(
        self, raw: str, is_normal: bool, is_plain: bool, is_bold: bool, is_bb: bool
    ) -> bytes:
        out = bytearray()
        if is_normal:
            for ch in raw:
                if ch in _MT_SPACE_CHARS:
                    out.extend(_ch_enc8(TF_MTEXTRA, 0xFFFD, 0x6E))
                elif ch == " ":
                    out.extend(_ch_mt(TF_TEXT, 0x00A0))
                elif ch in _EXACT_CHAR8 and ord(ch) > 127:
                    tf, mt, f8 = _EXACT_CHAR8[ch]
                    out.extend(_ch_enc8(tf, mt, f8))
                else:
                    out.extend(_ch_mt(TF_TEXT, ord(ch)))
            return bytes(out)

        stripped = raw.strip()
        if not is_bb and stripped.lower() in _KNOWN_FUNCS and len(stripped) > 1:
            for ch in raw:
                if ch == " ":
                    out.extend(_ch_enc8(TF_MTEXTRA, 0xFFFD, 0x6E))
                else:
                    out.extend(_ch_mt(TF_FUNCTION, ord(ch)))
            return bytes(out)

        for ch in raw:
            if is_bb and ch in _BB_MAP:
                out.extend(self._enc_bb_char(ch))
            elif ch in _BB_MAP and ord(ch) > 127:
                out.extend(self._enc_bb_char(ch))
            elif ch in _MT_SPACE_CHARS:
                out.extend(_ch_enc8(TF_MTEXTRA, 0xFFFD, 0x6E))
            elif ch == " ":
                out.extend(_ch_enc8(TF_MTEXTRA, 0xFFFD, 0x6E))
            elif ch in ("′", "’"):
                out.extend(_ch_mt(TF_TEXT, 0x0027))
            elif ch == "″":
                out.extend(_ch_mt(TF_TEXT, 0x0027))
                out.extend(_ch_mt(TF_TEXT, 0x0027))
            elif ch in (",", ":", ";", "."):
                out.extend(_ch_mt(TF_FUNCTION, ord(ch)))
            elif ch in ("%", "*", "!", "?"):
                out.extend(_ch_mt(TF_TEXT, ord(ch)))
            elif ch in _EXACT_CHAR8:
                tf, mt, f8 = _EXACT_CHAR8[ch]
                out.extend(_ch_enc8(tf, mt, f8))
            elif ch in _MTCODE_ONLY_SYMBOLS:
                out.extend(_ch_mt(TF_SYMBOL, ord(ch)))
            elif ch in ("(", ")", "[", "]", "{", "}", "|", "/"):
                out.extend(_ch_mt(TF_SYMBOL, ord(ch)))
            elif ch.isdigit():
                out.extend(_ch_mt(TF_NUMBER, ord(ch)))
            elif "a" <= ch <= "z" or "A" <= ch <= "Z":
                if is_bold:
                    out.extend(_ch_mt(TF_VECTOR, ord(ch)))
                elif is_plain:
                    out.extend(_ch_mt(TF_TEXT, ord(ch)))
                else:
                    out.extend(_ch_mt(TF_VARIABLE, ord(ch)))
            elif ord(ch) > 127:
                out.extend(_ch_mt(TF_TEXT, ord(ch)))
            else:
                out.extend(_ch_mt(TF_SYMBOL, ord(ch)))
        return bytes(out)

    def _enc_f(self, node, depth: int) -> bytes:
        fpr = node.find(_m_tag("fPr"))
        ftype = _m_val(fpr, "type", "bar")
        num_el = node.find(_m_tag("num"))
        den_el = node.find(_m_tag("den"))
        nb = self._enc_children(num_el, depth) if num_el is not None else b""
        db = self._enc_children(den_el, depth) if den_el is not None else b""
        if ftype == "lin":
            return nb + _ch_mt(TF_SYMBOL, ord("/")) + db
        return _tmpl(0x0B, 0x00) + _LINE + nb + _END + _LINE + db + _END + _END

    def _enc_rad(self, node, depth: int) -> bytes:
        rad_pr = node.find(_m_tag("radPr"))
        deg_hide = _m_val(rad_pr, "degHide", "")
        deg_el = node.find(_m_tag("deg"))
        e_el = node.find(_m_tag("e"))
        rad_bytes = self._enc_children(e_el, depth) if e_el is not None else b""
        deg_bytes = b""
        if deg_el is not None and deg_hide not in ("1", "on", "true"):
            deg_bytes = self._enc_children(deg_el, depth + 1)
        sub_cmd = _SZ_SUB if depth == 0 else _SZ_SUB2
        if deg_bytes:
            # QUAN TRONG: Trong MTEF v5, o 1 la bieu thuc duoi can, o 2 la bac can!
            return _tmpl(0x0A, 0x01) + _LINE + rad_bytes + _END + sub_cmd + _LINE + deg_bytes + _END + _END
        # Can bac 2 cung gom 2 o (o bac can de null)
        return _tmpl(0x0A, 0x00) + _LINE + rad_bytes + _END + sub_cmd + _LINE_NULL + _END

    def _wrap_script(self, sub_bytes: bytes | None, sup_bytes: bytes | None, depth: int) -> bytes:
        cur_cmd = self._cur_size_cmd(depth)
        next_cmd = self._cur_size_cmd(depth + 1)
        if sub_bytes is not None and sup_bytes is not None:
            return (
                cur_cmd + _tmpl(0x1D, 0x00)
                + next_cmd + _LINE + sub_bytes + _END
                + _LINE + sup_bytes + _END
                + _END + cur_cmd
            )
        if sup_bytes is not None:
            # QUAN TRONG: tmSUP co o 1 la null (subscript), o 2 la superscript!
            return (
                cur_cmd + _tmpl(0x1C, 0x00)
                + next_cmd + _LINE_NULL
                + _LINE + sup_bytes + _END
                + _END + cur_cmd
            )
        return (
            cur_cmd + _tmpl(0x1B, 0x00)
            + next_cmd + _LINE + (sub_bytes or b"") + _END
            + _LINE_NULL
            + _END + cur_cmd
        )

    def _enc_sup(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        sup_el = node.find(_m_tag("sup"))
        base = self._enc_children(e_el, depth) if e_el is not None else b""
        sup_b = self._enc_children(sup_el, depth + 1) if sup_el is not None else b""
        return base + self._wrap_script(None, sup_b, depth)

    def _enc_sub(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        sub_el = node.find(_m_tag("sub"))
        base = self._enc_children(e_el, depth) if e_el is not None else b""
        sub_b = self._enc_children(sub_el, depth + 1) if sub_el is not None else b""
        return base + self._wrap_script(sub_b, None, depth)

    def _enc_subsup(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        sub_el = node.find(_m_tag("sub"))
        sup_el = node.find(_m_tag("sup"))
        base = self._enc_children(e_el, depth) if e_el is not None else b""
        sub_b = self._enc_children(sub_el, depth + 1) if sub_el is not None else b""
        sup_b = self._enc_children(sup_el, depth + 1) if sup_el is not None else b""
        return base + self._wrap_script(sub_b, sup_b, depth)

    def _enc_d(self, node, depth: int) -> bytes:
        dpr = node.find(_m_tag("dPr"))
        beg = "("
        end = ")"
        sep = "|"
        if dpr is not None:
            b_el = dpr.find(_m_tag("begChr"))
            e_el = dpr.find(_m_tag("endChr"))
            s_el = dpr.find(_m_tag("sepChr"))
            if b_el is not None:
                beg = b_el.get(_m_tag("val"), "")
            if e_el is not None:
                end = e_el.get(_m_tag("val"), "")
            if s_el is not None:
                sep = s_el.get(_m_tag("val"), "")

        elems = node.findall(_m_tag("e"))
        inner = bytearray()
        for idx, el in enumerate(elems):
            if idx > 0 and sep:
                inner.extend(self._enc_text(sep, False, True, False, False))
            inner.extend(self._enc_children(el, depth))
        body = bytes(inner)

        # Mau ngoac co gian MTEF v5 (khop voi file std)
        fence_defs = {
            ("(", ")"): (0x01, 0x03, bytes([0x02, 0x00, 0x96, 0x28, 0x00, 0x02, 0x00, 0x96, 0x29, 0x00])),
            ("{", "}"): (0x02, 0x03, bytes([0x02, 0x00, 0x96, 0x7B, 0x00, 0x02, 0x00, 0x96, 0x7D, 0x00])),
            ("{", ""):  (0x02, 0x01, bytes([0x02, 0x00, 0x96, 0x7B, 0x00])),
            ("", "}"):  (0x02, 0x02, bytes([0x02, 0x00, 0x96, 0x7D, 0x00])),
            ("[", "]"): (0x03, 0x03, bytes([0x02, 0x00, 0x96, 0x5B, 0x00, 0x02, 0x00, 0x96, 0x5D, 0x00])),
            ("[", ""):  (0x03, 0x01, bytes([0x02, 0x00, 0x96, 0x5B, 0x00])),
            ("", "]"):  (0x03, 0x02, bytes([0x02, 0x00, 0x96, 0x5D, 0x00])),
            ("|", "|"): (0x04, 0x03, bytes([0x02, 0x00, 0x96, 0x07, 0xEC, 0x02, 0x00, 0x96, 0x08, 0xEC])),
            ("⟨", "⟩"): (0x00, 0x03, bytes([0x02, 0x00, 0x96, 0xE1, 0x00, 0x02, 0x00, 0x96, 0xF1, 0x00])),
        }
        key = (beg, end)
        if key in fence_defs:
            sel, var, fchars = fence_defs[key]
            return _tmpl(sel, var) + _LINE + body + _END + fchars + _END

        out = bytearray()
        if beg:
            out.extend(_ch_mt(TF_SYMBOL, ord(beg[0])))
        out.extend(body)
        if end:
            out.extend(_ch_mt(TF_SYMBOL, ord(end[0])))
        return bytes(out)

    def _enc_m(self, node, depth: int) -> bytes:
        # Sua loi lon cua omml-converter: trong OMML, o ma tran la <m:e>, khong phai <m:mc>
        rows_data: list[list[bytes]] = []
        h_just = 0  # left align (chuan he phuong trinh)
        mpr = node.find(_m_tag("mPr"))
        if mpr is not None:
            mcs = mpr.find(_m_tag("mcs"))
            if mcs is not None:
                mc_list = mcs.findall(_m_tag("mc"))
                if mc_list:
                    jc = _m_val(mc_list[0].find(_m_tag("mcPr")), "mcJc", "left")
                    if jc == "center":
                        h_just = 1
                    elif jc == "right":
                        h_just = 2

        for mr in node.findall(_m_tag("mr")):
            cells = mr.findall(_m_tag("e"))
            if not cells:
                # Du phong neu gap cau truc mc/e
                cells = [mc.find(_m_tag("e")) for mc in mr.findall(_m_tag("mc"))]
            row_bytes = [
                self._enc_children(c, depth) if c is not None else b""
                for c in cells
            ]
            if row_bytes:
                rows_data.append(row_bytes)

        if not rows_data:
            return b""
        nrows = len(rows_data)
        ncols = max(len(r) for r in rows_data)
        if nrows > 255 or ncols > 255:
            return b""

        row_parts = bytes((2 * (nrows + 1) + 7) // 8)
        col_parts = bytes((2 * (ncols + 1) + 7) // 8)
        out = bytearray([0x05, 0x00, 0x01, h_just, 0x01, nrows, ncols])
        out.extend(row_parts)
        out.extend(col_parts)
        for r in rows_data:
            for c_idx in range(ncols):
                cell = r[c_idx] if c_idx < len(r) else b""
                out.extend(_LINE + cell + _END)
        out.extend(_END)
        return bytes(out)

    def _enc_eqarr(self, node, depth: int) -> bytes:
        elems = node.findall(_m_tag("e"))
        if not elems:
            return b""
        nrows = min(255, len(elems))
        row_parts = bytes((2 * (nrows + 1) + 7) // 8)
        col_parts = bytes(1)
        out = bytearray([0x05, 0x00, 0x01, 0x00, 0x01, nrows, 1])
        out.extend(row_parts)
        out.extend(col_parts)
        for el in elems[:nrows]:
            out.extend(_LINE + self._enc_children(el, depth) + _END)
        out.extend(_END)
        return bytes(out)

    def _enc_func(self, node, depth: int) -> bytes:
        fn = node.find(_m_tag("fName"))
        e = node.find(_m_tag("e"))
        out = bytearray()
        if fn is not None:
            raw_fn = "".join(t.text for t in fn.iter(_m_tag("t")) if t.text)
            if raw_fn:
                for ch in raw_fn:
                    out.extend(_ch_mt(TF_FUNCTION, ord(ch)))
            else:
                out.extend(self._enc_children(fn, depth))
        if e is not None:
            out.extend(self._enc_children(e, depth))
        return bytes(out)

    def _enc_nary(self, node, depth: int) -> bytes:
        npr = node.find(_m_tag("naryPr"))
        op = _m_val(npr, "chr", "∫")
        sub_el = node.find(_m_tag("sub"))
        sup_el = node.find(_m_tag("sup"))
        e_el = node.find(_m_tag("e"))
        sub_b = self._enc_children(sub_el, depth + 1) if sub_el is not None else b""
        sup_b = self._enc_children(sup_el, depth + 1) if sup_el is not None else b""
        body = self._enc_children(e_el, depth) if e_el is not None else b""
        op_b = self._enc_text(op or "∫", False, True, False, False)
        if sub_b or sup_b:
            op_b += self._wrap_script(sub_b or None, sup_b or None, depth)
        return op_b + body

    def _enc_lim_low(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        lim_el = node.find(_m_tag("lim"))
        eb = self._enc_children(e_el, depth) if e_el is not None else b""
        lb = self._enc_children(lim_el, depth + 1) if lim_el is not None else b""
        return eb + self._wrap_script(lb, None, depth)

    def _enc_lim_upp(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        lim_el = node.find(_m_tag("lim"))
        eb = self._enc_children(e_el, depth) if e_el is not None else b""
        lb = self._enc_children(lim_el, depth + 1) if lim_el is not None else b""
        return eb + self._wrap_script(None, lb, depth)

    def _enc_bar(self, node, depth: int) -> bytes:
        bpr = node.find(_m_tag("barPr"))
        pos = _m_val(bpr, "pos", "top")
        e_el = node.find(_m_tag("e"))
        eb = self._enc_children(e_el, depth) if e_el is not None else b""
        sel = 0x0C if pos == "bot" else 0x0D  # tmUBAR=12, tmOBAR=13
        return _tmpl(sel, 0x00) + _LINE + eb + _END + _END

    def _enc_acc(self, node, depth: int) -> bytes:
        apr = node.find(_m_tag("accPr"))
        acc_chr = _m_val(apr, "chr", "\u0302")
        e_el = node.find(_m_tag("e"))
        eb = self._enc_children(e_el, depth) if e_el is not None else b""
        if acc_chr in ("\u0304", "¯", "ˉ"):
            return _tmpl(0x0D, 0x00) + _LINE + eb + _END + _END  # tmOBAR
        if acc_chr in ("\u0302", "^", "ˆ"):
            return _tmpl(0x21, 0x00) + _LINE + eb + _END + _END  # tmHAT (goc ABC)
        if acc_chr in ("\u20d7", "→"):
            return _tmpl(0x0E, 0x28) + _LINE + eb + _END + _END  # tmARROW right over
        if acc_chr in ("\u0303", "~"):
            return _tmpl(0x20, 0x00) + _LINE + eb + _END + _END
        return eb

    def _enc_group_chr(self, node, depth: int) -> bytes:
        e_el = node.find(_m_tag("e"))
        return self._enc_children(e_el, depth) if e_el is not None else b""


# ══════════════════════════════════════════════════════════════════════════════
# 2. DONG GOI OLE2 COMPOUND FILE CHUAN (du 4 stream \x01Ole, \x01CompObj,
#    \x03ObjInfo, Equation Native - dung mini-stream giong file MathType that)
# ══════════════════════════════════════════════════════════════════════════════

_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREESECT = 0xFFFFFFFF
_ENDOFCHAIN = 0xFFFFFFFE
_FATSECT = 0xFFFFFFFD

# CLSID MathType 6.0 Equation ({0002CE02-0000-0000-C000-000000000046})
# Tuong thich mo tren ca MathType 6.9 lan MathType 7.x qua ProgID Equation.DSMT4
_MT_CLSID = bytes([
    0x02, 0xCE, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00,
    0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
])

_STREAM_OLE = bytes.fromhex(
    "01 00 00 02 08 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00"
)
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

    n_dir_secs = 2  # 5 entries -> 2 sectors of 4 entries each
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

    total_secs = n_fat_secs + n_non_fat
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

    # Sap xep BST theo [MS-CFB]: len(name), sau do ma ky tu
    # "\x01Ole" (4) < "\x01CompObj" (8) < "\x03ObjInfo" (8) < "Equation Native" (15)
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
# 3. BO VE ANH XEM TRUOC 600 DPI (giu nguyen co chu 12pt cho phan so, sac net)
# ══════════════════════════════════════════════════════════════════════════════

_UNICODE_TO_TEX = {
    "−": "-", "–": "-", "—": "-",
    "×": r"\times ", "÷": r"\div ", "⋅": r"\cdot ", "·": r"\cdot ",
    "±": r"\pm ", "∓": r"\mp ",
    "≤": r"\leq ", "≥": r"\geq ", "≠": r"\neq ", "≈": r"\approx ", "≡": r"\equiv ",
    "≅": r"\cong ", "∼": r"\sim ", "∽": r"\sim ", "∝": r"\propto ",
    "∞": r"\infty ",
    "→": r"\rightarrow ", "←": r"\leftarrow ", "↔": r"\leftrightarrow ",
    "⇒": r"\Rightarrow ", "⇐": r"\Leftarrow ", "⇔": r"\Leftrightarrow ",
    "∈": r"\in ", "∉": r"\notin ", "⊂": r"\subset ", "⊆": r"\subseteq ",
    "⊃": r"\supset ", "⊇": r"\supseteq ", "∪": r"\cup ", "∩": r"\cap ", "∅": r"\emptyset ",
    "∀": r"\forall ", "∃": r"\exists ", "∂": r"\partial ", "∇": r"\nabla ",
    "∫": r"\int ", "∑": r"\sum ", "∏": r"\prod ",
    "∠": r"\angle ", "⊥": r"\perp ", "∥": r"\parallel ", "△": r"\triangle ",
    "°": r"\circ ",
    "…": r"\dots ", "⋯": r"\cdots ", "⋮": r"\vdots ",
    "′": "'", "″": "''",
    "ℕ": r"\mathbb{N}", "ℤ": r"\mathbb{Z}", "ℚ": r"\mathbb{Q}",
    "ℝ": r"\mathbb{R}", "ℂ": r"\mathbb{C}",
    "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ", "δ": r"\delta ",
    "ε": r"\epsilon ", "ϵ": r"\epsilon ", "ζ": r"\zeta ", "η": r"\eta ",
    "θ": r"\theta ", "ι": r"\iota ", "κ": r"\kappa ", "λ": r"\lambda ",
    "μ": r"\mu ", "ν": r"\nu ", "ξ": r"\xi ", "π": r"\pi ",
    "ρ": r"\rho ", "σ": r"\sigma ", "τ": r"\tau ", "υ": r"\upsilon ",
    "φ": r"\varphi ", "ϕ": r"\phi ", "χ": r"\chi ", "ψ": r"\psi ", "ω": r"\omega ",
    "Α": "A", "Β": "B", "Γ": r"\Gamma ", "Δ": r"\Delta ", "∆": r"\Delta ",
    "Ε": "E", "Ζ": "Z", "Η": "H", "Θ": r"\Theta ", "Ι": "I", "Κ": "K",
    "Λ": r"\Lambda ", "Μ": "M", "Ν": "N", "Ξ": r"\Xi ", "Ο": "O", "Π": r"\Pi ",
    "Ρ": "P", "Σ": r"\Sigma ", "Τ": "T", "Υ": r"\Upsilon ", "Φ": r"\Phi ",
    "Χ": "X", "Ψ": r"\Psi ", "Ω": r"\Omega ",
}

_BIN_OPS = {"+", "−", "±", "∓", "×", "÷", "·", "⋅", "∩", "∪"}
_REL_OPS = {
    "=", "≠", "<", ">", "≤", "≥", "≈", "≡", "≅", "∼", "⋮",
    "⇒", "⇐", "⇔", "→", "←", "↔", "∈", "∉", "⊂", "⊆", "⊃", "⊇", "⊥", "∥",
}
_UNARY_PREV = {
    None, "(", "[", "{", "=", "+", "−", "×", "÷", ",", ";", ":",
    "≤", "≥", "<", ">", "≠", "⇒", "⇔", "→", "←", "≈", "≡", "±", "∓",
}
_TOKEN_RE = re.compile(r"[0-9]+(?:[.,][0-9]+)?|[A-Za-z]+|[À-ỹ]+|\s+|.")


class EqBox:
    __slots__ = ("alpha", "ascent", "descent")

    def __init__(self, alpha: np.ndarray, ascent: int, descent: int):
        self.alpha = alpha
        self.ascent = int(ascent)
        self.descent = int(descent)

    @property
    def height(self) -> int:
        return self.alpha.shape[0]

    @property
    def width(self) -> int:
        return self.alpha.shape[1]


def _space_box(width_px: int) -> EqBox:
    return EqBox(np.zeros((1, max(1, int(width_px))), dtype=np.uint8), 1, 0)


def _pad_lr(box: EqBox | None, pad_l: int, pad_r: int) -> EqBox | None:
    if box is None:
        return None
    pl = max(0, int(pad_l))
    pr = max(0, int(pad_r))
    if pl == 0 and pr == 0:
        return box
    h, w = box.alpha.shape
    out = np.zeros((h, w + pl + pr), dtype=np.uint8)
    out[:, pl : pl + w] = box.alpha
    return EqBox(out, box.ascent, box.descent)


def _hbox(boxes: list[EqBox | None], gap: int = 0) -> EqBox | None:
    items = [b for b in boxes if b is not None and b.width > 0 and b.height > 0]
    if not items:
        return None
    if len(items) == 1:
        return items[0]
    max_asc = max(0, max(b.ascent for b in items))
    max_desc = max(0, max(b.descent for b in items))
    total_h = max(1, max_asc + max_desc)
    total_w = sum(b.width for b in items) + max(0, gap) * (len(items) - 1)
    if total_w > MAX_PREVIEW_W:
        total_w = MAX_PREVIEW_W
    out = np.zeros((total_h, total_w), dtype=np.uint8)
    x = 0
    for b in items:
        if x >= total_w:
            break
        w_fit = min(b.width, total_w - x)
        y0 = max_asc - b.ascent
        out[y0 : y0 + b.height, x : x + w_fit] = np.maximum(
            out[y0 : y0 + b.height, x : x + w_fit], b.alpha[:, :w_fit]
        )
        x += b.width + max(0, gap)
    return EqBox(out, max_asc, max_desc)


def _render_mask(
    text: str,
    font_pt: float,
    dpi: int,
    italic: bool = False,
    bold: bool = False,
    use_math: bool = False,
    use_text_font: bool = False,
    cache: dict | None = None,
) -> EqBox | None:
    if not text:
        return None
    key = (text, round(font_pt, 2), dpi, italic, bold, use_math, use_text_font)
    if cache is not None and key in cache:
        return cache[key]

    est_w_in = max(1.0, min(14.0, len(text) * font_pt / 72.0 * 1.18 + 0.7))
    est_h_in = max(0.8, min(6.0, font_pt / 72.0 * 3.8 + 0.5))
    fig = Figure(figsize=(est_w_in, est_h_in), dpi=dpi)
    fig.patch.set_facecolor("none")
    fig.patch.set_alpha(0.0)
    canvas = FigureCanvasAgg(fig)
    try:
        if use_math:
            fig.text(
                0.5, 0.5, f"${text}$",
                fontsize=font_pt, ha="center", va="baseline", color="#000000",
            )
        else:
            kwargs = {
                "fontsize": font_pt,
                "fontfamily": TEXT_FONT if use_text_font else MATH_SERIF_FONT,
                "fontstyle": "italic" if italic else "normal",
                "fontweight": "bold" if bold else "normal",
                "ha": "center",
                "va": "baseline",
                "color": "#000000",
            }
            try:
                fig.text(0.5, 0.5, text, parse_math=False, **kwargs)
            except TypeError:
                fig.text(0.5, 0.5, text, **kwargs)
        canvas.draw()
        arr = np.asarray(canvas.buffer_rgba())
        img_h = arr.shape[0]
        alpha_full = arr[:, :, 3]
        ys, xs = np.where(alpha_full > 8)
        if ys.size == 0:
            res = None
        else:
            y0, y1 = int(ys.min()), int(ys.max()) + 1
            x0, x1 = int(xs.min()), int(xs.max()) + 1
            crop = alpha_full[y0:y1, x0:x1].copy()
            baseline_row = int(round(img_h * 0.5))
            res = EqBox(crop, baseline_row - y0, y1 - baseline_row)
    except Exception:
        res = None
    finally:
        fig.clear()
        del canvas, fig

    if cache is not None:
        cache[key] = res
    return res


def _render_fraction(num_box: EqBox | None, den_box: EqBox | None, font_pt: float, dpi: int) -> EqBox:
    em_px = font_pt * dpi / 72.0
    if num_box is None:
        num_box = _space_box(round(0.35 * em_px))
    if den_box is None:
        den_box = _space_box(round(0.35 * em_px))
    rule_h = max(2, round(0.052 * em_px))
    gap_top = max(3, round(0.22 * em_px))
    gap_bot = max(3, round(0.20 * em_px))
    bar_pad_x = max(3, round(0.16 * em_px))
    side_pad = max(2, round(0.08 * em_px))
    axis_px = round(0.26 * em_px)

    bar_w = max(num_box.width, den_box.width) + 2 * bar_pad_x
    total_w = bar_w + 2 * side_pad
    total_h = num_box.height + gap_top + rule_h + gap_bot + den_box.height
    canvas = np.zeros((total_h, total_w), dtype=np.uint8)
    nx = (total_w - num_box.width) // 2
    canvas[0 : num_box.height, nx : nx + num_box.width] = np.maximum(
        canvas[0 : num_box.height, nx : nx + num_box.width], num_box.alpha
    )
    y_bar = num_box.height + gap_top
    canvas[y_bar : y_bar + rule_h, side_pad : side_pad + bar_w] = 255
    y_den = y_bar + rule_h + gap_bot
    dx = (total_w - den_box.width) // 2
    canvas[y_den : y_den + den_box.height, dx : dx + den_box.width] = np.maximum(
        canvas[y_den : y_den + den_box.height, dx : dx + den_box.width], den_box.alpha
    )
    base_y = int(round(y_bar + rule_h * 0.5 + axis_px))
    return EqBox(canvas, base_y, total_h - base_y)


def _render_sqrt(rad_box: EqBox | None, deg_box: EqBox | None, font_pt: float, dpi: int) -> EqBox:
    em_px = font_pt * dpi / 72.0
    if rad_box is None:
        rad_box = _space_box(round(0.4 * em_px))
    rule_h = max(2, round(0.052 * em_px))
    top_gap = max(3, round(0.14 * em_px))
    bot_pad = max(2, round(0.06 * em_px))
    left_gap = max(2, round(0.08 * em_px))
    right_pad = max(2, round(0.10 * em_px))
    hook_w = max(10, round(0.42 * em_px))

    body_h = rule_h + top_gap + rad_box.height + bot_pad
    body_w = hook_w + left_gap + rad_box.width + right_pad
    extra_left = 0
    extra_top = 0
    if deg_box is not None:
        extra_left = max(0, deg_box.width - round(hook_w * 0.48))
        deg_y_bottom = round(body_h * 0.44)
        extra_top = max(0, deg_box.height - deg_y_bottom + max(2, round(0.04 * em_px)))

    total_h = body_h + extra_top
    total_w = body_w + extra_left
    ss = 3
    im = Image.new("L", (body_w * ss, body_h * ss), 0)
    draw = ImageDraw.Draw(im)
    lw = max(2, rule_h * ss)
    bar_y = (rule_h * 0.5) * ss
    p0 = (round(0.04 * hook_w * ss), round(0.60 * body_h * ss))
    p1 = (round(0.28 * hook_w * ss), round(0.54 * body_h * ss))
    p2 = (round(0.56 * hook_w * ss), round((body_h - bot_pad) * ss))
    p3 = (round(hook_w * ss), round(bar_y))
    p4 = (round(body_w * ss) - 1, round(bar_y))
    draw.line([p0, p1], fill=255, width=lw)
    draw.line([p1, p2], fill=255, width=max(lw + 1, round(lw * 1.45)))
    draw.line([p2, p3, p4], fill=255, width=lw, joint="curve")
    sym_arr = np.asarray(im.resize((body_w, body_h), _LANCZOS), dtype=np.uint8)

    out = np.zeros((total_h, total_w), dtype=np.uint8)
    out[extra_top:, extra_left:] = np.maximum(out[extra_top:, extra_left:], sym_arr)
    rad_y = extra_top + rule_h + top_gap
    rad_x = extra_left + hook_w + left_gap
    out[rad_y : rad_y + rad_box.height, rad_x : rad_x + rad_box.width] = np.maximum(
        out[rad_y : rad_y + rad_box.height, rad_x : rad_x + rad_box.width], rad_box.alpha
    )
    if deg_box is not None:
        dx = max(0, extra_left + round(hook_w * 0.48) - deg_box.width)
        dy = max(0, extra_top + round(body_h * 0.44) - deg_box.height - max(2, round(0.03 * em_px)))
        out[dy : dy + deg_box.height, dx : dx + deg_box.width] = np.maximum(
            out[dy : dy + deg_box.height, dx : dx + deg_box.width], deg_box.alpha
        )
    ascent = rad_y + rad_box.ascent
    return EqBox(out, ascent, total_h - ascent)


def _render_script(
    base_box: EqBox | None, sub_box: EqBox | None, sup_box: EqBox | None, font_pt: float, dpi: int
) -> EqBox | None:
    em_px = font_pt * dpi / 72.0
    if base_box is None:
        base_box = _space_box(round(0.15 * em_px))
    if sub_box is None and sup_box is None:
        return base_box

    x_gap = max(1, round(0.04 * em_px))
    sup_asc = sup_desc = sub_asc = sub_desc = 0
    if sup_box is not None:
        sup_shift = max(round(0.42 * em_px), base_box.ascent - round(0.28 * em_px))
        sup_asc = sup_shift + sup_box.ascent
        sup_desc = sup_box.descent - sup_shift
    if sub_box is not None:
        sub_shift = max(round(0.22 * em_px), base_box.descent + round(0.10 * em_px))
        sub_asc = sub_box.ascent - sub_shift
        sub_desc = sub_shift + sub_box.descent

    if sup_box is not None and sub_box is not None:
        min_gap = max(3, round(0.10 * em_px))
        overlap = sub_asc - (-sup_desc - min_gap)
        if overlap > 0:
            push = (overlap + 1) // 2
            sup_asc += push
            sup_desc -= push
            sub_asc -= push
            sub_desc += push

    max_asc = max(0, base_box.ascent, sup_asc if sup_box else 0, sub_asc if sub_box else 0)
    max_desc = max(0, base_box.descent, sup_desc if sup_box else 0, sub_desc if sub_box else 0)
    scr_w = max(sub_box.width if sub_box else 0, sup_box.width if sup_box else 0)
    total_h = max(1, max_asc + max_desc)
    total_w = base_box.width + x_gap + scr_w

    out = np.zeros((total_h, total_w), dtype=np.uint8)
    by = max_asc - base_box.ascent
    out[by : by + base_box.height, 0 : base_box.width] = np.maximum(
        out[by : by + base_box.height, 0 : base_box.width], base_box.alpha
    )
    sx = base_box.width + x_gap
    if sup_box is not None:
        sy = max_asc - sup_asc
        out[sy : sy + sup_box.height, sx : sx + sup_box.width] = np.maximum(
            out[sy : sy + sup_box.height, sx : sx + sup_box.width], sup_box.alpha
        )
    if sub_box is not None:
        sy = max_asc - sub_asc
        out[sy : sy + sub_box.height, sx : sx + sub_box.width] = np.maximum(
            out[sy : sy + sub_box.height, sx : sx + sub_box.width], sub_box.alpha
        )
    return EqBox(out, max_asc, max_desc)


def _render_delim_glyph(ch: str, body: EqBox | None, font_pt: float, dpi: int, cache: dict) -> EqBox | None:
    if not ch:
        return None
    em_px = font_pt * dpi / 72.0
    axis_px = round(0.26 * em_px)
    if body is not None:
        top_a = max(body.ascent - axis_px, round(0.55 * em_px))
        bot_a = max(body.descent + axis_px, round(0.35 * em_px))
        target_h = 2 * max(top_a, bot_a) + max(4, round(0.10 * em_px))
    else:
        target_h = round(em_px)

    if target_h <= round(1.38 * em_px) or ch not in ("(", ")", "[", "]", "{", "}", "|", "‖"):
        if ch in ("{", "}", "‖"):
            tex_map = {"{": r"\{", "}": r"\}", "‖": r"\|"}
            return _render_mask(tex_map[ch], font_pt, dpi, use_math=True, cache=cache)
        return _render_mask(ch, font_pt, dpi, use_math=False, cache=cache)

    h = min(MAX_PREVIEW_H, max(round(1.5 * em_px), target_h))
    lw = max(2, round(0.052 * em_px))
    ss = 3
    if ch in ("|", "‖"):
        w = max(8, round(0.18 * em_px if ch == "|" else 0.28 * em_px))
        im = Image.new("L", (w * ss, h * ss), 0)
        d = ImageDraw.Draw(im)
        if ch == "|":
            xm = round(w * 0.5 * ss)
            d.line([(xm, lw), (xm, h * ss - lw)], fill=255, width=lw * ss)
        else:
            x1 = round(w * 0.30 * ss)
            x2 = round(w * 0.70 * ss)
            d.line([(x1, lw), (x1, h * ss - lw)], fill=255, width=lw * ss)
            d.line([(x2, lw), (x2, h * ss - lw)], fill=255, width=lw * ss)
    elif ch in ("[", "]"):
        w = max(12, round(0.30 * em_px))
        im = Image.new("L", (w * ss, h * ss), 0)
        d = ImageDraw.Draw(im)
        pad = round(lw * ss * 0.7)
        x_in = round(0.22 * w * ss) if ch == "[" else round(0.78 * w * ss)
        x_out = round(0.88 * w * ss) if ch == "[" else round(0.12 * w * ss)
        d.line([(x_out, pad), (x_in, pad), (x_in, h * ss - pad), (x_out, h * ss - pad)],
               fill=255, width=lw * ss, joint="curve")
    elif ch in ("(", ")"):
        w = max(14, round(0.34 * em_px))
        im = Image.new("L", (w * ss, h * ss), 0)
        d = ImageDraw.Draw(im)
        pad = round(lw * ss * 0.7)
        pts = []
        for k in range(41):
            t = k / 40.0
            y = pad + t * (h * ss - 2 * pad)
            bulge = math.sin(math.pi * t) ** 0.75
            x = (0.86 - 0.72 * bulge) * w * ss if ch == "(" else (0.14 + 0.72 * bulge) * w * ss
            pts.append((x, y))
        d.line(pts, fill=255, width=round(lw * ss * 1.05), joint="curve")
    else:
        w = max(18, round(0.46 * em_px))
        im = Image.new("L", (w * ss, h * ss), 0)
        d = ImageDraw.Draw(im)
        pad = round(lw * ss * 0.7)
        mid_y = h * ss * 0.5
        half_h = mid_y - pad
        x_mid = w * ss * 0.5
        x_tip = w * ss * 0.12 if ch == "{" else w * ss * 0.88
        x_end = w * ss * 0.88 if ch == "{" else w * ss * 0.12
        pts = []
        for k in range(25):
            t = k / 24.0
            y = pad + t * half_h
            if t < 0.18:
                s = t / 0.18
                x = x_end + (x_mid - x_end) * math.sin(s * math.pi * 0.5)
            elif t < 0.82:
                x = x_mid
            else:
                s = (t - 0.82) / 0.18
                x = x_mid + (x_tip - x_mid) * (1.0 - math.cos(s * math.pi * 0.5))
            pts.append((x, y))
        for k in range(1, 25):
            t = k / 24.0
            y = mid_y + t * half_h
            if t < 0.18:
                s = t / 0.18
                x = x_tip + (x_mid - x_tip) * math.sin(s * math.pi * 0.5)
            elif t < 0.82:
                x = x_mid
            else:
                s = (t - 0.82) / 0.18
                x = x_mid + (x_end - x_mid) * (1.0 - math.cos(s * math.pi * 0.5))
            pts.append((x, y))
        d.line(pts, fill=255, width=lw * ss, joint="curve")

    arr = np.asarray(im.resize((w, h), _LANCZOS), dtype=np.uint8)
    ascent = round(h * 0.5) + axis_px
    return EqBox(arr, ascent, h - ascent)


def _render_over_under_bar(box: EqBox | None, is_top: bool, font_pt: float, dpi: int) -> EqBox | None:
    if box is None:
        return None
    em_px = font_pt * dpi / 72.0
    rule_h = max(2, round(0.050 * em_px))
    gap = max(2, round(0.10 * em_px))
    w = box.width + max(2, round(0.06 * em_px))
    h = box.height + gap + rule_h
    out = np.zeros((h, w), dtype=np.uint8)
    bx = (w - box.width) // 2
    if is_top:
        out[0:rule_h, :] = 255
        out[rule_h + gap :, bx : bx + box.width] = np.maximum(
            out[rule_h + gap :, bx : bx + box.width], box.alpha
        )
        asc = rule_h + gap + box.ascent
    else:
        out[0 : box.height, bx : bx + box.width] = np.maximum(
            out[0 : box.height, bx : bx + box.width], box.alpha
        )
        out[box.height + gap :, :] = 255
        asc = box.ascent
    return EqBox(out, asc, h - asc)


def _render_accent(box: EqBox | None, chr_val: str, font_pt: float, dpi: int) -> EqBox | None:
    if box is None:
        return None
    em_px = font_pt * dpi / 72.0
    if chr_val in ("\u0304", "¯", "ˉ"):
        return _render_over_under_bar(box, True, font_pt, dpi)
    lw = max(2, round(0.048 * em_px))
    gap = max(2, round(0.10 * em_px))
    acc_h = max(9, round(0.26 * em_px))
    w = max(box.width, round(0.45 * em_px))
    ss = 3
    im = Image.new("L", (w * ss, acc_h * ss), 0)
    d = ImageDraw.Draw(im)
    if chr_val in ("\u20d7", "→"):
        ym = round(acc_h * 0.55 * ss)
        x0 = round(0.06 * w * ss)
        x1 = round(0.94 * w * ss)
        d.line([(x0, ym), (x1, ym)], fill=255, width=lw * ss)
        ah = round(0.16 * em_px * ss)
        d.line([(x1 - ah, ym - round(ah * 0.65)), (x1, ym), (x1 - ah, ym + round(ah * 0.65))],
               fill=255, width=lw * ss, joint="curve")
    elif chr_val in ("\u0302", "^", "ˆ"):
        d.line([
            (round(0.08 * w * ss), round(0.86 * acc_h * ss)),
            (round(0.50 * w * ss), round(0.14 * acc_h * ss)),
            (round(0.92 * w * ss), round(0.86 * acc_h * ss)),
        ], fill=255, width=lw * ss, joint="curve")
    elif chr_val in ("\u23dc", "⌒", "⌢"):
        pts = [
            (round((0.06 + 0.88 * (k / 24.0)) * w * ss),
             round((0.86 - 0.72 * math.sin(math.pi * (k / 24.0))) * acc_h * ss))
            for k in range(25)
        ]
        d.line(pts, fill=255, width=lw * ss, joint="curve")
    elif chr_val in ("\u0303", "~"):
        pts = [
            (round((0.08 + 0.84 * (k / 24.0)) * w * ss),
             round((0.50 - 0.30 * math.sin(2 * math.pi * (k / 24.0))) * acc_h * ss))
            for k in range(25)
        ]
        d.line(pts, fill=255, width=lw * ss, joint="curve")
    else:
        return _render_over_under_bar(box, True, font_pt, dpi)

    acc_arr = np.asarray(im.resize((w, acc_h), _LANCZOS), dtype=np.uint8)
    total_h = acc_h + gap + box.height
    out = np.zeros((total_h, w), dtype=np.uint8)
    out[0:acc_h, :] = acc_arr
    bx = (w - box.width) // 2
    out[acc_h + gap :, bx : bx + box.width] = np.maximum(
        out[acc_h + gap :, bx : bx + box.width], box.alpha
    )
    asc = acc_h + gap + box.ascent
    return EqBox(out, asc, total_h - asc)


def _render_run_tokens(
    raw: str, font_pt: float, dpi: int, is_normal: bool, is_plain: bool,
    is_bold: bool, is_bb: bool, cache: dict, prev_state: dict
) -> EqBox | None:
    em_px = font_pt * dpi / 72.0
    boxes: list[EqBox | None] = []
    if is_normal:
        for ch_part in re.split(r"(\s+)", raw):
            if not ch_part:
                continue
            if ch_part.isspace():
                boxes.append(_space_box(round(0.25 * em_px * len(ch_part))))
            else:
                boxes.append(_render_mask(
                    ch_part, font_pt, dpi, italic=False, bold=is_bold,
                    use_math=False, use_text_font=True, cache=cache
                ))
        prev_state["tok"] = "text"
        return _hbox(boxes)

    for tok in _TOKEN_RE.findall(raw):
        if tok.isspace():
            if "\u2003" in tok:
                boxes.append(_space_box(round(0.85 * em_px)))
            elif "\u2002" in tok:
                boxes.append(_space_box(round(0.45 * em_px)))
            else:
                boxes.append(_space_box(round(0.20 * em_px)))
            continue
        if is_bb and tok in _BB_MAP:
            boxes.append(_render_mask(_UNICODE_TO_TEX[tok] if tok in _UNICODE_TO_TEX else rf"\mathbb{{{tok}}}",
                                      font_pt, dpi, use_math=True, cache=cache))
            prev_state["tok"] = tok
            continue
        ch_norm = "−" if tok == "-" else tok
        if ch_norm in _UNICODE_TO_TEX:
            b = _render_mask(_UNICODE_TO_TEX[ch_norm], font_pt, dpi, use_math=True, cache=cache)
            if ch_norm in _REL_OPS:
                gp = round(0.18 * em_px)
                b = _pad_lr(b, gp, gp)
            elif ch_norm in _BIN_OPS:
                is_unary = (ch_norm in ("+", "−", "±", "∓")) and (prev_state["tok"] in _UNARY_PREV)
                b = _pad_lr(b, 0 if is_unary else round(0.14 * em_px),
                            round(0.03 * em_px) if is_unary else round(0.14 * em_px))
            boxes.append(b)
            prev_state["tok"] = ch_norm
        elif ch_norm[0].isdigit():
            boxes.append(_render_mask(ch_norm, font_pt, dpi, italic=False, bold=is_bold, cache=cache))
            prev_state["tok"] = ch_norm
        elif ch_norm.isalpha() and all(ord(c) < 128 for c in ch_norm):
            low = ch_norm.lower()
            if is_plain or low in _KNOWN_FUNCS:
                b = _render_mask(ch_norm, font_pt, dpi, italic=False, bold=is_bold, use_text_font=True, cache=cache)
                if low in _KNOWN_FUNCS:
                    b = _pad_lr(b, 0, round(0.08 * em_px))
            else:
                b = _render_mask(ch_norm, font_pt, dpi, italic=True, bold=is_bold, cache=cache)
            boxes.append(b)
            prev_state["tok"] = ch_norm
        elif ch_norm in (",", ";", ":"):
            b = _render_mask(ch_norm, font_pt, dpi, italic=False, cache=cache)
            boxes.append(_pad_lr(b, 0, round(0.14 * em_px)))
            prev_state["tok"] = ch_norm
        else:
            b = _render_mask(ch_norm, font_pt, dpi, italic=False, bold=is_bold, use_text_font=True, cache=cache)
            boxes.append(b)
            prev_state["tok"] = ch_norm
    return _hbox(boxes)


def _omml_to_box(node, font_pt: float, dpi: int, level: int, cache: dict, prev_state: dict) -> EqBox | None:
    local = etree.QName(node).localname
    em_px = font_pt * dpi / 72.0

    if local in (
        "rPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "naryPr",
        "dPr", "accPr", "barPr", "funcPr", "mPr", "eqArrPr", "ctrlPr",
        "argPr", "groupChrPr", "boxPr", "borderBoxPr", "phantPr", "oMathParaPr",
    ):
        return None

    if local in ("oMath", "oMathPara", "e", "num", "den", "sub", "sup", "deg", "fName", "lim"):
        sub_state = {"tok": None}
        items = [_omml_to_box(c, font_pt, dpi, level, cache, sub_state) for c in node]
        prev_state["tok"] = sub_state["tok"]
        return _hbox(items)

    if local == "r":
        rpr = node.find(_m_tag("rPr"))
        is_normal = is_plain = is_bold = is_bb = False
        if rpr is not None:
            is_normal = rpr.find(_m_tag("nor")) is not None
            sty = _m_val(rpr, "sty")
            scr = _m_val(rpr, "scr")
            if sty == "p":
                is_plain = True
            elif sty in ("b", "bi"):
                is_bold = True
            if scr == "double-struck":
                is_bb = True
        raw = "".join(c.text for c in node if etree.QName(c).localname == "t" and c.text)
        if not raw:
            return None
        return _render_run_tokens(raw, font_pt, dpi, is_normal, is_plain, is_bold, is_bb, cache, prev_state)

    if local == "t":
        return _render_run_tokens(node.text or "", font_pt, dpi, False, False, False, False, cache, prev_state)

    if local == "f":
        ftype = _m_val(node.find(_m_tag("fPr")), "type", "bar")
        num_el = node.find(_m_tag("num"))
        den_el = node.find(_m_tag("den"))
        inner_pt = font_pt if level == 0 else max(7.5, font_pt * 0.78)
        nb = _omml_to_box(num_el, inner_pt, dpi, level + 1, cache, {"tok": None}) if num_el is not None else None
        db = _omml_to_box(den_el, inner_pt, dpi, level + 1, cache, {"tok": None}) if den_el is not None else None
        prev_state["tok"] = "frac"
        if ftype == "lin":
            sl = _render_mask("/", font_pt, dpi, cache=cache)
            return _hbox([nb, _pad_lr(sl, 2, 2), db])
        return _pad_lr(_render_fraction(nb, db, inner_pt, dpi), round(0.06 * em_px), round(0.06 * em_px))

    if local == "rad":
        deg_hide = _m_val(node.find(_m_tag("radPr")), "degHide", "")
        e_el = node.find(_m_tag("e"))
        deg_el = node.find(_m_tag("deg"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        db = None
        if deg_el is not None and deg_hide not in ("1", "on", "true"):
            if "".join(t.text for t in deg_el.iter(_m_tag("t")) if t.text).strip():
                db = _omml_to_box(deg_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None})
        prev_state["tok"] = "rad"
        return _pad_lr(_render_sqrt(eb, db, font_pt, dpi), round(0.04 * em_px), round(0.04 * em_px))

    if local == "sSup":
        e_el = node.find(_m_tag("e"))
        sup_el = node.find(_m_tag("sup"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        sp = _omml_to_box(sup_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sup_el is not None else None
        prev_state["tok"] = "sup"
        return _render_script(eb, None, sp, font_pt, dpi)

    if local == "sSub":
        e_el = node.find(_m_tag("e"))
        sub_el = node.find(_m_tag("sub"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        sb = _omml_to_box(sub_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sub_el is not None else None
        prev_state["tok"] = "sub"
        return _render_script(eb, sb, None, font_pt, dpi)

    if local == "sSubSup":
        e_el = node.find(_m_tag("e"))
        sub_el = node.find(_m_tag("sub"))
        sup_el = node.find(_m_tag("sup"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        sb = _omml_to_box(sub_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sub_el is not None else None
        sp = _omml_to_box(sup_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sup_el is not None else None
        prev_state["tok"] = "subsup"
        return _render_script(eb, sb, sp, font_pt, dpi)

    if local == "d":
        dpr = node.find(_m_tag("dPr"))
        beg, end, sep = "(", ")", "|"
        if dpr is not None:
            b_el = dpr.find(_m_tag("begChr"))
            e_el = dpr.find(_m_tag("endChr"))
            s_el = dpr.find(_m_tag("sepChr"))
            if b_el is not None:
                beg = b_el.get(_m_tag("val"), "")
            if e_el is not None:
                end = e_el.get(_m_tag("val"), "")
            if s_el is not None:
                sep = s_el.get(_m_tag("val"), "")
        elems = node.findall(_m_tag("e"))
        parts: list[EqBox | None] = []
        for idx, el in enumerate(elems):
            if idx > 0 and sep:
                sb = _render_mask(sep, font_pt, dpi, cache=cache)
                parts.append(_pad_lr(sb, round(0.08 * em_px), round(0.08 * em_px)))
            parts.append(_omml_to_box(el, font_pt, dpi, level, cache, {"tok": None}))
        body = _hbox(parts)
        lb = _render_delim_glyph(beg, body, font_pt, dpi, cache)
        rb = _render_delim_glyph(end, body, font_pt, dpi, cache)
        prev_state["tok"] = ")" if end else "delim"
        return _hbox([
            _pad_lr(lb, 0, round(0.06 * em_px)) if lb else None,
            body,
            _pad_lr(rb, round(0.06 * em_px), 0) if rb else None,
        ])

    if local == "func":
        fn = node.find(_m_tag("fName"))
        e = node.find(_m_tag("e"))
        fb = _omml_to_box(fn, font_pt, dpi, level, cache, {"tok": None}) if fn is not None else None
        eb = _omml_to_box(e, font_pt, dpi, level, cache, {"tok": None}) if e is not None else None
        prev_state["tok"] = "func"
        return _hbox([fb, _space_box(round(0.08 * em_px)), eb])

    if local == "nary":
        op_ch = _m_val(node.find(_m_tag("naryPr")), "chr", "∫") or "∫"
        op_tex = _UNICODE_TO_TEX.get(op_ch, r"\int ")
        op_box = _render_mask(op_tex, font_pt * 1.45, dpi, use_math=True, cache=cache)
        sub_el = node.find(_m_tag("sub"))
        sup_el = node.find(_m_tag("sup"))
        e_el = node.find(_m_tag("e"))
        sb = _omml_to_box(sub_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sub_el is not None else None
        sp = _omml_to_box(sup_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if sup_el is not None else None
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        op_full = _render_script(op_box, sb, sp, font_pt * 1.15, dpi)
        prev_state["tok"] = "nary"
        return _hbox([_pad_lr(op_full, 0, round(0.08 * em_px)), eb])

    if local in ("limLow", "limUpp"):
        e_el = node.find(_m_tag("e"))
        lim_el = node.find(_m_tag("lim"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        lb = _omml_to_box(lim_el, max(6.5, font_pt * 0.58), dpi, level + 1, cache, {"tok": None}) if lim_el is not None else None
        if eb is None:
            return lb
        if lb is None:
            return eb
        gap = max(2, round(0.08 * em_px))
        w = max(eb.width, lb.width)
        h = eb.height + gap + lb.height
        out = np.zeros((h, w), dtype=np.uint8)
        ex = (w - eb.width) // 2
        lx = (w - lb.width) // 2
        if local == "limLow":
            out[0 : eb.height, ex : ex + eb.width] = np.maximum(out[0 : eb.height, ex : ex + eb.width], eb.alpha)
            out[eb.height + gap :, lx : lx + lb.width] = np.maximum(out[eb.height + gap :, lx : lx + lb.width], lb.alpha)
            asc = eb.ascent
        else:
            out[0 : lb.height, lx : lx + lb.width] = np.maximum(out[0 : lb.height, lx : lx + lb.width], lb.alpha)
            out[lb.height + gap :, ex : ex + eb.width] = np.maximum(out[lb.height + gap :, ex : ex + eb.width], eb.alpha)
            asc = lb.height + gap + eb.ascent
        prev_state["tok"] = "lim"
        return EqBox(out, asc, h - asc)

    if local == "acc":
        chr_val = _m_val(node.find(_m_tag("accPr")), "chr", "\u0302") or "\u0302"
        e_el = node.find(_m_tag("e"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        prev_state["tok"] = "acc"
        return _render_accent(eb, chr_val, font_pt, dpi)

    if local == "bar":
        pos = _m_val(node.find(_m_tag("barPr")), "pos", "top")
        e_el = node.find(_m_tag("e"))
        eb = _omml_to_box(e_el, font_pt, dpi, level, cache, {"tok": None}) if e_el is not None else None
        prev_state["tok"] = "bar"
        return _render_over_under_bar(eb, pos != "bot", font_pt, dpi)

    if local == "m":
        col_jc: list[str] = []
        mpr = node.find(_m_tag("mPr"))
        if mpr is not None:
            mcs = mpr.find(_m_tag("mcs"))
            if mcs is not None:
                for mc in mcs.findall(_m_tag("mc")):
                    mcpr = mc.find(_m_tag("mcPr"))
                    cnt = int(_m_val(mcpr, "count", "1") or "1")
                    jc = _m_val(mcpr, "mcJc", "center")
                    col_jc.extend([jc] * cnt)
        grid: list[list[EqBox | None]] = []
        for mr in node.findall(_m_tag("mr")):
            cells = mr.findall(_m_tag("e"))
            if not cells:
                cells = [mc.find(_m_tag("e")) for mc in mr.findall(_m_tag("mc"))]
            grid.append([
                _omml_to_box(c, font_pt, dpi, level, cache, {"tok": None}) if c is not None else None
                for c in cells
            ])
        if not grid:
            return None
        ncols = max(len(r) for r in grid)
        col_w = [max((r[c].width if c < len(r) and r[c] is not None else 0) for r in grid) for c in range(ncols)]
        row_h = [max((cell.height if cell is not None else round(em_px)) for cell in r) for r in grid]
        c_gap = max(8, round(0.95 * em_px))
        r_gap = max(5, round(0.36 * em_px))
        total_w = min(MAX_PREVIEW_W, sum(col_w) + c_gap * max(0, ncols - 1))
        total_h = min(MAX_PREVIEW_H, sum(row_h) + r_gap * max(0, len(grid) - 1))
        out = np.zeros((total_h, total_w), dtype=np.uint8)
        y = 0
        for r_idx, r in enumerate(grid):
            x = 0
            rh = row_h[r_idx]
            if y >= total_h:
                break
            for c_idx in range(ncols):
                if x >= total_w:
                    break
                cell = r[c_idx] if c_idx < len(r) else None
                if cell is not None:
                    jc = col_jc[c_idx] if c_idx < len(col_jc) else "left"
                    if jc == "center":
                        cx = x + (col_w[c_idx] - cell.width) // 2
                    elif jc == "right":
                        cx = x + (col_w[c_idx] - cell.width)
                    else:
                        cx = x
                    cy = y + (rh - cell.height) // 2
                    wf = min(cell.width, total_w - cx)
                    hf = min(cell.height, total_h - cy)
                    if wf > 0 and hf > 0:
                        out[cy : cy + hf, cx : cx + wf] = np.maximum(
                            out[cy : cy + hf, cx : cx + wf], cell.alpha[:hf, :wf]
                        )
                x += col_w[c_idx] + c_gap
            y += rh + r_gap
        asc = round(total_h * 0.5) + round(0.26 * em_px)
        prev_state["tok"] = "m"
        return EqBox(out, asc, total_h - asc)

    if local == "eqArr":
        rows = [_omml_to_box(el, font_pt, dpi, level, cache, {"tok": None}) for el in node.findall(_m_tag("e"))]
        rows = [r for r in rows if r is not None]
        if not rows:
            return None
        row_gap = max(5, round(0.36 * em_px))
        w = min(MAX_PREVIEW_W, max(r.width for r in rows))
        h = min(MAX_PREVIEW_H, sum(r.height for r in rows) + row_gap * (len(rows) - 1))
        out = np.zeros((h, w), dtype=np.uint8)
        y = 0
        for r in rows:
            if y >= h:
                break
            wf = min(r.width, w)
            hf = min(r.height, h - y)
            out[y : y + hf, 0:wf] = np.maximum(out[y : y + hf, 0:wf], r.alpha[:hf, :wf])
            y += r.height + row_gap
        asc = round(h * 0.5) + round(0.26 * em_px)
        prev_state["tok"] = "eqArr"
        return EqBox(out, asc, h - asc)

    return _hbox([_omml_to_box(c, font_pt, dpi, level, cache, prev_state) for c in node])


def render_omml_png(omml_node, font_pt: int, cache: dict) -> tuple[bytes, float, float, float] | None:
    box = None
    try:
        box = _omml_to_box(omml_node, float(font_pt), PREVIEW_DPI, 0, cache, {"tok": None})
    except Exception:
        box = None
    if box is None or box.width <= 0 or box.height <= 0:
        plain = "".join(t.text for t in omml_node.iter(_m_tag("t")) if t.text).strip()
        if plain:
            box = _render_mask(plain, float(font_pt), PREVIEW_DPI, use_text_font=True, cache=cache)
    if box is None or box.width <= 0 or box.height <= 0:
        return None

    pad_x = max(4, round(PREVIEW_DPI * 0.010))
    pad_y = max(4, round(PREVIEW_DPI * 0.010))
    h, w = box.alpha.shape
    full_a = np.zeros((h + 2 * pad_y, w + 2 * pad_x), dtype=np.uint8)
    full_a[pad_y : pad_y + h, pad_x : pad_x + w] = box.alpha
    rgba = np.zeros((full_a.shape[0], full_a.shape[1], 4), dtype=np.uint8)
    rgba[:, :, 3] = full_a

    buf = io.BytesIO()
    Image.fromarray(rgba, mode="RGBA").save(buf, format="PNG", dpi=(PREVIEW_DPI, PREVIEW_DPI))
    width_pt = rgba.shape[1] * 72.0 / PREVIEW_DPI
    height_pt = rgba.shape[0] * 72.0 / PREVIEW_DPI
    descent_pt = (box.descent + pad_y) * 72.0 / PREVIEW_DPI
    return buf.getvalue(), width_pt, height_pt, descent_pt


# ══════════════════════════════════════════════════════════════════════════════
# 4. DUONG ONG CHUYEN DOI TOAN BO FILE .DOCX
# ══════════════════════════════════════════════════════════════════════════════

def _rels_path_for(xml_name: str) -> str:
    return posixpath.join(posixpath.dirname(xml_name), "_rels", posixpath.basename(xml_name) + ".rels")


def _next_rid(rel_root, prefix: str = "rId") -> str:
    used = {el.get("Id", "") for el in rel_root if el.tag.endswith("Relationship")}
    n = 1
    while f"{prefix}{n}" in used:
        n += 1
    return f"{prefix}{n}"


def _ensure_default_ct(ct_root, ext: str, content_type: str) -> None:
    ext_low = ext.lower()
    for el in ct_root:
        if el.tag.endswith("Default") and (el.get("Extension", "").lower() == ext_low):
            return
    etree.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension=ext_low, ContentType=content_type)


def _in_fallback(elem) -> bool:
    cur = elem.getparent()
    fb_tag = f"{{{MC_NS}}}Fallback"
    while cur is not None:
        if cur.tag == fb_tag:
            return True
        cur = cur.getparent()
    return False


def _make_ole_run(
    ole_rid: str,
    img_rid: str | None,
    shape_id: str,
    obj_id: str,
    width_pt: float,
    height_pt: float,
    descent_pt: float,
) -> etree._Element:
    run = etree.Element(f"{{{W_NS}}}r")
    pos_hp = round(-descent_pt * 2.0)
    if pos_hp != 0:
        rpr = etree.SubElement(run, f"{{{W_NS}}}rPr")
        etree.SubElement(rpr, f"{{{W_NS}}}position").set(f"{{{W_NS}}}val", str(pos_hp))

    w_obj = etree.SubElement(run, f"{{{W_NS}}}object")
    w_obj.set(f"{{{W_NS}}}dxaOrig", str(max(100, round(width_pt * 20))))
    w_obj.set(f"{{{W_NS}}}dyaOrig", str(max(100, round(height_pt * 20))))

    v_shape = etree.SubElement(w_obj, f"{{{V_NS}}}shape")
    v_shape.set("id", shape_id)
    v_shape.set("type", "#_x0000_t75")
    v_shape.set("style", f"width:{width_pt:.2f}pt;height:{height_pt:.2f}pt")
    v_shape.set(f"{{{O_NS}}}ole", "")
    if img_rid:
        im = etree.SubElement(v_shape, f"{{{V_NS}}}imagedata")
        im.set(f"{{{R_NS}}}id", img_rid)
        im.set(f"{{{O_NS}}}title", "")

    ole = etree.SubElement(w_obj, f"{{{O_NS}}}OLEObject")
    ole.set("Type", "Embed")
    ole.set("ProgID", "Equation.DSMT4")
    ole.set("ShapeID", shape_id)
    ole.set("DrawAspect", "Content")
    ole.set("ObjectID", obj_id)
    ole.set(f"{{{R_NS}}}id", ole_rid)
    return run


def convert_docx(input_path: Path, output_path: Path, font_pt: int = 12) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    existing_names = set(entries.keys())
    ole_idx = 1
    while f"word/embeddings/oleObject{ole_idx}.bin" in existing_names:
        ole_idx += 1
    img_idx = 1
    while f"word/media/mt_preview_{img_idx}.png" in existing_names:
        img_idx += 1

    ct_path = "[Content_Types].xml"
    ct_root = etree.fromstring(entries[ct_path], parser=parser)
    ct_changed = False

    stats = {
        "omml_before": 0,
        "mt_added": 0,
        "images_added": 0,
        "errors": 0,
        "skipped": 0,
    }
    shape_seq = 1025
    obj_seq = 1860162412
    render_cache: dict = {}

    for xml_name in list(entries.keys()):
        if not TARGET_XML_RE.match(xml_name):
            continue
        try:
            root = etree.fromstring(entries[xml_name], parser=parser)
        except etree.XMLSyntaxError:
            continue

        omath_list = [om for om in root.iter(_m_tag("oMath")) if not _in_fallback(om)]
        if not omath_list:
            continue

        rels_name = _rels_path_for(xml_name)
        if rels_name in entries:
            rel_root = etree.fromstring(entries[rels_name], parser=parser)
        else:
            rel_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

        xml_changed = False
        rels_changed = False

        for om in omath_list:
            stats["omml_before"] += 1
            try:
                mtef_bytes = MtefEncoder(full_pt=font_pt).encode_omml(om)
                if not mtef_bytes:
                    stats["skipped"] += 1
                    continue

                ole_bytes = make_mathtype_ole(mtef_bytes)
                bin_rel_target = f"embeddings/oleObject{ole_idx}.bin"
                bin_zip_path = f"word/{bin_rel_target}"
                entries[bin_zip_path] = ole_bytes
                existing_names.add(bin_zip_path)
                ole_idx += 1

                ole_rid = _next_rid(rel_root, "rIdMt")
                etree.SubElement(
                    rel_root, f"{{{REL_NS}}}Relationship",
                    Id=ole_rid, Type=OLE_REL_TYPE, Target=bin_rel_target,
                )
                rels_changed = True

                prev = render_omml_png(om, font_pt=font_pt, cache=render_cache)
                img_rid = None
                if prev is not None:
                    png_bytes, width_pt, height_pt, descent_pt = prev
                    img_rel_target = f"media/mt_preview_{img_idx}.png"
                    img_zip_path = f"word/{img_rel_target}"
                    entries[img_zip_path] = png_bytes
                    existing_names.add(img_zip_path)
                    img_idx += 1

                    img_rid = _next_rid(rel_root, "rIdMtImg")
                    etree.SubElement(
                        rel_root, f"{{{REL_NS}}}Relationship",
                        Id=img_rid, Type=IMG_REL_TYPE, Target=img_rel_target,
                    )
                    stats["images_added"] += 1
                else:
                    width_pt, height_pt, descent_pt = 24.0, float(font_pt) * 1.4, float(font_pt) * 0.3

                shape_id = f"_x0000_i{shape_seq}"
                shape_seq += 1
                obj_id = f"_{obj_seq}"
                obj_seq += 1

                ole_run = _make_ole_run(
                    ole_rid, img_rid, shape_id, obj_id, width_pt, height_pt, descent_pt
                )

                replace_node = om
                parent = om.getparent()
                if parent is not None and parent.tag == _m_tag("oMathPara"):
                    replace_node = parent
                    parent = parent.getparent()
                if parent is None:
                    stats["skipped"] += 1
                    continue

                idx = list(parent).index(replace_node)
                parent.remove(replace_node)
                parent.insert(idx, ole_run)

                stats["mt_added"] += 1
                xml_changed = True
                ct_changed = True
            except Exception:
                stats["errors"] += 1

        if xml_changed:
            entries[xml_name] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
        if rels_changed:
            entries[rels_name] = etree.tostring(
                rel_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    if ct_changed:
        _ensure_default_ct(ct_root, "bin", "application/vnd.openxmlformats-officedocument.oleObject")
        _ensure_default_ct(ct_root, "png", "image/png")
        entries[ct_path] = etree.tostring(
            ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return stats