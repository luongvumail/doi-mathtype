"""Chuyen cong thuc MathType (Equation.DSMT4 / Equation.3) trong file .docx sang Word Equation (OMML).

Quy trinh: OLE2 (Equation Native) -> giai ma MTEF v5/v3 -> cay OMML (<m:oMath>) chuan Word.
Khong can cai them thu vien ngoai (chi dung thu vien chuan Python va lxml).
"""
import posixpath
import re
import struct
import zipfile
from pathlib import Path

from lxml import etree

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)

# ══════════════════════════════════════════════════════════════════════════════
# 1. DOC STREAM MTEF TU OLE2 (VA DU PHONG TU ANH WMF AppsMFCC)
# ══════════════════════════════════════════════════════════════════════════════

def parse_ole2_streams(data: bytes) -> dict[str, bytes]:
    if len(data) < 512 or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return {}
    u_sec_shift, u_mini_shift = struct.unpack_from("<HH", data, 30)
    if u_sec_shift not in (9, 12) or u_mini_shift not in (6, 7):
        return {}
    sec_size = 1 << u_sec_shift
    mini_size = 1 << u_mini_shift
    first_dir = struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    first_minifat = struct.unpack_from("<I", data, 60)[0]
    first_difat = struct.unpack_from("<I", data, 68)[0]
    num_difat = struct.unpack_from("<I", data, 72)[0]
    difat_ids = [s for s in struct.unpack_from("<109I", data, 76) if s < 0xFFFFFFFC]

    def read_sec(sid: int) -> bytes:
        off = (sid + 1) * sec_size
        if off < 0 or off + sec_size > len(data):
            return b""
        return data[off : off + sec_size]

    d_sid = first_difat
    for _ in range(min(num_difat, 1024)):
        if d_sid >= 0xFFFFFFFC:
            break
        dsec = read_sec(d_sid)
        if len(dsec) < sec_size:
            break
        n_ents = sec_size // 4 - 1
        difat_ids.extend(s for s in struct.unpack_from(f"<{n_ents}I", dsec, 0) if s < 0xFFFFFFFC)
        d_sid = struct.unpack_from("<I", dsec, n_ents * 4)[0]

    fat: list[int] = []
    for s in difat_ids:
        sec = read_sec(s)
        if len(sec) >= 4:
            fat.extend(struct.unpack_from(f"<{len(sec) // 4}I", sec, 0))

    def read_chain(start: int, table: list[int], unit_read, limit: int = 0) -> bytes:
        buf = bytearray()
        sid = start
        seen: set[int] = set()
        max_len = limit if limit > 0 else 4_000_000
        while sid < 0xFFFFFFFC and sid not in seen and len(buf) < max_len:
            seen.add(sid)
            chunk = unit_read(sid)
            if not chunk:
                break
            buf.extend(chunk)
            if sid >= len(table):
                break
            sid = table[sid]
        return bytes(buf[:limit]) if limit > 0 else bytes(buf)

    dir_raw = read_chain(first_dir, fat, read_sec)
    root_entry = None
    entries = []
    for i in range(0, len(dir_raw) - 127, 128):
        rec = dir_raw[i : i + 128]
        nlen = struct.unpack_from("<H", rec, 64)[0]
        etype = rec[66]
        if etype == 0 or nlen < 2 or nlen > 64:
            continue
        name = rec[: nlen - 2].decode("utf-16le", "replace")
        start_s = struct.unpack_from("<I", rec, 116)[0]
        s_size = struct.unpack_from("<Q" if sec_size == 4096 else "<I", rec, 120)[0]
        entries.append((name, etype, start_s, s_size))
        if etype == 5:
            root_entry = (start_s, s_size)

    minifat: list[int] = []
    ministream = b""
    if first_minifat < 0xFFFFFFFC and root_entry and root_entry[1] > 0:
        mf_raw = read_chain(first_minifat, fat, read_sec)
        if len(mf_raw) >= 4:
            minifat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw, 0))
        ministream = read_chain(root_entry[0], fat, read_sec, root_entry[1])

    streams: dict[str, bytes] = {}
    for name, etype, start_s, s_size in entries:
        if etype != 2:
            continue
        if s_size == 0:
            streams[name] = b""
        elif s_size < mini_cutoff and minifat and ministream:
            streams[name] = read_chain(
                start_s,
                minifat,
                lambda msid: ministream[msid * mini_size : (msid + 1) * mini_size],
                s_size,
            )
        else:
            streams[name] = read_chain(start_s, fat, read_sec, s_size)
    return streams


def extract_mtef_from_ole(ole_bytes: bytes) -> bytes:
    streams = parse_ole2_streams(ole_bytes)
    eq = next((v for k, v in streams.items() if k.lower() == "equation native"), b"")
    if not eq:
        return b""
    if len(eq) >= 28 and struct.unpack_from("<I", eq, 0)[0] == 28:
        cb_obj = struct.unpack_from("<I", eq, 8)[0]
        if 0 < cb_obj <= len(eq) - 28:
            return eq[28 : 28 + cb_obj]
        return eq[28:]
    return eq


def extract_mtef_from_wmf(wmf_bytes: bytes) -> bytes:
    """Du phong: trich MTEF tu comment AppsMFCC trong file anh WMF cua MathType."""
    if len(wmf_bytes) < 40:
        return b""
    off = 22 if struct.unpack_from("<I", wmf_bytes, 0)[0] == 0x9AC6CDD7 else 0
    off += 18
    chunks = bytearray()
    while off + 6 <= len(wmf_bytes):
        sz_words, fn = struct.unpack_from("<IH", wmf_bytes, off)
        if sz_words < 3:
            break
        payload = wmf_bytes[off + 6 : off + sz_words * 2]
        if fn == 0x0626 and len(payload) > 22:
            esc_fn = struct.unpack_from("<H", payload, 0)[0]
            if esc_fn == 0x000F and payload[4:12] == b"AppsMFCC":
                data_len = struct.unpack_from("<I", payload, 14)[0]
                part = payload[22 : 22 + data_len]
                chunks.extend(part)
        off += sz_words * 2
        if fn == 0:
            break
    return bytes(chunks)


# ══════════════════════════════════════════════════════════════════════════════
# 2. GIAI MA MTEF v5 / v3
# ══════════════════════════════════════════════════════════════════════════════

TF_TEXT = 1
TF_FUNCTION = 2
TF_VARIABLE = 3
TF_LCGREEK = 4
TF_UCGREEK = 5
TF_SYMBOL = 6
TF_VECTOR = 7
TF_NUMBER = 8
TF_MTEXTRA = 11
TF_EXPAND = 22
TF_SPACE = 24

# Bang chuyen ma 8-bit cua font Symbol -> Unicode (cho MTEF v3 hoac thieu MTCode)
_SYMBOL_8BIT = {
    0x22: "∀", 0x24: "∃", 0x27: "∋", 0x2A: "*", 0x2B: "+", 0x2D: "−", 0x2F: "/",
    0x3C: "<", 0x3D: "=", 0x3E: ">", 0x40: "≅",
    0x41: "Α", 0x42: "Β", 0x43: "Χ", 0x44: "Δ", 0x45: "Ε", 0x46: "Φ", 0x47: "Γ",
    0x48: "Η", 0x49: "Ι", 0x4B: "Κ", 0x4C: "Λ", 0x4D: "Μ", 0x4E: "Ν", 0x4F: "Ο",
    0x50: "Π", 0x51: "Θ", 0x52: "Ρ", 0x53: "Σ", 0x54: "Τ", 0x55: "Υ", 0x57: "Ω",
    0x58: "Ξ", 0x59: "Ψ", 0x5A: "Ζ", 0x5E: "⊥",
    0x61: "α", 0x62: "β", 0x63: "χ", 0x64: "δ", 0x65: "ε", 0x66: "φ", 0x67: "γ",
    0x68: "η", 0x69: "ι", 0x6B: "κ", 0x6C: "λ", 0x6D: "μ", 0x6E: "ν", 0x6F: "ο",
    0x70: "π", 0x71: "θ", 0x72: "ρ", 0x73: "σ", 0x74: "τ", 0x75: "υ", 0x77: "ω",
    0x78: "ξ", 0x79: "ψ", 0x7A: "ζ", 0x7E: "∼",
    0xA2: "′", 0xA3: "≤", 0xA5: "∞", 0xAB: "↔", 0xAC: "←", 0xAD: "↑", 0xAE: "→",
    0xAF: "↓", 0xB0: "°", 0xB1: "±", 0xB2: "″", 0xB3: "≥", 0xB4: "×", 0xB5: "∝",
    0xB6: "∂", 0xB7: "•", 0xB8: "÷", 0xB9: "≠", 0xBA: "≡", 0xBB: "≈", 0xBC: "…",
    0xC6: "∅", 0xC7: "∩", 0xC8: "∪", 0xC9: "⊃", 0xCA: "⊇", 0xCB: "⊄", 0xCC: "⊂",
    0xCD: "⊆", 0xCE: "∈", 0xCF: "∉", 0xD0: "∠", 0xD1: "∇", 0xD5: "∏", 0xD6: "√",
    0xD7: "⋅", 0xD8: "¬", 0xD9: "∧", 0xDA: "∨", 0xDB: "⇔", 0xDC: "⇐", 0xDE: "⇒",
    0xE5: "∑", 0xF2: "∫",
}

_MTEXTRA_8BIT = {
    0x4C: "⋯",
    0x4D: "⋮",
    0x4E: "⋱",
    0x50: "∥",
    0x6D: "∓",
    0x6E: " ",      # Ky tu space/fallback trong mot so file MathType 7.4
}

_MTCODE_SPECIAL = {
    0xEF00: "",       # alignment mark
    0xEF01: "",       # zero space
    0xEF02: "\u2009", # 1pt / thin space
    0xEF03: "\u2009", # thin space
    0xEF04: "\u2005", # thick space
    0xEF05: "\u2003", # em space
    0xEC07: "|",      # left abs bar
    0xEC08: "|",      # right abs bar
    0xEC09: "‖",      # left norm
    0xEC0A: "‖",      # right norm
    0xF000: "",
}

_BB_MAP = {"N": "ℕ", "Z": "ℤ", "Q": "ℚ", "R": "ℝ", "C": "ℂ"}


class MtefParser:
    def __init__(self, data: bytes):
        self.d = data
        self.pos = 0
        self.n = len(data)
        self.ver = 5
        self.fonts: dict[int, tuple[int, str]] = {}
        self.font_styles: dict[int, tuple[int, int]] = {}
        self.encodings: dict[int, str] = {}
        self.enc_next = 5
        self.font_next = 1
        self.fstyle_next = 1

    def u8(self) -> int:
        v = self.d[self.pos]
        self.pos += 1
        return v

    def u16(self) -> int:
        v = struct.unpack_from("<H", self.d, self.pos)[0]
        self.pos += 2
        return v

    def i16(self) -> int:
        v = struct.unpack_from("<h", self.d, self.pos)[0]
        self.pos += 2
        return v

    def cstr(self) -> str:
        z = self.d.find(b"\x00", self.pos)
        if z == -1:
            s = self.d[self.pos :].decode("latin1", "replace")
            self.pos = self.n
            return s
        s = self.d[self.pos : z].decode("latin1", "replace")
        self.pos = z + 1
        return s

    def read_nudge(self) -> None:
        b1, b2 = self.u8(), self.u8()
        if b1 == 128 and b2 == 128:
            self.i16()
            self.i16()

    def read_var_int(self) -> int:
        b = self.u8()
        return self.u16() if b == 0xFF else b

    def read_tmpl_var(self) -> int:
        b1 = self.u8()
        if b1 & 0x80:
            b2 = self.u8()
            return (b1 & 0x7F) | (b2 << 8)
        return b1

    def read_dim_array(self) -> None:
        count = self.u8()
        nib_idx = 0
        cur_byte = 0
        for _ in range(count):
            while True:
                if nib_idx % 2 == 0:
                    cur_byte = self.u8()
                    nib = (cur_byte >> 4) & 0xF
                else:
                    nib = cur_byte & 0xF
                nib_idx += 1
                if nib == 0xF:
                    break

    def read_ruler(self) -> None:
        n_stops = self.u8()
        for _ in range(n_stops):
            self.u8()
            self.u16()

    def read_eqn_prefs(self) -> None:
        self.u8()  # options
        self.read_dim_array()  # sizes
        self.read_dim_array()  # spaces
        n_styles = self.u8()
        for _ in range(n_styles):
            fdef = self.u8()
            if fdef != 0:
                self.u8()

    def read_embell_list(self) -> list[int]:
        embells: list[int] = []
        while self.pos < self.n:
            rec = self.u8()
            rec_type = rec if self.ver >= 5 else (rec & 0x0F)
            if rec_type == 0:
                break
            if rec_type == 6:  # EMBELL
                opts = self.u8() if self.ver >= 5 else (rec >> 4)
                if opts & 0x08:
                    self.read_nudge()
                embells.append(self.u8())
            elif rec_type == 15:  # COLOR inside embell list (MathType 7.4)
                self.read_var_int()
            elif rec_type == 16:  # COLOR_DEF
                opts = self.u8()
                for _ in range(4 if (opts & 0x01) else 3):
                    self.u16()
                if opts & 0x04:
                    self.cstr()
            else:
                break
        return embells

    def _decode_char(self, tf: int, mtcode: int | None, f8: int | None) -> tuple[str, str]:
        """Tra ve (chuoi_ky_tu, kieu_hien_thi: 'math'|'plain'|'text'|'bold'|'bb')."""
        if tf == TF_SPACE:
            return (_MTCODE_SPECIAL.get(mtcode or 0, " "), "plain")

        if mtcode in _MTCODE_SPECIAL:
            return (_MTCODE_SPECIAL[mtcode], "plain")

        # Double-struck / custom font style (tf < 0 -> index vao font_styles)
        if tf < 0:
            style_idx = -tf
            fdef, cstyle = self.font_styles.get(style_idx, (0, 0))
            _enc, fname = self.fonts.get(fdef, (0, ""))
            if mtcode and 0x2100 <= mtcode <= 0x214F:
                return (chr(mtcode), "bb")
            if "euclid" in fname.lower() or "blackboard" in fname.lower():
                if f8 is not None and chr(f8) in _BB_MAP:
                    return (_BB_MAP[chr(f8)], "bb")
            ch = chr(mtcode) if mtcode and mtcode != 0xFFFD else (chr(f8) if f8 else "")
            if cstyle & 0x01:
                return (ch, "bold")
            return (ch, "plain" if not (cstyle & 0x02) else "math")

        # Ky tu bi vo thanh 0xFFFD trong MT Extra (file MathType 7.4 cu)
        if mtcode == 0xFFFD:
            if tf == TF_MTEXTRA and f8 in _MTEXTRA_8BIT:
                return (_MTEXTRA_8BIT[f8], "plain")
            if tf in (TF_SYMBOL, TF_LCGREEK, TF_UCGREEK) and f8 in _SYMBOL_8BIT:
                return (_SYMBOL_8BIT[f8], "math" if tf == TF_LCGREEK else "plain")
            return (" ", "plain")

        # Khong co MTCode (hoac MTEF v3)
        ch = ""
        if mtcode is not None and 0 < mtcode < 0xE000:
            ch = chr(mtcode)
        elif f8 is not None:
            if tf in (TF_SYMBOL, TF_LCGREEK, TF_UCGREEK):
                ch = _SYMBOL_8BIT.get(f8, chr(f8))
            elif tf == TF_MTEXTRA:
                ch = _MTEXTRA_8BIT.get(f8, "")
            else:
                ch = bytes([f8]).decode("cp1252", "replace")

        if ch == "\u00a0":
            ch = " "

        if tf == TF_TEXT:
            return (ch, "text")
        if tf == TF_VECTOR:
            return (ch, "bold")
        if tf == TF_VARIABLE or tf == TF_LCGREEK:
            return (ch, "math")
        if tf in (TF_FUNCTION, TF_NUMBER, TF_UCGREEK, TF_SYMBOL, TF_MTEXTRA, TF_EXPAND):
            # Dau tru ASCII '-' trong Symbol la dau tru toan hoc '−'
            if tf == TF_SYMBOL and ch == "-":
                ch = "−"
            return (ch, "plain")
        return (ch, "math")

    def read_record_list(self) -> list:
        out = []
        while self.pos < self.n:
            rec_byte = self.u8()
            rec_type = rec_byte if self.ver >= 5 else (rec_byte & 0x0F)
            if rec_type == 0:  # END
                break
            elif rec_type == 1:  # LINE
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                if opts & 0x04:
                    self.u16()
                if opts & 0x02:
                    rtag = self.u8()
                    if (rtag if self.ver >= 5 else (rtag & 0x0F)) == 7:
                        self.read_ruler()
                    else:
                        self.pos -= 1
                if opts & 0x01:
                    out.append(("line", None))
                else:
                    out.append(("line", self.read_record_list()))
            elif rec_type == 2:  # CHAR
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                tf_raw = self.u8()
                tf = (tf_raw - 128) if self.ver >= 5 else (tf_raw - 128 if tf_raw >= 128 else tf_raw)
                mtcode = None
                f8 = None
                if self.ver >= 5:
                    if not (opts & 0x02):
                        mtcode = self.u16()
                    if opts & 0x04:
                        f8 = self.u8()
                    if opts & 0x10:
                        _f16 = self.u16()
                else:
                    # MTEF v3: 2-byte character code (low byte is font code)
                    code16 = self.u16()
                    f8 = code16 & 0xFF
                    mtcode = code16 if tf in (TF_TEXT, TF_FUNCTION, TF_VARIABLE, TF_VECTOR, TF_NUMBER) else None
                embells = self.read_embell_list() if (opts & 0x01) else []
                ch, style = self._decode_char(tf, mtcode, f8)
                if ch or embells:
                    out.append(("char", ch, style, tf, embells))
            elif rec_type == 3:  # TMPL
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                selector = self.u8()
                variation = self.read_tmpl_var() if self.ver >= 5 else self.u8()
                tmpl_opts = self.u8()
                slots = self.read_record_list()
                out.append(("tmpl", selector, variation, tmpl_opts, slots))
            elif rec_type == 4:  # PILE
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                halign = self.u8()
                valign = self.u8()
                if opts & 0x02:
                    rtag = self.u8()
                    if (rtag if self.ver >= 5 else (rtag & 0x0F)) == 7:
                        self.read_ruler()
                    else:
                        self.pos -= 1
                lines = self.read_record_list()
                out.append(("pile", halign, valign, lines))
            elif rec_type == 5:  # MATRIX
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                _valign = self.u8()
                h_just = self.u8()
                _v_just = self.u8()
                rows = self.u8()
                cols = self.u8()
                self.pos += (2 * (rows + 1) + 7) // 8 + (2 * (cols + 1) + 7) // 8
                cells = self.read_record_list()
                out.append(("matrix", rows, cols, h_just, cells))
            elif rec_type == 6:  # EMBELL
                opts = self.u8() if self.ver >= 5 else (rec_byte >> 4)
                if opts & 0x08:
                    self.read_nudge()
                self.u8()
            elif rec_type == 7:  # RULER
                self.read_ruler()
            elif rec_type == 8:  # FONT_STYLE_DEF
                fdef = self.u8()
                cstyle = self.u8()
                self.font_styles[self.fstyle_next] = (fdef, cstyle)
                self.fstyle_next += 1
            elif rec_type == 9:  # SIZE
                b = self.u8()
                if b == 100:
                    self.u8()
                    self.u16()
                elif b == 101:
                    self.i16()
                else:
                    self.u8()
            elif rec_type in (10, 11, 12, 13, 14):  # FULL..SUBSYM
                pass
            elif rec_type == 15:  # COLOR
                self.read_var_int()
            elif rec_type == 16:  # COLOR_DEF
                opts = self.u8()
                for _ in range(4 if (opts & 0x01) else 3):
                    self.u16()
                if opts & 0x04:
                    self.cstr()
            elif rec_type == 17:  # FONT_DEF
                enc = self.u8()
                name = self.cstr()
                self.fonts[self.font_next] = (enc, name)
                self.font_next += 1
            elif rec_type == 18:  # EQN_PREFS
                self.read_eqn_prefs()
            elif rec_type == 19:  # ENCODING_DEF
                name = self.cstr()
                self.encodings[self.enc_next] = name
                self.enc_next += 1
            elif rec_type >= 100:  # FUTURE record (skip by length)
                flen = self.read_var_int()
                self.pos = min(self.n, self.pos + flen)
            else:
                raise ValueError(f"Record MTEF khong ho tro: {rec_type} tai vi tri {self.pos - 1}")
        return out

    def parse(self) -> list:
        if len(self.d) < 5:
            raise ValueError("Du lieu MTEF qua ngan")
        self.ver = self.u8()
        self.u8()  # platform
        self.u8()  # product
        self.u8()  # prod_ver
        self.u8()  # prod_subver
        if self.ver >= 5:
            self.cstr()  # app key (DSMT6 / DSMT7 / ...)
            self.u8()    # equation options
        return self.read_record_list()


# ══════════════════════════════════════════════════════════════════════════════
# 3. CHUYEN CAY MTEF -> OMML (<m:oMath>) CHUAN MICROSOFT WORD
# ══════════════════════════════════════════════════════════════════════════════

def _m(local: str) -> str:
    return f"{{{M_NS}}}{local}"


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _el(tag: str, **attrs) -> etree._Element:
    e = etree.Element(tag)
    for k, v in attrs.items():
        e.set(k, v)
    return e


def _m_prop(parent: etree._Element, local: str, val: str | None = None) -> etree._Element:
    el = etree.SubElement(parent, _m(local))
    if val is not None:
        el.set(_m("val"), val)
    return el


def _make_run(text: str, style: str) -> etree._Element:
    r = etree.Element(_m("r"))
    if style in ("text", "plain", "bold"):
        rpr = etree.SubElement(r, _m("rPr"))
        if style == "text":
            _m_prop(rpr, "nor")
        elif style == "plain":
            _m_prop(rpr, "sty", "p")
        elif style == "bold":
            _m_prop(rpr, "sty", "b")
    wrpr = etree.SubElement(r, _w("rPr"))
    rfonts = etree.SubElement(wrpr, _w("rFonts"))
    rfonts.set(_w("ascii"), "Cambria Math")
    rfonts.set(_w("hAnsi"), "Cambria Math")
    rfonts.set(_w("cs"), "Cambria Math")
    t = etree.SubElement(r, _m("t"))
    if text and (text[0].isspace() or text[-1].isspace() or "  " in text):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def _wrap_tag(local: str, nodes: list[etree._Element]) -> etree._Element:
    el = etree.Element(_m(local))
    for n in nodes:
        el.append(n)
    return el


def _wrap_e(nodes: list[etree._Element]) -> etree._Element:
    return _wrap_tag("e", nodes)


def _wrap_acc(inner: list[etree._Element], acc_chr: str) -> etree._Element:
    acc = etree.Element(_m("acc"))
    apr = etree.SubElement(acc, _m("accPr"))
    _m_prop(apr, "chr", acc_chr)
    acc.append(_wrap_e(inner))
    return acc


def _wrap_arc(inner: list[etree._Element]) -> etree._Element:
    gc = etree.Element(_m("groupChr"))
    gpr = etree.SubElement(gc, _m("groupChrPr"))
    _m_prop(gpr, "chr", "⏜")
    _m_prop(gpr, "pos", "top")
    _m_prop(gpr, "vertJc", "bot")
    gc.append(_wrap_e(inner))
    return gc


def _wrap_bar(inner: list[etree._Element], pos: str = "top") -> etree._Element:
    bar = etree.Element(_m("bar"))
    bpr = etree.SubElement(bar, _m("barPr"))
    _m_prop(bpr, "pos", pos)
    bar.append(_wrap_e(inner))
    return bar


def _wrap_fence(body_nodes: list[etree._Element], beg: str, end: str, sep: str = "") -> etree._Element:
    d = etree.Element(_m("d"))
    dpr = etree.SubElement(d, _m("dPr"))
    _m_prop(dpr, "begChr", beg)
    if sep:
        _m_prop(dpr, "sepChr", sep)
    _m_prop(dpr, "endChr", end)
    d.append(_wrap_e(body_nodes))
    return d


def _apply_embells(node: etree._Element, embells: list[int]) -> list[etree._Element]:
    cur = node
    primes = ""
    for et in embells:
        if et == 2:      # emb1DOT
            cur = _wrap_acc([cur], "\u0307")
        elif et == 3:    # emb2DOT
            cur = _wrap_acc([cur], "\u0308")
        elif et == 4:    # emb3DOT
            cur = _wrap_acc([cur], "\u20DB")
        elif et == 5:    # emb1PRIME
            primes += "′"
        elif et == 6:    # emb2PRIME
            primes += "″"
        elif et == 7:    # embBPRIME
            primes += "‵"
        elif et == 8:    # embTILDE
            cur = _wrap_acc([cur], "\u0303")
        elif et == 9:    # embHAT
            cur = _wrap_acc([cur], "\u0302")
        elif et == 10:   # embNOT
            cur = _wrap_acc([cur], "\u0338")
        elif et in (11, 14):  # embRARROW / embR1ARROW
            cur = _wrap_acc([cur], "\u20D7")
        elif et in (12, 15):  # embLARROW / embL1ARROW
            cur = _wrap_acc([cur], "\u20D6")
        elif et == 13:   # embBARROW
            cur = _wrap_acc([cur], "\u20E1")
        elif et in (17, 16):  # embOBAR / embMBAR
            cur = _wrap_bar([cur], "top")
        elif et == 18:   # emb3PRIME
            primes += "‴"
        elif et == 19:   # embFROWN (arc)
            cur = _wrap_acc([cur], "\u0311")
        elif et == 25:   # embUBAR
            cur = _wrap_bar([cur], "bot")
    res = [cur]
    if primes:
        res.append(_make_run(primes, "plain"))
    return res


def _slots_lines(slots: list) -> list[list | None]:
    """Trich cac slot LINE tu danh sach record con cua TMPL."""
    return [s[1] for s in slots if s[0] == "line"]


def _slots_chars(slots: list) -> list[str]:
    """Trich cac ky tu ngoac/toan tu (khong phai LINE) cua TMPL."""
    return [s[1] for s in slots if s[0] == "char" and s[1]]


def _is_nonempty_line(line_items) -> bool:
    return bool(line_items)


_FENCE_SEL = {
    0: ("⟨", "⟩"),
    1: ("(", ")"),
    2: ("{", "}"),
    3: ("[", "]"),
    4: ("|", "|"),
    5: ("‖", "‖"),
    6: ("⌊", "⌋"),
    7: ("⌈", "⌉"),
}

_BIGOP_SEL = {
    15: "∫",
    16: "∑",
    17: "∏",
    18: "∐",
    19: "⋃",
    20: "⋂",
    21: "∫",
    22: "∑",
}

_KNOWN_FUNCS_STR = {
    "sin", "cos", "tan", "cot", "tg", "cotg", "arcsin", "arccos", "arctan",
    "log", "ln", "lg", "lim", "max", "min", "exp", "det", "mod",
}


def _emit_line(items: list | None) -> list[etree._Element]:
    if not items:
        return []
    out: list[etree._Element] = []

    # Gom cac ky tu lien ke cung style (khong co embell) thanh 1 <m:r> gon gang
    buf_text = ""
    buf_style = ""

    def flush_buf():
        nonlocal buf_text, buf_style
        if buf_text:
            # Tach rieng ky tu cuoi neu ngay sau la script (sSub/sSup) -> se xu ly truoc khi goi flush
            out.append(_make_run(buf_text, buf_style))
            buf_text = ""
            buf_style = ""

    def pop_base_for_script() -> etree._Element:
        nonlocal buf_text, buf_style
        if buf_text:
            if len(buf_text) > 1:
                prefix, last_ch = buf_text[:-1], buf_text[-1]
                out.append(_make_run(prefix, buf_style))
                base = _make_run(last_ch, buf_style)
            else:
                base = _make_run(buf_text, buf_style)
            buf_text = ""
            buf_style = ""
            return base
        if out:
            return out.pop()
        return _make_run("", "math")

    i = 0
    n = len(items)
    while i < n:
        node = items[i]
        kind = node[0]

        if kind == "char":
            _, ch, style, tf, embells = node
            if not ch and not embells:
                i += 1
                continue
            # Truong hop file MathType 7.4 de ngoac '{' hoac '[' roi dung truoc MATRIX
            if ch in "{[" and not embells and i + 1 < n and items[i + 1][0] in ("matrix", "pile"):
                flush_buf()
                nxt = _emit_single(items[i + 1])
                out.append(_wrap_fence(nxt, ch, ""))
                i += 2
                continue
            if embells:
                flush_buf()
                base_r = _make_run(ch, style)
                out.extend(_apply_embells(base_r, embells))
            else:
                if buf_text and buf_style == style:
                    buf_text += ch
                else:
                    flush_buf()
                    buf_text = ch
                    buf_style = style
            i += 1
            continue

        if kind == "tmpl" and node[1] in (27, 28, 29):
            # Subscript (27), Superscript (28), SubSup (29)
            selector, variation, _topts, slots = node[1], node[2], node[3], node[4]
            lines = _slots_lines(slots)
            sub_items = lines[0] if len(lines) > 0 else None
            sup_items = lines[1] if len(lines) > 1 else None
            has_sub = _is_nonempty_line(sub_items)
            has_sup = _is_nonempty_line(sup_items)
            is_pre = bool(variation & 0x01)

            if is_pre and i + 1 < n:
                flush_buf()
                base_nodes = _emit_single(items[i + 1])
                el = etree.Element(_m("sPre"))
                el.append(_wrap_tag("sub", _emit_line(sub_items)))
                el.append(_wrap_tag("sup", _emit_line(sup_items)))
                el.append(_wrap_e(base_nodes))
                out.append(el)
                i += 2
                continue

            base = pop_base_for_script()
            if has_sub and has_sup:
                el = etree.Element(_m("sSubSup"))
                el.append(_wrap_e([base]))
                el.append(_wrap_tag("sub", _emit_line(sub_items)))
                el.append(_wrap_tag("sup", _emit_line(sup_items)))
                out.append(el)
            elif has_sup:
                el = etree.Element(_m("sSup"))
                el.append(_wrap_e([base]))
                el.append(_wrap_tag("sup", _emit_line(sup_items)))
                out.append(el)
            elif has_sub:
                el = etree.Element(_m("sSub"))
                el.append(_wrap_e([base]))
                el.append(_wrap_tag("sub", _emit_line(sub_items)))
                out.append(el)
            else:
                out.append(base)
            i += 1
            continue

        flush_buf()
        out.extend(_emit_single(node))
        i += 1

    flush_buf()
    return out


def _emit_single(node) -> list[etree._Element]:
    kind = node[0]
    if kind == "line":
        return _emit_line(node[1])

    if kind == "pile":
        _, _halign, _valign, raw_lines = node
        eq_arr = etree.Element(_m("eqArr"))
        for ln in raw_lines:
            if ln[0] == "line":
                eq_arr.append(_wrap_e(_emit_line(ln[1])))
        return [eq_arr]

    if kind == "matrix":
        _, nrows, ncols, h_just, raw_cells = node
        cell_lines = [c[1] for c in raw_cells if c[0] == "line"]
        m = etree.Element(_m("m"))
        mpr = etree.SubElement(m, _m("mPr"))
        mcs = etree.SubElement(mpr, _m("mcs"))
        mc = etree.SubElement(mcs, _m("mc"))
        mcpr = etree.SubElement(mc, _m("mcPr"))
        _m_prop(mcpr, "count", str(max(1, ncols)))
        jc = {0: "left", 1: "center", 2: "right"}.get(h_just, "left")
        _m_prop(mcpr, "mcJc", jc)
        idx = 0
        for _r in range(nrows):
            mr = etree.SubElement(m, _m("mr"))
            for _c in range(ncols):
                c_items = cell_lines[idx] if idx < len(cell_lines) else []
                idx += 1
                mr.append(_wrap_e(_emit_line(c_items)))
        return [m]

    if kind == "tmpl":
        _, sel, var, _topts, slots = node
        lines = _slots_lines(slots)
        chars = _slots_chars(slots)

        # Fences 0..7
        if sel in _FENCE_SEL:
            def_l, def_r = _FENCE_SEL[sel]
            has_l = bool(var & 0x01)
            has_r = bool(var & 0x02)
            beg = def_l if has_l else ""
            end = def_r if has_r else ""
            body = _emit_line(lines[0]) if lines else []
            return [_wrap_fence(body, beg, end)]

        # Mixed brackets 8, 9
        if sel in (8, 9):
            body = _emit_line(lines[0]) if lines else []
            beg = chars[0] if len(chars) >= 1 else "["
            end = chars[1] if len(chars) >= 2 else "]"
            return [_wrap_fence(body, beg, end)]

        # Root 10
        if sel == 10:
            rad = etree.Element(_m("rad"))
            rad_items = lines[0] if len(lines) > 0 else []
            deg_items = lines[1] if len(lines) > 1 else None
            if not _is_nonempty_line(deg_items):
                rpr = etree.SubElement(rad, _m("radPr"))
                _m_prop(rpr, "degHide", "1")
                rad.append(etree.Element(_m("deg")))
            else:
                deg = etree.SubElement(rad, _m("deg"))
                for ch_el in _emit_line(deg_items):
                    deg.append(ch_el)
            rad.append(_wrap_e(_emit_line(rad_items)))
            return [rad]

        # Fraction 11
        if sel == 11:
            f = etree.Element(_m("f"))
            if var & 0x01:  # slash fraction
                fpr = etree.SubElement(f, _m("fPr"))
                _m_prop(fpr, "type", "lin")
            num = etree.SubElement(f, _m("num"))
            for ch_el in _emit_line(lines[0] if len(lines) > 0 else []):
                num.append(ch_el)
            den = etree.SubElement(f, _m("den"))
            for ch_el in _emit_line(lines[1] if len(lines) > 1 else []):
                den.append(ch_el)
            return [f]

        # Underbar 12 / Overbar 13
        if sel in (12, 13):
            body = _emit_line(lines[0] if lines else [])
            return [_wrap_bar(body, "bot" if sel == 12 else "top")]

        # Arrow with top/bottom script 14
        if sel == 14:
            arr_chr = chars[0] if chars else "→"
            top_items = lines[0] if len(lines) > 0 else None
            bot_items = lines[1] if len(lines) > 1 else None
            cur = _make_run(arr_chr, "plain")
            if _is_nonempty_line(bot_items):
                ll = etree.Element(_m("limLow"))
                ll.append(_wrap_e([cur]))
                lim = etree.SubElement(ll, _m("lim"))
                for ch_el in _emit_line(bot_items):
                    lim.append(ch_el)
                cur = ll
            if _is_nonempty_line(top_items):
                lu = etree.Element(_m("limUpp"))
                lu.append(_wrap_e([cur]))
                lim = etree.SubElement(lu, _m("lim"))
                for ch_el in _emit_line(top_items):
                    lim.append(ch_el)
                cur = lu
            return [cur]

        # Big operators 15..22
        if sel in _BIGOP_SEL:
            op_chr = chars[0] if chars else _BIGOP_SEL[sel]
            body_items = lines[0] if len(lines) > 0 else []
            lo_items = lines[1] if len(lines) > 1 else None
            up_items = lines[2] if len(lines) > 2 else None
            nary = etree.Element(_m("nary"))
            npr = etree.SubElement(nary, _m("naryPr"))
            _m_prop(npr, "chr", op_chr)
            _m_prop(npr, "limLoc", "subSup" if sel in (15, 21) else "undOvr")
            if not _is_nonempty_line(lo_items):
                _m_prop(npr, "subHide", "1")
            if not _is_nonempty_line(up_items):
                _m_prop(npr, "supHide", "1")
            sub_el = etree.SubElement(nary, _m("sub"))
            for ch_el in _emit_line(lo_items):
                sub_el.append(ch_el)
            sup_el = etree.SubElement(nary, _m("sup"))
            for ch_el in _emit_line(up_items):
                sup_el.append(ch_el)
            nary.append(_wrap_e(_emit_line(body_items)))
            return [nary]

        # Limit / underscript / overscript 23
        if sel == 23:
            main_nodes = _emit_line(lines[0] if len(lines) > 0 else [])
            lo_items = lines[1] if len(lines) > 1 else None
            up_items = lines[2] if len(lines) > 2 else None
            # Truong hop dac biet trong file MathType 7.4: cung tron AB ma hoa bang tmLIM voi upper = 1 ky tu loi/arc
            if (
                not _is_nonempty_line(lo_items)
                and up_items
                and len(up_items) == 1
                and up_items[0][0] == "char"
                and up_items[0][1] in (" ", "⌒", "\u2322", "\u0311", "\u23dc")
            ):
                return [_wrap_arc(main_nodes)]
            cur_nodes = main_nodes
            if _is_nonempty_line(lo_items):
                ll = etree.Element(_m("limLow"))
                ll.append(_wrap_e(cur_nodes))
                lim = etree.SubElement(ll, _m("lim"))
                for ch_el in _emit_line(lo_items):
                    lim.append(ch_el)
                cur_nodes = [ll]
            if _is_nonempty_line(up_items):
                lu = etree.Element(_m("limUpp"))
                lu.append(_wrap_e(cur_nodes))
                lim = etree.SubElement(lu, _m("lim"))
                for ch_el in _emit_line(up_items):
                    lim.append(ch_el)
                cur_nodes = [lu]
            return cur_nodes

        # Horizontal brace / bracket 24, 25
        if sel in (24, 25):
            main_nodes = _emit_line(lines[0] if len(lines) > 0 else [])
            lbl_items = lines[1] if len(lines) > 1 else None
            is_top = bool(var & 0x01)
            gc_chr = ("⏞" if is_top else "⏟") if sel == 24 else ("⎴" if is_top else "⎵")
            gc = etree.Element(_m("groupChr"))
            gpr = etree.SubElement(gc, _m("groupChrPr"))
            _m_prop(gpr, "chr", gc_chr)
            _m_prop(gpr, "pos", "top" if is_top else "bot")
            gc.append(_wrap_e(main_nodes))
            if _is_nonempty_line(lbl_items):
                wrap = etree.Element(_m("limUpp" if is_top else "limLow"))
                wrap.append(_wrap_e([gc]))
                lim = etree.SubElement(wrap, _m("lim"))
                for ch_el in _emit_line(lbl_items):
                    lim.append(ch_el)
                return [wrap]
            return [gc]

        # Dirac bra-ket 30
        if sel == 30:
            left_n = _emit_line(lines[0] if len(lines) > 0 else [])
            right_n = _emit_line(lines[1] if len(lines) > 1 else [])
            d = etree.Element(_m("d"))
            dpr = etree.SubElement(d, _m("dPr"))
            _m_prop(dpr, "begChr", "⟨")
            _m_prop(dpr, "sepChr", "|")
            _m_prop(dpr, "endChr", "⟩")
            d.append(_wrap_e(left_n))
            d.append(_wrap_e(right_n))
            return [d]

        # Over-marks: vec (31), tilde (32), hat (33), arc (34)
        if sel == 31:
            acc_c = "\u20D6" if (var & 0x01) and not (var & 0x02) else ("\u20E1" if (var & 0x03) == 0x03 else "\u20D7")
            return [_wrap_acc(_emit_line(lines[0] if lines else []), acc_c)]
        if sel == 32:
            return [_wrap_acc(_emit_line(lines[0] if lines else []), "\u0303")]
        if sel == 33:
            return [_wrap_acc(_emit_line(lines[0] if lines else []), "\u0302")]
        if sel == 34:
            return [_wrap_arc(_emit_line(lines[0] if lines else []))]

        # Box 36 / Strike 35
        if sel in (35, 36):
            bb = etree.Element(_m("borderBox"))
            bb.append(_wrap_e(_emit_line(lines[0] if lines else [])))
            return [bb]

        # Fallback: xuat noi dung cac slot
        res: list[etree._Element] = []
        for ln in lines:
            res.extend(_emit_line(ln))
        return res

    return []


def _apply_omml_font_size(omath: etree._Element, font_pt: float | None) -> None:
    if not font_pt or font_pt <= 0:
        return
    hp = str(int(round(float(font_pt) * 2)))
    for r in omath.iter(_m("r")):
        wrpr = r.find(_w("rPr"))
        if wrpr is None:
            wrpr = etree.Element(_w("rPr"))
            mrpr = r.find(_m("rPr"))
            r.insert(1 if mrpr is not None else 0, wrpr)
        sz = wrpr.find(_w("sz"))
        if sz is None:
            sz = etree.SubElement(wrpr, _w("sz"))
        sz.set(_w("val"), hp)
        szcs = wrpr.find(_w("szCs"))
        if szcs is None:
            szcs = etree.SubElement(wrpr, _w("szCs"))
        szcs.set(_w("val"), hp)


def _extract_sz_pt(rpr: etree._Element | None) -> float | None:
    if rpr is None:
        return None
    sz = rpr.find(_w("sz"))
    if sz is None:
        return None
    val = sz.get(_w("val"))
    if not val:
        return None
    try:
        pt = int(val) / 2.0
        return pt if 6.0 <= pt <= 48.0 else None
    except ValueError:
        return None


def _detect_doc_default_pt(entries: dict[str, bytes], parser: etree.XMLParser) -> float:
    raw = entries.get("word/styles.xml")
    if raw:
        try:
            sroot = etree.fromstring(raw, parser=parser)
            for path in (
                f".//{{{W_NS}}}docDefaults/{{{W_NS}}}rPrDefault/{{{W_NS}}}rPr",
                f".//{{{W_NS}}}style[@{{{W_NS}}}styleId='Normal']/{{{W_NS}}}rPr",
            ):
                pt = _extract_sz_pt(sroot.find(path))
                if pt:
                    return pt
        except etree.XMLSyntaxError:
            pass
    return 12.0


def _detect_obj_para_pt(obj_el: etree._Element, default_pt: float) -> float:
    cur = obj_el.getparent()
    while cur is not None and cur.tag != _w("p"):
        if cur.tag == _w("r"):
            pt = _extract_sz_pt(cur.find(_w("rPr")))
            if pt:
                return pt
        cur = cur.getparent()
    if cur is not None:
        ppr = cur.find(_w("pPr"))
        if ppr is not None:
            pt = _extract_sz_pt(ppr.find(_w("rPr")))
            if pt:
                return pt
        for r in cur.findall(_w("r")):
            pt = _extract_sz_pt(r.find(_w("rPr")))
            if pt:
                return pt
    return default_pt


def mtef_to_omml(mtef_bytes: bytes, font_pt: float | None = None) -> etree._Element:
    """Chuyen byte MTEF thanh phan tu <m:oMath> chuan Word."""
    parser = MtefParser(mtef_bytes)
    top_nodes = parser.parse()
    omath = etree.Element(_m("oMath"), nsmap={"m": M_NS, "w": W_NS})
    for node in top_nodes:
        for el in _emit_single(node):
            omath.append(el)
    if len(omath) == 0:
        raise ValueError("Cong thuc rong sau khi giai ma MTEF")
    _apply_omml_font_size(omath, font_pt)
    return omath


# ══════════════════════════════════════════════════════════════════════════════
# 4. CHUYEN DOI TOAN BO FILE .DOCX TU MATHTYPE -> WORD EQUATION (OMML)
# ══════════════════════════════════════════════════════════════════════════════

def _resolve_rel_target(xml_name: str, target: str) -> str:
    t = target.replace("\\", "/")
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(xml_name), t))


def _rels_path_for(xml_name: str) -> str:
    return posixpath.join(posixpath.dirname(xml_name), "_rels", posixpath.basename(xml_name) + ".rels")


def _is_mathtype_ole(ole_el: etree._Element | None) -> bool:
    if ole_el is None:
        return False
    pid = (ole_el.get("ProgID") or "").lower()
    return pid.startswith("equation.") or "mathtype" in pid


def _find_enclosing(elem: etree._Element, tag: str) -> etree._Element | None:
    cur = elem.getparent()
    while cur is not None:
        if cur.tag == tag:
            return cur
        if cur.tag == _w("p"):
            return None
        cur = cur.getparent()
    return None


def _replace_with_omath(obj_el: etree._Element, omath: etree._Element) -> None:
    """Thay the <w:object> (hoac <w:r> / <mc:AlternateContent> boc no) bang <m:oMath>."""
    # Neu nam trong <mc:AlternateContent>, thay ca khoi AlternateContent
    alt = _find_enclosing(obj_el, f"{{{MC_NS}}}AlternateContent")
    target = alt if alt is not None else obj_el

    run = target.getparent()
    if run is not None and run.tag == _w("r"):
        other_content = [
            c for c in run
            if c is not target and c.tag != _w("rPr")
        ]
        if not other_content:
            # <w:r> chi chua moi cong thuc -> thay ca <w:r> bang <m:oMath> (tranh du w:position)
            parent = run.getparent()
            idx = parent.index(run)
            parent.remove(run)
            parent.insert(idx, omath)
            return

        # <w:r> co them chu/tab khac -> tach run truoc va sau cong thuc
        parent = run.getparent()
        r_idx = parent.index(run)
        t_idx = run.index(target)
        rpr = run.find(_w("rPr"))

        before_kids = [c for c in run[:t_idx] if c.tag != _w("rPr")]
        after_kids = [c for c in run[t_idx + 1 :] if c.tag != _w("rPr")]
        parent.remove(run)

        ins = r_idx
        if before_kids:
            r1 = etree.Element(_w("r"))
            if rpr is not None:
                r1.append(etree.fromstring(etree.tostring(rpr)))
            for k in before_kids:
                r1.append(k)
            parent.insert(ins, r1)
            ins += 1
        parent.insert(ins, omath)
        ins += 1
        if after_kids:
            r2 = etree.Element(_w("r"))
            if rpr is not None:
                r2.append(etree.fromstring(etree.tostring(rpr)))
            for k in after_kids:
                r2.append(k)
            parent.insert(ins, r2)
        return

    # Truong hop khong nam truc tiep trong <w:r>
    parent = target.getparent()
    if parent is not None:
        idx = parent.index(target)
        parent.remove(target)
        parent.insert(idx, omath)


def convert_mathtype_docx(input_path: Path, output_path: Path, font_pt: float | None = None) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    default_pt = _detect_doc_default_pt(entries, parser)
    stats = {"mt_before": 0, "omml_added": 0, "errors": 0, "messages": []}
    referenced_paths: set[str] = set()
    candidate_removed_paths: set[str] = set()

    for xml_name in list(entries):
        if not TARGET_XML_RE.match(xml_name):
            continue
        try:
            root = etree.fromstring(entries[xml_name], parser=parser)
        except etree.XMLSyntaxError:
            continue

        rels_name = _rels_path_for(xml_name)
        if rels_name not in entries:
            continue
        try:
            rels = etree.fromstring(entries[rels_name], parser=parser)
        except etree.XMLSyntaxError:
            continue

        rel_map: dict[str, str] = {}
        rel_el_map: dict[str, etree._Element] = {}
        for rel in rels:
            if rel.tag.endswith("Relationship"):
                rid = rel.get("Id")
                tgt = rel.get("Target")
                if rid and tgt:
                    rel_map[rid] = _resolve_rel_target(xml_name, tgt)
                    rel_el_map[rid] = rel

        # Lay danh sach tat ca <w:object> la MathType / Equation.3 (bo qua ban sao trong mc:Fallback neu Choice da co)
        mt_objs = []
        for obj in list(root.iter(_w("object"))):
            ole_el = obj.find(f".//{{{O_NS}}}OLEObject")
            if not _is_mathtype_ole(ole_el):
                continue
            mt_objs.append((obj, ole_el))

        if not mt_objs:
            continue

        changed = False
        used_rids_removed: set[str] = set()

        for obj, ole_el in mt_objs:
            # Bo qua neu obj da bi go khoi cay (do cung nam trong mot mc:AlternateContent da xu ly)
            if obj.getparent() is None:
                continue
            stats["mt_before"] += 1
            orid = ole_el.get(f"{{{R_NS}}}id")
            ole_path = rel_map.get(orid, "") if orid else ""

            img_el = obj.find(f".//{{{V_NS}}}imagedata")
            irid = img_el.get(f"{{{R_NS}}}id") if img_el is not None else None
            img_path = rel_map.get(irid, "") if irid else ""

            try:
                mtef = b""
                if ole_path and ole_path in entries:
                    mtef = extract_mtef_from_ole(entries[ole_path])
                if not mtef and img_path and img_path in entries and img_path.lower().endswith(".wmf"):
                    mtef = extract_mtef_from_wmf(entries[img_path])
                if not mtef:
                    raise ValueError("Khong doc duoc du lieu cong thuc MathType (MTEF)")

                eq_pt = float(font_pt) if font_pt else _detect_obj_para_pt(obj, default_pt)
                omath = mtef_to_omml(mtef, font_pt=eq_pt)
                _replace_with_omath(obj, omath)
                stats["omml_added"] += 1
                changed = True
                if orid:
                    used_rids_removed.add(orid)
                    if ole_path:
                        candidate_removed_paths.add(ole_path)
                if irid:
                    used_rids_removed.add(irid)
                    if img_path:
                        candidate_removed_paths.add(img_path)
            except Exception as exc:
                stats["errors"] += 1
                if len(stats["messages"]) < 10:
                    stats["messages"].append(f"cong thuc {stats['mt_before']}: {exc}")

        if changed:
            # Boc <m:oMathPara> cho cac doan chi chua 1 cong thuc rieng biet (can giua) de Word hien thi dep
            for p in root.iter(_w("p")):
                omaths = [c for c in p if c.tag == _m("oMath")]
                if len(omaths) != 1:
                    continue
                if any(c.tag == _m("oMathPara") for c in p):
                    continue
                other_non_pr = [c for c in p if c.tag not in (_w("pPr"), _m("oMath"), _w("bookmarkStart"), _w("bookmarkEnd"))]
                has_text = any("".join(t.text or "" for t in c.iter(_w("t"))).strip() for c in other_non_pr)
                has_other_objs = any(
                    c.find(f".//{{{W_NS}}}object") is not None or c.find(f".//{{{W_NS}}}drawing") is not None
                    for c in other_non_pr
                )
                if has_text or has_other_objs:
                    continue
                ppr = p.find(_w("pPr"))
                jc_el = ppr.find(_w("jc")) if ppr is not None else None
                jc_val = jc_el.get(_w("val")) if jc_el is not None else None
                if jc_val == "center":
                    om = omaths[0]
                    idx = p.index(om)
                    p.remove(om)
                    omp = etree.Element(_m("oMathPara"), nsmap={"m": M_NS, "w": W_NS})
                    omp.append(om)
                    p.insert(idx, omp)

            # Kiem tra xem rId nao con duoc tham chieu trong XML khong truoc khi xoa relationship
            xml_bytes = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            still_used_rids = set(re.findall(r'r:id="([^"]+)"', xml_bytes.decode("utf-8", "replace")))
            for rid in used_rids_removed:
                if rid not in still_used_rids and rid in rel_el_map:
                    rels.remove(rel_el_map[rid])
            entries[xml_name] = xml_bytes
            entries[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Thu thap tat ca file con duoc bat ky .rels nao tham chieu de xoa sach file thua an toan
    for name, data in list(entries.items()):
        if name.endswith(".rels"):
            try:
                rroot = etree.fromstring(data, parser=parser)
                base_xml = name.replace("/_rels/", "/").removesuffix(".rels")
                for rel in rroot:
                    tgt = rel.get("Target")
                    if tgt and rel.get("TargetMode", "").lower() != "external":
                        referenced_paths.add(_resolve_rel_target(base_xml, tgt))
            except etree.XMLSyntaxError:
                pass

    for path in candidate_removed_paths:
        if path not in referenced_paths and path in entries:
            del entries[path]

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    return stats
