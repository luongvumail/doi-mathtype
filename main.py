import importlib.metadata
import io
import math
import posixpath
import re
import shutil
import struct
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

import matplotlib

matplotlib.use("Agg")
matplotlib.rcParams["mathtext.fontset"] = "stix"
matplotlib.rcParams["figure.max_open_warning"] = 0

import numpy as np
from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from lxml import etree
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PIL import Image

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
MAX_UPLOAD_BYTES = 15 * 1024 * 1024
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)

# ── Mau byte MTEF v5 da doi chieu truc tiep voi MathType chuan ─────────────────
OLD_FONTS = (
    b"\x11\x05Arial\x00"
    b"\x11\x05Times New Roman\x00"
    b"\x11\x03Symbol\x00"
    b"\x11\x04MT Extra\x00"
)
NEW_FONTS = (
    b"\x11\x05Times New Roman\x00"
    b"\x11\x03Symbol\x00"
    b"\x11\x05Courier New\x00"
    b"\x11\x04MT Extra\x00"
)
OLD_SIZES = bytes.fromhex("12 00 08 21 0f 28 f2 7f 41 50 f4 10 0f 47 5f 41 50 f2 1f")
OLD_STYLES = bytes.fromhex(
    "0c 01 00 01 00 02 02 03 02 03 00 03 00 01 01 01 00 02 00 02 00 04 00 00"
)
NEW_STYLES = bytes.fromhex(
    "0c 01 00 01 00 01 02 02 02 02 00 02 00 01 01 01 00 03 00 01 00 04 00 00"
)
FORCED_10PT_REC = b"\x09\x65\x40\x01"


def _build_mt_sizes(full_pt: int) -> bytes:
    """Tao bang kich thuoc MTEF v5 theo chuan MathType (Script 58%, Sub 42%, Symbol 150%)."""
    def enc_num(unit_nibble: int, val_str: str) -> list[int]:
        out = [unit_nibble]
        for ch in val_str:
            out.append(0x0A if ch == "." else int(ch))
        out.append(0x0F)
        return out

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
    packed = bytes((nibbles[i] << 4) | nibbles[i + 1] for i in range(0, len(nibbles), 2))
    return b"\x12\x00\x08" + packed


def _strip_forced_10pt(body: bytes) -> tuple[bytes, int]:
    """Go an toan cac ban ghi ep co chu 10pt (09 65 40 01) ma khong cham vao ky tu CHAR."""
    out = bytearray()
    i = 0
    n = len(body)
    removed = 0
    while i < n:
        tag = body[i]
        if tag == 0x00:  # END
            out.append(tag)
            i += 1
        elif tag == 0x01 and i + 1 < n and body[i + 1] in (0x00, 0x01):  # LINE
            out.extend(body[i : i + 2])
            i += 2
        elif tag == 0x02 and i + 4 < n and body[i + 1] == 0x00:  # CHAR
            out.extend(body[i : i + 5])
            i += 5
        elif tag == 0x03 and i + 4 < n and body[i + 1] == 0x00:  # TMPL
            out.extend(body[i : i + 5])
            i += 5
        elif tag == 0x09 and i + 3 < n and body[i + 1] == 0x65:  # explicit SIZE
            rec = body[i : i + 4]
            if rec == FORCED_10PT_REC:
                removed += 1
            else:
                out.extend(rec)
            i += 4
        elif tag in (0x0A, 0x0B, 0x0C):  # FULL / SUB / SUB2
            out.append(tag)
            i += 1
        else:
            # Gap byte khong nam trong bang an toan -> giu nguyen phan con lai
            out.extend(body[i:])
            break
    return bytes(out), removed


def _patch_mtef_stream(stream: bytes, full_pt: int) -> tuple[bytes, bool]:
    """Chuyen font Arial->Times New Roman, co chu 10pt->full_pt, va xoa lenh ep 10pt."""
    if len(stream) < 28:
        return stream, False
    cb_hdr = struct.unpack_from("<I", stream, 0)[0]
    cb_obj = struct.unpack_from("<I", stream, 8)[0]
    if cb_hdr != 28 or cb_obj <= 0 or 28 + cb_obj > len(stream):
        return stream, False

    mtef = stream[28 : 28 + cb_obj]
    if OLD_FONTS not in mtef:
        return stream, False

    changed = False
    new_mtef = mtef.replace(OLD_FONTS, NEW_FONTS, 1)
    if new_mtef != mtef:
        changed = True

    if OLD_SIZES in new_mtef:
        new_mtef = new_mtef.replace(OLD_SIZES, _build_mt_sizes(full_pt), 1)
        changed = True

    style_marker = OLD_STYLES
    if OLD_STYLES in new_mtef:
        new_mtef = new_mtef.replace(OLD_STYLES, NEW_STYLES, 1)
        style_marker = NEW_STYLES
        changed = True

    s_idx = new_mtef.find(style_marker)
    if s_idx != -1:
        body_start = s_idx + len(style_marker)
        new_body, removed = _strip_forced_10pt(new_mtef[body_start:])
        if removed > 0:
            new_mtef = new_mtef[:body_start] + new_body
            changed = True

    if not changed:
        return stream, False

    hdr = bytearray(stream[:28])
    struct.pack_into("<I", hdr, 8, len(new_mtef))
    return bytes(hdr) + new_mtef, True


def patch_ole_equation_native(ole_bytes: bytes, full_pt: int) -> tuple[bytes, bool]:
    """Doc va ghi lai stream 'Equation Native' trong file OLE2 .bin."""
    if len(ole_bytes) < 512 or ole_bytes[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return ole_bytes, False
    try:
        u_sec_shift = struct.unpack_from("<H", ole_bytes, 30)[0]
        sec_size = 1 << u_sec_shift
        first_dir = struct.unpack_from("<I", ole_bytes, 48)[0]
        mini_cutoff = struct.unpack_from("<I", ole_bytes, 56)[0]
        difat_ids = [s for s in struct.unpack_from("<109I", ole_bytes, 76) if s < 0xFFFFFFFC]

        def read_sec(sid: int) -> bytes:
            off = (sid + 1) * sec_size
            return ole_bytes[off : off + sec_size]

        fat: list[int] = []
        for s in difat_ids:
            sec = read_sec(s)
            if len(sec) >= 4:
                fat.extend(struct.unpack_from(f"<{len(sec) // 4}I", sec, 0))

        def get_chain(start: int, max_secs: int = 2048) -> list[int]:
            chain = []
            sid = start
            seen = set()
            while sid < 0xFFFFFFFC and sid not in seen and len(chain) < max_secs:
                seen.add(sid)
                chain.append(sid)
                if sid >= len(fat):
                    break
                sid = fat[sid]
            return chain

        dir_chain = get_chain(first_dir)
        dir_raw = b"".join(read_sec(s) for s in dir_chain)
        for i in range(0, len(dir_raw) - 127, 128):
            rec = dir_raw[i : i + 128]
            name_len = struct.unpack_from("<H", rec, 64)[0]
            etype = rec[66]
            if etype != 2 or name_len < 2 or name_len > 64:
                continue
            name = rec[: name_len - 2].decode("utf-16le", "replace")
            if name.lower() != "equation native":
                continue
            start_s = struct.unpack_from("<I", rec, 116)[0]
            s_size = (
                struct.unpack_from("<Q", rec, 120)[0]
                if sec_size == 4096
                else struct.unpack_from("<I", rec, 120)[0]
            )
            if s_size < mini_cutoff:
                return ole_bytes, False

            data_chain = get_chain(start_s)
            old_stream = b"".join(read_sec(s) for s in data_chain)[:s_size]
            new_stream, changed = _patch_mtef_stream(old_stream, full_pt)
            if not changed:
                return ole_bytes, False

            if len(new_stream) <= s_size:
                padded = new_stream + bytes(s_size - len(new_stream))
                buf = bytearray(ole_bytes)
                for idx, sid in enumerate(data_chain):
                    off = (sid + 1) * sec_size
                    chunk = padded[idx * sec_size : (idx + 1) * sec_size]
                    if not chunk:
                        break
                    buf[off : off + len(chunk)] = chunk
                return bytes(buf), True

            from omml_converter.ole import make_ole

            return make_ole(new_stream), True
    except Exception:
        return ole_bytes, False
    return ole_bytes, False


# ── Chuyen OMML -> chuoi mathtext va ve anh xem truoc PNG sac net ─────────────
_UNICODE_TO_TEX = {
    "−": "-",
    "–": "-",
    "—": "-",
    "×": r"\times ",
    "÷": r"\div ",
    "⋅": r"\cdot ",
    "·": r"\cdot ",
    "±": r"\pm ",
    "∓": r"\mp ",
    "≤": r"\leq ",
    "≥": r"\geq ",
    "≠": r"\neq ",
    "≈": r"\approx ",
    "≡": r"\equiv ",
    "∞": r"\infty ",
    "→": r"\rightarrow ",
    "←": r"\leftarrow ",
    "↔": r"\leftrightarrow ",
    "⇒": r"\Rightarrow ",
    "⇐": r"\Leftarrow ",
    "⇔": r"\Leftrightarrow ",
    "∈": r"\in ",
    "∉": r"\notin ",
    "⊂": r"\subset ",
    "⊆": r"\subseteq ",
    "⊃": r"\supset ",
    "⊇": r"\supseteq ",
    "∪": r"\cup ",
    "∩": r"\cap ",
    "∅": r"\emptyset ",
    "∀": r"\forall ",
    "∃": r"\exists ",
    "∂": r"\partial ",
    "∇": r"\nabla ",
    "∫": r"\int ",
    "∑": r"\sum ",
    "∏": r"\prod ",
    "∠": r"\angle ",
    "⊥": r"\perp ",
    "∥": r"\parallel ",
    "△": r"\triangle ",
    "°": r"^\circ ",
    "…": r"\dots ",
    "⋯": r"\cdots ",
    "′": "'",
    "″": "''",
    "α": r"\alpha ",
    "β": r"\beta ",
    "γ": r"\gamma ",
    "δ": r"\delta ",
    "ε": r"\epsilon ",
    "ϵ": r"\epsilon ",
    "ζ": r"\zeta ",
    "η": r"\eta ",
    "θ": r"\theta ",
    "ι": r"\iota ",
    "κ": r"\kappa ",
    "λ": r"\lambda ",
    "μ": r"\mu ",
    "ν": r"\nu ",
    "ξ": r"\xi ",
    "π": r"\pi ",
    "ρ": r"\rho ",
    "σ": r"\sigma ",
    "τ": r"\tau ",
    "υ": r"\upsilon ",
    "φ": r"\varphi ",
    "ϕ": r"\phi ",
    "χ": r"\chi ",
    "ψ": r"\psi ",
    "ω": r"\omega ",
    "Α": "A",
    "Β": "B",
    "Γ": r"\Gamma ",
    "Δ": r"\Delta ",
    "∆": r"\Delta ",
    "Ε": "E",
    "Ζ": "Z",
    "Η": "H",
    "Θ": r"\Theta ",
    "Ι": "I",
    "Κ": "K",
    "Λ": r"\Lambda ",
    "Μ": "M",
    "Ν": "N",
    "Ξ": r"\Xi ",
    "Ο": "O",
    "Π": r"\Pi ",
    "Ρ": "P",
    "Σ": r"\Sigma ",
    "Τ": "T",
    "Υ": r"\Upsilon ",
    "Φ": r"\Phi ",
    "Χ": "X",
    "Ψ": r"\Psi ",
    "Ω": r"\Omega ",
}

_KNOWN_FUNCS = {"sin", "cos", "tan", "cot", "arcsin", "arccos", "arctan", "log", "ln", "lim", "max", "min", "exp", "det"}


def _esc_tex_text(s: str) -> str:
    out = []
    for ch in s:
        if ch in _UNICODE_TO_TEX:
            out.append(_UNICODE_TO_TEX[ch])
        elif ch in ("{", "}", "%", "#", "&", "$", "_"):
            out.append("\\" + ch)
        elif ch == "\\":
            out.append(r"\backslash ")
        elif ch == " ":
            out.append(r"\ ")
        else:
            out.append(ch)
    return "".join(out)


def _omml_delim_chr(ch: str, is_left: bool) -> str:
    if not ch:
        return "."
    if ch == "{":
        return r"\{"
    if ch == "}":
        return r"\}"
    if ch in ("[", "]", "(", ")", "|"):
        return ch
    if ch == "‖":
        return r"\|"
    if ch == "⟨":
        return r"\langle "
    if ch == "⟩":
        return r"\rangle "
    return ch if ord(ch) < 128 else ("(" if is_left else ")")


def _omml_to_mathtext(node) -> str:
    local = etree.QName(node).localname
    if local in ("oMath", "oMathPara", "e", "num", "den", "sub", "sup", "deg", "fName", "lim"):
        return "".join(_omml_to_mathtext(c) for c in node)
    if local in ("rPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "naryPr", "dPr", "accPr", "barPr", "funcPr", "mPr", "eqArrPr", "ctrlPr", "argPr"):
        return ""
    if local == "r":
        txt_parts = []
        for c in node:
            cl = etree.QName(c).localname
            if cl == "t" and c.text:
                txt_parts.append(c.text)
            elif cl == "rPr":
                continue
        raw = "".join(txt_parts)
        if not raw:
            return ""
        stripped = raw.strip()
        if stripped in _KNOWN_FUNCS:
            lead = r"\ " if raw.startswith(" ") else ""
            trail = r"\ " if raw.endswith(" ") else ""
            return f"{lead}\\mathrm{{{stripped}}}{trail}"
        return _esc_tex_text(raw)
    if local == "t":
        return _esc_tex_text(node.text or "")
    if local == "f":
        fpr = node.find(f"{{{M_NS}}}fPr")
        ftype = ""
        if fpr is not None:
            t_el = fpr.find(f"{{{M_NS}}}type")
            if t_el is not None:
                ftype = t_el.get(f"{{{M_NS}}}val", "")
        num = node.find(f"{{{M_NS}}}num")
        den = node.find(f"{{{M_NS}}}den")
        ns = _omml_to_mathtext(num) if num is not None else ""
        ds = _omml_to_mathtext(den) if den is not None else ""
        if ftype == "lin":
            return f"({ns})/({ds})"
        return f"\\frac{{{ns}}}{{{ds}}}"
    if local == "rad":
        deg = node.find(f"{{{M_NS}}}deg")
        e = node.find(f"{{{M_NS}}}e")
        ds = _omml_to_mathtext(deg).strip() if deg is not None else ""
        es = _omml_to_mathtext(e) if e is not None else ""
        if ds:
            return f"\\sqrt[{ds}]{{{es}}}"
        return f"\\sqrt{{{es}}}"
    if local == "sSup":
        e = node.find(f"{{{M_NS}}}e")
        sup = node.find(f"{{{M_NS}}}sup")
        es = _omml_to_mathtext(e) if e is not None else ""
        ss = _omml_to_mathtext(sup) if sup is not None else ""
        return f"{{{es}}}^{{{ss}}}"
    if local == "sSub":
        e = node.find(f"{{{M_NS}}}e")
        sub = node.find(f"{{{M_NS}}}sub")
        es = _omml_to_mathtext(e) if e is not None else ""
        ss = _omml_to_mathtext(sub) if sub is not None else ""
        return f"{{{es}}}_{{{ss}}}"
    if local == "sSubSup":
        e = node.find(f"{{{M_NS}}}e")
        sub = node.find(f"{{{M_NS}}}sub")
        sup = node.find(f"{{{M_NS}}}sup")
        es = _omml_to_mathtext(e) if e is not None else ""
        sb = _omml_to_mathtext(sub) if sub is not None else ""
        sp = _omml_to_mathtext(sup) if sup is not None else ""
        return f"{{{es}}}_{{{sb}}}^{{{sp}}}"
    if local == "nary":
        npr = node.find(f"{{{M_NS}}}naryPr")
        op = r"\int "
        if npr is not None:
            ch_el = npr.find(f"{{{M_NS}}}chr")
            if ch_el is not None:
                v = ch_el.get(f"{{{M_NS}}}val", "")
                if v in _UNICODE_TO_TEX:
                    op = _UNICODE_TO_TEX[v]
                elif v:
                    op = _esc_tex_text(v)
        sub = node.find(f"{{{M_NS}}}sub")
        sup = node.find(f"{{{M_NS}}}sup")
        e = node.find(f"{{{M_NS}}}e")
        sb = _omml_to_mathtext(sub).strip() if sub is not None else ""
        sp = _omml_to_mathtext(sup).strip() if sup is not None else ""
        es = _omml_to_mathtext(e) if e is not None else ""
        res = op
        if sb:
            res += f"_{{{sb}}}"
        if sp:
            res += f"^{{{sp}}}"
        return f"{res}{{{es}}}"
    if local == "d":
        dpr = node.find(f"{{{M_NS}}}dPr")
        beg, end, sep = "(", ")", "|"
        if dpr is not None:
            b_el = dpr.find(f"{{{M_NS}}}begChr")
            e_el = dpr.find(f"{{{M_NS}}}endChr")
            s_el = dpr.find(f"{{{M_NS}}}sepChr")
            if b_el is not None:
                beg = b_el.get(f"{{{M_NS}}}val", beg)
            if e_el is not None:
                end = e_el.get(f"{{{M_NS}}}val", end)
            if s_el is not None:
                sep = s_el.get(f"{{{M_NS}}}val", sep)
        elems = [_omml_to_mathtext(c) for c in node.findall(f"{{{M_NS}}}e")]
        body = f" {_esc_tex_text(sep)} ".join(elems)
        return f"\\left{_omml_delim_chr(beg, True)}{body}\\right{_omml_delim_chr(end, False)}"
    if local == "func":
        fn = node.find(f"{{{M_NS}}}fName")
        e = node.find(f"{{{M_NS}}}e")
        fns = _omml_to_mathtext(fn) if fn is not None else ""
        es = _omml_to_mathtext(e) if e is not None else ""
        return f"{fns}\\,{es}"
    if local == "limLow":
        e = node.find(f"{{{M_NS}}}e")
        lim = node.find(f"{{{M_NS}}}lim")
        es = _omml_to_mathtext(e) if e is not None else ""
        ls = _omml_to_mathtext(lim) if lim is not None else ""
        return f"{{{es}}}_{{{ls}}}"
    if local == "limUpp":
        e = node.find(f"{{{M_NS}}}e")
        lim = node.find(f"{{{M_NS}}}lim")
        es = _omml_to_mathtext(e) if e is not None else ""
        ls = _omml_to_mathtext(lim) if lim is not None else ""
        return f"{{{es}}}^{{{ls}}}"
    if local == "acc":
        apr = node.find(f"{{{M_NS}}}accPr")
        chr_val = "\u0302"
        if apr is not None:
            c_el = apr.find(f"{{{M_NS}}}chr")
            if c_el is not None:
                chr_val = c_el.get(f"{{{M_NS}}}val", chr_val)
        e = node.find(f"{{{M_NS}}}e")
        es = _omml_to_mathtext(e) if e is not None else ""
        acc_map = {
            "\u20d7": r"\vec",
            "→": r"\vec",
            "\u0304": r"\bar",
            "¯": r"\bar",
            "ˉ": r"\bar",
            "\u0302": r"\hat",
            "^": r"\hat",
            "\u0303": r"\tilde",
            "~": r"\tilde",
            "\u0307": r"\dot",
            "˙": r"\dot",
        }
        cmd = acc_map.get(chr_val, r"\hat")
        return f"{cmd}{{{es}}}"
    if local == "bar":
        bpr = node.find(f"{{{M_NS}}}barPr")
        pos = "top"
        if bpr is not None:
            p_el = bpr.find(f"{{{M_NS}}}pos")
            if p_el is not None:
                pos = p_el.get(f"{{{M_NS}}}val", "top")
        e = node.find(f"{{{M_NS}}}e")
        es = _omml_to_mathtext(e) if e is not None else ""
        return (r"\underline" if pos == "bot" else r"\overline") + f"{{{es}}}"
    if local == "eqArr":
        lines = [_omml_to_mathtext(c) for c in node.findall(f"{{{M_NS}}}e")]
        return " ;\\ ".join(lines)
    if local == "m":
        rows = []
        for mr in node.findall(f"{{{M_NS}}}mr"):
            cells = [_omml_to_mathtext(c) for c in mr.findall(f"{{{M_NS}}}e")]
            rows.append(",\\ ".join(cells))
        return " ;\\ ".join(rows)
    return "".join(_omml_to_mathtext(c) for c in node)


def _omml_plain_text(node) -> str:
    return "".join(t.text for t in node.iter(f"{{{M_NS}}}t") if t.text).strip()


def _omml_has_non_ascii_word(text: str) -> bool:
    for ch in text:
        if ord(ch) > 127 and ch not in _UNICODE_TO_TEX:
            return True
    return False


def _render_text_to_png(
    expr: str, font_pt: int, dpi: int = 300, use_math: bool = True
) -> tuple[bytes, float, float, float] | None:
    est_w = max(3.0, min(18.0, len(expr) * 0.22 + 2.0))
    est_h = 2.6 if use_math else 1.8
    fig = Figure(figsize=(est_w, est_h), dpi=dpi)
    fig.patch.set_alpha(0.0)
    canvas = FigureCanvasAgg(fig)
    try:
        if use_math:
            txt_obj = fig.text(
                0.5, 0.5, expr, fontsize=font_pt, ha="center", va="baseline", color="#000000"
            )
        else:
            try:
                txt_obj = fig.text(
                    0.5,
                    0.5,
                    expr,
                    fontsize=font_pt,
                    fontfamily="DejaVu Serif",
                    ha="center",
                    va="baseline",
                    color="#000000",
                    parse_math=False,
                )
            except TypeError:
                txt_obj = fig.text(
                    0.5,
                    0.5,
                    expr.replace("$", ""),
                    fontsize=font_pt,
                    fontfamily="DejaVu Serif",
                    ha="center",
                    va="baseline",
                    color="#000000",
                )
        canvas.draw()
        renderer = canvas.get_renderer()
        bb = txt_obj.get_window_extent(renderer=renderer)
        arr = np.asarray(canvas.buffer_rgba())
        img_h, img_w = arr.shape[:2]
        pad = 4
        y_top = max(0, img_h - int(math.ceil(bb.y1)) - pad)
        y_bot = min(img_h, img_h - int(math.floor(bb.y0)) + pad)
        x_left = max(0, int(math.floor(bb.x0)) - pad)
        x_right = min(img_w, int(math.ceil(bb.x1)) + pad)
        if x_right <= x_left or y_bot <= y_top:
            return None

        crop = arr[y_top:y_bot, x_left:x_right].copy()
        crop_h, crop_w = crop.shape[:2]
        baseline_y_disp = 0.5 * est_h * dpi
        baseline_row_full = img_h - baseline_y_disp
        descent_px = max(0.0, y_bot - baseline_row_full)

        buf = io.BytesIO()
        Image.fromarray(crop, mode="RGBA").save(buf, format="PNG")
        width_pt = crop_w * 72.0 / dpi
        height_pt = crop_h * 72.0 / dpi
        descent_pt = descent_px * 72.0 / dpi
        return buf.getvalue(), width_pt, height_pt, descent_pt
    finally:
        fig.clear()
        del canvas, fig


def render_omml_png(omml_node, font_pt: int) -> tuple[bytes, float, float, float] | None:
    plain = _omml_plain_text(omml_node)
    mt = _omml_to_mathtext(omml_node).strip()
    if mt and not _omml_has_non_ascii_word(plain):
        for candidate in (f"$\\displaystyle {mt}$", f"${mt}$"):
            try:
                res = _render_text_to_png(candidate, font_pt=font_pt, use_math=True)
                if res is not None:
                    return res
            except Exception:
                continue
    if plain:
        try:
            return _render_text_to_png(plain, font_pt=font_pt, use_math=False)
        except Exception:
            return None
    return None


# ── Cac ham ho tro DOCX ────────────────────────────────────────────────────────
def is_valid_docx(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            return "word/document.xml" in zf.namelist()
    except zipfile.BadZipFile:
        return False


def cleanup_dir(path: Path) -> None:
    shutil.rmtree(path, ignore_errors=True)


def _resolve_rel_target(target: str) -> str:
    t = target.replace("\\", "/")
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    return posixpath.normpath(f"word/{t}")


def _rels_path_for(xml_name: str) -> str:
    return posixpath.join(posixpath.dirname(xml_name), "_rels", posixpath.basename(xml_name) + ".rels")


def _next_rid(rel_root) -> str:
    used = {el.get("Id", "") for el in rel_root if el.tag.endswith("Relationship")}
    max_num = 0
    for rid in used:
        m = re.match(r"^rId(\d+)$", rid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    n = max_num + 1
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def inspect_docx(path: Path) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    omml_count = 0
    eq3_count = 0
    mt_ole_count = 0
    embed_files = 0
    progids = set()

    with zipfile.ZipFile(path, "r") as zf:
        for info in zf.infolist():
            name = info.filename
            if name.lower().startswith("word/embeddings/") and not name.endswith("/"):
                embed_files += 1
            if TARGET_XML_RE.match(name):
                try:
                    root = etree.fromstring(zf.read(name), parser=parser)
                except etree.XMLSyntaxError:
                    continue
                omml_count += sum(1 for _ in root.iter(f"{{{M_NS}}}oMath"))
                for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                    pid = ole.get("ProgID", "")
                    if pid:
                        progids.add(pid)
                    if pid == "Equation.3":
                        eq3_count += 1
                    elif "DSMT" in pid or "MathType" in pid:
                        mt_ole_count += 1

    return {
        "omml": omml_count,
        "eq3": eq3_count,
        "mt_ole": mt_ole_count,
        "embeddings": embed_files,
        "progids": sorted(progids),
    }


def postprocess_docx(
    src_path: Path,
    dst_path: Path,
    unwrap_fallback: bool,
    force_dsmt4: bool,
    font_pt: int,
) -> dict:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    stats = {
        "unwrapped": 0,
        "progid_fixed": 0,
        "images_added": 0,
        "fonts_patched": 0,
    }

    with zipfile.ZipFile(src_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    new_media: dict[str, bytes] = {}
    img_counter = 0
    patched_bins: set[str] = set()

    for xml_name in list(entries.keys()):
        if not TARGET_XML_RE.match(xml_name):
            continue
        try:
            root = etree.fromstring(entries[xml_name], parser=parser)
        except etree.XMLSyntaxError:
            continue

        rels_name = _rels_path_for(xml_name)
        if rels_name in entries:
            rel_root = etree.fromstring(entries[rels_name], parser=parser)
        else:
            rel_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

        rel_map: dict[str, str] = {}
        for rel in rel_root:
            if rel.tag.endswith("Relationship"):
                rid = rel.get("Id")
                tgt = rel.get("Target")
                if rid and tgt:
                    rel_map[rid] = _resolve_rel_target(tgt)

        xml_changed = False
        rels_changed = False

        alt_nodes = list(root.iter(f"{{{MC_NS}}}AlternateContent"))
        for alt in reversed(alt_nodes):
            parent = alt.getparent()
            if parent is None:
                continue
            choice = alt.find(f"{{{MC_NS}}}Choice")
            if choice is None:
                continue
            ole_el = choice.find(f".//{{{O_NS}}}OLEObject")
            w_obj = choice.find(f".//{{{W_NS}}}object")
            if ole_el is None and w_obj is None:
                continue

            # 1) Chinh font/co chu ben trong file OLE2 .bin
            if ole_el is not None:
                orid = ole_el.get(f"{{{R_NS}}}id")
                bin_path = rel_map.get(orid, "") if orid else ""
                if bin_path and bin_path in entries and bin_path not in patched_bins:
                    new_bin, patched = patch_ole_equation_native(entries[bin_path], font_pt)
                    if patched:
                        entries[bin_path] = new_bin
                        patched_bins.add(bin_path)
                        stats["fonts_patched"] += 1

            # 2) Doc cong thuc goc tu Fallback de ve anh xem truoc PNG
            preview_res = None
            if unwrap_fallback:
                fb = alt.find(f"{{{MC_NS}}}Fallback")
                omml_el = fb.find(f".//{{{M_NS}}}oMath") if fb is not None else None
                if omml_el is not None and w_obj is not None:
                    preview_res = render_omml_png(omml_el, font_pt=font_pt)

            # 3) Gan anh PNG xem truoc + kich thuoc + can dong baseline
            if preview_res is not None and w_obj is not None:
                png_bytes, width_pt, height_pt, descent_pt = preview_res
                img_counter += 1
                media_rel_target = f"media/mt_preview_{img_counter}.png"
                media_zip_path = f"word/{media_rel_target}"
                new_media[media_zip_path] = png_bytes

                img_rid = _next_rid(rel_root)
                etree.SubElement(
                    rel_root,
                    f"{{{REL_NS}}}Relationship",
                    Id=img_rid,
                    Type=IMG_REL_TYPE,
                    Target=media_rel_target,
                )
                rel_map[img_rid] = media_zip_path
                rels_changed = True
                stats["images_added"] += 1

                w_obj.set(f"{{{W_NS}}}dxaOrig", str(max(100, round(width_pt * 20))))
                w_obj.set(f"{{{W_NS}}}dyaOrig", str(max(100, round(height_pt * 20))))

                v_shape = w_obj.find(f".//{{{V_NS}}}shape")
                if v_shape is not None:
                    v_shape.set("style", f"width:{width_pt:.2f}pt;height:{height_pt:.2f}pt")
                    imagedata = v_shape.find(f"{{{V_NS}}}imagedata")
                    if imagedata is None:
                        imagedata = etree.SubElement(v_shape, f"{{{V_NS}}}imagedata")
                    imagedata.set(f"{{{R_NS}}}id", img_rid)
                    imagedata.set(f"{{{O_NS}}}title", "")

                # Tim w:r chua w:object de them w:position can baseline
                run_el = w_obj.getparent()
                if run_el is not None and run_el.tag == f"{{{W_NS}}}r":
                    pos_hp = round(descent_pt * 2)
                    if pos_hp > 0:
                        rpr = run_el.find(f"{{{W_NS}}}rPr")
                        if rpr is None:
                            rpr = etree.Element(f"{{{W_NS}}}rPr")
                            run_el.insert(0, rpr)
                        pos_el = rpr.find(f"{{{W_NS}}}position")
                        if pos_el is None:
                            pos_el = etree.SubElement(rpr, f"{{{W_NS}}}position")
                        pos_el.set(f"{{{W_NS}}}val", str(-pos_hp))

            # 4) Go bo lop du phong mc:AlternateContent de Word hien thi MathType ngay
            if unwrap_fallback:
                children = list(choice)
                if not children:
                    continue
                target_parent = parent
                insert_idx = list(parent).index(alt)
                if parent.tag == f"{{{M_NS}}}oMathPara":
                    gp = parent.getparent()
                    if gp is None:
                        continue
                    target_parent = gp
                    insert_idx = list(gp).index(parent)
                    gp.remove(parent)
                else:
                    parent.remove(alt)

                offset = 0
                for child in children:
                    if target_parent.tag == f"{{{W_NS}}}p" and child.tag == f"{{{W_NS}}}object":
                        run = etree.Element(f"{{{W_NS}}}r")
                        if preview_res is not None:
                            pos_hp = round(preview_res[3] * 2)
                            if pos_hp > 0:
                                rpr = etree.SubElement(run, f"{{{W_NS}}}rPr")
                                etree.SubElement(rpr, f"{{{W_NS}}}position").set(
                                    f"{{{W_NS}}}val", str(-pos_hp)
                                )
                        run.append(child)
                        target_parent.insert(insert_idx + offset, run)
                    else:
                        target_parent.insert(insert_idx + offset, child)
                    offset += 1

                stats["unwrapped"] += 1
                xml_changed = True

        # 5) Doi ma dinh danh sang Equation.DSMT4 neu bat tuy chon
        if force_dsmt4:
            for ole in root.iter(f"{{{O_NS}}}OLEObject"):
                pid = ole.get("ProgID", "")
                if pid.startswith("Equation.DSMT") and pid != "Equation.DSMT4":
                    ole.set("ProgID", "Equation.DSMT4")
                    stats["progid_fixed"] += 1
                    xml_changed = True

        if xml_changed:
            entries[xml_name] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
        if rels_changed:
            entries[rels_name] = etree.tostring(
                rel_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    # Dang ky dinh dang anh PNG trong [Content_Types].xml
    if new_media and "[Content_Types].xml" in entries:
        ct_root = etree.fromstring(entries["[Content_Types].xml"], parser=parser)
        has_png = any(
            el.tag.endswith("Default") and (el.get("Extension", "").lower() == "png")
            for el in ct_root
        )
        if not has_png:
            etree.SubElement(
                ct_root, f"{{{CT_NS}}}Default", Extension="png", ContentType="image/png"
            )
            entries["[Content_Types].xml"] = etree.tostring(
                ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

    entries.update(new_media)
    with zipfile.ZipFile(dst_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return stats


# ── Cac ham kiem tra & API chinh ──────────────────────────────────────────────
def _inspect_media_header(name: str, data: bytes) -> dict:
    info = {"file": name, "size_bytes": len(data), "head_hex": data[:32].hex(" ")}
    low = name.lower()
    if low.endswith(".wmf") and len(data) >= 22:
        magic = struct.unpack_from("<I", data, 0)[0]
        if magic == 0x9AC6CDD7:
            left, top, right, bottom = struct.unpack_from("<4h", data, 6)
            inch = struct.unpack_from("<H", data, 14)[0]
            info["type"] = "placeable_wmf"
            info["bbox"] = [left, top, right, bottom]
            info["inch"] = inch
            if inch:
                info["width_pt"] = round((right - left) / inch * 72, 2)
                info["height_pt"] = round((bottom - top) / inch * 72, 2)
        else:
            info["type"] = "raw_wmf_no_placeable_header"
    elif low.endswith(".emf") and len(data) >= 48:
        rec_type = struct.unpack_from("<I", data, 0)[0]
        sig = data[40:44]
        if rec_type == 1 and sig == b" EMF":
            bounds = struct.unpack_from("<4i", data, 8)
            frame = struct.unpack_from("<4i", data, 24)
            info["type"] = "emf"
            info["bounds_px"] = list(bounds)
            info["frame_001mm"] = list(frame)
            info["width_pt"] = round((frame[2] - frame[0]) / 2540 * 72, 2)
            info["height_pt"] = round((frame[3] - frame[1]) / 2540 * 72, 2)
    elif low.endswith(".png") and len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack_from(">II", data, 16)
        info["type"] = "png"
        info["width_px"] = w
        info["height_px"] = h
    return info


def _extract_ole2_equation_native(data: bytes) -> dict:
    info = {
        "size_bytes": len(data),
        "is_ole2": data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1",
        "dir_names": [],
        "eq_native_len": 0,
        "eq_native_hex": "",
    }
    if not info["is_ole2"] or len(data) < 512:
        return info
    try:
        u_sec_shift, u_mini_shift = struct.unpack_from("<HH", data, 30)
        sec_size = 1 << u_sec_shift
        mini_size = 1 << u_mini_shift
        first_dir = struct.unpack_from("<I", data, 48)[0]
        mini_cutoff = struct.unpack_from("<I", data, 56)[0]
        first_minifat = struct.unpack_from("<I", data, 60)[0]
        difat_ids = [s for s in struct.unpack_from("<109I", data, 76) if s < 0xFFFFFFFC]

        def read_sec(sid: int) -> bytes:
            off = (sid + 1) * sec_size
            return data[off : off + sec_size]

        fat = []
        for s in difat_ids:
            sec = read_sec(s)
            if len(sec) >= 4:
                fat.extend(struct.unpack_from(f"<{len(sec) // 4}I", sec, 0))

        def read_chain(start: int, table: list, unit_read, limit: int = 0) -> bytes:
            out = bytearray()
            sid = start
            seen = set()
            max_len = limit if limit > 0 else 2_000_000
            while sid < 0xFFFFFFFC and sid not in seen and len(out) < max_len:
                seen.add(sid)
                out.extend(unit_read(sid))
                if sid >= len(table):
                    break
                sid = table[sid]
            return bytes(out[:limit]) if limit > 0 else bytes(out)

        dir_raw = read_chain(first_dir, fat, read_sec)
        root_entry = None
        entries = []
        for i in range(0, len(dir_raw) - 127, 128):
            rec = dir_raw[i : i + 128]
            name_len = struct.unpack_from("<H", rec, 64)[0]
            etype = rec[66]
            if etype == 0 or name_len < 2 or name_len > 64:
                continue
            name = rec[: name_len - 2].decode("utf-16le", "replace")
            start_s = struct.unpack_from("<I", rec, 116)[0]
            s_size = (
                struct.unpack_from("<Q", rec, 120)[0]
                if sec_size == 4096
                else struct.unpack_from("<I", rec, 120)[0]
            )
            entries.append((name, etype, start_s, s_size))
            info["dir_names"].append(f"{name}({s_size})")
            if etype == 5:
                root_entry = (start_s, s_size)

        minifat = []
        ministream = b""
        if first_minifat < 0xFFFFFFFC and root_entry and root_entry[1] > 0:
            mf_raw = read_chain(first_minifat, fat, read_sec)
            if len(mf_raw) >= 4:
                minifat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw, 0))
            ministream = read_chain(root_entry[0], fat, read_sec, root_entry[1])

        for name, etype, start_s, s_size in entries:
            if etype == 2 and name.lower() == "equation native":
                if s_size == 0:
                    stream = b""
                elif s_size < mini_cutoff and minifat and ministream:
                    stream = read_chain(
                        start_s,
                        minifat,
                        lambda msid: ministream[msid * mini_size : (msid + 1) * mini_size],
                        s_size,
                    )
                else:
                    stream = read_chain(start_s, fat, read_sec, s_size)
                info["eq_native_len"] = len(stream)
                info["eq_native_hex"] = stream[:700].hex(" ")
                break
    except Exception as exc:
        info["ole_error"] = str(exc)
    return info


@app.get("/health")
def health_check():
    return {"status": "ok"}


@app.get("/api/check-tool")
def check_tool():
    exe = shutil.which("omml-converter")
    if not exe:
        return {"found": False, "message": "Không tìm thấy lệnh omml-converter trên máy chủ."}
    try:
        proc = subprocess.run([exe, "--help"], capture_output=True, text=True, timeout=15)
        output = (proc.stdout or "") + ("\n" + proc.stderr if proc.stderr else "")
        return {"found": True, "path": exe, "returncode": proc.returncode, "help": output.strip()[:2500]}
    except Exception as exc:
        return {"found": True, "path": exe, "error": str(exc)}


@app.get("/", response_class=HTMLResponse)
def serve_home():
    return (BASE_DIR / "index.html").read_text(encoding="utf-8")


@app.post("/api/convert")
async def convert_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    unwrap_fallback: str = Form("1"),
    force_dsmt4: str = Form("1"),
    font_pt: str = Form("12"),
):
    orig_name = file.filename or "tailieu.docx"
    if not orig_name.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file Word đuôi .docx.")

    try:
        target_pt = int(font_pt)
        if target_pt < 8 or target_pt > 24:
            target_pt = 12
    except ValueError:
        target_pt = 12

    tmp_dir = Path(tempfile.mkdtemp(prefix="omml_mt_"))
    in_path = tmp_dir / f"{uuid.uuid4().hex}_in.docx"
    raw_out_path = tmp_dir / f"{uuid.uuid4().hex}_raw_out.docx"
    final_path = tmp_dir / f"{uuid.uuid4().hex}_final.docx"

    try:
        size = 0
        with in_path.open("wb") as f:
            while chunk := await file.read(1024 * 1024):
                size += len(chunk)
                if size > MAX_UPLOAD_BYTES:
                    raise HTTPException(status_code=413, detail="File vượt quá giới hạn 15 MB.")
                f.write(chunk)

        if not is_valid_docx(in_path):
            raise HTTPException(status_code=400, detail="File .docx không hợp lệ hoặc bị hỏng.")

        before = inspect_docx(in_path)
        if before["omml"] == 0:
            cleanup_dir(tmp_dir)
            hint = (
                f"File gốc có {before['eq3']} công thức Equation 3.0 cũ (không phải Word Equation). "
                if before["eq3"] > 0
                else ""
            )
            return JSONResponse(
                status_code=422,
                content={
                    "detail": (
                        f"Không tìm thấy công thức Word (OMML) nào trong file gốc để chuyển đổi. {hint}"
                        "Nếu công thức là ảnh chụp, chữ gõ thường hoặc LaTeX thì công cụ này sẽ không chuyển được."
                    ),
                    "before": before,
                },
            )

        proc = subprocess.run(
            ["omml-converter", str(in_path), "--output", str(raw_out_path)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        cli_msg = ((proc.stderr or "") + " " + (proc.stdout or "")).strip()[:400]

        if proc.returncode != 0 or not raw_out_path.exists():
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=500,
                content={
                    "detail": f"Lệnh chuyển đổi báo lỗi: {cli_msg or 'Không rõ nguyên nhân.'}",
                    "before": before,
                },
            )

        after_raw = inspect_docx(raw_out_path)
        new_embeddings = after_raw["embeddings"] - before["embeddings"]
        new_mt_ole = after_raw["mt_ole"] - before["mt_ole"]

        if new_embeddings <= 0 and new_mt_ole <= 0:
            cleanup_dir(tmp_dir)
            return JSONResponse(
                status_code=422,
                content={
                    "detail": (
                        f"Tìm thấy {before['omml']} công thức Word nhưng bộ chuyển đổi KHÔNG tạo ra đối tượng MathType mới nào. "
                        f"Thông báo từ công cụ: {cli_msg or '(trống)'}"
                    ),
                    "before": before,
                    "after": after_raw,
                },
            )

        stats = postprocess_docx(
            raw_out_path,
            final_path,
            unwrap_fallback=(unwrap_fallback == "1"),
            force_dsmt4=(force_dsmt4 == "1"),
            font_pt=target_pt,
        )
        after_final = inspect_docx(final_path)

        download_name = Path(orig_name).stem + "_mathtype.docx"
        encoded_name = quote(download_name)
        background_tasks.add_task(cleanup_dir, tmp_dir)

        return FileResponse(
            path=final_path,
            media_type=DOCX_MIME,
            headers={
                "Content-Disposition": f"attachment; filename=\"converted_mathtype.docx\"; filename*=UTF-8''{encoded_name}",
                "X-Omml-Before": str(before["omml"]),
                "X-Omml-After": str(after_final["omml"]),
                "X-Mt-Added": str(max(new_embeddings, new_mt_ole)),
                "X-Unwrapped": str(stats["unwrapped"]),
                "X-Images-Added": str(stats["images_added"]),
                "X-Fonts-Patched": str(stats["fonts_patched"]),
                "X-Font-Pt": str(target_pt),
                "X-Progid-Fixed": str(stats["progid_fixed"]),
                "X-Progids": quote(",".join(after_final["progids"])),
            },
        )
    except HTTPException:
        cleanup_dir(tmp_dir)
        raise
    except FileNotFoundError:
        cleanup_dir(tmp_dir)
        return JSONResponse(
            status_code=500, content={"detail": "Chưa tìm thấy công cụ omml-converter trên máy chủ."}
        )
    except subprocess.TimeoutExpired:
        cleanup_dir(tmp_dir)
        return JSONResponse(
            status_code=504,
            content={"detail": "File xử lý quá 2 phút. Hãy thử chia nhỏ đề rồi tải lại."},
        )
    except Exception as exc:
        cleanup_dir(tmp_dir)
        return JSONResponse(status_code=500, content={"detail": f"Lỗi hệ thống: {exc}"})


@app.get("/compare", response_class=HTMLResponse)
def compare_page():
    return r"""<!DOCTYPE html>
<html lang="vi">
<head><meta charset="UTF-8" /><title>Soi file MathType</title>
<style>body{font-family:system-ui,sans-serif;max-width:780px;margin:30px auto;padding:16px;background:#f8fafc}
.card{background:#fff;padding:24px;border-radius:14px;box-shadow:0 8px 24px rgba(15,23,42,.08)}
button{padding:10px 14px;border:0;border-radius:8px;background:#2563eb;color:#fff;font-weight:600;cursor:pointer;margin:10px 8px 0 0}
pre{background:#0f172a;color:#e2e8f0;padding:14px;border-radius:10px;overflow:auto;max-height:460px;white-space:pre-wrap;font-size:.78rem;margin-top:14px;display:none}</style>
</head><body><div class="card"><h2>Kiểm tra cấu trúc file .docx</h2>
<input type="file" id="f" accept=".docx" /><br />
<button id="go">Phân tích</button><button id="dl" style="background:#334155;display:none">Tải .txt</button>
<pre id="out"></pre></div><script>
let last='';const out=document.getElementById('out'),dl=document.getElementById('dl');
document.getElementById('go').onclick=async()=>{const f=document.getElementById('f').files[0];if(!f)return;
out.style.display='block';out.textContent='Đang đọc...';dl.style.display='none';
const fd=new FormData();fd.append('file',f);
const r=await fetch('/api/compare',{method:'POST',body:fd});const t=await r.text();
try{last=JSON.stringify(JSON.parse(t),null,2)}catch{last=t}
out.textContent=last;dl.style.display='inline-block'};
dl.onclick=()=>{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([last],{type:'text/plain'}));a.download='soi_file.txt';a.click()};
</script></body></html>"""


@app.post("/api/compare")
async def compare_docx(file: UploadFile = File(...)):
    raw = await file.read()
    if len(raw) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="File lớn hơn 15 MB.")
    result = {"filename": file.filename, "objects": []}
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
        names = set(zf.namelist())
        if "[Content_Types].xml" in names:
            result["content_types"] = zf.read("[Content_Types].xml").decode("utf-8", "replace")[:2000]
        rels_map = {}
        if "word/_rels/document.xml.rels" in names:
            rel_root = etree.fromstring(
                zf.read("word/_rels/document.xml.rels"),
                etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False),
            )
            for rel in rel_root:
                if rel.tag.endswith("Relationship") and rel.get("Id") and rel.get("Target"):
                    rels_map[rel.get("Id")] = _resolve_rel_target(rel.get("Target"))
        if "word/document.xml" in names:
            root = etree.fromstring(
                zf.read("word/document.xml"),
                etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False),
            )
            runs = [r for r in root.iter(f"{{{W_NS}}}r") if r.find(f".//{{{W_NS}}}object") is not None]
            result["object_count"] = len(runs)
            for idx, r in enumerate(runs[:6], start=1):
                entry = {"index": idx, "run_xml": etree.tostring(r, encoding="unicode")[:1500]}
                im = r.find(f".//{{{V_NS}}}imagedata")
                if im is not None:
                    ip = rels_map.get(im.get(f"{{{R_NS}}}id"), "")
                    if ip in names:
                        entry["media"] = _inspect_media_header(ip, zf.read(ip))
                ole = r.find(f".//{{{O_NS}}}OLEObject")
                if ole is not None:
                    op = rels_map.get(ole.get(f"{{{R_NS}}}id"), "")
                    if op in names:
                        entry["ole"] = _extract_ole2_equation_native(zf.read(op))
                result["objects"].append(entry)
    return result

    import compare_tool
    compare_tool.register_compare_routes(app)