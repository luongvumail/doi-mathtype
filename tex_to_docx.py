r"""Chuyen doi truc tiep ma LaTeX (full file .tex hoac van ban/Markdown chua cong thuc $...$) thanh file Word .docx chuan.

Khong can cai them thu vien ngoai (chi dung thu vien chuan Python + lxml + latex_bridge).
Ho tro:
- Full tai lieu LaTeX (\documentclass, \begin{document}, \geometry, \section*, \subsection*,
  \begin{center}, \begin{enumerate}[label=...], \begin{itemize}, \begin{tabular}, \textbf,
  \textit, \underline, \Large/\large/\small, \dotfill, \hrulefill, \newpage, ...).
- Van ban thuong / Markdown AI tra ve (### Tieu de, **dam**, *nghieng*, $...$, $$...$$, \[...\]).
- Moi cong thuc duoc chuyen thanh Word Equation (<m:oMath> / <m:oMathPara>) de sau do co the
  xuat thang Word Equation hoac dua qua mt_engine.py sang MathType.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree

import latex_bridge

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# A4 in twips: 210mm x 297mm
A4_W = 11906
A4_H = 16838
DEFAULT_MARGIN_TWIPS = 1134  # 2.0 cm

_MATH_TOKEN_RE = re.compile(r"\x00MATH(\d+)\x00")
_ENV_MATH_NAMES = {
    "equation", "equation*", "align", "align*", "gather", "gather*",
    "multline", "multline*", "eqnarray", "eqnarray*", "flalign", "flalign*",
}

_UNIT_TO_TWIPS = {
    "cm": 566.929,
    "mm": 56.6929,
    "in": 1440.0,
    "pt": 20.0,
}

_SIZE_DELTAS = {
    "tiny": -4,
    "scriptsize": -3,
    "footnotesize": -2,
    "small": -1,
    "normalsize": 0,
    "large": 1.5,
    "Large": 3,
    "LARGE": 5,
    "huge": 7,
    "Huge": 9,
}

_COLOR_HEX = {
    "black": "000000", "red": "C00000", "blue": "1D4ED8", "green": "15803D",
    "gray": "475569", "grey": "475569", "orange": "C2410C", "purple": "7E22CE",
    "brown": "78350F", "navy": "1E3A8A", "teal": "0F766E",
}


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _m(local: str) -> str:
    return f"{{{M_NS}}}{local}"


# ══════════════════════════════════════════════════════════════════════════════
# 1. TIEN XU LY & BAO VE CONG THUC TOAN
# ══════════════════════════════════════════════════════════════════════════════

def _strip_code_fence(text: str) -> str:
    s = text.strip()
    m = re.match(r"^```[a-zA-Z0-9_-]*\s*\n(.*?)\n```\s*$", s, re.DOTALL)
    if m:
        return m.group(1)
    return text


def _strip_tex_comments(text: str) -> str:
    out_lines = []
    for line in text.splitlines():
        res = []
        i = 0
        n = len(line)
        while i < n:
            if line[i] == "\\" and i + 1 < n:
                res.append(line[i : i + 2])
                i += 2
                continue
            if line[i] == "%":
                break
            res.append(line[i])
            i += 1
        out_lines.append("".join(res))
    return "\n".join(out_lines)


def _parse_geometry(preamble: str) -> dict[str, int]:
    margins = {
        "left": DEFAULT_MARGIN_TWIPS,
        "right": DEFAULT_MARGIN_TWIPS,
        "top": DEFAULT_MARGIN_TWIPS,
        "bottom": DEFAULT_MARGIN_TWIPS,
    }
    m = re.search(r"\\geometry\s*\{([^}]*)\}", preamble, re.DOTALL)
    if not m:
        return margins
    body = m.group(1)
    gm = re.search(r"\bmargin\s*=\s*([0-9.]+)\s*(cm|mm|in|pt)", body, re.IGNORECASE)
    if gm:
        tw = max(567, min(2835, int(round(float(gm.group(1)) * _UNIT_TO_TWIPS[gm.group(2).lower()]))))
        for k in margins:
            margins[k] = tw
    for side in ("left", "right", "top", "bottom"):
        sm = re.search(rf"\b{side}\s*=\s*([0-9.]+)\s*(cm|mm|in|pt)", body, re.IGNORECASE)
        if sm:
            tw = max(567, min(2835, int(round(float(sm.group(1)) * _UNIT_TO_TWIPS[sm.group(2).lower()]))))
            margins[side] = tw
    return margins


def _protect_math(text: str, is_full_tex: bool = False) -> tuple[str, list[tuple[str, bool]]]:
    """Thay moi doan cong thuc toan (ke ca nhieu dong) bang placeholder \\x00MATHi\\x00."""
    math_items: list[tuple[str, bool]] = []
    out: list[str] = []
    n = len(text)
    i = 0

    def add_math(body: str, is_disp: bool) -> str:
        idx = len(math_items)
        cleaned = re.sub(r"\s*\n\s*", " ", body.strip())
        math_items.append((cleaned, is_disp))
        return f"\x00MATH{idx}\x00"

    while i < n:
        if text[i] == "\\" and i + 1 < n and text[i + 1] == "$":
            out.append("\\$")
            i += 2
            continue

        # \begin{equation|align|gather|...}...\end{...}
        if text.startswith("\\begin{", i):
            m_env = re.match(r"\\begin\{([a-zA-Z*]+)\}", text[i:])
            if m_env and m_env.group(1) in _ENV_MATH_NAMES:
                env = m_env.group(1)
                end_tag = f"\\end{{{env}}}"
                end_pos = text.find(end_tag, i + len(m_env.group(0)))
                if end_pos != -1:
                    body = text[i + len(m_env.group(0)) : end_pos].strip()
                    if env.startswith(("align", "gather", "eqnarray", "flalign")):
                        body = rf"\begin{{aligned}}{body}\end{{aligned}}"
                    out.append("\n\n" + add_math(body, True) + "\n\n")
                    i = end_pos + len(end_tag)
                    continue

        # \[ ... \]
        if text.startswith("\\[", i):
            end_pos = text.find("\\]", i + 2)
            if end_pos != -1:
                body = text[i + 2 : end_pos].strip()
                out.append("\n\n" + add_math(body, True) + "\n\n")
                i = end_pos + 2
                continue

        # $$ ... $$
        if text.startswith("$$", i):
            end_pos = text.find("$$", i + 2)
            if end_pos != -1:
                body = text[i + 2 : end_pos].strip()
                out.append("\n\n" + add_math(body, True) + "\n\n")
                i = end_pos + 2
                continue

        # \( ... \)
        if text.startswith("\\(", i):
            end_pos = text.find("\\)", i + 2)
            if end_pos != -1:
                body = text[i + 2 : end_pos].strip()
                out.append(add_math(body, False))
                i = end_pos + 2
                continue

        # $ ... $ (ho tro nhieu dong trong cung 1 doan, khong vuot qua dong trong \n\n hay \item/\end)
        if text[i] == "$":
            j = i + 1
            end_pos = -1
            while j < n:
                if text[j] == "\\" and j + 1 < n:
                    if text.startswith(("\\item", "\\begin{", "\\end{", "\\section", "\\subsection"), j):
                        break
                    j += 2
                    continue
                if text[j] == "\n" and j + 1 < n and text[j + 1] == "\n":
                    break
                if text[j] == "$":
                    end_pos = j
                    break
                j += 1
            if end_pos != -1:
                body = text[i + 1 : end_pos]
                if body.strip() and (is_full_tex or latex_bridge._looks_like_math_inline(body)):
                    out.append(add_math(body, False))
                    i = end_pos + 1
                    continue

        out.append(text[i])
        i += 1

    return "".join(out), math_items


# ══════════════════════════════════════════════════════════════════════════════
# 2. TIEN ICH TAO XML WORD (.DOCX)
# ══════════════════════════════════════════════════════════════════════════════

def _make_text_run(
    text: str,
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color: str | None = None,
) -> etree._Element:
    r = etree.Element(_w("r"))
    rpr = etree.SubElement(r, _w("rPr"))
    rf = etree.SubElement(rpr, _w("rFonts"))
    rf.set(_w("ascii"), "Times New Roman")
    rf.set(_w("hAnsi"), "Times New Roman")
    rf.set(_w("cs"), "Times New Roman")
    if bold:
        etree.SubElement(rpr, _w("b"))
    if italic:
        etree.SubElement(rpr, _w("i"))
    if underline:
        u = etree.SubElement(rpr, _w("u"))
        u.set(_w("val"), "single")
    if color:
        c = etree.SubElement(rpr, _w("color"))
        c.set(_w("val"), color)
    hp = str(int(round(size_pt * 2)))
    sz = etree.SubElement(rpr, _w("sz"))
    sz.set(_w("val"), hp)
    szcs = etree.SubElement(rpr, _w("szCs"))
    szcs.set(_w("val"), hp)
    t = etree.SubElement(r, _w("t"))
    if text and (text[0].isspace() or text[-1].isspace() or "  " in text):
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _make_tab_run(size_pt: float = 12.0) -> etree._Element:
    r = etree.Element(_w("r"))
    rpr = etree.SubElement(r, _w("rPr"))
    hp = str(int(round(size_pt * 2)))
    etree.SubElement(rpr, _w("sz")).set(_w("val"), hp)
    etree.SubElement(r, _w("tab"))
    return r


def _make_break_run(kind: str = "line") -> etree._Element:
    r = etree.Element(_w("r"))
    br = etree.SubElement(r, _w("br"))
    if kind == "page":
        br.set(_w("type"), "page")
    return r


def _make_paragraph(
    align: str | None = None,
    space_before: int = 0,
    space_after: int = 80,
    line_spacing: int = 276,
    left_indent: int = 0,
    hanging: int = 0,
    keep_next: bool = False,
    tab_stop_right: tuple[int, str] | None = None,
    bottom_border: bool = False,
) -> etree._Element:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    if keep_next:
        etree.SubElement(ppr, _w("keepNext"))
    if bottom_border:
        pbdr = etree.SubElement(ppr, _w("pBdr"))
        bot = etree.SubElement(pbdr, _w("bottom"))
        bot.set(_w("val"), "single")
        bot.set(_w("sz"), "6")
        bot.set(_w("space"), "2")
        bot.set(_w("color"), "475569")
    if tab_stop_right:
        pos_twips, leader = tab_stop_right
        tabs = etree.SubElement(ppr, _w("tabs"))
        tab = etree.SubElement(tabs, _w("tab"))
        tab.set(_w("val"), "right")
        tab.set(_w("leader"), leader)
        tab.set(_w("pos"), str(pos_twips))
    sp = etree.SubElement(ppr, _w("spacing"))
    sp.set(_w("before"), str(space_before))
    sp.set(_w("after"), str(space_after))
    sp.set(_w("line"), str(line_spacing))
    sp.set(_w("lineRule"), "auto")
    if left_indent or hanging:
        ind = etree.SubElement(ppr, _w("ind"))
        if left_indent:
            ind.set(_w("left"), str(left_indent))
        if hanging:
            ind.set(_w("hanging"), str(hanging))
    if align and align != "left":
        jc = etree.SubElement(ppr, _w("jc"))
        jc.set(_w("val"), align)
    return p


# ══════════════════════════════════════════════════════════════════════════════
# 3. PHAN TICH NOI DUNG INLINE LATEX / MARKDOWN -> RUNS & <m:oMath>
# ══════════════════════════════════════════════════════════════════════════════

def _read_braced(s: str, pos: int) -> tuple[str, int]:
    """Doc {noi dung} ke tu vi tri pos (bo qua khoang trang truoc '{')."""
    n = len(s)
    k = pos
    while k < n and s[k] in " \t\r\n":
        k += 1
    if k >= n or s[k] != "{":
        return "", pos
    depth = 1
    p = k + 1
    while p < n and depth > 0:
        if s[p] == "\\" and p + 1 < n:
            p += 2
            continue
        if s[p] == "{":
            depth += 1
        elif s[p] == "}":
            depth -= 1
        p += 1
    return s[k + 1 : p - 1], p


def _read_optional(s: str, pos: int) -> tuple[str | None, int]:
    n = len(s)
    k = pos
    while k < n and s[k] in " \t":
        k += 1
    if k >= n or s[k] != "[":
        return None, pos
    depth = 1
    p = k + 1
    while p < n and depth > 0:
        if s[p] == "\\" and p + 1 < n:
            p += 2
            continue
        if s[p] == "[":
            depth += 1
        elif s[p] == "]":
            depth -= 1
        p += 1
    return s[k + 1 : p - 1], p


class _InlineBuilder:
    def __init__(
        self,
        math_items: list[tuple[str, bool]],
        base_pt: float,
        content_width_twips: int,
        stats: dict,
        is_tex: bool,
    ):
        self.math_items = math_items
        self.base_pt = base_pt
        self.content_w = content_width_twips
        self.stats = stats
        self.is_tex = is_tex

    def populate(
        self,
        para: etree._Element,
        text: str,
        bold: bool = False,
        italic: bool = False,
        underline: bool = False,
        size_pt: float | None = None,
        color: str | None = None,
    ) -> None:
        sz = size_pt if size_pt is not None else self.base_pt
        if "\\dotfill" in text or "\\hrulefill" in text:
            leader = "dot" if "\\dotfill" in text else "underscore"
            ppr = para.find(_w("pPr"))
            if ppr is not None and ppr.find(_w("tabs")) is None:
                tabs = etree.SubElement(ppr, _w("tabs"))
                tab = etree.SubElement(tabs, _w("tab"))
                tab.set(_w("val"), "right")
                tab.set(_w("leader"), leader)
                tab.set(_w("pos"), str(self.content_w))

        nodes = self._parse_inline(text, bold, italic, underline, sz, color)
        for node in nodes:
            para.append(node)

    def _convert_math_node(self, math_idx: int, force_inline: bool = True, size_pt: float | None = None) -> etree._Element:
        body, is_disp = self.math_items[math_idx]
        self.stats["latex_before"] += 1
        eq_pt = size_pt if size_pt is not None else self.base_pt
        try:
            omath = latex_bridge.latex_to_omml(body, font_pt=eq_pt)
            self.stats["omml_added"] += 1
            if is_disp and not force_inline:
                omp = etree.Element(_m("oMathPara"), nsmap={"m": M_NS, "w": W_NS})
                omp.append(omath)
                return omp
            return omath
        except Exception as exc:
            self.stats["errors"] += 1
            if len(self.stats["messages"]) < 10:
                self.stats["messages"].append(f"LaTeX #{self.stats['latex_before']}: {exc}")
            raw = f"$${body}$$" if is_disp else f"${body}$"
            return _make_text_run(raw, size_pt=self.base_pt)

    def _parse_inline(
        self,
        s: str,
        bold: bool,
        italic: bool,
        underline: bool,
        size_pt: float,
        color: str | None,
    ) -> list[etree._Element]:
        out: list[etree._Element] = []
        buf: list[str] = []

        def flush():
            if buf:
                txt = "".join(buf)
                buf.clear()
                if txt:
                    out.append(_make_text_run(txt, size_pt, bold, italic, underline, color))

        n = len(s)
        i = 0
        while i < n:
            ch = s[i]

            if ch == "\x00":
                m_tok = _MATH_TOKEN_RE.match(s, i)
                if m_tok:
                    flush()
                    idx = int(m_tok.group(1))
                    out.append(self._convert_math_node(idx, force_inline=True, size_pt=size_pt))
                    i = m_tok.end()
                    continue

            if not self.is_tex:
                if s.startswith("**", i):
                    end = s.find("**", i + 2)
                    if end != -1 and end > i + 2:
                        flush()
                        out.extend(self._parse_inline(s[i + 2 : end], True, italic, underline, size_pt, color))
                        i = end + 2
                        continue
                if ch == "*" and (i == 0 or s[i - 1] != "*") and i + 1 < n and s[i + 1] not in (" ", "*"):
                    end = s.find("*", i + 1)
                    if end != -1 and end > i + 1 and s[end - 1] != " ":
                        flush()
                        out.extend(self._parse_inline(s[i + 1 : end], bold, True, underline, size_pt, color))
                        i = end + 1
                        continue

            if ch == "{":
                inner, nxt = _read_braced(s, i)
                if nxt > i:
                    flush()
                    out.extend(self._parse_inline(inner, bold, italic, underline, size_pt, color))
                    i = nxt
                    continue

            if ch == "\\" and i + 1 < n:
                nxt_ch = s[i + 1]
                if nxt_ch == "\\":
                    flush()
                    i += 2
                    if i < n and s[i] == "*":
                        i += 1
                    _, i = _read_optional(s, i)
                    out.append(_make_break_run("line"))
                    continue
                if nxt_ch in "%_&$#{}":
                    buf.append(nxt_ch)
                    i += 2
                    continue
                if nxt_ch in (" ", ",", ";", ":", "!"):
                    buf.append(" " if nxt_ch != "!" else "")
                    i += 2
                    continue

                if nxt_ch.isalpha():
                    j = i + 2
                    while j < n and s[j].isalpha():
                        j += 1
                    cmd = s[i + 1 : j]
                    if j < n and s[j] == "*":
                        j += 1

                    if cmd in ("textbf", "bf"):
                        inner, nxt = _read_braced(s, j)
                        if nxt > j:
                            flush()
                            out.extend(self._parse_inline(inner, True, italic, underline, size_pt, color))
                            i = nxt
                            continue
                        flush()
                        bold = True
                        i = j
                        continue

                    if cmd in ("textit", "emph", "textsl", "it"):
                        inner, nxt = _read_braced(s, j)
                        if nxt > j:
                            flush()
                            out.extend(self._parse_inline(inner, bold, True, underline, size_pt, color))
                            i = nxt
                            continue
                        flush()
                        italic = True
                        i = j
                        continue

                    if cmd in ("underline", "ul"):
                        inner, nxt = _read_braced(s, j)
                        if nxt > j:
                            flush()
                            out.extend(self._parse_inline(inner, bold, italic, True, size_pt, color))
                            i = nxt
                            continue
                        i = j
                        continue

                    if cmd in ("textrm", "text", "mbox", "hbox", "textsc", "textsf", "texttt"):
                        inner, nxt = _read_braced(s, j)
                        if nxt > j:
                            flush()
                            out.extend(self._parse_inline(inner, bold, italic, underline, size_pt, color))
                            i = nxt
                            continue
                        i = j
                        continue

                    if cmd == "textcolor":
                        col_name, nxt1 = _read_braced(s, j)
                        inner, nxt2 = _read_braced(s, nxt1)
                        if nxt2 > nxt1:
                            flush()
                            c_hex = _COLOR_HEX.get(col_name.strip().lower(), color)
                            out.extend(self._parse_inline(inner, bold, italic, underline, size_pt, c_hex))
                            i = nxt2
                            continue

                    if cmd in _SIZE_DELTAS:
                        flush()
                        size_pt = max(8.0, self.base_pt + _SIZE_DELTAS[cmd])
                        i = j
                        while i < n and s[i] == " ":
                            i += 1
                        continue

                    if cmd == "bfseries":
                        flush()
                        bold = True
                        i = j
                        continue
                    if cmd in ("itshape", "slshape"):
                        flush()
                        italic = True
                        i = j
                        continue
                    if cmd in ("mdseries", "upshape", "normalfont"):
                        flush()
                        if cmd == "mdseries":
                            bold = False
                        elif cmd == "upshape":
                            italic = False
                        else:
                            bold = italic = False
                            size_pt = self.base_pt
                        i = j
                        continue

                    if cmd in ("dotfill", "hrulefill"):
                        flush()
                        out.append(_make_tab_run(size_pt))
                        i = j
                        continue

                    if cmd in ("newline", "linebreak"):
                        flush()
                        out.append(_make_break_run("line"))
                        i = j
                        continue

                    if cmd in ("quad", "qquad"):
                        buf.append("    " if cmd == "quad" else "        ")
                        i = j
                        continue

                    if cmd == "textbackslash":
                        buf.append("\\")
                        i = j
                        continue

                    if cmd in ("noindent", "indent", "centering", "raggedright", "raggedleft",
                               "smallskip", "medskip", "bigskip", "hfill", "par", "item"):
                        i = j
                        while i < n and s[i] == " ":
                            i += 1
                        continue

                    if cmd in ("hspace", "vspace", "phantom", "hphantom", "label", "ref", "pageref", "color"):
                        _, nxt = _read_braced(s, j)
                        if cmd == "hspace":
                            buf.append("   ")
                        i = nxt if nxt > j else j
                        continue

                    if cmd == "rule":
                        _, nxt0 = _read_optional(s, j)
                        _, nxt1 = _read_braced(s, nxt0)
                        _, nxt2 = _read_braced(s, nxt1)
                        buf.append("________")
                        i = nxt2 if nxt2 > j else j
                        continue

                    inner, nxt = _read_braced(s, j)
                    if nxt > j:
                        flush()
                        out.extend(self._parse_inline(inner, bold, italic, underline, size_pt, color))
                        i = nxt
                        continue
                    i = j
                    continue

            if s.startswith("---", i):
                buf.append("—")
                i += 3
                continue
            if s.startswith("--", i):
                buf.append("–")
                i += 2
                continue
            if s.startswith("``", i):
                buf.append("“")
                i += 2
                continue
            if s.startswith("''", i):
                buf.append("”")
                i += 2
                continue
            if ch == "~":
                buf.append("\u00a0")
                i += 1
                continue
            if ch in "\r\n":
                if not buf or not buf[-1].endswith(" "):
                    buf.append(" ")
                i += 1
                continue

            buf.append(ch)
            i += 1

        flush()
        return out


# ══════════════════════════════════════════════════════════════════════════════
# 4. PHAN TICH CAU TRUC KHOI (CENTER, SECTION, ENUMERATE, ITEMIZE, TABULAR)
# ══════════════════════════════════════════════════════════════════════════════

def _to_roman(n: int, upper: bool = False) -> str:
    vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"),
            (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"),
            (5, "V"), (4, "IV"), (1, "I")]
    out = []
    x = max(1, n)
    for v, sym in vals:
        while x >= v:
            out.append(sym)
            x -= v
    res = "".join(out)
    return res if upper else res.lower()


def _format_enum_label(label_spec: str | None, idx: int, depth: int) -> str:
    if not label_spec:
        if depth == 0:
            return f"{idx}."
        if depth == 1:
            return f"{chr(ord('a') + (idx - 1) % 26)})"
        return f"{_to_roman(idx)}."

    spec = label_spec.strip()
    if spec.startswith("{") and spec.endswith("}"):
        spec = spec[1:-1]
    m_bf = re.fullmatch(r"\\textbf\{(.*)\}", spec)
    if m_bf:
        spec = m_bf.group(1)

    res = spec
    res = re.sub(r"\\Alph\*?", chr(ord("A") + (idx - 1) % 26), res)
    res = re.sub(r"\\alph\*?", chr(ord("a") + (idx - 1) % 26), res)
    res = re.sub(r"\\arabic\*?", str(idx), res)
    res = re.sub(r"\\Roman\*?", _to_roman(idx, True), res)
    res = re.sub(r"\\roman\*?", _to_roman(idx, False), res)
    res = res.replace("\\,", " ").replace("~", " ").strip()
    return res or f"{idx}."


def _parse_enum_options(opt_str: str | None) -> tuple[str | None, int]:
    if not opt_str:
        return None, 1
    label_spec = None
    start = 1
    m_lbl = re.search(r"label\s*=\s*(\{[^}]*\}|[^,\]]+)", opt_str)
    if m_lbl:
        label_spec = m_lbl.group(1).strip()
    elif re.search(r"\\(Alph|alph|arabic|roman|Roman)", opt_str):
        label_spec = opt_str.strip()
    m_st = re.search(r"start\s*=\s*(\d+)", opt_str)
    if m_st:
        start = int(m_st.group(1))
    return label_spec, start


def _find_matching_end(text: str, env_name: str, start_pos: int) -> tuple[int, int]:
    begin_pat = re.compile(rf"\\begin\{{{re.escape(env_name)}\}}")
    end_pat = re.compile(rf"\\end\{{{re.escape(env_name)}\}}")
    depth = 1
    pos = start_pos
    while pos < len(text):
        mb = begin_pat.search(text, pos)
        me = end_pat.search(text, pos)
        if me is None:
            return len(text), len(text)
        if mb is not None and mb.start() < me.start():
            depth += 1
            pos = mb.end()
        else:
            depth -= 1
            if depth == 0:
                return me.start(), me.end()
            pos = me.end()
    return len(text), len(text)


def _split_top_level_items(body: str) -> list[tuple[str | None, str]]:
    items: list[tuple[str | None, str]] = []
    n = len(body)
    i = 0
    depth = 0
    cur_label: str | None = None
    cur_start: int | None = None

    while i < n:
        if body.startswith("\\begin{", i):
            m = re.match(r"\\begin\{([a-zA-Z*]+)\}", body[i:])
            if m:
                if m.group(1) in ("enumerate", "itemize", "description"):
                    depth += 1
                i += len(m.group(0))
                continue
        if body.startswith("\\end{", i):
            m = re.match(r"\\end\{([a-zA-Z*]+)\}", body[i:])
            if m:
                if m.group(1) in ("enumerate", "itemize", "description"):
                    depth = max(0, depth - 1)
                i += len(m.group(0))
                continue
        if depth == 0 and body.startswith("\\item", i):
            after = i + 5
            if after == n or not body[after].isalpha():
                if cur_start is not None:
                    items.append((cur_label, body[cur_start:i].strip()))
                opt, nxt = _read_optional(body, after)
                cur_label = opt
                cur_start = nxt
                i = nxt
                continue
        i += 1

    if cur_start is not None:
        items.append((cur_label, body[cur_start:].strip()))
    return items


class _DocBuilder:
    def __init__(
        self,
        body_el: etree._Element,
        math_items: list[tuple[str, bool]],
        base_pt: float,
        content_w: int,
        stats: dict,
        is_tex: bool,
    ):
        self.body_el = body_el
        self.math_items = math_items
        self.base_pt = base_pt
        self.content_w = content_w
        self.stats = stats
        self.is_tex = is_tex
        self.inline = _InlineBuilder(math_items, base_pt, content_w, stats, is_tex)

    def _emit_paragraph_text(
        self,
        raw: str,
        align: str | None = None,
        space_before: int = 0,
        space_after: int = 80,
        left_indent: int = 0,
        hanging: int = 0,
        prefix_label: str | None = None,
        prefix_bold: bool = False,
        bold: bool = False,
        italic: bool = False,
        size_pt: float | None = None,
        keep_next: bool = False,
    ) -> None:
        txt = raw.strip()
        if not txt and not prefix_label:
            return

        m_only = _MATH_TOKEN_RE.fullmatch(txt)
        if m_only and not prefix_label:
            idx = int(m_only.group(1))
            if self.math_items[idx][1]:
                p = _make_paragraph(
                    align="center",
                    space_before=80,
                    space_after=80,
                    left_indent=left_indent,
                )
                p.append(self.inline._convert_math_node(idx, force_inline=False, size_pt=size_pt or self.base_pt))
                self.body_el.append(p)
                return

        if align == "center" and not prefix_label:
            sub_lines = re.split(r"\\\\(?:\*)?(?:\[[^\]]*\])?", txt)
            for idx_l, sub in enumerate(sub_lines):
                sub = sub.strip()
                if not sub:
                    continue
                p = _make_paragraph(
                    align="center",
                    space_before=space_before if idx_l == 0 else 20,
                    space_after=space_after if idx_l == len(sub_lines) - 1 else 40,
                    left_indent=left_indent,
                    keep_next=keep_next,
                )
                self.inline.populate(p, sub, bold=bold, italic=italic, size_pt=size_pt)
                self.body_el.append(p)
            return

        p = _make_paragraph(
            align=align,
            space_before=space_before,
            space_after=space_after,
            left_indent=left_indent,
            hanging=hanging,
            keep_next=keep_next,
        )
        if prefix_label:
            p.append(_make_text_run(prefix_label + " ", size_pt or self.base_pt, bold=prefix_bold))
        if txt:
            self.inline.populate(p, txt, bold=bold, italic=italic, size_pt=size_pt)
        self.body_el.append(p)

    def _emit_table(self, col_spec: str, table_body: str) -> None:
        has_v = "|" in col_spec
        has_h = "\\hline" in table_body
        aligns = []
        for ch in col_spec:
            if ch == "c":
                aligns.append("center")
            elif ch == "r":
                aligns.append("right")
            elif ch in ("l", "p"):
                aligns.append("left")

        cleaned = re.sub(r"\\(hline|toprule|midrule|bottomrule|cline\{[^}]*\})", "", table_body)
        raw_rows = [r.strip() for r in re.split(r"\\\\(?:\*)?(?:\[[^\]]*\])?", cleaned) if r.strip()]
        if not raw_rows:
            return
        rows = [[c.strip() for c in re.split(r"(?<!\\)&", r)] for r in raw_rows]
        ncols = max(len(r) for r in rows)
        col_w = max(800, self.content_w // max(1, ncols))

        tbl = etree.Element(_w("tbl"))
        tblPr = etree.SubElement(tbl, _w("tblPr"))
        tblW = etree.SubElement(tblPr, _w("tblW"))
        tblW.set(_w("w"), str(self.content_w))
        tblW.set(_w("type"), "dxa")
        jc = etree.SubElement(tblPr, _w("jc"))
        jc.set(_w("val"), "center")
        if has_v or has_h:
            bdr = etree.SubElement(tblPr, _w("tblBorders"))
            for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
                s = etree.SubElement(bdr, _w(side))
                s.set(_w("val"), "single")
                s.set(_w("sz"), "4")
                s.set(_w("space"), "0")
                s.set(_w("color"), "94A3B8")

        for r in rows:
            tr = etree.SubElement(tbl, _w("tr"))
            for c_idx in range(ncols):
                tc = etree.SubElement(tr, _w("tc"))
                tcPr = etree.SubElement(tc, _w("tcPr"))
                tcW = etree.SubElement(tcPr, _w("tcW"))
                tcW.set(_w("w"), str(col_w))
                tcW.set(_w("type"), "dxa")
                tcMar = etree.SubElement(tcPr, _w("tcMar"))
                for side, val in (("top", 60), ("bottom", 60), ("left", 100), ("right", 100)):
                    m = etree.SubElement(tcMar, _w(side))
                    m.set(_w("w"), str(val))
                    m.set(_w("type"), "dxa")
                al = aligns[c_idx] if c_idx < len(aligns) else "left"
                p = _make_paragraph(align=al, space_before=0, space_after=0)
                cell_txt = r[c_idx] if c_idx < len(r) else ""
                if cell_txt:
                    self.inline.populate(p, cell_txt)
                tc.append(p)
        self.body_el.append(tbl)

    def _emit_plain_blocks(
        self,
        chunk: str,
        align: str | None = None,
        left_indent: int = 0,
        first_prefix: tuple[str, bool, int] | None = None,
    ) -> None:
        blocks = re.split(r"\n\s*\n+", chunk.strip())
        first_used = False
        for blk in blocks:
            blk = blk.strip()
            if not blk:
                continue

            if not self.is_tex:
                lines = blk.splitlines()
                for line in lines:
                    ls = line.strip()
                    if not ls:
                        continue
                    if re.fullmatch(r"[-*_]{3,}", ls):
                        self.body_el.append(_make_paragraph(space_before=60, space_after=80, bottom_border=True))
                        continue
                    mh = re.match(r"^(#{1,3})\s+(.*)$", ls)
                    if mh:
                        lvl = len(mh.group(1))
                        delta = {1: 3, 2: 1.5, 3: 0.5}[lvl]
                        self._emit_paragraph_text(
                            mh.group(2),
                            align=align,
                            space_before=140,
                            space_after=60,
                            bold=True,
                            size_pt=self.base_pt + delta,
                            keep_next=True,
                        )
                        continue
                    mb = re.match(r"^[-*•]\s+(.*)$", ls)
                    if mb:
                        self._emit_paragraph_text(
                            mb.group(1),
                            align=align,
                            space_before=20,
                            space_after=60,
                            left_indent=left_indent + 360,
                            hanging=220,
                            prefix_label="•",
                        )
                        continue
                    self._emit_paragraph_text(
                        ls,
                        align=align,
                        space_before=20,
                        space_after=80,
                        left_indent=left_indent,
                    )
                continue

            if first_prefix and not first_used:
                lbl, lbl_bold, hang = first_prefix
                first_used = True
                self._emit_paragraph_text(
                    blk,
                    align=align,
                    space_before=40,
                    space_after=60,
                    left_indent=left_indent,
                    hanging=hang,
                    prefix_label=lbl,
                    prefix_bold=lbl_bold,
                )
            else:
                self._emit_paragraph_text(
                    blk,
                    align=align,
                    space_before=20,
                    space_after=80,
                    left_indent=left_indent,
                )

    def process_blocks(
        self,
        text: str,
        align: str | None = None,
        left_indent: int = 0,
        list_depth: int = 0,
        first_prefix: tuple[str, bool, int] | None = None,
    ) -> None:
        n = len(text)
        i = 0
        plain_start = 0
        prefix_pending = first_prefix

        def flush_plain(end_idx: int):
            nonlocal plain_start, prefix_pending
            seg = text[plain_start:end_idx]
            if seg.strip():
                self._emit_plain_blocks(seg, align=align, left_indent=left_indent, first_prefix=prefix_pending)
                prefix_pending = None
            elif prefix_pending and end_idx < n:
                lbl, lbl_bold, hang = prefix_pending
                self._emit_paragraph_text(
                    "", align=align, space_before=40, space_after=40,
                    left_indent=left_indent, hanging=hang, prefix_label=lbl, prefix_bold=lbl_bold,
                )
                prefix_pending = None
            plain_start = end_idx

        block_re = re.compile(
            r"\\(begin\{[a-zA-Z*]+\}|section\*?|subsection\*?|subsubsection\*?|newpage|pagebreak|clearpage|hrule\b)"
        )

        while i < n:
            m = block_re.search(text, i)
            if not m:
                break
            token = m.group(1)

            if token.startswith("begin{"):
                env = token[6:-1]
                env_start = m.end()
                end_pos, after_end = _find_matching_end(text, env, env_start)
                inner = text[env_start:end_pos]

                if env in ("center", "flushright", "flushleft", "quote", "quotation", "enumerate", "itemize", "description", "tabular"):
                    flush_plain(m.start())
                    if env == "center":
                        self.process_blocks(inner, align="center", left_indent=left_indent, list_depth=list_depth)
                    elif env == "flushright":
                        self.process_blocks(inner, align="right", left_indent=left_indent, list_depth=list_depth)
                    elif env == "flushleft":
                        self.process_blocks(inner, align="left", left_indent=left_indent, list_depth=list_depth)
                    elif env in ("quote", "quotation"):
                        self.process_blocks(inner, align=align, left_indent=left_indent + 567, list_depth=list_depth)
                    elif env == "tabular":
                        col_spec, rest_pos = _read_braced(inner, 0)
                        self._emit_table(col_spec, inner[rest_pos:])
                    elif env in ("enumerate", "itemize", "description"):
                        opt_str, body_pos = _read_optional(inner, 0)
                        label_spec, start_num = _parse_enum_options(opt_str)
                        items = _split_top_level_items(inner[body_pos:])
                        indent_step = 420 if list_depth == 0 else 440
                        new_indent = left_indent + indent_step
                        hang = 340
                        for idx_it, (custom_lbl, it_body) in enumerate(items):
                            if custom_lbl is not None:
                                lbl = custom_lbl.strip()
                                lbl_bold = True
                            elif env == "enumerate":
                                lbl = _format_enum_label(label_spec, start_num + idx_it, list_depth)
                                lbl_bold = True
                            else:
                                lbl = "•" if list_depth == 0 else "–"
                                lbl_bold = False
                            self.process_blocks(
                                it_body,
                                align=align,
                                left_indent=new_indent,
                                list_depth=list_depth + 1,
                                first_prefix=(lbl, lbl_bold, hang),
                            )
                    plain_start = after_end
                    i = after_end
                    continue
                else:
                    flush_plain(m.start())
                    self.process_blocks(inner, align=align, left_indent=left_indent, list_depth=list_depth)
                    plain_start = after_end
                    i = after_end
                    continue

            if token.startswith(("section", "subsection", "subsubsection")):
                title_txt, after_brace = _read_braced(text, m.end())
                if after_brace > m.end():
                    flush_plain(m.start())
                    delta = 1.5 if token.startswith("section") else (0.5 if token.startswith("subsection") else 0.0)
                    is_it = token.startswith("subsubsection")
                    self._emit_paragraph_text(
                        title_txt,
                        align="left",
                        space_before=180 if token.startswith("section") else 120,
                        space_after=80,
                        left_indent=left_indent,
                        bold=True,
                        italic=is_it,
                        size_pt=self.base_pt + delta,
                        keep_next=True,
                    )
                    plain_start = after_brace
                    i = after_brace
                    continue

            if token in ("newpage", "pagebreak", "clearpage"):
                flush_plain(m.start())
                p = _make_paragraph(space_before=0, space_after=0)
                p.append(_make_break_run("page"))
                self.body_el.append(p)
                plain_start = m.end()
                i = m.end()
                continue

            if token == "hrule":
                flush_plain(m.start())
                self.body_el.append(_make_paragraph(space_before=60, space_after=80, bottom_border=True))
                plain_start = m.end()
                i = m.end()
                continue

            i = m.end()

        flush_plain(n)


# ══════════════════════════════════════════════════════════════════════════════
# 5. DONG GOI FILE .DOCX HOAN CHINH
# ══════════════════════════════════════════════════════════════════════════════

_CONTENT_TYPES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
    '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
    '  <Default Extension="xml" ContentType="application/xml"/>\n'
    '  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\n'
    '  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>\n'
    '</Types>'
)

_ROOT_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>\n'
    '</Relationships>'
)

_DOC_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n'
    '</Relationships>'
)


def _styles_xml(base_pt: int) -> bytes:
    hp = base_pt * 2
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<w:styles xmlns:w="{W_NS}">\n'
        '  <w:docDefaults>\n'
        '    <w:rPrDefault>\n'
        '      <w:rPr>\n'
        '        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>\n'
        f'        <w:sz w:val="{hp}"/>\n'
        f'        <w:szCs w:val="{hp}"/>\n'
        '      </w:rPr>\n'
        '    </w:rPrDefault>\n'
        '    <w:pPrDefault>\n'
        '      <w:pPr>\n'
        '        <w:spacing w:after="80" w:line="276" w:lineRule="auto"/>\n'
        '      </w:pPr>\n'
        '    </w:pPrDefault>\n'
        '  </w:docDefaults>\n'
        '  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">\n'
        '    <w:name w:val="Normal"/>\n'
        '  </w:style>\n'
        '</w:styles>'
    )
    return xml.encode("utf-8")


def _extract_title_block(preamble: str) -> str:
    parts = []
    for cmd, fmt in (("title", "\\textbf{\\Large %s}"), ("author", "%s"), ("date", "\\textit{%s}")):
        m = re.search(rf"\\{cmd}\s*\{{", preamble)
        if m:
            val, _ = _read_braced(preamble, m.end() - 1)
            if val.strip():
                parts.append(fmt % val.strip())
    if not parts:
        return ""
    return "\\begin{center}\n" + " \\\\\n".join(parts) + "\n\\end{center}\n\n"


def latex_source_to_omml_docx(latex_text: str, output_path: Path, font_pt: int = 12) -> dict:
    """Chuyen ma LaTeX (full .tex hoac text/Markdown chua cong thuc) thanh file .docx co Word Equation (OMML)."""
    raw = _strip_code_fence(latex_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not raw.strip():
        raise ValueError("Nội dung LaTeX đang trống. Hãy dán mã LaTeX vào ô nhập trước khi chuyển đổi.")

    is_full_tex = bool(
        re.search(r"\\(documentclass|begin\{document\}|section\*?|begin\{enumerate\}|textbf|textit|begin\{center\})", raw)
    )

    margins = {
        "left": DEFAULT_MARGIN_TWIPS,
        "right": DEFAULT_MARGIN_TWIPS,
        "top": DEFAULT_MARGIN_TWIPS,
        "bottom": DEFAULT_MARGIN_TWIPS,
    }
    preamble = ""
    body_text = raw

    if is_full_tex:
        body_text = _strip_tex_comments(body_text)
        m_doc = re.search(r"\\begin\{document\}(.*?)\\end\{document\}", body_text, re.DOTALL)
        if m_doc:
            preamble = body_text[: m_doc.start()]
            body_text = m_doc.group(1)
            margins = _parse_geometry(preamble)
        elif "\\begin{document}" in body_text:
            idx = body_text.index("\\begin{document}")
            preamble = body_text[:idx]
            body_text = body_text[idx + len("\\begin{document}") :]
            margins = _parse_geometry(preamble)
        if "\\maketitle" in body_text:
            body_text = body_text.replace("\\maketitle", _extract_title_block(preamble))

    protected, math_items = _protect_math(body_text, is_full_tex=is_full_tex)

    nsmap = {"w": W_NS, "m": M_NS, "r": R_NS}
    doc_root = etree.Element(_w("document"), nsmap=nsmap)
    body_el = etree.SubElement(doc_root, _w("body"))

    content_w = A4_W - margins["left"] - margins["right"]
    stats = {"latex_before": 0, "omml_added": 0, "errors": 0, "messages": []}

    builder = _DocBuilder(
        body_el=body_el,
        math_items=math_items,
        base_pt=float(font_pt),
        content_w=content_w,
        stats=stats,
        is_tex=is_full_tex,
    )
    builder.process_blocks(protected)

    if len(body_el) == 0:
        body_el.append(_make_paragraph())

    sectPr = etree.SubElement(body_el, _w("sectPr"))
    pgSz = etree.SubElement(sectPr, _w("pgSz"))
    pgSz.set(_w("w"), str(A4_W))
    pgSz.set(_w("h"), str(A4_H))
    pgMar = etree.SubElement(sectPr, _w("pgMar"))
    pgMar.set(_w("top"), str(margins["top"]))
    pgMar.set(_w("right"), str(margins["right"]))
    pgMar.set(_w("bottom"), str(margins["bottom"]))
    pgMar.set(_w("left"), str(margins["left"]))
    pgMar.set(_w("header"), "708")
    pgMar.set(_w("footer"), "708")
    pgMar.set(_w("gutter"), "0")

    doc_bytes = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("[Content_Types].xml", _CONTENT_TYPES_XML.encode("utf-8"))
        zout.writestr("_rels/.rels", _ROOT_RELS_XML.encode("utf-8"))
        zout.writestr("word/_rels/document.xml.rels", _DOC_RELS_XML.encode("utf-8"))
        zout.writestr("word/styles.xml", _styles_xml(font_pt))
        zout.writestr("word/document.xml", doc_bytes)

    return stats
