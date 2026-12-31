"""Chuyen doi hai chieu giua ma LaTeX ($...$, $$...$$, \\(...\\), \\[...\\]) trong file .docx va Word Equation (OMML).

Ket hop voi mt_engine.py va mt_to_omml.py de tao thanh he thong chuyen doi du 6 chieu:
    MathType  <-->  Word Equation (OMML)  <-->  LaTeX trong .docx
Khong can thu vien ngoai (chi dung thu vien chuan Python va lxml).
"""
import copy
import re
import unicodedata
import zipfile
from pathlib import Path

from lxml import etree

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

TARGET_XML_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$",
    re.IGNORECASE,
)


def _m(local: str) -> str:
    return f"{{{M_NS}}}{local}"


def _w(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _m_prop(parent: etree._Element, local: str, val: str | None = None) -> etree._Element:
    el = etree.SubElement(parent, _m(local))
    if val is not None:
        el.set(_m("val"), val)
    return el


def _make_run(text: str, style: str = "math") -> etree._Element:
    """Tao <m:r>. style: 'math' | 'plain' | 'text' | 'bold'."""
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
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _wrap_tag(local: str, nodes: list[etree._Element]) -> etree._Element:
    el = etree.Element(_m(local))
    for n in nodes:
        el.append(n)
    return el


def _wrap_e(nodes: list[etree._Element]) -> etree._Element:
    return _wrap_tag("e", nodes)


def _wrap_fence(body_nodes: list[etree._Element], beg: str, end: str, sep: str = "") -> etree._Element:
    d = etree.Element(_m("d"))
    dpr = etree.SubElement(d, _m("dPr"))
    _m_prop(dpr, "begChr", beg)
    if sep:
        _m_prop(dpr, "sepChr", sep)
    _m_prop(dpr, "endChr", end)
    d.append(_wrap_e(body_nodes))
    return d


def _wrap_acc(inner: list[etree._Element], acc_chr: str) -> etree._Element:
    acc = etree.Element(_m("acc"))
    apr = etree.SubElement(acc, _m("accPr"))
    _m_prop(apr, "chr", acc_chr)
    acc.append(_wrap_e(inner))
    return acc


def _wrap_bar(inner: list[etree._Element], pos: str = "top") -> etree._Element:
    bar = etree.Element(_m("bar"))
    bpr = etree.SubElement(bar, _m("barPr"))
    _m_prop(bpr, "pos", pos)
    bar.append(_wrap_e(inner))
    return bar


def _wrap_group_chr(inner: list[etree._Element], chr_val: str, pos: str = "top") -> etree._Element:
    gc = etree.Element(_m("groupChr"))
    gpr = etree.SubElement(gc, _m("groupChrPr"))
    _m_prop(gpr, "chr", chr_val)
    _m_prop(gpr, "pos", pos)
    _m_prop(gpr, "vertJc", "bot" if pos == "top" else "top")
    gc.append(_wrap_e(inner))
    return gc


# ══════════════════════════════════════════════════════════════════════════════
# 1. BANG KY HIEU LATEX <-> UNICODE
# ══════════════════════════════════════════════════════════════════════════════

_LATEX_SYMBOLS: dict[str, tuple[str, str]] = {
    # Hy Lap thuong
    "alpha": ("α", "math"), "beta": ("β", "math"), "gamma": ("γ", "math"),
    "delta": ("δ", "math"), "epsilon": ("ε", "math"), "varepsilon": ("ε", "math"),
    "zeta": ("ζ", "math"), "eta": ("η", "math"), "theta": ("θ", "math"),
    "vartheta": ("θ", "math"), "iota": ("ι", "math"), "kappa": ("κ", "math"),
    "lambda": ("λ", "math"), "mu": ("μ", "math"), "nu": ("ν", "math"),
    "xi": ("ξ", "math"), "pi": ("π", "math"), "varpi": ("π", "math"),
    "rho": ("ρ", "math"), "varrho": ("ρ", "math"), "sigma": ("σ", "math"),
    "varsigma": ("σ", "math"), "tau": ("τ", "math"), "upsilon": ("υ", "math"),
    "phi": ("φ", "math"), "varphi": ("φ", "math"), "chi": ("χ", "math"),
    "psi": ("ψ", "math"), "omega": ("ω", "math"),
    # Hy Lap hoa
    "Alpha": ("Α", "plain"), "Beta": ("Β", "plain"), "Gamma": ("Γ", "plain"),
    "Delta": ("Δ", "plain"), "Epsilon": ("Ε", "plain"), "Zeta": ("Ζ", "plain"),
    "Eta": ("Η", "plain"), "Theta": ("Θ", "plain"), "Iota": ("Ι", "plain"),
    "Kappa": ("Κ", "plain"), "Lambda": ("Λ", "plain"), "Mu": ("Μ", "plain"),
    "Nu": ("Ν", "plain"), "Xi": ("Ξ", "plain"), "Pi": ("Π", "plain"),
    "Rho": ("Ρ", "plain"), "Sigma": ("Σ", "plain"), "Tau": ("Τ", "plain"),
    "Upsilon": ("Υ", "plain"), "Phi": ("Φ", "plain"), "Chi": ("Χ", "plain"),
    "Psi": ("Ψ", "plain"), "Omega": ("Ω", "plain"),
    # Phep toan & quan he
    "pm": ("±", "plain"), "mp": ("∓", "plain"),
    "times": ("×", "plain"), "div": ("÷", "plain"),
    "cdot": ("⋅", "plain"), "centerdot": ("⋅", "plain"),
    "ast": ("*", "plain"), "star": ("⋆", "plain"), "bullet": ("•", "plain"),
    "circ": ("°", "plain"), "degree": ("°", "plain"),
    "le": ("≤", "plain"), "leq": ("≤", "plain"), "leqslant": ("≤", "plain"),
    "ge": ("≥", "plain"), "geq": ("≥", "plain"), "geqslant": ("≥", "plain"),
    "ne": ("≠", "plain"), "neq": ("≠", "plain"),
    "approx": ("≈", "plain"), "equiv": ("≡", "plain"), "cong": ("≅", "plain"),
    "sim": ("∼", "plain"), "simeq": ("≃", "plain"), "backsim": ("∼", "plain"),
    "propto": ("∝", "plain"),
    "in": ("∈", "plain"), "notin": ("∉", "plain"), "ni": ("∋", "plain"),
    "subset": ("⊂", "plain"), "subseteq": ("⊆", "plain"),
    "supset": ("⊃", "plain"), "supseteq": ("⊇", "plain"),
    "nsubset": ("⊄", "plain"),
    "cup": ("∪", "plain"), "cap": ("∩", "plain"), "setminus": ("\\", "plain"),
    "emptyset": ("∅", "plain"), "varnothing": ("∅", "plain"),
    "forall": ("∀", "plain"), "exists": ("∃", "plain"), "nexists": ("∄", "plain"),
    "land": ("∧", "plain"), "wedge": ("∧", "plain"),
    "lor": ("∨", "plain"), "vee": ("∨", "plain"), "neg": ("¬", "plain"), "lnot": ("¬", "plain"),
    # Mui ten
    "Rightarrow": ("⇒", "plain"), "implies": ("⇒", "plain"),
    "Leftarrow": ("⇐", "plain"), "impliedby": ("⇐", "plain"),
    "Leftrightarrow": ("⇔", "plain"), "iff": ("⇔", "plain"),
    "to": ("→", "plain"), "rightarrow": ("→", "plain"), "longrightarrow": ("→", "plain"),
    "leftarrow": ("←", "plain"), "longleftarrow": ("←", "plain"),
    "leftrightarrow": ("↔", "plain"), "longleftrightarrow": ("↔", "plain"),
    "mapsto": ("↦", "plain"), "uparrow": ("↑", "plain"), "downarrow": ("↓", "plain"),
    # Hinh hoc & ky hieu khac
    "perp": ("⊥", "plain"), "bot": ("⊥", "plain"),
    "parallel": ("∥", "plain"), "nparallel": ("∦", "plain"),
    "mid": ("|", "plain"), "divides": ("|", "plain"),
    "triangle": ("△", "plain"), "bigtriangleup": ("△", "plain"),
    "angle": ("∠", "plain"), "measuredangle": ("∠", "plain"),
    "infty": ("∞", "plain"), "partial": ("∂", "plain"), "nabla": ("∇", "plain"),
    "cdots": ("⋯", "plain"), "dots": ("…", "plain"), "ldots": ("…", "plain"),
    "vdots": ("⋮", "plain"), "ddots": ("⋱", "plain"),
    "prime": ("′", "plain"), "therefore": ("∴", "plain"), "because": ("∵", "plain"),
    "ell": ("ℓ", "math"), "hbar": ("ℏ", "math"),
    "lt": ("<", "plain"), "gt": (">", "plain"),
    # Khoang trang
    "quad": ("\u2003", "plain"), "qquad": ("\u2003\u2003", "plain"),
    ",": ("\u2009", "plain"), ";": ("\u2005", "plain"), ":": ("\u2005", "plain"),
    "!": ("", "plain"), " ": (" ", "plain"), "enspace": ("\u2002", "plain"),
    "thinspace": ("\u2009", "plain"), "medspace": ("\u2005", "plain"), "thickspace": ("\u2005", "plain"),
    # Ky tu thoat
    "%": ("%", "plain"), "_": ("_", "plain"), "&": ("&", "plain"),
    "$": ("$", "plain"), "#": ("#", "plain"), "{": ("{", "plain"), "}": ("}", "plain"),
    "|": ("‖", "plain"),
    "langle": ("⟨", "plain"), "rangle": ("⟩", "plain"),
    "lfloor": ("⌊", "plain"), "rfloor": ("⌋", "plain"),
    "lceil": ("⌈", "plain"), "rceil": ("⌉", "plain"),
    "lbrace": ("{", "plain"), "rbrace": ("}", "plain"),
    "lbrack": ("[", "plain"), "rbrack": ("]", "plain"),
    "vert": ("|", "plain"), "Vert": ("‖", "plain"),
    "backslash": ("\\", "plain"),
}

_KNOWN_FUNCS = {
    "sin", "cos", "tan", "cot", "tg", "cotg", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth",
    "log", "ln", "lg", "exp", "max", "min", "sup", "inf",
    "det", "dim", "ker", "deg", "arg", "gcd", "lcm", "mod", "bmod",
}

_BIGOPS = {
    "sum": ("∑", "undOvr"),
    "prod": ("∏", "undOvr"),
    "coprod": ("∐", "undOvr"),
    "bigcup": ("⋃", "undOvr"),
    "bigcap": ("⋂", "undOvr"),
    "int": ("∫", "subSup"),
    "iint": ("∬", "subSup"),
    "iiint": ("∭", "subSup"),
    "oint": ("∮", "subSup"),
}

_ACCENT_CMDS = {
    "hat": "\u0302", "widehat": "\u0302",
    "tilde": "\u0303", "widetilde": "\u0303",
    "vec": "\u20D7", "overrightarrow": "\u20D7",
    "overleftarrow": "\u20D6", "overleftrightarrow": "\u20E1",
    "dot": "\u0307", "ddot": "\u0308", "check": "\u030C", "breve": "\u0306",
}

_ARC_CMDS = {"overparen", "wideparen", "arc"}
_BAR_CMDS = {"bar": "top", "overline": "top", "underline": "bot"}
_IGNORE_CMDS = {
    "displaystyle", "textstyle", "scriptstyle", "scriptscriptstyle",
    "limits", "nolimits", "strut", "mathstrut", "nonumber", "notag",
    "allowbreak", "mathord", "mathbin", "mathrel", "mathopen", "mathclose", "mathpunct",
    "big", "Big", "bigg", "Bigg",
    "bigl", "bigr", "Bigl", "Bigr", "biggl", "biggr", "Biggl", "Biggr",
    "bigm", "Bigm", "biggm", "Biggm",
    "rm", "it", "bf", "sf", "tt", "cal", "sl",
}
_BB_LETTERS = {"N": "ℕ", "Z": "ℤ", "Q": "ℚ", "R": "ℝ", "C": "ℂ"}

_DELIM_TOKENS = {
    "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", ".": "",
    "{": "{", "}": "}", "/": "/",
    "\\{": "{", "\\}": "}", "\\|": "‖",
    "\\lbrace": "{", "\\rbrace": "}", "\\lbrack": "[", "\\rbrack": "]",
    "\\vert": "|", "\\Vert": "‖", "\\lvert": "|", "\\rvert": "|", "\\lVert": "‖", "\\rVert": "‖",
    "\\langle": "⟨", "\\rangle": "⟩",
    "\\lfloor": "⌊", "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉",
}


# ══════════════════════════════════════════════════════════════════════════════
# 2. BO PHAN TICH LATEX -> OMML (<m:oMath>)
# ══════════════════════════════════════════════════════════════════════════════

def _tokenize_latex(s: str) -> list[tuple[str, str]]:
    """Tach chuoi LaTeX thanh danh sach token (loai, gia_tri)."""
    tokens: list[tuple[str, str]] = []
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch in " \t\r\n":
            i += 1
            continue
        if ch == "\\":
            if i + 1 >= n:
                i += 1
                continue
            nxt = s[i + 1]
            if nxt.isalpha():
                j = i + 2
                while j < n and s[j].isalpha():
                    j += 1
                cmd = s[i + 1 : j]
                # Xu ly cac lenh chua van ban nguyen ban (\text{...}, \textrm{...}, \mbox{...}, \hbox{...})
                if cmd in ("text", "textrm", "mbox", "hbox", "textbf", "textit"):
                    k = j
                    while k < n and s[k] in " \t\r\n":
                        k += 1
                    if k < n and s[k] == "{":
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
                        raw_inner = s[k + 1 : p - 1]
                        tokens.append(("TEXT_CMD", f"{cmd}:{raw_inner}"))
                        i = p
                        continue
                tokens.append(("CMD", cmd))
                i = j
            else:
                if nxt == "\\":
                    tokens.append(("NEWLINE", "\\\\"))
                else:
                    tokens.append(("CMD", nxt))
                i += 2
            continue
        if ch == "~":
            tokens.append(("CHAR", " "))
            i += 1
            continue
        if ch in "{}^_&":
            tokens.append((ch, ch))
            i += 1
            continue
        if ch == "%":
            nl = s.find("\n", i)
            i = n if nl == -1 else nl + 1
            continue
        tokens.append(("CHAR", ch))
        i += 1
    return tokens


class _LatexParser:
    def __init__(self, tokens: list[tuple[str, str]]):
        self.toks = tokens
        self.pos = 0
        self.n = len(tokens)

    def peek(self, offset: int = 0) -> tuple[str, str] | None:
        idx = self.pos + offset
        return self.toks[idx] if 0 <= idx < self.n else None

    def next(self) -> tuple[str, str]:
        t = self.toks[self.pos]
        self.pos += 1
        return t

    def _read_braced_text(self) -> str:
        t = self.peek()
        if not t:
            return ""
        if t[0] != "{":
            self.next()
            return t[1]
        self.next()
        parts = []
        depth = 1
        while self.pos < self.n and depth > 0:
            tk = self.next()
            if tk[0] == "{":
                depth += 1
                parts.append("{")
            elif tk[0] == "}":
                depth -= 1
                if depth > 0:
                    parts.append("}")
            elif tk[0] == "CMD":
                parts.append("\\" + tk[1])
            else:
                parts.append(tk[1])
        return "".join(parts)

    def _read_delim(self) -> str:
        t = self.peek()
        if not t:
            return ""
        self.next()
        key = ("\\" + t[1]) if t[0] == "CMD" else t[1]
        return _DELIM_TOKENS.get(key, t[1] if t[0] == "CHAR" else "")

    def _parse_arg(self) -> list[etree._Element]:
        t = self.peek()
        if not t:
            return []
        if t[0] == "{":
            self.next()
            nodes = self.parse_seq(stop_kinds={"}"})
            if self.peek() and self.peek()[0] == "}":
                self.next()
            return nodes
        return self._parse_atom()

    def _parse_optional_bracket(self) -> list[etree._Element] | None:
        t = self.peek()
        if not (t and t == ("CHAR", "[")):
            return None
        self.next()
        nodes = self.parse_seq(stop_tokens={("CHAR", "]")})
        if self.peek() == ("CHAR", "]"):
            self.next()
        return nodes

    def _parse_env_rows(self, env_name: str) -> list[list[list[etree._Element]]]:
        rows: list[list[list[etree._Element]]] = []
        cur_row: list[list[etree._Element]] = []
        while self.pos < self.n:
            cell = self.parse_seq(stop_kinds={"&", "NEWLINE"}, stop_cmds={"end", "cr"})
            cur_row.append(cell)
            t = self.peek()
            if not t:
                rows.append(cur_row)
                break
            if t[0] == "&":
                self.next()
                continue
            if t[0] == "NEWLINE" or t == ("CMD", "cr"):
                self.next()
                if self.peek() == ("CHAR", "["):
                    self._parse_optional_bracket()
                rows.append(cur_row)
                cur_row = []
                continue
            if t == ("CMD", "end"):
                self.next()
                self._read_braced_text()
                if any(cur_row):
                    rows.append(cur_row)
                break
            break
        return rows

    def _build_matrix(self, rows: list[list[list[etree._Element]]], jc: str = "center") -> etree._Element:
        if not rows:
            rows = [[[]]]
        ncols = max(len(r) for r in rows)
        m = etree.Element(_m("m"))
        mpr = etree.SubElement(m, _m("mPr"))
        mcs = etree.SubElement(mpr, _m("mcs"))
        mc = etree.SubElement(mcs, _m("mc"))
        mcpr = etree.SubElement(mc, _m("mcPr"))
        _m_prop(mcpr, "count", str(max(1, ncols)))
        _m_prop(mcpr, "mcJc", jc)
        for r in rows:
            mr = etree.SubElement(m, _m("mr"))
            for c_idx in range(ncols):
                cell = r[c_idx] if c_idx < len(r) else []
                mr.append(_wrap_e(cell))
        return m

    def _parse_vn_system(self, bracket: str) -> etree._Element:
        """Xu ly \\heva{...} va \\hoac{...} pho bien trong de Toan Viet Nam."""
        t = self.peek()
        if t and t[0] == "{":
            self.next()
            rows: list[list[list[etree._Element]]] = []
            cur_row: list[list[etree._Element]] = []
            while self.pos < self.n:
                cell = self.parse_seq(stop_kinds={"}", "&", "NEWLINE"}, stop_cmds={"cr"})
                cur_row.append(cell)
                tk = self.peek()
                if not tk or tk[0] == "}":
                    if tk and tk[0] == "}":
                        self.next()
                    if any(cur_row):
                        rows.append(cur_row)
                    break
                if tk[0] == "&":
                    self.next()
                    continue
                if tk[0] == "NEWLINE" or tk == ("CMD", "cr"):
                    self.next()
                    rows.append(cur_row)
                    cur_row = []
                    continue
            return _wrap_fence([self._build_matrix(rows, jc="left")], bracket, "")
        return _wrap_fence(self._parse_arg(), bracket, "")

    def _parse_atom(self) -> list[etree._Element]:
        t = self.peek()
        if not t:
            return []
        kind, val = t

        if kind == "{":
            self.next()
            nodes = self.parse_seq(stop_kinds={"}"})
            if self.peek() and self.peek()[0] == "}":
                self.next()
            return nodes

        if kind == "TEXT_CMD":
            self.next()
            cmd_name, raw = val.split(":", 1)
            raw = raw.replace("\\%", "%").replace("\\_", "_").replace("\\&", "&").replace("\\$", "$")
            style = "bold" if cmd_name == "textbf" else ("math" if cmd_name == "textit" else "text")
            return [_make_run(raw, style)] if raw else []

        if kind == "CHAR":
            self.next()
            if val == "-":
                return [_make_run("−", "plain")]
            if val == "'":
                return [_make_run("′", "plain")]
            if val.isdigit() or val in "+=<>,;:.!?*/()[]|":
                return [_make_run(val, "plain")]
            if val == " ":
                return [_make_run(" ", "plain")]
            if ord(val) > 127 and val.isalpha() and not ("\u0370" <= val <= "\u03FF") and val not in "ℕℤℚℝℂ":
                return [_make_run(val, "text")]
            return [_make_run(val, "math")]

        if kind == "CMD":
            self.next()
            cmd = val

            if cmd in _IGNORE_CMDS:
                return []

            if cmd in ("phantom", "hphantom", "vphantom", "color", "hspace", "vspace", "kern", "mkern"):
                self._read_braced_text()
                return []

            if cmd == "textcolor":
                self._read_braced_text()
                return self._parse_arg()

            if cmd == "not":
                nxt = self.peek()
                if nxt == ("CHAR", "="):
                    self.next()
                    return [_make_run("≠", "plain")]
                if nxt == ("CMD", "in"):
                    self.next()
                    return [_make_run("∉", "plain")]
                if nxt == ("CMD", "subset"):
                    self.next()
                    return [_make_run("⊄", "plain")]
                if nxt == ("CMD", "equiv"):
                    self.next()
                    return [_make_run("≢", "plain")]
                if nxt == ("CMD", "parallel"):
                    self.next()
                    return [_make_run("∦", "plain")]
                if nxt == ("CMD", "mid"):
                    self.next()
                    return [_make_run("∤", "plain")]
                return [_make_run("¬", "plain")]

            if cmd in ("frac", "dfrac", "tfrac", "cfrac"):
                num = self._parse_arg()
                den = self._parse_arg()
                f = etree.Element(_m("f"))
                f.append(_wrap_tag("num", num))
                f.append(_wrap_tag("den", den))
                return [f]

            if cmd in ("binom", "dbinom", "tbinom"):
                num = self._parse_arg()
                den = self._parse_arg()
                f = etree.Element(_m("f"))
                fpr = etree.SubElement(f, _m("fPr"))
                _m_prop(fpr, "type", "noBar")
                f.append(_wrap_tag("num", num))
                f.append(_wrap_tag("den", den))
                return [_wrap_fence([f], "(", ")")]

            if cmd == "sqrt":
                deg = self._parse_optional_bracket()
                rad_body = self._parse_arg()
                rad = etree.Element(_m("rad"))
                if deg is None or not deg:
                    rpr = etree.SubElement(rad, _m("radPr"))
                    _m_prop(rpr, "degHide", "1")
                    rad.append(etree.Element(_m("deg")))
                else:
                    rad.append(_wrap_tag("deg", deg))
                rad.append(_wrap_e(rad_body))
                return [rad]

            if cmd == "left":
                beg = self._read_delim()
                body = self.parse_seq(stop_cmds={"right"})
                end = ""
                if self.peek() == ("CMD", "right"):
                    self.next()
                    end = self._read_delim()
                return [_wrap_fence(body, beg, end)]

            if cmd == "right":
                self._read_delim()
                return []

            if cmd in ("heva", "systeme"):
                return [self._parse_vn_system("{")]
            if cmd == "hoac":
                return [self._parse_vn_system("[")]

            if cmd == "begin":
                env = self._read_braced_text().strip()
                if env == "array":
                    self._read_braced_text()
                rows = self._parse_env_rows(env)
                if env in ("cases", "dcases", "rcases"):
                    m_el = self._build_matrix(rows, jc="left")
                    return [_wrap_fence([m_el], "", "}") if env == "rcases" else _wrap_fence([m_el], "{", "")]
                if env in ("aligned", "align", "align*", "gathered", "gather", "gather*", "split", "eqnarray", "eqnarray*", "array"):
                    return [self._build_matrix(rows, jc="left")]
                env_fences = {
                    "pmatrix": ("(", ")"),
                    "bmatrix": ("[", "]"),
                    "Bmatrix": ("{", "}"),
                    "vmatrix": ("|", "|"),
                    "Vmatrix": ("‖", "‖"),
                }
                m_el = self._build_matrix(rows, jc="center")
                if env in env_fences:
                    b, e = env_fences[env]
                    return [_wrap_fence([m_el], b, e)]
                return [m_el]

            if cmd in ("mathbb", "Bbb"):
                raw = self._read_braced_text().strip()
                out_str = "".join(_BB_LETTERS.get(c, c) for c in raw)
                return [_make_run(out_str, "plain")] if out_str else []

            if cmd in ("mathbf", "boldsymbol", "bm"):
                raw_nodes = self._parse_arg()
                for n in raw_nodes:
                    if n.tag == _m("r"):
                        rpr = n.find(_m("rPr"))
                        if rpr is None:
                            rpr = etree.Element(_m("rPr"))
                            n.insert(0, rpr)
                        if rpr.find(_m("sty")) is None:
                            _m_prop(rpr, "sty", "b")
                return raw_nodes

            if cmd in ("mathrm", "operatorname", "mathit", "mathcal", "mathscr", "mathfrak"):
                raw = self._read_braced_text()
                style = "math" if cmd == "mathit" else "plain"
                return [_make_run(raw, style)] if raw else []

            if cmd in _ACCENT_CMDS:
                return [_wrap_acc(self._parse_arg(), _ACCENT_CMDS[cmd])]

            if cmd in _ARC_CMDS:
                return [_wrap_group_chr(self._parse_arg(), "\u23DC", "top")]

            if cmd in _BAR_CMDS:
                return [_wrap_bar(self._parse_arg(), _BAR_CMDS[cmd])]

            if cmd in ("overbrace", "underbrace"):
                body = self._parse_arg()
                is_top = cmd == "overbrace"
                gc = _wrap_group_chr(body, "⏞" if is_top else "⏟", "top" if is_top else "bot")
                if is_top and self.peek() and self.peek()[0] == "^":
                    self.next()
                    lbl = self._parse_arg()
                    lu = etree.Element(_m("limUpp"))
                    lu.append(_wrap_e([gc]))
                    lu.append(_wrap_tag("lim", lbl))
                    return [lu]
                if not is_top and self.peek() and self.peek()[0] == "_":
                    self.next()
                    lbl = self._parse_arg()
                    ll = etree.Element(_m("limLow"))
                    ll.append(_wrap_e([gc]))
                    ll.append(_wrap_tag("lim", lbl))
                    return [ll]
                return [gc]

            if cmd in ("overset", "stackrel"):
                top_arg = self._parse_arg()
                base_arg = self._parse_arg()
                top_txt = "".join(t.text or "" for el in top_arg for t in el.iter(_m("t"))).strip()
                if top_txt in ("⌢", "⌒", "\u2322", "\u23DC"):
                    return [_wrap_group_chr(base_arg, "\u23DC", "top")]
                lu = etree.Element(_m("limUpp"))
                lu.append(_wrap_e(base_arg))
                lu.append(_wrap_tag("lim", top_arg))
                return [lu]

            if cmd == "underset":
                bot_arg = self._parse_arg()
                base_arg = self._parse_arg()
                ll = etree.Element(_m("limLow"))
                ll.append(_wrap_e(base_arg))
                ll.append(_wrap_tag("lim", bot_arg))
                return [ll]

            if cmd == "boxed":
                bb = etree.Element(_m("borderBox"))
                bb.append(_wrap_e(self._parse_arg()))
                return [bb]

            if cmd == "pmod":
                inner = self._parse_arg()
                return [_wrap_fence([_make_run("mod ", "plain")] + inner, "(", ")")]

            if cmd in ("frown", "smallfrown"):
                return [_make_run("⌢", "plain")]

            if cmd in _BIGOPS:
                op_chr, lim_loc = _BIGOPS[cmd]
                sub_nodes, sup_nodes = self._consume_scripts()
                nary = etree.Element(_m("nary"))
                npr = etree.SubElement(nary, _m("naryPr"))
                _m_prop(npr, "chr", op_chr)
                _m_prop(npr, "limLoc", lim_loc)
                if not sub_nodes:
                    _m_prop(npr, "subHide", "1")
                if not sup_nodes:
                    _m_prop(npr, "supHide", "1")
                nary.append(_wrap_tag("sub", sub_nodes or []))
                nary.append(_wrap_tag("sup", sup_nodes or []))
                nary.append(_wrap_e([]))
                return [nary]

            if cmd == "lim":
                sub_nodes, sup_nodes = self._consume_scripts()
                cur: etree._Element = _make_run("lim", "plain")
                if sub_nodes:
                    ll = etree.Element(_m("limLow"))
                    ll.append(_wrap_e([cur]))
                    ll.append(_wrap_tag("lim", sub_nodes))
                    cur = ll
                if sup_nodes:
                    lu = etree.Element(_m("limUpp"))
                    lu.append(_wrap_e([cur]))
                    lu.append(_wrap_tag("lim", sup_nodes))
                    cur = lu
                return [cur]

            if cmd in _KNOWN_FUNCS:
                return [_make_run(cmd, "plain")]

            if cmd in _LATEX_SYMBOLS:
                sym, st = _LATEX_SYMBOLS[cmd]
                return [_make_run(sym, st)] if sym else []

            return [_make_run(cmd, "plain")]

        return []

    def _consume_scripts(self) -> tuple[list[etree._Element] | None, list[etree._Element] | None]:
        sub_nodes: list[etree._Element] | None = None
        sup_nodes: list[etree._Element] | None = None
        while self.pos < self.n:
            t = self.peek()
            if not t:
                break
            if t[0] == "_" and sub_nodes is None:
                self.next()
                sub_nodes = self._parse_arg()
            elif t[0] == "^" and sup_nodes is None:
                self.next()
                sup_nodes = self._parse_arg()
            else:
                break
        return sub_nodes, sup_nodes

    def _has_closing_pipe(self, stop_kinds: set[str], stop_cmds: set[str], stop_tokens: set) -> bool:
        depth = 0
        pipe_count = 0
        k = self.pos
        while k < self.n:
            tk = self.toks[k]
            if tk[0] == "{":
                depth += 1
            elif tk[0] == "}":
                if depth == 0:
                    break
                depth -= 1
            elif depth == 0:
                if tk[0] in stop_kinds or tk in stop_tokens:
                    break
                if tk[0] == "CMD" and tk[1] in stop_cmds:
                    break
                if tk == ("CHAR", "|"):
                    pipe_count += 1
            k += 1
        return pipe_count >= 1 and (pipe_count % 2 == 1)

    def _has_matching_close(
        self, open_ch: str, close_ch: str, stop_kinds: set[str], stop_cmds: set[str], stop_tokens: set
    ) -> bool:
        depth_b = 0
        depth_p = 1
        k = self.pos
        while k < self.n:
            tk = self.toks[k]
            if tk[0] == "{":
                depth_b += 1
            elif tk[0] == "}":
                if depth_b == 0:
                    return False
                depth_b -= 1
            elif depth_b == 0:
                if tk[0] in stop_kinds or tk in stop_tokens:
                    return False
                if tk[0] == "CMD" and tk[1] in stop_cmds:
                    return False
                if tk == ("CHAR", open_ch):
                    depth_p += 1
                elif tk == ("CHAR", close_ch):
                    depth_p -= 1
                    if depth_p == 0:
                        return True
            k += 1
        return False

    def parse_seq(
        self,
        stop_kinds: set[str] | None = None,
        stop_cmds: set[str] | None = None,
        stop_tokens: set[tuple[str, str]] | None = None,
    ) -> list[etree._Element]:
        stop_kinds = stop_kinds or set()
        stop_cmds = stop_cmds or set()
        stop_tokens = stop_tokens or set()
        out: list[etree._Element] = []

        while self.pos < self.n:
            t = self.peek()
            if not t:
                break
            if t[0] in stop_kinds or t in stop_tokens:
                break
            if t[0] == "CMD" and t[1] in stop_cmds:
                break

            if t == ("CMD", "over"):
                self.next()
                den = self.parse_seq(stop_kinds=stop_kinds, stop_cmds=stop_cmds, stop_tokens=stop_tokens)
                f = etree.Element(_m("f"))
                f.append(_wrap_tag("num", out))
                f.append(_wrap_tag("den", den))
                return [f]

            if t == ("CHAR", "("):
                self.next()
                if self._has_matching_close("(", ")", stop_kinds, stop_cmds, stop_tokens):
                    inner = self.parse_seq(
                        stop_kinds=stop_kinds,
                        stop_cmds=stop_cmds,
                        stop_tokens=stop_tokens | {("CHAR", ")")},
                    )
                    if self.peek() == ("CHAR", ")"):
                        self.next()
                    atom_nodes = [_wrap_fence(inner, "(", ")")]
                else:
                    atom_nodes = [_make_run("(", "plain")]
            elif t == ("CHAR", "|"):
                self.next()
                if self._has_closing_pipe(stop_kinds, stop_cmds, stop_tokens):
                    inner = self.parse_seq(
                        stop_kinds=stop_kinds,
                        stop_cmds=stop_cmds,
                        stop_tokens=stop_tokens | {("CHAR", "|")},
                    )
                    if self.peek() == ("CHAR", "|"):
                        self.next()
                    atom_nodes = [_wrap_fence(inner, "|", "|")]
                else:
                    atom_nodes = [_make_run("|", "plain")]
            elif t[0] in ("^", "_"):
                sub_nodes, sup_nodes = self._consume_scripts()
                base = out.pop() if out else _make_run("", "math")
                out.append(self._attach_scripts(base, sub_nodes, sup_nodes))
                continue
            else:
                atom_nodes = self._parse_atom()

            if not atom_nodes:
                continue

            primes = ""
            while self.peek() == ("CHAR", "'"):
                self.next()
                primes += "′"

            sub_nodes, sup_nodes = self._consume_scripts()
            if primes and not sub_nodes and not sup_nodes:
                out.extend(atom_nodes)
                out.append(_make_run(primes, "plain"))
            elif sub_nodes or sup_nodes:
                is_degree_sup = (
                    not primes
                    and not sub_nodes
                    and sup_nodes is not None
                    and len(sup_nodes) == 1
                    and sup_nodes[0].tag == _m("r")
                    and sup_nodes[0].find(_m("t")) is not None
                    and sup_nodes[0].find(_m("t")).text == "°"
                )
                if is_degree_sup:
                    out.extend(atom_nodes)
                    out.append(_make_run("°", "plain"))
                else:
                    if len(atom_nodes) > 1:
                        out.extend(atom_nodes[:-1])
                    base = atom_nodes[-1]
                    if primes:
                        out.append(base)
                        out.append(self._attach_scripts(_make_run(primes, "plain"), sub_nodes, sup_nodes))
                    else:
                        out.append(self._attach_scripts(base, sub_nodes, sup_nodes))
            else:
                out.extend(atom_nodes)

        return out

    @staticmethod
    def _attach_scripts(
        base: etree._Element,
        sub_nodes: list[etree._Element] | None,
        sup_nodes: list[etree._Element] | None,
    ) -> etree._Element:
        if sub_nodes and sup_nodes:
            el = etree.Element(_m("sSubSup"))
            el.append(_wrap_e([base]))
            el.append(_wrap_tag("sub", sub_nodes))
            el.append(_wrap_tag("sup", sup_nodes))
            return el
        if sup_nodes:
            el = etree.Element(_m("sSup"))
            el.append(_wrap_e([base]))
            el.append(_wrap_tag("sup", sup_nodes))
            return el
        if sub_nodes:
            el = etree.Element(_m("sSub"))
            el.append(_wrap_e([base]))
            el.append(_wrap_tag("sub", sub_nodes))
            return el
        return base


def _merge_adjacent_runs(parent: etree._Element) -> None:
    """Gop cac <m:r> lien ke cung style de XML gon va Word hien thi muot."""
    for child in list(parent):
        _merge_adjacent_runs(child)

    def _run_sig(r: etree._Element) -> str | None:
        if r.tag != _m("r"):
            return None
        t = r.find(_m("t"))
        if t is None:
            return None
        rpr = r.find(_m("rPr"))
        if rpr is None:
            return "math"
        return etree.tostring(rpr, encoding="unicode")

    kids = list(parent)
    i = 0
    while i + 1 < len(kids):
        s1 = _run_sig(kids[i])
        s2 = _run_sig(kids[i + 1])
        if s1 is not None and s1 == s2:
            t1 = kids[i].find(_m("t"))
            t2 = kids[i + 1].find(_m("t"))
            merged = (t1.text or "") + (t2.text or "")
            t1.text = merged
            if merged and (merged[0].isspace() or merged[-1].isspace() or "  " in merged):
                t1.set(XML_SPACE, "preserve")
            parent.remove(kids[i + 1])
            kids.pop(i + 1)
        else:
            i += 1


def apply_omml_font_size(omath: etree._Element, font_pt: float | None) -> None:
    """Gan tuong minh <w:sz> va <w:szCs> cho moi <m:r> trong <m:oMath> de Word hien thi deu co chu."""
    if not font_pt or font_pt <= 0:
        return
    hp = str(int(round(float(font_pt) * 2)))
    for r in omath.iter(_m("r")):
        wrpr = r.find(_w("rPr"))
        if wrpr is None:
            wrpr = etree.Element(_w("rPr"))
            mrpr = r.find(_m("rPr"))
            r.insert(1 if mrpr is not None else 0, wrpr)
        rfonts = wrpr.find(_w("rFonts"))
        if rfonts is None:
            rfonts = etree.SubElement(wrpr, _w("rFonts"))
            rfonts.set(_w("ascii"), "Cambria Math")
            rfonts.set(_w("hAnsi"), "Cambria Math")
            rfonts.set(_w("cs"), "Cambria Math")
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


def _detect_para_pt(para: etree._Element | None, run_rpr: etree._Element | None, default_pt: float) -> float:
    pt = _extract_sz_pt(run_rpr)
    if pt:
        return pt
    if para is not None:
        ppr = para.find(_w("pPr"))
        if ppr is not None:
            pt = _extract_sz_pt(ppr.find(_w("rPr")))
            if pt:
                return pt
        for r in para.findall(_w("r")):
            pt = _extract_sz_pt(r.find(_w("rPr")))
            if pt:
                return pt
    return default_pt


def latex_to_omml(latex_str: str, font_pt: float | None = None) -> etree._Element:
    """Chuyen chuoi cong thuc LaTeX thanh <m:oMath> chuan Word."""
    cleaned = latex_str.strip()
    if not cleaned:
        raise ValueError("Cong thuc LaTeX rong")
    tokens = _tokenize_latex(cleaned)
    parser = _LatexParser(tokens)
    nodes = parser.parse_seq()
    if not nodes:
        raise ValueError("Khong phan tich duoc cong thuc LaTeX")
    omath = etree.Element(_m("oMath"), nsmap={"m": M_NS, "w": W_NS})
    for n in nodes:
        omath.append(n)
    _merge_adjacent_runs(omath)
    apply_omml_font_size(omath, font_pt)
    return omath


# ══════════════════════════════════════════════════════════════════════════════
# 3. CHUYEN OMML (<m:oMath>) -> MA LATEX SACH DEP
# ══════════════════════════════════════════════════════════════════════════════

_UNICODE_TO_LATEX = {
    "α": r"\alpha", "β": r"\beta", "γ": r"\gamma", "δ": r"\delta", "ε": r"\varepsilon", "ϵ": r"\varepsilon",
    "ζ": r"\zeta", "η": r"\eta", "θ": r"\theta", "ι": r"\iota", "κ": r"\kappa", "λ": r"\lambda",
    "μ": r"\mu", "ν": r"\nu", "ξ": r"\xi", "π": r"\pi", "ρ": r"\rho", "σ": r"\sigma",
    "τ": r"\tau", "υ": r"\upsilon", "φ": r"\varphi", "ϕ": r"\varphi", "χ": r"\chi", "ψ": r"\psi", "ω": r"\omega",
    "Γ": r"\Gamma", "Δ": r"\Delta", "∆": r"\Delta", "Θ": r"\Theta", "Λ": r"\Lambda",
    "Ξ": r"\Xi", "Π": r"\Pi", "Σ": r"\Sigma", "Φ": r"\Phi", "Ψ": r"\Psi", "Ω": r"\Omega",
    "−": "-", "–": "-", "—": "-",
    "±": r"\pm", "∓": r"\mp", "×": r"\times", "÷": r"\div", "⋅": r"\cdot", "·": r"\cdot",
    "≤": r"\le", "≥": r"\ge", "≠": r"\ne", "≈": r"\approx", "≡": r"\equiv",
    "≅": r"\cong", "∼": r"\sim", "∽": r"\sim", "∝": r"\propto",
    "⇒": r"\Rightarrow", "⇐": r"\Leftarrow", "⇔": r"\Leftrightarrow",
    "→": r"\to", "←": r"\leftarrow", "↔": r"\leftrightarrow", "↦": r"\mapsto",
    "∈": r"\in", "∉": r"\notin", "⊂": r"\subset", "⊆": r"\subseteq",
    "⊃": r"\supset", "⊇": r"\supseteq", "⊄": r"\not\subset",
    "∪": r"\cup", "∩": r"\cap", "∅": r"\emptyset",
    "∀": r"\forall", "∃": r"\exists", "∧": r"\wedge", "∨": r"\vee", "¬": r"\neg",
    "⊥": r"\perp", "∥": r"\parallel", "∠": r"\angle", "△": r"\triangle",
    "∞": r"\infty", "∂": r"\partial", "∇": r"\nabla",
    "⋯": r"\cdots", "…": r"\ldots", "⋮": r"\vdots", "⋱": r"\ddots",
    "°": r"^\circ", "∘": r"^\circ",
    "′": "'", "″": "''", "‴": "'" * 3, "’": "'",
    "ℕ": r"\mathbb{N}", "ℤ": r"\mathbb{Z}", "ℚ": r"\mathbb{Q}", "ℝ": r"\mathbb{R}", "ℂ": r"\mathbb{C}",
    "∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∬": r"\iint", "∭": r"\iiint", "∮": r"\oint",
    "⋃": r"\bigcup", "⋂": r"\bigcap",
    "%": r"\%",
    "\u2003": r"\quad", "\u2002": r"\enspace", "\u2005": r"\;", "\u2009": r"\,",
}

_DELIM_TO_LATEX = {
    "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", "‖": r"\|",
    "{": r"\{", "}": r"\}", "⟨": r"\langle", "⟩": r"\rangle",
    "⌊": r"\lfloor", "⌋": r"\rfloor", "⌈": r"\lceil", "⌉": r"\rceil",
    "": ".",
}

_INVISIBLE_CHARS = {"\u200b", "\u2061", "\u2062", "\u2063", "\u2064"}


def _join_latex(parts: list[str]) -> str:
    """Noi cac doan LaTeX, tu them dau cach khi 1 lenh \\cmd dung ngay truoc chu cai ASCII."""
    out = ""
    for p in parts:
        if not p:
            continue
        if out and p[0].isalpha():
            if re.search(r"\\[A-Za-z]+$", out):
                out += " "
        out += p
    return out


def _brace_if_needed(s: str) -> str:
    s = s.strip()
    if not s:
        return "{}"
    if len(s) == 1 and s.isalnum():
        return s
    return "{" + s + "}"


def _prop_val(node: etree._Element, pr: str, name: str, default: str | None = None) -> str | None:
    el = node.find(f"{_m(pr)}/{_m(name)}")
    if el is None:
        return default
    return el.get(_m("val"), "")


def _prop_on(val: str | None) -> bool:
    return val is not None and val not in ("0", "off", "false")


def _encode_math_text(txt: str) -> str:
    txt = "".join(c for c in txt if c not in _INVISIBLE_CHARS)
    txt = "".join(unicodedata.normalize("NFKC", c) if 0x1D400 <= ord(c) <= 0x1D7FF else c for c in txt)
    parts: list[str] = []
    i = 0
    n = len(txt)
    while i < n:
        ch = txt[i]
        if ch in _UNICODE_TO_LATEX:
            parts.append(_UNICODE_TO_LATEX[ch])
            i += 1
            continue
        if ord(ch) > 127 and ch.isalpha() and not ("\u0370" <= ch <= "\u03FF"):
            j = i
            while j < n and (txt[j].isalpha() or txt[j] == " ") and txt[j] not in _UNICODE_TO_LATEX:
                j += 1
            word = txt[i:j].rstrip()
            if word:
                parts.append(r"\text{" + word + "}")
                i += len(word)
                continue
        if ch == "{":
            parts.append(r"\{")
        elif ch == "}":
            parts.append(r"\}")
        elif ch == " ":
            j = i
            while j < n and txt[j] == " ":
                j += 1
            cnt = j - i
            if cnt >= 3:
                parts.append(r"\quad ")
            elif cnt == 2:
                parts.append(r"\; ")
            else:
                parts.append(" ")
            i = j
            continue
        else:
            parts.append(ch)
        i += 1
    return _join_latex(parts)


def _is_tall_latex(s: str) -> bool:
    return any(k in s for k in (r"\frac", r"\begin{", r"\sum", r"\prod", r"\int", r"\binom"))


def _omml_children_to_latex(node: etree._Element) -> str:
    return _join_latex([_omml_node_to_latex(ch) for ch in node if isinstance(ch.tag, str)])


def _omml_arg(node: etree._Element, name: str) -> str:
    el = node.find(_m(name))
    return _omml_children_to_latex(el) if el is not None else ""


def _omml_node_to_latex(node: etree._Element) -> str:
    q = etree.QName(node)
    if q.namespace != M_NS:
        if q.localname in ("rPr", "del", "moveFrom"):
            return ""
        return _omml_children_to_latex(node)

    loc = q.localname
    if loc.endswith("Pr") or loc == "phant":
        return ""

    if loc == "r":
        txt = "".join(t.text or "" for t in node if etree.QName(t).localname == "t")
        if not txt:
            return ""
        if _prop_on(_prop_val(node, "rPr", "nor")):
            if txt.strip() == "":
                return r"\quad " if len(txt) >= 3 else " "
            if txt.strip() in ("*", "%", "!", ",", ";", ":", ".", "+", "-", "="):
                return _encode_math_text(txt)
            esc = txt.replace("\\", r"\textbackslash ").replace("{", r"\{").replace("}", r"\}").replace("%", r"\%")
            return r"\text{" + esc + "}"
        if _prop_val(node, "rPr", "scr") == "double-struck":
            return r"\mathbb{" + txt.strip() + "}"
        sty = _prop_val(node, "rPr", "sty")
        if sty in ("b", "bi"):
            return r"\mathbf{" + _encode_math_text(txt) + "}"
        if sty == "p":
            t_strip = txt.strip()
            if t_strip in _KNOWN_FUNCS or t_strip == "lim":
                return "\\" + t_strip
            if any(
                ord(c) > 127 and c.isalpha() and not ("\u0370" <= c <= "\u03FF") and c not in _UNICODE_TO_LATEX
                for c in txt
            ):
                return r"\text{" + txt.replace("%", r"\%") + "}"
        return _encode_math_text(txt)

    if loc == "t":
        return _encode_math_text(node.text or "")

    if loc == "f":
        ftype = _prop_val(node, "fPr", "type", "bar")
        num = _omml_arg(node, "num").strip()
        den = _omml_arg(node, "den").strip()
        if ftype == "lin":
            return f"{num}/{den}"
        if ftype == "noBar":
            return rf"\binom{{{num}}}{{{den}}}"
        return rf"\frac{{{num}}}{{{den}}}"

    if loc == "rad":
        body = _omml_arg(node, "e").strip()
        deg = "" if _prop_on(_prop_val(node, "radPr", "degHide")) else _omml_arg(node, "deg").strip()
        if deg:
            return rf"\sqrt[{deg}]{{{body}}}"
        return rf"\sqrt{{{body}}}"

    if loc == "sSup":
        base = _omml_arg(node, "e").strip()
        sup = _omml_arg(node, "sup").strip()
        if sup in (r"^\circ", "°"):
            return f"{base}^\\circ"
        return f"{base}^{_brace_if_needed(sup)}"

    if loc == "sSub":
        base = _omml_arg(node, "e").strip()
        sub = _omml_arg(node, "sub").strip()
        return f"{base}_{_brace_if_needed(sub)}"

    if loc == "sSubSup":
        base = _omml_arg(node, "e").strip()
        sub = _omml_arg(node, "sub").strip()
        sup = _omml_arg(node, "sup").strip()
        return f"{base}_{_brace_if_needed(sub)}^{_brace_if_needed(sup)}"

    if loc == "sPre":
        base = _omml_arg(node, "e").strip()
        sub = _omml_arg(node, "sub").strip()
        sup = _omml_arg(node, "sup").strip()
        pre = "{}"
        if sub:
            pre += f"_{_brace_if_needed(sub)}"
        if sup:
            pre += f"^{_brace_if_needed(sup)}"
        return f"{pre}{base}"

    if loc == "d":
        beg = _prop_val(node, "dPr", "begChr", "(")
        end = _prop_val(node, "dPr", "endChr", ")")
        sep = _prop_val(node, "dPr", "sepChr", "|")
        e_nodes = node.findall(_m("e"))

        if len(e_nodes) == 1:
            kids = [c for c in e_nodes[0] if isinstance(c.tag, str)]
            if len(kids) == 1 and kids[0].tag in (_m("m"), _m("eqArr")):
                rows_str = _matrix_rows_latex(kids[0])
                if beg == "{" and end == "":
                    return r"\begin{cases} " + rows_str + r" \end{cases}"
                if beg == "[" and end == "":
                    return r"\left[\begin{aligned} " + rows_str + r" \end{aligned}\right."
                env_map = {
                    ("(", ")"): "pmatrix", ("[", "]"): "bmatrix",
                    ("{", "}"): "Bmatrix", ("|", "|"): "vmatrix", ("‖", "‖"): "Vmatrix",
                }
                if (beg, end) in env_map and kids[0].tag == _m("m"):
                    env = env_map[(beg, end)]
                    return rf"\begin{{{env}}} {rows_str} \end{{{env}}}"

        sep_l = _DELIM_TO_LATEX.get(sep or "", sep or "")
        inner = (f" {sep_l} " if sep_l else ", ").join(_omml_children_to_latex(e).strip() for e in e_nodes)
        lb = _DELIM_TO_LATEX.get(beg if beg is not None else "(", beg or "")
        rb = _DELIM_TO_LATEX.get(end if end is not None else ")", end or "")
        if beg == "" and end == "":
            return inner
        if _is_tall_latex(inner) or beg == "" or end == "" or beg in "⟨⌊⌈‖" or end in "⟩⌋⌉‖":
            return rf"\left{lb} {inner} \right{rb}"
        return _join_latex([lb, inner, rb])

    if loc == "m":
        return r"\begin{matrix} " + _matrix_rows_latex(node) + r" \end{matrix}"

    if loc == "eqArr":
        return r"\begin{aligned} " + _matrix_rows_latex(node) + r" \end{aligned}"

    if loc == "func":
        fname = _omml_arg(node, "fName").strip()
        arg = _omml_arg(node, "e").strip()
        if fname in _KNOWN_FUNCS:
            fname = "\\" + fname
        return _join_latex([fname, arg])

    if loc == "nary":
        op = _prop_val(node, "naryPr", "chr", "∫") or "∫"
        op_l = _UNICODE_TO_LATEX.get(op, op)
        lo = "" if _prop_on(_prop_val(node, "naryPr", "subHide")) else _omml_arg(node, "sub").strip()
        up = "" if _prop_on(_prop_val(node, "naryPr", "supHide")) else _omml_arg(node, "sup").strip()
        body = _omml_arg(node, "e").strip()
        res = op_l
        if lo:
            res += f"_{_brace_if_needed(lo)}"
        if up:
            res += f"^{_brace_if_needed(up)}"
        return _join_latex([res, body])

    if loc in ("limLow", "limUpp"):
        base = _omml_arg(node, "e").strip()
        lim = _omml_arg(node, "lim").strip()
        if loc == "limLow":
            if base in ("lim", r"\lim"):
                return rf"\lim_{{{lim}}}"
            return rf"\underset{{{lim}}}{{{base}}}"
        return rf"\overset{{{lim}}}{{{base}}}"

    if loc == "acc":
        ch = _prop_val(node, "accPr", "chr", "\u0302") or "\u0302"
        body = _omml_arg(node, "e").strip()
        wide = len(body) > 1 and not body.startswith("\\")
        if ch in ("\u0302", "^", "ˆ"):
            return rf"\widehat{{{body}}}" if wide else rf"\hat{{{body}}}"
        if ch in ("\u0303", "~"):
            return rf"\widetilde{{{body}}}" if wide else rf"\tilde{{{body}}}"
        if ch in ("\u20d7", "→", "\u20d1"):
            return rf"\overrightarrow{{{body}}}" if wide else rf"\vec{{{body}}}"
        if ch in ("\u0304", "\u0305", "¯", "ˉ"):
            return rf"\overline{{{body}}}" if wide else rf"\bar{{{body}}}"
        if ch == "\u0307":
            return rf"\dot{{{body}}}"
        if ch == "\u0308":
            return rf"\ddot{{{body}}}"
        if ch in ("\u0311", "\u23dc", "⌒", "⌢", "\u0361"):
            return rf"\overparen{{{body}}}"
        return rf"\hat{{{body}}}"

    if loc == "bar":
        pos = _prop_val(node, "barPr", "pos", "bot")
        body = _omml_arg(node, "e").strip()
        if pos == "bot":
            return rf"\underline{{{body}}}"
        return rf"\overline{{{body}}}" if len(body) > 1 else rf"\bar{{{body}}}"

    if loc == "groupChr":
        ch = _prop_val(node, "groupChrPr", "chr", "\u23df") or "\u23df"
        body = _omml_arg(node, "e").strip()
        if ch in ("\u23dc", "\u0311", "⌒", "⌢", "\u0361"):
            return rf"\overparen{{{body}}}"
        if ch in ("⏞", "\u23de"):
            return rf"\overbrace{{{body}}}"
        return rf"\underbrace{{{body}}}"

    if loc == "borderBox":
        return rf"\boxed{{{_omml_arg(node, 'e').strip()}}}"

    return _omml_children_to_latex(node)


def _matrix_rows_latex(node: etree._Element) -> str:
    if node.tag == _m("eqArr"):
        return r" \\ ".join(_omml_children_to_latex(e).strip() for e in node.findall(_m("e")))
    row_strs = []
    for mr in node.findall(_m("mr")):
        cells = [_omml_children_to_latex(e).strip() for e in mr.findall(_m("e"))]
        row_strs.append(" & ".join(cells))
    return r" \\ ".join(row_strs)


def omml_to_latex(omath: etree._Element) -> str:
    """Chuyen <m:oMath> thanh chuoi LaTeX gon sach."""
    raw = _omml_children_to_latex(omath).strip()
    raw = re.sub(r"[ \t]{2,}", " ", raw)
    return raw


# ══════════════════════════════════════════════════════════════════════════════
# 4. TIM & THAY THE LATEX TRONG FILE .DOCX (<w:p>)
# ══════════════════════════════════════════════════════════════════════════════

_ENV_MATH_RE = re.compile(
    r"\\begin\{(equation\*?|align\*?|gather\*?|multline\*?)\}(.*?)\\end\{\1\}",
    re.DOTALL,
)

_MATH_HINT_RE = re.compile(
    r"(\\[A-Za-z]+|[\^_={}|<>≤≥≠±∓×÷⋅⇒⇔∈∉∞√°′α-ωΑ-ΩΔℕℤℚℝℂ]|(?<![A-Za-z])[A-Za-z](?![A-Za-z]))"
)


def _looks_like_math_inline(inner: str) -> bool:
    """Phan biet cong thuc $...$ voi ky hieu tien te ($50 ... $100)."""
    s = inner.strip()
    if not s:
        return False
    if re.search(r"(\\[A-Za-z]+|[\^_=<>≤≥≠±∓×÷⋅⇒⇔∈∉∞√°′α-ωΑ-ΩΔℕℤℚℝℂ]|[\+\-\*/]\s*[A-Za-z0-9\\(\[])", s):
        return True
    if re.match(r"^\d[\d.,]*\s+[A-Za-zÀ-ỹ]{2,}", s):
        return False
    # Danh sach so / toa do / day ti le: $3;4;5$, $1, 2, 3$, $(2; -3)$
    if re.fullmatch(r"[\d.,;:\s()\[\]+\-−]+", s):
        return True
    # Ten diem / doan thang / goc / tam giac hinh hoc: $ABC$, $AB, AC, BC$, $Ax$, $CAx$, $Oxyz$, $A'B'C'$
    if re.fullmatch(r"[A-Za-z0-9'′]+(?:[,;.]\s*[A-Za-z0-9'′]+)*", s) and len(s) <= 32:
        tokens = re.split(r"[,;.]\s*", s)
        if all(len(t) <= 6 for t in tokens):
            return True
    if len(re.findall(r"[A-Za-zÀ-ỹ]{3,}", s)) >= 3:
        return False
    return bool(_MATH_HINT_RE.search(s) or re.fullmatch(r"[\d.,]+", s))


def find_latex_spans(text: str) -> list[tuple[int, int, str, bool]]:
    """Tra ve danh sach (start, end, latex_body, is_display) khong chong lan trong 1 doan van ban."""
    spans: list[tuple[int, int, str, bool]] = []
    n = len(text)
    i = 0
    while i < n:
        if text[i] == "\\" and i + 1 < n and text[i + 1] == "$":
            i += 2
            continue

        if text.startswith("\\begin{", i):
            m = _ENV_MATH_RE.match(text, i)
            if m:
                env = m.group(1)
                body = m.group(2).strip()
                if env.startswith("align") or env.startswith("gather"):
                    body = rf"\begin{{aligned}}{body}\end{{aligned}}"
                spans.append((m.start(), m.end(), body, True))
                i = m.end()
                continue

        if text.startswith("\\[", i):
            end = text.find("\\]", i + 2)
            if end != -1:
                body = text[i + 2 : end].strip()
                if body:
                    spans.append((i, end + 2, body, True))
                i = end + 2
                continue

        if text.startswith("\\(", i):
            end = text.find("\\)", i + 2)
            if end != -1:
                body = text[i + 2 : end].strip()
                if body:
                    spans.append((i, end + 2, body, False))
                i = end + 2
                continue

        if text.startswith("$$", i):
            end = text.find("$$", i + 2)
            if end != -1:
                body = text[i + 2 : end].strip()
                if body:
                    spans.append((i, end + 2, body, True))
                i = end + 2
                continue

        if text[i] == "$":
            j = i + 1
            end = -1
            while j < n:
                if text[j] == "\\" and j + 1 < n:
                    j += 2
                    continue
                if text[j] == "$":
                    end = j
                    break
                j += 1
            if end != -1:
                body = text[i + 1 : end]
                if _looks_like_math_inline(body):
                    spans.append((i, end + 1, body.strip(), False))
                    i = end + 1
                    continue
        i += 1
    return spans


def _is_pure_text_run(el: etree._Element) -> bool:
    if el.tag != _w("r"):
        return False
    has_t = False
    for ch in el:
        if ch.tag == _w("rPr"):
            continue
        if ch.tag == _w("t"):
            has_t = True
            continue
        return False
    return has_t


def _run_text(r: etree._Element) -> str:
    return "".join(ch.text or "" for ch in r if ch.tag == _w("t"))


def _make_word_text_run(text: str, rpr_template: etree._Element | None) -> etree._Element:
    r = etree.Element(_w("r"))
    if rpr_template is not None:
        r.append(copy.deepcopy(rpr_template))
    t = etree.SubElement(r, _w("t"))
    if text and (text[0].isspace() or text[-1].isspace() or "  " in text):
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def _build_text_runs_slice(
    full_text: str,
    char_rpr: list[etree._Element | None],
    start: int,
    end: int,
) -> list[etree._Element]:
    if start >= end:
        return []
    runs: list[etree._Element] = []
    cur_rpr = char_rpr[start]
    cur_start = start
    for idx in range(start + 1, end):
        if char_rpr[idx] is not cur_rpr:
            runs.append(_make_word_text_run(full_text[cur_start:idx], cur_rpr))
            cur_rpr = char_rpr[idx]
            cur_start = idx
    runs.append(_make_word_text_run(full_text[cur_start:end], cur_rpr))
    return runs


def count_latex_in_root(root: etree._Element) -> int:
    total = 0
    for p in root.iter(_w("p")):
        seg_texts: list[str] = []
        for ch in p:
            if ch.tag == _w("proofErr"):
                continue
            if _is_pure_text_run(ch):
                seg_texts.append(_run_text(ch))
            else:
                if seg_texts:
                    total += len(find_latex_spans("".join(seg_texts)))
                    seg_texts = []
        if seg_texts:
            total += len(find_latex_spans("".join(seg_texts)))
    return total


def convert_latex_docx_to_omml(input_path: Path, output_path: Path, font_pt: float | None = None) -> dict:
    """Quet toan bo ma LaTeX ($...$, $$...$$, \\(...\\), \\[...\\]) trong .docx va doi thanh Word Equation (<m:oMath>)."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    default_pt = _detect_doc_default_pt(entries, parser)
    stats = {"latex_before": 0, "omml_added": 0, "errors": 0, "messages": []}

    for xml_name in list(entries):
        if not TARGET_XML_RE.match(xml_name):
            continue
        try:
            root = etree.fromstring(entries[xml_name], parser=parser)
        except etree.XMLSyntaxError:
            continue

        changed = False
        for p in root.iter(_w("p")):
            children = list(p)
            segments: list[list[etree._Element]] = []
            cur_seg: list[etree._Element] = []
            for ch in children:
                if _is_pure_text_run(ch):
                    cur_seg.append(ch)
                elif ch.tag == _w("proofErr") and cur_seg:
                    cur_seg.append(ch)
                else:
                    if cur_seg:
                        segments.append(cur_seg)
                        cur_seg = []
            if cur_seg:
                segments.append(cur_seg)

            if not segments:
                continue

            non_pr_count = sum(
                1 for c in children
                if c.tag not in (_w("pPr"), _w("proofErr"), _w("bookmarkStart"), _w("bookmarkEnd"))
            )

            for seg in segments:
                while seg and seg[-1].tag == _w("proofErr"):
                    seg.pop()
                if not seg:
                    continue

                text_parts: list[str] = []
                char_rpr: list[etree._Element | None] = []
                for el in seg:
                    if el.tag == _w("r"):
                        rpr = el.find(_w("rPr"))
                        txt = _run_text(el)
                        text_parts.append(txt)
                        char_rpr.extend([rpr] * len(txt))

                full_text = "".join(text_parts)
                spans = find_latex_spans(full_text)
                if not spans:
                    continue

                only_single_display = (
                    len(spans) == 1
                    and spans[0][3]
                    and len(segments) == 1
                    and non_pr_count == sum(1 for el in seg if el.tag == _w("r"))
                    and full_text[: spans[0][0]].strip() == ""
                    and full_text[spans[0][1] :].strip() == ""
                )

                new_nodes: list[etree._Element] = []
                cursor = 0
                seg_changed = False
                for st, en, body, is_disp in spans:
                    stats["latex_before"] += 1
                    if st > cursor:
                        new_nodes.extend(_build_text_runs_slice(full_text, char_rpr, cursor, st))
                    try:
                        run_rpr = char_rpr[st] if st < len(char_rpr) else None
                        eq_pt = float(font_pt) if font_pt else _detect_para_pt(p, run_rpr, default_pt)
                        omath = latex_to_omml(body, font_pt=eq_pt)
                        if only_single_display:
                            omp = etree.Element(_m("oMathPara"), nsmap={"m": M_NS, "w": W_NS})
                            omp.append(omath)
                            new_nodes.append(omp)
                        else:
                            new_nodes.append(omath)
                        stats["omml_added"] += 1
                        seg_changed = True
                    except Exception as exc:
                        stats["errors"] += 1
                        if len(stats["messages"]) < 10:
                            stats["messages"].append(f"LaTeX #{stats['latex_before']}: {exc}")
                        new_nodes.extend(_build_text_runs_slice(full_text, char_rpr, st, en))
                    cursor = en

                if seg_changed:
                    if cursor < len(full_text):
                        new_nodes.extend(_build_text_runs_slice(full_text, char_rpr, cursor, len(full_text)))
                    ins_idx = p.index(seg[0])
                    for el in seg:
                        p.remove(el)
                    for off, n in enumerate(new_nodes):
                        p.insert(ins_idx + off, n)
                    changed = True

        if changed:
            entries[xml_name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    return stats


def _in_fallback(elem: etree._Element) -> bool:
    return any(a.tag == f"{{{MC_NS}}}Fallback" for a in elem.iterancestors())


def _default_latex_rpr(para: etree._Element | None) -> etree._Element:
    if para is not None:
        ppr = para.find(_w("pPr"))
        if ppr is not None:
            prpr = ppr.find(_w("rPr"))
            if prpr is not None:
                return copy.deepcopy(prpr)
        for r in para.findall(_w("r")):
            rpr = r.find(_w("rPr"))
            if rpr is not None:
                return copy.deepcopy(rpr)
    rpr = etree.Element(_w("rPr"))
    rf = etree.SubElement(rpr, _w("rFonts"))
    rf.set(_w("ascii"), "Times New Roman")
    rf.set(_w("hAnsi"), "Times New Roman")
    return rpr


def convert_omml_docx_to_latex(input_path: Path, output_path: Path) -> dict:
    """Chuyen toan bo Word Equation (<m:oMath>, <m:oMathPara>) trong .docx sang chuoi LaTeX $...$ / $$...$$."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)
    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    stats = {"omml_before": 0, "latex_added": 0, "errors": 0, "messages": []}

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

        changed = False
        display_paras: list[etree._Element] = []

        for om in equations:
            stats["omml_before"] += 1
            try:
                ltx = omml_to_latex(om)
                if not ltx:
                    continue
                parent = om.getparent()
                is_disp = parent is not None and parent.tag == _m("oMathPara")
                wrapped = f"$${ltx}$$" if is_disp else f"${ltx}$"

                para = parent
                while para is not None and para.tag != _w("p"):
                    para = para.getparent()
                run = _make_word_text_run(wrapped, _default_latex_rpr(para))

                if is_disp and parent not in display_paras:
                    display_paras.append(parent)

                idx = parent.index(om)
                parent.remove(om)
                parent.insert(idx, run)
                stats["latex_added"] += 1
                changed = True
            except Exception as exc:
                stats["errors"] += 1
                if len(stats["messages"]) < 10:
                    stats["messages"].append(f"OMML #{stats['omml_before']}: {exc}")

        for omp in display_paras:
            if any(True for _ in omp.iter(_m("oMath"))):
                continue
            holder = omp.getparent()
            if holder is None:
                continue
            keep = [c for c in omp if c.tag != _m("oMathParaPr")]
            idx = holder.index(omp)
            holder.remove(omp)
            for off, c in enumerate(keep):
                holder.insert(idx + off, c)

        if changed:
            entries[xml_name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)
    return stats
