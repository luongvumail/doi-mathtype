"""Dan trang cong thuc va xuat anh xem truoc WMF (vector) giong cach MathType lam.

Chu va ngoac don dong dung glyph that cua Times New Roman / Symbol (giong MathType 7.4),
cac net phan so, can, ngoac cao la da giac khep kin muot khong gap khuc.
"""
import math
import struct
import unicodedata

import font_metrics as FM

UNITS_PER_PT = 32          # do phan giai toa do trong WMF (khop 2304/72 cua MathType)
AXIS = 0.25                # truc toan hoc chuan MathType 7.4 (96/384 = 0.25 em)

_FACES = {
    # key: (ten font, charset, italic, weight, bang do)
    "R": ("Times New Roman", 0, 0, 400, FM.R),
    "I": ("Times New Roman", 0, 1, 400, FM.I),
    "B": ("Times New Roman", 0, 0, 700, FM.B),
    "BI": ("Times New Roman", 0, 1, 700, FM.BI),
    "S": ("Symbol", 2, 0, 400, FM.S),
    "SI": ("Symbol", 2, 1, 400, FM.S),
    "X": ("MT Extra", 2, 0, 400, {}),
    "E": ("Euclid Math Two", 2, 0, 400, {}),
    "VR": ("Times New Roman", 163, 0, 400, FM.R),   # tieng Viet (cp1258)
    "VI": ("Times New Roman", 163, 1, 400, FM.I),
    "VB": ("Times New Roman", 163, 0, 700, FM.B),
}


class Box:
    __slots__ = ("w", "a", "d", "ops")

    def __init__(self, w=0.0, a=0.0, d=0.0, ops=None):
        self.w, self.a, self.d, self.ops = w, a, d, ops if ops is not None else []

    def put(self, other, x, y):
        """Dat hop con: x tu mep trai, y la duong co so (duong = xuong duoi)."""
        for op in other.ops:
            if op[0] == "t":
                self.ops.append(("t", op[1] + x, op[2] + y) + op[3:])
            else:
                self.ops.append(("p", [(px + x, py + y) for px, py in op[1]]))
        self.a = max(self.a, other.a - y)
        self.d = max(self.d, other.d + y)
        self.w = max(self.w, x + other.w)


def hbox(boxes):
    out = Box()
    x = 0.0
    for b in boxes:
        out.put(b, x, 0)
        x += b.w
    out.w = x
    return out


def space(w):
    return Box(w)


def rect(x0, y0, x1, y1):
    return ("p", [(x0, y0), (x1, y0), (x1, y1), (x0, y1)])


def _intersect(p1, d1, p2, d2):
    """Giao diem 2 duong thang p1 + t*d1 va p2 + s*d2."""
    det = d1[0] * d2[1] - d1[1] * d2[0]
    if abs(det) < 1e-9:
        return ((p1[0] + p2[0]) / 2, (p1[1] + p2[1]) / 2)
    t = ((p2[0] - p1[0]) * d2[1] - (p2[1] - p1[1]) * d2[0]) / det
    return (p1[0] + t * d1[0], p1[1] + t * d1[1])


def _cubic(p0, p1, p2, p3, n=12):
    pts = []
    for k in range(n + 1):
        t = k / n
        mt = 1.0 - t
        x = mt**3 * p0[0] + 3 * mt**2 * t * p1[0] + 3 * mt * t**2 * p2[0] + t**3 * p3[0]
        y = mt**3 * p0[1] + 3 * mt**2 * t * p1[1] + 3 * mt * t**2 * p2[1] + t**3 * p3[1]
        pts.append((x, y))
    return pts


def _ribbon(pts, half_w, taper=0.0):
    """Bien duong cong thanh 1 da giac khep kin muot, co the vuot thon 2 dau."""
    n = len(pts)
    if n < 2:
        return []
    left, right = [], []
    for i, (x, y) in enumerate(pts):
        if i == 0:
            tx, ty = pts[1][0] - x, pts[1][1] - y
        elif i == n - 1:
            tx, ty = x - pts[i - 1][0], y - pts[i - 1][1]
        else:
            tx, ty = pts[i + 1][0] - pts[i - 1][0], pts[i + 1][1] - pts[i - 1][1]
        ln = math.hypot(tx, ty) or 1.0
        nx, ny = -ty / ln, tx / ln
        u = 2.0 * i / (n - 1) - 1.0
        hw = half_w * (1.0 - taper * u * u)
        left.append((x + hw * nx, y + hw * ny))
        right.append((x - hw * nx, y - hw * ny))
    return [("p", left + right[::-1])]


def _curve(n, fx, fy):
    return [(fx(k / n), fy(k / n)) for k in range(n + 1)]


# ── Ky tu ────────────────────────────────────────────────────────────────────
def _cp1258(ch):
    """Tra ve byte cp1258 cua mot ky tu tieng Viet (dang to hop dau), hoac None."""
    try:
        return ch.encode("cp1258")
    except UnicodeEncodeError:
        pass
    parts = unicodedata.normalize("NFD", ch)
    tones = [c for c in parts if c in "\u0300\u0301\u0303\u0309\u0323"]
    base = unicodedata.normalize("NFC", "".join(c for c in parts if c not in tones))
    try:
        return (base + "".join(tones)).encode("cp1258")
    except UnicodeEncodeError:
        return None


def glyph(face, code, size):
    """Mot ky tu. face S/SI/X/E: code la ma font 8-bit; R/I/B: code la ky tu."""
    table = _FACES[face][4]
    if face in ("S", "SI", "X", "E"):
        key, raw = code, bytes([code])
        default = (700, 700, 0)
    else:
        key = ord(code)
        default = (500, 683, 10)
        try:
            raw = code.encode("cp1252")
        except UnicodeEncodeError:
            raw = _cp1258(code)
            face = {"I": "VI", "B": "VB", "BI": "VB"}.get(face, "VR")
            if raw is None:
                raise ValueError(f"khong ve duoc ky tu U+{ord(code):04X}")
    m = table.get(key)
    if m is None and face not in ("S", "SI", "X", "E"):
        base = unicodedata.normalize("NFD", code)[0]
        m = table.get(ord({"đ": "d", "Đ": "D"}.get(base, base)))
        if m and base != code:
            m = (m[0], m[1] + 220, m[2] + (200 if "\u0323" in unicodedata.normalize("NFD", code) else 0))
    adv, asc, desc = m or default
    k = size / 1000.0
    w = adv * k
    return Box(w, max(asc, 0) * k, max(desc, 0) * k, [("t", 0.0, 0.0, face, size, raw, w, 0.0)])


def drawn_symbol(ch, size):
    """Ky hieu khong co trong font Symbol: ve bang da giac lien net sac sao."""
    lw = 0.044 * size
    if ch == "∥":
        b = Box(0.44 * size, 0.70 * size, 0.04 * size)
        for x in (0.14, 0.30):
            b.ops.append(rect(x * size - lw / 2, -0.68 * size, x * size + lw / 2, 0.02 * size))
    elif ch == "△":
        b = Box(0.76 * size, 0.68 * size, 0)
        # 3 canh hinh thang khop goc nhon tuyet doi, khong loi dau
        o0, o1, o2 = (0.05 * size, 0.0), (0.38 * size, -0.66 * size), (0.71 * size, 0.0)
        i0, i1, i2 = (0.13 * size, -lw), (0.38 * size, -0.66 * size + 2.1 * lw), (0.63 * size, -lw)
        b.ops += [
            ("p", [o0, o1, i1, i0]),
            ("p", [o1, o2, i2, i1]),
            ("p", [o2, o0, i0, i2]),
        ]
    elif ch == "⋮":
        b = Box(0.30 * size, 0.66 * size, 0)
        r = 0.046 * size
        for y in (0.08, 0.33, 0.58):
            pts = [(0.15 * size + r * math.cos(2 * math.pi * k / 8),
                    -y * size + r * math.sin(2 * math.pi * k / 8)) for k in range(8)]
            b.ops.append(("p", pts))
    elif ch == "∽":
        b = Box(0.66 * size, 0.45 * size, 0)
        pts = [((0.06 + 0.54 * k / 24) * size, -(AXIS + 0.085 * math.sin(2 * math.pi * k / 24)) * size)
               for k in range(25)]
        b.ops += _ribbon(pts, 0.025 * size, taper=0.35)
    else:
        return None
    return b


def double_struck(letter, size):
    """ℕ ℤ ℚ ℝ ℂ: chu Times them mot net song song, khong can font Euclid Math Two."""
    b = glyph("R", letter, size)
    lines = {"N": (0.19, 0.04, 0.19, 0.60), "R": (0.23, 0.02, 0.23, 0.64),
             "Z": (0.17, 0.03, 0.55, 0.62), "Q": (0.21, 0.16, 0.21, 0.52),
             "C": (0.20, 0.16, 0.20, 0.52)}
    x0, y0, x1, y1 = lines[letter]
    b.ops += _ribbon([(x0 * size, -y0 * size), (x1 * size, -y1 * size)], 0.018 * size)
    return b


# ── Cau truc (hieu chinh theo thong so MathType 7.4) ─────────────────────────
def fraction(num, den, size):
    lw = 0.048 * size
    pad = 0.08 * size          # 8% overhang chuan trong EQN_PREFS cua MathType
    outer = 0.04 * size
    inner = max(num.w, den.w) + 2 * pad
    b = Box()
    axis = -AXIS * size
    b.ops.append(rect(outer, axis - lw / 2, outer + inner, axis + lw / 2))

    num_y = axis - max(0.38 * size, num.d + 0.10 * size)
    den_y = axis + max(1.03 * size, den.a + 0.15 * size)
    b.put(num, outer + (inner - num.w) / 2, num_y)
    b.put(den, outer + (inner - den.w) / 2, den_y)

    b.a = max(b.a, max(num.a, 0.88 * size) - num_y)
    b.d = max(b.d, max(den.d, 0.16 * size) + den_y)
    b.w = inner + 2 * outer
    return b


def root(rad, index, size):
    """Dau can 1 da giac 10 dinh khep kin lien mach (net thanh - net dam kieu TeX/MathType)."""
    t = 0.042 * size           # be day gach ngang tren dau
    u = 0.036 * size           # be day net xien di len (manh)
    d = 0.088 * size           # be day net di xuong (dam)
    ws = 0.032 * size          # be day moc nho ben trai

    rad_a = max(rad.a, 0.68 * size)
    rad_d = max(rad.d, 0.08 * size)
    top = -(rad_a + (0.26 if rad_a < 1.2 * size else 0.24) * size)
    bot = rad_d + 0.16 * size
    h = bot - top
    hook = min(0.76 * size, 0.54 * size + 0.045 * h)

    x0 = 0.0
    if index is not None:
        x0 = max(0.0, index.w - 0.24 * size)

    y_knee = bot - min(0.44 * h, 0.48 * size)
    x_bot = x0 + 0.34 * size
    x_top = x0 + hook
    pad_l, pad_r = 0.08 * size, 0.09 * size
    bar_end = x_top + pad_l + rad.w + pad_r

    # 1. Net manh di len (up_left qua T_left; up_right dich phai 1 doan u)
    dx_u, dy_u = x_top - x_bot, top - bot
    ln_u = math.hypot(dx_u, dy_u) or 1.0
    ux, uy = dx_u / ln_u, dy_u / ln_u
    nx_r, ny_r = -uy, ux       # phap tuyen huong phai/duoi
    t_left = (x_top, top)
    ur0 = (x_top + u * nx_r, top + u * ny_r)
    t_right = (ur0[0] + (top + t - ur0[1]) / uy * ux, top + t)
    b_out = (ur0[0] + (bot - ur0[1]) / uy * ux, bot)

    # 2. Net dam di xuong (down_left tu K_bot -> B_out; down_right dich phai 1 doan d)
    k_bot = (x0 + 0.12 * size, y_knee + 0.04 * size)
    dx_d, dy_d = b_out[0] - k_bot[0], b_out[1] - k_bot[1]
    ln_d = math.hypot(dx_d, dy_d) or 1.0
    dux, duy = dx_d / ln_d, dy_d / ln_d
    nd_x, nd_y = duy, -dux     # phap tuyen huong phai/tren
    k_top = (k_bot[0] + d * nd_x, k_bot[1] + d * nd_y)
    b_in = _intersect(k_top, (dux, duy), t_left, (ux, uy))
    if not (y_knee < b_in[1] < bot):
        b_in = (b_out[0] - u, bot - 0.18 * size)

    # 3. Moc nho ben trai (S_top -> K_top, canh duoi song song cach ws)
    s_top = (x0 + 0.02 * size, y_knee + 0.10 * size)
    sx, sy = k_top[0] - s_top[0], k_top[1] - s_top[1]
    ln_s = math.hypot(sx, sy) or 1.0
    sux, suy = sx / ln_s, sy / ln_s
    ns_x, ns_y = -suy, sux     # phap tuyen huong phai/duoi
    s_bot = (s_top[0] + ws * ns_x, s_top[1] + ws * ns_y)
    k_inner = _intersect(s_bot, (sux, suy), k_bot, (dux, duy))

    poly = [
        s_top, k_top, b_in, t_left,
        (bar_end, top), (bar_end, top + t),
        t_right, b_out, k_inner, s_bot,
    ]
    b = Box()
    b.ops.append(("p", poly))
    b.a, b.d = -top, bot
    b.put(rad, x_top + pad_l, 0)
    if index is not None:
        b.put(index, x0 + 0.25 * size - index.w, y_knee - 0.09 * size - index.d)
    b.w = bar_end + 0.05 * size
    return b


def scripts(base, sub, sup, size, italic_base=False):
    """base co the rong; tra ve hop gom ca base va chi so."""
    b = Box()
    b.put(base, 0, 0)
    x_sup = base.w + (0.055 if italic_base else 0.035) * size
    x_sub = base.w + (0.015 if italic_base else 0.035) * size
    tall = base.a > 0.90 * size
    deep = base.d > 0.35 * size
    y_sup = -max(0.45 * size, base.a - 0.30 * size if tall else 0)
    y_sub = max(0.25 * size, base.d - 0.04 * size if deep else 0)
    if sup is not None and sub is not None:
        gap = (y_sub - sub.a) - (y_sup + sup.d)
        need = 0.06 * size
        if gap < need:
            y_sub += (need - gap) / 2
            y_sup -= (need - gap) / 2
    right = base.w
    if sup is not None:
        b.put(sup, x_sup, y_sup)
        right = max(right, x_sup + sup.w)
    if sub is not None:
        b.put(sub, x_sub, y_sub)
        right = max(right, x_sub + sub.w)
    b.w = right + 0.03 * size
    return b


def _symbol_fence(ch, mid_y, ink_h, size):
    """Dung glyph that cua font Symbol (co gian theo chieu doc, giu than manh) giong MathType."""
    code = {"(": 0x28, ")": 0x29, "[": 0x5B, "]": 0x5D, "{": 0x7B, "}": 0x7D}[ch]
    font_h = ink_h / 0.864
    base_y = mid_y + 0.241 * font_h
    adv = FM.S[code][0] * size / 1000.0
    lf_w = 0.59 * size         # 227 don vi o co 12pt — khop nguyen byte MathType 7.4
    half = ink_h / 2.0
    return Box(adv, -(mid_y - half), mid_y + half,
               [("t", 0.0, base_y, "S", font_h, bytes([code]), adv, lf_w)])


def _tall_brace(ch, top, bot, size):
    """Ngoac nhon cao { } dang 1 da giac khep kin Bezier muot, dau thon, mui nhon."""
    h = bot - top
    mid = (top + bot) / 2.0
    w = min(0.46 * size, 0.30 * size + 0.020 * h)
    st = 0.060 * size          # than doc
    tt = 0.018 * size          # hai dau vuot manh
    r = min(0.50 * w, 0.22 * h, max(0.05 * size, h / 4.0 - 0.04 * size))

    x_tip_l = 0.06 * w
    x_tip_r = x_tip_l + 0.85 * st
    x_sl = 0.46 * w - st / 2.0
    x_sr = 0.46 * w + st / 2.0
    x_end = 0.96 * w

    outer = (
        _cubic((x_end, top), (x_sl, top), (x_sl, top + 0.42 * r), (x_sl, top + r), 10)
        + _cubic((x_sl, mid - r), (x_sl, mid - 0.34 * r),
                 (x_sl - 0.35 * (x_sl - x_tip_l), mid - 0.03 * r), (x_tip_l, mid), 10)
        + _cubic((x_tip_l, mid), (x_sl - 0.35 * (x_sl - x_tip_l), mid + 0.03 * r),
                 (x_sl, mid + 0.34 * r), (x_sl, mid + r), 10)
        + _cubic((x_sl, bot - r), (x_sl, bot - 0.42 * r), (x_sl, bot), (x_end, bot), 10)
    )
    inner = (
        _cubic((x_end, top + tt), (x_sr + 0.14 * (x_end - x_sr), top + tt),
               (x_sr, top + 0.46 * r), (x_sr, top + r), 10)
        + _cubic((x_sr, mid - r), (x_sr, mid - 0.28 * r),
                 (x_tip_r + 0.28 * (x_sr - x_tip_r), mid), (x_tip_r, mid), 10)
        + _cubic((x_tip_r, mid), (x_tip_r + 0.28 * (x_sr - x_tip_r), mid),
                 (x_sr, mid + 0.28 * r), (x_sr, mid + r), 10)
        + _cubic((x_sr, bot - r), (x_sr, bot - 0.46 * r),
                 (x_sr + 0.14 * (x_end - x_sr), bot - tt), (x_end, bot - tt), 10)
    )
    pts = outer + inner[::-1]
    if ch == "}":
        pts = [(w - x, y) for x, y in pts]
    return Box(w, -top, bot, [("p", pts)])


def _delim(ch, top, bot, size):
    h = bot - top
    mid = (top + bot) / 2.0
    if ch in "()":
        w = min(0.45 * size, 0.24 * size + 0.028 * h)
        st = 0.064 * size      # than giua day vua
        tt = 0.014 * size      # hai dau vuot nhon tinh te
        x_end = 0.88 * w
        depth = 0.74 * w
        outer = _curve(36, lambda t: x_end - depth * (math.sin(math.pi * t) ** 0.52),
                       lambda t: top + h * t)
        inner = _curve(36, lambda t: x_end - (depth - st) * (math.sin(math.pi * t) ** 0.64)
                       + tt * (1.0 - math.sin(math.pi * t)),
                       lambda t: top + h * t)
        pts = outer + inner[::-1]
        if ch == ")":
            pts = [(w - x, y) for x, y in pts]
        return Box(w, -top, bot, [("p", pts)])
    if ch in "[]⌊⌋⌈⌉":
        lw_v = 0.046 * size
        lw_h = 0.036 * size
        w = 0.28 * size
        left = ch in "[⌊⌈"
        xs = w * (0.34 if left else 0.66)
        xe = w * (0.94 if left else 0.06)
        ops = [rect(xs - lw_v / 2, top, xs + lw_v / 2, bot)]
        if ch not in "⌊⌋":
            ops.append(rect(min(xs, xe), top, max(xs, xe), top + lw_h))
        if ch not in "⌈⌉":
            ops.append(rect(min(xs, xe), bot - lw_h, max(xs, xe), bot))
        return Box(w, -top, bot, ops)
    if ch in "|‖":
        lw = 0.040 * size
        xs = (0.10,) if ch == "|" else (0.09, 0.23)
        w = (0.20 if ch == "|" else 0.32) * size
        return Box(w, -top, bot, [rect(x * size - lw / 2, top, x * size + lw / 2, bot) for x in xs])
    if ch in "{}":
        return _tall_brace(ch, top, bot, size)
    if ch in "⟨⟩":
        w = 0.30 * size
        a, z = (0.86, 0.16) if ch == "⟨" else (0.14, 0.84)
        return Box(w, -top, bot, _ribbon([(a * w, top), (z * w, mid), (a * w, bot)], 0.022 * size))
    return glyph("R", ch, size)


def fenced(body, beg, end, size):
    axis = -AXIS * size
    tall = body.a > 0.96 * size or body.d > 0.42 * size

    # Dau gia tri tuyet doi | | va chuan || ||: bam sat chieu cao bieu thuc, net manh
    if (beg in ("", "|", "‖")) and (end in ("", "|", "‖")) and (beg or end):
        if tall:
            half = max(body.a + axis, body.d - axis) + 0.07 * size
            top, bot = axis - half, axis + half
        else:
            top = min(-body.a, -0.78 * size) - 0.08 * size
            bot = max(body.d, 0.22 * size) + 0.08 * size
        parts = []
        if beg:
            parts.append(_delim(beg, top, bot, size))
            parts.append(space(0.055 * size))
        parts.append(body)
        if end:
            parts.append(space(0.055 * size))
            parts.append(_delim(end, top, bot, size))
        out = hbox(parts)
        if not tall:
            out.a = max(out.a, 0.96 * size)
            out.d = max(out.d, 0.50 * size)
        return out

    # Ngoac (), [], {}
    if not tall and (beg in ("", "(", "[", "{")) and (end in ("", ")", "]", "}")):
        # Dung glyph that cua font Symbol giong het MathType 7.4
        half = max(body.a + axis, body.d - axis, 0.52 * size) + 0.08 * size
        ink_h = 2.0 * half
        parts = []
        if beg:
            parts.append(_symbol_fence(beg, axis, ink_h, size))
            parts.append(space((0.08 if beg in "{[" and not end else 0.03) * size))
        parts.append(body)
        if end:
            parts.append(space(0.03 * size))
            parts.append(_symbol_fence(end, axis, ink_h, size))
        out = hbox(parts)
        out.a = max(out.a, 0.96 * size)
        out.d = max(out.d, 0.50 * size)
        return out

    half = max(body.a + axis, body.d - axis, 0.65 * size) + 0.07 * size
    top, bot = axis - half, axis + half
    parts = []
    if beg:
        parts.append(_delim(beg, top, bot, size))
        parts.append(space((0.10 if beg in "{[" and not end else 0.04) * size))
    parts.append(body)
    if end:
        parts.append(space(0.04 * size))
        parts.append(_delim(end, top, bot, size))
    return hbox(parts)


def over_mark(body, kind, size):
    """Gach tren, gach duoi, mu goc, cung, vec-to — ve bang da giac khep kin muot."""
    lw = 0.044 * size
    w = max(body.w, 0.45 * size)
    b = Box(w)
    b.put(body, (w - body.w) / 2, 0)
    top = -max(body.a, 0.48 * size) - 0.09 * size
    if kind == "under":
        y = body.d + 0.09 * size
        b.ops.append(rect(0, y, w, y + lw))
        b.d = y + lw
        return b
    if kind == "bar":
        b.ops.append(rect(0.02 * size, top - lw, w, top))
        b.a = -top + lw
        return b
    rise = 0.20 * size
    if kind == "hat":
        # Mu goc 6 dinh khop dinh nhon sac net
        x0, xm, x1 = 0.03 * w, 0.50 * w, 0.97 * w
        b.ops.append(("p", [
            (x0, top), (xm, top - rise - lw), (x1, top),
            (x1 - 0.6 * lw, top + 0.6 * lw), (xm, top - rise + 0.2 * lw), (x0 + 0.6 * lw, top + 0.6 * lw),
        ]))
    elif kind == "arc":
        pts = _curve(24, lambda t: w * (0.02 + 0.96 * t),
                     lambda t: top - rise * math.sin(math.pi * t) ** 0.62)
        b.ops += _ribbon(pts, 0.023 * size, taper=0.45)
    elif kind == "tilde":
        pts = _curve(24, lambda t: w * (0.06 + 0.88 * t),
                     lambda t: top - rise / 2 * (1 + math.sin(2 * math.pi * t)))
        b.ops += _ribbon(pts, 0.023 * size, taper=0.50)
    else:  # vec
        y = top - rise / 2
        ah = 0.16 * size
        b.ops.append(rect(0.02 * w, y - lw / 2, w - 0.65 * ah, y + lw / 2))
        b.ops.append(("p", [
            (w - ah, y - 0.095 * size), (w, y), (w - ah, y + 0.095 * size), (w - 0.68 * ah, y),
        ]))
    b.a = -top + rise + lw
    return b


def grid(rows, aligns, size):
    """Ma tran / he phuong trinh. rows: list[list[Box]]."""
    ncols = max(len(r) for r in rows)
    widths = [max((r[c].w for r in rows if c < len(r)), default=0) for c in range(ncols)]
    heights = [(max([x.a for x in r] + [0.85 * size]), max([x.d for x in r] + [0.22 * size])) for r in rows]
    ys, y = [], 0.0
    for i, (a, d) in enumerate(heights):
        if i:
            y += max(1.50 * size, heights[i - 1][1] + a + 0.36 * size)
        ys.append(y)
    shift = -AXIS * size - (ys[-1] + heights[-1][1] - heights[0][0]) / 2
    out = Box()
    x = 0.0
    for c in range(ncols):
        for r, row in enumerate(rows):
            if c < len(row):
                k = {"left": 0.0, "right": 1.0}.get(aligns[c] if c < len(aligns) else "left", 0.5)
                out.put(row[c], x + (widths[c] - row[c].w) * k, ys[r] + shift)
        x += widths[c] + (0.95 * size if c < ncols - 1 else 0)
    out.w = x
    out.a = max(out.a, heights[0][0] - shift)
    out.d = max(out.d, ys[-1] + heights[-1][1] + shift)
    return out


def big_operator(code, lower, upper, is_integral, size):
    op = glyph("S", code, size * 1.5)
    shift = (op.a - op.d) / 2 - AXIS * size
    g = Box()
    g.put(op, 0, shift)
    if is_integral:
        return scripts(g, lower, upper, size) if (lower or upper) else g
    w = max(g.w, lower.w if lower else 0, upper.w if upper else 0)
    b = Box(w)
    b.put(g, (w - g.w) / 2, 0)
    if upper:
        b.put(upper, (w - upper.w) / 2, -g.a - 0.14 * size - upper.d)
    if lower:
        b.put(lower, (w - lower.w) / 2, g.d + 0.10 * size + lower.a)
    return b


# ── Xuat WMF ─────────────────────────────────────────────────────────────────
def _rec(func, payload=b""):
    if len(payload) % 2:
        payload += b"\x00"
    return struct.pack("<IH", 3 + len(payload) // 2, func) + payload


def to_wmf(box):
    """Tra ve (bytes, rong_pt, cao_pt, phan_duoi_duong_co_so_pt)."""
    pad_x, pad_y = 1.6, 0.75
    asc, desc = box.a + pad_y, box.d + pad_y
    width, height = box.w + 2 * pad_x, asc + desc
    scale = UNITS_PER_PT
    while max(width, height) * scale > 32000 and scale > 1:
        scale //= 2
    u = lambda v: int(round(v * scale))
    W, H = max(1, u(width)), max(1, u(height))
    X = lambda x: u(x + pad_x)
    Y = lambda y: u(y + asc)

    recs = [
        _rec(0x0103, struct.pack("<H", 8)),            # MM_ANISOTROPIC
        _rec(0x020B, struct.pack("<hh", 0, 0)),
        _rec(0x020C, struct.pack("<hh", H, W)),
        _rec(0x0102, struct.pack("<H", 1)),            # nen trong suot
        _rec(0x012E, struct.pack("<H", 24)),           # canh theo duong co so
        _rec(0x0209, struct.pack("<I", 0)),
        _rec(0x02FC, struct.pack("<HIH", 0, 0, 0)),    # co mau den (object 0)
        _rec(0x02FA, struct.pack("<HhhI", 5, 0, 0, 0)),  # khong vien (object 1)
        _rec(0x012D, struct.pack("<H", 0)),
        _rec(0x012D, struct.pack("<H", 1)),
    ]
    fonts, nobj, current = {}, 2, None
    for op in box.ops:
        if op[0] == "p":
            pts = b"".join(struct.pack("<hh", X(x), Y(y)) for x, y in op[1])
            recs.append(_rec(0x0324, struct.pack("<H", len(op[1])) + pts))
            continue
        _, x, y, face, size, raw, adv, lf_w = op
        key = (face, round(size, 2), round(lf_w, 2))
        if key not in fonts:
            name, charset, italic, weight, _tab = _FACES[face]
            lf = struct.pack("<hhhhhBBBBBBBB", -u(size), u(lf_w), 0, 0, weight, italic, 0, 0,
                             charset, 0, 0, 0, 0)
            recs.append(_rec(0x02FB, lf + name.encode("ascii") + b"\x00"))
            fonts[key] = nobj
            nobj += 1
        if current != fonts[key]:
            current = fonts[key]
            recs.append(_rec(0x012D, struct.pack("<H", current)))
        dx = [u(adv)] + [0] * (len(raw) - 1)
        body = struct.pack("<hhhH", Y(y), X(x), len(raw), 0) + raw + (b"\x00" if len(raw) % 2 else b"")
        recs.append(_rec(0x0A32, body + struct.pack(f"<{len(dx)}h", *dx)))
    recs.append(_rec(0x0000))

    data = b"".join(recs)
    header = struct.pack("<HHHIHIH", 1, 9, 0x0300, (18 + len(data)) // 2, nobj,
                         max(len(r) for r in recs) // 2, 0)
    placeable = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, W, H, scale * 72, 0)
    checksum = 0
    for (word,) in struct.iter_unpack("<H", placeable):
        checksum ^= word
    return placeable + struct.pack("<H", checksum) + header + data, W / scale, H / scale, desc