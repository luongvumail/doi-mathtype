"""Dan trang cong thuc va xuat anh xem truoc WMF (vector) giong cach MathType lam.

Chu va ngoac don dong dung glyph that cua Times New Roman / Symbol (giong MathType 7.4),
cac net phan so, can, ngoac cao la da giac khep kin muot khong gap khuc.
"""
import math
import struct
import unicodedata

import font_metrics as FM

UNITS_PER_PT = 32          # do phan giai toa do trong WMF (khop 2304/72 cua MathType)
AXIS = 0.29                # truc toan hoc chuan (khop dau -, +, = va gach phan so tren Windows/macOS)

# Bang do bo sung cho MT Extra (don vi 1/1000 em) de tranh de chu (vd dau ... 0x4C)
_MTEXTRA = {
    0x4C: (1000, 350, 0),   # ⋯ (ba cham giua dong)
    0x4D: (300, 660, 0),    # ⋮ (ba cham doc)
    0x4E: (1000, 660, 0),   # ⋱ (ba cham cheo)
    0x68: (500, 690, 0),    # ℏ
    0x6C: (417, 690, 0),    # ℓ
    0x6D: (549, 645, 0),    # ∓ (tru cong)
}

_FACES = {
    # key: (ten font, charset, italic, weight, bang do)
    "R": ("Times New Roman", 0, 0, 400, FM.R),
    "I": ("Times New Roman", 0, 1, 400, FM.I),
    "B": ("Times New Roman", 0, 0, 700, FM.B),
    "BI": ("Times New Roman", 0, 1, 700, FM.BI),
    "S": ("Symbol", 2, 0, 400, FM.S),
    "SI": ("Symbol", 2, 1, 400, FM.S),
    "X": ("MT Extra", 2, 0, 400, _MTEXTRA),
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
            elif op[0] == "l":
                self.ops.append(("l", [(px + x, py + y) for px, py in op[1]], op[2]))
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


def line(x0, y0, x1, y1, width_pt):
    """Net ke vector MOVETO/LINETO (luon hien >=1px sac net o moi muc zoom, giong MathType)."""
    return ("l", [(x0, y0), (x1, y1)], width_pt)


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


_SIM_POLY = (
    (0.6563, 0.1637), (0.6220, 0.1637), (0.6075, 0.2223), (0.5880, 0.2679), (0.5637, 0.3005), (0.5345, 0.3200),
    (0.5003, 0.3265), (0.4870, 0.3250), (0.4722, 0.3205), (0.4557, 0.3129), (0.4377, 0.3023), (0.4181, 0.2887),
    (0.3975, 0.2737), (0.3766, 0.2586), (0.3553, 0.2435), (0.3336, 0.2284), (0.3115, 0.2133), (0.2898, 0.1997),
    (0.2691, 0.1891), (0.2494, 0.1816), (0.2308, 0.1770), (0.2132, 0.1755), (0.1851, 0.1784), (0.1592, 0.1871),
    (0.1354, 0.2016), (0.1136, 0.2219), (0.0941, 0.2480), (0.0773, 0.2779), (0.0639, 0.3098), (0.0538, 0.3434),
    (0.0471, 0.3789), (0.0437, 0.4163), (0.0780, 0.4163), (0.0845, 0.3890), (0.0923, 0.3636), (0.1015, 0.3402),
    (0.1120, 0.3188), (0.1238, 0.2994), (0.1371, 0.2829), (0.1519, 0.2700), (0.1684, 0.2608), (0.1864, 0.2553),
    (0.2060, 0.2535), (0.2189, 0.2550), (0.2334, 0.2595), (0.2496, 0.2670), (0.2674, 0.2776), (0.2869, 0.2911),
    (0.3075, 0.3062), (0.3285, 0.3213), (0.3498, 0.3365), (0.3715, 0.3516), (0.3935, 0.3667), (0.4153, 0.3803),
    (0.4361, 0.3909), (0.4558, 0.3984), (0.4744, 0.4030), (0.4920, 0.4045), (0.5189, 0.4014), (0.5437, 0.3922),
    (0.5665, 0.3769), (0.5874, 0.3554), (0.6063, 0.3278), (0.6226, 0.2967), (0.6358, 0.2647), (0.6458, 0.2319),
    (0.6526, 0.1982), (0.6563, 0.1637),
)


def _dot_poly(cx, cy, r):
    return ("p", [(cx + r * math.cos(2 * math.pi * k / 8),
                   cy + r * math.sin(2 * math.pi * k / 8)) for k in range(8)])


def drawn_symbol(ch, size):
    """Ky hieu khong co trong font Symbol: ve bang vector/da giac lien net sac sao giong MathType."""
    lw = 0.046 * size
    pw = 0.042 * size
    if ch == "−":
        # Dau tru vector trung khit truc AXIS va cung do day voi gach phan so
        b = Box(0.55 * size, (AXIS + 0.04) * size, 0.0)
        b.ops.append(line(0.04 * size, -AXIS * size, 0.51 * size, -AXIS * size, pw))
    elif ch == "∥":
        b = Box(0.44 * size, 0.70 * size, 0.04 * size)
        for x in (0.14, 0.30):
            b.ops.append(line(x * size, -0.68 * size, x * size, 0.02 * size, pw))
    elif ch == "∦":
        b = Box(0.50 * size, 0.70 * size, 0.06 * size)
        for x in (0.17, 0.33):
            b.ops.append(line(x * size, -0.68 * size, x * size, 0.02 * size, pw))
        b.ops.append(line(0.05 * size, 0.04 * size, 0.45 * size, -0.66 * size, pw))

    elif ch == "⋮":
        b = Box(0.30 * size, 0.66 * size, 0)
        r = 0.046 * size
        for y in (0.08, 0.33, 0.58):
            b.ops.append(_dot_poly(0.15 * size, -y * size, r))
    elif ch == "⋱":
        b = Box(0.84 * size, 0.66 * size, 0)
        r = 0.046 * size
        for x, y in ((0.16, 0.58), (0.42, 0.33), (0.68, 0.08)):
            b.ops.append(_dot_poly(x * size, -y * size, r))
    elif ch == "∵":
        b = Box(0.68 * size, 0.56 * size, 0)
        r = 0.052 * size
        for x, y in ((0.16, 0.44), (0.52, 0.44), (0.34, 0.12)):
            b.ops.append(_dot_poly(x * size, -y * size, r))

    elif ch == "≢":
        b = glyph("S", 0xBA, size)
        b.ops.append(line(0.12 * size, 0.04 * size, 0.46 * size, -0.56 * size, pw))
    elif ch == "∄":
        b = glyph("S", 0x24, size)
        b.ops.append(line(0.10 * size, 0.06 * size, 0.46 * size, -0.70 * size, pw))
    elif ch == "‖":
        b = Box(0.32 * size, 0.72 * size, 0.18 * size)
        for x in (0.09, 0.23):
            b.ops.append(line(x * size, -0.70 * size, x * size, 0.16 * size, pw))
    elif ch in "⌊⌋⌈⌉":
        return _delim(ch, -0.72 * size, 0.18 * size, size)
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
    pw = 0.042 * size          # 16 don vi = 0.50pt o co 12pt — khop chuan MathType 7.4
    pad = 0.08 * size          # 8% overhang chuan trong EQN_PREFS cua MathType
    outer = 0.04 * size
    inner = max(num.w, den.w) + 2 * pad
    b = Box()
    axis = -AXIS * size
    b.ops.append(line(outer, axis, outer + inner, axis, pw))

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
    spine = [
        ((s_top[0] + s_bot[0]) / 2.0, (s_top[1] + s_bot[1]) / 2.0),
        ((k_top[0] + k_inner[0]) / 2.0, (k_top[1] + k_inner[1]) / 2.0),
        ((b_in[0] + b_out[0]) / 2.0, bot),
        ((t_left[0] + t_right[0]) / 2.0, top + t / 2.0),
        (bar_end, top + t / 2.0),
    ]
    b = Box()
    b.ops.append(("l", spine, 0.0))    # net khung 1px giong MathType 7.4 de khong bao gio mo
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
    b.w = right + 0.05 * size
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


def _symbol_ext_fence(ch, top, bot, size):
    """Ghep 3+ manh glyph mo rong chuan cua font Symbol cho ngoac cao () va [] giong MathType 7.4."""
    spec = {
        "(": (0xE6, 0xE7, 0xE8, 0.926, 0.293),
        ")": (0xF6, 0xF7, 0xF8, 0.926, 0.293),
        "[": (0xE9, 0xEA, 0xEB, 0.926, 0.080),
        "]": (0xF9, 0xFA, 0xFB, 0.926, 0.080),
    }[ch]
    c_tp, c_ex, c_bt, asc_tp, desc_bt = spec
    adv = FM.S[c_tp][0] * size / 1000.0
    y_tp = top + asc_tp * size
    y_bt = bot - desc_bt * size
    ops = [("t", 0.0, y_tp, "S", size, bytes([c_tp]), adv, 0.0)]
    span = y_bt - y_tp
    if span > 0.72 * size:
        n_mid = max(1, int(math.ceil(span / (0.82 * size))) - 1)
        for k in range(1, n_mid + 1):
            ym = y_tp + span * k / (n_mid + 1)
            ops.append(("t", 0.0, ym, "S", size, bytes([c_ex]), adv, 0.0))
    ops.append(("t", 0.0, y_bt, "S", size, bytes([c_bt]), adv, 0.0))
    return Box(adv, -top, bot, ops)


def _symbol_brace(ch, top, bot, size):
    """Dau ngoac nhon he phuong trinh { } dung glyph mo rong chuan Symbol (0xEC-EF / 0xFC-FE) giong MathType 7.4."""
    if ch == "{":
        c_tp, c_md, c_bt, c_ex = 0xEC, 0xED, 0xEE, 0xEF
    else:
        c_tp, c_md, c_bt, c_ex = 0xFC, 0xFD, 0xFE, 0xEF
    h = bot - top
    if h < 2.55 * size:
        s = h / 2.55
        use_ext = False
    elif h < 3.66 * size:
        s = max(size, h / 2.86)
        use_ext = False
    else:
        s = size
        use_ext = True

    adv = FM.S[c_tp][0] * s / 1000.0
    y_tp = top + 0.925 * s
    y_bt = bot - 0.075 * s
    y_md = (top + bot) / 2.0 + 0.425 * s

    ops = [("t", 0.0, y_tp, "S", s, bytes([c_tp]), adv, 0.0)]
    if use_ext:
        u_lo, u_hi = y_tp + 0.60 * s, y_md - 0.74 * s
        n_u = max(1, int(math.ceil((u_hi - u_lo) / (0.72 * s)))) if u_hi > u_lo else 1
        for k in range(n_u):
            ye = (u_lo + u_hi) / 2.0 if n_u == 1 else u_lo + (u_hi - u_lo) * k / (n_u - 1)
            ops.append(("t", 0.0, ye, "S", s, bytes([c_ex]), adv, 0.0))

    ops.append(("t", 0.0, y_md, "S", s, bytes([c_md]), adv, 0.0))

    if use_ext:
        l_lo, l_hi = y_md + 0.74 * s, y_bt - 0.60 * s
        n_l = max(1, int(math.ceil((l_hi - l_lo) / (0.72 * s)))) if l_hi > l_lo else 1
        for k in range(n_l):
            ye = (l_lo + l_hi) / 2.0 if n_l == 1 else l_lo + (l_hi - l_lo) * k / (n_l - 1)
            ops.append(("t", 0.0, ye, "S", s, bytes([c_ex]), adv, 0.0))

    ops.append(("t", 0.0, y_bt, "S", s, bytes([c_bt]), adv, 0.0))
    return Box(adv, -top, bot, ops)


def _system_bracket(ch, top, bot, size, open_only=False):
    """Dau ngoac vuong cao [ ] (dac biet dau ngoac hoac he phuong trinh): 1 polyline sac net, tay ngoac can doi."""
    pw = (0.048 if open_only else 0.045) * size
    w = (0.48 if open_only else 0.36) * size
    left = ch in "[⌊⌈"
    xs = (0.14 if open_only else 0.12) * size if left else w - (0.14 if open_only else 0.12) * size
    xe = w if left else 0.0
    pts = []
    if ch not in "⌊⌋":
        pts.append((xe, top))
    pts.append((xs, top))
    pts.append((xs, bot))
    if ch not in "⌈⌉":
        pts.append((xe, bot))
    return Box(w, -top, bot, [("l", pts, pw)])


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
        pw = 0.042 * size
        w = 0.28 * size
        left = ch in "[⌊⌈"
        xs = w * (0.34 if left else 0.66)
        xe = w * (0.94 if left else 0.06)
        pts = []
        if ch not in "⌊⌋":
            pts.append((xe, top))
        pts.append((xs, top))
        pts.append((xs, bot))
        if ch not in "⌈⌉":
            pts.append((xe, bot))
        return Box(w, -top, bot, [("l", pts, pw)])
    if ch in "|‖":
        pw = 0.042 * size      # 16 don vi = 0.50pt o co 12pt — khop chuan MathType 7.4
        xs = (0.10,) if ch == "|" else (0.09, 0.23)
        w = (0.20 if ch == "|" else 0.32) * size
        return Box(w, -top, bot, [line(x * size, top, x * size, bot, pw) for x in xs])
    if ch in "{}":
        return _tall_brace(ch, top, bot, size)
    if ch in "⟨⟩":
        w = 0.30 * size
        a, z = (0.86, 0.16) if ch == "⟨" else (0.14, 0.84)
        return Box(w, -top, bot, _ribbon([(a * w, top), (z * w, mid), (a * w, bot)], 0.022 * size))
    return glyph("R", ch, size)


def _box_ink_x(box):
    """Uoc luong bien muc ngang thuc te [ink_l, ink_r] cua hop noi dung de can giua can doi trong |...|."""
    ink_l, ink_r = None, None
    for op in box.ops:
        if op[0] == "t":
            _, x, _y, face, sz, _raw, adv, _lfw = op
            if face in ("I", "BI", "SI", "VI"):
                l = x - 0.025 * sz
                r = x + adv + 0.015 * sz
            else:
                l = x + 0.03 * sz
                r = x + adv - 0.03 * sz
        elif op[0] == "l":
            pts, w_pt = op[1], op[2]
            hw = max(w_pt, 0.24) / 2.0
            l = min(p[0] for p in pts) - hw
            r = max(p[0] for p in pts) + hw
        else:
            pts = op[1]
            l = min(p[0] for p in pts)
            r = max(p[0] for p in pts)
        ink_l = l if ink_l is None else min(ink_l, l)
        ink_r = r if ink_r is None else max(ink_r, r)
    if ink_l is None:
        return 0.0, box.w
    return ink_l, ink_r


def fenced(body, beg, end, size):
    axis = -AXIS * size
    tall = body.a > 0.96 * size or body.d > 0.42 * size

    # Dau gia tri tuyet doi | | va chuan || ||: can giua chinh xac theo bien muc thuc cua noi dung
    if (beg in ("", "|", "‖")) and (end in ("", "|", "‖")) and (beg or end):
        if tall:
            half = max(body.a + axis, body.d - axis) + 0.07 * size
            top, bot = axis - half, axis + half
        else:
            top = min(-body.a - 0.07 * size, -0.88 * size)
            bot = max(body.d + 0.07 * size, 0.32 * size)
        ink_l, ink_r = _box_ink_x(body)
        ink_w = max(0.0, ink_r - ink_l)
        pad = 0.14 * size
        half_pw = 0.021 * size
        out = Box()
        x = 0.0
        if beg:
            ld = _delim(beg, top, bot, size)
            out.put(ld, 0.0, 0.0)
            bar_in_l = (0.10 if beg == "|" else 0.23) * size + half_pw
            x = bar_in_l + pad
        body_x = x - ink_l
        out.put(body, body_x, 0.0)
        x += ink_w
        if end:
            rd = _delim(end, top, bot, size)
            bar_in_r = (0.10 if end == "|" else 0.09) * size - half_pw
            rd_x = x + pad - bar_in_r
            out.put(rd, rd_x, 0.0)
            out.w = max(out.w, rd_x + rd.w)
        else:
            out.w = max(out.w, body_x + body.w)
        if not tall:
            out.a = max(out.a, 0.96 * size)
            out.d = max(out.d, 0.50 * size)
        return out

    # Ngoac (), [], {}: uu tien glyph that cua font Symbol (1 dong, co mu, co can, va phan so cao)
    if (beg in ("", "(", "[", "{")) and (end in ("", ")", "]", "}")):
        half = max(body.a + axis, body.d - axis, 0.52 * size) + 0.05 * size
        ink_h = 2.0 * half
        is_single_open_sys = (beg in "{[" and not end) and (body.a > 1.15 * size or body.d > 0.65 * size)
        if not is_single_open_sys and ink_h <= 1.78 * size:
            # Dung glyph that cua font Symbol co gian doc (khop h=-507, -615, -692 cua MathType 7.4)
            parts = []
            if beg:
                parts.append(_symbol_fence(beg, axis, ink_h, size))
                parts.append(space((0.08 if beg in "{[" and not end else 0.035) * size))
            parts.append(body)
            if end:
                parts.append(space(0.035 * size))
                parts.append(_symbol_fence(end, axis, ink_h, size))
            out = hbox(parts)
            out.a = max(out.a, 0.96 * size)
            out.d = max(out.d, 0.50 * size)
            return out

        # Ngoac tron cao (): ghep glyph mo rong Symbol 0xE6-E8 / 0xF6-F8
        if (beg in ("", "(")) and (end in ("", ")")):
            half_t = max(body.a + axis, body.d - axis, 0.95 * size) + 0.08 * size
            top, bot = axis - half_t, axis + half_t
            parts = []
            if beg:
                parts.append(_symbol_ext_fence(beg, top, bot, size))
                parts.append(space(0.04 * size))
            parts.append(body)
            if end:
                parts.append(space(0.04 * size))
                parts.append(_symbol_ext_fence(end, top, bot, size))
            return hbox(parts)

        # Ngoac vuong cao [] (dac biet ngoac hoac he phuong trinh): net polyline sac net, tay can doi
        if (beg in ("", "[")) and (end in ("", "]")):
            open_sys = bool(beg == "[" and not end)
            pad_v = (0.09 if open_sys else 0.08) * size
            half_t = max(body.a + axis, body.d - axis, 0.95 * size) + pad_v
            top, bot = axis - half_t, axis + half_t
            parts = []
            if beg:
                parts.append(_system_bracket(beg, top, bot, size, open_only=open_sys))
                parts.append(space((0.16 if open_sys else 0.06) * size))
            parts.append(body)
            if end:
                parts.append(space(0.06 * size))
                parts.append(_system_bracket(end, top, bot, size, open_only=False))
            return hbox(parts)

        # Ngoac nhon cao {} (dac biet ngoac va he phuong trinh): glyph Symbol 0xEC-EF / 0xFC-FE chuan MathType 7.4
        if (beg in ("", "{")) and (end in ("", "}")):
            open_sys = bool(beg == "{" and not end)
            pad_v = (0.10 if open_sys else 0.08) * size
            half_t = max(body.a + axis, body.d - axis, 0.95 * size) + pad_v
            top, bot = axis - half_t, axis + half_t
            parts = []
            if beg:
                parts.append(_symbol_brace(beg, top, bot, size))
                parts.append(space((0.10 if open_sys else 0.05) * size))
            parts.append(body)
            if end:
                parts.append(space(0.05 * size))
                parts.append(_symbol_brace(end, top, bot, size))
            return hbox(parts)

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
    """Gach tren, gach duoi, mu goc, cung, vec-to sac net giong MathType."""
    lw = 0.044 * size
    w = max(body.w, 0.45 * size)
    b = Box(w)
    b.put(body, (w - body.w) / 2, 0)

    # Dong bo cao do cho chu in hoa (A, B, C, D, E...) de cac dau mu/cung ngang bang nhau
    base_a = 0.68 * size if (0.60 * size <= body.a <= 0.72 * size) else max(body.a, 0.48 * size)
    gap_v = (0.12 if kind in ("hat", "arc") else 0.09) * size
    top = -base_a - gap_v
    pw = 0.042 * size

    if kind == "under":
        y = body.d + 0.09 * size
        b.ops.append(line(0, y + pw / 2, w, y + pw / 2, pw))
        b.d = y + pw
        return b
    if kind == "bar":
        b.ops.append(line(0.02 * size, top - pw / 2, w, top - pw / 2, pw))
        b.a = -top + pw
        return b

    is_italic = any(op[0] == "t" and op[3] in ("I", "BI", "SI", "VI") for op in body.ops)
    slant_dx = (0.065 if w <= 0.90 * size else 0.080) * size if is_italic else 0.0

    if kind == "hat":
        if w <= 0.92 * size:
            # 1 ky tu (A, B, C, D): dung glyph '^' (Times New Roman) khu rang cua ClearType sac nhon
            hat_w = max(0.50 * size, 0.86 * w)
            font_h = 0.46 * size
            lf_w = 0.94 * hat_w
            hx = (w - hat_w) / 2.0 + slant_dx
            base_y = top + 0.25 * font_h
            b.ops.append(("t", hx, base_y, "R", font_h, b"^", hat_w, lf_w))
            b.a = -top + 0.44 * font_h
            b.w = max(b.w, hx + hat_w)
            return b
        # Nhieu ky tu (AOB, AMB, xOy): dau mu chevron vuot nhon 2 dau + khung xuong 1px (khong co chan ngang be)
        rise_h = min(0.185 * size, 0.145 * size + 0.015 * (w - size))
        apex_th = 0.060 * size
        tip_th = 0.012 * size
        pad_side = 0.03 * w
        x0 = pad_side + slant_dx * 0.55
        x1 = w - pad_side + slant_dx * 0.55
        xm = (x0 + x1) / 2.0
        y_apex = top - rise_h
        poly = [
            (x0, top),
            (xm, y_apex),
            (x1, top),
            (x1, top + tip_th),
            (xm, y_apex + apex_th),
            (x0, top + tip_th),
        ]
        spine = [
            (x0 + 0.02 * (x1 - x0), top + tip_th * 0.4),
            (xm, y_apex + apex_th * 0.45),
            (x1 - 0.02 * (x1 - x0), top + tip_th * 0.4),
        ]
        b.ops.append(("l", spine, 0.0))
        b.ops.append(("p", poly))
        b.a = -y_apex + 0.02 * size
        b.w = max(b.w, x1 + 0.02 * size)
        return b

    if kind == "arc":
        # Cung tron dang trang khuyet (day vua o dinh vom, vuot thon muot 2 dau) + khung xuong 1px khong bao gio dut net
        rise_a = min(0.185 * size, 0.145 * size + 0.015 * max(0.0, w - size))
        crown_th = 0.062 * size
        pad_side = 0.05 * w
        x0 = pad_side + slant_dx
        x1 = w - pad_side + slant_dx
        n_seg = 28
        upper, lower, spine = [], [], []
        for k in range(n_seg + 1):
            t = k / n_seg
            x = x0 + (x1 - x0) * t
            s = math.sin(math.pi * t)
            y_top = top - rise_a * (s ** 0.85)
            th = crown_th * (0.18 + 0.82 * (s ** 1.05))
            upper.append((x, y_top))
            lower.append((x, y_top + th))
            if 0.03 <= t <= 0.97:
                spine.append((x, y_top + th * 0.45))
        b.ops.append(("l", spine, 0.0))
        b.ops.append(("p", upper + lower[::-1]))
        b.a = -(top - rise_a) + 0.02 * size
        b.w = max(b.w, x1 + 0.02 * size)
        return b

    rise = 0.18 * size
    if kind == "tilde":
        pts = _curve(24, lambda t: w * (0.06 + 0.88 * t) + slant_dx * 0.5,
                     lambda t: top - rise / 2 * (1 + math.sin(2 * math.pi * t)))
        b.ops.append(("l", pts, 0.0))
        b.ops += _ribbon(pts, 0.026 * size, taper=0.45)
    else:  # vec
        y = top - rise / 2
        ah = 0.16 * size
        x0 = 0.02 * w + slant_dx * 0.5
        x1 = w + slant_dx * 0.5
        b.ops.append(line(x0, y, x1 - 0.55 * ah, y, pw))
        b.ops.append(("p", [
            (x1 - ah, y - 0.095 * size), (x1, y), (x1 - ah, y + 0.095 * size), (x1 - 0.68 * ah, y),
        ]))
        b.w = max(b.w, x1)
    b.a = -top + rise + lw
    return b


def grid(rows, aligns, size):
    """Ma tran / he phuong trinh. rows: list[list[Box]]."""
    ncols = max(len(r) for r in rows)
    widths = [max((r[c].w for r in rows if c < len(r)), default=0) for c in range(ncols)]

    def _row_metrics(r):
        # Dong don chua ngoac () nhu A(x)=0 khong keo gian qua muc khoang cach dong trong he phuong trinh
        raw_a = max((x.a for x in r), default=0.0)
        raw_d = max((x.d for x in r), default=0.0)
        if raw_a <= 1.05 * size and raw_d <= 0.52 * size:
            return (max(min(raw_a, 0.86 * size), 0.78 * size), max(min(raw_d, 0.30 * size), 0.22 * size))
        return (max(raw_a, 0.85 * size), max(raw_d, 0.22 * size))

    heights = [_row_metrics(r) for r in rows]
    ys, y = [], 0.0
    for i, (a, d) in enumerate(heights):
        if i:
            y += max(1.50 * size, heights[i - 1][1] + a + 0.32 * size)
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
    # Giu chieu cao hop gan sat muc thuc de ngoac { va [ khong thua khoang trang tren/duoi
    out.a = heights[0][0] - shift
    out.d = ys[-1] + heights[-1][1] + shift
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
    fonts, pens, nobj, cur_font, cur_pen = {}, {}, 2, None, 1
    for op in box.ops:
        if op[0] == "l":
            _, pts_f, w_pt = op
            if len(pts_f) < 2:
                continue
            pw = 0 if w_pt <= 0 else max(1, u(w_pt))
            if pw not in pens:
                recs.append(_rec(0x02FA, struct.pack("<HhhI", 0, pw, 0, 0)))
                pens[pw] = nobj
                nobj += 1
            if cur_pen != pens[pw]:
                cur_pen = pens[pw]
                recs.append(_rec(0x012D, struct.pack("<H", cur_pen)))
            if len(pts_f) == 2:
                recs.append(_rec(0x0214, struct.pack("<hh", Y(pts_f[0][1]), X(pts_f[0][0]))))
                recs.append(_rec(0x0213, struct.pack("<hh", Y(pts_f[1][1]), X(pts_f[1][0]))))
            else:
                pts = b"".join(struct.pack("<hh", X(px), Y(py)) for px, py in pts_f)
                recs.append(_rec(0x0325, struct.pack("<H", len(pts_f)) + pts))
            continue
        if op[0] == "p":
            if cur_pen != 1:
                cur_pen = 1
                recs.append(_rec(0x012D, struct.pack("<H", 1)))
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
        if cur_font != fonts[key]:
            cur_font = fonts[key]
            recs.append(_rec(0x012D, struct.pack("<H", cur_font)))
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