"""Dan trang cong thuc va xuat anh xem truoc WMF (vector) giong cach MathType lam.

Chu duoc ghi bang lenh ve chu (Times New Roman / Symbol cua may mo file), cac net
phan so, can, ngoac la da giac vector. Khong co anh diem nen phong to van net.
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


def stroke(points, width):
    """Bien duong gap khuc thanh cac da giac dac co be day `width`."""
    ops = []
    for (x0, y0), (x1, y1) in zip(points, points[1:]):
        dx, dy = x1 - x0, y1 - y0
        n = math.hypot(dx, dy) or 1.0
        ox, oy = -dy / n * width / 2, dx / n * width / 2
        ex, ey = dx / n * width * 0.25, dy / n * width * 0.25
        ops.append(("p", [
            (x0 - ex + ox, y0 - ey + oy), (x1 + ex + ox, y1 + ey + oy),
            (x1 + ex - ox, y1 + ey - oy), (x0 - ex - ox, y0 - ey - oy),
        ]))
    return ops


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
    return Box(w, max(asc, 0) * k, max(desc, 0) * k, [("t", 0.0, 0.0, face, size, raw, w)])


def drawn_symbol(ch, size):
    """Ky hieu khong co trong font Symbol: ve truc tiep bang vector."""
    lw = 0.052 * size
    if ch == "∥":
        b = Box(0.46 * size, 0.70 * size, 0.04 * size)
        for x in (0.15, 0.31):
            b.ops += stroke([(x * size, -0.68 * size), (x * size, 0.02 * size)], lw)
    elif ch == "△":
        b = Box(0.76 * size, 0.68 * size, 0)
        b.ops += stroke([(0.06 * size, -0.02 * size), (0.38 * size, -0.64 * size),
                         (0.70 * size, -0.02 * size), (0.06 * size, -0.02 * size)], lw)
    elif ch == "⋮":
        b = Box(0.30 * size, 0.66 * size, 0)
        for y in (0.08, 0.32, 0.56):
            r = 0.048 * size
            b.ops.append(rect(0.15 * size - r, -y * size - r, 0.15 * size + r, -y * size + r))
    elif ch == "∽":
        b = Box(0.66 * size, 0.45 * size, 0)
        pts = [((0.07 + 0.52 * k / 16) * size, -(AXIS + 0.09 * math.sin(2 * math.pi * k / 16)) * size)
               for k in range(17)]
        b.ops += stroke(pts, lw)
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
    b.ops += stroke([(x0 * size, -y0 * size), (x1 * size, -y1 * size)], 0.035 * size)
    return b


# ── Cau truc (hieu chinh theo thong so MathType 7.4) ─────────────────────────
def fraction(num, den, size):
    lw = 0.050 * size
    pad = 0.08 * size          # 8% overhang chuan trong EQN_PREFS cua MathType
    outer = 0.04 * size
    inner = max(num.w, den.w) + 2 * pad
    b = Box()
    axis = -AXIS * size
    b.ops.append(rect(outer, axis - lw / 2, outer + inner, axis + lw / 2))

    # Duong co so tu/mau do truc tiep tu image2.wmf (+0.38 em va -1.03 em tu gach)
    num_y = axis - max(0.38 * size, num.d + 0.10 * size)
    den_y = axis + max(1.03 * size, den.a + 0.18 * size)
    b.put(num, outer + (inner - num.w) / 2, num_y)
    b.put(den, outer + (inner - den.w) / 2, den_y)

    # Khung dong chuan cua tu va mau de phan so cao dung 31 pt (pos=-24)
    b.a = max(b.a, max(num.a, 0.88 * size) - num_y)
    b.d = max(b.d, max(den.d, 0.16 * size) + den_y)
    b.w = inner + 2 * outer
    return b


def root(rad, index, size):
    lw = 0.050 * size
    rad_a = max(rad.a, 0.76 * size)
    rad_d = max(rad.d, 0.14 * size)
    top = -(rad_a + (0.24 if rad_a > 1.2 * size else 0.32) * size)
    bot = rad_d + 0.10 * size
    h = bot - top
    hook = 0.50 * size
    x0 = 0.0
    if index is not None:
        x0 = max(0.0, index.w - 0.26 * size)
    b = Box()
    y_tick = bot - min(h * 0.45, 0.54 * size)
    b.ops += stroke([(x0 + 0.03 * size, y_tick + 0.06 * size), (x0 + 0.14 * size, y_tick)], lw)
    b.ops += stroke([(x0 + 0.14 * size, y_tick), (x0 + 0.28 * size, bot - lw)], lw * 2.0)
    b.ops += stroke([(x0 + 0.28 * size, bot - lw), (x0 + hook, top + lw / 2)], lw)
    bar_end = x0 + hook + 0.08 * size + rad.w + 0.09 * size
    b.ops.append(rect(x0 + hook - lw / 2, top, bar_end, top + lw))
    b.a, b.d = -top, bot
    b.put(rad, x0 + hook + 0.08 * size, 0)
    if index is not None:
        b.put(index, x0 + 0.26 * size - index.w, y_tick - 0.08 * size - index.d)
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
    # 45% superscript height, 25% subscript depth (chuan EQN_PREFS MathType)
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


def _curve(n, fx, fy):
    return [(fx(k / n), fy(k / n)) for k in range(n + 1)]


def _delim(ch, top, bot, size):
    h = bot - top
    lw = 0.048 * size
    mid = (top + bot) / 2
    if ch in "()":
        w = min(0.42 * size, 0.23 * size + 0.032 * h)
        sign = 1 if ch == "(" else -1
        x0 = w * (0.86 if ch == "(" else 0.14)
        depth = w * 0.66
        outer = _curve(28, lambda t: x0 - sign * depth * math.sin(math.pi * t) ** 0.75,
                       lambda t: top + h * t)
        inner = _curve(28, lambda t: x0 - sign * depth * math.sin(math.pi * t) ** 0.75
                       + sign * (0.022 * size + 0.048 * size * math.sin(math.pi * t) ** 0.6),
                       lambda t: top + h * t)
        return Box(w, -top, bot, [("p", outer + inner[::-1])])
    if ch in "[]⌊⌋⌈⌉":
        w = 0.27 * size
        left = ch in "[⌊⌈"
        xs = w * (0.34 if left else 0.66)
        xe = w * (0.94 if left else 0.06)
        ops = [rect(xs - lw / 2, top, xs + lw / 2, bot)]
        if ch not in "⌊⌋":
            ops.append(rect(min(xs, xe), top, max(xs, xe), top + lw))
        if ch not in "⌈⌉":
            ops.append(rect(min(xs, xe), bot - lw, max(xs, xe), bot))
        return Box(w, -top, bot, ops)
    if ch in "|‖":
        xs = (0.12,) if ch == "|" else (0.09, 0.23)
        w = (0.24 if ch == "|" else 0.34) * size
        return Box(w, -top, bot, [rect(x * size - lw / 2, top, x * size + lw / 2, bot) for x in xs])
    if ch in "{}":
        w = min(0.46 * size, 0.32 * size + 0.025 * h)
        r = min(w * 0.45, h / 4)
        xm, xe, xt = 0.52 * w, 0.90 * w, 0.14 * w
        if ch == "}":
            xm, xe, xt = w - xm, w - xe, w - xt
        def quad(p0, p1, p2):
            return [((1 - t) ** 2 * p0[0] + 2 * t * (1 - t) * p1[0] + t * t * p2[0],
                     (1 - t) ** 2 * p0[1] + 2 * t * (1 - t) * p1[1] + t * t * p2[1])
                    for t in (i / 10 for i in range(11))]
        pts = (quad((xe, top), (xm, top), (xm, top + r)) + quad((xm, mid - r), (xm, mid), (xt, mid))
               + quad((xt, mid), (xm, mid), (xm, mid + r)) + quad((xm, bot - r), (xm, bot), (xe, bot)))
        return Box(w, -top, bot, stroke(pts, lw * 1.1))
    if ch in "⟨⟩":
        w = 0.30 * size
        a, z = (0.85, 0.2) if ch == "⟨" else (0.15, 0.8)
        return Box(w, -top, bot, stroke([(a * w, top), (z * w, mid), (a * w, bot)], lw))
    return glyph("R", ch, size)


def fenced(body, beg, end, size):
    axis = -AXIS * size
    # Ban chieu cao toi thieu 0.77 em -> ngoac don dong cao 20pt, pos=-14 giong MathType
    half = max(body.a + axis, body.d - axis, 0.77 * size)
    extra = 0.06 * size if half > 0.82 * size else 0.0
    top, bot = axis - half - extra, axis + half + extra
    parts = []
    if beg:
        parts.append(_delim(beg, top, bot, size))
        parts.append(space((0.10 if beg in "{[" and not end else 0.03) * size))
    parts.append(body)
    if end:
        parts.append(space(0.03 * size))
        parts.append(_delim(end, top, bot, size))
    return hbox(parts)


def over_mark(body, kind, size):
    """Gach tren, gach duoi, mu goc, cung, vec-to."""
    lw = 0.048 * size
    w = max(body.w, 0.45 * size)
    b = Box(w)
    b.put(body, (w - body.w) / 2, 0)
    top = -max(body.a, 0.48 * size) - 0.10 * size
    if kind == "under":
        y = body.d + 0.10 * size
        b.ops.append(rect(0, y, w, y + lw))
        b.d = y + lw
        return b
    if kind == "bar":
        b.ops.append(rect(0.02 * size, top - lw, w, top))
        b.a = -top + lw
        return b
    rise = 0.20 * size
    if kind == "hat":
        pts = [(0.03 * w, top), (0.5 * w, top - rise), (0.97 * w, top)]
    elif kind == "arc":
        pts = _curve(20, lambda t: w * (0.02 + 0.96 * t), lambda t: top - rise * math.sin(math.pi * t) ** 0.6)
    elif kind == "tilde":
        pts = _curve(20, lambda t: w * (0.08 + 0.84 * t), lambda t: top - rise / 2 * (1 + math.sin(2 * math.pi * t)))
    else:  # vec
        y = top - rise / 2
        b.ops += stroke([(0.02 * w, y), (w - 0.02 * size, y)], lw)
        pts = [(w - 0.17 * size, y - 0.09 * size), (w, y), (w - 0.17 * size, y + 0.09 * size)]
    b.ops += stroke(pts, lw)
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
            # 150% gian dong ma tran chuan MathType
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
        _, x, y, face, size, raw, adv = op
        key = (face, round(size, 2))
        if key not in fonts:
            name, charset, italic, weight, _tab = _FACES[face]
            lf = struct.pack("<hhhhhBBBBBBBB", -u(size), 0, 0, 0, weight, italic, 0, 0,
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