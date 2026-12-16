"""Make the contract PDF without Microsoft Word (used on Vercel).

stamp/blank.pdf is the form exactly as Word renders it with every field empty, and stamp/layout.json says
where Word puts each field's text (measured from Word's own output by tools/build_stamp.py). Here the typed
values are written onto those pages with the fonts Word embedded, at the positions Word uses.
Needs only pypdf.
"""
import io
import json
import re
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.generic import ContentStream, DecodedStreamObject, NameObject, ArrayObject, DictionaryObject

import generator as G

HERE = Path(__file__).parent
BLANK = HERE / "stamp" / "blank.pdf"
LAYOUT = HERE / "stamp" / "layout.json"
_cache = {}


class StampError(ValueError):
    """A value can't be placed exactly like Word would (too long for its box, unsupported character...)."""


def _layout():
    if "layout" not in _cache:
        _cache["layout"] = json.loads(LAYOUT.read_text())
        _cache["blank"] = BLANK.read_bytes()
    return _cache["layout"]


def _font(L, base):
    f = L["fonts"].get(base)
    if not f:
        raise StampError(f"font {base} missing from the blank")
    return f


def _glyph(f, ch):
    """(font kind, code, width) for a character: the WinAnsi font if it has it, else the Type0 one."""
    for kind in ("simple", "cid"):
        g = f.get(kind, {}).get("map", {}).get(ch)
        if g:
            return kind, g[0], g[1]
    raise StampError(f"the character '{ch}' can't be printed on the contract")


def _glyph_w(f, ch):
    return _glyph(f, ch)[2]


def _spacing(hscale):
    """Word draws "110%" text with glyphs scaled 1.0909 but steps them at exactly 110%."""
    return 1.0 if abs(hscale - 1) < 0.01 else round(hscale * 20) / 20


def _step(size, hscale):
    """How far Word moves per unit of glyph width: it lays text out at the nominal size in half points
    (10pt, at 110%) even though it draws it at 10.02pt, 1.0909..."""
    return (round(size * 2) / 2) / size * _spacing(hscale)


def _width(L, base, size, text, hscale=1.0):
    f = _font(L, base)
    return sum(_glyph_w(f, ch) for ch in text) * size / 1000 * _step(size, hscale)


class _Page:
    def __init__(self):
        self.ops = []
        self.fonts = set()

    def text(self, L, x, y, base, size, color, text, hscale=1.0):
        """y is measured from the top of the page (like Word's layout), x from the left."""
        f = _font(L, base)
        r, g, b = (color >> 16) & 255, (color >> 8) & 255, color & 255
        col = b"0 g" if color == 0 else ("%.4f %.4f %.4f rg" % (r / 255, g / 255, b / 255)).encode()
        # split into runs by font object (WinAnsi or Type0), each placed where the previous ended
        runs = []
        for ch in text:
            kind, code, w = _glyph(f, ch)
            if runs and runs[-1][0] == kind:
                runs[-1][1].append(code); runs[-1][2] += w
            else:
                runs.append([kind, [code], w])
        lf = _step(size, hscale)
        for kind, codes, w in runs:
            res = f[kind]["res"]
            self.fonts.add(res)
            parts = []
            for code in codes:
                if kind == "simple":
                    b = bytes([code]).replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)")
                    parts.append(b"(" + b + b")")
                else:
                    parts.append(b"<%04X>" % code)
                if abs(lf - hscale) > 1e-6:  # extra step so the next glyph lands where Word puts it
                    gw = _glyph_w_code(f[kind], code)
                    parts.append(b"%.3f" % (-gw * (lf - hscale) / hscale))
            self.ops.append(b"BT\n/%s %.3f Tf\n%.4f 0 0 1 %.3f %.3f Tm\n%s\n[%s] TJ\nET\n" % (
                res.encode(), size, hscale, x, PAGE_H - y, col, b" ".join(parts)))
            x += w * size / 1000 * lf


def _glyph_w_code(fk, code):
    for ch, (c, w) in fk["map"].items():
        if c == code:
            return w
    return 0


PAGE_H = 841.92


def _segments(key, value):
    """Split a value into (text, superscript?) parts like the Word generator does."""
    if key.startswith(G.SUPERSCRIPT_KEYS) and G.ORDINAL.search(value):
        out, last = [], 0
        for m in G.ORDINAL.finditer(value):
            out += [(value[last:m.start()], False), (m.group(0), True)]
            last = m.end()
        out.append((value[last:], False))
        return [s for s in out if s[0]]
    return [(value, False)]


def _limit(box, x):
    """Right-hand limit for text starting at x in a bordered box (same padding as on the left)."""
    if box and box[0] is not None and box[2] is not None:
        return box[2] - (x - box[0])
    return None


def _wrap(L, base, size, hs, x0, right, text):
    """Break text into lines the way Word does: at spaces (and after hyphens), a word goes to the next
    line when it would end past the right edge; a word longer than the line is split."""
    words = re.findall(r"\S+-|\S+|\s+", text)
    lines, cur = [], ""
    for w in words:
        trial = (cur + w)
        if not cur or w.isspace() or x0 + _width(L, base, size, trial.rstrip(" "), hs) <= right:
            cur = trial
        else:
            lines.append(cur.rstrip(" "))
            cur = w
        while x0 + _width(L, base, size, cur.rstrip(" "), hs) > right and len(cur.rstrip(" ")) > 1:
            n = len(cur)
            while n > 1 and x0 + _width(L, base, size, cur[:n], hs) > right:
                n -= 1
            lines.append(cur[:n])
            cur = cur[n:]
    lines.append(cur.rstrip(" "))
    return lines


def _multi(L, values, m, info, page, field_name):
    slots = len([k for k in values if k.startswith(m + "__")])
    texts = [values.get(f"{m}__{n}", "") for n in range(1, slots + 1)]
    k = max([n + 1 for n, t in enumerate(texts) if t] or [0])
    if not k:
        return
    st = info["states"][str(k)]
    base, size, hs = info["font"], info["size"], info["hs"]
    lines = []  # (slot index, text, continuation?)
    for j in range(k):
        x = st[j][0]
        if "right" in info:
            subs = _wrap(L, base, size, hs, x, info["right"], texts[j])
        else:
            subs = [texts[j]]
            lim = _limit(info.get("box"), x)
            if lim is not None and x + _width(L, base, size, texts[j], hs) > lim + 0.01:
                raise StampError(f"a line of '{field_name}' is too long for its box on the contract")
        lines += [(j, t, n > 0) for n, t in enumerate(subs)]
    # line spacing of each slot paragraph (wrapped lines use their own paragraph's spacing)
    full = info["states"][str(len(info["states"]))]
    gp = [full[j + 1][1] - full[j][1] for j in range(len(full) - 1)] or [info.get("pitch", 0)]
    gp.append(gp[-1])
    # a wrapped line uses its own paragraph's spacing; next to a differently set paragraph, the previous one's
    lp = [gp[j] if j + 1 >= len(full) or abs(full[j + 1][0] - full[j][0]) < 0.05 or j == 0 else gp[j - 1]
          for j in range(len(gp))]
    extra = sum(lp[j] for j, _, cont in lines if cont)
    y = st[0][1] - info.get("alpha", 0) * extra
    box = info.get("box") or [None] * 4
    sup = info.get("sup")
    prev = None
    for j, text, cont in lines:
        if prev is not None:
            y += lp[prev] if cont else gp[prev]
        prev = j
        if box[3] is not None and y > box[3] - 0.2 * size + 0.01:
            raise StampError(f"'{field_name}' has too many lines for its box on the contract")
        x = st[j][0]
        for part, is_sup in _segments(m, text):
            sz, dy = (sup["size"], -sup["rise"]) if is_sup and sup else (size, 0.0)
            page(info["p"]).text(L, x, y + dy, base, sz, info["color"], part, hs)
            x += _width(L, base, sz, part, hs)


def _check_fits(L, key, f, v, width, x, x0):
    """Refuse text that Word would wrap onto a second line: that page would no longer match Word's."""
    too_long = False
    if key in G.FIT_BOXES or G.VEH_KEY.match(key):
        # these shrink to fit, down to 5pt; past that Word wraps
        m = G.VEH_KEY.match(key)
        avail, font = (G.VEH_COL_PT[int(m.group(1)) - 1], G.VEH_FONT_PT) if m else G.FIT_BOXES[key]
        too_long = (G._fit_size(key, v) or font) <= 5.0 and G._arial_width(v, 5.0) > avail
    elif "max_w" in f:
        too_long = _width(L, f["font"], f["size"], v.rstrip(" "), f["hs"]) > f["max_w"] + 0.001
    elif f.get("shift") == 0:
        lim = _limit(f.get("box"), x)
        too_long = lim is not None and x0 + width > lim + 0.01
    if too_long:
        hint = " (put the full name in Full description)" if re.fullmatch(r"[va]\d+_1", key) else ""
        raise StampError(f"\"{_label(key)}\" is too long for its box on the contract{hint}")


def _label(key):
    import fields as FD
    m = re.fullmatch(r"([va])(\d+)_(\d)", key)
    if m:   # a cell of the vehicle / ancillary table
        what = "Vehicle" if m.group(1) == "v" else "Ancillary row"
        return f"{what} {m.group(2)} - {FD.VEHICLE_COLS[int(m.group(3)) - 1]}"
    labels = {f["key"]: f["label"] for f in FD.ALL_FIELDS}
    base = re.sub(r"__\d+$", "", key)
    for k in (key, base, re.sub(r"_(day|month|year|count|each|freq|amount)$", "", base)):
        if k in labels:
            return labels[k]
    return key


def stamp(data):
    """Return the contract PDF (bytes) for the form data."""
    L = _layout()
    values = G.expand(data)
    for k, v in values.items():
        if "\n" in v:
            raise StampError("an address has more lines than the box on the contract")
    use_op7 = bool(values.get("op_address__7"))
    use_freq = bool(values.get("f1_freq"))
    pages = {}

    def page(p):
        return pages.setdefault(p, _Page())

    dep_keys = {k for line in L["dep"].values() for k in line["fields"]}
    for key, f in L["fields"].items():
        v = values.get(key, "")
        if not v or key in dep_keys:
            continue
        base, size, hs, x, y = f["font"], f["size"], f["hs"], f["x"], f["y"]
        if use_op7 and "y_op7" in f:
            x, y = f["x_op7"], f["y_op7"]
        for dk, (dx, dy_) in f.get("moves", {}).items():  # e.g. the row grows when another cell is filled
            if values.get(dk):
                x, y = x + dx, y + dy_
        fit = G._fit_size(key, v)
        if fit:
            m = L["fit"].get(key, {}).get(str(float(fit)))
            if not m:
                raise StampError(f"no measurement for {key} at {fit}pt")
            x, y, size, hs = m["x"], m["y"], m["size"], m["hs"]
        sup = None
        parts, width = [], 0.0
        for text, is_sup in _segments(key, v):
            sz, dy = (sup["size"], -sup["rise"]) if is_sup and sup else (size, 0.0)
            parts.append((text, sz, dy))
            width += _width(L, base, sz, text, hs)
        x0 = x + f.get("shift", 0) * (width - _width(L, base, size, "H", hs))
        _check_fits(L, key, f, v, width, x, x0)
        for text, sz, dy in parts:
            page(f["p"]).text(L, x0, y + dy, base, sz, f["color"], text, hs)
            x0 += _width(L, base, sz, text, hs)

    for m, info in L["multi"].items():
        _multi(L, values, m, info, page, m)

    # lines where the field moves the fixed words around it
    for line in L["dep"].values():
        widths = {}
        for k, f in line["fields"].items():
            v = values.get(k, "")
            widths[k] = _width(L, f["font"], f["size"], v, f["hs"]) if v else 0.0
            if v and "max_w" in f and _width(L, f["font"], f["size"], v.rstrip(" "), f["hs"]) > f["max_w"] + 0.001:
                raise StampError(f"\"{_label(k)}\" is too long for its box on the contract")
        for k, f in line["fields"].items():
            v = values.get(k, "")
            if not v:
                continue
            x = f["x"] + f.get("shift", 0) * (widths[k] - f["adv_h"]) + sum(widths[a] for a in f["after"])
            page(f["p"]).text(L, x, f["y"], f["font"], f["size"], f["color"], v, f["hs"])
        p = next(iter(line["fields"].values()))["p"]
        for g in line["glyphs"]:
            x, y = g["x"], g["y"]
            for k, mv in g["move"].items():
                if values.get(k):
                    x += mv["jump"] + mv["slope"] * widths[k]
                    y += mv["dy"]
            page(p).text(L, x, y, g["font"], g["size"], g["color"], g["c"], g["hs"])

    # assemble: the blank's pages (with the variants Word makes when those fields are filled)
    reader = PdfReader(io.BytesIO(_cache["blank"]))
    writer = PdfWriter()
    font_refs = None
    for p in range(L["form_pages"]):
        src = p
        if p == 1 and use_op7:
            src = L["pages"]["op7"]
        if p == 3 and use_freq:
            src = L["pages"]["freq"]
        writer.add_page(reader.pages[src])
        pg = writer.pages[p]
        if font_refs is None:  # page 1 carries every embedded font under fixed names (see build_stamp)
            font_refs = pg["/Resources"]["/Font"].get_object()
        st = pages.get(p)
        if not st or not st.ops:
            continue
        res = pg["/Resources"]
        fonts = res.get("/Font")
        if fonts is None:
            fonts = DictionaryObject()
            res[NameObject("/Font")] = fonts
        fonts = fonts.get_object()
        for name in st.fonts:
            fonts[NameObject("/" + name)] = font_refs.raw_get("/" + name)
        stream = DecodedStreamObject()
        stream.set_data(b"Q\nq\n" + b"".join(st.ops) + b"Q\n")
        pre = DecodedStreamObject()
        pre.set_data(b"q\n")
        old = pg["/Contents"]
        old = list(old) if isinstance(old.get_object(), ArrayObject) else [pg.raw_get("/Contents")]
        pg[NameObject("/Contents")] = ArrayObject(
            [writer._add_object(pre)] + old + [writer._add_object(stream)])
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()
