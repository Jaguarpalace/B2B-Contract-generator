"""Build the files the web version (Vercel) needs to make contracts without Microsoft Word.

Run on a PC with Word, after any change to template.docx:   python tools/build_stamp.py

Word renders the form with every field empty (the "blank"), plus probe versions with marker text, and
this script measures exactly where Word puts each field's text (page, baseline, start, alignment, font,
size). stamp.py then writes typed values onto Word's own blank page, using the fonts Word embedded.
Output: stamp/blank.pdf and stamp/layout.json
"""
import collections
import json
import re
import sys
import warnings
from pathlib import Path

import pymupdf

warnings.filterwarnings("ignore")
HERE = Path(__file__).resolve().parent
APP = HERE.parent
sys.path.insert(0, str(APP))
sys.path.insert(0, str(HERE))
import generator as G  # noqa: E402
from probe import KEYS, NBITS, to_pdfs, write_docx  # noqa: E402
import fields as FD  # noqa: E402

OUT = APP / "stamp"
WORK = APP / "data" / "stamp_build"
# fields whose text moves other text on the same line (measured with extra probes)
DEP_LINES = {
    "ma": ["ma_day", "ma_suffix", "ma_month", "ma_year"],
    "ins": ["ins_copy_yes"],
    "drive": ["driving_to"],
}
DEP_FIELDS = [k for ks in DEP_LINES.values() for k in ks]
# fixed text runs on those lines that move, made white in the blank (then deleted from it)
DEP_TEXT = {
    "ins": ["        No"],
    "drive": ["h", "ours to "],
}
VARIANT_KEYS = {"op7": "op_address__7", "freq": "f1_freq"}  # a filled value changes the page itself
SUP_KEYS = G.SUPERSCRIPT_KEYS
FIT_KEYS = [k for k in KEYS if G.VEH_KEY.match(k)] + list(G.FIT_BOXES)
FIT_SIZES = [x / 2 for x in range(10, 18)]  # 5.0 .. 8.5 pt
LIM_STEPS = list(range(-8, 9))
DEP_LIM_KEYS = ["driving_to"]  # typed by the user (the others come from dates / Yes-No)
DEP_LIM_MAX = 24
OLD_LAYOUT = OUT / "layout.json"  # the previous build supplies first guesses for the limit probes


def wnom_blank(base, ch):
    """Nominal glyph width (1000 units) from the previous build's font table."""
    f = json.loads(OLD_LAYOUT.read_text(encoding="utf-8"))["fonts"][base]
    for kind in ("simple", "cid"):
        g = f.get(kind, {}).get("map", {}).get(ch)
        if g:
            return g[1]
    raise KeyError((base, ch))
# multi-line boxes: where each line goes depends on how many lines are filled (some sit at the bottom)
MULTI = {f["key"]: len(f["target"][1]) for f in FD.ALL_FIELDS if f["kind"] == "multi"}
MULTI_KEYS = {f"{m}__{n}" for m, s in MULTI.items() for n in range(1, s + 1)}
WRAP = ["ins_name_address", "misc_cost", "services_details"]  # text boxes where long lines wrap
WRAP_SEEDS = list(range(12))
WRAP_WORDS = ("the of and to a in for is on that by this with you it not or be are from at as your all have new more "
              "an was we will home can us about if page my has search free but our one other do no information time "
              "they site he up may what which Fairview Limited Insurance Admiral Gibraltar 2nd Floor 23 Ocean Village "
              "(FCA) No. 311649, Ty David Street Cardiff CF10 2EH warranty mechanical approved garage records accurate "
              "performed third parties outside approval covered consequences £100.00 x5 deposit = VAT. One-week "
              "advance payment required + 12/05/2027 WWW MMM iii lll").split()


def wrap_text(seed):
    import random
    rnd = random.Random(seed)
    return " ".join(rnd.choice(WRAP_WORDS) for _ in range(110))
SHEET = "".join(chr(c) for c in range(32, 127)) + bytes(range(0xA1, 0x100)).decode("cp1252") + "€–—‘’“”•…™‚„†‡ˆ‰Š‹ŒŽ˜šœžŸ"


# ---------------------------------------------------------------- docx tweaks used for the blank
def whiten(xml):
    """Make the moving fixed text of the dependent lines white (kept for layout, removed afterwards)."""
    def white_run(run):
        if "<w:rPr>" in run:
            run = re.sub(r"<w:color [^>]*/>", "", run)
            return run.replace("<w:rPr>", '<w:rPr><w:color w:val="FEFEFE"/>', 1)
        return re.sub(r"(<w:r(?: [^>]*)?>)", r'\1<w:rPr><w:color w:val="FEFEFE"/></w:rPr>', run, count=1)

    # ma line: every run after "[ " up to the end of the paragraph
    i = xml.find("{{ma_day}}")
    start = max(xml.rfind("<w:r>", 0, i), xml.rfind("<w:r ", 0, i))
    end = xml.find("</w:p>", i)
    seg = re.sub(r"<w:r(?: [^>]*)?>.*?</w:r>", lambda m: white_run(m.group(0)), xml[start:end], flags=re.S)
    xml = xml[:start] + seg + xml[end:]
    for line, texts in DEP_TEXT.items():
        anchor = xml.find("{{%s}}" % DEP_LINES[line][0])
        p0 = xml.rfind("<w:p ", 0, anchor)
        p1 = xml.find("</w:p>", anchor)
        para = xml[p0:p1]
        for t in texts:
            para = re.sub(r"<w:r(?: [^>]*)?>(?:(?!<w:r[ >]).)*?<w:t[^>]*>%s</w:t></w:r>" % re.escape(t),
                          lambda m: white_run(m.group(0)), para, count=1, flags=re.S)
        xml = xml[:p0] + para + xml[p1:]
    return xml


def add_font_sheet(xml):
    """Extra last page using every character in every font/style of the form, so Word embeds them all."""
    paras = []
    for font in ("Arial", "Calibri"):
        for bold in (False, True):
            for sup in (False, True):
                rpr = '<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s"/>%s%s<w:sz w:val="18"/></w:rPr>' % (
                    font, font, font, "<w:b/>" if bold else "", '<w:vertAlign w:val="superscript"/>' if sup else "")
                paras.append('<w:p><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (
                    rpr, SHEET.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")))
    brk = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    i = xml.rfind("<w:sectPr")
    return xml[:i] + brk + "".join(paras) + xml[i:]


# ---------------------------------------------------------------- reading Word's PDFs
def chars(path, pages=None):
    """Every glyph Word drew: char, origin (from the top-left), font, font size (Tf) and horizontal scale."""
    d = pymupdf.open(path)
    out = []
    for pg in d:
        if pages is not None and pg.number not in pages:
            continue
        for t in pg.get_texttrace():
            if t["type"] != 0 or not t["chars"]:
                continue
            tf = t["bbox"][3] - t["bbox"][1]  # vertical size = the Tf size
            r, g, b = (round(v * 255) for v in t["color"][:3]) if len(t["color"]) >= 3 else (0, 0, 0)
            for u, gid, origin, bbox in t["chars"]:
                out.append(dict(p=pg.number, c=chr(u), x=origin[0], y=origin[1], font=t["font"], size=tf,
                                hs=t["size"] / tf if tf else 1.0, color=(r << 16) | (g << 8) | b))
    return out


def kchar(c):
    return (c["p"], c["c"], round(c["x"], 2), round(c["y"], 2))


def decode_bits(prefix, keys):
    """Probe i puts 'H' in field n when bit i of n is set (space otherwise): recover each field's H."""
    base = collections.Counter(kchar(c) for c in chars(WORK / f"{prefix}space.pdf"))
    pos = {}
    for b in range(NBITS):
        cnt = collections.Counter()
        for c in chars(WORK / f"{prefix}bit{b}.pdf"):
            k = kchar(c)
            cnt[k] += 1
            if c["c"] == "H" and cnt[k] > base.get(k, 0):
                e = pos.setdefault((c["p"], k[2], k[3]), [0, c])
                e[0] |= 1 << b
    by_code = collections.defaultdict(list)
    for bits, c in pos.values():
        by_code[bits].append(c)
    return {k: by_code[i + 1][0] for i, k in enumerate(keys) if len(by_code.get(i + 1, [])) == 1}


def nearest_h(path, ref, pages):
    """The H glyphs on the baseline of ref, nearest first."""
    hs = [c for c in chars(path, pages) if c["c"] == "H" and c["p"] == ref["p"] and abs(c["y"] - ref["y"]) < 0.05]
    return sorted(hs, key=lambda c: abs(c["x"] - ref["x"]))


# ---------------------------------------------------------------- fonts in the blank
def _cmap(text):
    """ToUnicode CMap -> {cid: unicode char}"""
    out = {}
    for blk in re.findall(r"beginbfchar(.*?)endbfchar", text, re.S):
        for c, u in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            out[int(c, 16)] = bytes.fromhex(u).decode("utf-16-be")
    for blk in re.findall(r"beginbfrange(.*?)endbfrange", text, re.S):
        for a, b, rest in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]+>)", blk):
            cids = range(int(a, 16), int(b, 16) + 1)
            if rest.startswith("["):
                for c, u in zip(cids, re.findall(r"<([0-9A-Fa-f]+)>", rest)):
                    out[c] = bytes.fromhex(u).decode("utf-16-be")
            else:
                u0 = int(rest[1:-1], 16)
                for n, c in enumerate(cids):
                    out[c] = chr(u0 + n)
    return out


def _cid_widths(arr, dw):
    arr = arr.strip()
    if arr.startswith("["):
        arr = arr[1:arr.rindex("]")]
    toks = re.findall(r"\[|\]|-?[\d.]+", arr)
    w, i = {}, 0
    while i < len(toks):
        c = int(toks[i])
        if toks[i + 1] == "[":
            j = i + 2
            while toks[j] != "]":
                w[c] = float(toks[j]); c += 1; j += 1
            i = j + 1
        else:
            for cc in range(c, int(toks[i + 1]) + 1):
                w[cc] = float(toks[i + 2])
            i += 3
    return w


def font_table(pdf):
    """Fonts Word embedded, per face: the simple (WinAnsi) font and the Type0 (Identity-H) one."""
    d = pymupdf.open(pdf)
    faces = {}

    def ref(o, key):
        m = re.search(r"/%s (\d+) 0 R" % key, o)
        return int(m.group(1)) if m else None

    for x in range(1, d.xref_length()):
        o = d.xref_object(x, compressed=True)
        if "/Type/Font" not in o:
            continue
        m = re.search(r"/BaseFont/(?:\w+\+)?([\w-]+)", o)
        if not m:
            continue
        base = m.group(1)
        if "/Subtype/TrueType" in o:
            fc = int(re.search(r"/FirstChar (\d+)", o).group(1))
            wr = re.search(r"/Widths (\d+) 0 R|/Widths\[([^\]]*)\]", o)
            arr = d.xref_object(int(wr.group(1))) if wr.group(1) else wr.group(2)
            ws = [float(v) for v in re.findall(r"-?[\d.]+", arr)]
            chars_ = {}
            for i, w in enumerate(ws):
                if w:
                    try:
                        chars_[bytes([fc + i]).decode("cp1252")] = [fc + i, w]
                    except UnicodeDecodeError:
                        pass
            faces.setdefault(base, {})["simple"] = dict(xref=x, map=chars_)
        elif "/Subtype/Type0" in o:
            desc = d.xref_object(int(re.search(r"/DescendantFonts\s*\[?\s*(\d+) 0 R", o).group(1)), compressed=True)
            if desc.strip().startswith("["):  # an indirect array holding the CIDFont reference
                desc = d.xref_object(int(re.search(r"(\d+) 0 R", desc).group(1)), compressed=True)
            dwm = re.search(r"/DW (\d+)", desc)
            wr = re.search(r"/W (\d+) 0 R|/W(\[.*\])", desc)
            arr = (d.xref_object(int(wr.group(1))) if wr.group(1) else wr.group(2)) if wr else "[]"
            widths = _cid_widths(arr, int(dwm.group(1)) if dwm else 1000)
            uni = _cmap(d.xref_stream(ref(o, "ToUnicode")).decode("latin1"))
            chars_ = {u: [cid, widths.get(cid, int(dwm.group(1)) if dwm else 1000)] for cid, u in uni.items()}
            faces.setdefault(base, {})["cid"] = dict(xref=x, map=chars_)
    return faces


def segments(pdf):
    """Vertical and horizontal border segments Word drew on each page: {page: (verticals, horizontals)}"""
    d = pymupdf.open(pdf)
    out = {}
    for pg in d:
        vs, hs = [], []
        for dr in pg.get_drawings():
            for it in dr["items"]:
                if it[0] == "l":
                    a, b = it[1], it[2]
                    if abs(a.x - b.x) < 0.5:
                        vs.append((a.x, min(a.y, b.y), max(a.y, b.y)))
                    elif abs(a.y - b.y) < 0.5:
                        hs.append((a.y, min(a.x, b.x), max(a.x, b.x)))
                elif it[0] == "re":
                    r = it[1]
                    if r.width < 2.5:
                        vs.append(((r.x0 + r.x1) / 2, r.y0, r.y1))
                    elif r.height < 2.5:
                        hs.append(((r.y0 + r.y1) / 2, r.x0, r.x1))
                    else:
                        vs += [(r.x0, r.y0, r.y1), (r.x1, r.y0, r.y1)]
                        hs += [(r.y0, r.x0, r.x1), (r.y1, r.x0, r.x1)]
        out[pg.number] = (vs, hs)
    return out


def box_around(segs, p, x, y, size):
    """The border box around a text position: [left, top, right, bottom] (None where nothing found)."""
    vs, hs = segs[p]
    yt, yb = y - size * 0.7, y
    rights = [v[0] for v in vs if v[0] > x + 0.5 and v[1] <= yt and v[2] >= yb]
    lefts = [v[0] for v in vs if v[0] < x - 0.2 and v[1] <= yt and v[2] >= yb]
    l = max(lefts) if lefts else None
    r = min(rights) if rights else None
    xm = x + 1
    bots = [h[0] for h in hs if h[0] > y and h[1] <= xm <= h[2]]
    tops = [h[0] for h in hs if h[0] < y - size * 0.7 and h[1] <= xm <= h[2]]
    return [l, max(tops) if tops else None, r, min(bots) if bots else None]


def main():
    WORK.mkdir(parents=True, exist_ok=True)
    OUT.mkdir(exist_ok=True)
    docs = []

    def add(name, values, hook=None, pre=None):
        p = WORK / f"{name}.docx"
        write_docx(values, p, hook, pre)
        docs.append(p)

    filled_variant = {"op_address__7": "\u00a0", "f1_freq": "\u00a0"}
    # the blanks: plain, and with the page-changing fields filled (their text is then whitened out)
    add("blank", {}, add_font_sheet, whiten)
    add("blank_var", filled_variant, None, whiten)
    add("check_var", {"op_address__7": "H", "f1_freq": "H"}, None, whiten)
    for prefix, extra in (("", {}), ("v_", {"op_address__7": "H"})):
        add(f"{prefix}space", {**{k: " " for k in KEYS if k not in MULTI_KEYS}, **extra})
        for b in range(NBITS):
            add(f"{prefix}bit{b}", {**{k: ("H" if ((i + 1) >> b) & 1 else " ") for i, k in enumerate(KEYS)
                                       if k not in MULTI_KEYS}, **extra})
    for m, n in MULTI.items():
        for k in range(1, n + 1):
            add(f"multi_{m}_{k}", {f"{m}__{j}": "H" for j in range(1, k + 1)})
    for m in WRAP:
        for j in range(len(WRAP_SEEDS)):
            add(f"wrap_{m}_{j}", {f"{m}__1": wrap_text(j)})
    add("ii", {k: "I" for k in KEYS if k not in DEP_FIELDS and k not in MULTI_KEYS})
    add("dep0", {})
    for n in range(1, DEP_LIM_MAX + 1):  # how much a typed dependent field holds before Word wraps it
        for k in DEP_LIM_KEYS:
            add(f"deplim_{k}_{n}", {k: "i" * n})
    # fields that move when a dependent field is filled (e.g. a taller table row)
    allh = {k: "H" for k in KEYS if k not in DEP_FIELDS and k not in MULTI_KEYS and k not in VARIANT_KEYS.values()}
    add("depall0", allh)
    for k in DEP_FIELDS:
        add(f"depall_{k}", {**allh, k: "H"})
    # line length limit of each box: runs of 'i' around a guess, longest one Word keeps on one line
    if OLD_LAYOUT.exists():
        old_l = json.loads(OLD_LAYOUT.read_text(encoding="utf-8"))
        guesses = {}
        for k, f in old_l["fields"].items():
            if k in FIT_KEYS or not f.get("box") or None in f["box"]:
                continue
            l, t, r, b = f["box"]
            wi = wnom_blank(f["font"], "i") * f["size"] * f.get("hs", 1) / 1000
            guesses[k] = (max(1, int((r - l - 2 * max(f["x"] - l, 2.5)) / wi)), wi)
        for j in LIM_STEPS:
            add(f"lim_{j}", {k: "i" * max(1, n + j) for k, (n, wi) in guesses.items()})
    for k in DEP_FIELDS:
        add(f"dep_{k}_1", {k: "H"})
        add(f"dep_{k}_2", {k: "HH"})
    add("sup", {k: "2nd" for k in KEYS if k.startswith(SUP_KEYS)})
    real_fit = G._fit_size
    for s in FIT_SIZES:
        G._fit_size = lambda key, text, s=s: s if key in FIT_KEYS and text else None
        add(f"fit_{s}", {k: "H" for k in FIT_KEYS})
    G._fit_size = real_fit
    print(f"Word is rendering {len(docs)} probe documents...")
    to_pdfs(docs)

    # ---- blank: drop the font-sheet page, delete the whitened text
    blank = pymupdf.open(WORK / "blank.pdf")
    nform = len(blank) - 1
    var = pymupdf.open(WORK / "blank_var.pdf")
    blank.insert_pdf(var, from_page=1, to_page=1)  # page 2 with 7 address lines
    blank.insert_pdf(var, from_page=3, to_page=3)  # page 4 with the payment frequency filled
    pages = {"op7": nform, "freq": nform + 1}  # after the font-sheet page is deleted
    for pno in range(len(blank)):
        if pno == nform:
            continue
        pg = blank[pno]
        pg.clean_contents()
        for xref in pg.get_contents():
            s = blank.xref_stream(xref).decode("latin1")
            # text blocks drawn in the marker colour (0.996 grey, written "0.996 g" or ".996 g")
            s2 = re.sub(r"BT\b(?:(?!\bET\b).)*?(?<![\d.])0?\.996 g(?:(?!\bET\b).)*?\bET\b", "", s, flags=re.S)
            s2 = re.sub(r"(?<![\d.])0?\.996 g\s+0?\.996 G\s+BT\b.*?\bET\b", "", s2, flags=re.S)
            if s2 != s:
                blank.update_stream(xref, s2.encode("latin1"))
    # ---- measurements
    found = decode_bits("", KEYS)
    found_v = decode_bits("v_", KEYS)
    layout = {"pages": pages, "form_pages": nform, "fields": {}}
    ii = chars(WORK / "ii.pdf")
    fonts_w = font_table(WORK / "blank.pdf")

    def wnom(base, ch):
        for kind in ("simple", "cid"):
            g = fonts_w.get(base, {}).get(kind, {}).get("map", {}).get(ch)
            if g:
                return g[1]
        raise KeyError((base, ch))

    for k in KEYS:
        if k in DEP_FIELDS or k in MULTI_KEYS:
            continue
        c = found.get(k)
        if not c:
            print("  !! not found:", k)
            continue
        f = dict(p=c["p"], x=round(c["x"], 3), y=round(c["y"], 3), font=c["font"], size=round(c["size"], 3),
                 hs=round(c["hs"], 4), color=c["color"])
        # alignment: where an 'I' starts compared with an 'H' (different widths) in the same field
        cand = [i for i in ii if i["c"] == "I" and i["p"] == c["p"] and abs(i["y"] - c["y"]) < 0.05
                and abs(i["x"] - c["x"]) < 0.5 * c["size"] * c["hs"] + 0.5]
        if cand:
            i = min(cand, key=lambda i: abs(i["x"] - c["x"]))
            k_ = c["size"] * c["hs"] / 1000
            dw = (wnom(c["font"], "I") - wnom(c["font"], "H")) * k_
            f["shift"] = round(round((i["x"] - c["x"]) / dw * 2) / 2, 2)
        else:
            print("  !! no alignment for", k)
        cv = found_v.get(k)
        if cv and c["p"] == 1 and (abs(cv["y"] - c["y"]) > 0.01 or abs(cv["x"] - c["x"]) > 0.01):
            f["y_op7"] = round(cv["y"], 3)
            f["x_op7"] = round(cv["x"], 3)
        layout["fields"][k] = f
    # other fields that move when a dependent field is filled
    d0 = [c for c in chars(WORK / "depall0.pdf") if c["c"] == "H"]
    for dk in DEP_FIELDS:
        d1 = [c for c in chars(WORK / f"depall_{dk}.pdf") if c["c"] == "H"]
        for k, f in layout["fields"].items():
            a = [c for c in d0 if c["p"] == f["p"] and abs(c["x"] - f["x"]) < 0.05 and abs(c["y"] - f["y"]) < 0.05]
            if not a:
                continue
            b = [c for c in d1 if c["p"] == f["p"] and abs(c["x"] - f["x"]) < 2 and abs(c["y"] - f["y"]) < 2]
            if not b:
                print("  !! lost", k, "when", dk, "filled"); continue
            m = min(b, key=lambda c: abs(c["x"] - f["x"]) + abs(c["y"] - f["y"]))
            dx, dy = round(m["x"] - f["x"], 3), round(m["y"] - f["y"], 3)
            if abs(dx) > 0.005 or abs(dy) > 0.005:
                f.setdefault("moves", {})[dk] = [dx, dy]
                print(f"  {k} moves {dx},{dy} when {dk} is filled")
    # line length limits
    lim_files = {j: WORK / f"lim_{j}.pdf" for j in LIM_STEPS}
    if all(f.exists() for f in lim_files.values()) and OLD_LAYOUT.exists():
        lim_chars = {j: [c for c in chars(fp) if c["c"] == "i"] for j, fp in lim_files.items()}
        old_l = json.loads(OLD_LAYOUT.read_text(encoding="utf-8"))
        for k, f in layout["fields"].items():
            of = old_l["fields"].get(k)
            if k in FIT_KEYS or not of or not of.get("box") or None in of["box"]:
                continue
            l, t, r, b = of["box"]
            wi = wnom_blank(of["font"], "i") * of["size"] * of.get("hs", 1) / 1000
            n0 = max(1, int((r - l - 2 * max(of["x"] - l, 2.5)) / wi))
            best = None
            for j in LIM_STEPS:
                n = max(1, n0 + j)
                inside = [c for c in lim_chars[j] if c["p"] == f["p"] and l - 1 < c["x"] < r + 1 and t - 1 < c["y"] < b + 1]
                rows = {round(c["y"], 1) for c in inside}
                if len(rows) == 1 and len(inside) == n:
                    best = n
                elif best is not None:
                    break
            if best is None or best == max(1, n0 + LIM_STEPS[-1]):
                print("  !! limit not found for", k, best, n0)
                continue
            k_ = round(f["size"] * 2) / 2 * (1.0 if abs(f["hs"] - 1) < 0.01 else round(f["hs"] * 20) / 20) / 1000
            f["max_w"] = round(best * wnom(f["font"], "i") * k_, 3)  # widest run known to stay on one line
    # dependent lines: moving glyph x = x_empty + sum over filled fields (jump + slope * width), y may step
    layout["dep"] = {}
    dep0 = chars(WORK / "dep0.pdf")
    b0 = collections.Counter(kchar(c) for c in dep0)

    def line_glyphs(cs, pno, ys, drop_new_h):
        out = [c for c in cs if c["p"] == pno and c["c"] != " " and any(abs(c["y"] - y) < 4 for y in ys)]
        if drop_new_h:
            out = [c for c in out if not (c["c"] == "H" and not b0.get(kchar(c)))]
        return sorted(out, key=lambda c: c["x"])

    for line, keys in DEP_LINES.items():
        info = {"fields": {}, "glyphs": []}
        for n, k in enumerate(keys):
            new1 = [c for c in chars(WORK / f"dep_{k}_1.pdf") if c["c"] == "H" and not b0.get(kchar(c))]
            new2 = sorted([c for c in chars(WORK / f"dep_{k}_2.pdf") if c["c"] == "H" and not b0.get(kchar(c))],
                          key=lambda c: c["x"])
            h = new1[0]
            adv = new2[1]["x"] - new2[0]["x"]
            info["fields"][k] = dict(p=h["p"], x=round(h["x"], 3), y=round(h["y"], 3), font=h["font"],
                                     size=round(h["size"], 3), hs=round(h["hs"], 4), color=h["color"], adv_h=round(adv, 4),
                                     shift=round((new2[0]["x"] - h["x"]) / adv, 2),
                                     after=keys[:n])  # left-aligned flow: starts after the earlier fields
        f0 = next(iter(info["fields"].values()))
        pno, ys = f0["p"], {f["y"] for f in info["fields"].values()}
        visible = collections.Counter(kchar(c) for c in chars(WORK / "blank.pdf", {pno}) if c["color"] != 0xFEFEFE)
        allc = sorted([c for c in dep0 if c["p"] == pno], key=lambda c: (round(c["y"], 1), c["x"]))
        L0 = line_glyphs(dep0, pno, ys, False)
        probes = {k: [line_glyphs(chars(WORK / f"dep_{k}_{n}.pdf"), pno, ys, True) for n in (1, 2)] for k in keys}
        for k, (l1, l2) in probes.items():
            assert [c["c"] for c in l1] == [c["c"] for c in L0] == [c["c"] for c in l2], (line, k)
        for i, g in enumerate(L0):
            if visible.get(kchar(g)):
                continue
            entry = dict(c=g["c"], x=round(g["x"], 3), y=round(g["y"], 3), font=g["font"], size=round(g["size"], 3),
                         hs=round(g["hs"], 4), color=g["color"], move={})
            nxt = [c for c in allc if abs(c["y"] - g["y"]) < 0.01 and c["x"] > g["x"] + 0.01]
            if nxt:
                entry["next_dx"] = round(min(c["x"] for c in nxt) - g["x"], 3)
            for k in keys:
                w = info["fields"][k]["adv_h"]
                g1, g2 = probes[k][0][i], probes[k][1][i]
                slope = round((g2["x"] - g1["x"]) / w * 2) / 2
                jump = round(g1["x"] - g["x"] - slope * w, 3)
                dy = round(g1["y"] - g["y"], 3)
                if abs(g2["y"] - g1["y"]) > 0.01 or abs((g2["x"] - g1["x"]) - slope * w) > 0.07:
                    print("  !! not linear", line, g["c"], k, g["x"], g1["x"], g2["x"])
                if slope or abs(jump) > 0.005 or abs(dy) > 0.005:
                    entry["move"][k] = dict(slope=slope, jump=jump, dy=dy)
            info["glyphs"].append(entry)
        for k in keys:
            if k not in DEP_LIM_KEYS:
                continue
            f = info["fields"][k]
            best = 0
            for n in range(1, DEP_LIM_MAX + 1):
                ii_ = [c for c in chars(WORK / f"deplim_{k}_{n}.pdf", {pno}) if c["c"] == "i" and not b0.get(kchar(c))]
                if len({round(c["y"], 1) for c in ii_}) == 1 and len(ii_) == n and abs(ii_[0]["y"] - f["y"]) < 0.05:
                    best = n
                else:
                    break
            if best == DEP_LIM_MAX:
                print("  !! limit not reached for", k)
            else:
                k_ = round(f["size"] * 2) / 2 * (1.0 if abs(f["hs"] - 1) < 0.01 else round(f["hs"] * 20) / 20) / 1000
                f["max_w"] = round(best * wnom(f["font"], "i") * k_, 3)
                print(f"  {k}: up to {best} 'i' on one line ({f['max_w']}pt)")
        print(f"  line {line}: {len(info['glyphs'])} moving glyphs", {k: v for g in info["glyphs"][:1] for k, v in g["move"].items()})
        layout["dep"][line] = info
    # shrunk sizes: baseline per size
    fit = {}
    for s in FIT_SIZES:
        hs = chars(WORK / f"fit_{s}.pdf")
        for k in FIT_KEYS:
            c = found.get(k)
            if not c:
                continue
            m = [h for h in hs if h["c"] == "H" and h["p"] == c["p"] and abs(h["x"] - c["x"]) < 6
                 and abs(h["y"] - c["y"]) < 4 and abs(h["size"] - s) < 0.05]
            if m:
                m.sort(key=lambda h: h["x"])
                fit.setdefault(k, {})[str(s)] = dict(x=round(m[0]["x"], 3), y=round(m[0]["y"], 3),
                                                     size=round(m[0]["size"], 3), hs=round(m[0]["hs"], 4))
    layout["fit"] = fit
    segs = segments(WORK / "dep0.pdf")
    for k, f in layout["fields"].items():
        f["box"] = box_around(segs, f["p"], f["x"], f["y"], f["size"])
    # multi-line boxes: slot positions for every number of filled lines; wrap limits for text boxes
    blank0 = collections.Counter(kchar(c) for c in chars(WORK / "dep0.pdf"))
    layout["multi"] = {}
    for m, n in MULTI.items():
        states = {}
        for k in range(1, n + 1):
            hs = sorted([c for c in chars(WORK / f"multi_{m}_{k}.pdf") if c["c"] == "H" and not blank0.get(kchar(c))],
                        key=lambda c: c["y"])
            if len(hs) != k:
                print("  !! multi", m, k, len(hs))
                continue
            states[str(k)] = [[round(c["x"], 3), round(c["y"], 3)] for c in hs]
        h = hs[0]
        info = dict(p=h["p"], font=h["font"], size=round(h["size"], 3), hs=round(h["hs"], 4), color=h["color"],
                    states=states)
        x1, y1 = states["1"][0]
        info["box"] = box_around(segs, h["p"], x1, y1, h["size"])
        if m in WRAP:
            # Word's right edge for line breaks: every break it made is a constraint
            lo, hi = 0.0, 1e9
            sp = 1.0 if abs(h["hs"] - 1) < 0.01 else round(h["hs"] * 20) / 20
            k_ = round(h["size"] * 2) / 2 * sp / 1000  # Word lays out at the nominal size (see stamp._step)
            x0 = states["1"][0][0]
            for j in range(len(WRAP_SEEDS)):
                cs = [c for c in chars(WORK / f"wrap_{m}_{j}.pdf", {h["p"]}) if c["c"] != " " and not blank0.get(kchar(c))]
                rows = collections.defaultdict(list)
                for c in cs:
                    rows[round(c["y"], 1)].append(c)
                words, wi, lines = wrap_text(j).split(), 0, []
                for y in sorted(rows):
                    n, got, cnt = len(rows[y]), [], 0
                    while wi < len(words) and cnt + len(words[wi]) <= n:
                        cnt += len(words[wi]); got.append(words[wi]); wi += 1
                    if cnt != n:
                        break
                    lines.append(got)
                ys = sorted(rows)
                if j == 0:
                    info["pitch"] = round(ys[1] - ys[0], 3)
                    first_y = min(c["y"] for c in rows[ys[0]])
                    nlines = len(ys)
                for a_, b_ in zip(lines, lines[1:]):
                    fit = " ".join(a_)
                    lo = max(lo, x0 + sum(wnom(h["font"], ch) for ch in fit) * k_)
                    hi = min(hi, x0 + sum(wnom(h["font"], ch) for ch in fit + " " + b_[0]) * k_)
            lines = nlines
            info["right"] = round((lo + hi) / 2, 3)
            info["right_range"] = [round(lo, 3), round(hi, 3)]
            info["max_lines"] = lines
            # vertical anchoring: 0 = text grows down from the top, 0.5 = centred, 1 = grows upwards
            info["alpha"] = round((states["1"][0][1] - first_y) / ((lines - 1) * info["pitch"]) * 2) / 2
            print(f"  wrap {m}: right edge {lo:.2f}..{hi:.2f}, {lines} lines visible, pitch {info['pitch']}")
        if m.startswith(SUP_KEYS):  # raised ordinals ("2nd"): size and rise as Word does them
            sup = chars(WORK / "sup.pdf", {h["p"]})
            twos = [c for c in sup if c["c"] == "2" and abs(c["x"] - states["1"][0][0]) < 0.05]
            for t in twos:
                ns = [c for c in sup if c["c"] == "n" and 0 < c["x"] - t["x"] < 10 and 0 < t["y"] - c["y"] < 6]
                if ns:
                    info["sup"] = dict(size=round(ns[0]["size"], 3), rise=round(t["y"] - ns[0]["y"], 3))
                    break
        layout["multi"][m] = info
    # fonts: give every embedded font a fixed name on page 1 so stamp.py can use it on any page
    faces = font_table(WORK / "blank.pdf")
    layout["fonts"] = {}
    names = []
    for base_name, kinds in faces.items():
        for kind, f in kinds.items():
            nm = "SF" + re.sub(r"\W", "", base_name) + ("C" if kind == "cid" else "")
            names.append(f"/{nm} {f['xref']} 0 R")
            layout["fonts"].setdefault(base_name, {})[kind] = dict(res=nm, map=f["map"])
    pg0 = blank[0].xref
    res = blank.xref_get_key(pg0, "Resources")
    if res[0] == "xref":
        rx = int(res[1].split()[0])
        fk = blank.xref_get_key(rx, "Font")
        if fk[0] == "xref":
            fx = int(fk[1].split()[0])
            blank.update_object(fx, blank.xref_object(fx, compressed=True)[:-2] + "".join(names) + ">>")
        else:
            blank.xref_set_key(rx, "Font", fk[1][:-2] + "".join(names) + ">>")
    else:
        fk = blank.xref_get_key(pg0, "Resources/Font")
        blank.xref_set_key(pg0, "Resources/Font", fk[1][:-2] + "".join(names) + ">>")
    left = sum(1 for pg in blank for c in [b"".join(blank.xref_stream(x) for x in pg.get_contents())]
               if re.search(rb"(?<![\d.])0?\.996 g", c))
    if left:
        raise SystemExit(f"marker text left on {left} page(s)")
    blank.delete_page(nform)
    blank.save(OUT / "blank.pdf", garbage=3, deflate=True)
    (OUT / "layout.json").write_text(json.dumps(layout, indent=1))
    print("Saved", OUT / "blank.pdf", "and layout.json:", len(layout["fields"]), "fields")


def match_glyph(path, g):
    cs = [c for c in chars(path, {g["p"]}) if c["c"] == g["c"] and abs(c["y"] - g["y"]) < 0.05]
    if not cs:
        return None
    return min(cs, key=lambda c: abs(c["x"] - g["x"]))["x"]


if __name__ == "__main__":
    main()
