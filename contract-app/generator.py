"""Fill template.docx with values and have Microsoft Word export it to PDF (identical layout)."""
import datetime as dt
import re
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import fields as FD

HERE = Path(__file__).parent
TEMPLATE = HERE / "template.docx"
PLACEHOLDER = re.compile(r"\{\{([a-z0-9_]+)\}\}")
BREAK = '</w:t></w:r><w:r>{rpr}<w:br/><w:t xml:space="preserve">'

MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September",
          "October", "November", "December"]


def _parse_date(s):
    s = (s or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _suffix(day):
    if 11 <= day % 100 <= 13:
        return "TH"
    return {1: "ST", 2: "ND", 3: "RD"}.get(day % 10, "TH")


def expand(data):
    """Turn form values into a flat {placeholder: text} dict."""
    out = {}
    for f in FD.ALL_FIELDS:
        key, kind = f["key"], f["kind"]
        val = data.get(key, "")
        val = "" if val is None else str(val)
        tgt = f["target"]
        if kind == "multi":
            lines = val.replace("\r", "").split("\n")
            slots = len(tgt[1])
            if len(lines) > slots:  # squeeze overflow into the last line slot (as line breaks)
                lines = lines[: slots - 1] + ["\n".join(lines[slots - 1:])]
            for n in range(1, slots + 1):
                out[f"{key}__{n}"] = lines[n - 1] if n <= len(lines) else ""
        elif kind == "chars":
            chars = ["" if c == " " else c for c in val.upper()]
            for n in range(1, len(tgt[1]) + 1):
                out[f"{key}__{n}"] = chars[n - 1] if n <= len(chars) else ""
        elif kind == "date6":
            d = _parse_date(val)
            digits = d.strftime("%d%m%y") if d else re.sub(r"\D", "", val)[:6]
            for n in range(1, 7):
                out[f"{key}__{n}"] = digits[n - 1] if n <= len(digits) else ""
        elif kind == "date" and key == "ma_date":
            d = _parse_date(val)
            out["ma_day"] = str(d.day) if d else ""
            out["ma_suffix"] = _suffix(d.day) if d else ""
            out["ma_month"] = MONTHS[d.month - 1] if d else ""
            out["ma_year"] = d.strftime("%y") if d else ""
        elif key == "ins_copy":
            out["ins_copy_yes"] = "x" if val.lower().startswith("y") else ""
            out["ins_copy_no"] = "x" if val.lower().startswith("n") else ""
        elif key == "hirer_sign_date":
            d = _parse_date(val)
            out[key] = d.strftime("%d/%m/%Y") if d else val
        else:
            out[key] = val
    for prefix, rows_key in (("v", "vehicles"), ("a", "ancillary")):
        rows = data.get(rows_key) or []
        for r in range(1, FD.VEHICLE_ROWS + 1):
            row = rows[r - 1] if r <= len(rows) else []
            for c in range(1, 6):
                out[f"{prefix}{r}_{c}"] = str(row[c - 1]) if c <= len(row) and row[c - 1] is not None else ""
    return out


ORDINAL = re.compile(r"(?<=\d)(st|nd|rd|th)\b", re.I)
SUPERSCRIPT_KEYS = ("op_address", "reg_address", "inv_address")
RPR_AFTER_VERTALIGN = ("<w:rtl", "<w:cs/", "<w:cs ", "<w:em ", "<w:lang", "<w:eastAsianLayout", "<w:specVanish")


def _superscript(rpr):
    rpr = rpr or "<w:rPr></w:rPr>"
    rpr = re.sub(r"<w:vertAlign [^>]*/>", "", rpr)
    pos = min([rpr.find(t) for t in RPR_AFTER_VERTALIGN if rpr.find(t) != -1] + [rpr.rfind("</w:rPr>")])
    return rpr[:pos] + '<w:vertAlign w:val="superscript"/>' + rpr[pos:]


# --- vehicle table: shrink the font only when an entry is too long for its column -------------
VEH_KEY = re.compile(r"[va]\d+_(\d)$")
VEH_COL_PT = [1555 / 20 - 11, 3260 / 20 - 11, 1701 / 20 - 11, 1559 / 20 - 11, 1701 / 20 - 11]  # usable width
VEH_FONT_PT = 9.0


def _arial_width(text, size):
    """Rough Arial text width in points."""
    w = 0.0
    for ch in text:
        if ch in "WM@":
            w += 0.89
        elif ch.isupper():
            w += 0.70
        elif ch.isdigit():
            w += 0.56
        elif ch in " .,:;'|!il/-()":
            w += 0.30
        else:
            w += 0.54
    return w * size


# small single-line boxes that shrink their text when it would not fit: key -> (usable width pt, font pt)
FIT_BOXES = {"f1_day": (25.5, 8.0), "f2_day": (25.5, 8.0)}


def _fit_size(key, text):
    if not text:
        return None
    m = VEH_KEY.match(key)
    if m:
        avail, font = VEH_COL_PT[int(m.group(1)) - 1], VEH_FONT_PT
    elif key in FIT_BOXES:
        avail, font = FIT_BOXES[key]
    else:
        return None
    width = _arial_width(text, font)
    if width <= avail:
        return None
    return max(5.0, int(font * avail / width * 2) / 2)


EMPTY_RUN = re.compile(r"<w:r(?: [^>]*)?>(?:(?!<w:r[ >]).)*?<w:t[^>]*>\{\{([a-z0-9_]+)\}\}</w:t></w:r>", re.S)


def fill_xml(xml, values):
    # a blank value removes its run completely, so the line is exactly like an untouched blank line
    xml = EMPTY_RUN.sub(lambda m: "" if not values.get(m.group(1), "") else m.group(0), xml)

    def rep(m):
        key = m.group(1)
        v = values.get(key, "")
        sup = key.startswith(SUPERSCRIPT_KEYS) and ORDINAL.search(v)
        fit = _fit_size(key, v)
        if "\n" not in v and not sup and not fit:
            return escape(v)
        # find the run properties of the run we are in, so extra lines / superscripts match it
        start = max(xml.rfind("<w:r>", 0, m.start()), xml.rfind("<w:r ", 0, m.start()))
        found = re.search(r"<w:rPr>.*?</w:rPr>", xml[start:m.start()], re.S)
        rpr = found.group(0) if found else ""
        newrun = '</w:t></w:r><w:r>%s<w:t xml:space="preserve">'
        if fit:
            hp = str(int(fit * 2))
            small = re.sub(r'(<w:sz(?:Cs)? w:val=")\d+(")', r"\g<1>%s\g<2>" % hp, rpr)
            return newrun % small + escape(v) + newrun % rpr

        def line(text):
            if not sup:
                return escape(text)
            out, last = [], 0
            for om in ORDINAL.finditer(text):
                out.append(escape(text[last:om.start()]))
                out.append(newrun % _superscript(rpr) + escape(om.group(0)) + newrun % rpr)
                last = om.end()
            out.append(escape(text[last:]))
            return "".join(out)

        br = BREAK.format(rpr=rpr)
        return br.join(line(x) for x in v.split("\n"))
    return PLACEHOLDER.sub(rep, xml)


def make_docx(data, out_docx):
    values = expand(data)
    with zipfile.ZipFile(TEMPLATE) as z:
        items = {n: z.read(n) for n in z.namelist()}
    xml = items["word/document.xml"].decode("utf-8")
    items["word/document.xml"] = fill_xml(xml, values).encode("utf-8")
    with zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)


PS_CONVERT = r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($args[0], $false, $true, $false)
  $d.ExportAsFixedFormat($args[1], 17)
  $d.Close(0)
} finally { $w.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null }
"""


def docx_to_pdf(docx, pdf):
    script = Path(tempfile.gettempdir()) / "fvsl_word_to_pdf.ps1"
    script.write_text(PS_CONVERT, encoding="utf-8")
    r = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
         str(Path(docx).resolve()), str(Path(pdf).resolve())],
        capture_output=True, text=True, timeout=180,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if r.returncode != 0 or not Path(pdf).exists():
        raise RuntimeError("Word could not create the PDF:\n" + (r.stderr or r.stdout))


def generate(data, out_pdf, keep_docx=True):
    out_pdf = Path(out_pdf)
    out_docx = out_pdf.with_suffix(".docx")
    make_docx(data, out_docx)
    docx_to_pdf(out_docx, out_pdf)
    if not keep_docx:
        out_docx.unlink(missing_ok=True)
    return out_pdf
