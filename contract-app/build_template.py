"""
Turns the original filled-in Word contract into template.docx, a copy where every customer/contract
value is replaced by a {{placeholder}}. Fonts, sizes, boxes and positions are left exactly as they are.

Run once:  python build_template.py "path/to/original.docx"
(Only needed again if the original contract layout changes.)
"""
import copy
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

import fields as FD

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {
    "w": W,
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
}
q = lambda tag: "{%s}%s" % (W, tag)

JUNK = ["I can do the job", "job experiences here", "Below is the link", "docs.google.com",
        "I look forward to hearing", "Best Regards", "Mila"]
WS = "  \t"

HERE = Path(__file__).parent


def text_runs(p):
    """Direct text runs of paragraph p (not runs that hold drawings)."""
    out = []
    for r in p.findall("w:r", NS):
        if r.find(".//w:drawing", NS) is not None or r.find(".//mc:AlternateContent", NS) is not None \
                or r.find(".//w:pict", NS) is not None:
            continue
        out.append(r)
    return out


def ptext(p):
    return "".join(t.text or "" for r in text_runs(p) for t in r.findall("w:t", NS))


def run_text(r):
    return "".join(t.text or "" for t in r.findall("w:t", NS))


def first_rpr(p):
    """Formatting of the first run that has real (non-blank) text."""
    runs = [r for r in text_runs(p) if r.find("w:t", NS) is not None]
    for r in [r for r in runs if run_text(r).strip(WS)] or [r for r in runs if run_text(r)]:
        rp = r.find("w:rPr", NS)
        return copy.deepcopy(rp) if rp is not None else None
    return None


def make_run(rpr, text):
    r = etree.Element(q("r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, q("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


class Builder:
    def __init__(self, xml_bytes):
        self.tree = etree.fromstring(xml_bytes)
        # paragraph numbering is taken from the ORIGINAL document, before anything changes
        self.P = self.tree.xpath("//w:p", namespaces=NS)
        self.orig_text = [ptext(p) for p in self.P]
        self.orig_rpr = [first_rpr(p) for p in self.P]
        self.targets = set()

    def rpr_for(self, i, ref=None):
        if self.orig_rpr[i] is not None:
            return self.orig_rpr[i]
        if ref is not None and self.orig_rpr[ref] is not None:
            return self.orig_rpr[ref]
        prp = self.P[i].find("w:pPr/w:rPr", NS)
        return copy.deepcopy(prp) if prp is not None else None

    def set_para(self, i, text, ref=None, keep_prefix=True):
        p = self.P[i]
        rpr = self.rpr_for(i, ref)
        src = self.orig_text[i] if self.orig_text[i].strip() else (self.orig_text[ref] if ref is not None else "")
        runs = text_runs(p)
        own = bool(self.orig_text[i].strip(WS))
        lead, trail = [], []
        if keep_prefix and own:
            # keep leading / trailing whitespace-only runs exactly as they are
            for r in runs:
                if run_text(r).strip(WS) or r.find("w:t", NS) is None:
                    break
                lead.append(r)
            for r in reversed(runs):
                if run_text(r).strip(WS) or r.find("w:t", NS) is None:
                    break
                trail.append(r)
            prefix = suffix = ""
            first_txt = next((r for r in runs if r not in lead and run_text(r).strip(WS)), None)
            if first_txt is not None:
                t0 = run_text(first_txt)
                prefix = t0[: len(t0) - len(t0.lstrip(WS))]
            last_txt = next((r for r in reversed(runs) if r not in trail and run_text(r).strip(WS)), None)
            if last_txt is not None:
                t1 = run_text(last_txt)
                suffix = t1[len(t1.rstrip(WS)):]
        else:
            src = self.orig_text[ref] if (keep_prefix and ref is not None) else ""
            prefix, suffix = src[: len(src) - len(src.lstrip(WS))], ""
        middle = [r for r in runs if r not in lead and r not in trail]
        pos = list(p).index(middle[0]) if middle else (list(p).index(trail[-1]) if trail else len(p))
        for r in middle:
            p.remove(r)
        p.insert(pos, make_run(rpr, prefix + text + suffix))
        self.targets.add(i)

    def set_runs(self, i, mapping, drop_after=None):
        runs = [r for r in text_runs(self.P[i]) if r.find("w:t", NS) is not None]
        for idx, r in enumerate(runs):
            if idx in mapping:
                ts = r.findall("w:t", NS)
                ts[0].text = mapping[idx]
                ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                for t in ts[1:]:
                    r.remove(t)
            elif drop_after is not None and idx > drop_after:
                r.getparent().remove(r)
        self.targets.add(i)

    # ------------------------------------------------------------------------------------
    def apply_field(self, f):
        t = f["target"]
        kind, key = t[0], f["key"]
        if kind == "para":
            self.set_para(t[1], "{{%s}}" % key, t[2] if len(t) > 2 else None)
        elif kind == "runs_text":
            self.set_para(t[1], t[2], keep_prefix=False)
        elif kind == "append":
            p = self.P[t[1]]
            p.append(make_run(self.rpr_for(t[1]), t[2]))
            self.targets.add(t[1])
        elif kind == "runs":
            drop = t[4] if len(t) > 4 else None
            self.set_runs(t[1], t[2], drop)
        elif kind == "multi":
            paras = t[1]
            ref = t[2] if len(t) > 2 else paras[0]
            for n, i in enumerate(paras, 1):
                # lines that were empty in the original keep their own (paragraph) formatting,
                # so an empty line has exactly the same height as before
                self.set_para(i, "{{%s__%d}}" % (key, n), ref if self.orig_text[i].strip() else None,
                              keep_prefix=False)
        elif kind == "chars":
            for n, i in enumerate(t[1], 1):
                self.set_para(i, "{{%s__%d}}" % (key, n), t[2], keep_prefix=False)
        elif kind == "ma_date":
            self.set_runs(27, {4: "{{ma_day}}", 5: "", 6: "{{ma_suffix}}", 8: "{{ma_month}}",
                               12: "{{ma_year}}", 13: ""})
        elif kind == "ins_copy":
            runs = [r for r in text_runs(self.P[390]) if r.find("w:t", NS) is not None]
            xr = [r for r in runs if r.find("w:t", NS).text == "x"][0]
            xr.find("w:t", NS).text = "{{ins_copy_yes}}"
            self.set_para(388, "{{ins_copy_no}}", ref=390, keep_prefix=False)
            # the "No" box paragraph is formatted for 14pt text; make its mark look like the "Yes" one
            p = self.P[388]
            old = p.find("w:pPr", NS)
            if old is not None:
                p.remove(old)
            p.insert(0, etree.fromstring(
                '<w:pPr xmlns:w="%s"><w:pStyle w:val="BodyText"/><w:spacing w:before="0" w:after="0"/>'
                '<w:jc w:val="center"/></w:pPr>' % W))
        else:
            raise ValueError(kind)

    def vehicle_tables(self):
        tbls = self.tree.xpath("//w:tbl", namespaces=NS)
        veh, anc = tbls[2], tbls[3]
        ref_row = veh.findall("w:tr", NS)[1]
        ref_paras = [c.find(".//w:p", NS) for c in ref_row.findall("w:tc", NS)]
        ref_rprs = [first_rpr(p) for p in ref_paras]
        for prefix, tbl in (("v", veh), ("a", anc)):
            for ri, tr in enumerate(tbl.findall("w:tr", NS)[1:], 1):
                for ci, tc in enumerate(tr.findall("w:tc", NS), 1):
                    ps = tc.findall("w:p", NS)
                    for extra in ps:
                        for r in text_runs(extra):
                            extra.remove(r)
                    ps[0].append(make_run(ref_rprs[ci - 1], "{{%s%d_%d}}" % (prefix, ri, ci)))

    # ------------------------------------------------------------------------------------
    def remove_junk(self):
        for i, p in enumerate(self.P):
            if i in self.targets or p.getparent() is None:
                continue
            if not p.xpath("ancestor::w:txbxContent", namespaces=NS):
                continue
            if p.find(".//w:drawing", NS) is not None or p.find(".//mc:AlternateContent", NS) is not None:
                continue
            tx = self.orig_text[i]
            if any(j in tx for j in JUNK) or tx.strip() == "C":
                p.getparent().remove(p)
        # stray hidden characters left in the boxes
        for i in (374, 938):
            p = self.P[i]
            if p.getparent() is not None and i not in self.targets:
                p.getparent().remove(p)

    def anchors(self):
        out = []
        for an in self.tree.xpath("//mc:Choice//wp:anchor", namespaces=NS):
            ph, pv = an.find("wp:positionH", NS), an.find("wp:positionV", NS)
            try:
                h = (ph.get("relativeFrom"), int(ph.find("wp:posOffset", NS).text))
                v = (pv.get("relativeFrom"), int(pv.find("wp:posOffset", NS).text))
            except (AttributeError, TypeError):
                continue
            paras = an.xpath(".//wps:txbx/w:txbxContent/w:p", namespaces=NS)
            out.append(dict(an=an, h=h, v=v, paras=paras))
        return out

    def remove_duplicate_boxes(self):
        """Some boxes in the original sit exactly on top of each other. Keep the one we fill,
        delete the empty twins so nothing hides the typed value."""
        anchors = self.anchors()
        target_ids = {id(self.P[i]) for i in self.targets}
        keep = [a for a in anchors if any(id(p) in target_ids for p in a["paras"])]
        removed = 0
        tol = 2 * 12700  # 2pt
        for a in anchors:
            if a in keep:
                continue
            txt = "".join(ptext(p) for p in a["paras"]).strip()
            if len(txt) > 1:
                continue
            for k in keep:
                if a["h"][0] == k["h"][0] and a["v"][0] == k["v"][0] \
                        and abs(a["h"][1] - k["h"][1]) < tol and abs(a["v"][1] - k["v"][1]) < tol:
                    run = a["an"].xpath("ancestor::w:r[1]", namespaces=NS)[0]
                    run.getparent().remove(run)
                    removed += 1
                    break
        return removed

    def drop_fallbacks(self):
        for fb in self.tree.xpath("//mc:Fallback", namespaces=NS):
            fb.getparent().remove(fb)


def build(src, dst):
    with zipfile.ZipFile(src) as z:
        items = {n: z.read(n) for n in z.namelist()}
    b = Builder(items["word/document.xml"])
    for f in FD.ALL_FIELDS:
        b.apply_field(f)
    b.vehicle_tables()
    b.remove_junk()
    dups = 0  # stacked twin boxes are left in place: none has a fill, so they hide nothing
    b.drop_fallbacks()
    xml = etree.tostring(b.tree, xml_declaration=True, encoding="UTF-8", standalone=True)
    items["word/document.xml"] = xml
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in items.items():
            z.writestr(n, data)
    keys = sorted(set(re.findall(rb"\{\{([a-z0-9_]+)\}\}", xml)))
    print(f"template written: {dst}  ({len(keys)} placeholders, {dups} duplicate boxes removed)")


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else str(
        HERE.parent / "Fairview Contract Hire Schedule FVSLPL260821.docx")
    build(src, HERE / "template.docx")
