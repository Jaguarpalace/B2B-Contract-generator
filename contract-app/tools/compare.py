"""Pixel-compare the stamped PDF with Word's PDF for the same data:  python tools/compare.py data.json outdir"""
import json, os, sys, warnings
from pathlib import Path
warnings.filterwarnings("ignore")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import pymupdf
from PIL import Image, ImageChops
import generator as G, stamp

def compare(data, outdir, dpi=150, word_pdf=None):
    os.makedirs(outdir, exist_ok=True)
    sp = Path(outdir) / "stamped.pdf"; sp.write_bytes(stamp.stamp(data))
    wp = Path(word_pdf) if word_pdf else Path(outdir) / "word.pdf"
    if not word_pdf:
        G.generate(data, wp, keep_docx=False)
    a, b = pymupdf.open(wp), pymupdf.open(sp)
    res = []
    for i in range(len(a)):
        pa, pb = a[i].get_pixmap(dpi=dpi), b[i].get_pixmap(dpi=dpi)
        ia = Image.frombytes("RGB", (pa.width, pa.height), pa.samples)
        ib = Image.frombytes("RGB", (pb.width, pb.height), pb.samples)
        d = ImageChops.difference(ia, ib).convert("L")
        strong = d.point(lambda v: 255 if v > 60 else 0)
        n = sum(1 for v in strong.getdata() if v)
        res.append(n)
        if n:
            bb = strong.getbbox(); pad = 40
            box = (max(0, bb[0]-pad), max(0, bb[1]-pad), min(ia.width, bb[2]+pad), min(ia.height, bb[3]+pad))
            red = Image.new("RGB", ia.size, (255, 0, 0))
            out = Image.new("RGB", (box[2]-box[0], (box[3]-box[1])*2+10), "white")
            out.paste(ia.crop(box), (0, 0)); out.paste(Image.composite(red, ib, strong).crop(box), (0, box[3]-box[1]+10))
            out.save(Path(outdir) / f"diff_p{i+1}.png")
    return res

if __name__ == "__main__":
    data = json.load(open(sys.argv[1]))
    print(compare(data, sys.argv[2], word_pdf=sys.argv[3] if len(sys.argv) > 3 else None))
