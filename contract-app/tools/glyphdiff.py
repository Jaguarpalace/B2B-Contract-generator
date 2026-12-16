"""Letter-by-letter comparison of two PDFs: python tools/glyphdiff.py word.pdf stamped.pdf"""
import sys, collections
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_stamp import chars

def diff(a, b, tol=0.02):
    A = [c for c in chars(a) if c["c"] != " "]
    B = [c for c in chars(b) if c["c"] != " "]
    pool = collections.defaultdict(list)
    for c in B:
        pool[(c["p"], c["c"])].append(c)
    bad, missing = [], []
    for c in A:
        cand = pool.get((c["p"], c["c"]), [])
        if not cand:
            missing.append(c); continue
        m = min(cand, key=lambda d: (d["x"] - c["x"]) ** 2 + (d["y"] - c["y"]) ** 2)
        dist = max(abs(m["x"] - c["x"]), abs(m["y"] - c["y"]))
        if dist > 3:
            missing.append(c); continue
        cand.remove(m)
        if dist > tol or abs(m["size"] - c["size"]) > 0.02 or abs(m["hs"] - c["hs"]) > 0.002 or m["font"] != c["font"]:
            bad.append((c, m, dist))
    extra = [c for v in pool.values() for c in v]
    return bad, missing, extra

if __name__ == "__main__":
    bad, missing, extra = diff(sys.argv[1], sys.argv[2])
    print(f"off: {len(bad)}  missing: {len(missing)}  extra: {len(extra)}")
    rows = collections.defaultdict(list)
    for c, m, d in bad:
        rows[(c["p"], round(c["y"]))].append((c["c"], round(d, 3)))
    for k, v in sorted(rows.items()):
        print("  off", k, "max %.3f" % max(x[1] for x in v), "".join(x[0] for x in v)[:50])
    for name, lst in (("missing", missing), ("extra", extra)):
        rows = collections.defaultdict(str)
        for c in lst:
            rows[(c["p"], round(c["y"]))] += c["c"]
        for k, v in sorted(rows.items()):
            print(" ", name, k, v[:60])
