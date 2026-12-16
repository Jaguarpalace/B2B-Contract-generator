"""Vehicle lookup by registration from the Yardao fleet API (key: YARDAO_API_KEY in .env or the environment)."""
import json
import os
import re
import threading
import time
import urllib.error
import urllib.request

import store

URL = "https://gxiplydgrcjxdfrcrwcg.supabase.co/functions/v1/fleetApi?fields=registration,make,model"
CACHE_SECONDS = 300
_cache = {"at": 0.0, "vehicles": []}
_lock = threading.Lock()


class FleetError(RuntimeError):
    pass


def _key():
    key = (os.environ.get("YARDAO_API_KEY") or store.read_env().get("YARDAO_API_KEY") or "").strip()
    if any(c.isspace() for c in key):
        raise FleetError("the Yardao key (YARDAO_API_KEY) has spaces or several lines in it - paste it once, on its own")
    return key


def norm(reg):
    return re.sub(r"[^A-Z0-9]", "", (reg or "").upper())


def _plates(reg):
    """'11DCP (BK24LNT)' -> {'11DCPBK24LNT', '11DCP', 'BK24LNT'}"""
    parts = [norm(p) for p in re.split(r"[()/,]", reg or "")]
    return {norm(reg)} | {p for p in parts if p}


def _vehicles():
    with _lock:
        if time.time() - _cache["at"] < CACHE_SECONDS and _cache["vehicles"]:
            return _cache["vehicles"]
        key = _key()
        if not key:
            raise FleetError("the Yardao key isn't set (YARDAO_API_KEY)")
        try:
            with urllib.request.urlopen(urllib.request.Request(URL, headers={"x-api-key": key}), timeout=20) as r:
                data = json.loads(r.read())
        except urllib.error.HTTPError as e:
            raise FleetError(f"Yardao refused the request (HTTP {e.code}) - check YARDAO_API_KEY") from None
        except Exception as e:  # never echo the exception: it can contain the request headers (the key)
            raise FleetError(f"couldn't reach Yardao ({type(e).__name__})") from None
        _cache.update(at=time.time(), vehicles=data.get("vehicles") or [])
        return _cache["vehicles"]


def _names(make, model):
    """Make/Model as stored, plus a shorter form that fits the contract's narrow Make/Model column
    (the whole name goes in the wide Full description column)."""
    import generator as G
    full = " ".join(x for x in (make, model) if x)
    avail = G.VEH_COL_PT[0]
    short, words = "", full.split()
    for w in words:
        trial = (short + " " + w).strip()
        if short and G._arial_width(trial, 5.0) > avail:
            break
        short = trial
    return {"make": make, "model": model, "full": full, "short": short}


def lookup(reg):
    """The fleet vehicle whose registration (or one of its plates) matches, or None."""
    want = norm(reg)
    if not want:
        return None
    for v in _vehicles():
        if want in _plates(v.get("registration")):
            return {"registration": v.get("registration") or "",
                    **_names((v.get("make") or "").strip(), (v.get("model") or "").strip())}
    return None


def search(q, limit=8):
    """Vehicles with a plate containing q (plates starting with q first): [{plate, registration, make, model}]."""
    want = norm(q)
    if len(want) < 2:
        return []
    hits = []
    for v in _vehicles():
        reg = v.get("registration") or ""
        parts = [p for p in (norm(x) for x in re.split(r"[()/,]", reg)) if p] or [norm(reg)]
        best = None
        for p in parts:
            if want in p:
                rank = (0 if p.startswith(want) else 1, len(p))
                if best is None or rank < best[0]:
                    best = (rank, p)
        if best:
            hits.append((best[0], best[1], reg, v))
    hits.sort(key=lambda h: (h[0], h[1]))
    return [{"plate": p, "registration": reg, **_names((v.get("make") or "").strip(), (v.get("model") or "").strip())}
            for _, p, reg, v in hits[:limit]]
