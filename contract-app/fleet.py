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


def lookup(reg):
    """The fleet vehicle whose registration (or one of its plates) matches, or None."""
    want = norm(reg)
    if not want:
        return None
    for v in _vehicles():
        if want in _plates(v.get("registration")):
            return {"registration": v.get("registration") or "", "make": (v.get("make") or "").strip(),
                    "model": (v.get("model") or "").strip()}
    return None
