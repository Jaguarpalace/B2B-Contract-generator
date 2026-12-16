"""
Fairview contract generator - local app.

Start:  double-click "Start Contract App.bat"  (or: python app.py)
Opens http://127.0.0.1:8765 in your browser. Data goes to Supabase if set up (see setup_supabase.py),
otherwise it stays on this PC.

On Vercel (api/index.py) the same app runs without Word: PDFs are stamped onto Word's own blank render
(stamp.py), stored in Supabase only, and every request needs the APP_PASSWORD.
"""
import base64
import hmac
import json
import os
import re
import threading
import traceback
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import fields as FD
import fleet
import generator
import stamp
import store

HERE = Path(__file__).parent
OUT_DIR = HERE.parent / "Generated Contracts"
PORT = 8765
WORD_LOCK = threading.Lock()
CLOUD = bool(os.environ.get("VERCEL"))  # no Word, no local disk: stamp the PDF, keep it in Supabase


# ---------------------------------------------------------------------------------------------
# storage (Supabase if configured in ../.env, otherwise a local database file) - see store.py
# ---------------------------------------------------------------------------------------------

STORE = None


def save_customer(cid, data):
    cust = {k: data.get(k, "") for k in FD.CUSTOMER_KEYS}
    name = (cust.get("hirer_name") or "").strip() or "(unnamed customer)"
    return STORE.save_customer(cid, name, cust)


def safe_name(s):
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", s or "").strip().rstrip(".")
    return s[:80] or "contract"


# ---------------------------------------------------------------------------------------------
# http
# ---------------------------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, body, ctype="application/json"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body).encode()
        elif isinstance(body, str):
            body = body.encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return json.loads(self.rfile.read(n) or b"{}")

    def authorised(self):
        """Basic auth with the shared APP_PASSWORD (any user name). Locked shut if the password isn't set."""
        want = os.environ.get("APP_PASSWORD", "")
        if not want:
            return not CLOUD
        try:
            kind, _, token = (self.headers.get("Authorization") or "").partition(" ")
            given = base64.b64decode(token).decode("utf-8").partition(":")[2] if kind.lower() == "basic" else ""
        except Exception:
            given = ""
        return hmac.compare_digest(given.encode(), want.encode())

    def route(self, method):
        path = unquote(urlparse(self.path).path)
        if not self.authorised():
            if CLOUD and not os.environ.get("APP_PASSWORD"):
                return self.send(503, "Locked: set APP_PASSWORD in Vercel's environment variables.", "text/plain")
            self.send_response(401)
            self.send_header("WWW-Authenticate", 'Basic realm="Fairview contracts", charset="UTF-8"')
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        try:
            return self.dispatch(method, path)
        except Exception as e:  # show errors in the UI rather than failing silently
            traceback.print_exc()
            self.send(500, {"error": str(e)})

    def do_GET(self):
        self.route("GET")

    def do_POST(self):
        self.route("POST")

    def do_DELETE(self):
        self.route("DELETE")

    def dispatch(self, method, path):
        m = lambda pat: re.fullmatch(pat, path)

        if method == "GET" and path in ("/", "/index.html"):
            return self.send(200, (HERE / "static" / "index.html").read_bytes(), "text/html; charset=utf-8")

        if method == "GET" and path == "/api/fields":
            return self.send(200, {"groups": FD.GROUPS, "vehicle_cols": FD.VEHICLE_COLS,
                                   "vehicle_rows": FD.VEHICLE_ROWS})

        if method == "GET" and path == "/api/status":
            return self.send(200, {"storage": STORE.kind, "label": STORE.label, "cloud": CLOUD})

        if method == "GET" and path == "/api/vehicles":
            q = (parse_qs(urlparse(self.path).query).get("q") or [""])[0]
            try:
                return self.send(200, fleet.search(q))
            except fleet.FleetError as e:
                return self.send(502, {"error": str(e)})

        if method == "GET" and path == "/api/vehicle":
            reg = (parse_qs(urlparse(self.path).query).get("reg") or [""])[0]
            try:
                v = fleet.lookup(reg)
            except fleet.FleetError as e:
                return self.send(502, {"error": str(e)})
            return self.send(200, {"found": bool(v), **(v or {})})

        if method == "GET" and path == "/api/customers":
            return self.send(200, STORE.list_customers())

        if (r := m(r"/api/customers/(\d+)")) and method == "GET":
            c = STORE.get_customer(int(r[1]))
            return self.send(200, c) if c else self.send(404, {"error": "not found"})

        if (r := m(r"/api/customers/(\d+)")) and method == "DELETE":
            STORE.delete_customer(int(r[1]))
            return self.send(200, {"ok": True})

        if method == "POST" and path == "/api/customers":
            b = self.body()
            return self.send(200, {"id": save_customer(b.get("id"), b.get("data", {}))})

        if (r := m(r"/api/contracts/(\d+)")) and method == "GET":
            k = STORE.get_contract(int(r[1]))
            if not k:
                return self.send(404, {"error": "not found"})
            return self.send(200, {"id": k["id"], "customer_id": k["customer_id"], "data": k["data"]})

        if (r := m(r"/api/contracts/(\d+)")) and method == "DELETE":
            STORE.delete_contract(int(r[1]))
            return self.send(200, {"ok": True})

        if method == "POST" and path == "/api/generate" and CLOUD:
            b = self.body()
            data = b.get("data", {})
            try:
                pdf_bytes = stamp.stamp(data)
            except stamp.StampError as e:
                return self.send(400, {"error": str(e) + " - shorten it and try again."})
            cid = save_customer(b.get("customer_id"), data)
            pdf = Path("/tmp") / f"{safe_name(data.get('schedule_no') or 'Contract')}.pdf"
            pdf.write_bytes(pdf_bytes)
            kid = STORE.add_contract(cid, data.get("schedule_no", ""), data, "")
            try:
                STORE.upload_files({"id": kid, "customer_id": cid}, [pdf])
            except Exception:
                STORE.delete_contract(kid)  # no PDF anywhere: don't leave a contract pointing at nothing
                raise
            finally:
                pdf.unlink(missing_ok=True)
            return self.send(200, {"customer_id": cid, "contract_id": kid, "pdf": pdf.name, "warning": None})

        if method == "POST" and path == "/api/generate":
            b = self.body()
            data = b.get("data", {})
            cid = save_customer(b.get("customer_id"), data)
            cust_name = safe_name(data.get("hirer_name") or "Customer")
            sched = safe_name(data.get("schedule_no") or "Contract")
            folder = OUT_DIR / cust_name
            folder.mkdir(parents=True, exist_ok=True)
            pdf = folder / f"{sched}.pdf"
            n = 2
            while pdf.exists() and not b.get("overwrite"):
                pdf = folder / f"{sched} ({n}).pdf"
                n += 1
            with WORD_LOCK:
                generator.generate(data, pdf)
            kid = STORE.add_contract(cid, data.get("schedule_no", ""), data, str(pdf))
            warning = None
            try:
                STORE.upload_files({"id": kid, "customer_id": cid}, [pdf, pdf.with_suffix(".docx")])
            except Exception as e:  # PDF is safe on this PC; tell the user the cloud copy failed
                warning = f"PDF made, but the cloud copy failed: {e}"
            return self.send(200, {"customer_id": cid, "contract_id": kid, "pdf": str(pdf), "warning": warning})

        if (r := m(r"/pdf/(\d+)(?:/.*)?")) and method == "GET":
            k = STORE.get_contract(int(r[1]))
            if k and k["pdf_path"] and not CLOUD and Path(k["pdf_path"]).exists():
                return self.send(200, Path(k["pdf_path"]).read_bytes(), "application/pdf")
            pdf = STORE.download_pdf(k) if k else None  # not on this PC - fetch the cloud copy
            if pdf:
                return self.send(200, pdf, "application/pdf")
            return self.send(404, "PDF not found (moved or deleted?)", "text/plain")

        if (r := m(r"/api/open-folder/(\d+)")) and method == "POST" and not CLOUD:
            k = STORE.get_contract(int(r[1]))
            if k and k["pdf_path"] and Path(k["pdf_path"]).exists():
                os.system(f'explorer /select,"{k["pdf_path"]}"')
                return self.send(200, {"ok": True})
            return self.send(200, {"ok": False, "error": "That PDF isn't on this PC - use Open PDF to get the cloud copy."})

        return self.send(404, {"error": "unknown " + path})


class Server(ThreadingHTTPServer):
    allow_reuse_address = False  # on Windows "reuse" would let a 2nd copy grab the same port
    daemon_threads = True


def main():
    if not generator.TEMPLATE.exists():
        import build_template
        build_template.build(str(HERE.parent / "Fairview Contract Hire Schedule FVSLPL260821.docx"),
                             generator.TEMPLATE)
    global STORE
    STORE = store.get_store()
    url = f"http://127.0.0.1:{PORT}/"
    try:
        srv = Server(("127.0.0.1", PORT), Handler)
    except OSError:  # already running (e.g. started twice) - just open it
        print("The contract app is already running - opening it in your browser.")
        webbrowser.open(url)
        return
    print(f"Fairview contract app running at {url}  (close this window to stop)")
    print("Storage: " + STORE.label)
    if not os.environ.get("NO_BROWSER"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    srv.serve_forever()


if __name__ == "__main__":
    main()
