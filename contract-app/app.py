"""
Fairview contract generator - local app.

Start:  double-click "Start Contract App.bat"  (or: python app.py)
Opens http://127.0.0.1:8765 in your browser. Everything stays on this PC.
"""
import json
import os
import re
import sqlite3
import threading
import traceback
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

import fields as FD
import generator

HERE = Path(__file__).parent
DB_PATH = HERE / "data" / "contracts.db"
OUT_DIR = HERE.parent / "Generated Contracts"
PORT = 8765
WORD_LOCK = threading.Lock()


# ---------------------------------------------------------------------------------------------
# storage
# ---------------------------------------------------------------------------------------------

def db():
    DB_PATH.parent.mkdir(exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.executescript("""
    CREATE TABLE IF NOT EXISTS customers(
        id INTEGER PRIMARY KEY, name TEXT NOT NULL, data TEXT NOT NULL,
        created TEXT NOT NULL, updated TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS contracts(
        id INTEGER PRIMARY KEY, customer_id INTEGER REFERENCES customers(id),
        schedule_no TEXT, data TEXT NOT NULL, pdf_path TEXT, created TEXT NOT NULL);
    """)
    return con


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def save_customer(con, cid, data):
    cust = {k: data.get(k, "") for k in FD.CUSTOMER_KEYS}
    name = (cust.get("hirer_name") or "").strip() or "(unnamed customer)"
    if cid:
        con.execute("UPDATE customers SET name=?, data=?, updated=? WHERE id=?",
                    (name, json.dumps(cust), now(), cid))
    else:
        cur = con.execute("INSERT INTO customers(name, data, created, updated) VALUES(?,?,?,?)",
                          (name, json.dumps(cust), now(), now()))
        cid = cur.lastrowid
    con.commit()
    return cid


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

    def route(self, method):
        path = unquote(urlparse(self.path).path)
        try:
            con = db()
            try:
                return self.dispatch(method, path, con)
            finally:
                con.close()
        except Exception as e:  # show errors in the UI rather than failing silently
            traceback.print_exc()
            self.send(500, {"error": str(e)})

    def do_GET(self):
        self.route("GET")

    def do_POST(self):
        self.route("POST")

    def do_DELETE(self):
        self.route("DELETE")

    def dispatch(self, method, path, con):
        m = lambda pat: re.fullmatch(pat, path)

        if method == "GET" and path in ("/", "/index.html"):
            return self.send(200, (HERE / "static" / "index.html").read_bytes(), "text/html; charset=utf-8")

        if method == "GET" and path == "/api/fields":
            return self.send(200, {"groups": FD.GROUPS, "vehicle_cols": FD.VEHICLE_COLS,
                                   "vehicle_rows": FD.VEHICLE_ROWS})

        if method == "GET" and path == "/api/customers":
            rows = con.execute("""SELECT c.id, c.name, c.updated,
                                  (SELECT COUNT(*) FROM contracts k WHERE k.customer_id=c.id) AS n
                                  FROM customers c ORDER BY c.name COLLATE NOCASE""").fetchall()
            return self.send(200, [dict(r) for r in rows])

        if (r := m(r"/api/customers/(\d+)")) and method == "GET":
            c = con.execute("SELECT * FROM customers WHERE id=?", (r[1],)).fetchone()
            if not c:
                return self.send(404, {"error": "not found"})
            ks = con.execute("SELECT id, schedule_no, created, pdf_path FROM contracts WHERE customer_id=? "
                             "ORDER BY id DESC", (r[1],)).fetchall()
            return self.send(200, {"id": c["id"], "name": c["name"], "data": json.loads(c["data"]),
                                   "contracts": [dict(k) for k in ks]})

        if (r := m(r"/api/customers/(\d+)")) and method == "DELETE":
            con.execute("DELETE FROM contracts WHERE customer_id=?", (r[1],))
            con.execute("DELETE FROM customers WHERE id=?", (r[1],))
            con.commit()
            return self.send(200, {"ok": True})

        if method == "POST" and path == "/api/customers":
            b = self.body()
            cid = save_customer(con, b.get("id"), b.get("data", {}))
            return self.send(200, {"id": cid})

        if (r := m(r"/api/contracts/(\d+)")) and method == "GET":
            k = con.execute("SELECT * FROM contracts WHERE id=?", (r[1],)).fetchone()
            if not k:
                return self.send(404, {"error": "not found"})
            return self.send(200, {"id": k["id"], "customer_id": k["customer_id"], "data": json.loads(k["data"])})

        if (r := m(r"/api/contracts/(\d+)")) and method == "DELETE":
            con.execute("DELETE FROM contracts WHERE id=?", (r[1],))
            con.commit()
            return self.send(200, {"ok": True})

        if method == "POST" and path == "/api/generate":
            b = self.body()
            data = b.get("data", {})
            cid = save_customer(con, b.get("customer_id"), data)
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
            cur = con.execute("INSERT INTO contracts(customer_id, schedule_no, data, pdf_path, created) "
                              "VALUES(?,?,?,?,?)", (cid, data.get("schedule_no", ""), json.dumps(data),
                                                    str(pdf), now()))
            con.commit()
            return self.send(200, {"customer_id": cid, "contract_id": cur.lastrowid, "pdf": str(pdf)})

        if (r := m(r"/pdf/(\d+)(?:/.*)?")) and method == "GET":
            k = con.execute("SELECT pdf_path FROM contracts WHERE id=?", (r[1],)).fetchone()
            if not k or not k["pdf_path"] or not Path(k["pdf_path"]).exists():
                return self.send(404, "PDF not found (moved or deleted?)", "text/plain")
            return self.send(200, Path(k["pdf_path"]).read_bytes(), "application/pdf")

        if (r := m(r"/api/open-folder/(\d+)")) and method == "POST":
            k = con.execute("SELECT pdf_path FROM contracts WHERE id=?", (r[1],)).fetchone()
            if k and k["pdf_path"] and Path(k["pdf_path"]).exists():
                os.system(f'explorer /select,"{k["pdf_path"]}"')
            return self.send(200, {"ok": True})

        return self.send(404, {"error": "unknown " + path})


class Server(ThreadingHTTPServer):
    allow_reuse_address = False  # on Windows "reuse" would let a 2nd copy grab the same port
    daemon_threads = True


def main():
    if not generator.TEMPLATE.exists():
        import build_template
        build_template.build(str(HERE.parent / "Fairview Contract Hire Schedule FVSLPL260821.docx"),
                             generator.TEMPLATE)
    db().close()
    url = f"http://127.0.0.1:{PORT}/"
    try:
        srv = Server(("127.0.0.1", PORT), Handler)
    except OSError:  # already running (e.g. started twice) - just open it
        print("The contract app is already running - opening it in your browser.")
        webbrowser.open(url)
        return
    print(f"Fairview contract app running at {url}  (close this window to stop)")
    if not os.environ.get("NO_BROWSER"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    srv.serve_forever()


if __name__ == "__main__":
    main()
