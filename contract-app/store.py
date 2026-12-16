"""
Where customers, contracts and PDFs are kept.

- If ../.env has SUPABASE_URL and SUPABASE_SERVICE_KEY  -> Supabase (database + private file storage)
- otherwise                                             -> local SQLite file (data/contracts.db)

Both offer the same methods, so the app does not care which one is used.
"""
import contextlib
import json
import os
import sqlite3
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

HERE = Path(__file__).parent
ENV_PATH = HERE.parent / ".env"
DB_PATH = HERE / "data" / "contracts.db"
BUCKET = "contracts"


# ---------------------------------------------------------------------------------------------
# .env handling (no extra packages needed)
# ---------------------------------------------------------------------------------------------

def read_env(path=ENV_PATH):
    env = {}
    if path.exists():
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    return env


def write_env(updates, path=ENV_PATH):
    lines = path.read_text(encoding="utf-8-sig").splitlines() if path.exists() else []
    done = set()
    for i, line in enumerate(lines):
        k = line.split("=", 1)[0].strip()
        if k in updates:
            lines[i] = f"{k}={updates[k]}"
            done.add(k)
    lines += [f"{k}={v}" for k, v in updates.items() if k not in done]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _now_local():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def _fmt_ts(ts):
    """Supabase timestamp -> '2026-12-16 10:15' in local time."""
    if not ts:
        return ""
    try:
        return datetime.fromisoformat(ts.replace("Z", "+00:00")).astimezone().strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return ts[:16].replace("T", " ")


# ---------------------------------------------------------------------------------------------
# local SQLite
# ---------------------------------------------------------------------------------------------

class LocalStore:
    kind = "local"
    label = "Saved on this PC"

    @contextlib.contextmanager
    def _con(self):
        con = self._open()
        try:
            with con:  # commit / rollback
                yield con
        finally:
            con.close()  # release the file straight away (Windows locks open files)

    def _open(self):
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

    def list_customers(self):
        with self._con() as con:
            rows = con.execute("""SELECT c.id, c.name, c.updated,
                COALESCE(json_extract(c.data, '$.ins_expiry'), '') AS ins_expiry,
                (SELECT COUNT(*) FROM contracts k WHERE k.customer_id=c.id) AS n
                FROM customers c ORDER BY c.name COLLATE NOCASE""").fetchall()
        return [dict(r) for r in rows]

    def get_customer(self, cid):
        with self._con() as con:
            c = con.execute("SELECT * FROM customers WHERE id=?", (cid,)).fetchone()
            if not c:
                return None
            ks = con.execute("SELECT id, schedule_no, created, pdf_path FROM contracts WHERE customer_id=? "
                             "ORDER BY id DESC", (cid,)).fetchall()
        return {"id": c["id"], "name": c["name"], "data": json.loads(c["data"]), "contracts": [dict(k) for k in ks]}

    def save_customer(self, cid, name, data):
        with self._con() as con:
            if cid:
                con.execute("UPDATE customers SET name=?, data=?, updated=? WHERE id=?",
                            (name, json.dumps(data), _now_local(), cid))
                return int(cid)
            cur = con.execute("INSERT INTO customers(name, data, created, updated) VALUES(?,?,?,?)",
                              (name, json.dumps(data), _now_local(), _now_local()))
            return cur.lastrowid

    def delete_customer(self, cid):
        with self._con() as con:
            con.execute("DELETE FROM contracts WHERE customer_id=?", (cid,))
            con.execute("DELETE FROM customers WHERE id=?", (cid,))

    def get_contract(self, kid):
        with self._con() as con:
            k = con.execute("SELECT * FROM contracts WHERE id=?", (kid,)).fetchone()
        if not k:
            return None
        return {"id": k["id"], "customer_id": k["customer_id"], "schedule_no": k["schedule_no"],
                "data": json.loads(k["data"]), "pdf_path": k["pdf_path"], "storage_path": None}

    def add_contract(self, cid, schedule_no, data, pdf_path):
        with self._con() as con:
            cur = con.execute("INSERT INTO contracts(customer_id, schedule_no, data, pdf_path, created) "
                              "VALUES(?,?,?,?,?)", (cid, schedule_no, json.dumps(data), pdf_path, _now_local()))
            return cur.lastrowid

    def delete_contract(self, kid):
        with self._con() as con:
            con.execute("DELETE FROM contracts WHERE id=?", (kid,))

    def upload_files(self, contract, files):
        return None

    def download_pdf(self, contract):
        return None


# ---------------------------------------------------------------------------------------------
# Supabase (REST API, no extra packages)
# ---------------------------------------------------------------------------------------------

class SupabaseError(RuntimeError):
    pass


class SupabaseStore:
    kind = "supabase"
    label = "Saved to Supabase (cloud)"

    def __init__(self, url, key):
        self.url = url.rstrip("/")
        self.key = key

    # -- low level ----------------------------------------------------------------------------
    def _headers(self, extra=None):
        h = {"apikey": self.key, "User-Agent": "fairview-contract-app/1.0"}
        if not self.key.startswith("sb_"):  # legacy JWT keys also go in Authorization
            h["Authorization"] = "Bearer " + self.key
        h.update(extra or {})
        return h

    def request(self, method, path, body=None, headers=None, raw=False, timeout=30):
        data = None
        hdrs = self._headers(headers)
        if body is not None and not isinstance(body, (bytes, bytearray)):
            data = json.dumps(body).encode()
            hdrs.setdefault("Content-Type", "application/json")
        elif body is not None:
            data = bytes(body)
        req = urllib.request.Request(self.url + path, data=data, method=method, headers=hdrs)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                out = r.read()
        except urllib.error.HTTPError as e:
            raise SupabaseError(f"Supabase {method} {path.split('?')[0]} failed ({e.code}): "
                                f"{e.read().decode(errors='replace')[:300]}") from None
        except urllib.error.URLError as e:
            raise SupabaseError(f"Can't reach Supabase ({e.reason}). Check the internet connection.") from None
        if raw:
            return out
        return json.loads(out) if out else None

    def rest(self, method, table, query="", body=None, prefer=None):
        headers = {"Prefer": prefer} if prefer else None
        return self.request(method, f"/rest/v1/{table}{'?' + query if query else ''}", body, headers)

    # -- customers ----------------------------------------------------------------------------
    def list_customers(self):
        rows = self.rest("GET", "customers",
                         "select=id,name,updated_at,ins_expiry:data->>ins_expiry,contracts(count)&order=name.asc")
        out = [{"id": r["id"], "name": r["name"], "updated": _fmt_ts(r["updated_at"]),
                "ins_expiry": r.get("ins_expiry") or "",
                "n": (r.get("contracts") or [{"count": 0}])[0]["count"]} for r in rows]
        return sorted(out, key=lambda r: r["name"].lower())

    def get_customer(self, cid):
        rows = self.rest("GET", "customers", f"id=eq.{int(cid)}&select=*")
        if not rows:
            return None
        c = rows[0]
        ks = self.rest("GET", "contracts",
                       f"customer_id=eq.{int(cid)}&select=id,schedule_no,created_at,pdf_path,storage_path&order=id.desc")
        return {"id": c["id"], "name": c["name"], "data": c["data"] or {},
                "contracts": [{"id": k["id"], "schedule_no": k["schedule_no"], "created": _fmt_ts(k["created_at"]),
                               "pdf_path": k["pdf_path"], "in_cloud": bool(k["storage_path"])} for k in ks]}

    def save_customer(self, cid, name, data):
        now = datetime.now(timezone.utc).isoformat()
        if cid:
            rows = self.rest("PATCH", "customers", f"id=eq.{int(cid)}",
                             {"name": name, "data": data, "updated_at": now}, prefer="return=representation")
            if rows:
                return rows[0]["id"]
        rows = self.rest("POST", "customers", "", {"name": name, "data": data}, prefer="return=representation")
        return rows[0]["id"]

    def delete_customer(self, cid):
        for k in self.rest("GET", "contracts", f"customer_id=eq.{int(cid)}&select=storage_path") or []:
            self._remove_folder(k.get("storage_path"))
        self.rest("DELETE", "customers", f"id=eq.{int(cid)}")  # contracts go with it (on delete cascade)

    # -- contracts ----------------------------------------------------------------------------
    def get_contract(self, kid):
        rows = self.rest("GET", "contracts", f"id=eq.{int(kid)}&select=*")
        if not rows:
            return None
        k = rows[0]
        return {"id": k["id"], "customer_id": k["customer_id"], "schedule_no": k["schedule_no"],
                "data": k["data"] or {}, "pdf_path": k["pdf_path"], "storage_path": k["storage_path"]}

    def add_contract(self, cid, schedule_no, data, pdf_path):
        rows = self.rest("POST", "contracts", "", {"customer_id": cid, "schedule_no": schedule_no,
                                                    "data": data, "pdf_path": pdf_path},
                         prefer="return=representation")
        return rows[0]["id"]

    def delete_contract(self, kid):
        k = self.get_contract(kid)
        if k:
            self._remove_folder(k.get("storage_path"))
        self.rest("DELETE", "contracts", f"id=eq.{int(kid)}")

    # -- files --------------------------------------------------------------------------------
    @staticmethod
    def _key(name):
        safe = "".join(c if c.isalnum() or c in "-_." else "_" for c in name)
        return safe.strip("_") or "file"

    def upload_files(self, contract, files):
        """files: list of local paths (pdf, docx). Returns the cloud path of the PDF."""
        folder = f"{contract['customer_id']}/{contract['id']}"
        pdf_key = None
        for f in files:
            f = Path(f)
            if not f.exists():
                continue
            key = f"{folder}/{self._key(f.name)}"
            ctype = "application/pdf" if f.suffix.lower() == ".pdf" else \
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            self.request("POST", f"/storage/v1/object/{BUCKET}/{urllib.parse.quote(key)}", f.read_bytes(),
                         {"Content-Type": ctype, "x-upsert": "true"}, timeout=120)
            if f.suffix.lower() == ".pdf":
                pdf_key = key
        if pdf_key:
            self.rest("PATCH", "contracts", f"id=eq.{int(contract['id'])}", {"storage_path": pdf_key})
        return pdf_key

    def download_pdf(self, contract):
        if not contract.get("storage_path"):
            return None
        return self.request("GET", f"/storage/v1/object/{BUCKET}/{urllib.parse.quote(contract['storage_path'])}",
                            raw=True, timeout=120)

    def _remove_folder(self, storage_path):
        if not storage_path:
            return
        folder = storage_path.rsplit("/", 1)[0]
        try:
            items = self.request("POST", f"/storage/v1/object/list/{BUCKET}",
                                 {"prefix": folder, "limit": 100}) or []
            names = [f"{folder}/{i['name']}" for i in items if i.get("name")]
            if names:
                self.request("DELETE", f"/storage/v1/object/{BUCKET}", {"prefixes": names})
        except SupabaseError:
            pass  # the database row is what matters; a leftover file is harmless


# ---------------------------------------------------------------------------------------------

def get_store():
    env = {**read_env(), **{k: v for k, v in os.environ.items() if k.startswith("SUPABASE_")}}
    if env.get("SUPABASE_URL") and env.get("SUPABASE_SERVICE_KEY"):
        return SupabaseStore(env["SUPABASE_URL"], env["SUPABASE_SERVICE_KEY"])
    return LocalStore()
