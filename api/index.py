"""Vercel entry point: serves the contract app (contract-app/app.py) as one Python function.

Needs these environment variables in the Vercel project settings:
  SUPABASE_URL, SUPABASE_SERVICE_KEY  - where customers, contracts and PDFs are kept
  APP_PASSWORD                        - the password for the site (the site stays locked without it)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "contract-app"))

import app  # noqa: E402
import store  # noqa: E402

app.CLOUD = True
app.STORE = store.get_store()
if app.STORE.kind != "supabase":
    raise RuntimeError("Set SUPABASE_URL and SUPABASE_SERVICE_KEY in Vercel's environment variables.")


class handler(app.Handler):
    pass
