"""Have Word render probe versions of the template (run on a PC with Word). Writes PDFs to the given folder."""
import re, subprocess, sys, zipfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import generator as G

KEYS = re.findall(r"\{\{([a-z0-9_]+)\}\}", zipfile.ZipFile(G.TEMPLATE).read("word/document.xml").decode())
NBITS = 10


def write_docx(values, path, xml_hook=None, pre_hook=None):
    with zipfile.ZipFile(G.TEMPLATE) as z:
        items = {n: z.read(n) for n in z.namelist()}
    xml = items["word/document.xml"].decode("utf-8")
    if pre_hook:
        xml = pre_hook(xml)
    xml = G.fill_xml(xml, values)
    if xml_hook:
        xml = xml_hook(xml)
    items["word/document.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)


PS_MANY = r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  foreach ($f in $args) {
    $d = $w.Documents.Open($f, $false, $true, $false)
    $d.ExportAsFixedFormat(($f -replace '\.docx$', '.pdf'), 17)
    $d.Close(0)
  }
} finally { $w.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null }
"""


def to_pdfs(docxs):
    script = Path(docxs[0]).parent / "_many.ps1"
    script.write_text(PS_MANY, encoding="utf-8")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)]
                       + [str(Path(p).resolve()) for p in docxs], capture_output=True, text=True, timeout=1800)
    if r.returncode:
        raise RuntimeError(r.stderr or r.stdout)
