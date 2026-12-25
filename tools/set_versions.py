"""Marks each file that index.html loads with a short code made from its contents (app/app.js?v=1a2b3c4d).

A changed file gets a new address, so a browser never runs an old saved script with a new page.
Run it after changing anything in app/, before uploading:
    python tools/set_versions.py
"""
import hashlib, re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
page = ROOT / "index.html"


def stamp(m):
    data = (ROOT / m[2]).read_bytes().replace(b"\r\n", b"\n")
    return f'{m[1]}="{m[2]}?v={hashlib.sha1(data).hexdigest()[:8]}"'


old = page.read_bytes().decode("utf-8")
new = re.sub(r'\b(src|href)="(app/[^"?]+)(?:\?v=\w+)?"', stamp, old)
if new != old:
    page.write_bytes(new.encode("utf-8"))
print("updated index.html" if new != old else "nothing changed")
