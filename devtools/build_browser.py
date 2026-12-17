#!/usr/bin/env python3
"""Assemble the i-STAT Report Generator for the browser into browser/dist/, ready to be
served as plain static files (Cloudflare Pages, behind its sign-in).

    python devtools/build_browser.py            build browser/dist/
    python devtools/build_browser.py --serve    build, then serve it at http://127.0.0.1:8780/

The app's own Python (iSTAT_App/app.py) and its own page (templates/index.html) are used
unchanged. The page's style and script are moved into files and its style="" and on...=""
attributes renamed data-css and data-on..., because the page's security policy refuses
inline code; browser/page/shell.js applies them. Everything else is in browser/:

  bridge.py            runs the app in the page (see its docstring)
  page/shell.js        the page's calls to its routes, the folder, the renamed attributes
  page/worker.js       Pyodide, in a background worker
  page/shell.css       the folder banner and start-up card
  page/lotwarden.css   the web edition's look (see web_edition())
  page/lotwarden-lockup.svg, page/eqawarden-lockup.svg

What goes in dist/: index.html, istat.css, istat.js, shell.*, worker.js, istat-app.zip (the
app and bridge.py), pyodide/ (Pyodide and pandas, matplotlib, numpy, cryptography, lxml),
wheels/ (Flask, openpyxl, python-docx and their own packages), manifest.json (SHA-256 of
every file) and _headers (the security policy, for Cloudflare Pages).

Every download is checked against a SHA-256 written here or in Pyodide's lock file before it
is used; a mismatch stops the build. Downloads are kept in browser/.cache/ (not committed).
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import shutil
import sys
import urllib.request
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APP_DIR = os.path.join(ROOT, "iSTAT_App")
SRC = os.path.join(ROOT, "browser")
DIST = os.path.join(SRC, "dist")
CACHE = os.path.join(SRC, ".cache")

PYODIDE = "0.29.3"
PYODIDE_URL = f"https://cdn.jsdelivr.net/pyodide/v{PYODIDE}/full/"
PYODIDE_CORE = {    # the same pins as EQAWarden's and LotWarden's browser builds (12/2026)
    "pyodide.js": "718d40f1c015dd25ec724cc8fc4e2325d6a45a92ae225121ff6953f224a16f72",
    "pyodide.asm.js": "1263f02b5b26099b96112378156f242dd98b39a8201ba7765e5fe3d455c5ce91",
    "pyodide.asm.wasm": "e2f4ee75b325e35eb31bfb8c613d4dd5098f5502c156a97847686875b5025480",
    "python_stdlib.zip": "4298b6ee445cb724c3973437da47789752b9e6ff4e26619026b283ec801fc46b",
    "pyodide-lock.json": "3256ffc76388de0e37f4b34d42ab484268d1afc675179ff97b2a5bb14f84ccac",
}
PACKAGES = ("pandas", "matplotlib", "numpy", "cryptography", "lxml", "jinja2", "markupsafe", "typing-extensions")
WHEELS = {          # pure-Python wheels, as PyPI publishes them (the same pins as EQAWarden's)
    "flask-3.1.3-py3-none-any.whl": "f4bcbefc124291925f1a26446da31a5178f9483862233b23c0c96a20701f670c",
    "werkzeug-3.1.9-py3-none-any.whl": "6392e50c78460ba618e5b21f08a71f59c99ce99cdc6cf6e3dd7e6ccca8754fab",
    "itsdangerous-2.2.0-py3-none-any.whl": "c6242fc49e35958c8b15141343aa660db5fc54d4f13a1db01a3f5891b98700ef",
    "click-8.5.1-py3-none-any.whl": "8bb5376d2006950386f8c6427613334a2acadc5f559cb80e638d00b4df957e37",
    "blinker-1.9.0-py3-none-any.whl": "ba0efaa9080b619ff2f3459d1d500c57bddea4a6b424b60a91141db6fd2f08bc",
    "openpyxl-3.1.5-py2.py3-none-any.whl": "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2",
    "et_xmlfile-2.0.0-py3-none-any.whl": "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa",
    "python_docx-1.2.0-py3-none-any.whl": "3fd478f3250fbbbfd3b94fe1e985955737c145627498896a8a6bf81f4baf66c7",
}
APP_FILES = ("app.py", "netguard.py", "template.docx", "istat_error_codes.json", "templates/index.html")
PAGE_FILES = ("shell.js", "shell.css", "worker.js", "lotwarden.css", "lotwarden-lockup.svg", "eqawarden-lockup.svg")
CSP = ("default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self'; connect-src 'self'; "
       "style-src 'self'; img-src 'self' data: blob:; base-uri 'none'; form-action 'none'; "
       "frame-ancestors 'none'")


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _fetch(url: str, name: str, want: str) -> bytes:
    path = os.path.join(CACHE, name)
    if os.path.exists(path):
        with open(path, "rb") as fh:
            data = fh.read()
    else:
        print(f"  downloading {name}")
        with urllib.request.urlopen(url, timeout=180) as r:
            data = r.read()
    if _sha(data) != want:
        sys.exit(f"{name}: SHA-256 {_sha(data)} is not the pinned {want}. Stopped.")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(data)
    return data


def _pypi_url(wheel: str) -> str:
    name, version = wheel.split("-")[:2]
    with urllib.request.urlopen(f"https://pypi.org/pypi/{name}/{version}/json", timeout=60) as r:
        for f in json.load(r)["urls"]:
            if f["filename"] == wheel:
                return f["url"]
    sys.exit(f"{wheel} is not on PyPI. Stopped.")


def _put(rel: str, data: bytes) -> None:
    path = os.path.join(DIST, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(data)


LW_ENTITY = "LotWarden, a business name of Palladium Labs Pty Ltd (ABN&nbsp;18&nbsp;704&nbsp;792&nbsp;656)"
PQ_OWNS = "All data and reports remain the property of Pathology Queensland."
PQ_APART = "Pathology Queensland is not affiliated with LotWarden or EQAWarden."


def web_edition(html: str) -> str:
    """The hosted web edition's own header and footer in place of the PC program's
    letterhead. The PC program (iSTAT_App) is Pathology Queensland's and keeps its look; the
    web edition is hosted by LotWarden for Pathology Queensland and says so: the LotWarden
    and EQAWarden lockups lead the header, and Pathology Queensland appears only as a small
    "Hosted for" wordmark (taken from the PC page), with the lines PQ_OWNS and PQ_APART. The
    Queensland Government arms and the Queensland Health logo are left out of the web edition."""
    def once(pattern, repl, text, what):
        out, n = re.subn(pattern, lambda m: repl(m) if callable(repl) else repl, text, flags=re.S)
        if n != 1:
            sys.exit(f"templates/index.html: {what} found {n} times, not once: look at web_edition() again.")
        return out

    wordmark = re.search(r'<img class="brand-wordmark" src="(data:image/png;base64,[^"]+)"', html)
    if not wordmark:
        sys.exit("templates/index.html: the pathology queensland wordmark is gone: look at web_edition() again.")
    html = once(r"<title>.*?</title>", "<title>i-STAT operator reports | LotWarden</title>", html, "the title")
    html = once(r"<!-- Pathology Queensland letterhead -->.*?<div class=\"brand-strip\"></div>",
                '<header class="lw-bar">\n'
                '  <div class="lw-brand"><img class="lw-lockup" src="lotwarden-lockup.svg" alt="LotWarden">'
                '<span class="lw-sep"></span><img class="lw-lockup" src="eqawarden-lockup.svg" alt="EQAWarden">'
                '<span class="lw-tag">i-STAT operator reports<small>Web edition</small></span></div>\n'
                f'  <div class="lw-for"><div class="lw-for-mark"><span>Hosted for</span><img class="lw-pq" src="{wordmark.group(1)}" '
                f'alt="Pathology Queensland"></div><div class="lw-own">{PQ_OWNS[:-1]}</div></div>\n</header>', html, "the letterhead")
    html = once(r'<div class="header">\s*<h1>.*?</h1>\s*<p>.*?</p>\s*</div>',
                '<div class="header">\n    <h1>i-STAT operator reports</h1>\n'
                '    <p>Point of care testing <span class="dot">&middot;</span> operators, cartridges and simulators</p>\n  </div>',
                html, "the page heading")
    html = once(r'<div class="footer">\s*<div class="footer-crest">.*?</div>(?:\s*<div class="footer-text"[^>]*>.*?</div>){3}\s*</div>',
                '<div class="footer lw-footer">\n'
                f'    <div class="footer-text">Web edition hosted by {LW_ENTITY}, for Pathology Queensland. {PQ_OWNS}</div>\n'
                f'    <div class="footer-text">{PQ_APART}</div>\n'
                '    <div class="footer-text">Exports are read and reports made in this page, on this computer. Nothing is sent anywhere.</div>\n'
                '    <div class="footer-text">i-STAT is a trademark of Abbott. This tool is not made, endorsed or supported by Abbott.</div>\n'
                '  </div>', html, "the footer")
    return html


def page(html: str) -> tuple[str, str, str]:
    """The app's page with its style and script moved out and its inline attributes renamed:
    (index.html, istat.css, istat.js)."""
    css = re.search(r"<style>(.*?)</style>", html, re.S)
    js = re.search(r"<script>(.*?)</script>", html, re.S)
    if not (css and js) or len(re.findall(r"<script>", html)) != 1 or len(re.findall(r"<style>", html)) != 1:
        sys.exit("templates/index.html no longer has one <style> and one <script>: look at page() again.")

    def rename(text):
        text = re.sub(r'(?<=[\s"\'`])on([a-z]+)="', r'data-on\1="', text)
        return re.sub(r'(?<=[\s"\'`])style="', 'data-css="', text)

    head = ('<link rel="icon" href="data:,">\n<link rel="stylesheet" href="shell.css">\n<link rel="stylesheet" href="istat.css">\n<link rel="stylesheet" href="lotwarden.css">\n'
            '<script src="shell.js" defer></script>\n<script src="istat.js" defer></script>')
    out = html[:css.start()] + head + html[css.end():js.start()] + html[js.end():]
    out = rename(out)
    script = rename(js.group(1))
    for name, text in (("index.html", out), ("istat.js", script)):
        left = re.findall(r'(?<=[\s"\'`])(on[a-z]+|style)="', text)
        if left:
            sys.exit(f"{name}: inline attributes left after renaming: {sorted(set(left))}")
    return out, css.group(1), script


def build() -> dict:
    if os.path.isdir(DIST):
        shutil.rmtree(DIST)
    os.makedirs(DIST)
    for name, want in PYODIDE_CORE.items():
        _put(f"pyodide/{name}", _fetch(PYODIDE_URL + name, f"pyodide/{name}", want))
    lock = json.loads(open(os.path.join(DIST, "pyodide", "pyodide-lock.json"), encoding="utf-8").read())
    need, todo = [], list(PACKAGES)
    while todo:
        p = todo.pop()
        if p not in need:
            need.append(p)
            todo += lock["packages"][p].get("depends", [])
    for p in sorted(need):
        e = lock["packages"][p]
        _put(f"pyodide/{e['file_name']}", _fetch(PYODIDE_URL + e["file_name"], f"pyodide/{e['file_name']}", e["sha256"]))
    for wheel, want in WHEELS.items():
        url = "" if os.path.exists(os.path.join(CACHE, "wheels", wheel)) else _pypi_url(wheel)
        _put(f"wheels/{wheel}", _fetch(url, f"wheels/{wheel}", want))

    with open(os.path.join(APP_DIR, "templates", "index.html"), encoding="utf-8") as fh:
        html, css, js = page(web_edition(fh.read()))
    _put("index.html", html.encode("utf-8"))
    _put("istat.css", css.encode("utf-8"))
    _put("istat.js", js.encode("utf-8"))
    for f in PAGE_FILES:
        with open(os.path.join(SRC, "page", f), "rb") as fh:
            _put(f, fh.read())

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in APP_FILES:
            z.write(os.path.join(APP_DIR, f), "iSTAT_App/" + f)
        z.write(os.path.join(SRC, "bridge.py"), "browser/bridge.py")
    _put("istat-app.zip", buf.getvalue())
    _put("_headers", ("/*\n  Content-Security-Policy: " + CSP + "\n  X-Content-Type-Options: nosniff\n"
                      "  Referrer-Policy: no-referrer\n  Cross-Origin-Opener-Policy: same-origin\n"
                      "  Permissions-Policy: camera=(), microphone=(), geolocation=()\n").encode())
    files = {}
    for d, _x, fs in os.walk(DIST):
        for f in fs:
            full = os.path.join(d, f)
            with open(full, "rb") as fh:
                files[os.path.relpath(full, DIST).replace(os.sep, "/")] = _sha(fh.read())
    manifest = {"pyodide": PYODIDE, "packages": sorted(need), "wheels": sorted(WHEELS), "files": files}
    _put("manifest.json", json.dumps(manifest, indent=1, sort_keys=True).encode())
    size = sum(os.path.getsize(os.path.join(d, f)) for d, _x, fs in os.walk(DIST) for f in fs)
    print(f"Built {DIST}: {len(files) + 1} files, {size / 1e6:.1f} MB")
    return manifest


def serve(port: int) -> None:
    import http.server

    class Handler(http.server.SimpleHTTPRequestHandler):
        extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                          ".wasm": "application/wasm", ".js": "text/javascript"}

        def __init__(self, *a, **k):
            super().__init__(*a, directory=DIST, **k)

        def end_headers(self):
            self.send_header("Content-Security-Policy", CSP)
            self.send_header("Cache-Control", "no-store")
            super().end_headers()

        def log_message(self, *a):
            pass

    http.server.ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--serve", action="store_true")
    ap.add_argument("--port", type=int, default=8780)
    a = ap.parse_args()
    build()
    if a.serve:
        print(f"Serving at http://127.0.0.1:{a.port}/")
        serve(a.port)
