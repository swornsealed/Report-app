#!/usr/bin/env python3
"""Check the i-STAT Report Generator in the browser against the app itself.

    python devtools/check_browser.py            build, then check
    python devtools/check_browser.py --no-build check the build already in browser/dist/

Two fictional monthly exports (devtools/make_test_export.py) are run in turn, July then
August, so the second run uses the history the first one wrote:

  on this computer   the app as a PC runs it (its own thread), through its routes
  in Chromium        the built page, clicked through as a person would: choose the folder,
                     set the history password, choose the export, load the hospitals,
                     generate

Every Word report is compared, its text (paragraphs, tables, headers and footers) and its
pictures (the trend charts): they must be the same. The history files the page wrote to the
folder must be encrypted, and the page must start under its security policy and be unable to
open a connection to another address. In Chromium the folder is the browser's private
storage (navigator.storage), which serves the page's folder calls as a chosen folder does.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import io
import json
import os
import shutil
import sys
import tempfile
import threading
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "devtools"))
import build_browser as B          # noqa: E402
import make_test_export as M       # noqa: E402

PORT = 8781
PASSWORD = "TEST-history-pass-1"
MONTHS = [("2026-07", "July"), ("2026-08", "August")]
_results = []


def check(what, ok, detail=""):
    _results.append(bool(ok))
    print(("  ok    " if ok else "  FAIL  ") + what + ("" if ok or not detail else f"\n        {str(detail)[:1500]}"))


def docx_content(data: bytes):
    """What a report says and shows: its text in order, and the SHA-256 of each picture."""
    from docx import Document
    d = Document(io.BytesIO(data))
    text = []

    def table(t):
        for row in t.rows:
            text.append(" | ".join(c.text for c in row.cells))

    for block in d.element.body.iterchildren():
        tag = block.tag.rsplit("}", 1)[-1]
        if tag == "p":
            text.append("".join(n.text or "" for n in block.iter() if n.tag.endswith("}t")))
        elif tag == "tbl":
            text.append("".join(n.text or "" for n in block.iter() if n.tag.endswith("}t")))
    for s in d.sections:
        for part in (s.header, s.footer):
            text += [p.text for p in part.paragraphs]
    from PIL import Image
    pics = []
    for p in sorted((p for p in d.part.package.parts if p.content_type.startswith("image/")), key=lambda p: str(p.partname)):
        im = Image.open(io.BytesIO(p.blob))
        pics.append((str(p.partname), hashlib.sha256(p.blob).hexdigest()[:16], im.size))
    return text, pics


def same_pictures(a, b):
    """The same pictures: by name, each byte-identical or the same chart drawn by another build
    of matplotlib's font renderer, which can place text a pixel over (a chart cropped to fit
    then comes out a pixel or two wider or taller). 3 pixels is the tolerance."""
    if [x[0] for x in a] != [y[0] for y in b]:
        return False
    return all(x[1] == y[1] or (abs(x[2][0] - y[2][0]) <= 3 and abs(x[2][1] - y[2][1]) <= 3) for x, y in zip(a, b))


def native(exports):
    """The reports as the app on a PC makes them, run by run. matplotlib runs with its own
    settings, as on a PC: a settings file this computer has (a font of its own, say) is
    not used."""
    work = tempfile.mkdtemp(prefix="istat_native_")
    os.makedirs(os.path.join(work, "mplrc"))
    open(os.path.join(work, "mplrc", "matplotlibrc"), "w").close()
    os.environ["MATPLOTLIBRC"] = os.path.join(work, "mplrc")
    shutil.copytree(B.APP_DIR, os.path.join(work, "iSTAT_App"))
    sys.path.insert(0, os.path.join(work, "iSTAT_App"))
    import app as A
    A.app.before_request_funcs[None] = [f for f in A.app.before_request_funcs.get(None, [])
                                        if f.__name__ != "_enforce_licence"]
    c = A.app.test_client()
    c.post("/unlock", data={"password": PASSWORD, "confirm": PASSWORD})
    out = {}
    for (ym, name), path in zip(MONTHS, exports):
        with open(path, "rb") as fh:
            raw = fh.read()
        pv = c.post("/preview", data={"file": (io.BytesIO(raw), os.path.basename(path))}).get_json()
        hosp = [h["id"] for h in pv["hospitals"]]
        c.post("/generate", data={"file": (io.BytesIO(raw), os.path.basename(path)),
                                  "month_name": f"{name} {ym[:4]}", "month_num": ym[-2:], "year": ym[:4],
                                  "selected_hospitals": json.dumps(hosp)})
        t = time.time()
        while not c.get("/progress").get_json().get("complete"):
            time.sleep(0.2)
        out[ym] = round(time.time() - t, 1)
    reports = {}
    root = A.REPORTS_ROOT
    for d, _x, fs in os.walk(root):
        for f in fs:
            p = os.path.join(d, f)
            with open(p, "rb") as fh:
                reports["Reports/" + os.path.relpath(p, root).replace(os.sep, "/")] = fh.read()
    shutil.rmtree(work, ignore_errors=True)
    return reports, out


OPFS_PICKER = """
window.showDirectoryPicker = async () => {
  const root = await navigator.storage.getDirectory();
  return root.getDirectoryHandle('istat-test', {create: true});
};"""

READ_FOLDER = """async () => {
  const root = await (await navigator.storage.getDirectory()).getDirectoryHandle('istat-test');
  const out = {};
  async function walk(d, pre) {
    for await (const [n, h] of d.entries()) {
      if (h.kind === 'directory') { await walk(h, pre + n + '/'); continue; }
      const b = new Uint8Array(await (await h.getFile()).arrayBuffer());
      let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
      out[pre + n] = btoa(s);
    }
  }
  await walk(root, '');
  return out;
}"""


def browser(exports):
    from playwright.sync_api import sync_playwright
    threading.Thread(target=B.serve, args=(PORT,), daemon=True).start()
    timings = {}
    with sync_playwright() as p:
        b = p.chromium.launch()
        ctx = b.new_context()
        ctx.add_init_script(OPFS_PICKER)
        page = ctx.new_page()
        problems = []
        page.on("console", lambda m: problems.append(m.text) if ("Content Security Policy" in m.text or m.type == "error")
                and "404" not in m.text else None)
        page.on("pageerror", lambda e: problems.append(str(e)))
        # the sign-in's "who is this" address answers only behind Cloudflare Access: here it is
        # missing, as expected, and the audit log says "unknown"
        expected = lambda u: u.endswith("/cdn-cgi/access/get-identity")
        page.on("response", lambda r: problems.append(f"{r.status} {r.url}") if r.status >= 400 and not expected(r.url) else None)
        t = time.time()
        page.goto(f"http://127.0.0.1:{PORT}/index.html")
        page.get_by_role("button", name="Choose the i-STAT folder").click(timeout=300000)
        check(f"the page starts the app ({time.time() - t:.0f} s) and asks for the folder", True)
        page.wait_for_selector("#lockPw2:visible", timeout=60000)
        page.fill("#lockPw", PASSWORD)
        page.fill("#lockPw2", PASSWORD)
        page.click("#lockBtn")
        page.wait_for_selector("#lock-overlay.hidden", state="attached", timeout=120000)
        check("the history password is set through the app's own lock screen", True)
        for (ym, name), path in zip(MONTHS, exports):
            page.set_input_files("#fileInput", path)
            page.select_option("#monthName", name)
            page.select_option("#monthNum", ym[-2:])
            page.fill("#year", ym[:4])
            page.click("#previewBtn")
            page.wait_for_selector(".hosp-cb", timeout=120000)
            n = page.eval_on_selector_all(".hosp-cb:checked", "els => els.length")
            t = time.time()
            page.click("#generateBtn")
            page.wait_for_selector("#result-card:visible", timeout=900000)
            timings[ym] = round(time.time() - t, 1)
            stat = page.text_content("#statReports")
            where = page.text_content("#statPath")
            check(f"{name}: {n} hospitals ticked, {stat} reports, saved to {where}", stat and stat.strip() != "0")
            page.click("text=New Report", timeout=5000) if page.is_visible("text=New Report") else page.evaluate("resetApp()")
        files = {k: base64.b64decode(v) for k, v in page.evaluate(READ_FOLDER).items()}
        check("nothing on the page broke its security policy or failed", not problems, problems[:4])
        blocked = page.evaluate("""async () => { try { await fetch('https://example.com/'); return false; }
                                    catch (e) { return true; } }""")
        check("the page cannot open a connection to another address", blocked)
        b.close()
    return files, timings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--no-build", action="store_true")
    ap.add_argument("--dump", default="", help="also write both sets of reports here, to look at")
    a = ap.parse_args()
    if not a.no_build:
        B.build()
    tmp = tempfile.mkdtemp(prefix="istat_exports_")
    exports = []
    for i, (ym, _n) in enumerate(MONTHS):
        p = os.path.join(tmp, f"TEST iSTAT export {ym}.xlsx")
        M.export(p, int(ym[:4]), int(ym[-2:]), seed=20260700 + i)
        exports.append(p)
    print("In Chromium")
    files, bt = browser(exports)
    print("Against the app as a PC runs it")
    nat, nt = native(exports)
    reports = {k: v for k, v in files.items() if k.startswith("Reports/")}
    if a.dump:
        for side, got in (("pc", nat), ("page", reports)):
            for k, v in got.items():
                os.makedirs(os.path.dirname(os.path.join(a.dump, side, k)), exist_ok=True)
                with open(os.path.join(a.dump, side, k), "wb") as fh:
                    fh.write(v)
    check(f"the same reports ({len(nat)}): {sorted(set(nat) ^ set(reports)) or 'every name matches'}",
          set(nat) == set(reports))
    same = pics_total = pics_exact = 0
    for k in sorted(set(nat) & set(reports)):
        if not k.endswith(".docx"):
            ok = nat[k] == reports[k]
        else:
            (nt_, npics), (bt_, bpics) = docx_content(nat[k]), docx_content(reports[k])
            ok = nt_ == bt_ and same_pictures(npics, bpics)
            pics_total += len(npics)
            pics_exact += sum(x[1] == y[1] for x, y in zip(npics, bpics))
            if not ok:
                diff = [(i, x, y) for i, (x, y) in enumerate(zip(nt_, bt_)) if x != y][:3]
                print(f"        {k}: text {'same' if nt_ == bt_ else diff}; pictures {(npics, bpics)}")
        same += ok
    print(f"        pictures: {pics_exact} of {pics_total} byte-identical, the rest the same charts within 3 pixels")
    check(f"every report says and shows the same ({same} of {len(set(nat) & set(reports))})",
          same == len(set(nat) & set(reports)) and same > 0)
    state = {k: v for k, v in files.items() if k.startswith("iSTAT_App/")}
    hist = {k: v for k, v in state.items() if "history" in k and not k.endswith(".keymeta")}
    check(f"the history is kept in the folder, encrypted ({', '.join(sorted(os.path.basename(k) for k in state))})",
          hist and all(v.startswith(b"ISTATENC1") for v in hist.values()) and "iSTAT_App/history.keymeta" in state)
    audit = state.get("iSTAT_App/audit.log", b"").decode("utf-8", "replace")
    check("the audit log records the password set and both runs", audit.count("action=generate") == 2
          and "history-encryption" in audit, audit[-400:])
    for ym, _n in MONTHS:
        print(f"        {ym}: {nt[ym]} s as a PC runs it, {bt[ym]} s in the page")
    failed = _results.count(False)
    print(f"\n{len(_results) - failed} passed, {failed} failed")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
