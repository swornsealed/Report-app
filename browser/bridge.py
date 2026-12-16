"""The i-STAT report app in the browser.

iSTAT_App/app.py runs unchanged inside the page (Pyodide). Its own page calls its own routes
(/preview, /generate, /progress, /lock_status, /unlock); page/shell.js passes those calls here
and they are answered by the app through Flask's test client, in the page, so nothing is sent
anywhere. Three things differ from a PC, and are set up here:

  the licence     The PC bundle runs only under a licence file tied to the PC. A page has no
                  PC to tie it to: the sign-in in front of the page decides who may use it, so
                  the licence check is left out.
  the thread      /generate starts the report run in a thread. A page has no threads, so the
                  run is kept and started straight after (run_pending); its progress is sent
                  to the page as it goes, and /progress answers from that.
  the files       The histories, their password file and the audit log live in the app's
                  folder on a PC. Here they come from the folder chosen on the page (put_state)
                  and go back to it (take_state), and the finished reports are handed to the
                  page to save there too (take_reports).
"""
import base64
import glob
import hashlib
import io
import json
import os
import sys
import threading as _threading
import time
import types
import zipfile

APP = None              # the app module (iSTAT_App/app.py)
_pending = []           # report runs /generate started
_state_seen = {}        # state file -> SHA-256 last handed to the page


class _RunLater:
    """threading.Thread for the app: start() keeps the run for run_pending."""

    def __init__(self, target=None, args=(), kwargs=None, daemon=None, **_):
        self._run = (target, args, kwargs or {})

    def start(self):
        _pending.append(self._run)

    def join(self, timeout=None):
        return None


def setup(app_dir, user=""):
    """Import the app from app_dir with the three differences above."""
    global APP
    if user:
        os.environ["USER"] = user            # getpass.getuser(): the audit log names who it was
    sys.path.insert(0, app_dir)
    import app as A
    funcs = A.app.before_request_funcs.get(None, [])
    A.app.before_request_funcs[None] = [f for f in funcs if f.__name__ != "_enforce_licence"]
    shim = types.ModuleType("threading")
    shim.__dict__.update({k: getattr(_threading, k) for k in dir(_threading) if not k.startswith("__")})
    shim.Thread = _RunLater
    A.threading = shim
    APP = A
    return {"app_dir": A.APP_DIR, "reports_root": A.REPORTS_ROOT}


def request(method, path, form=None, files=None):
    """One call from the app's page: (status, content type, body text)."""
    data = dict(form or {})
    for name, (filename, b64) in (files or {}).items():
        data[name] = (io.BytesIO(base64.b64decode(b64)), filename)
    with APP.app.test_client() as c:
        r = c.open(path, method=method, data=data or None,
                   content_type="multipart/form-data" if data else None)
        return {"status": r.status_code, "type": r.content_type, "body": r.get_data(as_text=True)}


def run_pending(notify=None, every=0.25):
    """Run the report runs /generate started, telling notify(progress) as they go."""
    last = [0.0]

    def tell(*_):
        now = time.monotonic()
        if notify and now - last[0] >= every:
            last[0] = now
            notify(json.dumps(APP.progress, default=str))

    while _pending:
        target, args, kwargs = _pending.pop(0)
        old = sys.getprofile()
        sys.setprofile(tell)
        try:
            target(*args, **kwargs)
        finally:
            sys.setprofile(old)
    return json.dumps(APP.progress, default=str)


def _state_paths():
    d = APP.APP_DIR
    names = set(glob.glob(os.path.join(d, "*history*"))) | {APP.KEYMETA_PATH, APP.AUDIT_LOG_PATH}
    return sorted(p for p in names if os.path.isfile(p))


def put_state(files_json):
    """The histories, password file and audit log from the folder chosen on the page:
    {name: base64}. Anything of the same name already here is replaced; a new folder
    starts the app locked again."""
    files = json.loads(files_json)
    for p in _state_paths():
        if os.path.basename(p) not in files:
            os.remove(p)
    for name, b64 in files.items():
        name = os.path.basename(name)
        if not (("history" in name) or name in ("history.keymeta", "audit.log")):
            continue
        with open(os.path.join(APP.APP_DIR, name), "wb") as fh:
            fh.write(base64.b64decode(b64))
    for h in APP._audit.handlers:               # the audit log reopens on its next line
        h.close()
    APP._hist_fernet = None
    _state_seen.clear()
    for p in _state_paths():
        _state_seen[os.path.basename(p)] = _sha(p)
    return len(files)


def take_state():
    """The state files changed since last asked: {name: base64}."""
    out = {}
    for h in APP._audit.handlers:
        h.flush()
    for p in _state_paths():
        name, s = os.path.basename(p), _sha(p)
        if _state_seen.get(name) != s:
            with open(p, "rb") as fh:
                out[name] = base64.b64encode(fh.read()).decode()
            _state_seen[name] = s
    return json.dumps(out)


def take_reports(as_zip=False):
    """The finished reports, as paths under the Reports folder, taken out of the page's
    memory as they are handed over: {path: base64}, or one zip."""
    root = APP.REPORTS_ROOT
    found = sorted(glob.glob(os.path.join(root, "**", "*"), recursive=True))
    files = [p for p in found if os.path.isfile(p)]
    if as_zip:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for p in files:
                z.write(p, os.path.join("Reports", os.path.relpath(p, root)))
        out = {"zip": base64.b64encode(buf.getvalue()).decode()}
    else:
        out = {}
        for p in files:
            with open(p, "rb") as fh:
                out["Reports/" + os.path.relpath(p, root).replace(os.sep, "/")] = base64.b64encode(fh.read()).decode()
    for p in files:
        os.remove(p)
    return json.dumps(out)


def _sha(p):
    with open(p, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()
