# The i-STAT Report Generator in the browser

The i-STAT app (iSTAT_App/app.py) and its own page (templates/index.html) run unchanged inside
a web page: Python for the browser (Pyodide) runs the app in a background worker, and the
page's calls to its routes are answered there. Nothing is installed on the PC and nothing the
page reads is sent anywhere: the export, the reports and the history stay on the PC.

## Where things are kept

The page asks for a folder once (Edge and Chrome remember it):

| What | Where |
| --- | --- |
| The reports (.docx) | `<folder>/Reports/iSTAT/<YYYY-MM Month>/<HHS>/`, as the PC bundle files them |
| The histories (error rate, staff follow-up, error type, analyser activity) | `<folder>/iSTAT_App/`, encrypted with the history password |
| The password file and audit log | `<folder>/iSTAT_App/history.keymeta` and `audit.log` |

Choosing the PC bundle's own folder carries on its history, with the same password. A shared
OneDrive or network folder gives everyone who uses it the same history. In browsers without
folder access the reports download as one zip and the history lasts only until the page closes.

## What differs from the PC

- **The licence.** The PC bundle runs under a licence file tied to the PC. The sign-in in front
  of the page (Cloudflare Access) decides who may use it instead.
- **Who.** The audit log names the person signed in, not the Windows user.
- **Speed.** A month of the fictional export takes about 19 s in the page against 5 s on a PC:
  Python as WebAssembly is slower.

## Files

| File | What it is |
| --- | --- |
| `bridge.py` | runs the app in the page: licence, thread and files (see its docstring) |
| `page/shell.js` | the page's calls to its routes, the folder, the renamed inline attributes |
| `page/worker.js` | Pyodide, in a background worker |
| `page/shell.css` | the folder banner and start-up card |
| `page/lotwarden.css`, `page/lotwarden-lockup.svg`, `page/eqawarden-lockup.svg` | the web edition's look: the build (`web_edition()`) puts a LotWarden and EQAWarden header and footer in place of the PC program's letterhead, with Pathology Queensland as a small "Hosted for" wordmark, the line that its data and reports remain its property, and the line that it is not affiliated with LotWarden or EQAWarden. The PC program keeps its own look. |
| `../devtools/build_browser.py` | builds `browser/dist/`; every download is pinned by SHA-256 |
| `../devtools/check_browser.py` | runs two fictional months as a PC does and in Chromium, and compares |
| `../devtools/make_test_export.py` | writes the fictional exports (every name in them starts TEST) |

## Results (12/2026)

`python devtools/check_browser.py`: 10 passed, 0 failed.

- July then August, 8 reports each: every report's text (paragraphs, tables, headers and
  footers) is the same as the PC's. Of the 56 pictures, 32 are byte-identical and the rest are
  the same charts a pixel or two larger or smaller (another build of matplotlib's font renderer).
- The history is written to the folder encrypted, and the audit log records the password being
  set and both runs.
- The page starts under its security policy and cannot open a connection to another address.
