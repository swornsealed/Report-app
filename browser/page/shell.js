"use strict";
/* The i-STAT app's own page, run in the browser.

   The page (iSTAT_App/templates/index.html) is the PC's, unchanged except that the build
   moves its style and script into files and renames its style and on... attributes (this
   page's security policy refuses inline code). This file, loaded first, does the rest:

   - fetch: the page's calls to its own routes go to the app running in worker.js
   - the folder: the histories, their password file and the audit log are read from and
     written back to <chosen folder>/iSTAT_App, and the reports are saved under
     <chosen folder>/Reports/iSTAT, the layout of the PC bundle (choose the bundle folder
     and its history and password carry over). Without folder access (browsers other than
     Edge and Chrome) the reports download as one zip and the history lasts only until the
     page is closed.
   - data-css and data-on...: the renamed attributes, applied without inline code */

const ROUTES = ["/lock_status", "/unlock", "/preview", "/generate", "/progress", "/open_folder"];
const FOLDER_DB = "istat-folder";
const STATE_DIR = "iSTAT_App";
const STATE_FILE = /history|^audit\.log$/;
const realFetch = window.fetch.bind(window);

/* ── the worker ─────────────────────────────────────────────────────────── */
const worker = new Worker("worker.js");
let seq = 0;
const waiting = new Map();
let progress = null, running = false, finished = null;
worker.onmessage = (ev) => {
  const m = ev.data;
  if (m.op === "progress") { progress = JSON.parse(m.progress); return; }
  if (m.op === "stage") { const e = document.getElementById("ol-veil-stage"); if (e) e.textContent = m.text; return; }
  const w = waiting.get(m.id);
  if (!w) return;
  waiting.delete(m.id);
  m.ok ? w.resolve(m.result) : w.reject(new Error(m.error));
};
function ask(op, extra) {
  return new Promise((resolve, reject) => {
    const id = ++seq;
    waiting.set(id, {resolve, reject});
    worker.postMessage(Object.assign({id, op}, extra || {}));
  });
}

/* ── the banner ─────────────────────────────────────────────────────────── */
const bar = document.createElement("div");
bar.id = "ol-bar";
bar.innerHTML = `<span id="ol-msg">Starting the report generator in this page...</span>
  <span id="ol-acts"><button id="ol-change" class="ol-link hidden">Change folder</button></span>`;
const veil = document.createElement("div");
veil.id = "ol-veil";
veil.innerHTML = `<div class="ol-card"><h2>i-STAT Report Generator</h2>
  <div id="ol-busy" class="ol-busy" role="status" aria-live="polite"><span class="ol-spin" aria-hidden="true"></span>
    <span><span id="ol-veil-stage">Starting</span> <span id="ol-clock" class="ol-clock"></span></span></div>
  <p id="ol-veil-msg">Starting the report generator in this page. The first time takes longer, while the browser keeps its parts.</p>
  <p class="ol-small">The export you choose is read on this computer, in this page. Nothing is sent anywhere.</p>
  <div id="ol-veil-acts"></div></div>`;
document.addEventListener("DOMContentLoaded", () => { document.body.prepend(bar); document.body.append(veil); });
const say = (t) => { const e = document.getElementById("ol-msg"); if (e) e.textContent = t; };
// the spinner and the seconds count show the page is working; they stop while it waits for a person
let clockFrom = Date.now(), clockTimer = null;
function busy(on) {
  const b = document.getElementById("ol-busy");
  if (!b) return;
  b.classList.toggle("hidden", !on);
  clearInterval(clockTimer);
  if (on) {
    const tick = () => { document.getElementById("ol-clock").textContent = `${Math.round((Date.now() - clockFrom) / 1000)} s`; };
    tick();
    clockTimer = setInterval(tick, 1000);
  }
}
document.addEventListener("DOMContentLoaded", () => busy(true));
const veilSay = (t, buttons) => {
  busy(!(buttons && buttons.length));
  document.getElementById("ol-veil-msg").textContent = t;
  const acts = document.getElementById("ol-veil-acts");
  acts.innerHTML = "";
  for (const [label, fn] of buttons || []) {
    const b = document.createElement("button");
    b.className = "ol-btn"; b.textContent = label; b.addEventListener("click", fn);
    acts.append(b);
  }
};

/* ── the folder ─────────────────────────────────────────────────────────── */
let folder = null;               // a FileSystemDirectoryHandle, or null (zip mode)
const canFolder = !!window.showDirectoryPicker;
function db() {
  return new Promise((res, rej) => {
    const q = indexedDB.open(FOLDER_DB, 1);
    q.onupgradeneeded = () => q.result.createObjectStore("h");
    q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error);
  });
}
async function remembered() {
  try {
    const d = await db();
    return await new Promise((res) => { const g = d.transaction("h").objectStore("h").get("folder"); g.onsuccess = () => res(g.result || null); g.onerror = () => res(null); });
  } catch (e) { return null; }
}
async function remember(h) {
  try { const d = await db(); d.transaction("h", "readwrite").objectStore("h").put(h, "folder"); } catch (e) { /* the folder is asked for again next time */ }
}
async function subdir(path, create) {
  let d = folder;
  for (const part of path.split("/").filter(Boolean)) d = await d.getDirectoryHandle(part, {create});
  return d;
}
async function writeFile(path, b64) {
  const parts = path.split("/");
  const name = parts.pop();
  const d = await subdir(parts.join("/"), true);
  const w = await (await d.getFileHandle(name, {create: true})).createWritable();
  await w.write(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
  await w.close();
}
const b64of = async (blob) => {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
};
async function readState() {
  const files = {};
  if (!folder) return files;
  let d;
  try { d = await subdir(STATE_DIR, false); } catch (e) { return files; }
  for await (const [name, h] of d.entries()) {
    if (h.kind === "file" && STATE_FILE.test(name)) files[name] = await b64of(await h.getFile());
  }
  return files;
}
async function saveState() {
  const changed = JSON.parse(await ask("take_state"));
  if (!folder) return;
  for (const [name, b64] of Object.entries(changed)) await writeFile(STATE_DIR + "/" + name, b64);
}
async function useFolder(h) {
  const st = document.getElementById("ol-veil-stage");
  if (st && h) { st.textContent = `Reading ${h.name}`; veilSay("Reading the history in the folder you chose.", []); }
  folder = h;
  if (h) await remember(h);
  const n = await ask("put_state", {files: await readState()});
  say(h ? `Folder: ${h.name}. Reports are saved in ${h.name}/Reports/iSTAT; the history is kept in ${h.name}/${STATE_DIR}` +
            (n ? "." : " (new: no history there yet).")
        : "No folder: the reports download as one zip file, and the history lasts only until this page is closed.");
  document.getElementById("ol-change").classList.toggle("hidden", !canFolder);
}
async function pickFolder() {
  try {
    const h = await window.showDirectoryPicker({id: "istat", mode: "readwrite", startIn: "documents"});
    await useFolder(h);
    return true;
  } catch (e) { return false; }
}
async function chooseFolder() {
  if (!canFolder) { await useFolder(null); return; }
  const h = await remembered();
  await new Promise((done) => {
    const pick = async () => { if (await pickFolder()) done(); };
    const again = async () => {
      if ((await h.requestPermission({mode: "readwrite"})) === "granted") { await useFolder(h); done(); }
    };
    veilSay("Choose the folder where the i-STAT reports and history are kept: a OneDrive or network folder, " +
            "or the report generator's own folder to carry on its history.",
            h ? [[`Use ${h.name} again`, again], ["Choose another folder", pick]] : [["Choose the i-STAT folder", pick]]);
  });
}

/* ── the routes ─────────────────────────────────────────────────────────── */
let ready = null;
async function formOf(body) {
  const form = {}, files = {};
  if (body instanceof FormData) {
    for (const [k, v] of body.entries()) {
      if (v instanceof Blob) files[k] = [v.name || "upload.xlsx", await b64of(v)];
      else form[k] = String(v);
    }
  }
  return {form, files};
}
const json = (obj, status) => new Response(JSON.stringify(obj), {status: status || 200, headers: {"Content-Type": "application/json"}});

async function finishRun() {
  try {
    const final = progress = JSON.parse(await ask("run"));
    const reports = JSON.parse(await ask("take_reports", {zip: !folder}));
    let where;
    if (folder) {
      for (const [path, b64] of Object.entries(reports)) await writeFile(path, b64);
      const one = Object.keys(reports)[0] || "";
      where = folder.name + "/" + one.split("/").slice(0, 3).join("/");
    } else {
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([Uint8Array.from(atob(reports.zip), (c) => c.charCodeAt(0))], {type: "application/zip"}));
      a.download = "i-STAT reports.zip";
      document.body.append(a); a.click(); a.remove();
      where = "i-STAT reports.zip (in Downloads)";
    }
    await saveState();
    finished = Object.assign({}, final, {output: where, complete: true});
  } catch (e) {
    finished = Object.assign({}, progress || {}, {complete: true, errors: ((progress || {}).errors || []).concat(["The run stopped: " + e.message])});
  }
  running = false;
}

window.fetch = async function (input, init) {
  const url = new URL(typeof input === "string" ? input : input.url, location.href);
  if (url.origin !== location.origin || !ROUTES.includes(url.pathname)) return realFetch(input, init);
  await ready;
  const method = ((init && init.method) || "GET").toUpperCase();
  if (url.pathname === "/progress") {
    if (finished && !running) return json(finished);
    return json(Object.assign({}, progress || {total: 0, done: 0, current: "Starting..."}, {complete: false}));
  }
  if (url.pathname === "/open_folder") {
    say(folder ? `The reports are in ${finished ? finished.output : folder.name}: open it in File Explorer (a page cannot open folders).`
               : "The reports were downloaded as i-STAT reports.zip.");
    return json({status: "ok"});
  }
  const {form, files} = await formOf(init && init.body);
  const r = await ask("request", {method, path: url.pathname + url.search, form, files});
  if (url.pathname === "/unlock") await saveState();
  if (url.pathname === "/generate" && r.status === 200) {
    running = true; finished = null; progress = null;
    finishRun();
  }
  return new Response(r.body, {status: r.status, headers: {"Content-Type": r.type}});
};

/* ── renamed attributes: data-css and data-on<event> ──────────────────── */
function applyCss(root) {
  const els = root.querySelectorAll ? [root, ...root.querySelectorAll("[data-css]")] : [];
  for (const el of els) {
    if (el.hasAttribute && el.hasAttribute("data-css")) { el.style.cssText = el.getAttribute("data-css"); el.removeAttribute("data-css"); }
  }
}
new MutationObserver((list) => {
  for (const m of list) for (const n of m.addedNodes) if (n.nodeType === 1) applyCss(n);
}).observe(document.documentElement, {childList: true, subtree: true});
document.addEventListener("DOMContentLoaded", () => applyCss(document.body));

// a handler is calls only: name(args); name2(); event.stopPropagation(). Arguments are
// quoted text, numbers, this, this.<property> and event: nothing is evaluated as code.
function splitTop(s, sep) {
  const out = []; let cur = "", q = null, depth = 0;
  for (const ch of s) {
    if (q) { cur += ch; if (ch === q) q = null; continue; }
    if (ch === "'" || ch === '"') { q = ch; cur += ch; continue; }
    if (ch === "(") depth++;
    if (ch === ")") depth--;
    if (ch === sep && depth === 0) { out.push(cur.trim()); cur = ""; continue; }
    cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}
function argOf(a, el, ev) {
  if (/^'.*'$|^".*"$/.test(a)) return a.slice(1, -1);
  if (/^-?\d+(\.\d+)?$/.test(a)) return Number(a);
  if (a === "this") return el;
  if (a === "event") return ev;
  if (a === "true" || a === "false") return a === "true";
  const m = a.match(/^this\.(\w+)$/);
  if (m) return el[m[1]];
  throw new Error("handler argument not supported: " + a);
}
function runHandler(code, el, ev) {
  for (const st of splitTop(code, ";")) {
    if (st === "event.stopPropagation()") { ev.__olStop = true; continue; }
    if (st === "event.preventDefault()") { ev.preventDefault(); continue; }
    const m = st.match(/^(\w+)\((.*)\)$/);
    if (!m || typeof window[m[1]] !== "function") { console.error("handler not supported:", st); continue; }
    window[m[1]](...splitTop(m[2], ",").map((a) => argOf(a, el, ev)));
  }
}
for (const type of ["click", "change", "input"]) {
  document.addEventListener(type, (ev) => {
    for (let el = ev.target; el && el !== document; el = el.parentElement) {
      const code = el.getAttribute && el.getAttribute("data-on" + type);
      if (code) runHandler(code, el, ev);
      if (ev.__olStop) break;
    }
  });
}

/* ── start ──────────────────────────────────────────────────────────────── */
ready = (async () => {
  await new Promise((r) => (document.readyState === "loading" ? document.addEventListener("DOMContentLoaded", r) : r()));
  let user = "";
  try {        // who signed in (Cloudflare Access), for the audit log
    const r = await realFetch("/cdn-cgi/access/get-identity", {credentials: "same-origin"});
    if (r.ok) user = (await r.json()).email || "";
  } catch (e) { /* not behind the sign-in (a test copy): the audit log says "unknown" */ }
  const started = await ask("start", {user: user || "unknown"});
  // from here the page itself opens no connection at all
  const lock = document.createElement("meta");
  lock.httpEquiv = "Content-Security-Policy";
  lock.content = "connect-src 'none'";
  document.head.append(lock);
  window.__istatStarted = started;
  await chooseFolder();
  veil.classList.add("hidden");
  document.getElementById("ol-change").addEventListener("click", pickFolder);
})();
ready.catch((e) => { veilSay("The report generator could not start: " + e.message); busy(false); });
