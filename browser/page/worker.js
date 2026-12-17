"use strict";
// The i-STAT app's Python, in a background worker: Pyodide runs iSTAT_App/app.py unchanged
// through browser/bridge.py. shell.js sends {id, op, ...}; each answer carries the same id.
// Progress during a report run is sent as {op: "progress"} without an id.
importScripts("pyodide/pyodide.js");
let py = null, B = null;

const stage = (text) => postMessage({op: "stage", text});
async function start(m) {
  const t0 = performance.now();
  stage("Loading Python (step 1 of 4)");
  py = await loadPyodide({indexURL: new URL("pyodide/", location.href).href});
  stage("Loading the spreadsheet, chart and Word parts (step 2 of 4)");
  const man = await (await fetch("manifest.json")).json();
  await py.loadPackage(man.packages.concat(man.wheels.map((w) => new URL("wheels/" + w, location.href).href)));
  stage("Starting the report generator (step 3 of 4)");
  py.unpackArchive(await (await fetch("istat-app.zip")).arrayBuffer(), "zip", {extractDir: "/istat"});
  py.runPython("import sys; sys.path.insert(0, '/istat/browser')");
  B = py.pyimport("bridge");
  const info = B.setup("/istat/iSTAT_App", m.user || "").toJs({dict_converter: Object.fromEntries});
  // matplotlib builds its font list on first use: done now, not in the first report run
  stage("Preparing the charts (step 4 of 4)");
  py.runPython("import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot");
  return {ms: Math.round(performance.now() - t0), info};
}

const OPS = {
  start,
  request: (m) => B.request(m.method, m.path, py.toPy(m.form || {}), py.toPy(m.files || {})).toJs({dict_converter: Object.fromEntries}),
  run: () => B.run_pending((s) => postMessage({op: "progress", progress: s})),
  put_state: (m) => B.put_state(JSON.stringify(m.files)),
  take_state: () => B.take_state(),
  take_reports: (m) => B.take_reports(!!m.zip),
};

self.onmessage = async (ev) => {
  const m = ev.data;
  try {
    postMessage({id: m.id, ok: true, result: await OPS[m.op](m)});
  } catch (e) {
    postMessage({id: m.id, ok: false, error: String(e && e.message || e)});
  }
};
