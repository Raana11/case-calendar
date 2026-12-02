#!/usr/bin/env node
/* Case Calendar – automatic sync (runs in the cloud routine, or locally for tests).

   node automation/sync.js ingest ROLE FILE      save a Google Sheet read (get_values JSON) for ROLE
   node automation/sync.js build [--excel FILE]  apply officer edits to data.json, refresh cases-info.json
                                                 from the Excel (if given), write automation/out/*
   node automation/sync.js causelist PDF EXCEL   add the next court day's High Court cause list to data.json
                                                 (exit 2 = not yet published, exit 3 = already added)
   Officer e-mail addresses come from the CC_EMAILS environment variable (JSON, e.g.
   {"ALO1":"a@x.com","ALO2":"b@x.com","DEO":"c@x.com","cc":"owner@x.com"}) and are never written to the repo.
   "cc" (optional) receives a copy of every officer e-mail.

   Roles and what they fill in their Google Sheet (tab "Cases"):
     DEO  -> S code (counter status)        ALO1 -> C code + Next hearing date (court)
     ALO2 -> G code (GP office)             every role -> Note
   Only cells an officer CHANGED since the last sync are applied, so Tally answers and Legal Cell
   results published in between are not overwritten by old sheet values. */
"use strict";
const fs = require("fs"), path = require("path");
const ROOT = path.resolve(__dirname, "..");
const E = require(path.join(ROOT, "engine.js"));
const STATE = path.join(__dirname, "state"), OUT = path.join(__dirname, "out"), IN = path.join(__dirname, "in");
const CFG = JSON.parse(fs.readFileSync(path.join(__dirname, "config.json"), "utf8"));

const ROLES = {
  DEO:  { code: "S", inputs: ["S code", "Note"], title: "DEO (Section counters)", ask: "S code" },
  ALO1: { code: "C", inputs: ["C code", "Next hearing date", "Note"], title: "ALO-1 (Court)", ask: "C code and the next hearing date" },
  ALO2: { code: "G", inputs: ["G code", "Note"], title: "ALO-2 (GP office)", ask: "G code" },
};
const LABELS = {
  S1: "Counter under circulation", S2: "Pending for GP approval", S3: "Counter filed", S4: "Not required (formal party)",
  C1: "Adjourned", C2: "For counter", C3: "Interim order", C4: "Judgment reserved", C5: "Disposed", C6: "Not reached",
  G1: "Handed to GP office", G2: "Approved by GP", G3: "Pending with GP", G4: "Additional material required",
  G5: "Discussion needed", G6: "Returned for corrections",
};
const BASE_COLS = ["Key", "Case No", "Section", "Hearing date", "Temple", "Court / District", "Petitioner", "Counter filed"];

const pad = n => String(n).padStart(2, "0");
const isoToday = () => { const d = new Date(Date.now() + 5.5 * 3600e3); return d.toISOString().slice(0, 10); }; // IST
const addDays = (iso, k) => { const d = new Date(iso + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + k); return d.toISOString().slice(0, 10); };
const dmy = iso => iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : "";
const toIso = v => { const t = String(v || "").trim(); let m = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/);
  if (m) return `${m[3]}-${pad(+m[2])}-${pad(+m[1])}`; m = t.match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[0] : ""; };
const code = v => (String(v || "").toUpperCase().match(/^\s*([SCG][1-6])\b/) || [])[1] || "";
const withLabel = c => c ? `${c} ${LABELS[c] || ""}`.trim() : "";
const normCaseNo = s => { s = String(s || "").toUpperCase().trim();
  const m = s.match(/^([A-Z().\s]+?)\s*(?:NO\.?)?\s*(\d+)\s*(?:\/|OF)\s*(\d{4})$/);
  return m ? `${m[1].replace(/[^A-Z()]/g, "")} ${+m[2]}/${m[3]}` : s; };
const readJson = (p, dflt) => fs.existsSync(p) ? JSON.parse(fs.readFileSync(p, "utf8")) : dflt;
const writeJson = (p, v, pretty) => { fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, JSON.stringify(v, null, pretty ? 1 : 0)); };
const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/* ---------- ingest: sheet values -> state/ROLE_sheet.json {key: {col: value, "Case No": ...}} ---------- */
function ingest(role, file) {
  if (!ROLES[role]) throw new Error("Unknown role " + role);
  const raw = fs.readFileSync(file, "utf8").trim();
  const j = raw ? JSON.parse(raw) : {};
  const values = Array.isArray(j) ? j : (j.values || []);
  if (!values.length) { console.log(`${role}: sheet empty – nothing read`); writeJson(path.join(IN, `${role}_sheet.json`), {}); return; }
  const header = values[0].map(h => String(h).trim());
  const want = [...BASE_COLS, ...ROLES[role].inputs];
  if (want.some((h, i) => header[i] !== h && !(i === 5 && header[i] === "District")))
    throw new Error(`${role}: the header row of the sheet was changed (expected: ${want.join(" | ")}). Fix row 1 of the sheet; nothing was applied.`);
  const out = {};
  for (const row of values.slice(1)) {
    const rec = Object.fromEntries(header.map((h, i) => [h, String(row[i] == null ? "" : row[i]).trim()]));
    const caseNo = normCaseNo(rec["Case No"]);
    const key = rec.Key || (caseNo ? E.keyOf(caseNo) : "");
    if (!key) continue;
    out[key] = { "Case No": caseNo, ...Object.fromEntries(ROLES[role].inputs.map(c => [c, rec[c] || ""])) };
  }
  writeJson(path.join(IN, `${role}_sheet.json`), out);
  console.log(`${role}: ${Object.keys(out).length} rows read`);
}

/* ---------- forms: Google Form responses (get_values JSON of one response tab) -> in/forms_ROLE.json ---------- */
// the response sheet is en_US: "11/29/2026 21:05:03" and "12/5/2026" are month/day/year
const mdy = v => { const t = String(v || "").trim(); let m = t.match(/(\d{2})-(\d{2})-(\d{4})/);   // dropdown "Mon 07-12-2026"
  if (m) return `${m[3]}-${m[2]}-${m[1]}`; m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${pad(+m[1])}-${pad(+m[2])}`; m = t.match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[0] : ""; };
const FORM_TABS = { ALO1: "ALO-1 responses", ALO2: "ALO-2 responses", DEO: "DEO responses" };
const D_LABELS = { D1: "Affidavit uploaded", D2: "Papers awaited", D3: "Section assigned", D4: "Not an Endowments case",
  D5: "Case data updated", D6: "Case status updated" };
function forms(role, file) {
  if (!FORM_TABS[role]) throw new Error("Unknown role " + role);
  const raw = fs.readFileSync(file, "utf8").trim(), j = raw ? JSON.parse(raw) : {};
  const values = Array.isArray(j) ? j : (j.values || []);
  const header = (values[0] || []).map(h => String(h).trim());
  if (header[0] !== "Timestamp" || header[1] !== "Case number")
    throw new Error(`${role}: the response tab "${FORM_TABS[role]}" does not start with Timestamp | Case number; nothing was applied.`);
  writeJson(path.join(IN, `forms_${role}.json`), { header, rows: values.slice(1) });
  console.log(`${role}: ${values.length - 1} form responses read`);
}

/* ---------- Excel ---------- */
function readExcel(file) {
  const XLSX = require("xlsx");
  const wb = XLSX.readFile(file, { raw: false, cellDates: false });
  const sh = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sh, { defval: "", raw: false });
}

/* ---------- build ---------- */
function build(excel) {
  const now = new Date().toISOString(), today = isoToday();
  const dataPath = path.join(ROOT, "data.json"), ciPath = path.join(ROOT, "cases-info.json");
  const original = fs.readFileSync(dataPath, "utf8");
  const data = JSON.parse(original);
  const cases = new Map(data.cases.map(c => [c.k, { ...c, ds: [...(c.ds || (c.d ? [c.d] : []))] }]));
  const status = { ...(data.status || {}) };
  const summary = { today, excel: null, applied: {}, added: [], unknown: [], sheetRows: {}, emails: [] };

  // 1. Excel -> cases-info.json and counter/section refresh for known cases
  let ciRows = readJson(ciPath, { rows: [] }).rows, ciChanged = false;
  if (excel) {
    const rows = readExcel(excel);
    const ci = E.buildCasesInfo(rows, now);
    ci.meta.source = `endowmentsinfo Excel ${path.basename(excel)} (automatic)`;
    writeJson(ciPath, ci); ciRows = ci.rows; ciChanged = true;
    const ei = E.parseEndowmentsInfo(rows);
    let refreshed = 0;
    for (const c of cases.values()) {
      const rec = ei.map.get(c.n); if (!rec) continue;
      const site = E.COUNTER_LABEL[rec.counter];
      if (c.site !== site) { c.site = site; refreshed++; }
      if (rec.sec && c.s !== rec.sec.toUpperCase()) { c.s = rec.sec.toUpperCase(); refreshed++; }
      if (rec.temple && !c.sub) c.sub = rec.temple;
    }
    summary.excel = { file: path.basename(excel), cases: ci.meta.count, ttd: ci.meta.ttdExcluded, refreshed };
  }
  // number/year -> endowmentsinfo row, to show temple / petitioner / counter in the sheets
  const ci = new Map(ciRows.map(r => [`${r[0]}/${r[1]}`, r]));
  const info = c => ci.get(c.n.replace(/^[^ ]+ /, "")) || [];

  // 2. officer edits -> data.json (only what changed since the sheet was last written)
  for (const [role, R] of Object.entries(ROLES)) {
    const cur = readJson(path.join(IN, `${role}_sheet.json`), null);
    if (cur === null) continue;                             // no read this run
    const snap = readJson(path.join(STATE, `${role}_snapshot.json`), {});
    let n = 0;
    for (const [k, row] of Object.entries(cur)) {
      const before = snap[k] || {};
      const changed = R.inputs.filter(col => (row[col] || "") !== (before[col] || ""));
      if (!changed.length) continue;
      let c = cases.get(k);
      if (!c) {
        if (role !== "ALO1" || !row["Case No"]) { summary.unknown.push(`${role}:${k}`); continue; }
        c = { k, n: row["Case No"], ds: [], site: "Added by ALO-1" };
        const r = info(c); if (r.length) { c.s = r[3]; c.dist = r[4]; c.sub = r[6]; }
        cases.set(k, c); summary.added.push(c.n);
      }
      const st = { ...(status[k] || {}) };
      if (changed.includes(R.inputs[0])) { const v = code(row[R.inputs[0]]); if (v) st[R.code] = v; else delete st[R.code]; }
      if (role === "ALO1" && changed.includes("Next hearing date")) {
        const nd = toIso(row["Next hearing date"]);
        if (nd) { st.nd = nd; if (!c.ds.includes(nd)) { c.ds.push(nd); c.ds.sort(); } c.d = c.ds[c.ds.length - 1]; }
      }
      if (changed.includes("Note") && row.Note) st.note = `${today.slice(8, 10)}-${today.slice(5, 7)} ${R.title.split(" ")[0]}: ${row.Note}`;
      st.at = now; status[k] = st; n++;
    }
    summary.applied[role] = n;
    const cleared = Object.entries(cur).filter(([k, row]) => (snap[k] || {})[R.inputs[0]] && !row[R.inputs[0]]).length;
    if (cleared > 20 && process.env.CC_ALLOW_MASS_CLEAR !== "1")
      throw new Error(`${role}: ${cleared} codes were cleared in the sheet at once. This looks like an accident, so nothing was written. Check the sheet (Version history) and run again.`);
  }

  // 2b. Google Form responses -> data.json (only rows added since the last run; responses are append-only)
  const formState = readJson(path.join(STATE, "forms.json"), {}), formStateNew = { ...formState };
  summary.forms = {};
  for (const role of Object.keys(FORM_TABS)) {
    const f = readJson(path.join(IN, `forms_${role}.json`), null);
    if (!f) continue;
    const done = formState[role] || 0;
    if (f.rows.length < done) { summary.forms[role] = `rows went down from ${done} to ${f.rows.length}; nothing applied`; formStateNew[role] = f.rows.length; continue; }
    const col = re => f.header.findIndex(h => re.test(h));
    const iCase = 1, iCode = col(/happened in court|status at gp|action taken/i), iRem = col(/remark/i);
    // the date question was replaced once (date -> dropdown), so the sheet can have two "Next hearing date" columns
    const iNexts = f.header.map((h, i) => /next hearing/i.test(h) ? i : -1).filter(i => i >= 0);
    let n = 0;
    for (const row of f.rows.slice(done)) {
      const caseNo = normCaseNo(String(row[iCase] || "").split(/\s{2,}|\s+\(/)[0]);
      const k = E.keyOf(caseNo), c = cases.get(k);
      if (!caseNo || !c) { summary.unknown.push(`${role} form: ${row[iCase] || "(blank)"}`); continue; }
      const cd = (String(row[iCode] || "").toUpperCase().match(/^\s*([CGD][1-7])\b/) || [])[1] || "";
      const rem = String(row[iRem] || "").trim(), when = String(row[0] || "");
      const st = { ...(status[k] || {}) };
      if (/^C[1-6]$/.test(cd)) st.C = cd;
      if (/^G[1-6]$/.test(cd)) st.G = cd;
      if (/^D[1-6]$/.test(cd)) st.D = cd;
      if (role === "ALO1") {
        const nd = iNexts.map(i => mdy(row[i])).find(Boolean) || "";
        if (nd) { st.nd = nd; if (!c.ds.includes(nd)) { c.ds.push(nd); c.ds.sort(); } c.d = c.ds[c.ds.length - 1]; }
      }
      const what = /^D[1-6]$/.test(cd) ? `${cd} ${D_LABELS[cd]}` : cd === "G7" ? "Other" : "";
      const wi = mdy(when) || today, dm = `${wi.slice(8, 10)}-${wi.slice(5, 7)}`;
      if (rem || what) st.note = `${dm} ${ROLES[role].title.split(" ")[0]}: ${[what, rem].filter(Boolean).join(" – ")}`;
      st.at = now; status[k] = st; n++;
    }
    summary.forms[role] = n; formStateNew[role] = f.rows.length;
  }
  // committed together with data.json; a run that does not push leaves GitHub (and so the next run) unchanged
  if (JSON.stringify(formStateNew) !== JSON.stringify(formState)) writeJson(path.join(STATE, "forms.json"), formStateNew, true);

  // 3. which cases each sheet shows
  const ds = c => c.ds || [];
  const inWin = (c, lo, hi) => ds(c).some(x => x >= lo && x <= hi);
  const hasFuture = c => ds(c).some(x => x >= today);
  const pick = {
    // court: listed in the last 7 days with no next date yet (not disposed), or listed in the next 7 days
    ALO1: c => (inWin(c, addDays(today, -7), addDays(today, -1)) && !hasFuture(c) && (status[c.k] || {}).C !== "C5")
      || inWin(c, today, addDays(today, 7)),
    // GP office: listed in the next 14 days and counter not filed / under circulation
    ALO2: c => inWin(c, addDays(today, -3), addDays(today, 14)) && (/NOT filed|blank/i.test(c.site || "") || ["S1", "S2"].includes((status[c.k] || {}).S)),
    // DEO: listed in the next 14 days (and the last 3)
    DEO: c => inWin(c, addDays(today, -3), addDays(today, 14)),
  };
  const nextOrLast = c => ds(c).find(x => x >= today) || ds(c)[ds(c).length - 1] || "";
  fs.rmSync(OUT, { recursive: true, force: true }); fs.mkdirSync(OUT, { recursive: true });
  const emails = process.env.CC_EMAILS ? JSON.parse(process.env.CC_EMAILS) : {};
  // the day the e-mails are about: the newest cause list (next court day), else tomorrow
  const clDay = (data.meta || {}).causeListDate || "", nextDay = clDay > today ? clDay : addDays(today, 1);
  // who gets which cause-list case (the same rule as the Google Forms' Apps Script); TTD never
  const notTTD = c => c.s !== "TTD" && !/TTD|TIRUMALA TIRUPATI/i.test(c.sub || "");
  const taskFor = {
    ALO1: c => notTTD(c),
    ALO2: c => notTTD(c) && (/NOT filed|blank/i.test(c.site || "") || ["S1", "S2"].includes((status[c.k] || {}).S) || (status[c.k] || {}).C === "C2"),
    DEO: c => notTTD(c) && (/Not in endowmentsinfo|blank/i.test(c.site || "") || !c.s),
  };
  summary.causeListDay = clDay > today ? clDay : "";
  summary.onCauseList = clDay > today ? [...cases.values()].filter(c => (c.cl || []).includes(clDay)).length : 0;
  // the cause-list Word file (same cases as the e-mails, TTD left out) for ALO-1 and ALO-2
  const clRows = readJson(path.join(IN, "causelist_rows.json"), null);
  let attach = null;
  if (clRows && clRows.date === nextDay) {
    const name = `Endowments_Cause_List_${dmy(nextDay).replace(/\//g, ".")}.docx`, file = path.join(OUT, name);
    const withSec = clRows.rows.map(r => { const c = cases.get(E.keyOf(r.caseNo.replace("/", " "))) || {};
      return r.sec || !c.s ? r : { ...r, sec: `${String(c.s).toUpperCase()}(SEC)` }; });   // section from the app if the list has none
    causeListDocx(file, nextDay, withSec.filter(r => !/TTD/i.test(r.sec)));
    attach = { filename: name, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", path: file };
    summary.causeListFile = { file: name, rows: clRows.rows.length };
  }
  for (const [role, R] of Object.entries(ROLES)) {
    const cur = readJson(path.join(IN, `${role}_sheet.json`), {});
    const list = [...cases.values()].filter(c => pick[role](c) || (cur[c.k] && R.inputs.some(col => cur[c.k][col])))
      .sort((a, b) => nextOrLast(a).localeCompare(nextOrLast(b)) || (a.s || "").localeCompare(b.s || "") || a.n.localeCompare(b.n));
    const snap = {}, rows = [];
    for (const c of list) {
      const st = status[c.k] || {}, r = info(c);
      const vals = { [R.inputs[0]]: withLabel(st[R.code]), Note: (cur[c.k] || {}).Note || "" };
      if (role === "ALO1") vals["Next hearing date"] = st.nd && st.nd >= today ? dmy(st.nd) : "";
      snap[c.k] = vals;
      rows.push([c.k, c.n, c.s || "", dmy(nextOrLast(c)), c.sub || r[6] || "", [c.ct, c.dist].filter(Boolean).join(" · "),
        r[7] || "", c.site || r[8] || "", ...R.inputs.map(col => vals[col])]);
    }
    const values = [[...BASE_COLS, ...R.inputs], ...rows];
    const last = String.fromCharCode(64 + values[0].length);
    writeJson(path.join(OUT, `sheet_${role}.json`), { spreadsheetId: CFG.sheets[role], range: `Cases!A1:${last}${values.length}`, clear: `Cases!A2:${last}`, values });
    writeJson(path.join(OUT, `snapshot_${role}.json`), snap);   // moved to state/ by "confirm" once the sheet is written
    summary.sheetRows[role] = rows.length;
    const to = [].concat(emails[role] || []).filter(Boolean);
    const cc = [].concat(emails.cc || []).filter(x => x && !to.includes(x));
    if (to.length && clDay === nextDay) {
      const onList = [...cases.values()].filter(c => (c.cl || []).includes(nextDay) && taskFor[role](c));
      const em = { ...mail(role, R, to, onList, status, today, nextDay), cc };
      if (attach && (role === "ALO1" || role === "ALO2")) em.attachment = attach;   // sha256 added by "attach-ready"
      writeJson(path.join(OUT, `email_${role}.json`), em); summary.emails.push(role);
    }
  }

  // 4. write data.json (backup first) only if something changed
  const list = [...cases.values()].sort((a, b) => a.n.localeCompare(b.n));
  const changed = JSON.stringify(list) !== JSON.stringify(data.cases) || JSON.stringify(status) !== JSON.stringify(data.status || {});
  if (changed) {
    const stamp = now.slice(0, 16).replace(/[-:]/g, "").replace("T", "_");
    fs.writeFileSync(path.join(ROOT, "history", `${stamp}_auto.json`), original);
    data.meta = { ...data.meta, at: now, count: list.length, autoSync: now };
    writeJson(dataPath, { ...data, cases: list, status });
  }
  summary.dataChanged = changed; summary.casesInfoChanged = ciChanged;
  summary.next7 = list.filter(c => inWin(c, today, addDays(today, 7))).length;
  summary.tomorrow = list.filter(c => ds(c).includes(addDays(today, 1))).length;
  summary.commitMessage = "Auto sync " + today + ": " + [
    summary.excel && `endowmentsinfo ${summary.excel.cases} cases`,
    Object.entries(summary.applied).filter(([, n]) => n).map(([r, n]) => `${r} ${n}`).join(", "),
    Object.entries(summary.forms || {}).filter(([, n]) => +n).map(([r, n]) => `${r} form ${n}`).join(", "),
    summary.added.length && `${summary.added.length} cases added by ALO-1`].filter(Boolean).join("; ");
  writeJson(path.join(OUT, "summary.json"), summary, true);
  console.log(JSON.stringify(summary, null, 1));
}

function mail(role, R, to, list, status, today, next) {
  next = next || addDays(today, 1);
  const hi = addDays(today, 7);
  const FORM_ASK = { ALO1: ["C", "court result and next hearing date", "ALO-1 (Court)"], ALO2: ["G", "GP office status", "ALO-2 (GP office)"],
    DEO: ["D", "endowmentsinfo action", "High Court DEO (endowmentsinfo)"] };
  const form = (CFG.forms || {})[role];
  const [cc, ask, title] = form ? FORM_ASK[role] : [R.code, R.ask, R.title];
  const link = form || `https://docs.google.com/spreadsheets/d/${CFG.sheets[role]}/edit`;
  const on = (c, d) => (c.cl || []).includes(d);
  const date = c => (c.ds || []).find(x => x > next && x <= hi) || "";
  const num = s => { const m = String(s || "").match(/Court (\d+)(?: · Item (\d+)(?:\.(\d+))?)?/); return m ? [+m[1], +(m[2] || 0), +(m[3] || 0)] : [999, 0, 0]; };
  const byCourt = (a, b) => { const x = num(a.ct), y = num(b.ct); return x[0] - y[0] || x[1] - y[1] || x[2] - y[2] || a.n.localeCompare(b.n); };
  const first = list.filter(c => on(c, next)).sort(byCourt), later = [];
  const pending = first.filter(c => !(status[c.k] || {})[cc]);
  const head = `<tr style="background:#7a2e1d;color:#fff"><th>#</th><th>Date</th><th>Case No</th><th>Sec</th><th>Court · Item</th><th>Temple</th><th>${cc} code</th><th>Last remark</th></tr>`;
  const row = (c, i, d) => `<tr><td>${i + 1}</td><td>${dmy(d)}</td><td>${esc(c.n)}</td><td>${esc(c.s)}</td><td>${esc(c.ct)}</td><td>${esc(c.sub || "")}</td><td>${(status[c.k] || {})[cc] || ""}</td><td>${esc((status[c.k] || {}).note || "")}</td></tr>`;
  const tbl = (arr, d) => `<table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse;font-size:13px">${head}${arr.map((c, i) => row(c, i, d ? d : date(c))).join("")}</table>`;
  const isTom = next === addDays(today, 1), dd = dmy(next).slice(0, 5);
  const label = isTom ? `రేపు (${dd})` : `${dd} న`;
  return {
    to,
    subject: `${label} ${first.length} కేసులు – Court cases for ${dmy(next)}: ${first.length} (${pending.length} need your update)`,
    htmlBody: `<p>Dear ${title},</p>` +
      `<h3 style="color:#7a2e1d">${label}: ${first.length} కేసులు / Cases in the High Court cause list for ${dmy(next)}: ${first.length}</h3>` +
      (first.length ? `<p>Your update (${ask}) is pending for <b>${pending.length}</b> of them.</p>${tbl(first, next)}` : "<p>No cases listed for you on that day.</p>") +
      (later.length ? `<h3>Later this week (${later.length})</h3>${tbl(later)}` : "") +
      `<p>${form ? "After the hearing, submit each case in your Google Form (pick the case number, choose the option, Submit; then \"Submit another response\")" : "Please fill the yellow columns in your sheet"}: <a href="${link}">${link}</a></p>` +
      `<p>Team app: <a href="${CFG.app}">${CFG.app}</a>. Your entries reach the app at the next sync (8 AM, and at night after the High Court cause list).</p><p style="color:#888;font-size:12px">Only cases in the High Court cause list (TTD cases left out). Other dates in the calendar are indications to prepare counters / instructions in advance. Automatic message from the Endowments Court Case Calendar, sent when the cause list is published.</p>`,
    body: `${label} ${first.length} కేసులు / Cases on ${dmy(next)}: ${first.length} (pending your update: ${pending.length})\n` +
      first.map((c, i) => `${i + 1}. ${c.n}  Sec ${c.s || "-"}  ${c.ct || ""}`).join("\n") +
      (later.length ? `\n\nLater this week (${later.length}):\n` + later.map(c => `${dmy(date(c))}  ${c.n}  Sec ${c.s || "-"}  ${c.ct || ""}`).join("\n") : "") +
      `\n\n${form ? "Your form" : "Your sheet"}: ${link}\nTeam app: ${CFG.app}`,
  };
}

/* ---------- causelist: High Court daily cause list PDF -> data.json (same merge as the Dashboard) ---------- */
async function causelist(pdfFile, excelFile) {
  const today = isoToday(), now = new Date().toISOString();
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(pdfFile)), isEvalSupported: false, verbosity: 0 }).promise;
  const pages = await E.pdfToLines(pdf);
  const cl = E.parseCauseList(pages);
  const dataPath = path.join(ROOT, "data.json"), original = fs.readFileSync(dataPath, "utf8"), old = JSON.parse(original);
  const res = { today, causeListDate: cl.date, items: cl.items.length, lastAdded: (old.meta || {}).causeListDate || "" };
  if (!cl.items.length || !cl.date || cl.date <= today) { res.result = "not yet published"; console.log(JSON.stringify(res)); process.exit(2); }
  const days = new Set((old.cases || []).flatMap(c => c.ds || (c.d ? [c.d] : [])));
  const ei = E.parseEndowmentsInfo(readExcel(excelFile));
  const report = E.buildReport(cl, ei, { known: new Set((old.cases || []).map(c => c.n)) });
  // c.cl = days the case really appears in the High Court cause list (TTD left out by buildReport).
  // Other dates in c.ds (from remarks / "2w for CA") are only indications for preparation.
  const listedKeys = new Set(report.seg.listed.map(c => E.keyOf(c.caseNo)));
  saveListRows(pages, cl, report);
  const markCl = d => { let n = 0; for (const c of d.cases || []) if (listedKeys.has(c.k) && !(c.cl || []).includes(cl.date)) { c.cl = [...(c.cl || []), cl.date].sort(); n++; } return n; };
  if (cl.date <= res.lastAdded || ((old.meta || {}).causeListDate === cl.date)) {
    const n = markCl(old);
    if (n) writeJson(dataPath, old);
    res.result = "already added"; res.marked = n; console.log(JSON.stringify(res)); process.exit(3);
  }
  const merged = E.mergeData(old, report, ei, now);
  res.marked = markCl(merged.data);
  const stamp = now.slice(0, 16).replace(/[-:]/g, "").replace("T", "_");
  fs.mkdirSync(path.join(ROOT, "history"), { recursive: true });
  fs.writeFileSync(path.join(ROOT, "history", `${stamp}_causelist.json`), original);
  merged.data.meta = { ...old.meta, ...merged.data.meta, src: "Auto (aphc.gov.in cause list)", causeListDate: cl.date, files: { ...((old.meta || {}).files || {}), pdf: `aphc.gov.in cause list ${cl.date}` } };
  writeJson(dataPath, merged.data);
  Object.assign(res, { result: "added", listed: report.seg.listed.length, newCases: merged.added, updated: merged.updated,
    toFile: report.seg.toFile.length, notInSite: report.seg.notInSite.length, contempt: report.seg.contempt.length,
    ttd: report.seg.ttd.length, possible: report.seg.possible.length, hadDayBefore: days.has(cl.date) });
  writeJson(path.join(IN, "causelist.json"), res, true);
  console.log(JSON.stringify(res, null, 1));
}

/* ---------- the "ENDOWMENTS CAUSE LIST dd.mm.yyyy" Word file for ALO-1 / ALO-2 ---------- */
// bench of every item: the judges named under the "COURT NO. x" heading in force when the item appears
function saveListRows(pages, cl, report) {
  const bench = new Map();
  let court = "", judges = [], reading = false;
  for (const lines of pages) for (const ln of lines) {
    const t = ln.items.map(i => i.s).join(" ").replace(/\s+/g, " ").trim();
    let m;
    if ((m = t.match(/^COURT NO\.?\s*(\d+)$/i))) { court = m[1]; judges = []; reading = true; continue; }
    if (reading && /HONOURABLE|HON'BLE/i.test(t) && !/To be Heard/i.test(t)) { judges.push(t); continue; }
    if (/To be Heard/i.test(t)) reading = false;
    if ((m = t.match(/^(\d+(?:\.\d+)?)\s+([A-Z][A-Z().]*\/\d+\/\d{4})/)) && court && !bench.has(court + "|" + m[1]))
      bench.set(court + "|" + m[1], judges.slice());
  }
  const head = js => js.map((j, i) => (i ? "" : "THE ") + j.replace(/^THE\s+/i, "").replace(/HONOURABLE/i, "HON'BLE")).join(" & ");
  const stage = s => { s = String(s || "").toUpperCase();
    return /ADMISSION/.test(s) ? "ADMISSION" : /FINAL/.test(s) ? "FINAL HEARING" : /ORDERS/.test(s) ? "FOR ORDERS"
      : /INTERLOCUTORY/.test(s) ? "INTERLOCUTORY" : /SPECIAL|SPL/.test(s) ? "SPL IDENTIFIED" : /HEARING/.test(s) ? "FOR HEARING" : s.slice(0, 18); };
  const num = x => String(x).split(".").map(Number);
  const rows = report.seg.listed.map(c => {
    const sno = String(c.item).split(", ")[0];
    return { court: +c.court, sno, item: c.item, caseNo: c.caseNo.replace(" ", "/").replace(/\s+/g, ""), stage: stage(c.stage),
      district: String(c.district || "").toUpperCase(), sec: c.sec ? `${String(c.sec).toUpperCase()}(SEC)` : "",
      bench: head(bench.get(c.court + "|" + sno) || []) };
  }).sort((a, b) => a.court - b.court || num(a.sno)[0] - num(b.sno)[0] || (num(a.sno)[1] || 0) - (num(b.sno)[1] || 0));
  writeJson(path.join(IN, "causelist_rows.json"), { date: cl.date, rows }, true);
}

// Word (.docx) cause list in the layout of the Legal Cell list: title, header row, court headings, then
// ITEM | CASE NO | CASE STAGE | DISTRICT | SECTION | REMARKS (REMARKS left blank for the officers)
function causeListDocx(file, date, rows) {
  const x = t => String(t || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const W = [800, 2000, 1800, 1900, 1200, 2766];
  const run = (t, bold, size) => `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${bold ? "<w:b/>" : ""}<w:sz w:val="${size || 18}"/></w:rPr><w:t xml:space="preserve">${x(t)}</w:t></w:r>`;
  const para = (t, bold, size) => `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="20" w:after="20"/></w:pPr>${run(t, bold, size)}</w:p>`;
  const cell = (t, w, bold, extra) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${extra || ""}<w:vAlign w:val="center"/></w:tcPr>${para(t, bold)}</w:tc>`;
  const tr = (cells, head) => `<w:tr><w:trPr><w:cantSplit/>${head ? "<w:tblHeader/>" : ""}</w:trPr>${cells}</w:tr>`;
  const b = '<w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:right w:val="single" w:sz="4" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/>';
  const shade = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
  let body = tr(["ITEM", "CASE NO", "CASE STAGE", "DISTRICT", "SECTION", "REMARKS"].map((c, i) => cell(c, W[i], true, shade)).join(""), true);
  let court = null;
  for (const r of rows) {
    if (r.court !== court) { court = r.court;
      body += tr(cell(`COURT NO : ${r.court}${r.bench ? " " + r.bench : ""}`, W.reduce((p, q) => p + q, 0), true, '<w:gridSpan w:val="6"/>' + shade)); }
    body += tr([r.sno, r.caseNo, r.stage, r.district, r.sec, ""].map((v, i) => cell(v, W[i])).join(""));
  }
  const table = `<w:tbl><w:tblPr><w:tblW w:w="${W.reduce((p, q) => p + q, 0)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${b}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${W.map(w => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${body}</w:tbl>`;
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>`
    + para(`ENDOWMENTS CAUSE LIST ${dmy(date).replace(/\//g, ".")}`, true, 28)
    + (rows.length ? table + para(`Total cases: ${rows.length}`, false, 18) : para("No Endowments cases in the cause list.", false, 20))
    + `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const files = [
    ["[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
    ["_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
    ["word/document.xml", doc]];
  fs.writeFileSync(file, zipStore(files));
}

// minimal ZIP writer (deflate) – enough for a .docx, no extra npm package
function zipStore(files) {
  const zlib = require("zlib"), crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc32 = buf => { let c = 0xFFFFFFFF; for (const byte of buf) c = crcTable[(c ^ byte) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const local = [], central = []; let offset = 0;
  for (const [name, text] of files) {
    const data = Buffer.from(text, "utf8"), comp = zlib.deflateRawSync(data), nameBuf = Buffer.from(name), crc = crc32(data);
    const h = Buffer.alloc(30); h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(0x0800, 6); h.writeUInt16LE(8, 8);
    h.writeUInt16LE(0, 10); h.writeUInt16LE(0x21, 12); h.writeUInt32LE(crc, 14); h.writeUInt32LE(comp.length, 18); h.writeUInt32LE(data.length, 22);
    h.writeUInt16LE(nameBuf.length, 26); h.writeUInt16LE(0, 28);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(0x0800, 8); c.writeUInt16LE(8, 10);
    c.writeUInt16LE(0, 12); c.writeUInt16LE(0x21, 14); c.writeUInt32LE(crc, 16); c.writeUInt32LE(comp.length, 20); c.writeUInt32LE(data.length, 24);
    c.writeUInt16LE(nameBuf.length, 28); c.writeUInt32LE(offset, 42);
    local.push(h, nameBuf, comp); central.push(c, nameBuf); offset += 30 + nameBuf.length + comp.length;
  }
  const cd = Buffer.concat(central), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10); end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, cd, end]);
}

// after the sheet for ROLE was rewritten from out/sheet_ROLE.json, remember what it now shows
function confirm(role) {
  fs.mkdirSync(STATE, { recursive: true });
  fs.renameSync(path.join(OUT, `snapshot_${role}.json`), path.join(STATE, `${role}_snapshot.json`));
  console.log(`${role}: snapshot saved`);
}

const [cmd, a1, a2] = process.argv.slice(2);
if (cmd === "ingest" && a1 && a2) ingest(a1.toUpperCase(), a2);
else if (cmd === "forms" && a1 && a2) forms(a1.toUpperCase(), a2);
else if (cmd === "confirm" && a1) confirm(a1.toUpperCase());
else if (cmd === "excel-seen" && a1 && a2) { writeJson(path.join(STATE, "excel.json"), { id: a1, modifiedTime: a2 }, true); console.log("excel recorded"); }
else if (cmd === "excel-last") console.log(JSON.stringify(readJson(path.join(STATE, "excel.json"), {})));
else if (cmd === "causelist" && a1 && a2) causelist(a1, a2).catch(e => { console.error(e.stack || e); process.exit(1); });
else if (cmd === "attach-ready") {   // after build: add the Gmail file reference (sha256:<hex>:<absolute path>) to the e-mails
  for (const role of Object.keys(ROLES)) {
    const f = path.join(OUT, `email_${role}.json`), em = readJson(f, null);
    if (!em || !em.attachment) continue;
    const buf = fs.readFileSync(em.attachment.path), hex = require("crypto").createHash("sha256").update(buf).digest("hex");
    em.attachments = [{ filename: em.attachment.filename, mimeType: em.attachment.mimeType, content: `sha256:${hex}:${em.attachment.path}` }];
    em.attachmentBase64File = em.attachment.path; delete em.attachment;
    writeJson(f, em); console.log(`${role}: ${em.attachments[0].filename} (${buf.length} bytes) ${em.attachments[0].content}`);
  }
}
else if (cmd === "build") { const i = process.argv.indexOf("--excel"); build(i > 0 ? process.argv[i + 1] : null); }
else { console.error("usage: sync.js ingest ROLE FILE | forms ROLE FILE | build [--excel FILE] | causelist PDF EXCEL | confirm ROLE | excel-seen ID MODIFIED | excel-last"); process.exit(1); }
