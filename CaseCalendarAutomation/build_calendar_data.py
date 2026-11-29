#!/usr/bin/env python3
"""
Case Calendar automation.

  python3 build_calendar_data.py ingest ROLE FILE   save a Google Sheet read (get_values JSON) as the
                                                    officer inputs for ROLE (DEO, ALO1, ALO2)
  python3 build_calendar_data.py build              read the newest Court_Cases_Report*.xlsx in
                                                    ~/Downloads plus the saved inputs, and write ./out/

./out/ after build:
  cases_c0.json ...      calendar db documents, collection "cases"
  meta_import.json       calendar db document  "meta/import"
  status_batch_N.json    ArtifactData batch "writes" for collection "status" (only changed docs)
  sheet_ROLE.json        {"range": ..., "values": [...], "clear": ...} to write into each Google Sheet
  summary.json           counts for the run report

Where dates come from: the endowmentsinfo Excel only has the date the case was last listed.
The next hearing date comes from the ALO-1 sheet ("Next hearing date"); ALO-1 can also add a case
by typing its number (for example "WP 1234/2026") in a blank row, leaving Key empty.
"""
import csv, datetime as dt, glob, json, os, re, sys, time

import openpyxl

HOME = os.path.expanduser("~")
BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "out")
STATE = os.path.join(BASE, "state")

TYPE_ABBR = {"WRIT (PETITIONS)": "WP", "WRIT": "WP", "WRIT (APPEAL)": "WA", "WRIT (PIL)": "PIL",
             "CC": "CC", "CRP": "CRP", "CMA": "CMA"}
ROLE_INPUTS = {
    "DEO":  ["S code", "Note"],
    "ALO1": ["C code", "Next hearing date", "Note"],
    "ALO2": ["G code", "Note"],
}
BASE_COLS = ["Key", "Case No", "Section", "Hearing date", "Temple", "District", "Petitioner", "Counter filed"]
SHEET_TAB = "Cases"
ALO1_DAYS_BACK = 30      # ALO-1 sees cases listed in the last 30 days, to enter the next date
DAYS_BACK, DAYS_AHEAD = 7, 30   # DEO / ALO-2 see cases heard from 7 days ago to 30 days ahead


def key_of(n):
    return re.sub(r"[^A-Z0-9]+", "_", str(n).upper()).strip("_")[:150]


def norm_case_no(s):
    """'wp 1234 of 2026', 'W.P.No.1234/2026' -> 'WP 1234/2026'."""
    s = str(s or "").upper().strip()
    m = re.match(r"^\s*([A-Z.\s]+?)\s*(?:NO\.?)?\s*(\d+)\s*(?:/|OF)\s*(\d{4})\s*$", s)
    if not m:
        return s
    t = re.sub(r"[^A-Z]", "", m[1])
    return f"{t} {int(m[2])}/{m[3]}"


def num(v):
    s = "" if v is None else str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def to_iso(v):
    if v is None or v == "":
        return ""
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    s = str(v).strip()
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s)
    if m:
        d, mo, y = int(m[1]), int(m[2]), int(m[3])
        y += 2000 if y < 100 else 0
        try:
            return dt.date(y, mo, d).isoformat()
        except ValueError:
            return ""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    return f"{m[1]}-{m[2]}-{m[3]}" if m else ""


def code_of(v):
    m = re.match(r"^\s*([SCG]\d)\b", str(v or "").upper())
    return m[1] if m else ""


def newest_export():
    files = [f for f in glob.glob(os.path.join(HOME, "Downloads", "Court_Cases_Report*.xlsx"))
             if not os.path.basename(f).startswith(".~")]
    if not files:
        sys.exit("No Court_Cases_Report*.xlsx found in ~/Downloads")
    return max(files, key=os.path.getmtime)


def load_cases(path):
    ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = [str(h or "").strip() for h in next(rows)]
    ix = {h: i for i, h in enumerate(header)}
    missing = [c for c in ["Case Number", "Year", "Case Type", "Date of Listing", "Sections",
                           "Court Case Status"] if c not in ix]
    if missing:
        sys.exit(f"Excel layout changed, missing columns: {missing}")
    g = lambda r, c: (r[ix[c]] if c in ix and ix[c] < len(r) else None)
    out, ttd, disposed = {}, 0, 0
    for r in rows:
        if not any(x not in (None, "") for x in r):
            continue
        if re.search(r"\bT\.?\s?T\.?\s?D\b|tirumala\s*tirupati", " ".join(str(x) for x in r if x is not None), re.I):
            ttd += 1
            continue
        if str(g(r, "Court Case Status") or "").strip().lower() == "disposed":
            disposed += 1
            continue
        cno, yr = num(g(r, "Case Number")), num(g(r, "Year"))
        if not cno:
            continue
        abbr = TYPE_ABBR.get(str(g(r, "Case Type") or "").strip().upper(), "CASE")
        n = f"{abbr} {cno}/{yr}" if yr else f"{abbr} {cno}"
        c = {"k": key_of(n), "n": n}
        sec = str(g(r, "Sections") or "").strip().upper()
        if sec:
            c["s"] = sec
        for f, col, lim in [("p", "Petitioner Name", 120), ("r", "Answering Respondents", 120),
                            ("st", "Court Case Status", 60), ("ct", "Case Type", 60), ("tm", "Temple", 120),
                            ("di", "District", 40), ("cf", "Counter Filed or Not", 20)]:
            v = str(g(r, col) or "").strip()
            if v:
                c[f] = v[:lim]
        subj = " · ".join(x for x in [c.get("tm"), c.get("di")] if x)
        if subj:
            c["sub"] = subj[:200]
        c["d"] = c["xd"] = to_iso(g(r, "Date of Listing"))   # xd = date as in the Excel
        prev = out.get(c["k"])
        if not prev or (c["d"] and c["d"] > (prev.get("d") or "")):
            out[c["k"]] = c
    return out, {"ttd": ttd, "disposed_skipped": disposed}


# ---------------- inputs from the Google Sheets ----------------
def inputs_path(role):
    return os.path.join(STATE, f"{role}_inputs.csv")


def ingest(role, file):
    """file: the JSON a get_values call returned (object with "values", or the bare 2D array)."""
    with open(file, encoding="utf-8") as fh:
        raw = fh.read().strip()
    data = json.loads(raw) if raw else {}
    values = data.get("values", []) if isinstance(data, dict) else data
    os.makedirs(STATE, exist_ok=True)
    if not values:
        print(f"{role}: sheet empty, previous inputs kept")
        return
    header = [str(h).strip() for h in values[0]]
    if header[:2] != ["Key", "Case No"]:
        sys.exit(f"{role}: unexpected header {header[:3]}")
    cols = ["Key", "Case No"] + ROLE_INPUTS[role]
    kept = 0
    with open(inputs_path(role), "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        for row in values[1:]:
            rec = {h: (row[i] if i < len(row) else "") for i, h in enumerate(header)}
            key = str(rec.get("Key", "")).strip()
            cno = norm_case_no(rec.get("Case No", ""))
            if not key and cno:
                key = key_of(cno)
            if not key:
                continue
            w.writerow({"Key": key, "Case No": cno, **{c: str(rec.get(c, "")).strip() for c in ROLE_INPUTS[role]}})
            kept += 1
    print(f"{role}: {kept} rows saved")


def read_inputs(role):
    p = inputs_path(role)
    if not os.path.exists(p):
        return {}
    with open(p, newline="", encoding="utf-8") as fh:
        return {r["Key"]: r for r in csv.DictReader(fh) if r.get("Key")}


# ---------------- build ----------------
def build():
    path = newest_export()
    cases, counts = load_cases(path)
    inp = {role: read_inputs(role) for role in ROLE_INPUTS}
    today = dt.date.today()
    now = dt.datetime.now(dt.timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")

    # cases ALO-1 typed in by number that are not in the Excel
    for k, r in inp["ALO1"].items():
        if k not in cases and r.get("Case No"):
            cases[k] = {"k": k, "n": r["Case No"], "d": "", "xd": "", "st": "Added by ALO-1"}

    # status documents and the effective next date
    old_status = {}
    sp = os.path.join(STATE, "status_last.json")
    if os.path.exists(sp):
        old_status = json.load(open(sp))
    status = {}
    for k, c in cases.items():
        a1, a2, de = inp["ALO1"].get(k, {}), inp["ALO2"].get(k, {}), inp["DEO"].get(k, {})
        nd = to_iso(a1.get("Next hearing date"))
        if nd and nd > (c.get("d") or ""):
            c["d"] = nd
        doc = {"S": code_of(de.get("S code")), "C": code_of(a1.get("C code")), "G": code_of(a2.get("G code")),
               "nd": nd}
        notes = [f"{who}: {r.get('Note').strip()}" for who, r in [("DEO", de), ("ALO-1", a1), ("ALO-2", a2)]
                 if (r.get("Note") or "").strip()]
        doc["note"] = " | ".join(notes)[:500]
        if any(doc.values()):
            status[k] = doc
    changed = {k: v for k, v in status.items() if old_status.get(k) != v}
    cleared = [k for k in old_status if k not in status]

    os.makedirs(OUT, exist_ok=True)
    for f in glob.glob(os.path.join(OUT, "*")):
        os.remove(f)

    # calendar cases + meta
    b = format(int(time.time() * 1000), "x")
    chunks, cur, size = [], [], 0
    for c in sorted(cases.values(), key=lambda x: (x.get("d") or "9999", x["n"])):
        item = {k: v for k, v in c.items() if k != "xd"}
        s = len(json.dumps(item)) + 1
        if size + s > 180000 and cur:
            chunks.append(cur); cur, size = [], 0
        cur.append(item); size += s
    if cur:
        chunks.append(cur)
    for i, ch in enumerate(chunks):
        json.dump({"b": b, "i": i, "items": ch}, open(os.path.join(OUT, f"cases_c{i}.json"), "w"), ensure_ascii=False)
    mtime = dt.datetime.fromtimestamp(os.path.getmtime(path), dt.timezone.utc)
    # "at" is when the Excel was downloaded, so the calendar's freshness badge tells the truth
    meta = {"b": b, "at": mtime.isoformat(timespec="milliseconds").replace("+00:00", "Z"), "syncedAt": now, "file": os.path.basename(path)[:120], "fileTime": mtime.isoformat(),
            "count": len(cases), "ttd": counts["ttd"], "chunks": len(chunks), "source": "auto",
            "statusCount": len(status)}
    json.dump(meta, open(os.path.join(OUT, "meta_import.json"), "w"))

    # status writes (ArtifactData batch entries, 50 per file); version pins are added by the runner
    writes = [{"op": "set", "collection": "status", "doc_id": k, "data": {**v, "at": now, "by": "sheets"}}
              for k, v in changed.items()]
    writes += [{"op": "delete", "collection": "status", "doc_id": k} for k in cleared]
    for i in range(0, len(writes), 50):
        json.dump(writes[i:i + 50], open(os.path.join(OUT, f"status_batch_{i // 50}.json"), "w"), ensure_ascii=False)
    json.dump(status, open(os.path.join(OUT, "status_next.json"), "w"), ensure_ascii=False)

    # sheet contents
    sheet_rows = {}
    for role, inputs in ROLE_INPUTS.items():
        lo = (today - dt.timedelta(days=ALO1_DAYS_BACK if role == "ALO1" else DAYS_BACK)).isoformat()
        hi = (today + dt.timedelta(days=DAYS_AHEAD)).isoformat()
        prev = inp[role]
        rows = []
        for c in sorted(cases.values(), key=lambda x: (x.get("d") or "", x.get("s", ""), x["n"])):
            touched = any((prev.get(c["k"], {}).get(col) or "").strip() for col in inputs)
            if not (lo <= (c.get("d") or "") <= hi) and not touched:
                continue
            hd = c.get("d", "")
            hd = dt.date.fromisoformat(hd).strftime("%d/%m/%Y") if hd else ""
            base = [c["k"], c["n"], c.get("s", ""), hd, c.get("tm", ""), c.get("di", ""), c.get("p", ""), c.get("cf", "")]
            rows.append(base + [(prev.get(c["k"], {}).get(col) or "") for col in inputs])
        ncols = len(BASE_COLS) + len(inputs)
        last_col = chr(ord("A") + ncols - 1)
        values = [BASE_COLS + inputs] + rows
        json.dump({"range": f"{SHEET_TAB}!A1:{last_col}{len(values)}", "clear": f"{SHEET_TAB}!A2:{last_col}",
                   "values": values}, open(os.path.join(OUT, f"sheet_{role}.json"), "w"), ensure_ascii=False)
        sheet_rows[role] = len(rows)

    emails = write_emails(cases, inp, today)

    last = {}
    lp = os.path.join(STATE, "last_excel.json")
    if os.path.exists(lp):
        last = json.load(open(lp))
    excel_changed = last.get("file") != meta["file"] or last.get("fileTime") != meta["fileTime"] \
        or last.get("chunks") != len(chunks)
    json.dump({"file": meta["file"], "fileTime": meta["fileTime"], "chunks": len(chunks)},
              open(os.path.join(OUT, "last_excel_next.json"), "w"))
    summary = {"file": path, "excel_changed": excel_changed or bool(changed), "old_chunks": last.get("chunks", 0),
               "cases": len(cases), "chunks": len(chunks), **counts,
               "status_docs": len(status), "status_changed": len(changed), "status_cleared": len(cleared),
               "status_batches": (len(writes) + 49) // 50, "sheet_rows": sheet_rows, "emails": emails,
               "hearing_today": sum(1 for c in cases.values() if c.get("d") == today.isoformat()),
               "hearing_next_7_days": sum(1 for c in cases.values()
                                          if today.isoformat() <= (c.get("d") or "") <= (today + dt.timedelta(days=7)).isoformat())}
    json.dump(summary, open(os.path.join(OUT, "summary.json"), "w"), indent=1)
    print(json.dumps(summary, indent=1))


ROLE_TITLE = {"ALO1": "ALO-1 (Court)", "ALO2": "ALO-2 (GP office)", "DEO": "DEO (Section counters)"}
ROLE_ASK = {"ALO1": "C code and the Next hearing date", "ALO2": "G code", "DEO": "S code"}


def write_emails(cases, inp, today):
    """out/email_ROLE.json for each officer whose address is in config.json "emails"."""
    cfg = json.load(open(os.path.join(BASE, "config.json")))
    addrs, sheets = cfg.get("emails", {}), cfg["sheets"]
    hi = (today + dt.timedelta(days=7)).isoformat()
    upcoming = sorted([c for c in cases.values() if today.isoformat() <= (c.get("d") or "") <= hi],
                      key=lambda c: (c["d"], c.get("s", ""), c["n"]))
    esc = lambda s: str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    made = []
    for role, to in addrs.items():
        to = [a.strip() for a in (to if isinstance(to, list) else [to]) if a and a.strip()]
        if not to or role not in ROLE_INPUTS:
            continue
        code_col = ROLE_INPUTS[role][0]
        pending = [c for c in upcoming if not (inp[role].get(c["k"], {}).get(code_col) or "").strip()]
        link = f"https://docs.google.com/spreadsheets/d/{sheets[role]}/edit"
        rows = "".join(
            f"<tr><td>{dt.date.fromisoformat(c['d']).strftime('%d/%m/%Y')}</td><td>{esc(c['n'])}</td>"
            f"<td>{esc(c.get('s'))}</td><td>{esc(c.get('tm'))}</td>"
            f"<td>{'' if c in pending else '&#10003;'}</td></tr>" for c in upcoming)
        table = (f"<table border='1' cellpadding='4' cellspacing='0' style='border-collapse:collapse;font-size:13px'>"
                 f"<tr style='background:#7a2e1d;color:#fff'><th>Date</th><th>Case No</th><th>Sec</th><th>Temple</th>"
                 f"<th>Updated</th></tr>{rows}</table>") if upcoming else "<p>No hearings in the next 7 days.</p>"
        if role == "ALO1":
            lo30 = (today - dt.timedelta(days=ALO1_DAYS_BACK)).isoformat()
            nodate = [c for c in cases.values() if lo30 <= (c.get("d") or "") < today.isoformat()
                      and not (inp["ALO1"].get(c["k"], {}).get("Next hearing date") or "").strip()]
            if nodate:
                table += (f"<p>Heard in the last {ALO1_DAYS_BACK} days with <b>no next hearing date</b> yet "
                          f"({len(nodate)}): " + ", ".join(esc(c["n"]) for c in sorted(nodate, key=lambda c: c["d"])) + "</p>")
        tomorrow = (today + dt.timedelta(days=1)).isoformat()
        n_tom = sum(1 for c in upcoming if c["d"] == tomorrow)
        html = (f"<p>Dear {ROLE_TITLE[role]},</p>"
                f"<p>Cases listed in the next 7 days: <b>{len(upcoming)}</b> (tomorrow: <b>{n_tom}</b>). "
                f"Your update ({ROLE_ASK[role]}) is still pending for <b>{len(pending)}</b> of them.</p>"
                f"{table}<p>Please fill the yellow columns in your sheet: <a href='{link}'>{link}</a></p>"
                f"<p>The Court Case Calendar picks up your entries at 6 PM every day.</p>"
                f"<p style='color:#888;font-size:12px'>Automatic message from the Endowments Court Case Calendar.</p>")
        text = (f"Cases in the next 7 days: {len(upcoming)} (tomorrow {n_tom}). Pending your update: {len(pending)}.\n"
                + "\n".join(f"{dt.date.fromisoformat(c['d']).strftime('%d/%m/%Y')}  {c['n']}  Sec {c.get('s','')}"
                            for c in upcoming) + f"\n\nYour sheet: {link}")
        subj = f"Court cases {today.strftime('%d/%m/%Y')}: {len(upcoming)} in next 7 days, {len(pending)} need your update"
        json.dump({"to": to, "subject": subj, "htmlBody": html, "body": text},
                  open(os.path.join(OUT, f"email_{role}.json"), "w"), ensure_ascii=False)
        made.append(role)
    return made


def commit():
    """After the status batches were written to the calendar, remember what was sent."""
    os.replace(os.path.join(OUT, "status_next.json"), os.path.join(STATE, "status_last.json"))
    os.replace(os.path.join(OUT, "last_excel_next.json"), os.path.join(STATE, "last_excel.json"))
    print("status state saved")


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "build"
    if cmd == "ingest" and len(sys.argv) == 4:
        ingest(sys.argv[2].upper(), sys.argv[3])
    elif cmd == "build":
        build()
    elif cmd == "commit":
        os.makedirs(STATE, exist_ok=True)
        commit()
    else:
        sys.exit(__doc__)
