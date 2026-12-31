"""
Prepare Tapuach_Payments_Tracker.xlsx for delivery into Michal's Google Sheet
(spreadsheetId 1_2HBIlRutX2BM09afFyJW8m-57RhmyGO7_1Q779EozA), and check the result.

REWRITTEN Dec 31, 2026, per Michal. Until then the daily run delivered by reading
small JSON chunk files and sending their contents through update_values, i.e. the
run re-typed every cell -- about 850 KB of values a day. That went wrong in three
ways: on Dec 18 a run, after its conversation was compacted, wrote invented rows;
the same day a re-run cleared every tab and stopped after two and a half; and on
Dec 28 and Dec 31 single cells arrived with their text changed (a spelling
"corrected", a letter doubled). The delivery below never passes cell values
through the run at all:

  python3 push_prep.py
      Run AFTER build.py and recalc.py (the workbook must already hold computed
      values). Writes into /home/claude/tapuach_report/sheets_push/:
        values.xlsx      every tab, values only, exactly what must land in the Sheet
        manifest.json    {tab: {"rows", "cols", "chunks", "clear_range"}}, in tab order
        <Tab>__A<n>.json the same values in chunks (used by --verify, and by the
                         old chunk-by-chunk delivery if the new one is unavailable)
      and prints values.xlsx's SHA-256 and absolute path.

      The run then (see STEP 7 of the daily task): uploads values.xlsx to Drive as a
      temporary Google Sheet, copies each of its tabs into Michal's Sheet (they
      arrive named "Copy of <tab>"), and applies ONE batch update that, per tab,
      clears the old values, pastes the copy's values in, and deletes the copy.
      One batch update is all-or-nothing, so the Sheet is never left half written.

  python3 push_prep.py --cleanup <live.json>
      <live.json> = the Sheet's tab list (spreadsheets.get with
      sheets.properties). Prints the batch-update requests that delete leftover
      "Copy of ..." tabs from an interrupted earlier run, or [] when there are none.

  python3 push_prep.py --requests <live.json>
      <live.json> = the Sheet's tab list AFTER the copies were made. Writes
      sheets_push/requests.json (and prints it): for each tab, grow the grid if the
      new data needs more rows/columns, clear the tab's values, paste the copy's
      values, delete the copy. A tab that does not exist yet in the Sheet is created
      by renaming its copy. Exits with an error, writing nothing, if a copy is missing.

  python3 push_prep.py --verify <grid.json>
      <grid.json> = the Sheet read back (spreadsheets.get with includeGridData and
      fields sheets.properties.title, sheets.data.rowData.values.effectiveValue).
      Compares every cell with the chunk files and prints "VERIFY OK" or the
      differences per tab ("VERIFY FAILED"); also reports leftover "Copy of" tabs.

Text values stay text in the Sheet (a date reads 2026-08-13, a time 08:24 PM);
numbers stay numbers and take the Sheet's own number formats.

History kept from the earlier version: recalc.py (/mnt/skills/public/xlsx/scripts/
recalc.py) writes the computed values back into Tapuach_Payments_Tracker.xlsx
itself, in place -- there is no separate recalculated copy anywhere (fixed Nov 19,
2026). Chunks are capped by byte size, not row count, because one very long Notes
cell can make a fixed-row chunk too large to read back in one piece.
"""
import datetime
import hashlib
import json
import os
import re
import sys

SRC = "/home/claude/tapuach_report/Tapuach_Payments_Tracker.xlsx"
OUT_DIR = "/home/claude/tapuach_report/sheets_push"
VALUES_XLSX = os.path.join(OUT_DIR, "values.xlsx")
MANIFEST = os.path.join(OUT_DIR, "manifest.json")
MAX_CHUNK_BYTES = 30000  # stay well under the ~43KB point where a single huge line gets cut when read back
COPY_PREFIX = "Copy of "


def convert(v):
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.time):
        return v.strftime("%H:%M:%S")
    return v


def prepare():
    import openpyxl
    os.makedirs(OUT_DIR, exist_ok=True)
    for f in os.listdir(OUT_DIR):
        os.remove(os.path.join(OUT_DIR, f))

    wb = openpyxl.load_workbook(SRC, data_only=True)
    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)
    manifest = {}
    for ws in wb.worksheets:
        rows = [[convert(c.value) for c in row] for row in ws.iter_rows()]
        while rows and all(v is None for v in rows[-1]):
            rows.pop()
        max_col = 0
        for r in rows:
            for i in range(len(r) - 1, -1, -1):
                if r[i] is not None:
                    max_col = max(max_col, i + 1)
                    break
        rows = [r[:max_col] for r in rows]

        safe_name = re.sub(r"[^A-Za-z0-9 ]", "_", ws.title)
        chunks = []
        cur, cur_bytes, start_row = [], 2, 0  # 2 for "[]"
        for idx, r in enumerate(rows):
            r_bytes = len(json.dumps(r))
            if cur and cur_bytes + r_bytes > MAX_CHUNK_BYTES:
                fname = f"{safe_name}__A{start_row + 1}.json"
                with open(os.path.join(OUT_DIR, fname), "w") as f:
                    json.dump(cur, f)
                chunks.append(fname)
                cur, cur_bytes, start_row = [], 2, idx
            cur.append(r)
            cur_bytes += r_bytes + 1
        if cur:
            fname = f"{safe_name}__A{start_row + 1}.json"
            with open(os.path.join(OUT_DIR, fname), "w") as f:
                json.dump(cur, f)
            chunks.append(fname)
        manifest[ws.title] = {"clear_range": ws.title, "chunks": chunks, "rows": len(rows), "cols": max_col}

        # the same values, as a plain workbook tab: text stays text (never a formula), numbers stay numbers
        out_ws = out_wb.create_sheet(ws.title)
        for i, r in enumerate(rows, 1):
            for j, val in enumerate(r, 1):
                if val is None:
                    continue
                cell = out_ws.cell(row=i, column=j)
                cell.value = val
                if isinstance(val, str):
                    cell.data_type = "s"

    with open(MANIFEST, "w") as f:
        json.dump(manifest, f, indent=2)
    out_wb.save(VALUES_XLSX)

    # read values.xlsx back and make sure it says exactly what the chunks say
    chk = openpyxl.load_workbook(VALUES_XLSX)
    bad = 0
    for title, info in manifest.items():
        rows = _expected_rows(title, info)
        cws = chk[title]
        for i, r in enumerate(rows, 1):
            for j, val in enumerate(r, 1):
                if not _same(cws.cell(row=i, column=j).value, val):
                    bad += 1
    if bad:
        print(f"ERROR: values.xlsx differs from the chunk files in {bad} cell(s) -- do not upload it")
        sys.exit(1)

    with open(VALUES_XLSX, "rb") as f:
        sha = hashlib.sha256(f.read()).hexdigest()
    print(json.dumps({k: {"rows": v["rows"], "cols": v["cols"], "chunk_count": len(v["chunks"])}
                      for k, v in manifest.items()}, indent=2))
    print("tabs:", len(manifest), "| cells with a value:",
          sum(1 for t, i in manifest.items() for r in _expected_rows(t, i) for v in r if v is not None))
    print("values file:", VALUES_XLSX)
    print("values file sha256:", sha)
    print("upload reference: sha256:" + sha + ":" + VALUES_XLSX)


def _expected_rows(title, info):
    rows = []
    for c in info["chunks"]:
        with open(os.path.join(OUT_DIR, c)) as f:
            rows.extend(json.load(f))
    return rows


def _same(a, b):
    if a in (None, "") and b in (None, ""):
        return True
    if isinstance(a, bool) or isinstance(b, bool):
        return a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-6
    return a == b


def _load_manifest():
    if not os.path.exists(MANIFEST):
        print("ERROR: run push_prep.py with no arguments first (sheets_push/manifest.json is missing)")
        sys.exit(1)
    with open(MANIFEST) as f:
        return json.load(f)


def _load_json(path):
    with open(path, encoding="utf-8") as f:
        text = f.read()
    data = json.loads(text)
    # a tool result may arrive wrapped: [{"type": "text", "text": "<json>"}] or {"content": {...}}
    if isinstance(data, list) and data and isinstance(data[0], dict) and "text" in data[0]:
        data = json.loads(data[0]["text"])
    if isinstance(data, dict) and "content" in data and isinstance(data["content"], dict):
        data = data["content"]
    return data


def _tabs(data):
    """[{title, sheetId, rows, cols}] from a spreadsheets.get result, or from a plain list of such dicts."""
    out = []
    sheets = data.get("sheets", []) if isinstance(data, dict) else data
    for s in sheets:
        p = s.get("properties", s)
        g = p.get("gridProperties", {})
        out.append({"title": p.get("title"), "sheetId": p.get("sheetId"),
                    "rows": g.get("rowCount", p.get("rows")), "cols": g.get("columnCount", p.get("cols"))})
    return out


def cleanup(live_path):
    manifest = _load_manifest()
    reqs = [{"deleteSheet": {"sheetId": t["sheetId"]}} for t in _tabs(_load_json(live_path))
            if (t["title"] or "").startswith(COPY_PREFIX) and t["title"] not in manifest]
    print(json.dumps(reqs))
    print(f"leftover copies to delete: {len(reqs)}", file=sys.stderr)


def requests(live_path):
    manifest = _load_manifest()
    tabs = _tabs(_load_json(live_path))
    by_title = {}
    for t in tabs:
        if t["title"] in by_title:
            print(f"ERROR: two tabs are both called {t['title']!r} -- stop and report it")
            sys.exit(1)
        by_title[t["title"]] = t
    missing = [title for title in manifest if COPY_PREFIX + title not in by_title]
    if missing:
        print("ERROR: no \"Copy of\" tab found for: " + ", ".join(missing) + " -- copy those tabs first; nothing written")
        sys.exit(1)
    extra = [t["title"] for t in tabs if (t["title"] or "").startswith(COPY_PREFIX)
             and t["title"][len(COPY_PREFIX):] not in manifest]
    if extra:
        print("ERROR: unexpected \"Copy of\" tab(s): " + ", ".join(extra) + " -- delete them (see --cleanup) and copy again")
        sys.exit(1)
    reqs, created = [], []
    for index, (title, info) in enumerate(manifest.items()):
        copy = by_title[COPY_PREFIX + title]
        rows, cols = max(info["rows"], 1), max(info["cols"], 1)
        if title not in by_title:  # a tab the Sheet does not have yet: the copy becomes the tab
            reqs.append({"updateSheetProperties": {"properties": {"sheetId": copy["sheetId"], "title": title, "index": index},
                                                    "fields": "title,index"}})
            created.append(title)
            continue
        dest = by_title[title]
        if dest["rows"] is not None and dest["rows"] < rows:
            reqs.append({"appendDimension": {"sheetId": dest["sheetId"], "dimension": "ROWS", "length": rows - dest["rows"]}})
        if dest["cols"] is not None and dest["cols"] < cols:
            reqs.append({"appendDimension": {"sheetId": dest["sheetId"], "dimension": "COLUMNS", "length": cols - dest["cols"]}})
        reqs.append({"updateCells": {"range": {"sheetId": dest["sheetId"]}, "fields": "userEnteredValue"}})  # clear values
        rng = {"startRowIndex": 0, "endRowIndex": rows, "startColumnIndex": 0, "endColumnIndex": cols}
        reqs.append({"copyPaste": {"source": dict(rng, sheetId=copy["sheetId"]),
                                   "destination": dict(rng, sheetId=dest["sheetId"]), "pasteType": "PASTE_VALUES"}})
    for title in manifest:
        if title in by_title:
            reqs.append({"deleteSheet": {"sheetId": by_title[COPY_PREFIX + title]["sheetId"]}})
    with open(os.path.join(OUT_DIR, "requests.json"), "w") as f:
        json.dump(reqs, f)
    print(json.dumps(reqs))
    print(f"requests: {len(reqs)} | tabs: {len(manifest)} | new tabs created by rename: {created or 'none'}", file=sys.stderr)


def verify(grid_path):
    manifest = _load_manifest()
    data = _load_json(grid_path)

    def val(c):
        ev = c.get("effectiveValue")
        if not ev:
            return None
        for k in ("stringValue", "numberValue", "boolValue"):
            if k in ev:
                return ev[k]
        return str(ev)

    seen, total_bad, leftovers = set(), 0, []
    for s in data.get("sheets", []):
        title = s["properties"]["title"]
        if title not in manifest:
            if title.startswith(COPY_PREFIX):
                leftovers.append(title)
            continue
        seen.add(title)
        live = [[val(c) for c in (r.get("values") or [])] for r in ((s.get("data") or [{}])[0].get("rowData") or [])]
        exp = _expected_rows(title, manifest[title])
        bad, first, cells = 0, None, 0
        for i in range(max(len(live), len(exp))):
            lr = live[i] if i < len(live) else []
            er = exp[i] if i < len(exp) else []
            for j in range(max(len(lr), len(er))):
                a = lr[j] if j < len(lr) else None
                b = er[j] if j < len(er) else None
                if b is not None:
                    cells += 1
                if not _same(a, b):
                    bad += 1
                    if first is None:
                        first = f"row {i + 1} col {j + 1}: sheet has {a!r}, expected {b!r}"
        total_bad += bad
        print(f"{title}: {cells} cells expected, {bad} different" + (f" -- first: {first}" if first else ""))
    absent = [t for t in manifest if t not in seen]
    if absent:
        print("tabs missing from the Sheet (or from the file read back):", ", ".join(absent))
    if leftovers:
        print("leftover copies still in the Sheet:", ", ".join(leftovers))
    ok = not total_bad and not absent and not leftovers
    print("VERIFY OK" if ok else f"VERIFY FAILED ({total_bad} cell(s) different)")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        prepare()
    elif args[0] == "--cleanup" and len(args) == 2:
        cleanup(args[1])
    elif args[0] == "--requests" and len(args) == 2:
        requests(args[1])
    elif args[0] == "--verify" and len(args) == 2:
        verify(args[1])
    else:
        print("usage: push_prep.py | push_prep.py --cleanup LIVE.json | --requests LIVE.json | --verify GRID.json")
        sys.exit(2)
