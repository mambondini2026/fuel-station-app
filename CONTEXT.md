# Jerera Fuel Station System — Full Technical Reference & Debugging Guide

> **GitHub Pages note:** `index.html` is the deployed app. It contains no Google Apps Script URL
> or secret key; each user enters both in the **Data** tab, where they are stored only in that
> browser's `localStorage` under `fuelsync1`. Keep the real secret out of this public repository.

This document describes how the three parts of the Jerera fuel-station system work together,
the exact data formats, the sync algorithm, and every known failure mode and its fix.
Give this entire document to an AI (or a developer) and they should be able to understand,
debug, and modify the system without needing the original conversation.

---

## 1. Overview

The system records daily fuel-station sales and syncs them across three places:

```
Phone app (single HTML file, runs in the phone's browser)
      │  HTTPS fetch (JSON)
      ▼
Google Apps Script (Web App, attached to a Google Sheet)
      │  reads/writes
      ▼
Google Sheet — tab named "Days" (the cloud database)
      │  HTTPS fetch (JSON)
      ▲
Excel workbook (master.xlsm) — VBA macro "Module3"
```

- The **phone app** and **Excel** never talk to each other directly. They both talk to the **cloud** (Apps Script + Google Sheet).
- The **Google Sheet "Days" tab is the source of truth / shared mirror**.
- Everything is date-keyed. A "day" is one row in the sheet, one `days[key]` entry on the phone, and one Excel worksheet.

---

## 2. The three components

### 2.1 Phone app
- A single self-contained HTML file: `fuel-station-app.html` (also a copy in the workspace at `C:\Users\ideapad GAMING\Desktop\deepseek web app\fuel-station-app.html`).
- Opened in the phone's browser (Chrome) from local storage. Runs entirely client-side (plain HTML/CSS/JS).
- Data stored in the browser's `localStorage` under two keys:
  - `fuelapp1` → the main state object `S` (see §3).
  - `fuelsync1` → the sync settings object `SY` (`{url, key, last, lastAt}`).
- Tabs: **Day**, **Reports**, **Implant**, **Data**.

### 2.2 Google Apps Script (`Code.gs`)
- Attached to the Google Sheet via **Extensions → Apps Script**.
- Exposes a Web App (deployed URL). The phone and Excel call it with `fetch`.
- Constants: `SECRET`, `SHEET='Days'`, `COLS` (the column order of the "Days" tab).
- Functions: `doGet(e)` (handles `ping` and `list`), `doPost(e)` (writes days), helpers `sheet_()`, `rows_()`, `toObj_()`, `out_()`.
- Uses `LockService` to prevent concurrent writes.
- **Important:** after editing the script you MUST redeploy: **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy** (same URL). Editing without redeploying does nothing.

### 2.3 Excel workbook (`master.xlsm`)
- Macro-enabled workbook. VBA lives in **Module3**.
- Daily sheets are named `NNN-MM-YY` (day number + month/year), plus an optional lane letter, e.g. `008-12-26`, `008B-12-26`, `008C-12-26`.
- Other sheets: `BLEND IMPLANT`, `DIESEL IMPLANT`, `petrol tank`, `diesel tank`, `_SYNC` (hidden sync bookkeeping).
- Macros to run: **AddSyncButtons**, **SendDayToCloud**, **SendAllDaysToCloud**, **GetDaysFromCloud**, **DeleteDay**, **ToggleDayLock** (also triggered by buttons on each day sheet).

---

## 3. Data model

### 3.1 Day key
- Lane A (first report of the day): key = `"YYYY-MM-DD"` (e.g. `"2026-12-08"`).
- Lane B / C (second / third driveway on the same day): key = `"YYYY-MM-DDB"` / `"YYYY-MM-DDC"` (e.g. `"2026-12-08B"`).
- Sorting keys as strings makes days order correctly (carry-forward works automatically).

### 3.2 Day record fields (flat JSON, the "Days" tab columns, in order `COLS`)
`date, ref, sbA, sbB, sdA, sdB, bA, bB, dA, dB, pb, pd, rb, rd, dipB, dipD, tb, td, odB, odD, openB, openD, cc100, cc50, cc20, cc10, cc5, cc2, cc1, dd1n..dd9n, dd1a..dd9a, updatedAt, source, deleted, locked`

Meaning of the main fields:
- `ref` — driveway reference number (also shown in Excel cell N1).
- `bA`/`bB`/`dA`/`dB` — pump end readings (Blend A/B, Diesel A/B).
- `sbA`/`sbB`/`sdA`/`sdB` — pump start readings (leave empty to carry forward from previous day/lane).
- `pb`/`pd` — Blend/Diesel price per litre.
- `rb`/`rd` — Blend/Diesel receipts (litres).
- `dipB`/`dipD` — Blend dip (mm) / Diesel dip (cm).
- `tb`/`td` — Blend/Diesel pump test (litres).
- `odB`/`odD` — opening dip (first day of month).
- `openB`/`openD` — opening stock (litres).
- `cc100`…`cc1` — cash count (number of notes).
- `dd1n`…`dd9n` / `dd1a`…`dd9a` — up to 9 drawdowns (name + amount).
- `updatedAt` — epoch **milliseconds**. This is the conflict-resolution clock. See §7.
- `source` — `"phone"` or `"excel"`.
- `deleted` — `1` means the day was deleted (a "tombstone" husk). Soft delete: the row stays, but data is blanked.
- `locked` — `1` means the day is locked.

### 3.3 Phone-only meta fields (NOT stored in the cloud)
On the phone, each `S.days[key]` also carries:
- `_u` — local edit time (epoch ms). Updated on every keystroke/import.
- `_sent` — the `_u` value at the last successful push. A day is "unsynced" when `_sent !== _u`.
- `_unl` — pending "unlock" flag (set when the user unlocks; cleared after the unlock is pushed).
- `lock` — local lock flag.
- `dd` — drawdowns as an array `[{n:name, a:amount}]` (flattened to `dd1n`…`dd9a` when syncing).

### 3.4 Tombstones (deletions)
- On the phone, deleting a day removes `S.days[key]` and records `S.tomb[key] = Date.now()`.
- The tombstone is pushed as `{date:key, deleted:1, unlock:1, updatedAt:S.tomb[key], source:'phone'}`.
- `unlock:1` is included so a locked day can still be deleted.
- After the cloud confirms, the tombstone is removed from `S.tomb`.

---

## 4. Phone app internals (key functions)

- `calc(days, key)` — computes all derived values (sales, banking, variance, over/under, start readings by carry-forward, etc.).
- `rep(station, r, d)` — builds the WhatsApp-format report text.
- `reportToDay(p, days, key)` — converts a parsed WhatsApp report into a day object.
- `parseReports(text)` / `parseOne(lines, m)` — parse one or more pasted WhatsApp reports (each starts with "Sales for: dd/mm/yy").
- `toFlat(k, d)` — builds the flat cloud record. **Uses `updatedAt: Date.now()`** so every push carries a fresh timestamp.
- `fromFlat(sv)` — builds a local day from a cloud record. Sets `d._u = d._sent = Number(sv.updatedAt)` and `d.lock` if `sv.locked==='1'`.
- `cleanEmpty(S)` — deletes empty days; if an empty day was previously sent, it is tombstoned (`deleted:1`).
- `laneOf(k)` — returns `'A'`, `'B'`, `'C'`… from the key.
- `baseDate(k)` — returns `"YYYY-MM-DD"` (drops the lane letter).
- `renderDay`, `renderRpt`, `renderRptFeed`, `renderImp`, `renderDat`, `renderSync` — the UI renderers.
- `runSync(auto)` — the sync entry point (auto = silent, manual = shows a message). Calls `syncCore`.

### 4.1 The Day screen
- Date navigation (‹ ›), day-of-week line, "last synced" indicator.
- **Lane bar** (A/B/C) shown when a day has more than one lane.
- A **hero card** with Banking + Over/under.
- Sections: Driveway ref · Start readings · Opening stock (first day of month) · Pump readings · Prices & stock · Drawdowns · Cash count.
- Buttons: **WhatsApp report**, **Lock/Unlock day**, **↻ Force sync**, **Delete day**.

### 4.2 Reports tab
- Chat-style feed (one card per day), filter buttons: **Over/under**, **Not locked**, **Not synced**.
- "Not synced" shows days where `d._sent === undefined` (never successfully pushed). A day stuck here means its push has never been confirmed by the cloud.

### 4.3 "Force sync" (per day)
- Resets `_u = Date.now()` and deletes `_sent`, then runs a full sync and shows the result.
- Used to re-push a day that looks stuck.

---

## 5. Google Apps Script internals

### 5.1 `doGet` (list / ping)
- `?action=ping&key=…` → `{ok:true, now:Date.now()}`.
- `?action=list&since=0&key=…` → `{ok:true, days:[…], now:…}`.
- `list` returns every row where `Number(updatedAt||0) > since`. **A row with a blank/0 `updatedAt` is silently dropped.** That is why a manually-added row with no `updatedAt` never appears.

### 5.2 `doPost` (write days) — the authoritative logic
For each incoming day `d`:
1. Drop if `d.date` does not match `/^\d{4}-\d{2}-\d{2}[A-Za-z]?$/` (lane letter optional).
2. `t = Number(d.updatedAt || Date.now())`.
3. `old` = the existing row for `d.date` (if any), with `old.t`, `old.locked`, `old.deleted`.
4. `hasData = d.ref!==undefined || d.bA!==undefined || d.bB!==undefined || d.dA!==undefined || d.dB!==undefined`.
5. **Lock guard:** if `old.locked` and `d.unlock !== '1'` and NOT `hasData` → refused (not written).
6. **Conflict guard:** if `old.t > t` and NOT `hasData` → conflict (not written).
   - **Crucially, any record that HAS data always wins** (this is the "resurrection" fix). It bypasses both the lock and conflict guards, so a re-uploaded day always overwrites a stale/empty "deleted" husk.
7. Build `line = COLS.map(c => (d[c] === undefined || d[c] === null ? '' : d[c]))` — **any column not present in `d` is written as blank.** This is why a deletion record (which has only `date/deleted/updatedAt/source`) blanks all the data fields, and why a re-upload (which carries `ref`, `bA`, …) refills them.
8. Write the row (update existing row, or append a new one).
9. Return `{ok:true, saved:[…], conflicts:[…], locked:[…]}`.

---

## 6. Excel workbook internals (VBA Module3)

### 6.1 Sheet naming & carry-forward
- Day sheet name = `NNN` + `-MM-YY` (+ lane letter). `NNN` = day of month (`Day(dt)`), NOT the driveway ref. Driveway ref lives in cell `N1`.
- `IsDaySheet(ws)` — true if the sheet name matches `###-##-##` or `###[A-Z]-##-##`.
- `SheetNameFor(dayNum, dt, lane)` — builds the sheet name from the day number + date + lane.
- `LaneOfSheet(ws)` — returns the lane letter from a sheet name.
- `PrevSheet(dayNum, dt, lane)` — finds the previous sheet for carry-forward (A's start carries to B, last lane of day N carries to day N+1).
- `LatestDaySheet(dayNum, …)` — finds the latest existing day sheet.
- Start readings (`C4/C6/C9/C11`) and opening dip (`J3/L3`) carry forward via self-adjusting `INDIRECT(CELL("filename", A1)…)` formulas that parse each sheet's own name.
- **Monthly cumulative `J15`/`J16` are direct references** (e.g. `='008-12-26'!M15`), NOT `INDIRECT` — this was changed because the `INDIRECT` version broke (`#VALUE!`) on lane sheets.

### 6.2 Main macros/functions
- `GetDaysFromCloud()` — fetches `?action=list&since=0`, then `ApplyOne` for each day (sorted by `ref`; deleted days have no `ref` so they sort last).
- `ApplyOne(d, notes)` — for each cloud day:
  - parses `date` → `baseD` + `lane`, computes `dt`/`dayNum`/`nm`.
  - if `deleted=1` → **delete the matching sheet** (if it exists) and exit.
  - if no `ref` → skip with note.
  - if no pump readings → skip.
  - if the sheet exists and is up-to-date → skip; if changed → ask before overwriting; otherwise update.
  - if the sheet doesn't exist → copy a template sheet, rename it, and `FillDay`.
- `FillDay(ws, d, ref, dt, prev, hard)` — writes the values into the sheet; `hard=True` (no previous day) writes literal start readings, otherwise carries forward.
- `SendSheets(onlyActive)` / `SendDayToCloud` / `SendAllDaysToCloud` — build `DayJson` for each day sheet and POST to the cloud.
- `DeleteDay()` — the "Delete day" button: sends `{date, deleted:1, unlock:1, …}` to the cloud, then deletes the sheet.
- `ToggleDayLock` / `LockDay` / `UnlockDay` — lock/unlock a day sheet.
- `AddButtonsTo(ws)` — adds the buttons to a sheet; `AddSyncButtons` adds them to all sheets.

---

## 7. The sync algorithm (phone `syncCore`) — the heart of it

```
syncCore(S, url, key, fetchFn):
  1. cleanEmpty(S)                 # remove empty days (tombstone if they were sent)
  2. PULL:  GET ?action=list&since=0
     for each cloud record (date k, updatedAt t, local l, tombstone tb):
       a. if tb and tb >= t:  skip            # local deletion is newer → stay deleted
       b. if l and l._sent !== l._u:  skip    # local has unsynced changes → keep & will push
       c. if l and l._u >= t:  skip           # local is newer → keep
       d. if l.lock and cloud locked: skip    # locked both → don't overwrite
       e. if tb: delete tombstone             # cloud newer than tombstone → clear it
       f. if cloud deleted == 1: delete local # cloud says deleted → delete local
       g. else: if cloud has data → overwrite local with cloud (set _u = _sent = updatedAt)
  3. PUSH:  build "up" = unsynced days (_sent !== _u)  +  tombstones (days with no local)
     POST {key, days: up}
     on response: for each saved day → set _sent = _u; remove its tombstone
```

Key invariants:
- **A local day with unsynced changes is never lost** — it always survives the pull and is pushed.
- **A record with data always wins on the cloud** (Apps Script `hasData` rule).
- **`updatedAt` is the single clock**; `toFlat` stamps it with `Date.now()` on every push.

---

## 8. Known failure modes & their fixes (history)

1. **New day sheets named `49452-12-26` instead of `005-12-26`** → `SheetNameFor` was using the driveway `ref` instead of the day number. Fix: use `Day(dt)`.

2. **Carry-forward formulas missing on a new sheet** → the broken name made `hard=True`, forcing literal start readings. Fix: `hard = (prev Is Nothing)`.

3. **`008B` not uploading to cloud** → Apps Script date regex `^\d{4}-\d{2}-\d{2}$` dropped `2026-12-08B`. Fix: add `[A-Za-z]?` **and redeploy** (redeploying was the actual missing step).

4. **"bad key" / sync silently failing** → `SECRET` in Apps Script must equal the phone's secret key and Excel's `CLOUD_KEY`. Currently `'[redacted: enter in the app's Data tab]'`. They must be identical in all three.

5. **`J15`/`J16` `#VALUE!` on lane sheets** → the `INDIRECT(CELL("filename")…)` cumulative formula is fragile for lane names. Fix: `RepairCumulative` rebuilt `J15`/`J16` as direct references (`='008-12-26'!M15`). Future sheets get direct references via the `FillDay`/`LatestDaySheet` edits.

6. **Deleted day not removed from Excel** → Excel `ApplyOne` had `If deleted=1 Then Exit Function` (ignored it). Fix: `deleted=1` now deletes the matching sheet.

7. **Deleting a locked day refused by cloud** → the deletion marker didn't carry `unlock`. Fix: tombstone includes `unlock:1` (both phone and Excel `DeleteDay`).

8. **Re-uploaded day stuck with `deleted=1` / "not synced" forever** → the cloud treated the re-upload as a conflict because its timestamp was older than the husk's. Fixes:
   - `toFlat` stamps `Date.now()` (fresh timestamp).
   - pull keeps unsynced local data (never deletes it before push).
   - Apps Script `hasData` rule: any record with data always wins over a stale/empty/deleted husk.
   - This is the "resurrection" fix; it makes bulk delete + bulk re-upload reliable.

9. **Manually editing the Google Sheet does nothing** → a plain cell edit doesn't change `updatedAt`, so phone/Excel keep their own copy. To make a manual edit propagate you must also bump that row's `updatedAt` to a bigger number; otherwise edit via the app/Excel.

10. **A day shows in Reports → "Not synced" forever** → its `_sent` is `undefined`, meaning the cloud has never confirmed a push. Use **Force sync**; if it persists, the cloud is still refusing it (check the Apps Script guards in §5.2).

---

## 9. Critical constants & gotchas

- **Secret key** = `'[redacted: enter in the app's Data tab]'` (must match in Apps Script `SECRET`, phone `SY.key`, Excel `CLOUD_KEY`).
- **Sheet name** = `'Days'`; the cloud database.
- **Deploy** the Apps Script after every edit, or nothing changes (Deploy → Manage deployments → Edit → New version → Deploy, same URL).
- **`.xlsm` extension** — do not rename to `.xlsx` (strips the VBA). Also avoid `[` / `]` in the workbook name (the `INDIRECT(CELL("filename")…)` formulas use `FIND("]")`).
- **Do not rename daily sheets** — the name encodes day number + lane, which sync and carry-forward depend on. `petrol tank`, `diesel tank`, and `_SYNC` names are hard-coded in VBA too.
- **A blank/0 `updatedAt` row is invisible to `list`** (filtered out).
- **Deleting a day is a soft delete**: the cloud row stays but is blanked and `deleted=1`. Re-uploading (with data) resurrects it.

---

## 10. Debugging checklist (start here)

1. Does the day exist on the phone with data? (Day screen, correct lane.)
2. What does **Sync now / Force sync** say? ("Sent N", "Sync failed", "Not configured", "Offline".)
3. In the Google Sheet "Days" tab: does the row exist? Is `updatedAt` a big number? Is `deleted` = 1? Is `locked` = 1? Are `ref`/`bA` filled?
4. Are the three secret keys identical?
5. Was the Apps Script redeployed after the last edit?
6. For Excel: does the sheet exist? What does the "Get days from cloud" message say (New/Updated counts + notes)?
7. For lane days: is the key `"YYYY-MM-DD" + letter` (letter = B for the 2nd driveway, C for the 3rd)?

---

## 11. File locations

- Phone app: `C:\Users\ideapad GAMING\CrossDevice\Pixel 7 Pro\storage\fuel-station-app.html`
- Workspace copy (editable): `C:\Users\ideapad GAMING\Desktop\deepseek web app\fuel-station-app.html`
- Excel workbook: `C:\Users\ideapad GAMING\Desktop\jerera\backup\master.xlsm`
- VBA (Module3) source extracts: `Module3_lanes.bas`, `vba_source.txt` in the workspace.
