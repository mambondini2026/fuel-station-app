---
name: fuel-sync-guardrails
description: Enforce Jerera Fuel Station sync architecture, Excel Source Protection, Google Sheets schema stability, and secret scrubbing across index.html, Code.gs, and Module3.bas. Use whenever modifying sync logic, form fields, VBA macros, or Google Apps Script endpoints.
---

# Jerera Fuel Station Sync & Security Guardrails

Follow these non-negotiable rules on every edit in this repository:

1. **Architecture Lock (No Backend Migration):**
   - Keep `index.html` as a self-contained single-file vanilla HTML/CSS/JS offline-first PWA.
   - Sync exclusively with Google Sheets (`Days` tab) via the Google Apps Script Web App (`/exec`) and `master.xlsm` (`Module3.bas`). Never migrate to Supabase, Firebase, or external frameworks.

2. **Secret Scrubbing (Public Repo Security):**
   - Never hardcode any Google Apps Script `/exec` Web App URL, `SECRET` key, `CLOUD_URL`, `CLOUD_KEY`, or `SHEET_PASSWORD` in `index.html`, `Code.gs`, `Module3.bas`, or `AGENTS.md`.
   - Always verify `Module3.bas` has `CLOUD_URL = ""`, `CLOUD_KEY = ""`, and `SHEET_PASSWORD = ""` before staging or committing.

3. **Excel Source Protection & Sync Integrity:**
   - Preserve `syncCore` (`fuelsync1` in `localStorage`), tombstone deletion handling, and Excel Source Protection (`source === 'excel'` rows cannot be overwritten by phone edits unless unlocked).
   - Never reorder or rename existing columns in the fixed `COLS` schema of `Code.gs` or `index.html`.
   - Keep Day-1 physical dip carry-forward rules intact (`Day 1` of a month uses previous shift's physical dip litres `J8`/`L8`; `Day 2+` uses closing book stock `J7`/`L7`).
