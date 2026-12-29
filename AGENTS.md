# Jerera Fuel Station App — Project Context & Architecture

## 1. Repository & Deployment
- **Live App URL:** `https://mambondini2026.github.io/fuel-station-app/`
- **GitHub Repo:** `https://github.com/mambondini2026/fuel-station-app.git` (`main` branch, root folder)
- **Main App File:** `index.html` (offline-first single-file vanilla HTML5/CSS3/JS PWA used on Pixel 7 Pro)
- **Service Worker File:** `sw.js` in the repository root (dedicated cache-first Service Worker registered by `index.html` via `navigator.serviceWorker.register('./sw.js')`; pre-caches `./` and `./index.html`, deletes older `jerera-fuel-*` caches, bypasses cross-origin/API and non-GET requests, and serves the app shell cache-first with background revalidation)
- **Local Backup File:** `fuel-station-app.html` in `C:\Users\ideapad GAMING\Desktop\deepseek web app`
- **Workflow Rule:** Discuss and plan features before editing code. Whenever `index.html` is updated, keep it as a self-contained single-file PWA (all UI/JS/CSS inline) with `sw.js` alongside it in the repository root, and push changes to `origin main`.
- **Versioning Rule:** `APP_VERSION` near the top of the `<script>` block in `index.html` (currently `'v3.4'`) drives the visible Data-tab `App Version` label; the Service Worker cache name in `sw.js` (`'jerera-fuel-v3.4'`) must match `'jerera-fuel-' + APP_VERSION`. Bump both `APP_VERSION` and the `sw.js` cache name on every future edit before pushing to `origin main` so mobile offline shells invalidate reliably.

## 2. Backend, Sync Stack & Security Rules
- **Cloud Backend:** Google Sheets (`Days` tab) + Google Apps Script Web App (`Code.gs` `/exec`). **Do NOT migrate to Supabase.**
- **Apps Script Backend File:** `Code.gs` in the repository root is the Apps Script source (paste into the Google Sheet's Extensions > Apps Script editor and redeploy after edits). `SECRET` stays blank in the repo for security; the real key lives only in the deployed script and the user's local app/Excel settings.
- **Desktop Integration:** Macro-enabled Excel workbook (`master.xlsm` / `Module3` VBA) pulls and pushes daily sheets (`NNN-MM-YY`) via JSON `fetch`.
- **VBA Reference File:** `Module3.bas` in the repository root is the clean VBA sync reference/source for `master.xlsm` (cloud push/pull, `NewSheet`, `ImportWhatsApp`, and `StartNewMonth` via the 8th day-sheet button `btnNewMonth`); its `CLOUD_URL`, `CLOUD_KEY`, and `SHEET_PASSWORD` constants are intentionally left blank `""` (fill them only in the local workbook's VBA editor, never commit them).
- **Security Rule:** NEVER hardcode the Google Apps Script Web App URL or secret key inside `index.html` or any committed file (the GitHub repository is public). The user enters `{ url, key }` manually in the app's Data/Settings UI, stored locally in `localStorage` under `fuelsync1` (`{ url, key, last, lastAt }`).
- **Excel Source Protection:** Rows where `source === 'excel'` originate from `master.xlsm` and must never be overwritten by automatic background phone syncs unless the user explicitly triggers a manual force-sync.

## 3. Google Sheets (`Days` Tab) & `Code.gs` Schema
Exact `COLS` array order expected by `Code.gs` (Version 3):
1. **Identity & Ref:** `date` (`YYYY-MM-DD` or `YYYY-MM-DD[A-Za-z]` for multi-driveway lanes like `2026-12-08B`), `ref` (Driveway Ref number)
2. **Opening Pump Meters:** `sbA`, `sbB` (Blend/Petrol A & B), `sdA`, `sdB` (Diesel A & B)
3. **Closing Pump Meters:** `bA`, `bB` (Blend A & B), `dA`, `dB` (Diesel A & B)
4. **Unit Prices ($/L):** `pb` (Blend/Petrol), `pd` (Diesel)
5. **Fuel Deliveries / Receipts (Litres):** `rb` (Blend), `rd` (Diesel)
6. **Physical Tank Dips:** `dipB` (Blend dip in **mm**, 12,500L tank, 0–1944mm), `dipD` (Diesel dip in **cm**, 25,000L tank, 0–230cm)
7. **Pump Tests (Litres):** `tb` (Blend test), `td` (Diesel test)
8. **Opening Stock / Dips (Litres):** `odB`, `odD`, `openB`, `openD`
9. **Cash Denominations (Counts):** `cc100`, `cc50`, `cc20`, `cc10`, `cc5`, `cc2`, `cc1`
10. **Drawdowns / Expenses / Credit Customers (Slots 1–9):** `dd1n`, `dd1a` through `dd9n`, `dd9a` (Name + USD Amount)
11. **Sync Metadata:** `updatedAt` (epoch ms), `source` (`'excel'` or `'app'`), `deleted` (`1` or empty), `locked` (`1` or empty)

## 4. App Tabs & Core Features (`index.html`)
- **Tabs:** `📝 Day`, `📋 Reports`, `📊 Implant`, `👥 Accounts`, `⚙ Data`
- **Accounts Tab:** Scans all non-deleted saved days across drawdown slots `dd1n`–`dd9a`, parses fuel litres/product (`ltr`/`litre` before Diesel/Blend/Petrol) and classifies expense keywords vs. customer accounts. Provides live search, category pills (`All`/`Customers`/`Expenses`), period filter (`This Month`/`All Time`/month picker), recurring-name quick-pick chips, filtered Totals/Fuel Litres/Entries summary, newest-first cards that jump to the shift, and a one-tap `Copy Statement` WhatsApp summary with toast.
- **Multi-Lane Shift Entry:** Supports lanes `A`, `B`, `C`, `D` (`YYYY-MM-DD`, `YYYY-MM-DDB`, etc.) with one-tap lane creation carrying forward closing pump readings as next shift's opening readings.
- **Mistake Protection:** Flags closing readings red and warns if `Closing < Start` (negative litres) or if Over/Under cash variance exceeds `$25`.
- **WhatsApp Report Import & Export:** Parses and generates the station's standardized `*Sales for: DD/MM/YY*` report (Driveway Ref, Product prices, Receipts, Sales, Drawdowns, Banking USD, Pump readings, Product dips in Ltrs & cm/mm, Tank variances).
- **Implant Loss / Stock Control:** Tracks `Opening Dip + Receipts - Sales = Book Stock` vs. `Product Dip` to compute daily and cumulative litre/percentage variances for Blend and Diesel.
- **Month-Start Day-1 Physical Dip Rule:** On Day 1 of any month on the primary lane (`YYYY-MM-01`, lane A), empty opening stock fields carry forward the previous shift's physical closing dip in litres (`dipB`/`dipD` via the tank strapping tables, falling back to `odB`/`odD` if stored) instead of the previous closing book stock, and monthly cumulative figures reset to `0`. Day 2 onwards and same-day lane B/C/D splits carry forward closing book stock normally. An explicit saved `openB`/`openD` or `odB`/`odD` (including Excel-imported values) still overrides the carry-forward.
- **Collapsible Live WhatsApp Report Card (`📝 Day` top card):** Replaces the old Banking hero card. Header shows title/chevron, compact `Banking: $… · Balanced / Over +$… / Under -$…` status (green when balanced, amber/red on variance), and a one-tap `Copy Report` button (copies exact `rep(...)` text via clipboard with textarea fallback and `Copied!` toast). Tapping the header toggles the WhatsApp-styled live report bubble (`#E7FFDB` / `#111B21`, `pre-wrap`, tabular numerals) and remembers open/collapsed state in `localStorage` (`waReportOpen1`, default expanded). The report updates live on every input change.
- **Collapsible Start Readings Card (`📝 Day`):** Collapsed by default with remembered state in `localStorage` (`startReadingsOpen1`). Header shows `Start Readings`, chevron, and a live pill (`Auto carry-forward` when `sbA`/`sbB`/`sdA`/`sdB` are empty, `Manual override` when any explicit start reading is set). Inputs keep carried-forward placeholders and live `input` updates without losing focus.
- **Collapsible Drawdowns Card (`📝 Day`):** Expanded by default with remembered state in `localStorage` (`drawdownsOpen1`). Header shows `Drawdowns`, chevron, and a live summary pill (`<N> items · $<Total>` in clean no-comma format, e.g. `2 items · $105.50`). Contains quick-pick chips, all 9 drawdown slots `dd1n`–`dd9a`, and add/clear controls, with live updates while typing and no focus loss.
- **Saved-Dates-Only Date Navigation (`📝 Day`):** `<` and `>` step strictly between saved base dates (`YYYY-MM-DD` with actual shift data and `<= today` local date), never creating blank day objects and never entering future dates. Buttons are disabled at the earliest/latest saved date; target date selects the active lane if present, otherwise primary lane. The date picker has `max` set to today and rejects future selections, and a `+ Today` button appears when today has no saved shift yet for deliberately starting a new shift.
- **Cash Count UI Removed (`v3.3`):** The mobile `📝 Day` form no longer renders Cash Count / Cash Drawer denomination inputs or steppers (`$100`–`$1`), focusing on Driveway Ref, Start Readings, Pump Readings, Prices & Receipts, Tank Dips, and Drawdowns. `cc100`–`cc1` remain intact in `S.days`, `toFlat()`, `fromFlat()`, and the fixed `COLS` schema for `master.xlsm` compatibility. Day WhatsApp Report subtitle and Reports cards show `Banking: $<banking>` cleanly and suppress `Check cash` / over-under warnings when the phone cash count is empty.
- **UI & Appearance Refresh (`v3.4`):** Unpinned `#waCard` out of the sticky `<header>` (replaced by a compact 1-line live `Banking` + `Copy` strip), added dark-mode `.wa-bubble` (`#005C4B`/`#E9EDEF`) with `*bold*` live preview, `color-scheme` + light/dark `theme-color`, inline SVG icons replacing OS emojis, active bottom-nav pill/indicator bar, `44px` tap targets, `scroll-margin-top`, compact `Driveway ref` row, book-stock tick mark & sticky `Date` column on `Implant`, collapsible Cloud Sync settings on `Data`, exact 2-decimal banking + auto-hidden zero `Over / under` pill on `Reports`, bottom-sheet confirmation/notice modals (`#cfm`) replacing native `confirm()`/`alert()`, semantic `<button>` toggles & dialog ARIA, `enterkeyhint` flow, and dead CSS cleanup.
- **Offline PWA:** Dedicated `sw.js` cache-first Service Worker with background revalidation and offline shell cache (`jerera-fuel-v3.4`), inline SVG fuel-pump icon, single-day lock, and bulk `🔒 Lock all unlocked days`.

## Related Reference Documents
- `CONTEXT.md` and `SYSTEM_REFERENCE.md` contain the deeper technical/debugging reference for sync internals, Apps Script behavior, and Excel VBA macros.

## Project Skills
- `.opencode/skills/fuel-sync-guardrails` — active project skill: sync architecture, secret scrubbing, Google Sheets schema, and Excel Source Protection guardrails.
- `.opencode/skills/pwa-cache-bump` — active project skill: `APP_VERSION` / Service Worker cache bump checklist for every `index.html` edit.
