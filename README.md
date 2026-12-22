# BarStock — 7'S Sport Bar Beverage Variance Manager

A zero-install HTML/CSS/JavaScript web app upgraded specifically for **NH Collection Dubai The Palm — 7'S Sport Bar** reports:

- **Direct Stock On Hand upload** (`Stock On Hand By Product Report`): auto-reads `Product No.`, `Product Description`, `Stock Size`, `B.O.P. Lvl.`, `Stock Lvl.`, and `Unit Cost` (AED), computes `Transfer In = Stock Lvl − B.O.P.`, fixes size typos (`BLT 1LTR`, `BT750ML`, `BTL 751ML`, `BTL 70ML` → `700ml`, `Whispering Angel` `750ml`), and hides inactive `0.00`-stock rows by default.
- **Direct POS Sales upload** (`Reports`): auto-detects the **Row 61** header, skips all subtotal rows (`Total`, `BEV - Alcohol`, `Draught Beer`, etc.) and Food rows so nothing is double-counted, trims tabs/spaces, **keeps all `(Z)` package drinks + `HH` Happy Hour items + Cigarettes** (ticked by default without overriding any saved preference), updates the Period Label from the new POS file, and lets you toggle Non-Alc / `Mix` condiments. Invalid numbers (like `"12,5"`) are rejected and listed rather than misread.
- **Optional Stock Transfer Report cross-check** (`Stock Transfer Report`): upload as a 3rd optional file (even while recipes are frozen) to double-check `Transfer In` against `Stock Lvl − B.O.P.`. Auto-sums **only `Transfer Approved` rows** using `Transfer Quantity` (ignores `Request`/`Request Approved` pending rows, `0.00` `Receipt Quantity`, and transfers between two other outlets when source/destination columns are present — displaying the ignored count), cleans multiline descriptions, flags mismatches with `⚠ Trf: X (±Y)` and a **Trans Mismatch** filter pill, shows per-transfer breakdown inside the item modal, appends a **`Transfer Check`** Excel sheet on export, and lets you switch to **Use Transfer Report qty directly** (which also applies the report's Transfer Out without double-counting manual entries).
- **Exact Standard Pour Math (zero Excel rounding bugs)**:
  - Spirits: `30 ml` single / `60 ml` double (uses exact `ml / bottle size`, never rounded `0.043` or `0.033`)
  - Wines & Sparkling: `150 ml` glass / `750 ml` bottle (exact `5 glasses/bottle`)
  - Draft Beer: `568 ml` UK pint / `284 ml` half pint (exact `ml / keg size`, never rounded `0.029` / `0.019`)
  - Bottled Beer, Cans, Water & Cigarettes: `1 unit = 1 unit`
- **7SB Starter Mappings & Cocktail Recipes**: Auto-links your POS items to exact Product Codes (including `Sports Dont Lie` → 1 Corona 355ml bottle, `Negroni`, `Long Island It`, `Bullfrog`, `Sex On The Beach`, `(Z)` drinks, `HH` items, and more). Starter cocktails are tagged **`Starter — Verify ml`** so you confirm your exact house specs once — after that, they stay saved forever in your browser.
- **Exact `7SB` Variance Report & Live-Formula Excel Export**:
  - Uses your exact sheet formula convention: `Total = Opening + Transfer In − Transfer Out`, `Consumption = Total − Closing`, `Variation = Sales − Consumption` (negative = loss, positive = overage), `Variation Value = Variation Qty × Ave. Price (AED)`.
  - Flags **incomplete recipes** (when a recipe ingredient is missing from current stock) in the **Mapping** tab, **Variance** tab warning banner, and an **`Incomplete Recipes`** Excel sheet — never silently dropping missing ingredients.
  - Inline **Closing Lvl. Qty** (split **`Full` + `Open ml`** for bottles, **`Full` + `Open kg`** with auto **`−6 kg`** 20L / **`−9 kg`** 30L / **`−13 kg`** 50L tare for beer kegs, and single whole count for bottled beer/cans/cigarettes), **Transfer Out**, **Justification**, and **Action Plan** fields. Values populated by **Fill Blank w/ Expected** keep full precision (not rounded to 2 decimals) and are tagged **`Estimated`** on screen and in exports until replaced with a real count; if expected closing is negative, it is left blank and flagged **`Sales exceed stock`**.
  - Uploading a **Closing Count** file applies exact matches automatically, asks you to confirm any match made by name similarity, and lists unmatched or rejected rows.
  - Uploading a new month's reports without clicking **New Month** detects period changes (or unknown periods) and asks whether to clear or keep existing closing counts, transfer outs, and notes.
  - Exports an **`.xlsx` workbook** matching your `7SB-July 2026` layout with live Excel formulas (`=G+H-I`, `=J-K`, `=M/sizeMl`, `=N-L`, `=O*F`, `=SUM(...)`), storing at least 4 decimal places (up to 6) in numeric cells while displaying them formatted as `0.00`, plus `Consumption Breakdown`, `Recipes`, `Incomplete Recipes`, `Unmapped Sales`, and `Transfer Check` tabs.

## Install as a Universal Offline App (PWA)

BarStock now includes [manifest.json](manifest.json), [sw.js](sw.js), and app icons (`icons/`), so it installs and works **100% offline** (including `.xlsx` upload & export after your first load) across **Windows, Mac, iPhone 17 Pro, and Android**:

- **iPhone 17 Pro (Safari):** Open your HTTPS link (e.g. Netlify Drop / Cloudflare Pages / GitHub Pages) once on Wi-Fi → tap **Share (`↑`) → Add to Home Screen**.
- **Android (Chrome):** Open the link → tap **⋮ → Install app**.
- **Windows / Mac (Chrome or Edge):** Click the **Install** icon in the address bar (or keep double-clicking `index.html` locally).
- **Important:** When moving to a new device, click **Backup Recipes (.xlsx)** first and import it once on the new device (`barstock_7sb_v2` stays local per device).

## Freeze / Lock Protection & iPhone 17 Pro Support

- **Freeze / Lock Mode:** Existing saved recipes from `barstock_7sb_v2` are locked automatically as **read-only (`🔒 Locked`)**, and after your first new mapping/import BarStock prompts once to lock them — protecting mapped recipes, bottle/keg sizes, unit costs, pour standards, Demo overwrite, and Reset All against accidental changes. You can still upload monthly reports, enter Closing Counts, add notes, and export Excel every month.
- **Safe Recipe Import (`.xlsx` / `.csv`):** Import controls on Tabs 1 & 3 use accessible file inputs, validate headers/numbers (rejecting malformed files and bad values like `"12,5"`), skip duplicate ingredient rows to prevent double-pouring, ask before replacing any existing valid mapping (otherwise keep existing and add only new recipes), flag non-blocking sanity warnings (huge qty on bottles/cans, `≤ 5 ml` on kegs, pours larger than 1 bottle, and `Sgl`/`Dbl` brand mismatches), and cross-check imported recipes against loaded POS sales for unmapped, incomplete, or ambiguous names.
- **What's Saved Across Tabs & Reloads:** Recipes, size/cost overrides, settings, monthly history, **and** uploaded Stock/POS/Transfer report data (including Tab 1 drafts before creating a month) persist in IndexedDB (`barstock_7sb_history_v1`) on this browser/device. Other open tabs show a **Load Latest** banner when data changes. Use **Backup / Restore (.json)** in the header to move data across devices.
- **Backup:** Click **Backup Recipes (.xlsx)** in the green lock banner anytime to save a full Excel backup containing `Recipes`, `StockMeta` (sizes, types, costs), and `Settings` (old recipe-only `.xlsx`/`.csv` files still import cleanly).
- **Unlock:** Only if you need to edit later, tap **`🔒 Locked`** (with confirmation).
- **iPhone 17 Pro:** Optimized with `16px` mobile inputs (no Safari auto-zoom), numeric decimal keypads, safe-area support for the Dynamic Island/Home Indicator, swipeable tabs, mobile card layouts for Stock & Variance tables, and bottom-sheet modals. Open in Safari → **Share → Add to Home Screen** to use it like a native app.

## Monthly History, Carry-Over & Trends

- **Month Tabs (`YYYY-MM`):** Every month stores its own self-contained snapshot of stock, sales, transfers, uploaded raw report data (so uploads survive page reloads), closing counts, transfer outs, notes, sizes, costs, recipes used, settings, and variance report inside **IndexedDB** (`barstock_7sb_history_v1`). Editing one month or updating current recipes never alters another month's saved results.
- **Migration:** Existing `localStorage["barstock_7sb_v2"]` data is migrated automatically into IndexedDB on first load **without deleting or modifying** the original `barstock_7sb_v2` entry.
- **New Month Modal:** Click **+ New Month** (or **New Month**) to choose a `YYYY-MM` period and opening mode:
  - **Continue from previous month:** previous closing becomes this month's opening. **Transfer In** always stays `Stock Lvl − B.O.P.` from the new report (or Transfer Report in override mode) — never calculated from the carried opening. `Total = Opening + Transfer In − Transfer Out`.
  - **Start fresh:** opening uses `B.O.P.` directly from the new Stock On Hand report.
  - Existing months are never overwritten without confirmation.
- **Previous Closing vs New B.O.P. Comparison:** Matches items by product code first, then normalized name; displays quantity and AED differences plus **missing**, **new**, and **duplicate-code** items for review.
- **Blank / Estimated Closing Review:** In **Continue** mode, blank or `Estimated` closing counts from the previous month are never carried over silently — a review dialog lets you pick per item (`Use new B.O.P.`, `Use Estimated`, `Custom qty`, or `0`).
- **Close Month & Reopen:** **Close Month** locks that month as read-only. **Reopen Month** asks for confirmation; editing an earlier month warns that later months' openings may be out of date and never updates them automatically.
- **Trends Tab (`5. Trends`):** Shows shortage in AED by month (bar chart + table) and highlights items short in **2 or more months**.
- **Single JSON Backup / Restore:** Click **Backup / Restore** in the header to export or restore all months, recipes, stock size/cost overrides, and settings as a single `.json` file.

## How to Run

1. Open `index.html` in Chrome, Safari, Edge, or Firefox.
2. Upload your actual **Stock On Hand** and **POS Sales** Excel files on Tab 1. Click **Open Monthly Report →** (when frozen) or **Import & Map Manually →** (when unlocked).
3. Next month, click **+ New Month** — choose `YYYY-MM` and **Continue** or **Start fresh**, keeping all prior months isolated and all frozen recipes protected.
