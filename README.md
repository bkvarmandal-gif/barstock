# BarStock — 7'S Sport Bar Beverage Variance Manager

A zero-install HTML/CSS/JavaScript web app upgraded specifically for **NH Collection Dubai The Palm — 7'S Sport Bar** reports:

- **Direct Stock On Hand upload** (`Stock On Hand By Product Report`): auto-reads `Product No.`, `Product Description`, `Stock Size`, `B.O.P. Lvl.`, `Stock Lvl.`, and `Unit Cost` (AED), computes `Transfer In = Stock Lvl − B.O.P.`, fixes size typos (`BLT 1LTR`, `BT750ML`, `BTL 751ML`, `BTL 70ML` → `700ml`, `Whispering Angel` `750ml`), and hides inactive `0.00`-stock rows by default.
- **Direct POS Sales upload** (`Reports`): auto-detects the **Row 61** header, skips all subtotal rows (`Total`, `BEV - Alcohol`, `Draught Beer`, etc.) and Food rows so nothing is double-counted, trims tabs/spaces, **keeps all `(Z)` package drinks + `HH` Happy Hour items + Cigarettes**, and lets you toggle Non-Alc / `Mix` condiments.
- **Optional Stock Transfer Report cross-check** (`Stock Transfer Report`): upload as a 3rd optional file (even while recipes are frozen) to double-check `Transfer In` against `Stock Lvl − B.O.P.`. Auto-sums **only `Transfer Approved` rows** using `Transfer Quantity` (ignores `Request`/`Request Approved` pending rows and `0.00` `Receipt Quantity`), cleans multiline descriptions, flags mismatches with `⚠ Trf: X (±Y)` and a **Trans Mismatch** filter pill, shows per-transfer breakdown inside the item modal, appends a **`Transfer Check`** Excel sheet on export, and lets you switch to **Use Transfer Report qty directly** if needed.
- **Exact Standard Pour Math (zero Excel rounding bugs)**:
  - Spirits: `30 ml` single / `60 ml` double (uses exact `ml / bottle size`, never rounded `0.043` or `0.033`)
  - Wines & Sparkling: `150 ml` glass / `750 ml` bottle (exact `5 glasses/bottle`)
  - Draft Beer: `568 ml` UK pint / `284 ml` half pint (exact `ml / keg size`, never rounded `0.029` / `0.019`)
  - Bottled Beer, Cans, Water & Cigarettes: `1 unit = 1 unit`
- **7SB Starter Mappings & Cocktail Recipes**: Auto-links your POS items to exact Product Codes (including `Sports Dont Lie` → 1 Corona 355ml bottle, `Negroni`, `Long Island It`, `Bullfrog`, `Sex On The Beach`, `(Z)` drinks, `HH` items, and more). Starter cocktails are tagged **`Starter — Verify ml`** so you confirm your exact house specs once — after that, they stay saved forever in your browser.
- **Exact `7SB` Variance Report & Live-Formula Excel Export**:
  - Uses your exact sheet formula convention: `Total = Opening + Transfer In − Transfer Out`, `Consumption = Total − Closing`, `Variation = Sales − Consumption` (negative = loss, positive = overage), `Variation Value = Variation Qty × Ave. Price (AED)`.
  - Inline **Closing Lvl. Qty** (split **`Full` + `Open ml`** for bottles, **`Full` + `Open kg`** with auto **`−6 kg`** 20L / **`−9 kg`** 30L / **`−13 kg`** 50L tare for beer kegs, and single whole count for bottled beer/cans/cigarettes), **Transfer Out**, **Justification**, and **Action Plan** fields.
  - Exports an **`.xlsx` workbook** matching your `7SB-July 2026` layout with live Excel formulas (`=G+H-I`, `=J-K`, `=M/sizeMl`, `=N-L`, `=O*F`, `=SUM(...)`), plus `Consumption Breakdown`, `Recipes`, and `Unmapped Sales` tabs.

## Install as a Universal Offline App (PWA)

BarStock now includes [manifest.json](manifest.json), [sw.js](sw.js), and app icons (`icons/`), so it installs and works **100% offline** (including `.xlsx` upload & export after your first load) across **Windows, Mac, iPhone 17 Pro, and Android**:

- **iPhone 17 Pro (Safari):** Open your HTTPS link (e.g. Netlify Drop / Cloudflare Pages / GitHub Pages) once on Wi-Fi → tap **Share (`↑`) → Add to Home Screen**.
- **Android (Chrome):** Open the link → tap **⋮ → Install app**.
- **Windows / Mac (Chrome or Edge):** Click the **Install** icon in the address bar (or keep double-clicking `index.html` locally).
- **Important:** When moving to a new device, click **Backup Recipes (.xlsx)** first and import it once on the new device (`barstock_7sb_v2` stays local per device).

## Freeze / Lock Protection & iPhone 17 Pro Support

- **Freeze / Lock Mode:** Once recipes exist, BarStock automatically locks them as **read-only (`🔒 Locked`)** — protecting mapped recipes, bottle/keg sizes, unit costs, pour standards, Demo overwrite, and Reset All against accidental changes. You can still upload monthly reports, enter Closing Counts, add notes, and export Excel every month.
- **Backup:** Click **Backup Recipes (.xlsx)** in the green lock banner anytime to save a permanent Excel backup.
- **Unlock:** Only if you need to edit later, tap **`🔒 Locked`** (with confirmation).
- **iPhone 17 Pro:** Optimized with `16px` mobile inputs (no Safari auto-zoom), numeric decimal keypads, safe-area support for the Dynamic Island/Home Indicator, swipeable tabs, mobile card layouts for Stock & Variance tables, and bottom-sheet modals. Open in Safari → **Share → Add to Home Screen** to use it like a native app.

## How to Run

1. Open `index.html` in Chrome, Safari, Edge, or Firefox.
2. Upload your actual **Stock On Hand** and **POS Sales** Excel files on Tab 1. Click **Open Monthly Report →** (when frozen) or **Import & Map Manually →** (when unlocked).
3. Next month, click **New Month** — it clears old sheets and counts while keeping all frozen recipes, bottle sizes, and unit costs.
