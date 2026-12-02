# AGENTS.md — Price Checker

Repository: `it-anin/price-checker`, branch `main`. Next.js 16, React 19, TypeScript, Tailwind CSS, SheetJS and Supabase.

## Required workflow

- Read this file before editing. Use scoped `rg` searches and read only the relevant code/docs below.
- **For every feature addition/change or change to an implementation approach, update `AGENTS.md` in the same commit.** Include current behavior, entry points, constraints and checks; update the detailed feature doc as needed.
- Replace stale information and link to details. Avoid duplicated docs, command logs and commit history.
- Verify code with relevant tests, `npm run build` and lint against its baseline. For docs-only changes, validate links/factual references and `git diff --check`.
- **Commit and push every verified change to `origin/main`** so Vercel deploys it. Integrate upstream first; never force-push. Report checks and commit/deployment status accurately.

## Constraints

- Views live in [app/page.tsx](app/page.tsx), intentionally large; edit in place unless asked to split it. Theme: [app/globals.css](app/globals.css).
- Do not create API routes unless explicitly asked. Existing routes are `app/api/*/route.ts`; never use or modify legacy `.js` files inside `app/api/`.
- Import the shared Supabase client from `lib/supabase.js`; do not create another client or embed credentials.
- `products.branch` is a comma-separated string (`src,kkl,sss`). PENDING JSON entries use uppercase branch arrays; these are different formats.
- Use `parsePriceRobust()` for UI price parsing/comparisons and rounded cents for pending price comparisons. Preserve valid zero prices and leading-zero SKUs.
- Strip BOM before CSV parsing. Reuse `toExportRows()` for standard product/GM MME exports; master/price exports have separate layouts. Call `preloadImages()` after product loads, bounded to `PRODUCT_PAGE_SIZE` (12); remaining card images load lazily when their page renders.
- New bulk operations use 300-item chunks with bounded `Promise.all`; retain existing limits where different.
- Mock API/storage responses for browser QA; do not modify production data to test UI.

## Read only the relevant feature

| Work area | Entry points / detailed guide |
|---|---|
| Tools, Studio Cards, navigation | `toolGroups` in `app/page.tsx`; [tools guide](docs/tools-studio-cards.md) |
| Popups, product/image editor | `StudioModal`, `notifyPopup` in `app/page.tsx`; [popup guide](docs/popup-theme.md) |
| Stock engine and CSV validation | `lib/process-engine.ts`; [engine guide](docs/process-engine.md) |
| Live MSSQL stock (button, request mailbox, office agent) | `lib/stock-source.ts`, `lib/stock-live.ts`, `tools/stock-sync/`; [bridge guide](docs/mssql-bridge.md), [starter prompt for new projects](docs/mssql-bridge-prompt.md), [`.REP`-driven search project prompt](docs/mssql-bridge-prompt-search.md) |
| GRAB template saves and change review | `lib/grab-template-source.ts`, `lib/grab-template-review.ts`; engine guide |
| Pending membership, automatic price checks, price-checking Pending column | `lib/pending-sku.ts`, `lib/process-engine-source.ts`; [pending guide](docs/pending-sku.md) |
| Archived design studies | [archive instructions](design-previews/README.md) |

## Current UI and persistence

- **รายการสินค้า** defaults to Image Catalogue (02): responsive image cards show only image, name, SKU, category and the base DB price. Clicking an image opens its original stored URL (including Google Drive sharing parameters) in a new tab with `noopener noreferrer`; thumbnails remain previews, selection is separate, and missing images have no link. `catalogOpen` selects this view independently of price filters; search, categories, pagination, selection/export and the existing product editor remain available. **ตรวจสอบราคา** uses actual `promaxx_price` as the reference for GRAB status/filter counts, branch highlights and inspector differences; New Promaxx stays a calculated proposal. Its explicitly labeled DB / Cloud editor still writes only the base price, and catalogue cards retain that Cloud price. Verify both views, navigation, zero/missing prices and images with mocked responses; check image links by mouse, keyboard and touch. Tools use Studio Cards; GRAB CSV MANAGER stays below the four groups.
- Catalogue startup requests only products and category stats; master counts and template lists wait for their Tools/Engine views, and automatic PENDING scans wait for price checking, Tools or Engine. Product requests abort on changed search/category or unmount; stale/aborted responses cannot replace results or show connection errors. Keep pagination, fresh refreshes and full PENDING scans on their existing APIs. Verify a 1,000-product fixture requests at most 12 initial images, later pages load their images, navigation initializes deferred data, and rapid searches show only the latest result.
- Card-only product-list studies: [ten-layout HTML gallery](design-previews/product-cards/index.html), with shared mock products, search/category/status filters, branch switching, Pending details, local price-review and metadata edits, and standalone HTML exports. These previews stay outside `public`; integrate a selected layout separately. Verify all layouts on desktop/mobile and exports without external requests or production writes.
- PROCESS ENGINE entry uses **Supabase Orbit (02)** via `beginEngineEntry()` / `markEngineEntry()` in `app/page.tsx`, styled by `.pe-entry-*`. The overlay waits for three real groups: PENDING plus GRAB/Promaxx comparison, pending DB prices, and Template list. Entry/retry IDs ignore older completion callbacks; template reads also ignore stale results. The workspace is inert while loading or showing a retryable read error; navigation stays available, reduced motion keeps static branch nodes, and normal background refreshes do not reopen the overlay. Stock quantities still require **ดึงจากฐานข้อมูล**. Verify delayed sources, errors/retry, rapid reentry, mobile/reduced motion and unchanged explicit stock loading with mocked APIs/storage. The [ten-animation HTML gallery](design-previews/engine-entry-loading/index.html) remains an offline reference outside `public`, with standalone HTML and ZIP downloads; see the [engine guide](docs/process-engine.md).
- Live MSSQL button uses **Data Orbit (05)** while `engineBusy === 'mssql'`: a dot orbits a database icon, with a stable button width, disabled repeat clicks and `aria-busy`. The existing request lifecycle clears it on completion/error; reduced motion shows a static indicator. Verify pending/running, completion/error, anonymous access and mobile with mocked API responses. The [ten-concept HTML gallery](design-previews/mssql-loading/index.html) remains an offline reference outside `public`.
- `01 / PREPARE` branch stock cards use **Compact Strip (06)** in `app/page.tsx` and `app/globals.css`: each `SRC`/`SSS`/`KKL` card shows a branch badge, `สาขา <BRANCH> ดึงสต็อกสินค้าจาก Promaxx แล้ว` with a check circle and `×` remove icon button (`นำรายงาน <BRANCH> ออก`) when ready, or a clock circle and `รอข้อมูล · ดึงจากฐานข้อมูล` when empty, omitting `MSSQL`, SKU count and timestamp. The [ten-concept branch stock card HTML gallery](design-previews/branch-stock-cards/index.html) remains an offline reference outside `public`.
- Price-checking view omits the header subtitle, summary strip and automatic PENDING banner. Table data/names use 14px, headers/SKUs 12px, with a larger viewport-based scroll area. PENDING still runs; its price-checking dialog and PROCESS ENGINE retain details and unsaved-result labels.
- Price-checking **New Promaxx** follows Promaxx and displays persisted `products.new_promaxx_price` (null = no calculation). `handlePriceCalcUpload()` saves R05.105 results through `POST /api/products` (`updateNewPromaxxPrice`, 300 SKUs/request, 10 concurrent updates); errors remain visible and zero-row writes are failures. Base DB prices still require explicit Update. Apply [its migration](supabase/migrations/20261102103640_add_new_promaxx_price.sql), then [the timestamp migration](supabase/migrations/20261130090000_add_new_promaxx_updated_at.sql), before deploying. Each R05.105 save also writes `new_promaxx_updated_at`; `GET /api/stats` returns the newest value as `newPromaxxUpdatedAt` (`null` when never saved or the column is missing), shown in the PENDING export review. `tests/new-promaxx.test.mjs` covers persistence, zero/missing prices, partial failures, the stats time and unchanged Promaxx/base prices. Browser QA must mock API/storage responses.
- `02 / PENDING APPROVAL` (`PENDING SKU UPDATE`) uses the concise subtitle `เลือก SKU ที่ต้องการหยุดขายในระบบ` (the R05.105 update timestamp stays in its export review dialog). Workspace login and signed-in session controls live in the sidebar `.pc-workspace-avatar` button (`StudioModal` for login/logout), which also opens directly when an unsigned-in user triggers `ดึงจากฐานข้อมูล`.
- Reuse `StudioModal` and theme tokens. Await `notifyPopup()` for notices/confirmations. Escape/close cancels deletion; preserve focus and scroll handling.
- Price-checking **Pending** column: check = all SRC/KKL/SSS, cross = incomplete, neutral = loading/error. `pendingBranchCoverage()` reads manual + automatic membership, ignoring WRD/ONN. Clicking shows missing branches without writes. Label unsaved automatic results.

| Action | Persistence |
|---|---|
| Import GRAB SRC/KKL/SSS | Immediately syncs membership and `src_price` / `kkl_price` / `sss_price`. Use full menus: absent SKUs lose that branch. Product names are never written on import; `handleGrabCheck()` only lists rows whose Grab name (col B, normalized: trimmed, collapsed spaces) differs from `*ชื่อสินค้า (NAME)` for SKUs in that file. `confirmGrabNameUpdate()` saves only checked rows via `PATCH /api/products` (`{sku, '*ชื่อสินค้า (NAME)'}`), 10 concurrent; blank Grab names are skipped; failures are listed by SKU. Names are global per SKU, so one confirmed upload affects all branches. |
| Compare Promaxx | Immediately saves `promaxx_price`, not the base price. |
| Calculate/update DB price | Calculation saves `new_promaxx_price` and `new_promaxx_updated_at`; explicit Update writes the base price. Formula: `ceil(level0 × 0.95 × 1.20 × 1.07)`. |
| GM MME vs GRAB comparison | Browser-only comparison and exports. |
| PENDING price display | One table per SRC/SSS/KKL branch merges manual and automatic membership, one SKU per row, with DB / Cloud, GRAB and PROMAXX prices and origin badges. Inside each branch tab, a 4-card filter grid (`pendingBranchFilters`: **ปรับราคาทั้งหมด**, **ราคาไม่ตรงกับสูตรขาย (R05.105)**, **ราคาไม่ตรงกับราคา PROMAXX (R05.103)**, **สินค้าที่กำหนดเอง**) with inline counts/descriptions, a unified `.pn-table-toolbar` bar, and per-row checkboxes (`pendingRunExcluded`, plus select-all/clear table controls) let users choose which active PENDING SKUs to hold during `RUN` (remembered independently per branch in UI state without mutating Supabase membership); the `.pn-price-note` paragraph and duplicate branch mismatch banners are omitted. PROMAXX differences drive counts and the `ราคาไม่ตรงกับราคา PROMAXX (R05.103)` view; Cloud is informational. The R05.105 formula price (`new_promaxx_price`) has its own column, `≠` marker and branch count against GRAB. Only a formula difference colours the row red and creates an automatic branch hold. `resolveBranch` removes both origins only for the selected branch and saves the acknowledged price pair; ADD explicitly reopens it. |
| PENDING GM MME exports | Both exports scope to the active SRC/SSS/KKL tab and that branch's active filter (`pendingViewFilter`: `all` / `formula` / `promaxx` / `manual`). **Export GM MME · DB / Cloud** keeps base Cloud prices for the filtered rows. The price-adjustment export uses `reviewPendingPromaxxExport()` / `pendingPromaxxRows()` / `exportPendingGmMmeXlsx()`: when `ราคาไม่ตรงกับราคา PROMAXX (R05.103)` is active it targets saved `promaxx_price` (R05.103); for all other views (`ปรับราคาทั้งหมด`, `ราคาไม่ตรงกับสูตรขาย (R05.105)`, `สินค้าที่กำหนดเอง`) it targets saved `new_promaxx_price` from R05.105 (`ceil(level0 × 0.95 × 1.20 × 1.07)`), never falling back to `promaxx_price`. Studio preview shows old/new prices, the R05.105 time (for R05.105 targets) and skip reasons; only offered products with valid nonnegative, differing GRAB/target prices export (zero is valid). `loadPendingExportProducts()` reads saved membership/products in 300-SKU chunks, at most four concurrent. Confirmation re-reads data; changes require review again, failures/cancellation produce no file. Both reuse the seven-column `TEMPLATE`, numeric D, text SKU E and native image links F with original Google Drive parameters; filenames include branch/filter/source/date. Export never updates Grab/prices or closes PENDING; reimport complete current Grab prices after approval to verify, preserving manual holds. Legacy GRAB comparison export is labeled DB / Cloud. Tests: `tests/pending-export.test.mjs` plus mocked browser comparison, review/download, freshness, cancellation, Cloud-edit and mobile checks. See the [pending guide](docs/pending-sku.md). |
| GRAB CSV MANAGER upload | Saves validated CSV content to `grab_files` under its canonical branch name. |

`products` uses SKU `รหัสสินค้า (SKU NUMBER)`, name `*ชื่อสินค้า (NAME)`, base price `*ราคาสินค้า`, and category `หมวดหมู่สินค้า (CATEGORIES)`. `product_master` stores master SKUs; `sku_reference` provides the legacy reference-price comparison.

## CSV contracts: stock files and price menus differ

| Input | Current reader contract |
|---|---|
| GRAB Menu prices | C=price, I=SKU, B=product name (used only for the confirmed name sync), data from record 3. |
| Approved GRAB stock template | A=StoreID, C=ITEMNAME, D=ITEMCODE/SKU, E=CURRENTSTOCK, F=MAXSTOCK, P=ITEMSTATUS. No selling price. |
| R01.102 stock report | E=SKU, G=quantity; skip leading G=`CF_QUANTITY` header. Names `src.csv` / `sss.csv` / `kkl.csv`, case-insensitive. Alternative source: live MSSQL via `stockReportFromRows()` (same `StockReport`). |
| R05.103 Promaxx prices | B=SKU, E=`5` filter, G=price. |
| R05.105 calculation upload | `handlePriceCalcUpload()` reads raw CF headers: **B=CF_ITEMID (SKU), G=CF_ITEMPRICELEVEL_PRICE**, filtered by **D=CF_BASEMULTIPLE=1, F=CF_LEVELNO=0**. Detect columns by header name, not position. Also accepts the explicit compact A=SKU / E=`0` layout. Regression checks: `tests/price-calc-upload.test.mjs`. |
| GM MME Excel | A=type, B=name, C=license, D=price, E=SKU, F=image, G=category. |

- Engine/PENDING and R05.105 calculation readers reuse `decodeCsv()` / `parseEngineCsv()` for BOM, UTF-8/TIS-620, quoted fields and literal inch marks. Legacy menu importers have separate readers; verify the path being fixed.
- `parseEngineCsv()` preserves raw cells/endings and literal inch marks inside unquoted names; invalid quoted fields still fail. Do not remove name quotes.
- Manager accepts **any filename/extension** but requires the exact 16-column A–P header (case/order/spelling), data-row widths and one known StoreID. Route to canonical `GRAB_SRC.CSV` / `GRAB_SSS.CSV` / `GRAB_KKL.CSV` using the engine guide's StoreID mapping. Reject before writing; retain column warnings.

## Engine and PENDING invariants

- Manager has no LOCK/UNLOCK; Auth/RLS controls writes. `saveGrabTemplate()` compares before saving with `updated_at` concurrency checks. Side Notice opens only after changed content saves; unchanged/new files use inline status. Export canonical names with one UTF-8 BOM.
- `app_settings`, key `pending_skus`, is the PENDING source. Use `loadPendingSnapshot()` / `savePendingMutation()` for normalized reads and versioned retries. Preserve manual/automatic origins, metadata and WRD/ONN membership; `branches` is the union of `manualBranches` and `autoPriceBranches` when those fields exist.
- Automatic PENDING compares branch GRAB prices with the R05.105 formula `new_promaxx_price` for offered branches. A difference adds the branch, and no difference releases it. `promaxx_price` is a display reference only and never holds, releases or reopens. A missing GRAB price keeps an existing hold, and a SKU without a formula holds nothing, so its automatic hold is released. `resolvedPrices` records closed branch pairs in integer cents (`grabCents`, `promaxxCents`, `formulaCents`; null = missing). Matching compares GRAB and the formula; pairs without `formulaCents` predate the formula and match on GRAB alone. Matching pairs stay closed across refresh/RUN, and a changed GRAB or formula clears the acknowledgement and can reopen a difference. Closed records may have `branches: []`; retain them for reconciliation but exclude them from active counts, stock sets, price lookups and exports. Legacy empty branches without resolution metadata still mean all three branches. Authenticated scans/closures use the existing CAS helper; anonymous scans are previews and cannot close rows. Full `pendingPriceCheck=true` scans ignore table filters/pagination.
- Verify closure of manual/automatic/both-origin rows, JSON reloads, price changes, zero/missing prices, CAS conflicts, per-branch RUN filter/checkbox selection (`filterPendingBranchEntries()`, `selectPendingRunSkuSets()`), and failed writes with `tests/pending-sku.test.cjs` plus mocked browser refresh/RUN/export checks. No new route, table or migration is needed.
- RUN refreshes prices and PENDING, then reads templates and holds only active PENDING SKUs matching each branch's selected filter (`pendingBranchFilters`) and checked state (`pendingRunExcluded`, with `03 / PROCESS` showing per-branch counts and reset-to-all). Price-checking's Pending column still reflects full saved PENDING membership (`pendingSkuSets()`). Invalid/unreadable sources stop processing. PENDING suppresses only its branch; membership or RUN-selection changes invalidate previous outputs.
- R01.102 duplicate quantities sum; reserve defaults: SRC=5, SSS=2, KKL=2. Nonpositive/missing stock is empty. Change only raw E/F/P, preserving all other cells, headers and line endings. Export uses UTF-8 BOM and Bangkok date; DOWNLOAD ALL produces one ZIP.
- Keep retired `tools` and `grab-popups` previews outside `public` with no live links. Parser changes require regenerating preview modules with `node scripts/build-grab-manager-previews.mjs` and `node scripts/build-grab-popup-previews.mjs`; these must not republish retired galleries.

## Live MSSQL stock

- **ดึงจากฐานข้อมูล** (PROCESS ENGINE, `handleEngineLoadLive()`) needs a **signed-in** user. It calls RPC `request_stock_sync()`; the office agent (`node sync.mjs --serve` on BigyaMainPC, Task `Stock Listener`) queries MSSQL at that moment, writes `stock_onhand` / `stock_sync_status`, and closes the `stock_requests` row; the page polls it (`waitForStockRequest`) then `loadStockFromDb()` -> `loadMssqlStock()` -> `stockReportFromRows()`. No timer, no API route.
- Protection: one open request, 10 s reuse, 2 min expiry, heartbeat (`stock_agent_status`, offline after 90 s -> offer stored data). A failed request keeps loaded reports untouched. The preparation card is titled **ดึงจำนวนสินค้าในระบบ**, with **เข้าสู่ระบบก่อนดึงข้อมูล** below it and **รอข้อมูล · ดึงจากฐานข้อมูล** in empty branch cards (via the header `ดึงจากฐานข้อมูล` button). Its only loading action is the database button; the report upload button, file input and unused upload handler are removed. Verify idle/loading/success/error and desktop/mobile with mocked requests.
- Branch mapping SRC=0 (warehouse 1 only), SSS=5, KKL=4 lives in the agent's `.env` (`STOCK_BRANCH_MAP`). Secrets (MSSQL password, service-role key) exist only on the office PC; never commit `.env*`.
- Migrations `202611020001_stock_onhand.sql` and `202611030001_stock_requests.sql` must be run in Supabase before the button works. Tests: `tests/stock-sync.test.mjs`, `tests/stock-live.test.cjs`, `tests/process-engine.test.cjs`. Agent usage, `--compare` equivalence check and Task Scheduler: `tools/stock-sync/README.md`; architecture and reuse for other tables: [bridge guide](docs/mssql-bridge.md).

## Commands and environment

```sh
npm run dev
node --test tests/*.test.*
npm run build
npm run lint
```

The repository has existing lint violations; compare changed-file findings rather than claiming lint passed or fixing unrelated code.

`.env.local` provides `NEXT_PUBLIC_SUPABASE_URL`, `NEXT_PUBLIC_SUPABASE_ANON_KEY`, `GOOGLE_DRIVE_FOLDER_ID`, `GOOGLE_OAUTH_CLIENT_ID`, `GOOGLE_OAUTH_CLIENT_SECRET`, `GOOGLE_OAUTH_REFRESH_TOKEN`. Never copy their values into docs or output. Database setup is in [the migration](supabase/migrations/202610300001_process_engine.sql); consult the engine guide before touching it.
