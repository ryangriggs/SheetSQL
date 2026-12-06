# SheetSQL Live — design and development handoff

**Baseline:** v0.1.0 developer preview, updated December 1, 2026.
**Purpose of this file:** Place in the repository root beside `README.md` and `package.json`. Use it to resume development with a new ChatGPT/Codex session. The existing source is the implementation baseline; this document captures the agreed product requirements, rationale, limitations and next steps. Do not replace working source with a new scaffold unnecessarily.

## 1. Product objective

Build a compact SQL workbench for **live Google Sheets**, not a generic spreadsheet import/export or analytics application. The motivating use case is reconciling data between spreadsheets and updating selected live cells without downloading, manipulating, re-uploading or manually merging workbooks. The user wants to keep the actual Google spreadsheet open in another browser window and watch committed SQL modifications appear through Google's collaboration interface.

The initial use case is merging field inspection results into a master inventory of approximately 16,657 water service addresses, updating only selected service/customer material fields and missing inspection dates, leaving all other data intact. The user tried SQL Cell and found it unsuitable, and does not want to authorize access to every spreadsheet in the organization.

## 2. Non-negotiable architecture and requirements

- Static, client-side SPA, deployable to GitHub Pages; no backend, application accounts, shared OAuth credentials, shared API quota or subscription.
- Every user/organization registers its own Google Cloud application. Store the OAuth client ID, numeric project number and restricted Picker API key in localStorage. Never require/store a client secret or service account private key.
- Request only `https://www.googleapis.com/auth/drive.file`. Authorize specific spreadsheet documents, not the user's entire Drive or all spreadsheets. Pasting a normal sharing URL identifies a document; Google Picker grants file access where necessary. Private documents are supported subject to the user's actual permissions and Workspace policies.
- Multiple spreadsheet documents connected simultaneously. Each document is a separate SQL database with a unique user-defined alias; each tab is a table; each column is a field. Support cross-database joins and single-target writes sourcing other databases.
- Per-tab checkbox: **Use first row as column names**. When disabled, expose columns as A, B, C, ..., Z, AA, etc., and include the first row as data.
- MySQL-oriented syntax, explicitly documented subset rather than falsely claiming full compatibility. Preserve backtick-quoted identifiers, including sheet and header names with spaces.
- Google Sheets remains the source of truth. Browser SQLite is a temporary query execution engine; never overwrite the entire workbook to perform ordinary SQL modifications.
- SELECT is read-only, displaying only a local result grid. Sorting the local grid must never reorder the original Google sheet.
- INSERT, UPDATE, DELETE and UPSERT must stage a change preview before any remote write. Show rows created, changed and deleted, and exact affected cells/values; Commit writes to the original document, Cancel discards the plan. Report affected-row counts after commit, not a SELECT-style result set.
- Preserve unrelated cells, formulas, formatting, notes, validation and row positions wherever possible. Write only the intended cells. Never silently choose an arbitrary source record when a merge has duplicate matches.
- Support undo of committed modifications against the actual Google sheet. Native Google Sheets Ctrl+Z cannot be guaranteed through the REST API; application-level inverse writes are the chosen mechanism, with version history as an additional manual recovery option.

## 3. UI specification

Desktop-oriented utilitarian interface, comparable to a lightweight HeidiSQL/phpMyAdmin workbench. Avoid unnecessarily large cards, padding or result rows.

- Top toolbar: connection status, API settings, Authorize Google, spreadsheet URL, database alias, Connect, undo and links to open original documents.
- Left database explorer: expandable database aliases, tabs and columns; per-tab header checkbox; local key configuration (including composite keys); insert quoted identifiers into editor.
- Main editor: multiple persistent SQL and JavaScript tabs, language-aware syntax highlighting, SQL formatting, execute selected text or current statement, Ctrl+Enter. JavaScript runs over cloned fresh snapshots in a disposable Worker, returns array output to the existing result grid and stages cell assignments, insertions and logical deletions for preview. Resizable layout panels. Query history and richer autocomplete remain possible enhancements.
- Compact result area: sortable column headers, draggable/resizable column widths, pagination, execution status and affected-row count. SELECT results are local only.
- Mutation preview: separate from SELECT results, show creation/modification/deletion totals and before/after values, with access to all changes through pagination. Clearly indicate no changes written yet. Commit and Cancel actions.
- After commit, report rows affected and cells written. Provide undo status and useful errors; do not claim successful writes until confirmed by Google.

## 4. Example SQL and required semantics

```sql
SELECT db1.sheet2.columnC, db2.sheet1.columna
FROM db1.sheet2
LEFT JOIN db2.sheet1 ON db1.sheet2.id = db2.sheet1.db1_id;
```

```sql
UPDATE inventory.Addresses a
JOIN fieldwork.Inspections i ON a.Address = i.Address
SET a.ServiceMaterial = i.ServiceMaterial,
    a.CustomerMaterial = i.CustomerMaterial,
    a.InspectionDate = COALESCE(a.InspectionDate, i.InspectionDate);
```

The above assumes blank inspection dates are SQL NULL; empty strings, inconsistent address spellings, case sensitivity and duplicate keys must be checked before a real merge. Do not blindly normalize or overwrite values. Reject UPDATE JOIN when multiple source rows match one destination row.

```sql
INSERT INTO db1.sheet2 (id, columnC) VALUES (101, 'New value');
INSERT INTO db1.sheet2 (id, columnC) SELECT id, columna FROM db2.sheet1;
INSERT INTO db1.sheet2 (id, columnC) VALUES (101, 'New value')
ON DUPLICATE KEY UPDATE columnC = VALUES(columnC);
DELETE FROM db1.sheet2 WHERE id = 101;
SHOW DATABASES;
SHOW TABLES FROM db1;
DESCRIBE db1.sheet2;
```

Configure a local unique key before UPSERT. Google Sheets has no native SQL primary key; the local engine must enforce configured keys for mutations and reject existing duplicates. Composite keys supported. The reserved read-only `_row` SQL pseudo-column exposes the current physical spreadsheet row number for deterministic selection and deduplication; JavaScript exposes the same value as `$row`. It is an operation-time locator rather than a durable record ID. Never allow SQL or JavaScript to mutate internal mapping identities.

## 5. Execution and write pipeline

1. Pre-scan SQL against the enabled table catalog, then fetch current effective and user-entered values only for referenced Google and Excel worksheets. JavaScript currently fetches all enabled tables because table access may be dynamic.
2. Build temporary relational snapshots, attach databases by alias and preserve internal row-to-physical-row/column mapping. Preserve literal numeric-looking strings and distinguish actual blank cells from strings. Normalize every cell to a provider-neutral type (`blank`, `value`, `formula` or `computed`) with its calculated value and optional formula expression; retain provider-specific entered values separately for exact writes and undo. SQL SELECT uses calculated formula values.
3. Execute one supported SQL statement locally. For mutations, compare pre/post records and generate a cell-level changeset with original typed values and exact destination coordinates. Reject unsupported syntax or ambiguous/unsafe writes.
4. Render preview. Cancel makes no write. Commit refreshes and revalidates the snapshots; stale plans must be rejected rather than silently applied.
5. Send `spreadsheets.batchUpdate` requests for the destination workbook, with `updateCells` requests and a `userEnteredValue` field mask. Group contiguous ranges and grow the grid only when needed. Keep the 2 MB serialized size as a fixed per-request safety ceiling. If a write exceeds it, calculate bounded batches, show an additional confirmation with the approximate write-call count and non-atomicity warning, then report per-batch progress. Cancel makes no write. A later-batch failure is reported as a partial commit rather than retried silently.
6. On confirmed success, report counts and store inverse changes in the session undo journal. On uncertain network outcome, instruct the user to inspect the original sheet; never automatically retry an uncertain INSERT or other mutation.
7. Undo checks expected post-commit contents and sends inverse changes. It is a compensating write, not a true database rollback.

### Important constraints

- Google Sheets does not provide SQL isolation, row locks, cross-document transactions or an atomic cell compare-and-swap. Revalidation reduces but cannot eliminate races between read and write. Avoid concurrent edits during critical merges. Each mutation may read multiple databases but writes one destination table in v0.1.0.
- DELETE currently means logical deletion: clear record values, preserve physical row, formatting and reference positions; ignore blank rows in SQL. This was an implementation decision for reversibility, not an explicit user requirement. Physical deletion is a future design question. Undo of insertion clears values but does not shrink grid capacity.
- Formula cells are protected against ordinary overwrite/clear, while `formula()` and `cell_value()` make intentional formula creation, replacement or conversion explicit. `formula()` preserves raw provider-native text except for explicit `{Column name}` placeholders, which become same-row A1 references after the destination row is known. Doubled braces produce literal braces. Detected derived/array cells remain protected from assignment. Logical deletion attempts to clear all entered row values, including formulas; computed spill-only cells have no individual entered value and may remain or repopulate. Unrelated updates on formula rows are permitted, and ordinary strings beginning with `=` remain literal strings.
- Undo journal currently lives in memory and is lost on reload/sign-out. It rejects conflicting changes rather than overwriting newer edits. User's broader desire for all changes to be undoable remains limited by Google API semantics; do not imply native Ctrl+Z or comprehensive structural undo works.
- In-memory snapshots are not persistently cached. Connection metadata, query text and key/header settings persist locally.

## 6. Google OAuth, credentials and quotas

The end user supplies their own project, so its API usage consumes their project quota rather than the developer's. No default/shared application credentials. A pasted spreadsheet link alone is not authorization. `drive.file` grants access to the selected entire document, not individual tabs. Prior grants can remain valid after a local disconnect.

User specifically requested OAuth persistence for repeat use. The implementation offers **Remember unexpired OAuth access token** in localStorage as an opt-in. Default is in-memory token storage. Google Identity Services browser token flow returns expiring access tokens, not refresh tokens. Reuse a saved unexpired token; once expired, user must authorize again (existing Google consent may be reused). Do not promise indefinite authentication. Tokens in localStorage are exposed to scripts on the same origin; GitHub Pages repositories under one username.github.io share an origin. Prefer a trusted dedicated origin and avoid unnecessary token persistence. Sign-out clears local token but does not revoke Google grants.

### Setup instructions for users

1. Create/select project at https://console.cloud.google.com/projectcreate .
2. Get the **numeric project number** at https://console.cloud.google.com/iam-admin/settings (not the textual project ID).
3. Enable Google Sheets API, Google Drive API and Google Picker API from https://console.cloud.google.com/apis/library .
4. Configure branding, audience and data access at https://console.cloud.google.com/auth/overview . Internal for eligible Workspace-only use; External otherwise, with test users added as applicable. Configure `drive.file` only.
5. Create Web application OAuth client at https://console.cloud.google.com/auth/clients . Authorized JavaScript origin: `https://USERNAME.github.io` (no repository path or trailing slash); local dev `http://127.0.0.1:5173` if needed. Leave redirect URI empty for the GIS token popup. Copy client ID only.
6. Create restricted browser API key at https://console.cloud.google.com/apis/credentials . Restrict to website referrers and Picker API (the app uses bearer authorization for Sheets requests). Check current Picker restriction guidance if errors occur, including whether `https://docs.google.com/*` is required for the Picker iframe. Do not broaden restrictions unnecessarily. All three settings must belong to the same project.
7. Save client ID, numeric project number and API key in SheetSQL settings; authorize, paste spreadsheet link, assign alias and select the exact intended file in Picker if needed.

Official references:
- https://developers.google.com/identity/oauth2/web/guides/use-token-model
- https://developers.google.com/workspace/drive/picker/guides/web-picker
- https://developers.google.com/workspace/drive/api/guides/api-specific-auth
- https://developers.google.com/workspace/sheets/api/reference/limits
- https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/batchUpdate

## 7. Actual v0.1.0 implementation baseline

Use the delivered archive `sheetsql-live-v0.1.0.zip` and its README, not the more elaborate conceptual folder structure discussed earlier.

```text
index.html
package.json
vite.config.js
README.md
LICENSE
src/core.js       SQL lexing/translation, snapshots, execution, changesets, batch planning, undo checks
src/javascript.js JavaScript data/assignment API, result validation and Worker orchestration
src/js-worker.js  disposable JavaScript execution Worker
src/google.js     GIS OAuth, Picker and Sheets requests
src/main.js       UI, database explorer, editor, grids, preview/commit and session undo
src/styles.css    compact interface styling
tests/core.test.js
test-results.txt
.github/workflows/deploy.yml
```

Stack: vanilla JavaScript ES modules, Vite, CodeMirror, sql.js (SQLite WASM). The current implementation has its own core SQL translation and UI; earlier proposals for Bootstrap, Tabulator, node-sql-parser and sql-formatter are not mandatory dependencies. Check package.json before making changes. MIT license.

Current support: up to 10 database aliases; 200 result rows per page; multiple SQL and JavaScript tabs; JavaScript `tables`/row/formula-inspection APIs with immutable `$columns` / `$alias` / `$name` table metadata, result arrays and staged cell assignments, record insertions and logical deletions for one destination table; SELECT, joins, aggregates, ordinary SQLite-compatible subqueries, SELECT-only `formula_at(column)` / `has_formula(column)` inspection, explicit `formula()` / `cell_value()` mutation writes, INSERT VALUES/SELECT, UPDATE, one-source INNER UPDATE JOIN, DELETE, UPSERT with configured key, SHOW DATABASES/TABLES, DESCRIBE, CASE/COALESCE/IFNULL/limited CONCAT/IF. One SQL statement at a time. No full MySQL semantics, multi-target writes, UPDATE LEFT JOIN, DDL, stored procedures, CTE-prefixed statements, SQL BEGIN/COMMIT/ROLLBACK, RETURNING. SQLite case/typing/coercion/date semantics differ from MySQL. Dates are numeric Sheets serials; JavaScript preserves booleans while SQLite represents them as 0/1. Use standard single-quoted literals and doubled quotes, not MySQL backslash escaping. SQL runs on the browser main thread; JavaScript runs in a disposable Worker.

## 8. Build and deployment

Node.js 22+ for development. From repository root:

```sh
npm install
npm test
npm run dev
npm run build
```

Vite emits `dist/`, configured for relative base paths. GitHub Actions workflow installs, tests, builds and deploys Pages on push to main or manual trigger. Select Settings → Pages → Source → GitHub Actions. No local npm build required for Pages; commit source and workflow, not node_modules/dist. Commit generated package-lock.json after successful dependency install for reproducible builds and consider switching CI to npm ci. No credentials in source, GitHub secrets or build logs. Actual hosted URL/username and deployment outcome have not been provided in this conversation.

## 9. Validation status and immediate next steps

Initial archive reported 17/17 core tests passing against native Node SQLite fallback. npm registry was unavailable during original generation, so the browser WASM build, actual browser UI, Google OAuth, Picker and live write/undo were **not validated**. No subsequent successful build or live test has been reported. Treat this as a developer preview, not production software. Check the user's working tree and any newer commits before changing anything.

First priority: get a real dependency install/build and test run; inspect GitHub Actions logs if deployment failed. Verify browser auth and file-specific permission flow using two disposable spreadsheets. Never use the actual inventory until acceptance tests pass.

### Acceptance test

- `inventory.Addresses`: header `id, Address, Material, Unrelated`; rows `(1, One Main, Unknown, keep)`, `(2, Two Main, Lead, keep)`, `(3, Three Main, blank, keep)`.
- `fieldwork.Inspections`: header `id, Material`; rows `(1, Copper)`, `(3, PVC)`.
- Connect both aliases. Open destination in another browser window.
- Run SELECT with cross-database LEFT JOIN; inspect and sort results, confirm no remote writes.
- Run `UPDATE inventory.Addresses a JOIN fieldwork.Inspections i ON a.id = i.id SET a.Material = i.Material;` Expected: two changed records, two changed cells. Cancel and verify no remote modification.
- Execute again, Commit; observe rows 2 and 4 update in Google Sheets; all unrelated values intact. Undo and verify previous values restored.
- Test insert, insert-select, upsert, logical delete, headerless tab, duplicate source matches, duplicate keys, blank values, numeric-looking string IDs, protected/formula cells, and non-ASCII/space-containing headers.
- Edit a relevant cell in Google after preview and before commit; stale plan must be rejected. Verify undo conflict rejection and behavior after reload/token expiration.
- Verify result sorting/resizing, preview pagination, affected-row counts and read-only query network traffic. Test large inventory-scale reads and realistic batch sizes separately.

## 10. Future work and scope discipline

After live integration succeeds, prioritize referenced-table-only fetches, efficient sparse change batching, stronger tests for type fidelity/formula dependencies, worker-based SQL execution, cancellation, more SQL compatibility, local query history, persistent undo design if justified, and clearer schema/row addressing. Before executing SQL, analyze the statement and refresh/connect only the database aliases and tables it actually references, including mutation targets and source subqueries; reject unresolved references rather than silently omitting data. JavaScript tabs need an explicit dependency declaration or a conservative fetch-all fallback because dynamic `tables[name]` access cannot always be determined safely before execution. Physical row deletion and structural DDL need explicit recovery/concurrency design. Optional export formats are secondary; do not let generic analytics/import/export distract from live Google Sheets reconciliation. Do not require users to use public sharing or grant broader OAuth scopes to work around bugs.

Large template INSERTs use a configurable repeating pattern size (default two rows). Reusable detector-blank rows are allocated first. Additional rows are created by native multi-row copying: Google Sheets uses `CopyPasteRequest`, while the Excel connector uses whole-row COM range copies. Relative formulas are adjusted by the spreadsheet application and cell formatting such as alternating colors is retained. Data writes and undo are automatically divided under the existing per-request byte/cell ceilings, with an estimated-call confirmation and explicit partial-commit warning. Row heights and hidden-state parity are intentionally deferred.

### Excel connector decision and current checkpoint

The next major feature is a live bridge to workbooks already open in desktop Excel. The language decision is final: use **C# on .NET 10 LTS**, not Node.js/winax. The primary supported client platforms will be Windows 11 and Microsoft-supported Windows 10 Enterprise/LTSC editions. Windows 7 and 8.1 are out of scope; do not weaken the main connector or select an unsupported runtime to accommodate them. Publish a self-contained `win-x64` executable so end users do not need a separate .NET runtime.

Connector checkpoints 1 through 5 are implemented in code. The `net10.0-windows` Kestrel process has a versioned health endpoint, a two-minute connector-owned local approval request with exact-origin-bound polling, an optional five-minute fallback code, origin-bound in-memory sessions, bounded requests, structured errors, tests and Windows CI. The browser has an Excel bridge client using explicit `targetAddressSpace: "loopback"`; its bearer session lives in per-tab `sessionStorage` and is rejected when the connector instance changes. A dedicated STA dispatcher discovers normal open Excel workbooks through ROT entries plus native Excel-window enumeration. Authenticated snapshot requests resolve only connector-generated opaque IDs, use Excel's native Find operation to ignore formatting-only `UsedRange` expansion, and read actual-content rectangles in chunks of at most 100,000 cells through `Value2` plus `Formula2`/`Formula` fallback. SQL is pre-scanned before data transfer and only referenced enabled Google and Excel worksheets are requested; JavaScript still loads all enabled tables. Responses preserve physical coordinates, content/UsedRange diagnostics, formula/computed metadata and the 1900/1904 date system while keeping paths, monikers and window handles private. Requested Excel snapshots above 250,000 cells require user confirmation for the page session, with a hard combined ceiling of 2,000,000 cells. Selected workbooks participate in local SQL/JavaScript queries alongside Google Sheets. Writable workbooks accept previewed SQL and JavaScript assignments, formula writes, insertions and logical deletions: the browser refreshes the same referenced scope before commit, and the connector merges contiguous expected coordinates into rectangular ranges, validates them with bulk `Formula2`/`Value2` reads on its STA thread, then bulk-writes compatible value, formula, literal-string or clear ranges instead of making COM calls per cell. Excel writes have a dedicated 90-second connector timeout and 120-second browser timeout. Each request remains limited to 10,000 changed/guarded cells and 2 MB. Inserts, deletes and newly inserted UPSERT rows guard otherwise-unwritten row fields as blank so they cannot merge with concurrent edits. Logical deletion clears all individually entered values, including formulas, without shifting physical rows; computed spill-only values may remain or repopulate. SQL UPSERT requires configured unique-key columns; existing keys are updated and new keys are appended in one reversible preview. A JavaScript run may read every enabled source but may modify only one destination table. SheetSQL undo performs a second validated write. JavaScript Excel assignments, inserts and logical deletes are live-tested; the local approval prompt awaits live acceptance testing. The repository pins the .NET 10 SDK family through `global.json`; VSTO/Office developer tools are not required because this is an external COM automation process, not an Excel add-in.

The transport decision is final: plain HTTP on fixed IPv4 loopback `127.0.0.1:55443`, with the first release as a self-contained `win-x64` notification-area executable and fresh approval/session state on every connector launch. Its tray menu reports running/session status, copies the short-lived fallback code, toggles a per-user Windows login entry and exits cleanly. Real Edge tests passed from local Vite and the deployed GitHub Pages HTTPS origin; the latter requires the browser's loopback-network permission. Live Windows tests pass authenticated workbook discovery, multi-worksheet snapshots, previewed SQL UPDATE/INSERT/INSERT SELECT/UPSERT commits, JavaScript assignments/inserts/logical deletes, formula insertion, SheetSQL undo and stale destination-row rejection against an open workbook. Logical SQL DELETE is committed but still requires explicit live acceptance testing. UPSERT, including mixed existing-key updates and new-key inserts, is live-tested and accepted. When Excel is actively editing an uncommitted cell or displaying a modal dialog, COM access is intentionally refused as temporarily unavailable; SheetSQL tells the user to finish or cancel the edit and retry rather than interrupting Excel or using a stale view. No local certificate installation is needed. The local approval prompt is implemented and awaits live acceptance. The detailed architecture, security requirements, milestones and resumption checklist are in [`excel-connector.md`](excel-connector.md).

The connector-owned local approval prompt is implemented. The browser initiates a two-minute pending request and polls with a random request ID bound to the exact web origin; the bearer credential is created only after approval in the trusted Windows prompt. Approved requests create independent sessions, allowing refreshed pages and additional tabs or origins to reconnect without restarting the bridge. Approval prompts are serialized one at a time. Denial, expiry, wrong-origin polling and concurrent pending-origin requests return no credential. Per-launch memory-only sessions remain in force, and the single-use pairing-code flow remains available as a fallback. New Excel connections require an explicit worksheet selection; the targeted snapshot API requires those opaque worksheet IDs and does not read unselected worksheets. There is intentionally no pre-release compatibility fallback to whole-workbook loading. Because opaque workbook and worksheet IDs change with each connector process, discovery reconciles saved Excel aliases after restart by workbook name plus selected worksheet names. It migrates table options to the new worksheet IDs only for one unambiguous match; missing or duplicate matches remain untouched and produce a visible warning.

Table Configuration and template allocation are implemented provider-neutrally. Every explorer table has a **…** dialog that persists the physical header row, first data row and template detector fields. Initial detector suggestions scan the first data row, selecting physically blank cells while leaving formula, computed and populated cells unchecked; Select all, Invert selection and Deselect all controls support wide tables. Saved selections, including an intentionally empty selection, are preserved until the layout changes. Rows before the data start are excluded. When detector fields are selected, a physical row is classified as an unused template only when all selected cells have no entered value; formulas returning empty strings remain nonblank. Active rows alone enter SQLite and JavaScript, while filtered physical rows are retained in a separate ordered template pool and included in snapshot fingerprints for concurrency checks. SQL INSERT/INSERT SELECT/UPSERT and JavaScript `$insert()` consume non-contiguous pool rows in physical order, preserve omitted formulas/presets, require at least one detector field to become physically populated, and fall back to `last + 1` when the pool is exhausted. Excel guards validate every untouched preset field; Google Sheets uses the full pre-commit snapshot fingerprint. Undo restores the original template contents.

Source-side sparse reads are implemented for configured Excel tables used by SQL SELECT, INSERT, INSERT SELECT and UPSERT. The browser supplies cached physical layout and detector-column coordinates through an authenticated sparse snapshot request. Excel reads the header plus detector columns, identifies physical active rows by entered values/formulas, and bulk-reads full-width data only for contiguous active runs. SELECT responses omit template stubs. Insert planning uses a second sparse request that hydrates only the number of earliest reusable template slots required by the preview, including entirely blank physical rows, formulas and preset cells. The commit refresh repeats the same bounded read before connector-side cell validation. A changed header causes an automatic full-read fallback and schema cache refresh. UPDATE, DELETE and JavaScript remain on full snapshots; Google Sheets range-based parity is the next sparse-read opportunity.

## 11. Instructions for the next development agent

Read this file and README.md, inspect actual source/package/tests and current git status. Preserve existing user changes. Work incrementally, test SQL and write planning separately from live integration. Explain any departure from agreed requirements. Never make live writes to valuable spreadsheets during automated tests. Keep credentials and bearer tokens out of logs and commits. Distinguish mocked/native SQLite tests from browser WASM and real Google integration. If continuing from a reported error, start with that error rather than redesigning the app.
