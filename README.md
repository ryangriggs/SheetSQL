# SheetSQL Live — v0.1.0

A static, client-side SQL workbench for **live Google Sheets documents**. A spreadsheet is a database, a tab is a table, and a column is a field. Use SQL against multiple spreadsheets in one workspace, and commit changes directly to their original cells. No backend, shared credentials, shared project quota, or workbook export/import workflow.

User documentation is available from the in-app **Docs** link or at [`docs/index.html`](docs/index.html). It covers setup, the supported SQL dialect, formulas, JavaScript execution, write safety, and the live Excel integration.

Developer planning for the Windows Excel connector is captured in [`excel-connector.md`](excel-connector.md). The current preview includes a self-contained C#/.NET 10 loopback process, connector-owned Allow/Deny approval with an optional pairing-code fallback, discovery and bounded snapshots of workbooks already open in desktop Excel. Excel tables can participate in SQL and JavaScript queries alongside Google Sheets; writable workbooks support previewed SQL and JavaScript cell assignments, formula writes, insertions and logical deletions with exact-cell stale validation and application undo.
JavaScript tabs can process fresh snapshots through the `tables` collection, send array output to the result grid, and stage Google Sheets or Excel cell assignments, record insertions and logical deletions through the same preview, stale-data check, commit and undo flow as SQL.

**Developer preview.** Use disposable spreadsheets first. The repository includes automated SQL and request-planning tests; the initial generation environment could not install npm packages or perform a Google OAuth/API integration test. A full browser build and live Google test remain required before production use.

## Quick start

Install Node.js 22 or later, then from this directory:

```sh
npm install
npm test
npm run dev
```

Open `http://127.0.0.1:5173`. The dev server is bound to loopback. No credentials are included. The initial setup dialog displays the exact current origin.

Production build:

```sh
npm run build
npm run preview
```

The output is in `dist/`. Host those files on any static HTTPS server. Vite uses a relative base path, so repository-style GitHub Pages URLs work. For the local preview server, add its displayed origin separately to the OAuth client if you plan to use it.

The documentation site is emitted under `dist/docs/` and uses relative links, so it works at the same local, custom-domain and GitHub Pages paths as the application.

## Create your own Google API credentials

1. Open [Google Cloud Console](https://console.cloud.google.com/) and create or choose a Google Cloud project. The project belongs to you or your organization, not this application.
2. Under **APIs & Services → Library**, enable **Google Sheets API**, **Google Picker API**, and **Google Drive API** (for the file authorization workflow).
3. Configure **Google Auth Platform** branding, audience, and data access. For an External app in Testing mode, add the Google account(s) that will use the app as test users. An eligible Workspace organization may use an Internal app instead. Workspace admin policies may still restrict third-party OAuth clients.
4. Under **Clients** (or **Credentials**), create an OAuth client of type **Web application**. Add the authorized JavaScript origin, e.g. `http://127.0.0.1:5173` for local development, or `https://YOURNAME.github.io` for Pages. An origin contains the scheme and host (and nondefault port), **not** `/repository-name/` or a trailing slash. The app uses the Google Identity Services token popup, not a redirect endpoint. No client secret is needed or accepted.
5. Find the numeric **project number** in the project settings/dashboard. This is not the textual project ID.
6. Create an API key in the same project for Google Picker. Restrict its application usage to Websites, with appropriate allowed referrers (e.g. `https://YOURNAME.github.io/*` and `http://127.0.0.1:5173/*`); restrict its APIs to the Google Picker API. Review Google's current restriction instructions if the Picker reports a restriction error. All credentials must be from the same project.
7. Open SheetSQL's **API settings** dialog, paste the OAuth client ID, project number, and restricted browser API key, and save. Click **Authorize Google**. The only requested OAuth scope is `https://www.googleapis.com/auth/drive.file`.
8. Paste a spreadsheet's normal sharing URL and give it an alias such as `db1`. Click **Connect**. If the app has not been authorized for that file, the Picker will display the requested file for explicit selection. Only the exact selected file ID is accepted. The sharing URL does not need to be publicly accessible.

The API quota belongs to the registered Cloud project. The user must have the necessary Google Sheets access privileges, and protected ranges and organization policies remain in force. Authorization applies to the whole selected spreadsheet document, including its tabs, not individual tabs. Previously authorized files may remain authorized to the OAuth app; disconnecting from the workspace does not revoke that authorization. **Sign out** clears this application's local access token, not the Google account's permission grant. To revoke the grant, use your Google account's third-party connections settings.

### OAuth persistence

The API configuration, connected file IDs/aliases, per-table settings and current SQL text are stored in browser localStorage. Access tokens are kept in memory by default. The settings dialog offers an explicit **Remember unexpired OAuth access token** option, which also stores the bearer token and its expiration in localStorage. The app reuses it until expiration; it does not obtain or store refresh tokens or client secrets. Once expired, click Authorize Google again. Existing consent may be reused, so this does not necessarily mean signing into Google or accepting consent each time.

**Security:** an access token in localStorage is readable by JavaScript running on the same origin. GitHub Pages project URLs under one `username.github.io` host share an origin even when their path differs. Prefer a dedicated trusted origin (e.g. a custom domain) and leave token persistence off if that matters. Do not enter confidential service account credentials or OAuth client secrets. SQL text and connection metadata can also contain sensitive information. Spreadsheet data and undo snapshots are kept in memory, not persistently cached. The only externally loaded scripts are Google's Identity Services and API Loader/Picker. The application libraries are bundled by Vite. No analytics, telemetry, or application backend is included.

Official references:
- [Google browser token model](https://developers.google.com/identity/oauth2/web/guides/use-token-model)
- [Google Picker web integration](https://developers.google.com/workspace/drive/picker/guides/web-picker)
- [File-specific scopes](https://developers.google.com/workspace/drive/api/guides/api-specific-auth)
- [Sheets API batchUpdate](https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/batchUpdate)

## Basic operation

- Connect multiple spreadsheets, giving each a unique database alias. Up to 10 databases are supported in this version. A database may have multiple tabs.
- To add desktop Excel, start the .NET connector, choose **Excel bridge**, and request access. The connector runs in the Windows notification area; right-click its icon for status, the short-lived fallback pairing code, start-at-login control or Exit. Confirm the local Windows prompt only if it displays the expected browser origin, then select an open workbook, explicitly choose one or more worksheets to load and assign an alias. Unselected worksheets are not read or exposed to SQL or JavaScript. Excel worksheets are fresh query sources and can join Google Sheet tables. Writable workbooks accept previewed SQL UPDATE, INSERT, INSERT SELECT, logical DELETE and MySQL-style UPSERT statements, plus JavaScript assignments, insertions and logical deletions. Configure one or more unique-key fields in the schema before using UPSERT.
- Expand a tab in the explorer. **Use first row as column names** is per tab, enabled initially. When disabled, all grid columns are exposed as A, B, C, …, Z, AA, etc. In header mode, columns through the last populated column are exposed; blank header names are given column letters and duplicate/reserved names are disambiguated. Blank physical rows are not loaded as SQL records.
- Use the **…** button beside a table to configure its header row, first data row, template-row detector fields and repeating template-pattern size (two rows by default). On first setup, fields whose first-data-row cells are physically blank are selected automatically, while formula and populated fields are left unchecked; **Select all**, **Invert selection**, and **Deselect all** make large schemas manageable. Descriptor rows before the data area are excluded. When detector fields are configured, rows where every selected field is physically empty are omitted from SQL and JavaScript, including `COUNT(*)`; a formula returning an empty string is not physically empty. SQL and JavaScript inserts reuse those physical rows in worksheet order. When a SQL INSERT exhausts the pool, SheetSQL natively repeats the final configured template pattern below the existing content before writing values, preserving formulas, validation and ordinary cell formatting such as alternating colors. Large writes are automatically divided into safe batches after showing the estimated call count. An inserted record must populate at least one detector field so it does not remain hidden. The same SQL behavior applies to Google Sheets and Excel.
- Configured Excel tables use source-filtered reads for SQL SELECT, INSERT, INSERT SELECT and UPSERT after their schema coordinates have been cached. The bridge scans detector columns and transfers complete cells for active records. For inserts, it then hydrates only the number of reusable template slots required by the preview. Existing configurations cache the required schema information after one full read or after being saved again. UPDATE, DELETE and JavaScript retain the full snapshot path.
- Use the checkboxes next to column names to configure a unique/primary key (including composite keys) for a tab. This is a local configuration, not a new constraint inside Google Sheets.
- The explorer displays each header as `Column title [A1 column letter]`; clicking it inserts the exact quoted title. SQL column lookup tries an exact title, then treats consecutive spaces/tabs/line breaks as one space, then accepts a physical column letter such as `I` when no title matches. Exact titles win collisions. Use MySQL backticks around names containing spaces or special characters; use single quotes for string literals and doubled single quotes to escape a quote.
- Use the **+** control above the editor to open up to 12 query tabs. Each tab retains its editor text, SELECT result, sorting, pagination and column widths while the page remains open. Double-click a tab name to rename it. Query text and tab names persist across reloads; result data does not. Tab switching is temporarily locked while a query is running or a mutation preview awaits Commit/Cancel.
- Run one statement (or selected SQL text) with **Execute** or **Ctrl+Enter**. The app retrieves current data from every connected spreadsheet before execution and reports source, worksheet, range, record-processing and write-batch progress when those totals are available. No changes are written for SELECT or schema introspection. Query errors can be dismissed with the × button.
- SELECT results have sortable headers, draggable column widths, pagination (200 rows per page), direct page-number entry and TSV clipboard export. The sorting is local and does not reorder any Google Sheet.
- INSERT, UPDATE, DELETE and UPSERT show only a staged change preview (created/changed/deleted row counts and exact before/after cell values). All changes are accessible through the preview's previous/next controls or direct page-number entry. **Commit** writes them to the original spreadsheet. **Cancel** discards them without writing. A successful commit reports the number of changed/created/deleted records and cells written, rather than a SELECT result table.
- Each workbook and each tab has an Open link. Open the original Google spreadsheet in another browser window to observe committed changes.

## Example queries

```sql
SELECT db1.sheet2.columnC, db2.sheet1.columna
FROM db1.sheet2
LEFT JOIN db2.sheet1
    ON db1.sheet2.id = db2.sheet1.db1_id;
```

```sql
UPDATE inventory.`Water Service Inventory` AS a
INNER JOIN fieldwork.Inspections AS i
    ON a.Address = i.Address
SET a.ServiceMaterial = i.ServiceMaterial,
    a.CustomerMaterial = i.CustomerMaterial,
    a.InspectionDate = COALESCE(a.InspectionDate, i.InspectionDate);
```

An UPDATE JOIN fails if multiple source records match the same destination record. Deduplicate the source data before modifying the destination. Use an explicit condition such as `LOWER(TRIM(a.Address)) = LOWER(TRIM(i.Address))` if case/whitespace normalization is desired and confirmed safe. SQLite comparisons are not automatically MySQL's usual case-insensitive collation.

```sql
INSERT INTO db1.sheet2 (id, columnC)
VALUES (101, 'New value');
```

```sql
INSERT INTO db1.sheet2 (id, columnC)
SELECT id, columna FROM db2.sheet1;
```

```sql
-- Configure id as the key for db1.sheet2 first.
INSERT INTO db1.sheet2 (id, columnC)
VALUES (101, 'New value')
ON DUPLICATE KEY UPDATE columnC = VALUES(columnC);
```

```sql
DELETE FROM db1.sheet2 WHERE id = 101;
```

```sql
SHOW DATABASES;
SHOW TABLES FROM db1;
DESCRIBE db1.sheet2;
```

Execute each of the introspection statements separately.

## Write safety and undo

Google Sheets is the authoritative database. SQLite is a temporary execution engine, not a second source of truth.

1. Fetch grid data, including effective and user-entered values. Keep an internal mapping from SQLite row IDs to original physical spreadsheet row numbers.
2. Execute a supported statement locally. Compare the destination's rows before and after the query. No API writes have occurred at this point.
3. Show exactly what will be created, changed or deleted. Require explicit confirmation for every modifying statement, including statements without WHERE.
4. Immediately before commit, reload the connected documents. Reject the commit if the snapshot differs (including other cells, headers, sheet structure or calculated values). This is intentionally conservative; volatile formulas or unrelated edits may require re-execution.
5. Submit cell-level `updateCells` requests using the `userEnteredValue` field mask. Group contiguous ranges where possible and grow the row grid only when necessary for insertion. A write within the fixed 2 MB serialized-request safety limit uses one `spreadsheets.batchUpdate`. A larger write is divided into bounded requests only after an additional confirmation showing the approximate number of write API calls. Each request is atomic, but the complete multi-request operation is not; progress and any partial failure are reported explicitly.
6. Add successful commits to a last-in-first-out, in-memory undo journal. **Undo last commit** checks that the target sheet's raw contents still match the expected post-commit contents, then sends inverse cell updates to Google. It can undo multiple commits within the same browser session. Undo is lost on reload/sign-out and cannot be used if the destination sheet changed since the commit. If a write response is lost or ambiguous, inspect the real spreadsheet before retrying.

**DELETE intentionally performs logical row removal in v0.1.0.** It attempts to clear every entered value in the deleted record, including formulas, while leaving physical row positions, formatting and references unchanged. Computed array/spill results have no entered value in the individual cell, so they are not writable and may remain or repopulate from their owning formula; such a sheet is not a strictly flat table. Fully blank rows are subsequently excluded from SQL queries. A physical row deletion can alter other cells' formula references, formatting and spreadsheet structure, which cannot be reliably reconstructed with a simple inverse update. Undo restores the exact entered values and formulas that SheetSQL cleared. Undo of an insertion clears the inserted values and does not shrink any appended grid capacity. Native Google Sheets Ctrl+Z for REST API changes is not guaranteed; SheetSQL's undo is a compensating live API write. Google Sheets version history is a separate manual recovery option and may revert unrelated edits as well. Test on a copy and name a pre-change version in Google Sheets before valuable production merges.

**Formula protection and writes:** SELECT uses calculated values. Ordinary assignments cannot overwrite or clear formula cells. Use `formula('=B2*C2')` to write exact provider-native formula text, or explicit same-row placeholders such as `formula('={Quantity}*{Price}')`; only placeholder references are translated. Use `cell_value(79.9375)` or `cell_value(NULL)` to intentionally replace or clear an existing formula. Detected derived/array cells remain protected from assignment. DELETE is different: it explicitly clears every entered value in the selected record, including formulas, while computed spill-only cells may repopulate. Normal strings beginning with `=` stay literal. The field mask leaves untouched cells' formatting, notes and validation alone. This does not guarantee that dependent formulas will have unchanged calculated values after a deliberate write.

**Concurrency:** Google Sheets provides atomic application of each individual batch request, not SQL transaction isolation or a conditional compare-and-swap write on grid cells. An automatically batched large commit can partially succeed if a later API call fails. Another editor may also modify a document in the gap between validation and write. Avoid simultaneous editing of the affected sheets during a critical merge, and consider naming a Google Sheets version before a valuable large update. This application does not claim ACID transactions across workbooks. A modifying statement may read many databases but writes to exactly one destination table; multiple-target writes are not implemented.

## SQL compatibility

This is a documented **MySQL-oriented subset translated to SQLite**, not a full MySQL server. Supported and tested core syntax:

- SELECT, JOIN (including cross-database LEFT JOIN), WHERE, ORDER BY, LIMIT, aggregate functions, GROUP BY and ordinary SQLite-compatible subqueries.
- INSERT INTO … VALUES, INSERT INTO … SELECT.
- UPDATE … SET … WHERE; MySQL-style INNER JOIN UPDATE with one joined source; a single destination table.
- DELETE FROM … WHERE (logical deletion as described above).
- INSERT … ON DUPLICATE KEY UPDATE, including VALUES(column), when a non-null unique key is configured. Configured keys are enforced in the destination's local snapshot for modifying queries. Duplicate existing keys block the write. For SELECT, duplicates remain queryable for diagnosis.
- CASE, COALESCE, IFNULL, two-argument CONCAT and IF, ordinary SQLite string and numeric functions; not all MySQL-specific functions or their exact semantics.
- `formula_at(column)` returns a physical cell's underlying formula text and `has_formula(column)` returns 1 or 0 in SELECT statements. The argument must be one direct column reference; qualify it with a table alias when joins make the name ambiguous. Constants and computed array/spill results return NULL/0 because they do not own an individual formula.
- `formula(expression)` writes a formula in INSERT, UPDATE and UPSERT. Raw A1 references are preserved exactly; `{Column name}` placeholders become A1 references on the destination row. `{{` and `}}` emit literal braces, and braces inside double-quoted formula strings are untouched.
- `cell_value(value)` explicitly converts an existing formula cell to a scalar value or NULL. Ordinary assignments remain protected from accidental formula replacement.
- `_row` is a read-only SQL pseudo-column containing the current physical spreadsheet row number. Qualify it with a table alias in joins. It is a deterministic operation-time locator, not a permanent record ID: spreadsheet sorting or structural row insertion/deletion can change it, and a logically blank row may later be reused. A physical header named `_row` is disambiguated like other reserved names.
- JavaScript tabs expose `tables.alias.Sheet`, unambiguous `tables.Sheet` shortcuts, immutable `$columns` / `$alias` / `$name` table metadata, array rows with named column access, `$row`, `$get()` / `$set()`, `cellAt()`, `hasFormula()` and `formulaAt()`. Scripts populate `results` and optional `resultColumns`. Assignments to existing cells become previewed patches; `new Formula()` writes formulas and `new CellValue()` explicitly converts existing formulas. `table.$insert(objectOrArray)` stages a new record and `table.$delete(row)` stages a logical deletion. One destination table may be changed per run.
- SHOW DATABASES, SHOW TABLES, DESCRIBE.

Limitations: one statement at a time; no CREATE/ALTER/DROP, stored procedures, CTE-prefixed queries, MySQL multi-table UPDATE/DELETE, UPDATE LEFT JOIN, SQL transactions, RETURNING, or full MySQL type/coercion/collation/date semantics. The preview/commit/cancel workflow is the transaction-like interface. SQLite-supported SELECT syntax may differ from MySQL. SQL types are dynamic: source number cells are numbers, string cells are strings, booleans become 0/1, blank cells become NULL, and date-formatted numeric cells are Sheets serial numbers. Existing literal string IDs such as `001` are preserved. MySQL double-quoted string semantics and backslash escapes are not supported; use standard single-quoted strings. Quote identifiers with backticks. Qualify table references by database alias, especially if tab names repeat. Internal SQLite rowid names remain reserved; use the read-only `_row` pseudo-column instead.

## Performance and current limitations

Before a SQL execution, SheetSQL tokenizes the statement, validates its table references against the connected catalog and requests only referenced Google and Excel worksheets. The same scope is refreshed before a write commit. JavaScript remains intentionally broader and loads every enabled table because scripts may select tables dynamically. The Excel connector finds the first and last cells containing constants or formulas and ignores formatting-only expansion of Excel's `UsedRange`; the database explorer reports both ranges when they differ. Requested Excel content rectangles above the recommended 250,000-cell threshold require user confirmation and are read in chunks of at most 100,000 cells; a non-overridable 2,000,000-cell combined ceiling remains. Large or numerous documents, wide or sparse sheets, formula recalculation, multiple retained query-tab results and large preview sets may be slow or memory-intensive; SQL executes on the browser main thread in this version. The request counter shows attempted Sheets API calls for the current page session; local connector calls are not Google API calls. Future improvements include declared JavaScript table dependencies, a Web Worker, query cancellation, more complete SQL dialect translation, physical-row operation recovery, and more efficient snapshot fingerprints. No automatic retry of uncertain writes is implemented. This build is not yet load-tested against large production spreadsheets.

## Deploy to GitHub Pages

1. Create a GitHub repository and copy this directory's contents into its root (including hidden `.github/` files).
2. Commit to `main`. Run `npm install` locally first if possible and commit the generated `package-lock.json` for reproducible installs; the initial archive cannot include a verified lockfile because registry access was unavailable.
3. In the repository's **Settings → Pages → Build and deployment**, choose **GitHub Actions** as the source.
4. The included `.github/workflows/deploy.yml` installs dependencies, runs tests, builds the static output and deploys it. It is triggered on pushes to `main` or manually from Actions.
5. Add the actual deployed origin to your OAuth client's authorized JavaScript origins and restricted API-key referrers. Every user creates their own credentials. No credentials are embedded in the repository or GitHub Actions secrets.

If desired, replace `npm install` in the workflow with `npm ci` after committing a lockfile.

## Tests and suggested first live acceptance test

```sh
npm test
```

When dependencies are installed, the tests run using the actual sql.js WASM module. In a network-isolated Node 22 environment, the suite falls back to native Node SQLite for equivalent SQL/plan tests. The initial run passed 17 tests using that fallback; it did not validate the production bundle, browser rendering, OAuth, Picker, or actual Sheets network writes.

Create two throwaway Google spreadsheets:

- `inventory` / tab `Addresses`: columns `id`, `Address`, `Material`, `Unrelated`. Rows `(1, 'One Main', 'Unknown', 'keep')`, `(2, 'Two Main', 'Lead', 'keep')`, `(3, 'Three Main', blank, 'keep')`.
- `fieldwork` / tab `Inspections`: columns `id`, `Material`. Rows `(1, 'Copper')`, `(3, 'PVC')`.

Connect both; keep the first open in another window. Run:

```sql
SELECT a.id, a.Material AS old_material, i.Material AS new_material
FROM inventory.Addresses a
LEFT JOIN fieldwork.Inspections i ON a.id = i.id;
```

Confirm only the local results appear and no spreadsheet changes. Then run:

```sql
UPDATE inventory.Addresses a
JOIN fieldwork.Inspections i ON a.id = i.id
SET a.Material = i.Material;
```

Expected preview: 2 changed rows, exactly 2 changed cells. Click Cancel; confirm no changes. Run again and Commit; confirm rows 2 and 4 change in the original Google Sheet and every unrelated value remains intact. Click Undo last commit; verify that the two previous values are restored. Next test an INSERT, DELETE, headerless tab, and duplicate-source JOIN rejection. Before a separate commit test, edit a destination cell manually after preview; the application must refuse to commit the stale plan. Finally try a formula-containing row and verify that an unrelated UPDATE preserves the formula while a direct formula overwrite is rejected.

## Source layout

- `src/core.js`: SQL lexer/translation, snapshot models, SQL execution, change planning, batch request generation and undo conflict checking.
- `src/javascript.js`: JavaScript table/assignment API, result validation and disposable Worker orchestration.
- `src/js-worker.js`: isolated script execution entry point and captured console output.
- `src/google.js`: GIS OAuth, file Picker, Google Sheets requests.
- `src/excel.js`: loopback Excel connector transport, pairing, browser-tab session recovery, snapshots and validated writes.
- `src/main.js`: browser application, database explorer, editor, grid, preview/commit and session undo.
- `src/styles.css`: compact desktop-oriented interface.
- `docs/`: static user documentation included in the production build.
- `tests/core.test.js`: automated tests using mocked spreadsheet snapshots, with SQLite execution.
- `tests/excel.test.js`: Excel connector browser-client transport and session tests.

MIT license, proposed for this starter project. See `LICENSE`.
