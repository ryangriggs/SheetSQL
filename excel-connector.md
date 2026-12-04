# SheetSQL Excel connector — architecture and resumption plan

**Status:** Checkpoints 1 through 4 and the first checkpoint 5 increment implemented on December 2, 2026.
**Pause point:** Protocol, browser transport, discovery, query snapshots and previewed SQL UPDATE/INSERT/INSERT SELECT/UPSERT writes are complete and live-tested, including formulas, application undo and stale destination-row rejection. Logical SQL DELETE is committed with blank-field guards and awaits explicit live acceptance testing. UPSERT is accepted with configured-key routing, mixed update/insert previews and new-row guards. JavaScript assignments, insertions and logical deletions use the same Excel preview/commit/undo path and are live-tested. The connector-owned local approval prompt is implemented with two-minute origin-bound polling and a pairing-code fallback, and awaits live acceptance. Excel edit mode correctly returns a temporary unavailable/busy error until the user commits or cancels the in-progress cell edit. A read-only virtual `_row` column was discussed and explicitly deferred.
**Repository baseline before this document:** clean working tree at `c56199a` (`JS insert and delete`).

## 1. Goal

Add live SQL and JavaScript access to workbooks already open in desktop Microsoft Excel. Excel tables must participate alongside Google Sheets sources in the existing `tables` collection and temporary SQL database model. Reads return current calculated values and formula metadata. Previewed writes update the open workbook itself, use the existing stale-data validation and application undo principles.

This is not an `.xlsx` file importer, an Office.js task-pane add-in, a VSTO add-in or a process that opens a second hidden copy of the user's workbook. The bridge must attach to a running Excel instance and let the user select the intended open workbook.

## 2. Decisions already made

- Language/runtime: C# on .NET 10 LTS.
- Deliverable: self-contained, single-file `win-x64` executable.
- Primary OS support: Windows 11 and Microsoft-supported Windows 10 Enterprise/LTSC releases.
- Windows 7 and Windows 8.1: not supported. A separate legacy connector could be designed later, but it must not constrain this implementation.
- Excel integration: Windows COM automation against running Excel, not Office.js and not Node.js/winax.
- Local endpoint: loopback only, tentatively `127.0.0.1:55443`; never bind `0.0.0.0`, a LAN interface or a public interface.
- Excel access: serialize every COM operation through one dedicated STA thread. Web-request threads must never manipulate Excel COM objects directly.
- Formula/value behavior: read calculated values through `Value2` and formulas through `Formula2` where supported. Provider-neutral cells remain `blank`, `value`, `formula` or `computed`. Writes deliberately choose a value or formula interface rather than inserting formula text as a literal.
- Reuse the browser application's existing local SQL/JavaScript engine, preview, formula placeholders, stale-plan rejection and undo journal. Do not move query execution into the connector.

## 3. Development prerequisites

Install Visual Studio 2026 Community with:

- `.NET desktop development` workload;
- `ASP.NET and web development` workload;
- .NET 10 SDK;
- current Windows SDK; and
- NuGet package manager (normally included).

Desktop Microsoft Excel must be installed for live integration tests. VSTO, Office add-in templates, IIS, SQL Server and C++ build tools are not required for the planned connector.

Before checkpoint 1, the `dotnet` host existed but no SDK was installed. Visual Studio installation subsequently provided SDK 11.0.100 plus .NET 10.0.15 runtime and targeting packs. The solution successfully builds as `net10.0-windows` with C# 14 using those packs. A .NET 10 SDK remains the preferred CI/release toolchain; a newer SDK does not change the connector's target runtime. Verify an environment with:

```powershell
dotnet --version
dotnet --list-sdks
```

The machine must have the .NET 10 runtime and targeting packs. CI explicitly uses a current `10.0.x` SDK.

## 4. Process and COM architecture

The executable will contain two deliberately separated subsystems:

1. A minimal ASP.NET Core/Kestrel loopback API handles JSON, authentication, CORS, request limits and cancellation.
2. An Excel automation service owns a dedicated STA thread and queues all COM work onto that thread. It discovers Excel through the Windows Running Object Table (ROT), enumerates open workbooks, reads ranges and applies validated changes.

The connector must account for multiple Excel processes. A simple `Excel.Application` active-object lookup may attach to an unintended instance. Workbook discovery should enumerate ROT/monikers and return opaque connector-generated workbook IDs. The browser selects an explicit workbook; API clients must not send arbitrary filesystem paths or COM monikers back as authority.

Opaque workbook and worksheet IDs belong to one connector process. After fresh approval of a restarted connector, discovery conservatively rebinds saved aliases and table options when the workbook name and selected worksheet names have exactly one match. Missing or duplicate matches remain untouched and are reported to the user.

Release COM references deterministically and avoid retaining short-lived `Range`, `Worksheet` or enumeration objects. Connector shutdown must release its references without closing Excel. COM calls can block while Excel is busy or showing a modal dialog, so operations need cancellation/timeout reporting without unsafe thread termination.

## 5. Draft browser protocol

The protocol will be versioned under `/v1`. This is a draft to validate with a minimal spike before freezing names or payloads.

| Method | Route | Purpose |
|---|---|---|
| `GET` | `/v1/health` | Connector/protocol version and availability; no workbook data |
| `POST` | `/v1/pair` | Exchange a locally displayed one-time code for a session credential and pin the browser origin |
| `GET` | `/v1/workbooks` | Enumerate open workbook choices using opaque IDs |
| `GET` | `/v1/workbooks/{id}/snapshot?worksheetId=…` | Read complete snapshots for only the explicitly requested worksheets |
| `POST` | `/v1/workbooks/{id}/snapshot` | Read configured detector columns plus complete active rows for source-filtered SQL SELECT |
| `POST` | `/v1/workbooks/{id}/validate` | Re-read relevant cells and reject a stale proposed changeset |
| `POST` | `/v1/workbooks/{id}/apply` | Validate and apply one bounded changeset without saving |

Every response should include a protocol version and structured error code. Snapshot and write DTOs should use the same provider-neutral concepts as Google Sheets while keeping Excel-specific raw values private to the provider adapter. Payload size, cell count, request duration and concurrent-operation limits must be explicit.

The `apply` operation must be idempotency-aware. Never automatically retry after an uncertain COM outcome. On an uncertain response, tell the user to inspect Excel and refresh, just as the Google provider does after an uncertain network write.

## 6. Security requirements

A loopback listener is still reachable by arbitrary web pages and local processes. Binding to loopback is necessary but insufficient.

- Bind explicitly to `127.0.0.1`, not `localhost`, all interfaces or a hostname resolved from user input.
- Require a high-entropy session credential for every endpoint that exposes workbook names/data or permits writes.
- Pair through a short-lived, single-use code displayed by the local connector. A successful pair pins the exact browser `Origin` to the credential.
- Use an explicit CORS allowlist. Never use wildcard origin, especially with credentials.
- Validate the `Origin` header independently of CORS because non-browser clients are not constrained by CORS.
- Rate-limit pairing and authentication failures; cap headers, JSON bodies, result cells and write cells.
- Never accept a client-supplied filesystem path, ProgID, COM moniker or formula target outside the selected opaque workbook/worksheet/cell coordinates.
- Keep access tokens out of URLs, logs and exception text. Use an authorization header after pairing.
- Generate a new connector instance identifier and pairing secret at startup. Decide separately whether long-lived paired credentials are stored with Windows DPAPI or require re-pairing each launch.
- Do not expose an endpoint that runs VBA, arbitrary COM members, arbitrary JavaScript, shell commands or file operations.

Before committing to plain HTTP, run an actual browser spike from both the local Vite origin and the deployed HTTPS origin. Confirm current Chrome/Edge mixed-content, Private Network Access, preflight and loopback behavior. If reliable browser access requires HTTPS, choose a deliberate certificate installation/trust strategy rather than disabling browser security. This transport question is the first unresolved technical risk.

## 7. Data and write semantics

- A workbook is a database alias; a worksheet is a table; a selected rectangular used range supplies columns and rows under the same header/no-header setting used for Google Sheets.
- Preserve Excel `Value2` scalar fidelity: strings, finite numbers, booleans, errors and blanks. Dates remain numeric Excel serials; report the workbook's 1900/1904 date system.
- Read formulas separately from calculated values. Prefer `Formula2`; document a compatibility fallback if an installed Excel version lacks it.
- Detect dynamic-array/spill ownership where Excel exposes it and protect derived spill cells from direct writes.
- Use bulk two-dimensional SAFEARRAY range reads/writes where safe; do not issue a COM call per cell for large sheets.
- Changesets contain exact workbook, worksheet, row and column coordinates plus before/after typed values. Re-read all relevant cells immediately before applying.
- Apply values and formulas through the appropriate Excel property. Preserve unrelated formatting, validation, notes, formulas and cells.
- JavaScript/SQL logical deletion clears selected row values without physically shifting rows, matching current Google behavior.
- Application undo is a compensating write after verifying the expected post-commit state. Excel's native Undo stack may be cleared or otherwise affected by automation; do not promise integration with Ctrl+Z.

## 8. Incremental implementation checkpoints

Each checkpoint should be committed and pushed separately, following the existing project workflow.

1. **Protocol and process skeleton — complete:** .NET 10 solution, IPv4-loopback-only Kestrel host, versioned health endpoint, connector-owned Allow/Deny approval with two-minute exact-origin-bound polling, optional five-minute single-use code fallback, exact-origin-bound in-memory sessions, bounded requests, structured errors, tests, Windows CI and build/publish instructions.
2. **Transport/browser spike — complete:** browser diagnostic/client, per-tab session recovery, CORS corrections, explicit loopback address-space requests and real Edge tests from local Vite and deployed GitHub Pages HTTPS. Plain loopback HTTP was retained; deployed HTTPS prompts for loopback-network permission.
3. **Excel discovery — complete:** dedicated serialized STA dispatcher, ROT plus native Excel-window enumeration, opaque/stable instance/workbook/worksheet IDs, authenticated listing, browser selection, DTO/STA tests and a live Windows endpoint smoke test. No cell access or writes.
4. **Read snapshots — complete, with sparse SELECT extension awaiting live acceptance:** authenticated opaque-ID snapshot routes require explicit worksheet IDs and use chunked `Value2`/`Formula2` reads with `Formula` fallback, formula/computed spill metadata, 1900/1904 date system and physical coordinates. Unselected worksheets are not read. SQL pre-scan requests only referenced enabled worksheets. For configured Excel SELECT and INSERT/UPSERT tables, the POST route scans detector columns and reads full-width cells for active row runs; insert previews request only the required number of reusable template slots. Full snapshots remain in use for UPDATE, DELETE and JavaScript. The recommended transferred-cell threshold is 250,000 cells and requires explicit user approval to exceed; the combined hard ceiling is 2,000,000 cells and each COM chunk is at most 100,000 cells.
5. **Previewed writes — SQL UPDATE/INSERT/UPSERT and JavaScript assignment/insert/delete live-tested; logical SQL DELETE committed:** values and formulas, exact-cell changesets, browser refresh plus connector-side stale validation, 10,000-cell/2 MB bounded apply and application undo. SQL inserts, including new UPSERT records, lazily hydrate and reuse only the required configured template slots before appending. JavaScript inserts currently use full snapshots. Omitted formulas and preset cells are preserved and guarded at commit; ordinary appended rows guard otherwise-unwritten fields as blank. Logical deletion clears values without shifting rows and protects formula/computed rows. UPSERT routes configured-key conflicts to exact-cell updates. JavaScript writes reuse the same provider-neutral plans and connector apply route.
6. **Hardening and packaging:** multiple Excel processes, busy/modal Excel, workbook closure/rename, timeouts, large ranges, crash recovery, signing/installer or portable distribution, end-user docs and disposable-workbook acceptance tests.

## 9. Exact resumption checklist

1. Confirm the .NET solution, connector test executable, browser tests and production build pass.
2. Restart the connector and reconnect the browser because protocol/source changes are not loaded into an already running process.
3. Live-test logical DELETE, formula/computed-row rejection, stale blank-field rejection and SheetSQL undo against a disposable workbook.
4. Live-test local approval, denial, fallback-code pairing and session recovery from the deployed origin.
5. Commit/push the local approval increment after acceptance testing.
6. Never test writes against a valuable workbook. Use a disposable workbook containing values, formulas, dates, blanks and a dynamic-array spill.

## 10. Product choices

Checkpoint 2 settles the first-release transport choices:

- run as a Windows notification-area application with status, fallback-code copy, current-user start-at-login and Exit commands;
- create fresh in-memory pairing/session state on every connector launch; do not add DPAPI persistence yet;
- use plain HTTP on explicit IPv4 loopback, relying on the browser's loopback-network permission for public HTTPS origins;
- keep port `55443` fixed for the first protocol version; and
- publish `win-x64` only initially.

Checkpoint 4 exposes the bounding rectangle containing actual constants or formulas. Excel's native Find operation determines those bounds before bulk reading, so formatting-only expansion of `UsedRange` is ignored while both ranges remain available as diagnostics. Multiple unrelated populated regions still become one sparse bounding rectangle. `Formula2` is preferred and `Formula` is the compatibility fallback. Dynamic spill results are marked computed where `HasSpill`/`SpillParent` are available; legacy array formulas require additional write-time hardening. The exact minimum supported desktop Excel version remains open.
