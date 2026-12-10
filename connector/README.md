# SheetSQL Excel Bridge

This directory contains the Windows bridge between SheetSQL and workbooks already open in desktop Excel. It targets `net10.0-windows` and C# 14. A .NET 10 SDK is preferred for development; a newer SDK can also build it when the .NET 10 targeting packs are installed.

The current checkpoint includes secure browser pairing, discovery, bounded bulk `Value2`/`Formula2` snapshots, source-filtered SELECT reads for configured template tables, SQL/JavaScript query integration and previewed SQL and JavaScript writes for normal workbooks already open in desktop Excel. Writes merge contiguous coordinates into rectangular COM ranges, bulk-read `Formula2`/`Value2` for stale-data validation, then bulk-apply compatible value, formula, literal-string or clear ranges. Inserts, deletes and new UPSERT rows additionally guard unwritten destination cells against concurrent row edits.

## Build and test

From the repository root:

```powershell
dotnet build connector/SheetSql.ExcelBridge.sln
dotnet run --project connector/tests/SheetSql.ExcelBridge.Tests
```

Run the development connector:

```powershell
dotnet run --project connector/src/SheetSql.ExcelBridge
```

It binds only to `http://127.0.0.1:55443` and runs as a Windows notification-area application with the SheetSQL spreadsheet/database icon. A browser connection request opens a connector-owned Windows Allow/Deny prompt showing the exact requesting origin. Each approved request creates an independent origin-bound session, so refreshed pages, additional tabs and other approved origins can connect without restarting the process. The tray menu shows status and active-session count, copies the five-minute single-use fallback code, toggles current-user start-at-login and exits the bridge.

Check the non-sensitive health response:

```powershell
Invoke-RestMethod http://127.0.0.1:55443/v1/health
```

While the connector is running, its printed one-time code can drive a live protocol smoke test. The bearer token remains in test-process memory and is not printed:

```powershell
dotnet run --project connector/tests/SheetSql.ExcelBridge.Tests -- --live 12345678
```

The approval, fallback-pairing and session endpoints require an HTTP or HTTPS `Origin` header. Approval request IDs expire after two minutes and are restricted to the initiating origin. Tokens are returned only after local approval (or a valid fallback code), remain in memory, are restricted to the paired origin and expire after 12 hours or when the process stops. Do not put tokens in URLs or commit them to scripts.

For a real browser check, start Vite and the connector, open SheetSQL, choose **Excel bridge**, request access and approve the local prompt after verifying its origin. Once paired, select a workbook, explicitly select one or more worksheets and assign a database alias. The browser passes only those opaque worksheet IDs to the snapshot endpoint; unselected worksheets are not opened or read. SQL and JavaScript reads use a fresh targeted snapshot on every execution. SQL UPDATE, INSERT, INSERT SELECT, logical DELETE and MySQL-style UPSERT writes, plus JavaScript assignments, insertions and logical deletions, require preview and confirmation for writable workbooks. The browser token is retained in that tab's `sessionStorage` so page reloads reconnect to the same connector; it is discarded when the connector instance changes. After approving a restarted connector, saved aliases are rebound by workbook name and selected worksheet names only when discovery has one unambiguous match. Chrome or Edge may ask the user to allow loopback/local-network access for a deployed HTTPS origin. A developer-only fallback-code harness is available at `connector/tests/browser-smoke.html#12345678`; the code stays in the URL fragment and the harness is not part of the production build.

## Publish

The intended portable build is a self-contained Windows x64 executable:

```powershell
dotnet publish connector/src/SheetSql.ExcelBridge -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

The output is under `connector/src/SheetSql.ExcelBridge/bin/Release/net10.0-windows/win-x64/publish/`. Do not commit `bin`, `obj` or published executables.

Development workflow: the bridge executable must be stopped before publishing. If the standard publish executable is locked, stop and ask the tester to close the running bridge; do not publish an alternate copy or use a second output directory, because multiple executables make it unclear which bridge version is running.

Self-contained publishing restores Microsoft's runtime and linker packs from the official NuGet.org source declared in `connector/NuGet.Config`. Ordinary framework-dependent builds use the locally installed .NET 10 targeting packs.

## Security boundary

Loopback is not an authentication mechanism. The bridge binds to the IPv4 loopback address only, limits request bodies, removes the Kestrel server header, requires explicit approval in a connector-owned local prompt and binds request IDs and session credentials to the exact browser origin. Only one approval prompt may be active at a time, but any number of requests may be approved sequentially; each request expires after two minutes, and denial returns no token. The fallback code remains single-use and locks after ten invalid attempts.

All Excel automation runs serially on one dedicated STA thread. Discovery combines Running Object Table file/application entries with native Excel top-level-window enumeration so separate Excel processes and unsaved workbooks can be found. API requests use connector-generated opaque IDs; filesystem paths, HWND values and COM monikers remain private. Snapshot endpoints use Excel's native Find operation to bound constants and formulas before reading `Value2` and `Formula2`; formatting-only expansion of `UsedRange` is ignored but reported as diagnostic metadata. A configured sparse SELECT scans detector columns, then reads complete cells only for contiguous active-row runs. Reads are divided into chunks of at most 100,000 cells. Reads above the recommended 250,000 transferred cells require an explicit browser retry with `allowLarge=true`; the combined hard ceiling is 2,000,000 cells. Snapshots report the workbook's 1900/1904 date system, fall back to `Formula` when necessary, and mark dynamic spill results computed where Excel exposes spill metadata. The authenticated apply endpoint accepts at most 10,000 typed changed/guarded cells per request, rejects duplicate or invalid coordinates, checks workbook and worksheet identity, refuses read-only workbooks and validates all expected values before beginning the write. The browser batches larger commits. An apply request may repeat a configured multi-row pattern into a blank destination using Excel's native whole-row copy before writing values; undo clears rows created by that expansion. Request bodies are limited to 2 MB. Excel may need to lose focus once before Office registers a newly opened object; use **Refresh** after switching back to the browser. Protected View is not supported.

Plain HTTP on fixed `127.0.0.1:55443` is the selected transport. It passed real Microsoft Edge health, fallback pairing and authenticated-session tests from both local Vite and the deployed GitHub Pages HTTPS origin; the new local approval prompt awaits live acceptance. The deployed origin requires the browser's loopback-network permission; no local TLS certificate is required. The bridge is a Windows notification-area application, creates fresh in-memory approval/session state on each launch, and publishes only `win-x64`.

The current write checkpoint supports SQL UPDATE, INSERT, INSERT SELECT, logical DELETE and UPSERT plus JavaScript assignments, insertions and logical deletions, formulas, exact-cell/row-blank stale validation, bounded apply, no-save behavior and application undo. JavaScript Excel writes await live acceptance testing. Do not test writes against valuable workbooks.
