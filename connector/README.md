# SheetSQL Excel Bridge

This directory contains the Windows bridge between SheetSQL and workbooks already open in desktop Excel. It targets `net10.0-windows` and C# 14. A .NET 10 SDK is preferred for development; a newer SDK can also build it when the .NET 10 targeting packs are installed.

The current checkpoint includes the .NET 10 loopback process, browser pairing/session validation, and read-only discovery of normal workbooks and worksheets already open in desktop Excel. It does **not** read cell values or formulas, expose workbooks as query sources, or write anything to Excel.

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

It binds only to `http://127.0.0.1:55443` and prints a five-minute, single-use pairing code. The process must be restarted to generate another pairing code.

Check the non-sensitive health response:

```powershell
Invoke-RestMethod http://127.0.0.1:55443/v1/health
```

While the connector is running, its printed one-time code can drive a live protocol smoke test. The bearer token remains in test-process memory and is not printed:

```powershell
dotnet run --project connector/tests/SheetSql.ExcelBridge.Tests -- --live 12345678
```

The pairing and session endpoints require an HTTP or HTTPS `Origin` header. Tokens are returned once, remain in memory, are restricted to the paired origin and expire after 12 hours or when the process stops. Do not put tokens in URLs or commit them to scripts.

For a real browser check, start Vite and the connector, open SheetSQL, choose **Excel bridge**, and enter the code printed by the connector. Once paired, **Refresh** lists open workbooks and their worksheets and permits an in-memory selection. The browser token is retained in that tab's `sessionStorage` so reloads can reconnect; it is discarded when the connector instance changes. Chrome or Edge may ask the user to allow loopback/local-network access for a deployed HTTPS origin. A developer-only browser harness is available at `connector/tests/browser-smoke.html#12345678`; the code stays in the URL fragment and the harness is not part of the production build.

## Publish

The intended portable build is a self-contained Windows x64 executable:

```powershell
dotnet publish connector/src/SheetSql.ExcelBridge -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

The output is under `connector/src/SheetSql.ExcelBridge/bin/Release/net10.0-windows/win-x64/publish/`. Do not commit `bin`, `obj` or published executables.

Self-contained publishing restores Microsoft's runtime and linker packs from the official NuGet.org source declared in `connector/NuGet.Config`. Ordinary framework-dependent builds use the locally installed .NET 10 targeting packs.

## Security boundary

Loopback is not an authentication mechanism. The bridge binds to the IPv4 loopback address only, limits request bodies, removes the Kestrel server header, requires a one-time pairing code and binds session credentials to the exact browser origin. Pairing locks after ten invalid attempts.

All Excel automation runs serially on one dedicated STA thread. Discovery combines Running Object Table file/application entries with native Excel top-level-window enumeration so separate Excel processes and unsaved workbooks can be found. API responses contain connector-generated opaque IDs, workbook/worksheet names, read-only state and visibility only. Filesystem paths, HWND values and COM monikers remain private. Excel may need to lose focus once before Office registers a newly opened object; use **Refresh** after switching back to the browser. Protected View is not claimed as supported by this checkpoint.

Plain HTTP on fixed `127.0.0.1:55443` is the selected transport. It passed real Microsoft Edge health, pairing and authenticated-session tests from both local Vite and the deployed GitHub Pages HTTPS origin. The deployed origin requires the browser's loopback-network permission; no local TLS certificate is required. The first build remains a console application, creates fresh in-memory pairing state on each launch, and publishes only `win-x64`.

The next checkpoint is read-only range snapshots through bulk `Value2` and `Formula2` access. No cell writes belong in that checkpoint.
