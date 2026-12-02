# SheetSQL Excel Bridge

This directory contains the planned Windows bridge between SheetSQL and workbooks already open in desktop Excel. It targets `net10.0` and C# 14. A .NET 10 SDK is preferred for development; a newer SDK can also build it when the .NET 10 targeting packs are installed.

The current checkpoint is intentionally limited to a .NET 10 loopback process, protocol health response, one-time origin-bound pairing and in-memory session validation. It does **not** attach to Excel, enumerate workbooks, read cells or write cells.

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

## Publish

The intended portable build is a self-contained Windows x64 executable:

```powershell
dotnet publish connector/src/SheetSql.ExcelBridge -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

The output is under `connector/src/SheetSql.ExcelBridge/bin/Release/net10.0/win-x64/publish/`. Do not commit `bin`, `obj` or published executables.

Self-contained publishing restores Microsoft's runtime and linker packs from the official NuGet.org source declared in `connector/NuGet.Config`. Ordinary framework-dependent builds use the locally installed .NET 10 targeting packs.

## Security boundary

Loopback is not an authentication mechanism. The bridge binds to the IPv4 loopback address only, limits request bodies, removes the Kestrel server header, requires a one-time pairing code and binds session credentials to the exact browser origin. Pairing locks after ten invalid attempts.

The next checkpoint is a real browser transport test from local Vite and deployed HTTPS SheetSQL origins. Plain HTTP remains provisional until Chrome and Edge behavior is verified. No Excel COM API should be added before that transport decision.
