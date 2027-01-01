---
applyTo: "testcases/**/*.cs"
---

# NPOI test instructions

- Tests live in `testcases/` (not `tests/`) and mirror source modules; fixtures belong in `testcases/test-data/`. Follow existing test patterns and `test.runsettings` / `testcases/Directory.Build.props`.
- Add regression tests for behavior changes, preferably reproducing a bug before fixing it. Exercise `IWorkbook` / factory APIs and both HSSF (`.xls`) and XSSF (`.xlsx`) where shared contracts are affected; include SXSSF for streaming behavior.
- Cover document/workbook round trips, malformed or hostile XML/ZIP inputs, unsupported edge cases, encoding, large-file memory and stream ownership when relevant. Do not weaken, skip, or remove tests merely to make them pass.
- Build: `dotnet build solution/NPOI.Core.sln`. On Linux: `dotnet test solution/NPOI.Core.Test.sln -f net10.0`. On configured Windows: `dotnet test solution/NPOI.Core.Test.sln` for `net472` and `net10.0`.
- Run focused tests before full tests where practical; report exact commands, environments, outcomes and unrun checks. A single target or `continue-on-error` CI job does not establish full success.
