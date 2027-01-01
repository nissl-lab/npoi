---
applyTo: "**/*.cs,**/*.csproj,**/*.props,**/*.targets"
---

# NPOI .NET/C# instructions

- Treat NPOI as a mature Apache POI port: preserve public API/source/binary compatibility, serialized format behavior, and interoperability. Check relevant Apache POI version, source, and Java-to-.NET differences when porting behavior.
- Support all library targets: `net472`, `netstandard2.0`, `netstandard2.1`, `net8.0`, `net10.0`. Use the .NET 10 SDK for full builds; avoid APIs unavailable on older targets.
- Follow `.editorconfig`: 4-space indentation, explicit local types, nearby nullable conventions, XML docs for public APIs, comments only for non-obvious logic. Preserve existing encoding/line endings; no unrelated formatting.
- Use `NPOI.SS.UserModel` interfaces for format-neutral behavior; examine both HSSF (`main/`) and XSSF (`ooxml/`) when shared behavior changes. SXSSF is a streaming wrapper and needs memory-conscious code.
- Keep OOXML schema mapping types in `OpenXmlFormats/` data-only; do not hand-edit generated schema classes without following the generation process. Shared OPC ZIP packaging belongs in `openxml4Net/`; legacy formats live in `scratchpad/`.
- Respect caller streams, XML/ZIP security, malformed inputs, round-trip fidelity, and streaming memory limits. Validate new dependencies against all target frameworks, licenses, and security advisories.
- Versions are centralized in `Directory.Packages.props`, except `build/_build.csproj`; root `Directory.Build.props` treats warnings as errors. Do not bypass audits by suppressing warnings.
- Preserve upstream licensing and attribution. No breaking API changes, large refactors, or dependency migrations without maintainer approval.
