# AGENTS.md

## Project overview

ExcelMapper (`Ganss.Excel`) is an MIT-licensed C# library that maps Excel workbooks to and from .NET objects using NPOI. It supports `.xlsx` (XSSF) and `.xls` (HSSF). Keep library changes compatible with both `netstandard2.0` and `net462`.

## Build and test

Use the .NET 10 SDK configured in `.github/workflows/build.yml`. The NUnit test project targets `net10.0`. For code changes, build and run the test suite from the repository root.

```sh
dotnet build ExcelMapper.sln --configuration Release
dotnet test ExcelMapper.Tests/ExcelMapper.Tests.csproj --configuration Release --no-build
```

## Architecture

- `ExcelMapper/ExcelMapper.cs` contains `Fetch`, `FetchAsync`, `Save`, `SaveAsync`, `AddMapping`, and `Ignore`.
- `ExcelMapper/TypeMapper.cs` and `ExcelMapper/TypeMapperFactory.cs` manage type mapping and caching. `ExcelMapper/ColumnInfo.cs` handles column metadata and value conversion.
- `ExcelMapper/Attributes/` contains declarative mapping attributes such as `[Column]`, `[Ignore]`, `[FormulaResult]`, `[DataFormat]`, and `[Json]`.
- Most mapping tests live in `ExcelMapper.Tests/Tests.cs`. Workbook fixtures are under `ExcelMapper.Tests/xlsx/`, including `ProductsLegacy.xls`.
- `README.md` documents usage, mapping options, and public API examples.

## Coding conventions

- Preserve public signatures and default mapping behavior unless the task explicitly calls for a breaking change. Mapping supports conventions, attributes, and fluent configuration. Public column indexes are one-based, while row settings such as `HeaderRowNumber` are zero-based.
- Keep synchronous and asynchronous behavior consistent where both APIs expose the same operation. Preserve existing overloads when extending either API.
- Reuse existing mapping and conversion code. Keep dependency additions minimal and compatible with both library targets.
- Follow the surrounding C# style and use four-space indentation.

## Review checklist

- [ ] For code changes, run the Release build and NUnit suite.
- [ ] Add or update focused tests for new or corrected behavior. For shared cell read/write changes, cover both `.xlsx` and `.xls`. Check both `Fetch` and `Save` when both are affected. Reuse existing fixtures where practical.
- [ ] Add or update XML documentation for public API changes. Update `README.md` when public usage, attributes, or configuration options change.
