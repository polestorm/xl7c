# CLAUDE.md

## Project Overview

**xl7c** - Console Excel analysis tool. Reads Excel/CSV files, imports them into SQLite, proposes JOINs, and exports results.

**Language**: Delphi 13 (Object Pascal)
**Platform**: Windows (Win32)
**Database**: SQLite via mORMot2

## Building

```bash
compile.bat
```

Output: `bin\xl7c.exe`. Zero hints/warnings policy.

## Third-Party Libraries

Located at `%USERPROFILE%\Documents\Projects\common\`:

| Library | Purpose | License |
|---------|---------|---------|
| OExport v2.38 | Excel/CSV read/write | Commercial |
| OXml | XML library (required by OExport) | Commercial |
| mORMot2 | SQLite database engine | Open Source (MPL/LGPL) |

## Source Structure

```
source/
  Core/    - Region detection, join analysis, project management
  Data/    - SQLite import, join execution, CSV/XLSX export
  Excel/   - File reading (OExport provider, COM provider)
  Utils/   - Logging, file operations, date parsing
  xl7c.dpr - Main console program
  XL7.Console.XlsxWriter.pas - OExport-based XLSX writer
```

## Coding Conventions

- **Encoding**: UTF-8
- **Indentation**: 2 spaces
- **Naming**: CamelCase (`TClassName`, `MethodName`, `variableName`)
- **Parameters**: `A` prefix (`AFileName`, `ACount`)
- **Priorities**: Speed > Readability > Code length
- **Zero hints/warnings**: Mandatory

### TStringHelper Methods (mORMot2 compatibility)

When mORMot2 units are in scope, use TStringHelper to avoid RawUtf8 conflicts:
- Use `s.Trim` instead of `Trim(s)`
- Use `s.QuotedString('"')` instead of `AnsiQuotedStr(s, '"')`

## Testing

```bash
cd tests
run_all_tests.bat
```

Runs 7 scenarios against `testdata/`, outputs to `tests/output/` for visual inspection.
