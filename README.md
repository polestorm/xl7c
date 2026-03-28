# xl7c

Console tool that reads Excel/CSV files, imports them into SQLite, automatically detects table relationships, and exports JOIN results as new Excel files.

## What it does

1. **Reads** Excel (.xlsx) and CSV files using OExport library (no Excel installation needed)
2. **Detects** data tables (regions) automatically within each file/worksheet
3. **Imports** detected regions into SQLite databases
4. **Analyzes** column names and data patterns to propose JOINs between tables
5. **Executes** accepted joins and **exports** results as XLSX or CSV

## Usage

```
xl7c <file1.xlsx> [file2.xlsx ...] [options]
xl7c <directory> [options]

Options:
  -o <folder>    Output folder (default: <input_dir>\xl7c_output\)
  -t <threshold> Confidence threshold for auto-accept (0.0-1.0, default: 0.7)
  --auto         Non-interactive: accept all proposals above threshold
  --csv          Export results as CSV files instead of XLSX
  --help         Show help
```

### Examples

```bash
# Interactive mode: review and select join proposals
xl7c Sales.xlsx Customers.xlsx

# Process all files in a folder, auto-accept high-confidence joins
xl7c "C:\Data\Reports" -t 0.8 --auto

# Export results as CSV
xl7c orders.csv products.csv --csv -o results
```

### Interactive mode

When run without `--auto`, xl7c displays proposed joins and lets you choose:

```
=== Join Proposals (2 found) ===
 #   Conf  Type       Left                    Right                   On
---  ----  ---------  ----------------------  ----------------------  --------------------
 1   0.89  JOIN       Orders::Worksheet 1     Customers::Worksheet 1  CustomerID = CustomerID
 2   0.89  JOIN       Orders::Worksheet 1     Products::Worksheet 1   ProductID = ProductID

Accept proposals:
  numbers (1 3)  - accept specific proposals
  a              - accept all
  >0.8           - accept all with confidence >= 0.8
  q              - quit without exporting
Your choice:
```

## Building from source

### Requirements

- **Delphi 13** (RAD Studio) with Win32 compiler
- **OExport v2.38** (commercial) - Excel/CSV read/write without Excel installed ([kluug.net](https://www.kluug.net))
- **OXml** (commercial) - Fast XML library, required by OExport ([kluug.net](https://www.kluug.net))
- **mORMot2** (open source) - SQLite database engine ([github.com/synopse/mORMot2](https://github.com/synopse/mORMot2))

### Setup

Third-party libraries should be placed in a sibling `common\` folder:

```
Projects\
  xl7c\        (this repo)
  common\
    OExport\units\
    OXml\units_base\
    OXml\units_xml\
    mORMot2\src\core\
    mORMot2\src\db\
    mORMot2\src\lib\
    mORMot2\src\crypt\
    mORMot2\static\delphi\
```

### Compile

```bash
compile.bat
```

Produces `bin\xl7c.exe`. Zero hints/warnings policy.

### Run tests

```bash
cd tests
run_all_tests.bat
```

Runs 7 test scenarios against sample data, produces XLSX/CSV output in `tests\output\` for visual inspection.

## How it works

### Region detection

xl7c scans each worksheet for rectangular data regions surrounded by empty cells. It detects headers, titles, and data boundaries automatically. No manual range selection needed.

### Join analysis

The analyzer proposes joins based on:
- **Exact column name matching** (e.g., `CustomerID` = `CustomerID`) - highest confidence
- **Fuzzy name matching** using Levenshtein distance (e.g., `Cust_ID` ~ `CustomerID`)
- **Data pattern analysis** - cardinality, value overlap, uniqueness detection
- **Table similarity** - detects MERGE, COMPARE, UNION operations for identical schemas

### Architecture

```
source/
  Core/    - Business logic (region detection, join analysis, project management)
  Data/    - SQLite operations (import, join execution, result export)
  Excel/   - File reading via OExport (strategy pattern: COM or OExport provider)
  Utils/   - Generic utilities (logging, file ops, date parsing)
  xl7c.dpr - Console application entry point
```

## License

Apache License 2.0. See [LICENSE](LICENSE).

Note: This project requires commercial third-party libraries (OExport, OXml) to compile. You must obtain your own licenses from [kluug.net](https://www.kluug.net).
