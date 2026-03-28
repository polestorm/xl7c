# Compound Foreign Key Test Data

## Purpose
Tests automatic detection and grouping of compound (multi-column) foreign keys in XL7's join analysis system.

## Test Files

### Orders.csv
- **Rows**: 6 data rows + 1 header
- **Compound PK**: (OrderID, LineNumber)
- **Columns**: OrderID, LineNumber, CustomerID, OrderDate, Status
- **Purpose**: Master order table with compound primary key

### OrderLines.csv
- **Rows**: 6 data rows + 1 header
- **Compound FK**: (OrderID, LineNumber) → Orders
- **Columns**: OrderID, LineNumber, ProductID, Quantity, Price
- **Purpose**: Order line details referencing Orders via compound key

### OrderPayments.csv
- **Rows**: 5 data rows + 1 header
- **Compound FK**: (OrderID, LineNumber) → Orders
- **Columns**: OrderID, LineNumber, PaymentDate, Amount
- **Purpose**: Payment records referencing Orders via compound key

## Expected Behavior

When processed by XL7's join analyzer, the system should automatically detect **3 compound join groups**:

### Group 1: Orders ↔ OrderLines
- **Column Pairs**:
  - OrderID → OrderID (Exact match, 95% confidence)
  - LineNumber → LineNumber (Exact match, 95% confidence)
- **Average Confidence**: 95%
- **Match Type**: ExactName
- **UI Display**: Hierarchical tree with 2 child nodes

### Group 2: Orders ↔ OrderPayments
- **Column Pairs**:
  - OrderID → OrderID (Exact match, 95% confidence)
  - LineNumber → LineNumber (Exact match, 95% confidence)
- **Average Confidence**: 95%
- **Match Type**: ExactName
- **UI Display**: Hierarchical tree with 2 child nodes

### Group 3: OrderLines ↔ OrderPayments
- **Column Pairs**:
  - OrderID → OrderID (Exact match, 95% confidence)
  - LineNumber → LineNumber (Exact match, 95% confidence)
- **Average Confidence**: 95%
- **Match Type**: ExactName
- **UI Display**: Hierarchical tree with 2 child nodes

## Testing Commands

### Command-Line Test
```bash
cd C:\Users\michalglebowski\Documents\Projects\xl7\bin
xl7.exe "..\testdata\sample_projects\compound_keys" -p CompoundKeyTest
```

**Expected Output**:
```
Creating project: CompoundKeyTest
Processing 3 file(s)...
[1/3] Processing Orders.csv
[2/3] Processing OrderLines.csv
[3/3] Processing OrderPayments.csv

Success!
Project path: C:\...\projects\CompoundKeyTest\
Metadata: C:\...\projects\CompoundKeyTest\metadata.xl7.xml
Success: 3 files, 3 worksheets, 3 regions in X.X s
```

### Join Analysis Test
1. Open xl7.exe (GUI mode)
2. Load CompoundKeyTest project
3. Run join analysis: **Project → Re-run Join Analysis** (or F5)
4. Expected console output: "Found 3 compound join groups (6 total column pairs)"

### UI Verification
1. Open Join Proposals: **View → Join Proposals** (or Ctrl+J)
2. **Expected Display**:
```
☑ Orders (2 columns) ↔ (2 columns) OrderLines [Exact] [95%]
  ├─ OrderID → OrderID [Exact] [95%]
  └─ LineNumber → LineNumber [Exact] [95%]

☑ Orders (2 columns) ↔ (2 columns) OrderPayments [Exact] [95%]
  ├─ OrderID → OrderID [Exact] [95%]
  └─ LineNumber → LineNumber [Exact] [95%]

☑ OrderLines (2 columns) ↔ (2 columns) OrderPayments [Exact] [95%]
  ├─ OrderID → OrderID [Exact] [95%]
  └─ LineNumber → LineNumber [Exact] [95%]
```

### XML Verification
Check metadata file: `C:\...\projects\CompoundKeyTest\metadata.xl7.xml`

**Expected XML Structure**:
```xml
<suggestion enabled="true" type="compound">
  <leftregion>Orders.csv::Sheet1::A1:E7</leftregion>
  <rightregion>OrderLines.csv::Sheet1::A1:E7</rightregion>
  <columnpairs>
    <pair>
      <leftcolumn>OrderID</leftcolumn>
      <rightcolumn>OrderID</rightcolumn>
      <confidence>0.95</confidence>
      <matchtype>ExactName</matchtype>
    </pair>
    <pair>
      <leftcolumn>LineNumber</leftcolumn>
      <rightcolumn>LineNumber</rightcolumn>
      <confidence>0.95</confidence>
      <matchtype>ExactName</matchtype>
    </pair>
  </columnpairs>
  <confidence>0.95</confidence>
  <suggestiontype>ExactName</suggestiontype>
  <reason>Compound key match: 2 column pairs (avg 95% confidence)</reason>
</suggestion>
```

## Success Criteria

✅ All 3 CSV files load without errors
✅ Region detection finds 3 regions (one per file)
✅ Join analysis detects exactly 3 compound join groups
✅ Each compound group has exactly 2 column pairs
✅ All confidences are 95% (exact name match)
✅ UI displays hierarchical tree structure
✅ Checkboxes support tri-state (parent controls children)
✅ XML contains `type="compound"` attribute
✅ XML contains `<columnpairs>` with per-pair confidence

## Notes

- This test validates **automatic compound key detection** - no user intervention required
- The algorithm groups column pairs by matching table pairs (LeftRegionKey + RightRegionKey)
- Single-column joins should NOT be created for these matches (all should be compound)
- Backward compatibility: Single-column joins in other projects should remain unchanged

---

**Created**: 2026-01-02
**Purpose**: Phase 2 test data for compound foreign key support
**Status**: Ready for testing after Phase 3 (detection algorithm) implementation
