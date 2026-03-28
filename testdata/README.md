# Multi-Workbook Join Test Data

This folder contains comprehensive test data for validating the XL7 join proposals feature.

## Purpose

Test the automatic join discovery algorithm across different scenarios:
- Exact column name matches
- Fuzzy (similar) column name matches
- Cardinality detection (1:1, 1:many relationships)
- Data pattern analysis (value overlap when names differ)

## Test Scenarios

### 1. E-Commerce System (Exact Name Matching)

**Files**: ECommerce_Orders.csv, ECommerce_Customers.csv, ECommerce_Products.csv

**Purpose**: Test exact column name matching with clear relational structure

**Expected Joins**:
- Orders.CustomerID → Customers.CustomerID (95% confidence, exact match)
- Orders.ProductID → Products.ProductID (95% confidence, exact match)

**Data Overview**:
- 7 orders linking to 5 customers and 5 products
- Clear foreign key relationships
- Partial overlap (not all customers/products have orders)

### 2. Legacy System Migration (Fuzzy Name Matching)

**Files**: Legacy_Orders.csv, New_Customers.csv, New_Products.csv

**Purpose**: Test Levenshtein distance algorithm for similar column names

**Expected Joins**:
- Legacy_Orders.Cust_ID ≈ New_Customers.CustomerID (75-85% confidence, fuzzy + ID pattern)
- Legacy_Orders.Prod_Code ≈ New_Products.ProductNumber (65-75% confidence, different naming with prefix overlap)

**Data Overview**:
- 4 legacy orders with abbreviated column names
- 3 customers and 3 products in new system
- Tests fuzzy matching: "Cust_ID" vs "CustomerID", "Prod_Code" vs "ProductNumber"

### 3. Employee System (Cardinality Detection)

**Files**: Employees.csv, Desks.csv, Timecards.csv

**Purpose**: Test 1:1 vs 1:many relationship detection

**Expected Joins**:
- Employees.DeskID → Desks.DeskID (95% confidence, 1:1 relationship)
- Timecards.EmpID → Employees.EmpID (95% confidence, 1:many relationship)

**Data Overview**:
- 4 employees each assigned to unique desk (1:1)
- 8 timecard entries for multiple employees (1:many)
- Tests cardinality analysis

### 4. Invoice System (Data Pattern Analysis)

**Files**: Invoices.csv, Clients.csv

**Purpose**: Test value overlap detection when column names don't match

**Expected Join**:
- Invoices.ClientCode → Clients.Code (60-70% confidence, boosted by value overlap >80%)

**Data Overview**:
- 5 invoices referencing client codes
- 4 clients with matching codes
- Column names differ ("ClientCode" vs "Code") but values overlap significantly
- Tests data pattern analysis when name matching fails

## Running the Test

### Command Line

```bash
cd C:\Users\michalglebowski\Documents\Projects\xl7\bin
xl7.exe "..\testdata\sample_projects\multi_workbook_joins" -p JoinTest
```

### Expected Output

```
Creating project: JoinTest
Processing 11 file(s)...
[1/2] [1/11] Processing ECommerce_Orders.csv
[1/2] [2/11] Processing ECommerce_Customers.csv
...
[2/2] [1/11] Populating database: ECommerce_Orders.csv
...
Analyzing joins...
Enhancing with data pattern analysis...
Found 7 join proposals

Success!
Project path: C:\Users\...\projects\JoinTest\
Metadata: C:\Users\...\projects\JoinTest\metadata.xl7.xml
```

### Verify in UI

1. Launch xl7.exe (GUI mode)
2. Load JoinTest project
3. Press **Ctrl+J** to open join proposals viewer
4. Verify 7 proposals are displayed
5. Check confidence scores match expectations

## Expected Join Proposals Summary

### High Confidence (>80%)
- ECommerce_Orders.CustomerID → ECommerce_Customers.CustomerID (95%)
- ECommerce_Orders.ProductID → ECommerce_Products.ProductID (95%)
- Employees.DeskID → Desks.DeskID (95%, 1:1)
- Timecards.EmpID → Employees.EmpID (95%, 1:many)

### Medium Confidence (50-80%)
- Legacy_Orders.Cust_ID ≈ New_Customers.CustomerID (75-85%)
- Legacy_Orders.Prod_Code ≈ New_Products.ProductNumber (65-75%)
- Invoices.ClientCode → Clients.Code (60-70%)

### Low Confidence (<50%)
- None expected (all scenarios designed to produce matches)

## Data Design Principles

- **Realistic data**: Polish company names, realistic dates and prices
- **Sufficient rows**: 4-8 rows per table (enough for pattern detection)
- **Partial overlap**: Not all foreign keys have matches (realistic scenario)
- **Data variety**: INTEGER, TEXT, DATE, REAL data types
- **Clean format**: Standard CSV with comma delimiter, header row

## File Details

| File | Rows | Columns | Purpose |
|------|------|---------|---------|
| ECommerce_Orders.csv | 7 | 6 | Test exact FK matches |
| ECommerce_Customers.csv | 5 | 5 | Customer master data |
| ECommerce_Products.csv | 5 | 5 | Product master data |
| Legacy_Orders.csv | 4 | 6 | Test fuzzy matching |
| New_Customers.csv | 3 | 4 | New system customers |
| New_Products.csv | 3 | 3 | New system products |
| Employees.csv | 4 | 5 | Employee data (1:1 with desks) |
| Desks.csv | 4 | 4 | Desk assignments |
| Timecards.csv | 8 | 4 | Time tracking (1:many with employees) |
| Invoices.csv | 5 | 4 | Invoice data (data pattern test) |
| Clients.csv | 4 | 4 | Client master (data pattern test) |

**Total**: 11 files, ~70 rows of test data

## Join Analysis Algorithm

The XL7 join analyzer uses multiple techniques:

1. **Exact Name Matching** (95% confidence)
   - Direct column name equality
   - Example: "CustomerID" = "CustomerID"

2. **Fuzzy Name Matching** (70-95% confidence)
   - Levenshtein distance algorithm
   - ID/Code pattern detection
   - Example: "Cust_ID" ≈ "CustomerID"

3. **Data Pattern Analysis** (30-70% confidence)
   - Value overlap detection
   - Type compatibility check
   - Example: "ClientCode" → "Code" (80% value overlap)

4. **Cardinality Detection**
   - 1:1 relationship (unique on both sides)
   - 1:many relationship (unique on one side)
   - many:many relationship (duplicates on both sides)

## Troubleshooting

### No proposals generated
- Check that xl7.exe compiled successfully
- Verify XL7.Core.JoinAnalyzer is called in xl7.dpr
- Ensure metadata.xl7.xml contains `<joinsuggestions>` node

### Wrong confidence scores
- Check Levenshtein distance implementation
- Verify data overlap calculation
- Review confidence score formula in TJoinAnalyzer

### Missing files
- Verify all 11 CSV files exist in this folder
- Check file extensions are .csv (lowercase)
- Ensure no BOM or encoding issues

## Version History

- **2024-12-25**: Initial test data creation
  - 11 CSV files covering 4 test scenarios
  - Expected 7 join proposals with confidence scores
