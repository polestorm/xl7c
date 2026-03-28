@echo off
REM xl7c visual test suite
REM Runs xl7c against various input files, outputs to subfolders for visual inspection
REM Each test produces XLSX results that can be opened in Excel to verify correctness

setlocal
set XL7C=..\bin\xl7c.exe
set DATA=..\testdata
set OUT=%~dp0output

REM Clean previous output
if exist "%OUT%" rmdir /s /q "%OUT%"
mkdir "%OUT%"

echo ========================================================================
echo  xl7c Visual Test Suite
echo ========================================================================
echo Output folder: %OUT%
echo.

REM -----------------------------------------------------------------------
echo [Test 1/7] E-Commerce: 3 CSV files (Orders + Customers + Products)
echo           Expected: 2 JOINs (CustomerID, ProductID)
echo.
%XL7C% "%DATA%\ECommerce_Orders.csv" ^
       "%DATA%\ECommerce_Customers.csv" ^
       "%DATA%\ECommerce_Products.csv" ^
       -t 0.8 --auto -o "%OUT%\1_ecommerce"
echo.

REM -----------------------------------------------------------------------
echo [Test 2/7] Employees: 3 CSV files (Employees + Desks + Timecards)
echo           Expected: JOINs on DeskID, EmpID
echo.
%XL7C% "%DATA%\Employees.csv" ^
       "%DATA%\Desks.csv" ^
       "%DATA%\Timecards.csv" ^
       -t 0.8 --auto -o "%OUT%\2_employees"
echo.

REM -----------------------------------------------------------------------
echo [Test 3/7] Fuzzy matching: Legacy + ECommerce + New naming conventions
echo           Expected: fuzzy JOINs (Cust_ID~CustomerID, Order_ID~OrderID, etc.)
echo.
%XL7C% "%DATA%\Legacy_Orders.csv" ^
       "%DATA%\ECommerce_Orders.csv" ^
       "%DATA%\ECommerce_Customers.csv" ^
       "%DATA%\New_Customers.csv" ^
       "%DATA%\New_Products.csv" ^
       -t 0.5 --auto -o "%OUT%\3_fuzzy"
echo.

REM -----------------------------------------------------------------------
echo [Test 4/7] Compound keys: multi-column foreign keys
echo           Expected: compound JOINs across OrderLines/Payments/Orders
echo.
%XL7C% "%DATA%\compound_keys" ^
       -t 0.5 --auto -o "%OUT%\4_compound"
echo.

REM -----------------------------------------------------------------------
echo [Test 5/7] Custom sample: orders + customers (simple 2-file join)
echo           Expected: 1 JOIN on customer key
echo.
%XL7C% "%DATA%\custom_sample_data\orders.csv" ^
       "%DATA%\custom_sample_data\customers.csv" ^
       -t 0.7 --auto -o "%OUT%\5_custom"
echo.

REM -----------------------------------------------------------------------
echo [Test 6/7] Multi-sheet XLSX: JoinTestData.xlsx (all regions in one file)
echo           Expected: cross-worksheet JOINs within single workbook
echo.
%XL7C% "%DATA%\JoinTestData.xlsx" ^
       -t 0.8 --auto -o "%OUT%\6_multisheet"
echo.

REM -----------------------------------------------------------------------
echo [Test 7/7] Full folder: all testdata files together
echo           Expected: many JOINs across 12 files, CSV export
echo.
%XL7C% "%DATA%" ^
       -t 0.8 --auto --csv -o "%OUT%\7_full_csv"
echo.

REM -----------------------------------------------------------------------
echo ========================================================================
echo  All tests completed. Inspect output at:
echo  %OUT%
echo ========================================================================
echo.
echo Subfolders:
dir /b /ad "%OUT%"
echo.
echo XLSX/CSV files to check:
dir /s /b "%OUT%\*.xlsx" "%OUT%\*.csv" 2>nul
echo.
pause
