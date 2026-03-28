@echo off
REM Compile xl7c.exe - Console Excel Analysis Tool
REM Usage: compile.bat
REM Requires: Delphi 13 (RAD Studio), OExport, OXml, mORMot2

set COMMON=%USERPROFILE%\Documents\Projects\common

"C:\Program Files (x86)\Embarcadero\Studio\37.0\bin\dcc32.exe" ^
  -B ^
  -NSSystem;Xml;Data;Datasnap;Web;Soap;Vcl;Vcl.Imaging;Vcl.Touch;Vcl.Samples;Vcl.Shell;Winapi;System.Win ^
  -U%COMMON% ^
  -U%COMMON%\OExport\units ^
  -U%COMMON%\OXml\units_base ^
  -U%COMMON%\OXml\units_xml ^
  -U%COMMON%\mORMot2\src\core ^
  -U%COMMON%\mORMot2\src\db ^
  -U%COMMON%\mORMot2\src\lib ^
  -U%COMMON%\mORMot2\src\crypt ^
  -U%COMMON%\mORMot2\static\delphi ^
  -Usource\Core -Usource\Data -Usource\Excel -Usource\Utils ^
  -Ndcu -Ebin ^
  source\xl7c.dpr

if errorlevel 1 (
  echo.
  echo *** COMPILATION FAILED ***
) else (
  echo.
  echo *** SUCCESS: bin\xl7c.exe ***
)
