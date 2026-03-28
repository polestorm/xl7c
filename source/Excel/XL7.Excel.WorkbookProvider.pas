unit XL7.Excel.WorkbookProvider;

interface

uses
  System.SysUtils, System.Variants, XL7.Core.Types;

type
  /// <summary>
  /// Abstraction for accessing a worksheet within a workbook.
  /// Implemented by both Excel COM/OLE and OExport backends.
  /// </summary>
  IWorksheetAccess = interface
    ['{B1C3D4E5-F6A7-4B8C-9D0E-1F2A3B4C5D6E}']
    function GetName: string;
    function GetUsedRange: TExcelUsedRange;
    function GetIndex: Integer;

    property Name: string read GetName;
    property UsedRange: TExcelUsedRange read GetUsedRange;
    property Index: Integer read GetIndex;
  end;

  /// <summary>
  /// Abstraction for accessing an open workbook.
  /// Implemented by both Excel COM/OLE and OExport backends.
  /// </summary>
  IWorkbookAccess = interface
    ['{A2B3C4D5-E6F7-4A8B-9C0D-1E2F3A4B5C6D}']
    function GetWorksheetCount: Integer;
    function GetWorksheet(Index: Integer): IWorksheetAccess;
    function GetFileName: string;
    function GetFilePath: string;

    property WorksheetCount: Integer read GetWorksheetCount;
    property Worksheets[Index: Integer]: IWorksheetAccess read GetWorksheet;
    property FileName: string read GetFileName;
    property FilePath: string read GetFilePath;
  end;

  /// <summary>
  /// Main abstraction for opening and accessing Excel files.
  /// Strategy pattern: swap between Excel COM/OLE and OExport implementations.
  /// </summary>
  IWorkbookProvider = interface
    ['{C3D4E5F6-A7B8-4C9D-0E1F-2A3B4C5D6E7F}']
    /// <summary>
    /// Opens an Excel workbook file.
    /// </summary>
    /// <param name="FilePath">Full path to the Excel file</param>
    /// <param name="ReadOnly">Open in read-only mode (recommended)</param>
    /// <returns>Interface to access the workbook</returns>
    function OpenWorkbook(const FilePath: string; ReadOnly: Boolean = True): IWorkbookAccess;

    /// <summary>
    /// Closes a previously opened workbook.
    /// </summary>
    procedure CloseWorkbook(const Workbook: IWorkbookAccess);

    /// <summary>
    /// Returns the provider name for logging/debugging.
    /// </summary>
    function GetProviderName: string;

    /// <summary>
    /// Checks if this provider is available on the current system.
    /// For COM: checks if Excel is installed.
    /// For OExport: always true.
    /// </summary>
    function IsAvailable: Boolean;

    property ProviderName: string read GetProviderName;
  end;

  /// <summary>
  /// Factory for creating the appropriate workbook provider.
  /// Automatically selects Excel COM if available, otherwise OExport.
  /// </summary>
  TWorkbookProviderFactory = class
  public
    /// <summary>
    /// Creates the best available workbook provider.
    /// Priority: Excel COM/OLE > OExport
    /// </summary>
    class function CreateProvider(UseActiveExcel: Boolean = True): IWorkbookProvider; overload;

    /// <summary>
    /// Creates the best provider for a specific file.
    /// CSV files always use OExport (Excel COM doesn't parse CSV columns correctly).
    /// Other files use Excel COM if available, otherwise OExport.
    /// </summary>
    class function CreateProviderForFile(const FilePath: string; UseActiveExcel: Boolean = True): IWorkbookProvider; overload;

    /// <summary>
    /// Creates a specific provider by name.
    /// Useful for testing or forcing a specific backend.
    /// </summary>
    class function CreateProviderByName(const ProviderName: string; UseActiveExcel: Boolean = True): IWorkbookProvider; overload;

    /// <summary>
    /// Checks if Excel COM/OLE is available on this system.
    /// </summary>
    class function IsExcelAvailable: Boolean;
  end;

  /// <summary>
  /// Exception types for workbook provider errors
  /// </summary>
  EWorkbookProviderException = class(Exception);
  EWorkbookNotFound = class(EWorkbookProviderException);
  EWorkbookInvalidFormat = class(EWorkbookProviderException);
  EWorkbookAccessDenied = class(EWorkbookProviderException);

implementation

uses
  System.Win.ComObj, XL7.Excel.ComProvider, XL7.Excel.OExportProvider;

{ TWorkbookProviderFactory }

class function TWorkbookProviderFactory.CreateProvider(UseActiveExcel: Boolean): IWorkbookProvider;
begin
  // Priority: Excel COM/OLE first, then OExport fallback
  if IsExcelAvailable then
  begin
    Result := CreateProviderByName('ExcelCOM', UseActiveExcel);
  end
  else
  begin
    Result := CreateProviderByName('OExport', UseActiveExcel);
  end;
end;

class function TWorkbookProviderFactory.CreateProviderForFile(const FilePath: string; UseActiveExcel: Boolean): IWorkbookProvider;
var
  Ext: string;
begin
  Ext := LowerCase(ExtractFileExt(FilePath));

  // CSV files must use OExport - Excel COM doesn't parse CSV columns correctly
  // (clipboard copy from Excel with CSV gives raw comma-separated text, not tab-delimited)
  if Ext = '.csv' then
  begin
    Result := CreateProviderByName('OExport', UseActiveExcel);
  end
  else
  begin
    // For XLSX, XLS, ODS etc. - use default provider selection
    Result := CreateProvider(UseActiveExcel);
  end;
end;

class function TWorkbookProviderFactory.CreateProviderByName(const ProviderName: string; UseActiveExcel: Boolean): IWorkbookProvider;
begin
  // Factory creates concrete providers by name
  // Implementations in separate units to avoid circular dependencies

  if SameText(ProviderName, 'ExcelCOM') then
  begin
    Result := TExcelComProvider.Create(False, UseActiveExcel);  // Invisible Excel instance
  end
  else if SameText(ProviderName, 'OExport') then
  begin
    Result := TOExportProvider.Create;
  end
  else
    raise Exception.CreateFmt('Unknown provider name: %s', [ProviderName]);
end;

class function TWorkbookProviderFactory.IsExcelAvailable: Boolean;
var
  ExcelApp: OleVariant;
begin
  try
    ExcelApp := CreateOleObject('Excel.Application');
    ExcelApp.Quit;
    ExcelApp := Unassigned;
    Result := True;
  except
    Result := False;
  end;
end;

end.
