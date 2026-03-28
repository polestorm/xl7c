unit XL7.Excel.OExportProvider;

/// <summary>
/// OExport library provider - AUXILIARY/FALLBACK implementation
/// Used when Excel is not installed or for CSV file handling.
/// Wraps OExport library (Ondrej Pokorny / Kluug.net)
/// </summary>

interface

uses
  System.SysUtils, XL7.Core.Types, XL7.Excel.WorkbookProvider, OExport, OExport_NoGUI;

type
  /// <summary>
  /// OExport implementation of IWorksheetAccess
  /// </summary>
  TOExportWorksheet = class(TInterfacedObject, IWorksheetAccess)
  private
    FWorksheet: TExportWorkSheet;  // OExport worksheet object
    FIndex: Integer;
    FUsedRange: TExcelUsedRange;
    FUsedRangeLoaded: Boolean;

    function GetName: string;
    function GetUsedRange: TExcelUsedRange;
    function GetIndex: Integer;
    procedure ExtractDataFromWorksheet;
  public
    constructor Create(const Worksheet: TExportWorkSheet; Index: Integer);
    destructor Destroy; override;
  end;

  /// <summary>
  /// OExport implementation of IWorkbookAccess
  /// </summary>
  TOExportWorkbook = class(TInterfacedObject, IWorkbookAccess)
  private
    FWorkbook: TOExport;  // OExport workbook object
    FFileName: string;
    FFilePath: string;
    FOwnsWorkbook: Boolean;  // Whether we created it (and should free it)

    function GetWorksheetCount: Integer;
    function GetWorksheet(Index: Integer): IWorksheetAccess;
    function GetFileName: string;
    function GetFilePath: string;
  public
    constructor Create(const Workbook: TOExport; const FilePath: string; OwnsWorkbook: Boolean = True);
    destructor Destroy; override;
  end;

  /// <summary>
  /// OExport provider - AUXILIARY/FALLBACK implementation
  /// Uses OExport library for native XLSX/XLS/ODS/CSV access
  /// No Excel installation required
  /// </summary>
  TOExportProvider = class(TInterfacedObject, IWorkbookProvider)
  private
    // TODO: Add OExport-specific state if needed
  public
    constructor Create;
    destructor Destroy; override;

    function OpenWorkbook(const FilePath: string; ReadOnly: Boolean = True): IWorkbookAccess;
    procedure CloseWorkbook(const Workbook: IWorkbookAccess);
    function GetProviderName: string;
    function IsAvailable: Boolean;
  end;

implementation

uses
  XL7.Utils.Logger;

{ TOExportWorksheet }

constructor TOExportWorksheet.Create(const Worksheet: TExportWorkSheet; Index: Integer);
begin
  inherited Create;
  FWorksheet := Worksheet;
  FIndex := Index;
  FUsedRangeLoaded := False;
end;

destructor TOExportWorksheet.Destroy;
begin
  // FWorksheet is owned by TOExport, not by us - don't free it
  inherited;
end;

function TOExportWorksheet.GetName: string;
begin
  Result := FWorksheet.Title;
end;

function TOExportWorksheet.GetIndex: Integer;
begin
  Result := FIndex;
end;

procedure TOExportWorksheet.ExtractDataFromWorksheet;
begin
  LogBegin('Extracting data from OExport worksheet: ' + FWorksheet.Title);

  var RowCount := FWorksheet.GetRealRowCount;
  var ColCount := FWorksheet.GetRealColCount;

  // OExport uses 0-based indexing
  FUsedRange.FirstRow := 1;  // Excel uses 1-based
  FUsedRange.FirstCol := 1;

  SetLength(FUsedRange.Data, RowCount);

  for var Row := 0 to RowCount - 1 do
  begin
    SetLength(FUsedRange.Data[Row], ColCount);  // Initializes all cells to '' by default

    var ExportRow: TExportRow;
    if FWorksheet.FindRow(Row, ExportRow) then
    begin
      // Row exists - populate non-empty cells
      for var Col := 0 to ColCount - 1 do
      begin
        var Cell: TExportCell;
        if ExportRow.FindCell(Col, Cell) then
          // Normalize line endings: CRLF -> LF (to match Excel clipboard format)
          FUsedRange.Data[Row][Col] := Cell.SqlText.Replace(#13#10, #10, [rfReplaceAll]);
      end;
    end;
  end;

  LogEnd;  // Closes "Extracting data" block
end;

function TOExportWorksheet.GetUsedRange: TExcelUsedRange;
begin
  if not FUsedRangeLoaded then
  begin
    ExtractDataFromWorksheet;
    FUsedRangeLoaded := True;
  end;

  Result := FUsedRange;
end;

{ TOExportWorkbook }

constructor TOExportWorkbook.Create(const Workbook: TOExport; const FilePath: string; OwnsWorkbook: Boolean);
begin
  inherited Create;
  FWorkbook := Workbook;
  FFilePath := FilePath;
  FFileName := ExtractFileName(FilePath);
  FOwnsWorkbook := OwnsWorkbook;
end;

destructor TOExportWorkbook.Destroy;
begin
  if FOwnsWorkbook and Assigned(FWorkbook) then
    FWorkbook.Free;

  inherited;
end;

function TOExportWorkbook.GetWorksheetCount: Integer;
begin
  Result := FWorkbook.WorkSheets.Count;
end;

function TOExportWorkbook.GetWorksheet(Index: Integer): IWorksheetAccess;
begin
  // OExport worksheets are 0-based
  var Sheet := FWorkbook.WorkSheets[Index];
  Result := TOExportWorksheet.Create(Sheet, Index);
end;

function TOExportWorkbook.GetFileName: string;
begin
  Result := FFileName;
end;

function TOExportWorkbook.GetFilePath: string;
begin
  Result := FFilePath;
end;

{ TOExportProvider }

constructor TOExportProvider.Create;
begin
  inherited Create;
  LogBegin('OExport provider initialized');
end;

destructor TOExportProvider.Destroy;
begin
  LogEnd;
  inherited;
end;

function TOExportProvider.OpenWorkbook(const FilePath: string; ReadOnly: Boolean): IWorkbookAccess;
begin
  if not FileExists(FilePath) then
    raise EWorkbookNotFound.CreateFmt('File not found: %s', [FilePath]);

  // OExport requires absolute paths
  var AbsolutePath := ExpandFileName(FilePath);

  try
    LogBegin('Opening workbook out of Excel: ' + ExtractFileName(AbsolutePath));

    var OExport := TOExport.Create;
    try
      // Load file (ReadOnly parameter not used - OExport doesn't modify source)
      if not OExport.LoadFromFile(AbsolutePath) then
        raise Exception.Create('LoadFromFile returned False');

      // Create workbook wrapper (transfers ownership of OExport)
      Result := TOExportWorkbook.Create(OExport, AbsolutePath, True);
    except
      LogEnd;
      OExport.Free;  // Free if we failed
      raise;
    end;

  except
    on E: Exception do
      raise EWorkbookProviderException.Create('Failed to open workbook out of Excel: ' + E.Message);
  end;
end;

procedure TOExportProvider.CloseWorkbook(const Workbook: IWorkbookAccess);
begin
  // Workbook cleanup handled by TOExportWorkbook destructor (reference counting)
  // When the interface reference count reaches zero, it will free the OExport object
  LogEnd;  // Closes "Opening workbook" block
end;

function TOExportProvider.GetProviderName: string;
begin
  Result := 'OExport';
end;

function TOExportProvider.IsAvailable: Boolean;
begin
  // OExport is always available (pure Object Pascal library, no external dependencies)
  Result := True;
end;

end.
