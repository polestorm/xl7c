unit XL7.Excel.ComProvider;

/// <summary>
/// Excel COM/OLE automation provider - PRIMARY implementation
/// Wraps Excel.Application COM object for native Windows Excel access.
/// </summary>

interface

uses
  System.SysUtils, System.Variants, XL7.Core.Types, XL7.Excel.WorkbookProvider;

type
  /// <summary>
  /// Excel COM implementation of IWorksheetAccess
  /// </summary>
  TExcelComWorksheet = class(TInterfacedObject, IWorksheetAccess)
  private
    FWorksheet: OleVariant;  // Excel.Worksheet COM object
    FName: string;
    FIndex: Integer;
    FUsedRange: TExcelUsedRange;
    FUsedRangeLoaded: Boolean;

    function GetName: string;
    function GetUsedRange: TExcelUsedRange;
    function GetIndex: Integer;
  public
    constructor Create(const Worksheet: OleVariant; Index: Integer);
    destructor Destroy; override;
  end;

  /// <summary>
  /// Excel COM implementation of IWorkbookAccess
  /// </summary>
  TExcelComWorkbook = class(TInterfacedObject, IWorkbookAccess)
  private
    FWorkbook: OleVariant;  // Excel.Workbook COM object
    FFileName: string;
    FFilePath: string;
    FWorksheetCount: Integer;

    function GetWorksheetCount: Integer;
    function GetWorksheet(Index: Integer): IWorksheetAccess;
    function GetFileName: string;
    function GetFilePath: string;
  public
    constructor Create(const Workbook: OleVariant);
    destructor Destroy; override;
  end;

  /// <summary>
  /// Excel COM/OLE automation provider - PRIMARY implementation
  /// Uses Excel.Application COM object for file access
  /// </summary>
  TExcelComProvider = class(TInterfacedObject, IWorkbookProvider)
  private
    FExcelApp: OleVariant;  // Excel.Application COM object
    FVisible: Boolean;
    FUseActiveExcel: Boolean;  // Try to use existing Excel instance if available
    FCreatedNewInstance: Boolean;  // Track if we created the Excel instance

    function TryGetActiveExcel: Boolean;
    function FindOpenWorkbook(const FilePath: string): OleVariant;
    procedure EnsureExcelApp;
    procedure CloseExcelApp;
  public
    constructor Create(Visible: Boolean = False; UseActiveExcel: Boolean = True);
    destructor Destroy; override;

    function OpenWorkbook(const FilePath: string; ReadOnly: Boolean = True): IWorkbookAccess;
    procedure CloseWorkbook(const Workbook: IWorkbookAccess);
    function GetProviderName: string;
    function IsAvailable: Boolean;
  end;

implementation

uses
  System.Win.ComObj, Vcl.Clipbrd, XL7.Excel.ClipboardReader, XL7.Excel.DataParser,
  XL7.Utils.Logger;

{ TExcelComWorksheet }

constructor TExcelComWorksheet.Create(const Worksheet: OleVariant; Index: Integer);
begin
  inherited Create;
  FWorksheet := Worksheet;
  FIndex := Index;
  FName := FWorksheet.Name;
  FUsedRangeLoaded := False;
end;

destructor TExcelComWorksheet.Destroy;
begin
  FWorksheet := Unassigned;
  inherited;
end;

function TExcelComWorksheet.GetName: string;
begin
  Result := FName;
end;

function TExcelComWorksheet.GetIndex: Integer;
begin
  Result := FIndex;
end;

function TExcelComWorksheet.GetUsedRange: TExcelUsedRange;
begin
  if not FUsedRangeLoaded then
  begin
    try
      LogBegin('Clear Clipboard');
      TSafeClipboard.ClearClipboard;
      LogEnd;

      // Get the UsedRange COM object
      var UsedRangeObj := FWorksheet.UsedRange;

      LogBegin('Excel Copy UsedRange to Clipboard');
      UsedRangeObj.Copy;
      LogEnd;

      LogBegin('Clipboard Text to local variable');
      var ClipText: string;
      try
        if not TSafeClipboard.TryGetText(ClipText) then
          raise Exception.Create('Failed to read clipboard content after Excel copy operation');
      finally
        LogEnd;
      end;

      // Parse tab-delimited clipboard text
      FUsedRange := TDataParser.ParseTabDelimitedText(ClipText);

      // Set Excel coordinates (1-based in Excel)
      FUsedRange.FirstRow := UsedRangeObj.Row;
      FUsedRange.FirstCol := UsedRangeObj.Column;

      FUsedRangeLoaded := True;

    finally
      LogBegin('Clear Clipboard');
      TSafeClipboard.ClearClipboard;
      LogEnd;
    end;
  end;

  Result := FUsedRange;
end;

{ TExcelComWorkbook }

constructor TExcelComWorkbook.Create(const Workbook: OleVariant);
begin
  inherited Create;
  FWorkbook := Workbook;
  FFilePath := FWorkbook.FullName;
  FFileName := FWorkbook.Name;
  FWorksheetCount := FWorkbook.Worksheets.Count;
end;

destructor TExcelComWorkbook.Destroy;
begin
  FWorkbook := Unassigned;
  inherited;
end;

function TExcelComWorkbook.GetWorksheetCount: Integer;
begin
  Result := FWorksheetCount;
end;

function TExcelComWorkbook.GetWorksheet(Index: Integer): IWorksheetAccess;
begin
  // Excel worksheets are 1-based
  var Sheet := FWorkbook.Worksheets[Index + 1];
  Result := TExcelComWorksheet.Create(Sheet, Index);
end;

function TExcelComWorkbook.GetFileName: string;
begin
  Result := FFileName;
end;

function TExcelComWorkbook.GetFilePath: string;
begin
  Result := FFilePath;
end;

{ TExcelComProvider }

constructor TExcelComProvider.Create(Visible: Boolean; UseActiveExcel: Boolean);
begin
  inherited Create;
  FVisible := Visible;
  FUseActiveExcel := UseActiveExcel;
  FExcelApp := Unassigned;
  FCreatedNewInstance := False;
end;

destructor TExcelComProvider.Destroy;
begin
  CloseExcelApp;
  inherited;
end;

function TExcelComProvider.TryGetActiveExcel: Boolean;
begin
  Result := False;
  try
    LogBegin('Attaching to existing Excel instance');
    FExcelApp := GetActiveOleObject('Excel.Application');
    FCreatedNewInstance := False;
    Result := not VarIsEmpty(FExcelApp);
    LogEnd;
  except
    // Excel not running or GetActiveOleObject failed
    FExcelApp := Unassigned;
  end;
end;

function TExcelComProvider.FindOpenWorkbook(const FilePath: string): OleVariant;
begin
  Result := Unassigned;

  if VarIsEmpty(FExcelApp) then
    Exit;

  try
    // Normalize paths for comparison (expand to absolute, uppercase)
    var TargetPath := ExpandFileName(FilePath).ToUpper;

    var WorkbookCount: Integer := FExcelApp.Workbooks.Count;
    for var I := 1 to WorkbookCount do  // Excel uses 1-based indexing
    begin
      var CurrentWorkbook := FExcelApp.Workbooks.Item[I];
      var CurrentPath := string(CurrentWorkbook.FullName).ToUpper;

      if CurrentPath = TargetPath then
      begin
        Result := CurrentWorkbook;
        LogBegin('Found workbook already open: ' + FilePath);
        LogEnd;
        Exit;
      end;
    end;
  except
    on E: Exception do
    begin
      LogBegin('Error searching for open workbook: ' + E.Message);
      LogEnd;
    end;
  end;
end;

procedure TExcelComProvider.EnsureExcelApp;
begin
  if VarIsEmpty(FExcelApp) then
  begin
    try
      // Try to attach to existing Excel instance first (if enabled)
      if FUseActiveExcel and TryGetActiveExcel then
      begin
        // Successfully attached to existing instance
        // Note: We don't change Visible or DisplayAlerts on existing instance
        //       to preserve user's current Excel state
        Exit;
      end;

      // Create new Excel instance (original behavior)
      FExcelApp := CreateOleObject('Excel.Application');
      FExcelApp.Visible := FVisible;
      FExcelApp.DisplayAlerts := False;
      FCreatedNewInstance := True;
      LogOne('Excel COM initialized (new instance)');
    except
      on E: Exception do
        raise EWorkbookProviderException.Create('Failed to initialize Excel COM: ' + E.Message);
    end;
  end;
end;

procedure TExcelComProvider.CloseExcelApp;
begin
  if not VarIsEmpty(FExcelApp) then
  begin
    try
      // Only quit Excel if we created the instance
      // If we attached to existing instance, leave it running
      if FCreatedNewInstance then
        FExcelApp.Quit;

      FExcelApp := Unassigned;
      FCreatedNewInstance := False;
    except
      on E: Exception do
        LogOne('Error closing Excel: ' + E.Message);
    end;
  end;
end;

function TExcelComProvider.OpenWorkbook(const FilePath: string; ReadOnly: Boolean): IWorkbookAccess;
begin
  EnsureExcelApp;

  if not FileExists(FilePath) then
    raise EWorkbookNotFound.CreateFmt('File not found: %s', [FilePath]);

  // Excel COM requires absolute paths
  var AbsolutePath := ExpandFileName(FilePath);

  var Workbook: OleVariant;

  try
    // Check if workbook is already open (if we're using existing Excel instance)
    if FUseActiveExcel and not VarIsEmpty(FExcelApp) then
    begin
      Workbook := FindOpenWorkbook(AbsolutePath);
      if not VarIsEmpty(Workbook) then
      begin
        // Workbook already open - use it
        Result := TExcelComWorkbook.Create(Workbook);
        LogBegin('Using already-open workbook');
        LogEnd;
        Exit;
      end;
    end;

    // Workbook not open - open it now
    LogBegin('Opening workbook: ' + ExtractFileName(AbsolutePath));
    Workbook := FExcelApp.Workbooks.Open(
      AbsolutePath,
      False,       // UpdateLinks
      ReadOnly,    // ReadOnly
      EmptyParam,  // Format
      EmptyParam,  // Password
      EmptyParam,  // WriteResPassword
      True,        // IgnoreReadOnlyRecommended
      EmptyParam,  // Origin
      EmptyParam,  // Delimiter
      False,       // Editable
      False,       // Notify
      EmptyParam,  // Converter
      False        // AddToMru
    );

    Result := TExcelComWorkbook.Create(Workbook);

  except
    on E: Exception do
      raise EWorkbookProviderException.Create('Failed to open workbook: ' + E.Message);
  end;
end;

procedure TExcelComProvider.CloseWorkbook(const Workbook: IWorkbookAccess);
begin
  // Cast to concrete type to access FWorkbook
  if Workbook is TExcelComWorkbook then
  begin
    var ComWorkbook := TExcelComWorkbook(Workbook);
    if not VarIsEmpty(ComWorkbook.FWorkbook) then
    begin
      try
        ComWorkbook.FWorkbook.Close(False);  // Don't save changes
        LogEnd;  // Closes "Opening workbook" block
      except
        on E: Exception do
        begin
          LogBegin('Error closing workbook: ' + E.Message);
          LogEnd;
        end;
      end;
    end;
  end;
end;

function TExcelComProvider.GetProviderName: string;
begin
  Result := 'ExcelCOM';
end;

function TExcelComProvider.IsAvailable: Boolean;
begin
  try
    CreateOleObject('Excel.Application');
    Result := True;
  except
    Result := False;
  end;
end;

end.
