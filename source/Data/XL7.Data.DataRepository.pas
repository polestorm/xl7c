unit XL7.Data.DataRepository;

{
  TWorkbookDataRepository - High-level SQLite database manager for workbooks

  Provides a clean API for exporting Excel regions to SQLite databases using
  the streaming architecture for fast, memory-efficient exports.

  Usage:
    var Repo := TWorkbookDataRepository.Create('C:\Data\Sales.xlsx', '.\output');
    Repo.AddRegion('Sheet1', UsedRange, RegionMetadata);
}

interface

uses
  System.SysUtils,
  System.Types,
  System.Hash,
  System.IOUtils,
  OXmlPDOM,
  XL7.Core.Types,
  XL7.Core.RegionDetector,
  XL7.Data.StreamingExporter,
  XL7.Excel.WorkbookProvider,
  mormot.core.base,
  mormot.core.text,
  mormot.core.unicode,
  mormot.db.core,
  mormot.db.raw.sqlite3,
  mormot.db.raw.sqlite3.static;

const
  DEFAULT_BATCH_SIZE = 1000;  // Rows per transaction batch

type
  /// <summary>
  /// Database and table information extracted from region XML node
  /// </summary>
  TRegionDatabaseInfo = record
    WorkbookPath: string;
    WorksheetName: string;
    DatabasePath: string;
    TableName: string;
    Valid: Boolean;
    ErrorMessage: string;
  end;

  /// Manages SQLite database for a single workbook
  TWorkbookDataRepository = class
  private
    FWorkbookPath: string;
    FDatabasePath: string;
    FDataFolder: string;
    FExporter: TStreamingSQLiteExporter;
    FProviderName: string;

    function GenerateTableName(const AWorksheetName: string; const ATitle: string; const ARange: TRect): string; overload;
    class function GenerateDatabaseFileName(const AWorkbookPath: string): string; static;
    function GetDatabase: TSqlDatabase;

  public
    /// Create repository for a workbook
    /// @param AWorkbookPath - Full path to source Excel file
    /// @param ADataFolder - Folder where database will be created
    /// @param AProviderName - 'Auto' (default), 'ExcelCOM', or 'OExport'
    constructor Create(
      const AWorkbookPath: string;
      const ADataFolder: string;
      const AProviderName: string = 'Auto');
    destructor Destroy; override;

    /// Add a region to the database
    procedure AddRegion(
      const AWorksheetName: string;
      const AUsedRange: TExcelUsedRange;
      const ARegionMeta: TDetectedRegion);

    /// Add multiple regions from a worksheet
    procedure AddRegions(
      const AWorksheetName: string;
      const AUsedRange: TExcelUsedRange;
      const ARegionsMeta: TDetectedRegionArray);

    /// Drop and recreate a table
    procedure RecreateTable(
      const AWorksheetName: string;
      const AUsedRange: TExcelUsedRange;
      const ARegionMeta: TDetectedRegion);

    /// Execute raw SQL query (returns JSON)
    function ExecuteQuery(const ASQL: string): RawUtf8;

    /// Check if table exists
    function HasTable(const ATableName: string): Boolean;

    /// Get list of all tables in the database
    function GetTableNames: TArray<string>;

    /// Get number of rows in a table
    function GetRowCount(const ATableName: string): Int64;

    /// Get column names from a table
    /// @param ATableName - Name of the table
    /// @returns Array of column names in order
    function GetColumnNames(const ATableName: string): TArray<string>;

    /// Get database size in bytes
    function GetDatabaseSize: Int64;

    /// Create workbook provider based on settings
    function CreateProvider: IWorkbookProvider;

    /// Generate SQLite table name from worksheet and title/top-left cell
    /// @param AWorksheetName - Worksheet name
    /// @param ATitleOrTopLeft - Region title or top-left cell (e.g., "CustomerOrders" or "C5")
    /// @returns Formatted table name: "WorksheetName!TopLeftCell"
    class function GenerateTableName(const AWorksheetName: string; const ATitleOrTopLeft: string): string; overload; static;

    /// Get database path and table name from region XML node
    /// @param ARegionNode - OXml region node from metadata
    /// @param ADataFolder - Data folder where database files are stored
    /// @returns TRegionDatabaseInfo with database path, table name, and validation status
    class function GetRegionDatabaseInfo(const ARegionNode: PXMLNode; const ADataFolder: string): TRegionDatabaseInfo; static;

    /// Get column names from a table in an existing database file
    /// @param ADatabasePath - Full path to the SQLite database file
    /// @param ATableName - Name of the table to query
    /// @returns Array of column names, or empty array if database/table doesn't exist
    class function GetColumnNamesFromDatabase(const ADatabasePath: string; const ATableName: string): TArray<string>; static;

    property WorkbookPath: string read FWorkbookPath;
    property DatabasePath: string read FDatabasePath;
    property ProviderName: string read FProviderName;
  end;

implementation

uses
  XL7.Utils.FileOperations;

{ TWorkbookDataRepository }

class function TWorkbookDataRepository.GenerateDatabaseFileName(const AWorkbookPath: string): string;
begin
  // Check if this is an unsaved workbook
  if AWorkbookPath.StartsWith('UNSAVED_') then
  begin
    // For unsaved workbooks, use the UNSAVED_ identifier directly
    // Format: "UNSAVED_Book1_A1B2C3D4.xl7.sqlite"
    Result := AWorkbookPath + '.xl7.sqlite';
  end
  else
  begin
    // Standard saved workbook - use MD5 hash
    // Get 4-char MD5 hash of full path (uppercase)
    var Hash := Copy(THashMD5.GetHashString(AWorkbookPath), 1, 4).ToUpper;
    // Get workbook name without extension
    var BaseName := ChangeFileExt(ExtractFileName(AWorkbookPath), '');
    // Result: Sales_A1B2.xl7.sqlite
    Result := string(FormatUtf8('%_%.xl7.sqlite', [BaseName, Hash]));
  end;
end;

constructor TWorkbookDataRepository.Create(
  const AWorkbookPath: string;
  const ADataFolder: string;
  const AProviderName: string);
begin
  inherited Create;
  FWorkbookPath := AWorkbookPath;
  FDataFolder := ADataFolder;
  FProviderName := AProviderName;

  // C:\Data\Sales.xlsx -> {DataFolder}\Sales_A1B2.xl7.sqlite
  FDatabasePath := IncludeTrailingPathDelimiter(ADataFolder) + GenerateDatabaseFileName(AWorkbookPath);

  // Create data folder if not exists
  ForceDirectories(ADataFolder);

  // Create streaming exporter for this database
  FExporter := TStreamingSQLiteExporter.Create(FDatabasePath, DEFAULT_BATCH_SIZE);
end;

destructor TWorkbookDataRepository.Destroy;
begin
  FExporter.Free;
  inherited Destroy;
end;

type
  TRawUtf8DynArrayHelper = record helper for TRawUtf8DynArray
    function AsStringArray: TArray<string>;
  end;

function TRawUtf8DynArrayHelper.AsStringArray: TArray<string>;
begin
  SetLength(Result, Length(Self));
  for var I := 0 to High(Self) do
    Result[I] := Utf8ToString(Self[I]);
end;

function TWorkbookDataRepository.GetDatabase: TSqlDatabase;
begin
  Result := FExporter.Database;
end;

function TWorkbookDataRepository.GenerateTableName(
   const AWorksheetName : string;
   const ATitle         : string;
   const ARange         : TRect): string;
begin
  var TitleOrTopLeft := if ATitle = '' then ARange.TopLeft.AsAddress else ATitle;
  Result := GenerateTableName(AWorksheetName, TitleOrTopLeft);
end;

class function TWorkbookDataRepository.GenerateTableName(const AWorksheetName: string;
  const ATitleOrTopLeft: string): string;
begin
  // Format: WorksheetName!TopLeftCell (exclamation mark separator)
  Result := AWorksheetName + '!' + ATitleOrTopLeft;
end;

class function TWorkbookDataRepository.GetRegionDatabaseInfo(const ARegionNode: PXMLNode;
  const ADataFolder: string): TRegionDatabaseInfo;
begin
  Result := Default(TRegionDatabaseInfo);

  // Validate input
  if ARegionNode = nil then
  begin
    Result.ErrorMessage := 'Region node is nil';
    Exit;
  end;

  try
    // Navigate XML hierarchy: region -> regions -> worksheet
    var WorksheetNode := ARegionNode.ParentNode;
    if WorksheetNode <> nil then
      WorksheetNode := WorksheetNode.ParentNode;
    if WorksheetNode = nil then
    begin
      Result.ErrorMessage := 'Invalid region node hierarchy (worksheet not found)';
      Exit;
    end;

    // Navigate: worksheet -> worksheets -> workbook
    var WorkbookNode := WorksheetNode.ParentNode;
    if WorkbookNode <> nil then
      WorkbookNode := WorkbookNode.ParentNode;
    if WorkbookNode = nil then
    begin
      Result.ErrorMessage := 'Invalid region node hierarchy (workbook not found)';
      Exit;
    end;

    // Get workbook path
    var WorkbookPath := WorkbookNode.GetAttribute('path');
    if WorkbookPath = '' then
    begin
      Result.ErrorMessage := 'Workbook path attribute is empty';
      Exit;
    end;
    Result.WorkbookPath := WorkbookPath;

    // Get worksheet name
    var WorksheetName := WorksheetNode.GetAttribute('name');
    if WorksheetName = '' then
    begin
      Result.ErrorMessage := 'Worksheet name attribute is empty';
      Exit;
    end;
    Result.WorksheetName := WorksheetName;

    // Generate database path
    var Hash := Copy(THashMD5.GetHashString(WorkbookPath), 1, 4).ToUpper;
    var DatabaseFileName := string(FormatUtf8('%_%.xl7.sqlite',
      [ChangeFileExt(ExtractFileName(WorkbookPath), ''), Hash]));
    Result.DatabasePath := IncludeTrailingPathDelimiter(ADataFolder) + DatabaseFileName;

    // Get table name from tablename element or generate from name attribute
    var TableNameNode: PXMLNode;
    if ARegionNode.FindChild('tablename', TableNameNode) and (TableNameNode.Text <> '') then
    begin
      // tablename element already contains the full table name (e.g., "Sheet1!A1")
      Result.TableName := TableNameNode.Text;
    end
    else
    begin
      // Fallback: generate from name attribute
      var TableNameText := ARegionNode.GetAttribute('name');
      if TableNameText = '' then
      begin
        Result.ErrorMessage := 'Cannot determine table name (no tablename element or name attribute)';
        Exit;
      end;
      Result.TableName := GenerateTableName(WorksheetName, TableNameText);
    end;
    Result.Valid := True;

  except
    on E: Exception do
    begin
      Result.ErrorMessage := 'Exception: ' + E.Message;
      Result.Valid := False;
    end;
  end;
end;

class function TWorkbookDataRepository.GetColumnNamesFromDatabase(
  const ADatabasePath: string;
  const ATableName: string): TArray<string>;
begin
  Result := nil;

  if not FileExists(ADatabasePath) then
    Exit;

  var DB := TSqlDatabase.Create(ADatabasePath);
  try
    var Names: TRawUtf8DynArray;
    // Use standard double-quote identifiers for special chars like !
    DB.GetFieldNames(Names, StringToUtf8(QuoteSqlId(ATableName)));
    Result := Names.AsStringArray;
  finally
    DB.Free;
  end;
end;

procedure TWorkbookDataRepository.AddRegion(
  const AWorksheetName: string;
  const AUsedRange: TExcelUsedRange;
  const ARegionMeta: TDetectedRegion);
begin
  var TableName := GenerateTableName(AWorksheetName, ARegionMeta.Title, ARegionMeta.Range);
  FExporter.ExportRegion(AUsedRange, ARegionMeta, TableName);
end;

procedure TWorkbookDataRepository.AddRegions(
  const AWorksheetName: string;
  const AUsedRange: TExcelUsedRange;
  const ARegionsMeta: TDetectedRegionArray);
begin
  for var i := 0 to High(ARegionsMeta) do
    AddRegion(AWorksheetName, AUsedRange, ARegionsMeta[i]);
end;

procedure TWorkbookDataRepository.RecreateTable(
  const AWorksheetName: string;
  const AUsedRange: TExcelUsedRange;
  const ARegionMeta: TDetectedRegion);
begin
  var TableName := GenerateTableName(AWorksheetName, ARegionMeta.Title, ARegionMeta.Range);

  // Drop existing table if exists
  GetDatabase.Execute(FormatUtf8('DROP TABLE IF EXISTS %', [QuoteSqlId(TableName)]));

  // Add the region again
  AddRegion(AWorksheetName, AUsedRange, ARegionMeta);
end;

function TWorkbookDataRepository.ExecuteQuery(const ASQL: string): RawUtf8;
begin
  Result := GetDatabase.ExecuteJson(RawUtf8(ASQL), True);
end;

function TWorkbookDataRepository.HasTable(const ATableName: string): Boolean;
var
  Count: Int64;
begin
  GetDatabase.Execute(
    FormatUtf8('SELECT COUNT(*) FROM sqlite_master WHERE type=''table'' AND name=%',
      [QuotedStr(ATableName)]),
    Count);
  Result := Count > 0;
end;

function TWorkbookDataRepository.GetTableNames: TArray<string>;
begin
  var Names: TRawUtf8DynArray;
  GetDatabase.GetTableNames(Names);
  Result := Names.AsStringArray;
end;

function TWorkbookDataRepository.GetRowCount(const ATableName: string): Int64;
begin
  GetDatabase.Execute(
    FormatUtf8('SELECT COUNT(*) FROM %', [QuoteSqlId(ATableName)]),
    Result);
end;

function TWorkbookDataRepository.GetColumnNames(const ATableName: string): TArray<string>;
begin
  var Names: TRawUtf8DynArray;
  // Use standard double-quote identifiers for special chars like !
  GetDatabase.GetFieldNames(Names, StringToUtf8(QuoteSqlId(ATableName)));
  Result := Names.AsStringArray;
end;

function TWorkbookDataRepository.GetDatabaseSize: Int64;
begin
  if TFile.Exists(FDatabasePath) then
    Result := TFile.GetSize(FDatabasePath)
  else
    Result := 0;
end;

function TWorkbookDataRepository.CreateProvider: IWorkbookProvider;
begin
  if SameText(FProviderName, 'Auto') then
    Result := TWorkbookProviderFactory.CreateProviderForFile(FWorkbookPath)
  else
    Result := TWorkbookProviderFactory.CreateProviderByName(FProviderName);
end;

end.
