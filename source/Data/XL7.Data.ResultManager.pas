unit XL7.Data.ResultManager;

/// <summary>
/// Result table management - tracks and manages query result tables
/// Handles both temporary and permanent result tables
/// Provides metadata tracking and cleanup functionality
/// </summary>

interface

uses
  System.SysUtils,
  System.IOUtils,
  System.DateUtils,
  System.Generics.Collections,
  XL7.Core.Types,
  XL7.Data.MetadataXML,
  OXmlPDOM,
  OXmlUtils,
  mormot.db.raw.sqlite3;

type
  /// Result table manager
  TResultManager = class
  private
    FMetadata: TXL7MetadataXML;
    FDataFolder: string;

    /// Get path to results database
    function GetResultsDatabasePath: string;

  public
    constructor Create(
      AMetadata: TXL7MetadataXML;
      const ADataFolder: string
    );
    destructor Destroy; override;

    /// Generate unique result table name based on description
    class function GenerateResultTableName(const ADescription: string): string;

    /// Create result database if not exists
    function EnsureResultDatabase: string;  // Returns path to results.xl7data

    /// Register result in metadata
    procedure RegisterResult(const AInfo: TResultTableInfo);

    /// Get all tracked results from metadata
    function GetAllResults: TArray<TResultTableInfo>;

    /// Delete temporary results (not tracked in metadata)
    procedure CleanupTemporaryResults;

    /// Delete specific result table
    procedure DeleteResult(const ATableName: string);
  end;

implementation

uses
  System.Hash,
  mormot.core.base,
  mormot.core.text,
  mormot.core.unicode;

const
  RESULTS_DATABASE_NAME = 'results.xl7data';
  TEMP_RESULT_PREFIX = 'temp_result_';
  PERM_RESULT_PREFIX = 'result_';

{ TResultManager }

constructor TResultManager.Create(
  AMetadata: TXL7MetadataXML;
  const ADataFolder: string
);
begin
  inherited Create;
  FMetadata := AMetadata;
  FDataFolder := ADataFolder;
end;

destructor TResultManager.Destroy;
begin
  inherited Destroy;
end;

function TResultManager.GetResultsDatabasePath: string;
begin
  Result := TPath.Combine(FDataFolder, RESULTS_DATABASE_NAME);
end;

class function TResultManager.GenerateResultTableName(const ADescription: string): string;
begin
  // Sanitize description (remove invalid chars)
  var SafeDesc := ADescription;
  SafeDesc := SafeDesc.Replace(' ', '_', [rfReplaceAll]);
  SafeDesc := SafeDesc.Replace('-', '_', [rfReplaceAll]);
  SafeDesc := SafeDesc.Replace('.', '_', [rfReplaceAll]);
  SafeDesc := SafeDesc.Replace(':', '_', [rfReplaceAll]);
  SafeDesc := SafeDesc.Replace('/', '_', [rfReplaceAll]);
  SafeDesc := SafeDesc.Replace('\', '_', [rfReplaceAll]);

  // 6-char hash of full description for uniqueness (computed before truncation)
  var Hash := Copy(THashMD5.GetHashString(SafeDesc), 1, 6).ToUpper;

  // Truncate readable part, leave room for prefix + hash suffix
  // Format: result_Description_HASH (max ~55 chars)
  if SafeDesc.Length > 45 then
    SafeDesc := SafeDesc.Substring(0, 45);

  Result := Format('%s%s_%s', [PERM_RESULT_PREFIX, SafeDesc, Hash]);
end;

function TResultManager.EnsureResultDatabase: string;
begin
  Result := GetResultsDatabasePath;

  // Create database file if it doesn't exist
  if not FileExists(Result) then
  begin
    var DB := TSqlDatabase.Create(Result);
    try
      // Database created automatically
    finally
      DB.Free;
    end;
  end;
end;

procedure TResultManager.RegisterResult(const AInfo: TResultTableInfo);
begin
  // Ensure the database exists if permanent
  if AInfo.IsPermanent then
    EnsureResultDatabase;

  // Add result to metadata XML
  FMetadata.AddQueryResult(
    AInfo.TableName,
    AInfo.DatabasePath,
    AInfo.LeftRegionKey,
    AInfo.RightRegionKey,
    AInfo.RowCount,
    AInfo.IsPermanent
  );

  // Save metadata
  FMetadata.Save;
end;

function TResultManager.GetAllResults: TArray<TResultTableInfo>;
begin
  var Nodes := FMetadata.GetAllQueryResults;
  if (Nodes = nil) or (Nodes.Count = 0) then
  begin
    SetLength(Result, 0);
    Exit;
  end;

  SetLength(Result, Nodes.Count);

  for var I := 0 to Nodes.Count - 1 do
  begin
    var Node := Nodes.Get(I);
    var Info: TResultTableInfo;

    Info.TableName := Node.GetAttribute('name');
    Info.IsPermanent := StrToBoolDef(Node.GetAttribute('permanent'), False);

    // Get child elements
    var DbNode: PXMLNode;
    if Node.FindChild('database', DbNode) then
      Info.DatabasePath := DbNode.Text;

    var CreatedNode: PXMLNode;
    if Node.FindChild('created', CreatedNode) then
    begin
      // Parse ISO 8601 datetime using built-in Delphi function
      try
        Info.CreatedAt := ISO8601ToDate(CreatedNode.Text);
      except
        Info.CreatedAt := Now;  // Fallback if parsing fails
      end;
    end;

    var RowCountNode: PXMLNode;
    if Node.FindChild('rowcount', RowCountNode) then
      Info.RowCount := StrToInt64Def(RowCountNode.Text, 0);

    // Get source proposal info
    var SourceNode: PXMLNode;
    if Node.FindChild('sourceproposal', SourceNode) then
    begin
      var LeftNode, RightNode: PXMLNode;
      if SourceNode.FindChild('leftregion', LeftNode) then
        Info.LeftRegionKey := LeftNode.Text;

      if SourceNode.FindChild('rightregion', RightNode) then
        Info.RightRegionKey := RightNode.Text;
    end;

    Result[I] := Info;
  end;
end;

procedure TResultManager.CleanupTemporaryResults;
begin
  // Temporary tables in SQLite are automatically deleted when connection closes
  // No action needed for true temporary tables

  // If we stored "permanent temps" in results database with temp_ prefix, clean them here
  var ResultsDB := GetResultsDatabasePath;
  if not FileExists(ResultsDB) then
    Exit;

  var DB := TSqlDatabase.Create(ResultsDB);
  try
    // Get list of temp tables
    var SQL: RawUtf8 := 'SELECT name FROM sqlite_master WHERE type=''table'' AND name LIKE ''temp_%''';
    var Stmt: TSqlRequest;
    Stmt.Prepare(DB.DB, SQL);

    var TablesToDelete := TList<string>.Create;
    try
      while Stmt.Step = SQLITE_ROW do
      begin
        var TableName: RawUtf8;
        Stmt.FieldUtf8(0, TableName);
        TablesToDelete.Add(Utf8ToString(TableName));
      end;
      Stmt.Close;

      // Delete each temp table
      for var TableName in TablesToDelete do
      begin
        var DropSQL := FormatUtf8('DROP TABLE IF EXISTS %',
          [StringToUtf8(TableName.QuotedString('`'))]);
        DB.Execute(DropSQL);
      end;

    finally
      TablesToDelete.Free;
    end;

  finally
    DB.Free;
  end;
end;

procedure TResultManager.DeleteResult(const ATableName: string);
begin
  // Delete from database
  var ResultsDB := GetResultsDatabasePath;
  if FileExists(ResultsDB) then
  begin
    var DB := TSqlDatabase.Create(ResultsDB);
    try
      var SQL := FormatUtf8('DROP TABLE IF EXISTS %',
        [StringToUtf8(ATableName.QuotedString('`'))]);
      DB.Execute(SQL);
    finally
      DB.Free;
    end;
  end;

  // Remove from metadata XML
  FMetadata.DeleteQueryResult(ATableName);
  FMetadata.Save;
end;

end.
