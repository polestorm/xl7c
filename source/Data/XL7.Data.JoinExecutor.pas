unit XL7.Data.JoinExecutor;

/// <summary>
/// Join execution engine - converts join proposals into executable SQL queries
/// Supports all join categories: scJoin, scMerge, scCompare, scUnion
/// Uses ATTACH DATABASE pattern for cross-workbook joins
/// </summary>

interface

uses
  System.SysUtils,
  System.Classes,
  System.Generics.Collections,
  System.Diagnostics,
  mormot.core.base,
  mormot.core.text,
  mormot.db.raw.sqlite3,
  XL7.Core.Types,
  XL7.Data.MetadataXML,
  XL7.Data.DataRepository,
  OXmlPDOM;

type
  /// Join executor engine
  TJoinExecutor = class
  private
    FMetadata: TXL7MetadataXML;
    FDataFolder: string;

    /// Get database info for a region
    function GetRegionDatabaseInfo(const ARegionKey: string): TRegionDatabaseInfo;

    /// Get all column names from a region
    function GetColumnNamesFromRegion(const ARegionKey: string): TArray<string>;

    /// Build quoted column list for SQL SELECT (e.g., "`col1`, `col2`, `col3`")
    function QuotedColumnList(const AColumns: TArray<string>): RawUtf8;

    /// Build ATTACH DATABASE statements for cross-database joins
    function BuildAttachStatements(
      const AProposal: TJoinProposal;
      out ADbAlias1, ADbAlias2: string
    ): TArray<RawUtf8>;

    /// Build SELECT clause (columns to retrieve)
    function BuildSelectClause(
      const AProposal: TJoinProposal;
      const ADbAlias1, ADbAlias2: string;
      AIncludeAll: Boolean
    ): RawUtf8;

    /// Build JOIN clause for scJoin category
    function BuildJoinClause(
      const AProposal: TJoinProposal;
      const ADbAlias1, ADbAlias2: string;
      AJoinType: TJoinType
    ): RawUtf8;

    /// Build UNION/UNION ALL clause for scMerge/scUnion
    function BuildUnionClause(
      const AProposal: TJoinProposal;
      const ADbAlias1, ADbAlias2: string;
      ADistinct: Boolean
    ): RawUtf8;

    /// Build EXCEPT clause for scCompare
    function BuildExceptClause(
      const AProposal: TJoinProposal;
      const ADbAlias1, ADbAlias2: string
    ): RawUtf8;

  public
    constructor Create(
      AMetadata: TXL7MetadataXML;
      const ADataFolder: string
    );
    destructor Destroy; override;

    /// Generate SQL for a single join proposal
    function GenerateJoinSQL(
      const AProposal: TJoinProposal;
      const AOptions: TJoinExecutionOptions
    ): RawUtf8;

    /// Execute join and return result
    function ExecuteJoin(
      const AProposal: TJoinProposal;
      const AOptions: TJoinExecutionOptions
    ): TJoinExecutionResult;

    /// Execute multiple joins (batch operation)
    function ExecuteJoins(
      const AProposals: TArray<TJoinProposal>;
      const AOptions: TJoinExecutionOptions
    ): TArray<TJoinExecutionResult>;
  end;

implementation

uses
  mormot.core.unicode,
  XL7.Data.ResultManager;

const
  // Database alias prefix for ATTACH statements
  DB_ALIAS_PREFIX = 'db';

{ TJoinExecutor }

constructor TJoinExecutor.Create(
  AMetadata: TXL7MetadataXML;
  const ADataFolder: string
);
begin
  inherited Create;
  FMetadata := AMetadata;
  FDataFolder := ADataFolder;
end;

destructor TJoinExecutor.Destroy;
begin
  inherited Destroy;
end;

function TJoinExecutor.GetRegionDatabaseInfo(const ARegionKey: string): TRegionDatabaseInfo;
begin
  var RegionNode := FMetadata.FindRegionByKey(ARegionKey);
  if RegionNode = nil then
  begin
    Result.Valid := False;
    Exit;
  end;

  Result := TWorkbookDataRepository.GetRegionDatabaseInfo(RegionNode, FDataFolder);
end;

function TJoinExecutor.GetColumnNamesFromRegion(const ARegionKey: string): TArray<string>;
begin
  Result := [];

  var RegionNode := FMetadata.FindRegionByKey(ARegionKey);
  if RegionNode = nil then
    Exit;

  var NameNodes := RegionNode.SelectNodes('columns/column/name');
  if (NameNodes = nil) or (NameNodes.Count = 0) then
    Exit;

  var ColumnNames := TList<string>.Create;
  try
    for var I := 0 to NameNodes.Count - 1 do
      ColumnNames.Add(NameNodes.Get(I).Text);

    Result := ColumnNames.ToArray;
  finally
    ColumnNames.Free;
  end;
end;

function TJoinExecutor.QuotedColumnList(const AColumns: TArray<string>): RawUtf8;
var
  QuotedCols: TArray<string>;
begin
  SetLength(QuotedCols, Length(AColumns));
  for var I := 0 to High(AColumns) do
    QuotedCols[I] := AColumns[I].QuotedString('`');

  Result := StringToUtf8(string.Join(', ', QuotedCols));
end;

function TJoinExecutor.BuildAttachStatements(
  const AProposal: TJoinProposal;
  out ADbAlias1, ADbAlias2: string
): TArray<RawUtf8>;
begin
  SetLength(Result, 0);

  var Info1 := GetRegionDatabaseInfo(AProposal.LeftRegionKey);
  var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);

  if not (Info1.Valid and Info2.Valid) then
    Exit;

  // Check if both regions are in the same database
  if SameText(Info1.DatabasePath, Info2.DatabasePath) then
  begin
    // Same database - no ATTACH needed
    ADbAlias1 := 'main';
    ADbAlias2 := 'main';
    Exit;
  end;

  // Different databases - need ATTACH
  ADbAlias1 := 'main';  // First database is the main connection
  ADbAlias2 := DB_ALIAS_PREFIX + '2';

  SetLength(Result, 1);
  Result[0] := FormatUtf8('ATTACH DATABASE ''%'' AS %', [StringToUtf8(Info2.DatabasePath), ADbAlias2]);
end;

function TJoinExecutor.BuildSelectClause(
  const AProposal: TJoinProposal;
  const ADbAlias1, ADbAlias2: string;
  AIncludeAll: Boolean
): RawUtf8;
begin
  if AIncludeAll then
  begin
    // SELECT * from both tables (with table prefix to avoid ambiguity)
    Result := FormatUtf8('a.*, b.*', []);
  end
  else
  begin
    // Only include join columns
    if AProposal.IsCompound then
    begin
      // Build list from column pairs
      var Cols := TStringList.Create;
      try
        for var Pair in AProposal.ColumnPairs do
        begin
          Cols.Add('a.' + Pair.LeftColumnName.QuotedString('`'));
          Cols.Add('b.' + Pair.RightColumnName.QuotedString('`'));
        end;
        Result := StringToUtf8(Cols.CommaText);
      finally
        Cols.Free;
      end;
    end
    else
    begin
      // Single column join
      Result := FormatUtf8('a.%, b.%',
        [StringToUtf8(AProposal.LeftColumnName.QuotedString('`')),
         StringToUtf8(AProposal.RightColumnName.QuotedString('`'))]);
    end;
  end;
end;

function TJoinExecutor.BuildJoinClause(
  const AProposal: TJoinProposal;
  const ADbAlias1, ADbAlias2: string;
  AJoinType: TJoinType
): RawUtf8;
begin
  var Info1 := GetRegionDatabaseInfo(AProposal.LeftRegionKey);
  var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);

  if not (Info1.Valid and Info2.Valid) then
  begin
    Result := '';
    Exit;
  end;

  // Determine JOIN keyword
  var JoinKeyword: RawUtf8;
  case AJoinType of
    jtInner: JoinKeyword := 'INNER JOIN';
    jtLeft:  JoinKeyword := 'LEFT JOIN';
    jtRight: JoinKeyword := 'RIGHT JOIN';
    jtFull:  JoinKeyword := 'FULL OUTER JOIN';
  end;

  // Build ON clause
  var OnClause: RawUtf8;
  if AProposal.IsCompound then
  begin
    // Multi-column join
    var Conditions := TStringList.Create;
    try
      Conditions.Delimiter := ' ';
      Conditions.StrictDelimiter := False;
      for var Pair in AProposal.ColumnPairs do
      begin
        Conditions.Add(Format('a.%s = b.%s',
          [Pair.LeftColumnName.QuotedString('`'),
           Pair.RightColumnName.QuotedString('`')]));
      end;
      OnClause := StringToUtf8(Conditions.DelimitedText.Replace(' ', ' AND ', [rfReplaceAll]));
    finally
      Conditions.Free;
    end;
  end
  else
  begin
    // Single-column join
    OnClause := FormatUtf8('a.% = b.%',
      [StringToUtf8(AProposal.LeftColumnName.QuotedString('`')),
       StringToUtf8(AProposal.RightColumnName.QuotedString('`'))]);
  end;

  // Build full query
  var SelectClause := BuildSelectClause(AProposal, ADbAlias1, ADbAlias2, True);

  Result := FormatUtf8(
    'SELECT % FROM %.% a % %.% b ON %',
    [SelectClause,
     StringToUtf8(ADbAlias1),
     StringToUtf8(Info1.TableName.QuotedString('`')),
     JoinKeyword,
     StringToUtf8(ADbAlias2),
     StringToUtf8(Info2.TableName.QuotedString('`')),
     OnClause]);
end;

function TJoinExecutor.BuildUnionClause(
  const AProposal: TJoinProposal;
  const ADbAlias1, ADbAlias2: string;
  ADistinct: Boolean
): RawUtf8;
begin
  var Info1 := GetRegionDatabaseInfo(AProposal.LeftRegionKey);
  var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);

  if not (Info1.Valid and Info2.Valid) then
  begin
    Result := '';
    Exit;
  end;

  // Get column names (must be identical for UNION)
  var Columns := GetColumnNamesFromRegion(AProposal.LeftRegionKey);
  var ColumnList := QuotedColumnList(Columns);

  var UnionKeyword: RawUtf8;
  if ADistinct then
    UnionKeyword := 'UNION'
  else
    UnionKeyword := 'UNION ALL';

  Result := FormatUtf8(
    'SELECT % FROM %.% % SELECT % FROM %.%',
    [ColumnList,
     StringToUtf8(ADbAlias1),
     StringToUtf8(Info1.TableName.QuotedString('`')),
     UnionKeyword,
     ColumnList,
     StringToUtf8(ADbAlias2),
     StringToUtf8(Info2.TableName.QuotedString('`'))]);
end;

function TJoinExecutor.BuildExceptClause(
  const AProposal: TJoinProposal;
  const ADbAlias1, ADbAlias2: string
): RawUtf8;
begin
  var Info1 := GetRegionDatabaseInfo(AProposal.LeftRegionKey);
  var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);

  if not (Info1.Valid and Info2.Valid) then
  begin
    Result := '';
    Exit;
  end;

  // Get column names
  var Columns := GetColumnNamesFromRegion(AProposal.LeftRegionKey);
  var ColumnList := QuotedColumnList(Columns);

  Result := FormatUtf8(
    'SELECT % FROM %.% EXCEPT SELECT % FROM %.%',
    [ColumnList,
     StringToUtf8(ADbAlias1),
     StringToUtf8(Info1.TableName.QuotedString('`')),
     ColumnList,
     StringToUtf8(ADbAlias2),
     StringToUtf8(Info2.TableName.QuotedString('`'))]);
end;

function TJoinExecutor.GenerateJoinSQL(
  const AProposal: TJoinProposal;
  const AOptions: TJoinExecutionOptions
): RawUtf8;
begin
  Result := '';

  // Skip duplicate proposals (informational only)
  if AProposal.Category = scDuplicate then
    Exit;

  var DbAlias1, DbAlias2: string;
  var AttachStatements := BuildAttachStatements(AProposal, DbAlias1, DbAlias2);

  // Generate main query based on category
  var MainQuery: RawUtf8;
  case AProposal.Category of
    scJoin:
      MainQuery := BuildJoinClause(AProposal, DbAlias1, DbAlias2, AOptions.JoinType);

    scMerge:
      MainQuery := BuildUnionClause(AProposal, DbAlias1, DbAlias2, False);  // UNION ALL

    scUnion:
      MainQuery := BuildUnionClause(AProposal, DbAlias1, DbAlias2, True);   // UNION

    scCompare:
      MainQuery := BuildExceptClause(AProposal, DbAlias1, DbAlias2);
  end;

  if MainQuery = '' then
    Exit;

  // Combine ATTACH + query
  var FullSQL := TStringList.Create;
  try
    for var AttachStmt in AttachStatements do
      FullSQL.Add(Utf8ToString(AttachStmt));

    FullSQL.Add(Utf8ToString(MainQuery));

    Result := StringToUtf8(FullSQL.Text);
  finally
    FullSQL.Free;
  end;
end;

function TJoinExecutor.ExecuteJoin(
  const AProposal: TJoinProposal;
  const AOptions: TJoinExecutionOptions
): TJoinExecutionResult;
begin
  Result.Success := False;
  Result.ErrorMessage := '';
  Result.ResultTableName := '';
  Result.ResultDatabasePath := '';
  Result.RowCount := 0;
  Result.ExecutionTimeMs := 0;

  // Skip duplicate proposals
  if AProposal.Category = scDuplicate then
  begin
    Result.ErrorMessage := 'Duplicate proposals are informational only and cannot be executed';
    Exit;
  end;

  var Stopwatch := TStopwatch.StartNew;

  try
    // Get database info for left region (primary database)
    var Info1 := GetRegionDatabaseInfo(AProposal.LeftRegionKey);
    if not Info1.Valid then
    begin
      Result.ErrorMessage := 'Invalid left region: ' + AProposal.LeftRegionKey;
      Exit;
    end;

    // Generate SQL
    var SQL := GenerateJoinSQL(AProposal, AOptions);
    if SQL = '' then
    begin
      Result.ErrorMessage := 'Failed to generate SQL for join';
      Exit;
    end;

    // Determine result database path
    var ResultDbPath: string;
    if AOptions.CreatePermanentTable then
    begin
      // Use dedicated results database
      var ResultMgr := TResultManager.Create(FMetadata, FDataFolder);
      try
        ResultDbPath := ResultMgr.EnsureResultDatabase;
      finally
        ResultMgr.Free;
      end;
    end
    else
    begin
      // Use source database for temporary results
      ResultDbPath := Info1.DatabasePath;
    end;

    // Generate result table name
    var ResultTableName: string;
    if AOptions.ResultTableName <> '' then
      ResultTableName := AOptions.ResultTableName
    else
    begin
      // Auto-generate from regions
      // Include table names (worksheet+cell) to avoid collisions when
      // multiple regions from the same workbook produce different joins
      var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);
      var Desc := Format('%s_%s_x_%s_%s', [
        ExtractFileName(ChangeFileExt(Info1.WorkbookPath, '')),
        Info1.TableName,
        ExtractFileName(ChangeFileExt(Info2.WorkbookPath, '')),
        Info2.TableName]);
      ResultTableName := TResultManager.GenerateResultTableName(Desc);
    end;

    // Open result database
    var DB := TSqlDatabase.Create(ResultDbPath);
    try
      // Build ATTACH statements (for source databases)
      var DbAlias1, DbAlias2: string;
      var AttachStatements := BuildAttachStatements(AProposal, DbAlias1, DbAlias2);

      // If result database is different from source, attach sources
      if not SameText(ResultDbPath, Info1.DatabasePath) then
      begin
        // Attach both source databases to result database
        SetLength(AttachStatements, 2);
        AttachStatements[0] := FormatUtf8('ATTACH DATABASE ''%'' AS db1', [StringToUtf8(Info1.DatabasePath)]);

        var Info2 := GetRegionDatabaseInfo(AProposal.RightRegionKey);
        DbAlias1 := 'db1';
        if SameText(Info1.DatabasePath, Info2.DatabasePath) then
        begin
          AttachStatements[1] := '';  // Same database, already attached as db1
          DbAlias2 := 'db1';
        end
        else
        begin
          AttachStatements[1] := FormatUtf8('ATTACH DATABASE ''%'' AS db2', [StringToUtf8(Info2.DatabasePath)]);
          DbAlias2 := 'db2';
        end;
      end;

      // Build main SELECT query
      var SelectQuery: RawUtf8;
      case AProposal.Category of
        scJoin:
          SelectQuery := BuildJoinClause(AProposal, DbAlias1, DbAlias2, AOptions.JoinType);
        scMerge:
          SelectQuery := BuildUnionClause(AProposal, DbAlias1, DbAlias2, False);
        scUnion:
          SelectQuery := BuildUnionClause(AProposal, DbAlias1, DbAlias2, True);
        scCompare:
          SelectQuery := BuildExceptClause(AProposal, DbAlias1, DbAlias2);
      end;

      // Execute ATTACH statements
      for var AttachStmt in AttachStatements do
      begin
        if AttachStmt <> '' then
          DB.Execute(AttachStmt);
      end;

      // Create result table with SELECT results
      var CreateTableSQL := FormatUtf8('CREATE TABLE % AS %',
        [StringToUtf8(ResultTableName.QuotedString('`')), SelectQuery]);

      DB.Execute(CreateTableSQL);

      // Count rows in result table
      var CountSQL := FormatUtf8('SELECT COUNT(*) FROM %',
        [StringToUtf8(ResultTableName.QuotedString('`'))]);
      var Stmt: TSqlRequest;
      Stmt.Prepare(DB.DB, CountSQL);
      try
        if Stmt.Step = SQLITE_ROW then
          Result.RowCount := Stmt.FieldInt(0);
      finally
        Stmt.Close;
      end;

      // Register result in metadata (if permanent)
      if AOptions.CreatePermanentTable then
      begin
        var ResultMgr := TResultManager.Create(FMetadata, FDataFolder);
        try
          var Info: TResultTableInfo;
          Info.TableName := ResultTableName;
          Info.DatabasePath := ResultDbPath;
          Info.LeftRegionKey := AProposal.LeftRegionKey;
          Info.RightRegionKey := AProposal.RightRegionKey;
          Info.CreatedAt := Now;
          Info.RowCount := Result.RowCount;
          Info.IsPermanent := True;

          ResultMgr.RegisterResult(Info);
        finally
          ResultMgr.Free;
        end;
      end;

      Result.Success := True;
      Result.ResultTableName := ResultTableName;
      Result.ResultDatabasePath := ResultDbPath;
      Result.ExecutionTimeMs := Stopwatch.ElapsedMilliseconds;

    finally
      DB.Free;
    end;

  except
    on E: Exception do
    begin
      Result.Success := False;
      Result.ErrorMessage := E.Message;
    end;
  end;

  Stopwatch.Stop;
  Result.ExecutionTimeMs := Stopwatch.ElapsedMilliseconds;
end;

function TJoinExecutor.ExecuteJoins(
  const AProposals: TArray<TJoinProposal>;
  const AOptions: TJoinExecutionOptions
): TArray<TJoinExecutionResult>;
begin
  SetLength(Result, Length(AProposals));

  for var I := 0 to High(AProposals) do
    Result[I] := ExecuteJoin(AProposals[I], AOptions);
end;

end.
