unit XL7.Core.TableSimilarityAnalyzer;

/// <summary>
/// Table similarity analyzer for detecting MERGE/COMPARE/UNION suggestions
/// Analyzes table schemas and date columns to determine operation category
/// Phase 1: Schema matching (90%+ identical columns)
/// Phase 2: Date range analysis (overlapping vs disjoint)
/// Phase 3: Category determination (MERGE/COMPARE/UNION)
/// </summary>

interface

uses
  System.SysUtils,
  System.Math,
  System.StrUtils,
  System.Generics.Collections,
  mormot.core.base,
  mormot.core.text,
  XL7.Core.Types,
  XL7.Data.MetadataXML,
  XL7.Data.DataRepository,
  XL7.Utils.DateParser,
  OXmlPDOM;

type
  /// Main table similarity analyzer
  TTableSimilarityAnalyzer = class
  private
    FMetadata: TXL7MetadataXML;
    FDataFolder: string;

    /// Get all column names from a region
    function GetColumnNamesFromRegion(const ARegionKey: string): TArray<string>;

    /// Compare two column lists and return similarity score (0.0 to 1.0)
    function CompareColumnLists(
      const ACols1, ACols2: TArray<string>
    ): Double;

    /// Find date/time columns in a region
    function FindDateColumns(const ARegionKey: string): TArray<TDateColumnInfo>;

    /// Determine suggestion category based on schema match and date analysis
    function DetermineSuggestionCategory(
      const ADateCols1, ADateCols2: TArray<TDateColumnInfo>;
      const ASchemaMatch: Double
    ): TSuggestionCategory;

    /// Build quoted column list for SQL SELECT (e.g., "`col1`, `col2`, `col3`")
    function QuotedColumnList(const AColumns: TArray<string>): RawUtf8;

    /// Check if two regions have identical data (row-by-row comparison)
    function CheckForDuplicateData(
      const ARegion1Key, ARegion2Key: string;
      const ARowCount1, ARowCount2: Integer;
      out ADataMatchPercent: Double): Boolean;

  public
    constructor Create(
      AMetadata: TXL7MetadataXML;
      const ADataFolder: string
    );
    destructor Destroy; override;

    /// Analyze all table pairs for similarity and generate proposals
    /// Returns array of TJoinProposal with Category set to scMerge/scCompare/scUnion
    function AnalyzeTableSimilarity: TArray<TJoinProposal>;
  end;

implementation

uses
  mormot.core.unicode,
  mormot.db.raw.sqlite3;

const
  // Duplicate detection thresholds
  DUPLICATE_CHECK_MAX_ROWS = 1000;  // Only check data if row count <= this
  DUPLICATE_SCHEMA_THRESHOLD = 1.0; // Require 100% schema match
  DUPLICATE_DATA_THRESHOLD = 0.99;  // 99%+ data match (allows for minor floating point differences)

{ TTableSimilarityAnalyzer }

constructor TTableSimilarityAnalyzer.Create(
  AMetadata: TXL7MetadataXML;
  const ADataFolder: string
);
begin
  inherited Create;
  FMetadata := AMetadata;
  FDataFolder := ADataFolder;
end;

destructor TTableSimilarityAnalyzer.Destroy;
begin
  inherited Destroy;
end;

function TTableSimilarityAnalyzer.GetColumnNamesFromRegion(
  const ARegionKey: string
): TArray<string>;
begin
  Result := [];

  var RegionNode := FMetadata.FindRegionByKey(ARegionKey);
  if RegionNode = nil then
    Exit;

  // Use XPath to select all name nodes directly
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

function TTableSimilarityAnalyzer.CompareColumnLists(
  const ACols1, ACols2: TArray<string>
): Double;
begin
  // Edge cases
  if (Length(ACols1) = 0) or (Length(ACols2) = 0) then
    Exit(0.0);

  // Count matching column names (case-insensitive)
  var MatchCount := 0;
  for var Col1 in ACols1 do
    for var Col2 in ACols2 do
      if SameText(Col1, Col2) then
      begin
        Inc(MatchCount);
        Break;  // Each column matches at most once
      end;

  // Calculate similarity using minimum column count
  // (90% match means at least 90% of smaller table's columns match)
  var MinColCount := Min(Length(ACols1), Length(ACols2));
  Result := MatchCount / MinColCount;
end;

function TTableSimilarityAnalyzer.FindDateColumns(
  const ARegionKey: string
): TArray<TDateColumnInfo>;
begin
  Result := [];
  var DateCols := TList<TDateColumnInfo>.Create;
  try
    // Get database info
    var RegionNode := FMetadata.FindRegionByKey(ARegionKey);
    if RegionNode = nil then
      Exit;

    var Info := TWorkbookDataRepository.GetRegionDatabaseInfo(RegionNode, FDataFolder);
    if not Info.Valid then
      Exit;

    if not FileExists(Info.DatabasePath) then
      Exit;

    // Get column names
    var ColumnNames := GetColumnNamesFromRegion(ARegionKey);
    if Length(ColumnNames) = 0 then
      Exit;

    // Open database
    var DB := TSqlDatabase.Create(Info.DatabasePath);
    try
      // Check each column
      for var ColIdx := 0 to High(ColumnNames) do
      begin
        // Read column values (sample up to 100 rows)
        var SQL := FormatUtf8('SELECT `%` FROM `%` LIMIT 100',
          [ColumnNames[ColIdx], Info.TableName]);

        var Stmt: TSqlRequest;
        Stmt.Prepare(DB.DB, SQL);
        try
          var ColumnValues := TList<string>.Create;
          try
            while Stmt.Step = SQLITE_ROW do
            begin
              var Value: RawUtf8;
              Stmt.FieldUtf8(0, Value);
              ColumnValues.Add(Utf8ToString(Value));
            end;

            // Check if this column contains dates
            var DateFormat: string;
            if TDateParser.IsDateColumn(ColumnValues.ToArray, DateFormat) then
            begin
              // Parse the column
              var DateColInfo := TDateParser.ParseDateColumn(
                ColumnNames[ColIdx],
                ColIdx,
                ColumnValues.ToArray,
                DateFormat
              );
              DateCols.Add(DateColInfo);
            end;

          finally
            ColumnValues.Free;
          end;
        finally
          Stmt.Close;
        end;
      end;

      Result := DateCols.ToArray;
    finally
      DB.Free;
    end;
  finally
    DateCols.Free;
  end;
end;

function TTableSimilarityAnalyzer.DetermineSuggestionCategory(
  const ADateCols1, ADateCols2: TArray<TDateColumnInfo>;
  const ASchemaMatch: Double
): TSuggestionCategory;
begin
  // Default: MERGE (combine datasets)
  Result := scMerge;

  // No date columns found in either table
  if (Length(ADateCols1) = 0) and (Length(ADateCols2) = 0) then
    Exit(scMerge);  // Can't determine temporal relationship

  // Only one table has date column
  if (Length(ADateCols1) = 0) or (Length(ADateCols2) = 0) then
    Exit(scMerge);  // Assume different time slices

  // Both have date columns - compare ranges
  var Comparison := TDateParser.CompareDateRanges(ADateCols1[0], ADateCols2[0]);

  case Comparison of
    drcDisjoint:
      Result := scMerge;  // Non-overlapping time periods → MERGE

    drcOverlapping, drcIdentical:
      Result := scCompare;  // Overlapping data → COMPARE for changes
  end;
end;

function TTableSimilarityAnalyzer.AnalyzeTableSimilarity: TArray<TJoinProposal>;
begin
  Result := [];
  var Proposals := TList<TJoinProposal>.Create;
  try
    var AllRegions := FMetadata.GetAllRegions;
    if AllRegions.Count < 2 then  // Need at least 2 regions to compare
      Exit;

    // Compare all region pairs
    for var I := 0 to AllRegions.Count - 1 do
    begin
      for var J := I + 1 to AllRegions.Count - 1 do
      begin
        var Region1Node := AllRegions.Get(I);
        var Region2Node := AllRegions.Get(J);

        // Get natural keys
        var NaturalKeyNode: PXMLNode;
        if not Region1Node.FindChild('naturalkey', NaturalKeyNode) then
          Continue;
        var Region1Key := NaturalKeyNode.Text;

        if not Region2Node.FindChild('naturalkey', NaturalKeyNode) then
          Continue;
        var Region2Key := NaturalKeyNode.Text;

        // Get column lists
        var Cols1 := GetColumnNamesFromRegion(Region1Key);
        var Cols2 := GetColumnNamesFromRegion(Region2Key);

        // Compare schemas
        var SchemaMatch := CompareColumnLists(Cols1, Cols2);

        // Only consider if schema similarity >= 90%
        if SchemaMatch >= 0.90 then
        begin
          var Category: TSuggestionCategory;
          var DataMatchPercent: Double := 0.0;

          // Get row counts for duplicate detection
          var Info1 := TWorkbookDataRepository.GetRegionDatabaseInfo(Region1Node, FDataFolder);
          var Info2 := TWorkbookDataRepository.GetRegionDatabaseInfo(Region2Node, FDataFolder);

          var RowCount1: Integer := 0;
          var RowCount2: Integer := 0;

          if Info1.Valid and Info2.Valid then
          begin
            // Get row count for region 1
            var DB := TSqlDatabase.Create(Info1.DatabasePath);
            try
              var SQL := FormatUtf8('SELECT COUNT(*) FROM `%`', [Info1.TableName]);
              var Stmt: TSqlRequest;
              Stmt.Prepare(DB.DB, SQL);
              if Stmt.Step = SQLITE_ROW then
                RowCount1 := Stmt.FieldInt(0);
              Stmt.Close;
            finally
              DB.Free;
            end;

            // Get row count for region 2
            DB := TSqlDatabase.Create(Info2.DatabasePath);
            try
              var SQL := FormatUtf8('SELECT COUNT(*) FROM `%`', [Info2.TableName]);
              var Stmt: TSqlRequest;
              Stmt.Prepare(DB.DB, SQL);
              if Stmt.Step = SQLITE_ROW then
                RowCount2 := Stmt.FieldInt(0);
              Stmt.Close;
            finally
              DB.Free;
            end;
          end;

          // Check for exact duplicates (100% schema + identical data)
          if (SchemaMatch >= DUPLICATE_SCHEMA_THRESHOLD) and
             (RowCount1 = RowCount2) and
             (RowCount1 <= DUPLICATE_CHECK_MAX_ROWS) then
          begin
            if CheckForDuplicateData(Region1Key, Region2Key, RowCount1, RowCount2, DataMatchPercent) then
            begin
              // Found duplicate - create UNCHECKED proposal
              var Proposal := Default(TJoinProposal);
              Proposal.LeftRegionKey := Region1Key;
              Proposal.RightRegionKey := Region2Key;
              Proposal.LeftColumnName := '(duplicate)';
              Proposal.RightColumnName := '(duplicate)';
              Proposal.Category := scDuplicate;
              Proposal.MatchType := mtExactName;
              Proposal.Confidence := DataMatchPercent;  // 0.99-1.0
              Proposal.IsCompound := False;
              Proposal.Reason := Format(
                'DUPLICATE: Identical schema and %.1f%% data match (%d rows)',
                [DataMatchPercent * 100, RowCount1]
              );

              Proposals.Add(Proposal);
              Continue;  // Skip regular categorization
            end;
          end;

          // Regular categorization (not duplicate)
          // Find date columns
          var DateCols1 := FindDateColumns(Region1Key);
          var DateCols2 := FindDateColumns(Region2Key);

          // Determine category
          Category := DetermineSuggestionCategory(DateCols1, DateCols2, SchemaMatch);

          // Create proposal
          var Proposal := Default(TJoinProposal);
          Proposal.LeftRegionKey := Region1Key;
          Proposal.RightRegionKey := Region2Key;
          Proposal.LeftColumnName := '(schema match)';  // All columns
          Proposal.RightColumnName := '(schema match)';
          Proposal.Category := Category;
          Proposal.MatchType := mtExactName;
          Proposal.Confidence := SchemaMatch;
          Proposal.IsCompound := False;

          // Build reason string
          var DateInfo := '';
          if (Length(DateCols1) > 0) and (Length(DateCols2) > 0) then
          begin
            var Comparison := TDateParser.CompareDateRanges(DateCols1[0], DateCols2[0]);
            case Comparison of
              drcDisjoint: DateInfo := 'disjoint date ranges';
              drcOverlapping: DateInfo := 'overlapping date ranges';
              drcIdentical: DateInfo := 'identical date ranges';
            end;
          end
          else
            DateInfo := 'no date columns';

          Proposal.Reason := Format(
            '%s: %.0f%% schema similarity, %s',
            [SuggestionCategoryToString(Category).ToUpper,
             SchemaMatch * 100,
             DateInfo]
          );

          Proposals.Add(Proposal);
        end;
      end;
    end;

    Result := Proposals.ToArray;
  finally
    Proposals.Free;
  end;
end;

function TTableSimilarityAnalyzer.QuotedColumnList(const AColumns: TArray<string>): RawUtf8;
var
  QuotedCols: TArray<string>;
begin
  SetLength(QuotedCols, Length(AColumns));
  for var I := 0 to High(AColumns) do
    QuotedCols[I] := AColumns[I].QuotedString('`');  // TStringHelper - auto-escapes backticks

  Result := StringToUtf8(string.Join(', ', QuotedCols));
end;

function TTableSimilarityAnalyzer.CheckForDuplicateData(
  const ARegion1Key, ARegion2Key: string;
  const ARowCount1, ARowCount2: Integer;
  out ADataMatchPercent: Double): Boolean;
var
  DB1, DB2: TSqlDatabase;
  Info1, Info2: TRegionDatabaseInfo;
  Stmt1, Stmt2: TSqlRequest;
  SQL: RawUtf8;
  MatchingRows: Integer;
  TotalRows: Integer;
begin
  Result := False;
  ADataMatchPercent := 0.0;

  // Precondition checks
  if ARowCount1 <> ARowCount2 then
    Exit;  // Row counts must be identical

  if ARowCount1 > DUPLICATE_CHECK_MAX_ROWS then
    Exit;  // Too large to compare efficiently

  if ARowCount1 = 0 then
    Exit;  // Empty tables are not meaningful duplicates

  // Get database info for both regions
  var Region1Node := FMetadata.FindRegionByKey(ARegion1Key);
  var Region2Node := FMetadata.FindRegionByKey(ARegion2Key);

  Info1 := TWorkbookDataRepository.GetRegionDatabaseInfo(Region1Node, FDataFolder);
  Info2 := TWorkbookDataRepository.GetRegionDatabaseInfo(Region2Node, FDataFolder);

  if not (Info1.Valid and Info2.Valid) then
    Exit;

  // Open databases
  DB1 := TSqlDatabase.Create(Info1.DatabasePath);
  try
    DB2 := TSqlDatabase.Create(Info2.DatabasePath);
    try
      // Get column names (in order)
      var Columns := GetColumnNamesFromRegion(ARegion1Key);
      if Length(Columns) = 0 then
        Exit;

      // Build column list for SELECT
      var ColumnList := QuotedColumnList(Columns);

      // Compare row by row (ordered by ROWID for consistency)
      SQL := FormatUtf8(
        'SELECT % FROM `%` ORDER BY ROWID',
        [ColumnList, Info1.TableName]
      );
      Stmt1.Prepare(DB1.DB, SQL);

      SQL := FormatUtf8(
        'SELECT % FROM `%` ORDER BY ROWID',
        [ColumnList, Info2.TableName]
      );
      Stmt2.Prepare(DB2.DB, SQL);

      MatchingRows := 0;
      TotalRows := 0;

      // Compare row by row
      while (Stmt1.Step = SQLITE_ROW) and (Stmt2.Step = SQLITE_ROW) do
      begin
        Inc(TotalRows);

        // Compare all columns in this row
        var RowMatches := True;
        for var ColIdx := 0 to Length(Columns) - 1 do
        begin
          var Val1, Val2: RawUtf8;
          Stmt1.FieldUtf8(ColIdx, Val1);
          Stmt2.FieldUtf8(ColIdx, Val2);

          if Val1 <> Val2 then
          begin
            RowMatches := False;
            Break;
          end;
        end;

        if RowMatches then
          Inc(MatchingRows);
      end;

      Stmt1.Close;
      Stmt2.Close;

      // Calculate match percentage
      if TotalRows > 0 then
      begin
        ADataMatchPercent := MatchingRows / TotalRows;
        Result := ADataMatchPercent >= DUPLICATE_DATA_THRESHOLD;
      end;

    finally
      DB2.Free;
    end;
  finally
    DB1.Free;
  end;
end;

end.
