unit XL7.Core.JoinAnalyzer;

/// <summary>
/// Automatic join analysis for XL7 - detects potential table relationships
/// Analyzes column names, data types, and value patterns to propose join candidates
/// Phase 2: Column name matching (exact + fuzzy with Levenshtein distance)
/// Phase 3: Data pattern analysis (cardinality, uniqueness, value overlap)
/// </summary>

interface

uses
  System.SysUtils,
  System.Math,
  System.StrUtils,
  System.Generics.Collections,
  System.Generics.Defaults,
  XL7.Core.Types,  // TMatchType, TColumnInfo, TColumnPair, TJoinProposal
  XL7.Data.MetadataXML,
  XL7.Data.DataRepository,
  XL7.Core.TableSimilarityAnalyzer,
  OXmlPDOM,
  OXmlUtils;  // For ISOStrToBoolDef

type

  /// Column statistics for data analysis
  TColumnStats = record
    ColumnInfo: TColumnInfo;
    DistinctCount: Integer;    // Number of unique values
    TotalCount: Integer;       // Total rows
    NullCount: Integer;        // NULL values
    Cardinality: Double;       // DistinctCount / TotalCount
    IsUnique: Boolean;         // Likely primary key
    SampleValues: TArray<string>;  // Top 100 most frequent values
  end;

  /// Main join analysis engine
  TJoinAnalyzer = class
  private
    FMetadata: TXL7MetadataXML;
    FDataFolder: string;
    FProposals: TList<TJoinProposal>;
    FSimilarityAnalyzer: TTableSimilarityAnalyzer;

    /// Extract all columns from all regions in metadata
    function ExtractAllColumns: TList<TColumnInfo>;

    /// Compare two columns for name similarity
    function CompareColumnNames(
      const AName1, AName2: string;
      out Confidence: Double): Boolean;

    /// Calculate fuzzy string similarity (Levenshtein distance)
    function FuzzyMatch(const S1, S2: string): Double;

    /// Convert match type to string for XML storage
    function MatchTypeToString(const AMatchType: TMatchType): string;

    /// Get database path and table name for a region
    function GetRegionDatabaseInfo(const ARegionKey: string): TRegionDatabaseInfo;

    /// Collect statistics for a column (cardinality, uniqueness, samples)
    function CollectColumnStats(const AColumnInfo: TColumnInfo): TColumnStats;

    /// Analyze value overlap between two columns
    function AnalyzeValueOverlap(
      const ACol1, ACol2: TColumnInfo;
      out OverlapPercent: Double): Boolean;

    /// Check if XML node is enabled (default True if attribute missing)
    function IsNodeEnabled(ANode: PXMLNode): Boolean;

    /// Calculate header similarity between two regions (parallel dataset detection)
    function CalculateHeaderSimilarity(
      const ARegion1Key, ARegion2Key: string): Double;

    /// Build bidirectional group key for table pair (for compound key grouping)
    function BuildGroupKey(const ALeft, ARight: string): string;

    /// Create compound join proposal from grouped column pairs
    function CreateCompoundProposal(AGroup: TList<TJoinProposal>): TJoinProposal;

    /// Sort proposals by category then confidence
    procedure SortProposals;

  public
    constructor Create(
      AMetadata: TXL7MetadataXML;
      const ADataFolder: string);
    destructor Destroy; override;

    /// Analyze all regions and generate join proposals
    procedure AnalyzeAllRegions;

    /// Enhance proposals with data pattern analysis (slower, optional)
    procedure EnhanceProposalsWithDataAnalysis;

    /// Get all join proposals sorted by confidence
    function GetProposals: TArray<TJoinProposal>;

    /// Save proposals to metadata XML
    procedure SaveProposalsToMetadata;
  end;

implementation

uses
  mormot.core.base,
  mormot.core.text,
  mormot.core.unicode,
  mormot.db.raw.sqlite3;

{ TJoinAnalyzer }

constructor TJoinAnalyzer.Create(
  AMetadata: TXL7MetadataXML;
  const ADataFolder: string);
begin
  inherited Create;
  FMetadata := AMetadata;
  FDataFolder := ADataFolder;
  FProposals := TList<TJoinProposal>.Create;
  FSimilarityAnalyzer := TTableSimilarityAnalyzer.Create(AMetadata, ADataFolder);
end;

destructor TJoinAnalyzer.Destroy;
begin
  FSimilarityAnalyzer.Free;
  FProposals.Free;
  inherited Destroy;
end;

function TJoinAnalyzer.MatchTypeToString(const AMatchType: TMatchType): string;
begin
  case AMatchType of
    mtExactName: Result := 'ExactName';
    mtFuzzyName: Result := 'FuzzyName';
    mtDataPattern: Result := 'DataPattern';
  else
    Result := 'Unknown';
  end;
end;

function TJoinAnalyzer.IsNodeEnabled(ANode: PXMLNode): Boolean;
begin
  if ANode = nil then
    Exit(False);

  // Default to True if attribute doesn't exist (backward compatibility)
  Result := ISOStrToBoolDef(ANode.GetAttribute('enabled'), True);
end;

function TJoinAnalyzer.FuzzyMatch(const S1, S2: string): Double;
var
  Matrix: array of array of Integer;
  I, J, Cost: Integer;
  Distance: Integer;
begin
  if S1 = S2 then
    Exit(1.0);

  if (S1 = '') or (S2 = '') then
    Exit(0.0);

  // Initialize Levenshtein distance matrix
  SetLength(Matrix, Length(S1) + 1, Length(S2) + 1);

  for I := 0 to Length(S1) do
    Matrix[I][0] := I;
  for J := 0 to Length(S2) do
    Matrix[0][J] := J;

  // Calculate distances
  for I := 1 to Length(S1) do
  begin
    for J := 1 to Length(S2) do
    begin
      if S1[I] = S2[J] then
        Cost := 0
      else
        Cost := 1;

      Matrix[I][J] := Min(
        Matrix[I-1][J] + 1,      // Deletion
        Min(
          Matrix[I][J-1] + 1,    // Insertion
          Matrix[I-1][J-1] + Cost // Substitution
        )
      );
    end;
  end;

  Distance := Matrix[Length(S1)][Length(S2)];

  // Convert to similarity score (0.0 to 1.0)
  Result := 1.0 - (Distance / Max(Length(S1), Length(S2)));
end;

function TJoinAnalyzer.CompareColumnNames(
  const AName1, AName2: string;
  out Confidence: Double): Boolean;
begin
  Result := False;

  // Exact match (case-insensitive)
  if SameText(AName1, AName2) then
  begin
    Confidence := 0.95;  // 95% confidence for exact match
    Result := True;
    Exit;
  end;

  // Fuzzy match using Levenshtein distance
  var Similarity := FuzzyMatch(AName1, AName2);

  // Consider it a match if similarity > 70%
  if Similarity > 0.70 then
  begin
    Confidence := Similarity * 0.85;  // Scale down slightly
    Result := True;
    Exit;
  end;

  // Check for common patterns:
  // "CustomerID" vs "CustID"
  // "OrderNumber" vs "OrderNo"
  if (Pos('ID', AName1.ToUpper) > 0) and (Pos('ID', AName2.ToUpper) > 0) then
  begin
    var BaseSim := FuzzyMatch(
      AName1.Replace('ID', '', [rfIgnoreCase]),
      AName2.Replace('ID', '', [rfIgnoreCase])
    );
    if BaseSim > 0.70 then
    begin
      Confidence := BaseSim * 0.75;  // Lower confidence for partial matches
      Result := True;
      Exit;
    end;
  end;
end;

function TJoinAnalyzer.CalculateHeaderSimilarity(
  const ARegion1Key, ARegion2Key: string): Double;
var
  Cols1, Cols2: TList<TColumnInfo>;
  AllColumns: TList<TColumnInfo>;
  I, J: Integer;
  MatchCount: Integer;
  MinColCount: Integer;
begin
  // Extract all columns from both regions
  AllColumns := ExtractAllColumns;
  try
    Cols1 := TList<TColumnInfo>.Create;
    Cols2 := TList<TColumnInfo>.Create;
    try
      // Filter columns by region key
      for I := 0 to AllColumns.Count - 1 do
      begin
        if AllColumns[I].RegionKey = ARegion1Key then
          Cols1.Add(AllColumns[I])
        else if AllColumns[I].RegionKey = ARegion2Key then
          Cols2.Add(AllColumns[I]);
      end;

      // Edge cases
      if (Cols1.Count = 0) or (Cols2.Count = 0) then
        Exit(0.0);

      // Count matching column names (case-insensitive)
      MatchCount := 0;
      for I := 0 to Cols1.Count - 1 do
        for J := 0 to Cols2.Count - 1 do
          if SameText(Cols1[I].Name, Cols2[J].Name) then
          begin
            Inc(MatchCount);
            Break;  // Each column matches at most once
          end;

      // Calculate similarity using minimum column count
      MinColCount := Min(Cols1.Count, Cols2.Count);
      Result := MatchCount / MinColCount;

    finally
      Cols2.Free;
      Cols1.Free;
    end;
  finally
    AllColumns.Free;
  end;
end;

function TJoinAnalyzer.BuildGroupKey(const ALeft, ARight: string): string;
begin
  // Create bidirectional key: always sort to ensure A->B and B->A get same key
  if CompareText(ALeft, ARight) < 0 then
    Result := ALeft + '||' + ARight
  else
    Result := ARight + '||' + ALeft;
end;

function TJoinAnalyzer.CreateCompoundProposal(AGroup: TList<TJoinProposal>): TJoinProposal;
var
  I: Integer;
  TotalConf: Double;
begin
  if AGroup.Count = 0 then
    raise Exception.Create('Cannot create compound proposal from empty group');

  // Start with first proposal's region keys
  Result := AGroup[0];
  Result.IsCompound := True;
  SetLength(Result.ColumnPairs, AGroup.Count);

  // Collect all column pairs
  TotalConf := 0.0;
  for I := 0 to AGroup.Count - 1 do
  begin
    Result.ColumnPairs[I].LeftColumnName := AGroup[I].LeftColumnName;
    Result.ColumnPairs[I].RightColumnName := AGroup[I].RightColumnName;
    Result.ColumnPairs[I].LeftColumnInfo := AGroup[I].LeftColumnInfo;
    Result.ColumnPairs[I].RightColumnInfo := AGroup[I].RightColumnInfo;
    Result.ColumnPairs[I].Confidence := AGroup[I].Confidence;  // Store per-pair
    Result.ColumnPairs[I].MatchType := AGroup[I].MatchType;    // Store per-pair
    TotalConf := TotalConf + AGroup[I].Confidence;
  end;

  // Calculate average confidence for parent node display
  Result.Confidence := TotalConf / AGroup.Count;
  Result.Reason := Format('Compound key match: %d column pairs (avg %.0f%% confidence)',
    [AGroup.Count, Result.Confidence * 100]);
end;

function TJoinAnalyzer.ExtractAllColumns: TList<TColumnInfo>;
var
  Workbooks: IXMLNodeList;
  WorkbookNode, WorksheetNode, RegionNode, ColumnsNode, ColumnNode: PXMLNode;
  Worksheets, Regions, Columns: IXMLNodeList;
  I, J, K, L: Integer;
  ColInfo: TColumnInfo;
  RegionKey: string;
begin
  Result := TList<TColumnInfo>.Create;

  // Get all workbooks
  Workbooks := FMetadata.GetAllWorkbooks;
  if Workbooks.Count = 0 then
    Exit;

  // Iterate through all workbooks
  for I := 0 to Workbooks.Count - 1 do
  begin
    WorkbookNode := Workbooks.Get(I);

    // Skip disabled workbooks
    if not IsNodeEnabled(WorkbookNode) then
      Continue;

    // Get all worksheets in this workbook
    Worksheets := WorkbookNode.SelectNodes('worksheets/worksheet');
    if (Worksheets = nil) or (Worksheets.Count = 0) then
      Continue;

    for J := 0 to Worksheets.Count - 1 do
    begin
      WorksheetNode := Worksheets.Get(J);

      // Skip disabled worksheets
      if not IsNodeEnabled(WorksheetNode) then
        Continue;

      // Get all regions in this worksheet
      Regions := WorksheetNode.SelectNodes('regions/region');
      if (Regions = nil) or (Regions.Count = 0) then
        Continue;

      for K := 0 to Regions.Count - 1 do
      begin
        RegionNode := Regions.Get(K);

        // Skip disabled regions
        if not IsNodeEnabled(RegionNode) then
          Continue;

        // Get natural key for this region
        var NaturalKeyNode: PXMLNode;
        if RegionNode.FindChild('naturalkey', NaturalKeyNode) then
          RegionKey := NaturalKeyNode.Text
        else
          Continue;

        // Get columns for this region
        if not RegionNode.FindChild('columns', ColumnsNode) then
          Continue;

        Columns := ColumnsNode.SelectNodes('column');
        if (Columns = nil) or (Columns.Count = 0) then
          Continue;

        // Extract each column
        for L := 0 to Columns.Count - 1 do
        begin
          ColumnNode := Columns.Get(L);

          ColInfo.Index := L;
          ColInfo.RegionKey := RegionKey;

          // Get column name
          var NameNode, TypeNode: PXMLNode;
          if ColumnNode.FindChild('name', NameNode) then
            ColInfo.Name := NameNode.Text
          else
            Continue;

          // Get column data type
          if ColumnNode.FindChild('datatype', TypeNode) then
            ColInfo.DataType := TypeNode.Text
          else
            ColInfo.DataType := 'TEXT';  // Default

          Result.Add(ColInfo);
        end;
      end;
    end;
  end;
end;

procedure TJoinAnalyzer.AnalyzeAllRegions;
var
  IndividualMatches: TList<TJoinProposal>;
  GroupedProposals: TDictionary<string, TList<TJoinProposal>>;
  GroupKey: string;
  Group: TList<TJoinProposal>;
begin
  FProposals.Clear;

  // Extract all columns from metadata
  var AllColumns := ExtractAllColumns;
  IndividualMatches := TList<TJoinProposal>.Create;
  try
    // PHASE 1: Detect all individual column matches (existing logic)
    for var I := 0 to AllColumns.Count - 1 do
    begin
      for var J := I + 1 to AllColumns.Count - 1 do
      begin
        var Col1 := AllColumns[I];
        var Col2 := AllColumns[J];

        // Skip if same region
        if Col1.RegionKey = Col2.RegionKey then
          Continue;

        // Compare column names
        var Confidence: Double;
        if CompareColumnNames(Col1.Name, Col2.Name, Confidence) then
        begin
          var Match: TJoinProposal;
          Match.LeftRegionKey := Col1.RegionKey;
          Match.RightRegionKey := Col2.RegionKey;
          Match.LeftColumnName := Col1.Name;
          Match.RightColumnName := Col2.Name;
          Match.Category := scJoin;  // Default: foreign key relationship
          if Confidence >= 0.95 then
            Match.MatchType := mtExactName
          else
            Match.MatchType := mtFuzzyName;
          Match.Confidence := Confidence;
          Match.Reason := Format('Column name match: "%s" ≈ "%s"',
            [Col1.Name, Col2.Name]);
          Match.LeftColumnInfo := Col1;
          Match.RightColumnInfo := Col2;

          // Calculate header similarity (parallel dataset detection)
          Match.HeaderSimilarity := CalculateHeaderSimilarity(
            Col1.RegionKey,
            Col2.RegionKey);

          // Penalize if tables have mostly identical headers (parallel datasets)
          if Match.HeaderSimilarity >= 0.75 then
          begin
            Match.Confidence := Match.Confidence * 0.25;
            Match.Reason := Match.Reason +
              Format(' [WARNING: %.0f%% header similarity - likely parallel datasets]',
                [Match.HeaderSimilarity * 100]);
          end;

          IndividualMatches.Add(Match);
        end;
      end;
    end;

    // PHASE 2: Group proposals by table pair
    GroupedProposals := TDictionary<string, TList<TJoinProposal>>.Create;
    try
      for var Match in IndividualMatches do
      begin
        GroupKey := BuildGroupKey(Match.LeftRegionKey, Match.RightRegionKey);
        if not GroupedProposals.ContainsKey(GroupKey) then
          GroupedProposals.Add(GroupKey, TList<TJoinProposal>.Create);
        GroupedProposals[GroupKey].Add(Match);
      end;

      // PHASE 3: Convert groups to final proposals
      for Group in GroupedProposals.Values do
      begin
        if Group.Count = 1 then
        begin
          // Single-column join (backward compatible)
          FProposals.Add(Group[0]);
        end
        else
        begin
          // Compound join with multiple column pairs
          FProposals.Add(CreateCompoundProposal(Group));
        end;
      end;

      // Free all group lists
      for Group in GroupedProposals.Values do
        Group.Free;
    finally
      GroupedProposals.Free;
    end;
  finally
    IndividualMatches.Free;
    AllColumns.Free;
  end;

  // PHASE 4: Table similarity detection (MERGE/COMPARE/UNION)
  var SimilarityProposals := FSimilarityAnalyzer.AnalyzeTableSimilarity;
  for var Proposal in SimilarityProposals do
    FProposals.Add(Proposal);

  // PHASE 5: Sort proposals by category then confidence
  SortProposals;
end;

procedure TJoinAnalyzer.SortProposals;
begin
  FProposals.Sort(TComparer<TJoinProposal>.Construct(
    function(const A, B: TJoinProposal): Integer
    begin
      // First sort by category (JOIN, MERGE, COMPARE, UNION)
      if A.Category <> B.Category then
        Result := Ord(A.Category) - Ord(B.Category)
      else
        // Within same category, sort by confidence descending
        Result := Sign(B.Confidence - A.Confidence);
    end
  ));
end;

function TJoinAnalyzer.GetProposals: TArray<TJoinProposal>;
begin
  Result := FProposals.ToArray;
end;

procedure TJoinAnalyzer.SaveProposalsToMetadata;
var
  Proposal: TJoinProposal;
begin
  // Sort proposals by confidence (highest first)
  FProposals.Sort(TComparer<TJoinProposal>.Construct(
    function(const A, B: TJoinProposal): Integer
    begin
      Result := Sign(B.Confidence - A.Confidence);  // Descending
    end
  ));

  // Save each proposal to XML
  for Proposal in FProposals do
  begin
    var SuggNode: PXMLNode;

    if Proposal.IsCompound then
    begin
      // Compound join with multiple column pairs
      SuggNode := FMetadata.AddCompoundJoinSuggestion(
        Proposal.LeftRegionKey,
        Proposal.RightRegionKey,
        Proposal.ColumnPairs,
        Proposal.Confidence,
        MatchTypeToString(Proposal.MatchType),
        Proposal.Reason,
        Proposal.HeaderSimilarity,
        Proposal.Category
      );
    end
    else
    begin
      // Single-column join (backward compatible)
      SuggNode := FMetadata.AddJoinSuggestion(
        Proposal.LeftRegionKey,
        Proposal.RightRegionKey,
        Proposal.LeftColumnName,
        Proposal.RightColumnName,
        Proposal.Confidence,
        MatchTypeToString(Proposal.MatchType),
        Proposal.Reason,
        Proposal.HeaderSimilarity,
        Proposal.Category
      );
    end;

    // Duplicate proposals default to unchecked (informational only)
    if Proposal.Category = scDuplicate then
      FMetadata.SetJoinSuggestionEnabled(SuggNode, False);
  end;

  FMetadata.Save;
end;

function TJoinAnalyzer.GetRegionDatabaseInfo(const ARegionKey: string): TRegionDatabaseInfo;
begin
  var RegionNode := FMetadata.FindRegionByKey(ARegionKey);
  if RegionNode = nil then
    raise Exception.CreateFmt('Region not found: %s', [ARegionKey]);

  Result := TWorkbookDataRepository.GetRegionDatabaseInfo(RegionNode, FDataFolder);
end;

function TJoinAnalyzer.CollectColumnStats(const AColumnInfo: TColumnInfo): TColumnStats;
begin
  Result := Default(TColumnStats);
  Result.ColumnInfo := AColumnInfo;

  // Get database path and table name from region key
  var Info := GetRegionDatabaseInfo(AColumnInfo.RegionKey);

  if not FileExists(Info.DatabasePath) then
    Exit;

  var DB := TSqlDatabase.Create(Info.DatabasePath);
  try
    var Stmt: TSqlRequest;

    // Get distinct count
    var SQL := FormatUtf8('SELECT COUNT(DISTINCT `%`) FROM `%`',
      [AColumnInfo.Name, Info.TableName]);
    Stmt.Prepare(DB.DB, SQL);
    try
      if Stmt.Step = SQLITE_ROW then
        Result.DistinctCount := Stmt.FieldInt(0);
    finally
      Stmt.Close;
    end;

    // Get total count
    SQL := FormatUtf8('SELECT COUNT(*) FROM `%`', [Info.TableName]);
    Stmt.Prepare(DB.DB, SQL);
    try
      if Stmt.Step = SQLITE_ROW then
        Result.TotalCount := Stmt.FieldInt(0);
    finally
      Stmt.Close;
    end;

    // Get null count
    SQL := FormatUtf8('SELECT COUNT(*) FROM `%` WHERE `%` IS NULL',
      [Info.TableName, AColumnInfo.Name]);
    Stmt.Prepare(DB.DB, SQL);
    try
      if Stmt.Step = SQLITE_ROW then
        Result.NullCount := Stmt.FieldInt(0);
    finally
      Stmt.Close;
    end;

    // Calculate cardinality
    if Result.TotalCount > 0 then
      Result.Cardinality := Result.DistinctCount / Result.TotalCount;

    // Check if unique (likely primary key)
    Result.IsUnique := (Result.DistinctCount = Result.TotalCount - Result.NullCount);

    // Get top 100 sample values with frequency
    SQL := FormatUtf8(
      'SELECT `%`, COUNT(*) as freq FROM `%` ' +
      'GROUP BY `%` ORDER BY freq DESC LIMIT 100',
      [AColumnInfo.Name, Info.TableName, AColumnInfo.Name]);
    Stmt.Prepare(DB.DB, SQL);
    try
      var Samples := TList<string>.Create;
      try
        while Stmt.Step = SQLITE_ROW do
        begin
          var SampleValue: RawUtf8;
          Stmt.FieldUtf8(0, SampleValue);
          Samples.Add(Utf8ToString(SampleValue));
        end;
        Result.SampleValues := Samples.ToArray;
      finally
        Samples.Free;
      end;
    finally
      Stmt.Close;
    end;
  finally
    DB.Free;
  end;
end;

function TJoinAnalyzer.AnalyzeValueOverlap(
  const ACol1, ACol2: TColumnInfo;
  out OverlapPercent: Double): Boolean;
begin
  OverlapPercent := 0.0;

  // Collect statistics for both columns
  var Stats1 := CollectColumnStats(ACol1);
  var Stats2 := CollectColumnStats(ACol2);

  // Count common values in samples
  var CommonValues := 0;
  for var Val1 in Stats1.SampleValues do
    if MatchStr(Val1, Stats2.SampleValues) then
      Inc(CommonValues);

  // Calculate overlap percentage
  var MaxSamples := Max(Length(Stats1.SampleValues), Length(Stats2.SampleValues));
  if MaxSamples > 0 then
    OverlapPercent := CommonValues / MaxSamples;

  // Consider it a match if overlap > 30%
  Result := OverlapPercent > 0.30;
end;

procedure TJoinAnalyzer.EnhanceProposalsWithDataAnalysis;
begin
  for var I := 0 to FProposals.Count - 1 do
  begin
    var Proposal := FProposals[I];

    // Skip compound proposals - their column info is in ColumnPairs, not LeftColumnInfo/RightColumnInfo
    if Proposal.IsCompound or (Proposal.LeftColumnInfo.RegionKey = '') then
    begin
      FProposals[I] := Proposal;
      Continue;
    end;

    // Analyze value overlap
    var OverlapPercent: Double;
    if AnalyzeValueOverlap(
      Proposal.LeftColumnInfo,
      Proposal.RightColumnInfo,
      OverlapPercent) then
    begin
      // Boost confidence based on data overlap
      Proposal.Confidence := Proposal.Confidence * 0.6 + OverlapPercent * 0.4;
      Proposal.Reason := Proposal.Reason +
        Format(' + %.0f%% value overlap', [OverlapPercent * 100]);
    end;

    // Detect cardinality patterns
    var Stats1 := CollectColumnStats(Proposal.LeftColumnInfo);
    var Stats2 := CollectColumnStats(Proposal.RightColumnInfo);

    if Stats1.IsUnique and not Stats2.IsUnique then
      Proposal.Reason := Proposal.Reason + ' (1:many relationship)'
    else if not Stats1.IsUnique and Stats2.IsUnique then
      Proposal.Reason := Proposal.Reason + ' (many:1 relationship)'
    else if Stats1.IsUnique and Stats2.IsUnique then
      Proposal.Reason := Proposal.Reason + ' (1:1 relationship)';

    FProposals[I] := Proposal;
  end;
end;

end.
