unit XL7.Core.Types;

interface

uses
  System.Types,
  OExport;  // For StrToColRowRange function

const
  ExcelOleMarker = 'Excel.Application';

type
  TTableValues = TArray<TArray<string>>;

  /// Join matching algorithm type
  TMatchType = (mtExactName, mtFuzzyName, mtDataPattern);

  /// Suggestion category - WHAT operation to perform
  TSuggestionCategory = (
    scJoin,           // Default: foreign key relationship
    scMerge,          // Combine non-overlapping datasets
    scCompare,        // Compare overlapping datasets
    scUnion,          // SQL UNION for identical schemas
    scDuplicate       // Identical data (same schema + same values)
  );

  /// Type of SQL join
  TJoinType = (jtInner, jtLeft, jtRight, jtFull);

  /// Options for join execution
  TJoinExecutionOptions = record
    CreatePermanentTable: Boolean;  // True = CREATE TABLE, False = temp query
    ResultTableName: string;        // Name for permanent table (auto-generated if empty)
    IncludeAllColumns: Boolean;     // True = SELECT *, False = only join columns
    JoinType: TJoinType;           // INNER/LEFT/RIGHT/FULL join
  end;

  /// Result of join execution
  TJoinExecutionResult = record
    Success: Boolean;
    ErrorMessage: string;
    ResultTableName: string;    // For permanent tables
    ResultDatabasePath: string; // Where the result is stored
    RowCount: Int64;           // Number of rows in result
    ExecutionTimeMs: Int64;    // Performance tracking
  end;

  /// Information about a query result table
  TResultTableInfo = record
    TableName: string;
    DatabasePath: string;
    SourceProposal: string;  // Which join created this (description)
    LeftRegionKey: string;   // Source left region
    RightRegionKey: string;  // Source right region
    CreatedAt: TDateTime;
    RowCount: Int64;
    IsPermanent: Boolean;
  end;

  /// Column metadata for join analysis
  TColumnInfo = record
    Index: Integer;
    Name: string;
    DataType: string;  // INTEGER, REAL, TEXT
    RegionKey: string; // Natural key of owning region
  end;

  /// Column pair for compound joins (multiple columns per join)
  TColumnPair = record
    LeftColumnName: string;
    RightColumnName: string;
    LeftColumnInfo: TColumnInfo;
    RightColumnInfo: TColumnInfo;
    Confidence: Double;      // Per-pair confidence (0.0-1.0)
    MatchType: TMatchType;   // Per-pair match type
  end;

  /// Join suggestion with confidence score
  TJoinProposal = record
    LeftRegionKey: string;
    RightRegionKey: string;

    // Backward compatible: For single-column joins
    LeftColumnName: string;
    RightColumnName: string;
    LeftColumnInfo: TColumnInfo;
    RightColumnInfo: TColumnInfo;

    // NEW: For compound joins (multi-column foreign keys)
    IsCompound: Boolean;
    ColumnPairs: TArray<TColumnPair>;

    // Suggestion category - WHAT operation to perform
    Category: TSuggestionCategory;  // scJoin, scMerge, scCompare, scUnion

    MatchType: TMatchType;
    Confidence: Double;        // 0.0 to 1.0 (average for compound joins)
    Reason: string;
    HeaderSimilarity: Double;  // 0.0 to 1.0 - percentage of matching headers
  end;

  TExcelUsedRange = record
    FirstRow : Integer;
    FirstCol : Integer;
    Data     : TTableValues;
    function GetColCount: Integer;
    function GetRowCount: Integer;
  end;

  TPointHelper = record helper for TPoint
    function AsAddress: string;
  end;

  TRectHelper = record helper for TRect
    function AsAddress: string;
  end;

  function ExcelAddressToRect(const aAddress: string): TRect;

  /// Convert TSuggestionCategory to string for XML storage
  function SuggestionCategoryToString(ACategory: TSuggestionCategory): string;

  /// Parse TSuggestionCategory from string (XML deserialization)
  function StringToSuggestionCategory(const AStr: string): TSuggestionCategory;

implementation

uses
  System.SysUtils;

function TExcelUsedRange.GetRowCount: Integer;
begin
  Result := Length(Data);
end;

function TExcelUsedRange.GetColCount: Integer;
begin
  if Length(Data) > 0 then
    Result := Length(Data[0])
  else
    Result := 0;
end;

{ TPointHelper }

function TPointHelper.AsAddress: string;
begin
  if (Self.X < 1) or (Self.Y < 1) then
    raise ERangeError.CreateFmt('Invalid Excel address coordinates: X=%d, Y=%d (must be >= 1)', [Self.X, Self.Y]);

  // ExcelColName is 0-based, Self.X is 1-based
  Result := ExcelColName(Self.X - 1) + IntToStr(Self.Y);
end;

{ TRectHelper }

function TRectHelper.AsAddress: string;
begin
  Result := TopLeft.AsAddress + ':' + BottomRight.AsAddress;
end;

{ Uses OExport's industry-proven StrToColRowRange function }

function ExcelAddressToRect(const aAddress: string): TRect;
begin
  // Use OExport's StrToColRowRange function (industry-proven)
  // OExport handles empty strings by returning False
  var LeftCol, TopRow, RightCol, BottomRow: Integer;
  var aMustBeRange := False;
  if not StrToColRowRange(aAddress, LeftCol, TopRow, RightCol, BottomRow, aMustBeRange) then
    raise EArgumentException.CreateFmt('Invalid Excel address format: %s', [aAddress]);

  // Convert to TRect (OExport uses 0-based, TRect expects Left, Top, Right, Bottom)
  Result := Rect(LeftCol + 1, TopRow + 1, RightCol + 1, BottomRow + 1);
end;

function SuggestionCategoryToString(ACategory: TSuggestionCategory): string;
begin
  case ACategory of
    scJoin: Result := 'join';
    scMerge: Result := 'merge';
    scCompare: Result := 'compare';
    scUnion: Result := 'union';
    scDuplicate: Result := 'duplicate';
  else
    Result := 'join';  // Default fallback
  end;
end;

function StringToSuggestionCategory(const AStr: string): TSuggestionCategory;
begin
  var LowerStr := LowerCase(AStr);
  if LowerStr = 'merge' then
    Result := scMerge
  else if LowerStr = 'compare' then
    Result := scCompare
  else if LowerStr = 'union' then
    Result := scUnion
  else if LowerStr = 'duplicate' then
    Result := scDuplicate
  else
    Result := scJoin;  // Default: backward compatibility
end;

end.
