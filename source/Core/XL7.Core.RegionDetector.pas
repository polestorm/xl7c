unit XL7.Core.RegionDetector;

interface

uses
  System.Types,
  XL7.Core.Types, XL7.Utils.FastByteTable;

type
  // Minimal struct returned by scanner - just detection results
  TDetectedRegion = record
    Range      : TRect;       // Cell boundaries (1-based after conversion)
    Title      : string;      // Detected title (from above or first header)
    HasHeader  : Boolean;     // True if first row looks like headers

    // Context info (filled by scanner)
    RowCount   : Integer;     // Calculated from Range
    ColumnCount: Integer;     // Calculated from Range
    DataDensity: Double;      // Non-empty cells ratio

    // Helper methods
    function AsString: string;

    class operator Initialize(out Dest: TDetectedRegion);
  end;

  TDetectedRegions = TArray<TDetectedRegion>;
  TDetectedRegionArray = TDetectedRegions;  // Alias for compatibility

  IRangeScanner = interface
    ['{DA0C9AA0-731F-4F7B-B597-CE9942080EF5}']
    function DetectRegions(const AUsedRange: TExcelUsedRange): TDetectedRegions;
  end;

  TRangeScanner = class(TInterfacedObject, IRangeScanner)
  private
    UsedRange    : TExcelUsedRange;
    RowCount     : Integer;
    ColCount     : Integer;
    Visited      : TFastByteTable;
    const
      MinRegionWidth  = 1;
      MinRegionHeight = 2;

    function  CheckHasTitleAbove     (const LeftCol, TopRow: Integer): Boolean;
    function  IsFilled               (const c, r: Integer): Boolean;
    function  IsInBounds             (const c, r: Integer): Boolean;
    function  WasVisited             (const c, r: Integer): Boolean;
    procedure MarkRegionVisited      (const LeftCol, TopRow, RightCol, BottomRow: Integer;
                                      const IncludeTitle: Boolean);
    procedure MarkVisited            (const c, r: Integer);
    function  ScanDetectedRegionFrom (const LeftCol, TopRow: Integer; out ADetection: TDetectedRegion): Boolean;
    function  HasHeaderData          (const AData: TTableValues): Boolean;
  public
    function  DetectRegions(const AUsedRange: TExcelUsedRange): TDetectedRegions;
  end;

implementation

uses
  System.SysUtils, System.Generics.Collections, System.Math, XL7.Utils.Logger, XL7.Utils.TableOperations,
  System.Character;

{ TRangeScanner }


function TRangeScanner.CheckHasTitleAbove(const LeftCol, TopRow: Integer): Boolean;
begin
  Result := IsFilled(LeftCol,     TopRow - 1) and
        not IsFilled(LeftCol - 1, TopRow - 1) and
        not IsFilled(LeftCol + 1, TopRow - 1) and
        not IsFilled(LeftCol,     TopRow - 2);
end;

procedure TRangeScanner.MarkRegionVisited(const LeftCol, TopRow, RightCol, BottomRow: Integer;
                                          const IncludeTitle: Boolean);
begin
  for var r := TopRow to BottomRow do
    for var c := LeftCol to RightCol do
      MarkVisited(c, r);

  if IncludeTitle then
    MarkVisited(LeftCol, TopRow - 1);
end;

function TRangeScanner.IsFilled(const c, r: Integer): Boolean;
begin
  Result := IsInBounds(c, r) and (UsedRange.Data[r][c] <> '');
end;

function TRangeScanner.WasVisited(const c, r: Integer): Boolean;
begin
  Result := IsInBounds(c, r) and (Visited[c, r] = 1);
end;

procedure TRangeScanner.MarkVisited(const c, r: Integer);
begin
  if IsInBounds(c, r) then
    Visited[c, r] := 1;
end;

function TRangeScanner.IsInBounds(const c, r: Integer): Boolean;
begin
  Result := (r >= 0) and (c >= 0) and (r < RowCount) and (c < ColCount);
end;

function IsValidFieldName(const ACaption: string): Boolean;
begin
  Result := (Length(ACaption) > 0) and ACaption[1].IsLetter;
end;

function TRangeScanner.HasHeaderData(const AData: TTableValues): Boolean;
const
  MIN_HEADER_RATIO = 0.70;      // 70% of cells must be valid headers
  MIN_HEADER_ADVANTAGE = 0.20;  // First row must be 20% more text-heavy than data
begin
  if Length(AData) = 0 then
    Exit(False);

  var Header := AData[0];
  if Length(Header) = 0 then
    Exit(False);

  // ──────────────────────────────────────────────────────────
  // Strategy 1: Strict check (all cells valid) - backward compatible
  // ──────────────────────────────────────────────────────────
  Result := True;
  for var i := 0 to Length(Header) - 1 do
    if not IsValidFieldName(Header[i]) then
    begin
      Result := False;
      Break;
    end;

  if Result then
    Exit(True);  // Perfect header row - all cells valid

  // ──────────────────────────────────────────────────────────
  // Strategy 2: Threshold check (70%+ cells valid)
  // ──────────────────────────────────────────────────────────
  var ValidCount := 0;
  for var i := 0 to Length(Header) - 1 do
    if IsValidFieldName(Header[i]) then
      Inc(ValidCount);

  var HeaderTextRatio := ValidCount / Length(Header);

  if HeaderTextRatio >= MIN_HEADER_RATIO then
  begin
    // If we have 2+ rows, verify first row is more text-heavy than data
    if Length(AData) >= 2 then
    begin
      var DataRow := AData[1];
      var DataTextCount := 0;
      for var i := 0 to Min(Length(DataRow), Length(Header)) - 1 do
        if IsValidFieldName(DataRow[i]) then
          Inc(DataTextCount);

      var DataTextRatio := DataTextCount / Length(DataRow);

      // Accept as header if first row is significantly more text-heavy
      Result := HeaderTextRatio >= DataTextRatio + MIN_HEADER_ADVANTAGE;
    end
    else
      Result := True;  // Single-row region, accept threshold match
  end
  else
    Result := False;  // Less than 70% valid headers
end;

{ TDetectedRegion }

class operator TDetectedRegion.Initialize(out Dest: TDetectedRegion);
begin
  Dest.Range.Create(-1, -1, -1, -1);    // Invalid sentinel
  Dest.Title := '';
  Dest.HasHeader := False;
  Dest.RowCount := 0;
  Dest.ColumnCount := 0;
  Dest.DataDensity := 0.0;
end;

function TDetectedRegion.AsString: string;
begin
  Result := Format('%s [%d:%d-%d:%d] %dx%d (%.0f%%)',
    [Title,
     Range.Left, Range.Top, Range.Right, Range.Bottom,
     ColumnCount, RowCount,
     DataDensity * 100]);
end;

function TRangeScanner.DetectRegions(const AUsedRange: TExcelUsedRange): TDetectedRegions;
begin
  UsedRange := AUsedRange;
  Result := nil;
  RowCount := AUsedRange.GetRowCount;
  ColCount := AUsedRange.GetColCount;
  if (RowCount = 0) or (ColCount = 0) then
    Exit;

  Visited := TFastByteTable.Create(ColCount, RowCount);
  try
    var Detection: TDetectedRegion;
    for var r := 0 to RowCount - 1 do
      for var c := 0 to ColCount - 1 do
        if Visited[c, r] = 0 then
          if ScanDetectedRegionFrom(c, r, Detection) then
          begin
            LogBegin('Region: ' + Detection.AsString);
            Result := Result + [Detection];
            LogEnd;
          end;

  finally
    Visited.Free;
  end;
end;

function TRangeScanner.ScanDetectedRegionFrom(const LeftCol, TopRow: Integer;
  out ADetection: TDetectedRegion): Boolean;
var
  RightCol, BottomRow: Integer;
  NonEmptyCount: Integer;
  TotalCells: Integer;
begin
  Result := False;

  // Skip if already visited or not filled
  if WasVisited(LeftCol, TopRow) or not IsFilled(LeftCol, TopRow) then
    Exit;

  // ────────────────────────────────────────────────────────────
  // 1. Get header width (scan first row to the right)
  // ────────────────────────────────────────────────────────────
  RightCol := LeftCol;
  while (RightCol + 1 < ColCount) and
        not WasVisited(RightCol + 1, TopRow) and
        IsFilled(RightCol + 1, TopRow) do
  begin
    if IsFilled(RightCol + 1, TopRow - 1) then // fast bad long exit
      Exit;

    Inc(RightCol);
  end;

  var Width := RightCol - LeftCol + 1;
  if Width < MinRegionWidth then
  begin
    MarkVisited(LeftCol, TopRow);
    Exit;
  end;

  // ────────────────────────────────────────────────────────────
  // 2. Get left column height (scan downwards)
  // ────────────────────────────────────────────────────────────
  BottomRow := TopRow;
  while (BottomRow + 1 < RowCount) and
        not WasVisited(LeftCol, BottomRow + 1) and
        IsFilled(LeftCol, BottomRow + 1) do
  begin
    Inc(BottomRow);
  end;

  var Height := BottomRow - TopRow + 1;
  if Height < MinRegionHeight then
  begin
    MarkVisited(LeftCol, TopRow);
    Exit;
  end;

  // ────────────────────────────────────────────────────────────
  // 3. Validate region: check that adjacent walls are empty
  // ────────────────────────────────────────────────────────────

  // Check left and right walls
  for var r := TopRow to BottomRow do
  begin
    if IsFilled(LeftCol - 1, r) or IsFilled(RightCol + 1, r) then
    begin
      MarkVisited(LeftCol, TopRow);
      Exit;
    end;
  end;

  var HasTitle := CheckHasTitleAbove(LeftCol, TopRow);

  // Check top wall (skip title position if it exists)
  for var c := LeftCol + Ord(HasTitle) to RightCol do
  begin
    if IsFilled(c, TopRow - 1) then
    begin
      MarkVisited(LeftCol, TopRow);
      Exit;
    end;
  end;

  // Check bottom wall
  for var c := LeftCol to RightCol do
  begin
    if IsFilled(c, BottomRow + 1) then
    begin
      MarkVisited(LeftCol, TopRow);
      Exit;
    end;
  end;

  // ────────────────────────────────────────────────────────────
  // 4. Valid region found - create detection result (NO DATA COPY)
  // ────────────────────────────────────────────────────────────
  ADetection.Range.Create(
    LeftCol   + UsedRange.FirstCol,
    TopRow    + UsedRange.FirstRow,
    RightCol  + UsedRange.FirstCol,
    BottomRow + UsedRange.FirstRow
  );

  if HasTitle then
    ADetection.Title := UsedRange.Data[TopRow - 1][LeftCol]
  else
    ADetection.Title := '';

  // Detect if first row looks like a header (sample from UsedRange directly)
  var FirstRowData: TArray<string>;
  SetLength(FirstRowData, Width);
  for var c := 0 to Width - 1 do
    FirstRowData[c] := UsedRange.Data[TopRow][LeftCol + c];

  ADetection.HasHeader := HasHeaderData([FirstRowData]);

  // Calculate dimensions
  ADetection.RowCount := Height;
  ADetection.ColumnCount := Width;

  // Calculate data density (non-empty cells ratio)
  NonEmptyCount := 0;
  TotalCells := Width * Height;
  for var r := TopRow to BottomRow do
    for var c := LeftCol to RightCol do
      if IsFilled(c, r) then
        Inc(NonEmptyCount);

  if TotalCells > 0 then
    ADetection.DataDensity := NonEmptyCount / TotalCells
  else
    ADetection.DataDensity := 0.0;

  // Mark all cells in region as visited (including title if present)
  MarkRegionVisited(LeftCol, TopRow, RightCol, BottomRow, HasTitle);

  Result := True;
end;

end.
