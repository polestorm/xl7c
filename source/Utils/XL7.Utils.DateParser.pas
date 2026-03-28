unit XL7.Utils.DateParser;

/// <summary>
/// Locale-aware date/time detection and parsing for table similarity analysis
/// Detects date columns and compares date ranges for MERGE/COMPARE suggestions
/// </summary>

interface

uses
  System.SysUtils,
  System.DateUtils,
  System.Math,
  System.Generics.Collections,
  System.Win.Registry,
  Winapi.Windows;

type
  /// Date range comparison result
  TDateRangeComparison = (
    drcDisjoint,      // No overlap (MERGE suggestion)
    drcOverlapping,   // Partial overlap (COMPARE suggestion)
    drcIdentical      // Same range (COMPARE suggestion)
  );

  /// Information about a date column
  TDateColumnInfo = record
    ColumnIndex: Integer;
    ColumnName: string;
    DateFormat: string;         // 'yyyy-mm-dd', 'dd/mm/yyyy', etc.
    SampleDates: TArray<TDateTime>;  // Parsed date values
    MinDate: TDateTime;
    MaxDate: TDateTime;
    IsMonotonic: Boolean;       // Values strictly increasing
  end;

  /// Utility class for date parsing and analysis
  TDateParser = class
  public
    /// <summary>
    /// Detect system locale date format using Windows API
    /// Returns: 'yyyy-MM-dd', 'dd/MM/yyyy', 'MM/dd/yyyy', etc.
    /// </summary>
    class function GetSystemDateFormat: string;

    /// <summary>
    /// Detect if column contains dates by trying to parse sample values
    /// Returns True if > 70% of non-empty values parse as dates
    /// </summary>
    class function IsDateColumn(
      const AValues: TArray<string>;
      out AFormat: string
    ): Boolean;

    /// <summary>
    /// Parse date column values and calculate statistics
    /// Returns column info with min/max dates and monotonicity check
    /// </summary>
    class function ParseDateColumn(
      const AColumnName: string;
      const AColumnIndex: Integer;
      const AValues: TArray<string>;
      const AFormat: string
    ): TDateColumnInfo;

    /// <summary>
    /// Compare date ranges between two columns
    /// Returns overlap status for MERGE/COMPARE decision
    /// </summary>
    class function CompareDateRanges(
      const ARange1, ARange2: TDateColumnInfo
    ): TDateRangeComparison;

  private
    /// Try parsing a single date value with given format
    class function TryParseDate(
      const AValue: string;
      const AFormat: string;
      out ADate: TDateTime
    ): Boolean;
  end;

implementation

const
  /// Maximum number of rows to sample when detecting date columns
  MAX_SAMPLE_SIZE = 100;

  /// Minimum percentage of successfully parsed values to consider column as date (70%)
  DATE_COLUMN_THRESHOLD = 0.70;

  /// Maximum difference in days to consider date ranges identical (within 1 day)
  IDENTICAL_RANGE_TOLERANCE_DAYS = 1.0;

{ TDateParser }

class function TDateParser.GetSystemDateFormat: string;
begin
  // Try to get Windows short date format from registry
  var Reg := TRegistry.Create(KEY_READ);
  try
    Reg.RootKey := HKEY_CURRENT_USER;
    if Reg.OpenKeyReadOnly('Control Panel\International') then
    begin
      var ShortDateFormat := Reg.ReadString('sShortDate');
      Reg.CloseKey;

      // Convert Windows format to FormatSettings pattern
      // d/M/yyyy → dd/MM/yyyy
      // M/d/yyyy → MM/dd/yyyy
      // yyyy-MM-dd → yyyy-MM-dd
      Result := ShortDateFormat
        .Replace('d', 'dd')
        .Replace('M', 'MM')
        .Replace('yyyy', 'yyyy');

      Exit;
    end;
  finally
    Reg.Free;
  end;

  // Fallback: use FormatSettings
  Result := FormatSettings.ShortDateFormat;
end;

class function TDateParser.TryParseDate(
  const AValue: string;
  const AFormat: string;
  out ADate: TDateTime
): Boolean;
begin
  Result := False;

  if AValue.Trim.IsEmpty then
    Exit;

  // Create custom format settings
  var Fmt := TFormatSettings.Create;
  Fmt.ShortDateFormat := AFormat;
  Fmt.DateSeparator := '/';

  // Detect separator from format (use actual delimiter found)
  var DelimPos := FindDelimiter('-./', AFormat);
  if DelimPos > 0 then
    Fmt.DateSeparator := AFormat[DelimPos];

  // Try parsing with custom format
  Result := TryStrToDate(AValue.Trim, ADate, Fmt);

  // Fallback: try default format
  if not Result then
    Result := TryStrToDate(AValue.Trim, ADate);

  // Fallback: try ISO 8601
  if not Result then
  begin
    Fmt.ShortDateFormat := 'yyyy-mm-dd';
    Fmt.DateSeparator := '-';
    Result := TryStrToDate(AValue.Trim, ADate, Fmt);
  end;
end;

class function TDateParser.IsDateColumn(
  const AValues: TArray<string>;
  out AFormat: string
): Boolean;
begin
  Result := False;
  AFormat := '';

  if Length(AValues) = 0 then
    Exit;

  // Get system format first
  var SystemFormat := GetSystemDateFormat;

  // Common date formats to try
  var CommonFormats := TArray<string>.Create(
    SystemFormat,           // System locale
    'yyyy-MM-dd',           // ISO 8601
    'dd/MM/yyyy',           // European
    'MM/dd/yyyy',           // US
    'dd.MM.yyyy',           // German
    'yyyy/MM/dd'            // Asian
  );

  // Try each format
  for var Format in CommonFormats do
  begin
    var ParsedCount := 0;
    var NonEmptyCount := 0;

    // Sample up to MAX_SAMPLE_SIZE rows
    var SampleSize := Min(Length(AValues), MAX_SAMPLE_SIZE);

    for var I := 0 to SampleSize - 1 do
    begin
      if not AValues[I].Trim.IsEmpty then
      begin
        Inc(NonEmptyCount);
        var TestDate: TDateTime;
        if TryParseDate(AValues[I], Format, TestDate) then
          Inc(ParsedCount);
      end;
    end;

    // Consider it a date column if > threshold parse successfully
    if (NonEmptyCount > 0) and ((ParsedCount / NonEmptyCount) > DATE_COLUMN_THRESHOLD) then
    begin
      AFormat := Format;
      Result := True;
      Exit;
    end;
  end;
end;

class function TDateParser.ParseDateColumn(
  const AColumnName: string;
  const AColumnIndex: Integer;
  const AValues: TArray<string>;
  const AFormat: string
): TDateColumnInfo;
begin
  Result := Default(TDateColumnInfo);
  Result.ColumnName := AColumnName;
  Result.ColumnIndex := AColumnIndex;
  Result.DateFormat := AFormat;
  Result.IsMonotonic := True;

  // Build list of successfully parsed dates
  var ParsedDates := TList<TDateTime>.Create;
  try
    for var I := 0 to High(AValues) do
    begin
      var DateValue: TDateTime;
      if TryParseDate(AValues[I], AFormat, DateValue) then
        ParsedDates.Add(DateValue);
    end;

    if ParsedDates.Count = 0 then
      Exit;

    // Convert to array and free list immediately
    Result.SampleDates := ParsedDates.ToArray;
  finally
    ParsedDates.Free;
  end;

  // Work with array for remaining operations
  Result.MinDate := Result.SampleDates[0];
  Result.MaxDate := Result.SampleDates[0];

  for var DateValue in Result.SampleDates do
  begin
    if DateValue < Result.MinDate then
      Result.MinDate := DateValue;
    if DateValue > Result.MaxDate then
      Result.MaxDate := DateValue;
  end;

  // Check monotonicity (strictly increasing)
  var PrevDate: TDateTime := 0;
  for var DateValue in Result.SampleDates do
  begin
    if (PrevDate > 0) and (DateValue <= PrevDate) then
    begin
      Result.IsMonotonic := False;
      Break;
    end;
    PrevDate := DateValue;
  end;
end;

class function TDateParser.CompareDateRanges(
  const ARange1, ARange2: TDateColumnInfo
): TDateRangeComparison;
begin
  // Check if ranges overlap
  var Overlap := not (
    (ARange1.MaxDate < ARange2.MinDate) or  // Range1 ends before Range2 starts
    (ARange2.MaxDate < ARange1.MinDate)     // Range2 ends before Range1 starts
  );

  if not Overlap then
    Result := drcDisjoint
  else if (Abs(ARange1.MinDate - ARange2.MinDate) < IDENTICAL_RANGE_TOLERANCE_DAYS) and
          (Abs(ARange1.MaxDate - ARange2.MaxDate) < IDENTICAL_RANGE_TOLERANCE_DAYS) then
    Result := drcIdentical
  else
    Result := drcOverlapping;
end;

end.
