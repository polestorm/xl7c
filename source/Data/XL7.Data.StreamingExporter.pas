unit XL7.Data.StreamingExporter;

interface

uses
  System.SysUtils,
  XL7.Core.Types,
  XL7.Core.RegionDetector,
  mormot.core.base,
  mormot.db.raw.sqlite3,
  mormot.db.raw.sqlite3.static;

type
  TFieldType = (ftText, ftInteger, ftReal);

  TFieldInfo = record
    Name: string;
    FieldType: TFieldType;
  end;

  /// Streaming SQLite exporter - exports regions without intermediate data copies
  TStreamingSQLiteExporter = class
  private
    FDatabase: TSqlDataBase;
    FDatabasePath: string;
    FBatchSize: Integer;
    FFormatSettings: TFormatSettings;

    function IsInteger(const AValue: string): Boolean;
    function IsReal(const AValue: string): Boolean;
    function DetectFieldType(const AUsedRange: TExcelUsedRange;
      const ARegionMeta: TDetectedRegion; AColIndex: Integer): TFieldType;
    function FieldTypeToSQL(AFieldType: TFieldType): string;
    function GenerateFieldName(AIndex: Integer): string;
    procedure MakeFieldNamesUnique(var AFields: TArray<TFieldInfo>);

    procedure CreateTable(const ATableName: string; const AFields: TArray<TFieldInfo>);
    procedure DetectFields(const AUsedRange: TExcelUsedRange;
      const ARegionMeta: TDetectedRegion; out AFields: TArray<TFieldInfo>);

  public
    constructor Create(const ADatabasePath: string; ABatchSize: Integer = 1000);
    destructor Destroy; override;

    /// Export region directly from UsedRange without data copy
    procedure ExportRegion(
      const AUsedRange: TExcelUsedRange;
      const ARegionMeta: TDetectedRegion;
      const ATableName: string);

    property DatabasePath: string read FDatabasePath;
    property BatchSize: Integer read FBatchSize write FBatchSize;
    property Database: TSqlDataBase read FDatabase;
  end;

implementation

uses
  System.Math,
  mormot.core.text,
  XL7.Utils.FileOperations;

{ TStreamingSQLiteExporter }

constructor TStreamingSQLiteExporter.Create(const ADatabasePath: string;
  ABatchSize: Integer);
begin
  inherited Create;
  FDatabasePath := ADatabasePath;
  FBatchSize := ABatchSize;

  // Initialize format settings for number parsing
  FFormatSettings := TFormatSettings.Create;
  FFormatSettings.DecimalSeparator := '.';

  // Create or open database
  FDatabase := TSqlDataBase.Create(FDatabasePath);
end;

destructor TStreamingSQLiteExporter.Destroy;
begin
  FDatabase.Free;
  inherited Destroy;
end;

function TStreamingSQLiteExporter.IsInteger(const AValue: string): Boolean;
begin
  var Dummy: Int64;
  Result := TryStrToInt64(AValue, Dummy);
end;

function TStreamingSQLiteExporter.IsReal(const AValue: string): Boolean;
begin
  var Dummy: Double;
  Result := TryStrToFloat(AValue, Dummy, FFormatSettings);

  if not Result then
  begin
    var TempValue := AValue.Replace(',', '.');
    Result := TryStrToFloat(TempValue, Dummy, FFormatSettings);
  end;
end;

function TStreamingSQLiteExporter.DetectFieldType(
  const AUsedRange: TExcelUsedRange;
  const ARegionMeta: TDetectedRegion;
  AColIndex: Integer): TFieldType;
begin
  // Determine data start row (skip header if present)
  var DataStartRow := ARegionMeta.Range.Top - AUsedRange.FirstRow;
  if ARegionMeta.HasHeader then
    Inc(DataStartRow);

  // Sample up to 10 rows for type detection
  var SampleCount := Min(10, ARegionMeta.Range.Bottom - ARegionMeta.Range.Top + 1);
  if ARegionMeta.HasHeader then
    Dec(SampleCount);

  var CheckCount := 0;
  var IntCount := 0;
  var RealCount := 0;

  for var I := 0 to SampleCount - 1 do
  begin
    var DataRowIdx := DataStartRow + I;
    if DataRowIdx >= Length(AUsedRange.Data) then
      Break;

    var ColIdx := ARegionMeta.Range.Left + AColIndex - AUsedRange.FirstCol;
    if ColIdx >= Length(AUsedRange.Data[DataRowIdx]) then
      Continue;

    var Value := AUsedRange.Data[DataRowIdx][ColIdx].Trim;

    if Value = '' then
      Continue;

    Inc(CheckCount);

    if IsInteger(Value) then
    begin
      Inc(IntCount);
      Inc(RealCount);
    end
    else if IsReal(Value) then
      Inc(RealCount);
  end;

  // Type inference
  if CheckCount = 0 then
    Exit(ftText);

  if IntCount = CheckCount then
    Exit(ftInteger);

  if RealCount = CheckCount then
    Exit(ftReal);

  Result := ftText;
end;

function TStreamingSQLiteExporter.FieldTypeToSQL(AFieldType: TFieldType): string;
begin
  case AFieldType of
    ftInteger: Result := 'INTEGER';
    ftReal:    Result := 'REAL';
    ftText:    Result := 'TEXT';
  else
    Result := 'TEXT';
  end;
end;

function TStreamingSQLiteExporter.GenerateFieldName(AIndex: Integer): string;
begin
  Result := 'F' + IntToStr(AIndex + 1);
end;

procedure TStreamingSQLiteExporter.MakeFieldNamesUnique(var AFields: TArray<TFieldInfo>);
begin
  var NameCounts: TArray<Integer>;
  SetLength(NameCounts, Length(AFields));

  // Count occurrences
  for var I := 0 to High(AFields) do
  begin
    NameCounts[I] := 0;
    for var J := 0 to I - 1 do
      if SameText(AFields[J].Name, AFields[I].Name) then
        Inc(NameCounts[I]);
  end;

  // Rename duplicates
  for var I := 0 to High(AFields) do
  begin
    if NameCounts[I] > 0 then
    begin
      var BaseName := AFields[I].Name;
      var Counter := NameCounts[I] + 1;
      var TestName := BaseName + '_' + IntToStr(Counter);

      while True do
      begin
        var Conflict := False;
        for var J := 0 to High(AFields) do
          if (J <> I) and SameText(AFields[J].Name, TestName) then
          begin
            Conflict := True;
            Break;
          end;

        if not Conflict then
          Break;

        Inc(Counter);
        TestName := BaseName + '_' + IntToStr(Counter);
      end;

      AFields[I].Name := TestName;
    end;
  end;
end;

procedure TStreamingSQLiteExporter.DetectFields(
  const AUsedRange: TExcelUsedRange;
  const ARegionMeta: TDetectedRegion;
  out AFields: TArray<TFieldInfo>);
begin
  var ColCount := ARegionMeta.Range.Right - ARegionMeta.Range.Left + 1;
  SetLength(AFields, ColCount);

  // Get field names
  if ARegionMeta.HasHeader then
  begin
    // Use first row as field names
    var HeaderRowIdx := ARegionMeta.Range.Top - AUsedRange.FirstRow;
    for var Col := 0 to ColCount - 1 do
    begin
      var ColIdx := ARegionMeta.Range.Left + Col - AUsedRange.FirstCol;
      if (HeaderRowIdx < Length(AUsedRange.Data)) and
         (ColIdx < Length(AUsedRange.Data[HeaderRowIdx])) then
      begin
        AFields[Col].Name := AUsedRange.Data[HeaderRowIdx][ColIdx].Trim;
        if AFields[Col].Name = '' then
          AFields[Col].Name := GenerateFieldName(Col);
      end
      else
        AFields[Col].Name := GenerateFieldName(Col);
    end;
  end
  else
  begin
    // Generate field names
    for var Col := 0 to ColCount - 1 do
      AFields[Col].Name := GenerateFieldName(Col);
  end;

  // Make names unique
  MakeFieldNamesUnique(AFields);

  // Detect types
  for var Col := 0 to ColCount - 1 do
    AFields[Col].FieldType := DetectFieldType(AUsedRange, ARegionMeta, Col);
end;

procedure TStreamingSQLiteExporter.CreateTable(const ATableName: string;
  const AFields: TArray<TFieldInfo>);
begin
  FDatabase.Execute(FormatUtf8('DROP TABLE IF EXISTS %', [QuoteSqlId(ATableName)]));

  var SQL := 'CREATE TABLE ' + QuoteSqlId(ATableName) + ' (';
  for var I := 0 to High(AFields) do
  begin
    SQL := SQL + #13#10 + '  ' + QuoteSqlId(AFields[I].Name) + ' ' +
           FieldTypeToSQL(AFields[I].FieldType);
    if I < High(AFields) then
      SQL := SQL + ',';
  end;
  SQL := SQL + #13#10 + ')';

  FDatabase.Execute(FormatUtf8('%', [SQL]));
end;

procedure TStreamingSQLiteExporter.ExportRegion(
  const AUsedRange: TExcelUsedRange;
  const ARegionMeta: TDetectedRegion;
  const ATableName: string);
var
  Fields: TArray<TFieldInfo>;
  Statement: TSqlRequest;
  InsertSQL: string;
begin
  // 1. Detect field names and types
  DetectFields(AUsedRange, ARegionMeta, Fields);

  // 2. Create table
  CreateTable(ATableName, Fields);

  // 3. Prepare INSERT statement
  InsertSQL := 'INSERT INTO ' + QuoteSqlId(ATableName) + ' VALUES (';
  for var I := 0 to High(Fields) do
  begin
    InsertSQL := InsertSQL + '?';
    if I < High(Fields) then
      InsertSQL := InsertSQL + ',';
  end;
  InsertSQL := InsertSQL + ')';

  // 4. Stream data in batches
  var DataStartRow := ARegionMeta.Range.Top - AUsedRange.FirstRow;
  if ARegionMeta.HasHeader then
    Inc(DataStartRow);

  FDatabase.TransactionBegin;
  try
    Statement.Prepare(FDatabase.DB, RawUtf8(InsertSQL));
    try
      var BatchCount := 0;

      for var Row := DataStartRow to ARegionMeta.Range.Bottom - AUsedRange.FirstRow do
      begin
        if Row >= Length(AUsedRange.Data) then
          Break;

        // Bind values for this row
        for var Col := 0 to High(Fields) do
        begin
          var ColIdx := ARegionMeta.Range.Left + Col - AUsedRange.FirstCol;

          var Value: string;
          if ColIdx < Length(AUsedRange.Data[Row]) then
            Value := AUsedRange.Data[Row][ColIdx].Trim
          else
            Value := '';

          // Bind based on type
          if Value = '' then
            Statement.BindNull(Col + 1)
          else
            case Fields[Col].FieldType of
              ftInteger:
                if IsInteger(Value) then
                  Statement.Bind(Col + 1, StrToInt64(Value))
                else
                  Statement.BindNull(Col + 1);

              ftReal:
                if IsReal(Value) then
                  Statement.Bind(Col + 1, StrToFloat(
                    Value.Replace(',', '.'), FFormatSettings))
                else
                  Statement.BindNull(Col + 1);

              ftText:
                Statement.Bind(Col + 1, RawUtf8(Value));
            end;
        end;

        // Execute
        Statement.Step;
        Statement.Reset;

        Inc(BatchCount);

        // Commit batch and start new transaction
        if BatchCount >= FBatchSize then
        begin
          Statement.Close;
          FDatabase.Commit;
          FDatabase.TransactionBegin;
          Statement.Prepare(FDatabase.DB, RawUtf8(InsertSQL));
          BatchCount := 0;
        end;
      end;

      Statement.Close;
      FDatabase.Commit;
    except
      Statement.Close;
      FDatabase.Rollback;
      raise;
    end;
  except
    on E: Exception do
    begin
      FDatabase.Rollback;
      raise Exception.CreateFmt('Failed to export region %s: %s',
        [ATableName, E.Message]);
    end;
  end;
end;

end.
