unit XL7.Data.TableToCSV;

/// <summary>
/// SQLite table/query export to CSV file
/// Similar to TTableToClipboard but saves to disk instead of clipboard
/// Uses simplified QuotedString() approach for cell escaping
/// </summary>

interface

uses
  System.SysUtils,
  System.Math,
  System.Classes,
  System.IOUtils,
  mormot.core.base,
  mormot.db.core,
  mormot.db.raw.sqlite3;

const
  MAX_EXPORT_ROWS = 1000000;  // Safety limit for file exports

type
  /// <summary>
  /// Options for CSV file export operation
  /// </summary>
  TCSVExportOptions = record
    IncludeHeader: Boolean;   // Include column names as first row
    RecordLimit: Integer;     // 0 = all records (up to MAX_EXPORT_ROWS)
    class function Default: TCSVExportOptions; static;
  end;

  /// <summary>
  /// Result of CSV file export operation
  /// </summary>
  TCSVExportResult = record
    Success: Boolean;
    ErrorMessage: string;
    RowsExported: Integer;
    ColumnsExported: Integer;
    FilePath: string;         // Path to created CSV file
  end;

  /// <summary>
  /// Main class for exporting SQLite table data to CSV files
  /// </summary>
  TTableToCSV = class
  public
    /// <summary>
    /// Core API: Execute SQL query and stream directly to CSV file
    /// </summary>
    class function ExportQueryToCSV(
      const ADatabasePath: string;
      const ASQLQuery: string;
      const AOutputPath: string;
      const AOptions: TCSVExportOptions): TCSVExportResult;

    /// <summary>
    /// Helper: Export entire table to CSV file
    /// </summary>
    class function ExportTableToCSV(
      const ADatabasePath: string;
      const ATableName: string;
      const AOutputPath: string;
      const AOptions: TCSVExportOptions): TCSVExportResult;

    /// <summary>
    /// Utility: Escape string value for CSV format (Excel-compatible)
    /// Uses QuotedString() for simplicity - consistent with QuoteSqlId pattern
    /// </summary>
    class function EscapeCSVCell(const AValue: string): string;
  end;

implementation

uses
  XL7.Utils.FileOperations;

{ TCSVExportOptions }

class function TCSVExportOptions.Default: TCSVExportOptions;
begin
  Result.IncludeHeader := True;   // Include headers by default
  Result.RecordLimit := 0;        // Export all records by default
end;

{ TTableToCSV }

class function TTableToCSV.EscapeCSVCell(const AValue: string): string;
begin
  if AValue.IsEmpty then
    Exit('');

  // Check if quoting is needed (contains comma, CR, LF, or quote)
  if AValue.IndexOfAny([',', #13, #10, '"']) >= 0 then
    Result := AValue.QuotedString('"')  // TStringHelper - auto-escapes quotes!
  else
    Result := AValue;  // No quoting needed
end;

class function TTableToCSV.ExportQueryToCSV(
  const ADatabasePath: string;
  const ASQLQuery: string;
  const AOutputPath: string;
  const AOptions: TCSVExportOptions): TCSVExportResult;
var
  Stmt: TSqlRequest;
begin
  Result := Default(TCSVExportResult);

  // Validate database file exists
  if not FileExists(ADatabasePath) then
  begin
    Result.ErrorMessage := 'Database file not found: ' + ADatabasePath;
    Exit;
  end;

  // Calculate effective limit (respect MAX_EXPORT_ROWS)
  var EffectiveLimit: Integer;
  if AOptions.RecordLimit > 0 then
    EffectiveLimit := Min(AOptions.RecordLimit, MAX_EXPORT_ROWS)
  else
    EffectiveLimit := MAX_EXPORT_ROWS;

  try
    var DB := TSqlDatabase.Create(ADatabasePath);
    var Builder := TStringBuilder.Create;
    try
      // Prepare the query
      Stmt.Prepare(DB.DB, RawUtf8(ASQLQuery));
      try
        // Get column count from first Step
        if Stmt.Step <> SQLITE_ROW then
        begin
          Result.ErrorMessage := 'Query returned no results';
          Exit;
        end;

        var ColumnCount := Stmt.FieldCount;
        Result.ColumnsExported := ColumnCount;

        // Write header row (if requested)
        if AOptions.IncludeHeader then
        begin
          for var ColIndex := 0 to ColumnCount - 1 do
          begin
            var ColumnName := Utf8ToString(Stmt.FieldName(ColIndex));
            Builder.Append(EscapeCSVCell(ColumnName));
            if ColIndex < ColumnCount - 1 then
              Builder.Append(',');  // Comma separator
          end;
          Builder.Append(#13#10);  // CRLF
        end;

        // Write first data row (already fetched by Step above)
        var RowCount := 0;
        repeat
          for var ColIndex := 0 to ColumnCount - 1 do
          begin
            var ColName: RawUtf8;
            Stmt.FieldUtf8(ColIndex, ColName);
            Builder.Append(EscapeCSVCell(Utf8ToString(ColName)));
            if ColIndex < ColumnCount - 1 then
              Builder.Append(',');  // Comma separator
          end;
          Builder.Append(#13#10);  // CRLF

          Inc(RowCount);

          // Check record limit
          if RowCount >= EffectiveLimit then
            Break;

        until Stmt.Step <> SQLITE_ROW;

        Result.RowsExported := RowCount;

      finally
        Stmt.Close;
      end;

      // Save CSV to file with UTF-8 encoding
      try
        System.IOUtils.TFile.WriteAllText(AOutputPath, Builder.ToString, TEncoding.UTF8);
        Result.FilePath := AOutputPath;
      except
        on E: Exception do
        begin
          Result.ErrorMessage := 'Failed to write CSV file: ' + E.Message;
          Exit;
        end;
      end;

      // Success!
      Result.Success := True;

    finally
      Builder.Free;
      DB.Free;
    end;

  except
    on E: Exception do
      Result.ErrorMessage := 'Error exporting to CSV: ' + E.Message;
  end;
end;

class function TTableToCSV.ExportTableToCSV(
  const ADatabasePath: string;
  const ATableName: string;
  const AOutputPath: string;
  const AOptions: TCSVExportOptions): TCSVExportResult;
begin
  // Build SQL query from table name
  var SQL := Format('SELECT * FROM %s', [QuoteSqlId(ATableName)]);
  if AOptions.RecordLimit > 0 then
    SQL := SQL + ' LIMIT ' + IntToStr(Min(AOptions.RecordLimit, MAX_EXPORT_ROWS));

  // Call core API
  Result := ExportQueryToCSV(ADatabasePath, SQL, AOutputPath, AOptions);
end;

end.
