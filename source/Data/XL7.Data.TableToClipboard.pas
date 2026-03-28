unit XL7.Data.TableToClipboard;

/// <summary>
/// Converts SQLite table data to TSV format and copies to clipboard
/// for manual pasting into Excel.
/// Optimized streaming approach - queries directly to TSV without intermediate arrays.
/// </summary>

interface

uses
  System.SysUtils,
  System.Classes,
  XL7.Excel.ClipboardReader,
  mormot.core.base,
  mormot.db.core,
  mormot.db.raw.sqlite3;

type
  /// <summary>
  /// Options for clipboard export operation
  /// </summary>
  TClipboardExportOptions = record
    IncludeHeader: Boolean;   // Include column names as first row
    RecordLimit: Integer;     // 0 = all records, >0 = limit to N records
    class function Default: TClipboardExportOptions; static;
  end;

  /// <summary>
  /// Result of clipboard export operation
  /// </summary>
  TClipboardExportResult = record
    Success: Boolean;
    ErrorMessage: string;
    RowsExported: Integer;
    ColumnsExported: Integer;
  end;

  /// <summary>
  /// Main class for exporting SQLite table data to clipboard as TSV
  /// </summary>
  TTableToClipboard = class
  public
    /// <summary>
    /// Core API: Execute SQL query and stream directly to TSV clipboard
    /// </summary>
    class function CopyQueryToClipboard(
      const ADatabasePath: string;
      const ASQLQuery: string;
      const AOptions: TClipboardExportOptions): TClipboardExportResult;

    /// <summary>
    /// Helper: Convert table name to SQL query, then call CopyQueryToClipboard
    /// </summary>
    class function CopyTableToClipboard(
      const ADatabasePath: string;
      const ATableName: string;
      const AOptions: TClipboardExportOptions): TClipboardExportResult;

    /// <summary>
    /// Utility: Build SQL query from table name with optional LIMIT
    /// </summary>
    class function BuildTableQuery(
      const ATableName: string;
      const ARecordLimit: Integer): string;

    /// <summary>
    /// Utility: Escape string value for TSV format (Excel-compatible)
    /// </summary>
    class function EscapeTSVCell(const AValue: string): string;
  end;

implementation

uses
  XL7.Utils.FileOperations;

{ TClipboardExportOptions }

class function TClipboardExportOptions.Default: TClipboardExportOptions;
begin
  Result.IncludeHeader := True;   // Include headers by default
  Result.RecordLimit := 0;        // Export all records by default
end;

{ TTableToClipboard }

class function TTableToClipboard.BuildTableQuery(
  const ATableName: string;
  const ARecordLimit: Integer): string;
begin
  Result := Format('SELECT * FROM %s', [QuoteSqlId(ATableName)]);
  if ARecordLimit > 0 then
    Result := Result + ' LIMIT ' + IntToStr(ARecordLimit);
end;

class function TTableToClipboard.EscapeTSVCell(const AValue: string): string;
begin
  if AValue.IsEmpty then
    Exit('');

  if AValue.IndexOfAny([#9, #13, #10, '"']) >= 0 then
    Result := AValue.QuotedString('"')
  else
    Result := AValue;
end;

class function TTableToClipboard.CopyQueryToClipboard(
  const ADatabasePath: string;
  const ASQLQuery: string;
  const AOptions: TClipboardExportOptions): TClipboardExportResult;
var
  Stmt: TSqlRequest;
begin
  Result := Default(TClipboardExportResult);

  // Validate database file exists
  if not FileExists(ADatabasePath) then
  begin
    Result.ErrorMessage := 'Database file not found: ' + ADatabasePath;
    Exit;
  end;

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
            Builder.Append(EscapeTSVCell(ColumnName));
            if ColIndex < ColumnCount - 1 then
              Builder.Append(#9);  // Tab separator
          end;
          Builder.Append(#13#10);  // CRLF
        end;

        // Write first data row (already fetched by Step above)
        var RowCount := 0;
        repeat
          for var ColIndex := 0 to ColumnCount - 1 do
          begin
            Builder.Append(EscapeTSVCell(Stmt.FieldS(ColIndex)));
            if ColIndex < ColumnCount - 1 then
              Builder.Append(#9);  // Tab separator
          end;
          Builder.Append(#13#10);  // CRLF

          Inc(RowCount);
        until Stmt.Step <> SQLITE_ROW;

        Result.RowsExported := RowCount;

      finally
        Stmt.Close;
      end;

      // Copy TSV to clipboard
      var TSV := Builder.ToString;
      if not TSafeClipboard.TrySetText(TSV) then
      begin
        Result.ErrorMessage := 'Failed to copy to clipboard after retries';
        Exit;
      end;

      // Success!
      Result.Success := True;

    finally
      Builder.Free;
      DB.Free;
    end;

  except
    on E: Exception do
      Result.ErrorMessage := 'Error: ' + E.Message;
  end;
end;

class function TTableToClipboard.CopyTableToClipboard(
  const ADatabasePath: string;
  const ATableName: string;
  const AOptions: TClipboardExportOptions): TClipboardExportResult;
begin
  // Build SQL query from table name
  var SQL := BuildTableQuery(ATableName, AOptions.RecordLimit);

  // Call core API
  Result := CopyQueryToClipboard(ADatabasePath, SQL, AOptions);
end;

end.
