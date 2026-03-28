unit XL7.Console.XlsxWriter;

interface

uses
  System.SysUtils,
  System.IOUtils,
  System.Classes,
  System.UITypes,
  mormot.core.base,
  mormot.core.unicode,
  mormot.db.raw.sqlite3,
  OExport,
  OExport_NoGUI;

type
  TXlsxWriteResult = record
    Success: Boolean;
    ErrorMessage: string;
    WorksheetsWritten: Integer;
    TotalRows: Int64;
    FilePath: string;
  end;

  TConsoleXlsxWriter = class
  public
    class function WriteResultsToXlsx(
      const ADatabasePaths: TArray<string>;
      const ATableNames: TArray<string>;
      const ASheetTitles: TArray<string>;
      const AOutputPath: string
    ): TXlsxWriteResult;

    class procedure WriteQueryToWorksheet(
      AExport: TOExport;
      const ADatabasePath: string;
      const ATableName: string;
      const AWorksheetTitle: string;
      out ARowCount: Int64
    );
  end;

implementation

class procedure TConsoleXlsxWriter.WriteQueryToWorksheet(
  AExport: TOExport;
  const ADatabasePath: string;
  const ATableName: string;
  const AWorksheetTitle: string;
  out ARowCount: Int64);
var
  Stmt: TSqlRequest;
  SheetTitle: string;
begin
  ARowCount := 0;

  // Worksheet names limited to 31 chars in Excel
  SheetTitle := AWorksheetTitle;
  if Length(SheetTitle) > 31 then
    SheetTitle := Copy(SheetTitle, 1, 31);

  var DB := TSqlDatabase.Create(ADatabasePath);
  try
    var WS := AExport.AddWorkSheet(SheetTitle);

    var SQL: RawUtf8 := 'SELECT * FROM "' + StringToUtf8(ATableName) + '"';
    Stmt.Prepare(DB.DB, SQL);
    try
      if Stmt.Step <> SQLITE_ROW then
        Exit;

      var ColCount := Stmt.FieldCount;

      // Header row
      var HeaderRow := WS.AddRow;
      for var I := 0 to ColCount - 1 do
      begin
        HeaderRow.AddCellString(Utf8ToString(Stmt.FieldName(I)))
          .SetFontStyle([TFontStyle.fsBold]);
      end;

      // Data rows
      repeat
        var DataRow := WS.AddRow;
        for var I := 0 to ColCount - 1 do
        begin
          var ColValue: RawUtf8;
          Stmt.FieldUtf8(I, ColValue);
          DataRow.AddCellString(Utf8ToString(ColValue));
        end;
        Inc(ARowCount);
      until Stmt.Step <> SQLITE_ROW;

    finally
      Stmt.Close;
    end;
  finally
    DB.Free;
  end;
end;

class function TConsoleXlsxWriter.WriteResultsToXlsx(
  const ADatabasePaths: TArray<string>;
  const ATableNames: TArray<string>;
  const ASheetTitles: TArray<string>;
  const AOutputPath: string
): TXlsxWriteResult;
begin
  Result := Default(TXlsxWriteResult);

  if Length(ADatabasePaths) = 0 then
  begin
    Result.ErrorMessage := 'No results to export';
    Exit;
  end;

  try
    var Export := TOExport.Create;
    try
      for var I := 0 to High(ADatabasePaths) do
      begin
        if not FileExists(ADatabasePaths[I]) then
        begin
          WriteLn('  Warning: database not found: ', ADatabasePaths[I]);
          Continue;
        end;

        var RowCount: Int64;
        WriteQueryToWorksheet(Export, ADatabasePaths[I], ATableNames[I],
          ASheetTitles[I], RowCount);
        Inc(Result.WorksheetsWritten);
        Result.TotalRows := Result.TotalRows + RowCount;
      end;

      if Result.WorksheetsWritten = 0 then
      begin
        Result.ErrorMessage := 'No worksheets were written';
        Exit;
      end;

      // Ensure output directory exists
      var OutputDir := ExtractFilePath(AOutputPath);
      if (OutputDir <> '') and not DirectoryExists(OutputDir) then
        ForceDirectories(OutputDir);

      Export.SaveToFile(AOutputPath, TOExporterXLSX);
      Result.FilePath := AOutputPath;
      Result.Success := True;

    finally
      Export.Free;
    end;
  except
    on E: Exception do
      Result.ErrorMessage := E.Message;
  end;
end;

end.
