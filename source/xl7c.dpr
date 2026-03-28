program xl7c;

{$APPTYPE CONSOLE}

uses
  System.SysUtils,
  System.Classes,
  System.IOUtils,
  System.Math,
  System.TypInfo,
  System.Generics.Collections,
  XL7.Core.Types in 'Core\XL7.Core.Types.pas',
  XL7.Core.RegionDetector in 'Core\XL7.Core.RegionDetector.pas',
  XL7.Core.RegionTitleValidator in 'Core\XL7.Core.RegionTitleValidator.pas',
  XL7.Core.JoinAnalyzer in 'Core\XL7.Core.JoinAnalyzer.pas',
  XL7.Core.TableSimilarityAnalyzer in 'Core\XL7.Core.TableSimilarityAnalyzer.pas',
  XL7.Core.ProjectManager in 'Core\XL7.Core.ProjectManager.pas',
  XL7.Core.CommandLine in 'Core\XL7.Core.CommandLine.pas',
  XL7.Data.MetadataXML in 'Data\XL7.Data.MetadataXML.pas',
  XL7.Data.DataRepository in 'Data\XL7.Data.DataRepository.pas',
  XL7.Data.StreamingExporter in 'Data\XL7.Data.StreamingExporter.pas',
  XL7.Data.JoinExecutor in 'Data\XL7.Data.JoinExecutor.pas',
  XL7.Data.ResultManager in 'Data\XL7.Data.ResultManager.pas',
  XL7.Data.TableToCSV in 'Data\XL7.Data.TableToCSV.pas',
  XL7.Data.TableToClipboard in 'Data\XL7.Data.TableToClipboard.pas',
  XL7.Excel.WorkbookProvider in 'Excel\XL7.Excel.WorkbookProvider.pas',
  XL7.Excel.OExportProvider in 'Excel\XL7.Excel.OExportProvider.pas',
  XL7.Excel.ComProvider in 'Excel\XL7.Excel.ComProvider.pas',
  XL7.Excel.ClipboardReader in 'Excel\XL7.Excel.ClipboardReader.pas',
  XL7.Excel.DataParser in 'Excel\XL7.Excel.DataParser.pas',
  XL7.Utils.Logger in 'Utils\XL7.Utils.Logger.pas',
  XL7.Utils.FastByteTable in 'Utils\XL7.Utils.FastByteTable.pas',
  XL7.Utils.TableOperations in 'Utils\XL7.Utils.TableOperations.pas',
  XL7.Utils.FileOperations in 'Utils\XL7.Utils.FileOperations.pas',
  XL7.Utils.DateParser in 'Utils\XL7.Utils.DateParser.pas',
  XL7.Utils.XMLNodeHelpers in 'Utils\XL7.Utils.XMLNodeHelpers.pas',
  XL7.Console.XlsxWriter in 'XL7.Console.XlsxWriter.pas';

type
  TConsoleOptions = record
    InputPaths: TArray<string>;
    OutputFolder: string;
    Threshold: Double;
    AutoMode: Boolean;
    ExportCSV: Boolean;
    ShowHelp: Boolean;
    IsValid: Boolean;
    ErrorMessage: string;
  end;

// ---------------------------------------------------------------------------
// Command-line parsing
// ---------------------------------------------------------------------------

procedure ShowHelp;
begin
  WriteLn('xl7c - XL7 Console (Excel Analysis Tool)');
  WriteLn;
  WriteLn('Usage:');
  WriteLn('  xl7c <file1.xlsx> [file2.xlsx ...] [options]');
  WriteLn('  xl7c <directory> [options]');
  WriteLn;
  WriteLn('Options:');
  WriteLn('  -o <folder>    Output folder for results (default: next to first input)');
  WriteLn('  -t <threshold> Confidence threshold for auto-accept (0.0-1.0)');
  WriteLn('  --auto         Non-interactive: accept all above threshold, skip prompt');
  WriteLn('  --csv          Export results as CSV instead of XLSX');
  WriteLn('  --help         Show this help');
  WriteLn;
  WriteLn('Examples:');
  WriteLn('  xl7c Sales.xlsx Customers.xlsx');
  WriteLn('  xl7c "C:\Data\Reports" -o "C:\Results"');
  WriteLn('  xl7c data.xlsx -t 0.8 --auto');
end;

function ParseOptions: TConsoleOptions;
var
  I: Integer;
  Param: string;
  Paths: TList<string>;
begin
  Result := Default(TConsoleOptions);
  Result.Threshold := 0.7;  // Default threshold

  if ParamCount = 0 then
  begin
    Result.ShowHelp := True;
    Exit;
  end;

  Paths := TList<string>.Create;
  try
    I := 1;
    while I <= ParamCount do
    begin
      Param := ParamStr(I);

      if SameText(Param, '--help') or SameText(Param, '-h') then
      begin
        Result.ShowHelp := True;
        Exit;
      end
      else if SameText(Param, '--auto') then
        Result.AutoMode := True
      else if SameText(Param, '--csv') then
        Result.ExportCSV := True
      else if SameText(Param, '-o') then
      begin
        Inc(I);
        if I > ParamCount then
        begin
          Result.ErrorMessage := '-o requires a folder path';
          Exit;
        end;
        Result.OutputFolder := ExpandFileName(ParamStr(I));
      end
      else if SameText(Param, '-t') then
      begin
        Inc(I);
        if I > ParamCount then
        begin
          Result.ErrorMessage := '-t requires a number (0.0-1.0)';
          Exit;
        end;
        var FmtSettings := TFormatSettings.Invariant;
        if not TryStrToFloat(ParamStr(I), Result.Threshold, FmtSettings) then
        begin
          Result.ErrorMessage := 'Invalid threshold: ' + ParamStr(I);
          Exit;
        end;
        Result.Threshold := EnsureRange(Result.Threshold, 0.0, 1.0);
      end
      else if Param.StartsWith('-') then
      begin
        Result.ErrorMessage := 'Unknown option: ' + Param;
        Exit;
      end
      else
        Paths.Add(ExpandFileName(Param));

      Inc(I);
    end;

    Result.InputPaths := Paths.ToArray;

    if Length(Result.InputPaths) = 0 then
    begin
      Result.ErrorMessage := 'No input files or directories specified';
      Exit;
    end;

    // Validate paths
    for var Path in Result.InputPaths do
    begin
      if not TFile.Exists(Path) and not TDirectory.Exists(Path) then
      begin
        Result.ErrorMessage := 'Not found: ' + Path;
        Exit;
      end;
    end;

    Result.IsValid := True;
  finally
    Paths.Free;
  end;
end;

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function ShortenRegionKey(const AKey: string): string;
var
  Parts: TArray<string>;
begin
  // Natural key: "Workbook.xlsx::Sheet1::A1:D10" -> "Workbook::Sheet1"
  Parts := AKey.Split(['::']);
  if Length(Parts) >= 2 then
    Result := ChangeFileExt(ExtractFileName(Parts[0]), '') + '::' + Parts[1]
  else
    Result := AKey;
end;

function CategoryStr(ACategory: TSuggestionCategory): string;
begin
  Result := UpperCase(SuggestionCategoryToString(ACategory));
end;

function ColumnsStr(const AProposal: TJoinProposal): string;
begin
  if AProposal.IsCompound then
    Result := Format('(%d column pairs)', [Length(AProposal.ColumnPairs)])
  else
    Result := AProposal.LeftColumnName + ' = ' + AProposal.RightColumnName;
end;

// ---------------------------------------------------------------------------
// Display proposals
// ---------------------------------------------------------------------------

procedure DisplayProposals(const AProposals: TArray<TJoinProposal>);
begin
  WriteLn;
  WriteLn(Format('=== Join Proposals (%d found) ===', [Length(AProposals)]));
  WriteLn;

  if Length(AProposals) = 0 then
  begin
    WriteLn('  No join proposals found.');
    Exit;
  end;

  WriteLn(' #   Conf  Type       Left                    Right                   On');
  WriteLn('---  ----  ---------  ----------------------  ----------------------  --------------------');

  for var I := 0 to High(AProposals) do
  begin
    var P := AProposals[I];
    WriteLn(Format('%2d   %.2f  %-9s  %-22s  %-22s  %s', [
      I + 1,
      P.Confidence,
      CategoryStr(P.Category),
      Copy(ShortenRegionKey(P.LeftRegionKey), 1, 22),
      Copy(ShortenRegionKey(P.RightRegionKey), 1, 22),
      ColumnsStr(P)
    ]));
  end;
  WriteLn;
end;

// ---------------------------------------------------------------------------
// Interactive selection
// ---------------------------------------------------------------------------

function SelectProposals(const AProposals: TArray<TJoinProposal>;
  AAutoMode: Boolean; AThreshold: Double): TArray<Integer>;
var
  Selected: TList<Integer>;
  Input: string;
begin
  Selected := TList<Integer>.Create;
  try
    if AAutoMode then
    begin
      // Auto-accept all above threshold
      for var I := 0 to High(AProposals) do
        if AProposals[I].Confidence >= AThreshold then
          Selected.Add(I);
      WriteLn(Format('Auto-accepted %d proposals (threshold >= %.2f)',
        [Selected.Count, AThreshold]));
    end
    else
    begin
      WriteLn('Accept proposals:');
      WriteLn('  numbers (1 3 5)  - accept specific proposals');
      WriteLn('  a                - accept all');
      WriteLn('  >0.8             - accept all with confidence >= 0.8');
      WriteLn('  q                - quit without exporting');
      Write('Your choice: ');
      ReadLn(Input);
      Input := Input.Trim;

      if SameText(Input, 'q') or (Input = '') then
      begin
        WriteLn('No proposals accepted.');
        Result := nil;
        Exit;
      end
      else if SameText(Input, 'a') then
      begin
        for var I := 0 to High(AProposals) do
          Selected.Add(I);
      end
      else if Input.StartsWith('>') then
      begin
        var ThreshVal: Double;
        var Fmt := TFormatSettings.Invariant;
        if TryStrToFloat(Copy(Input, 2), ThreshVal, Fmt) then
        begin
          for var I := 0 to High(AProposals) do
            if AProposals[I].Confidence >= ThreshVal then
              Selected.Add(I);
          WriteLn(Format('Selected %d proposals above %.2f', [Selected.Count, ThreshVal]));
        end
        else
          WriteLn('Invalid threshold, accepting none.');
      end
      else
      begin
        // Parse space/comma-separated numbers
        var Parts := Input.Replace(',', ' ').Split([' '], TStringSplitOptions.ExcludeEmpty);
        for var Part in Parts do
        begin
          var Num: Integer;
          if TryStrToInt(Part, Num) and (Num >= 1) and (Num <= Length(AProposals)) then
            Selected.Add(Num - 1)
          else
            WriteLn('  Skipping invalid: ', Part);
        end;
      end;
    end;

    Result := Selected.ToArray;
  finally
    Selected.Free;
  end;
end;

// ---------------------------------------------------------------------------
// Main workflow
// ---------------------------------------------------------------------------

procedure Run;
var
  Options: TConsoleOptions;
  Files: TArray<string>;
  Provider: IWorkbookProvider;
  ProjectOpts: TProjectCreationOptions;
  CreateResult: TProjectCreationResult;
  PopResult: TDatabasePopulationResult;
  Meta: TXL7MetadataXML;
  Analyzer: TJoinAnalyzer;
  Proposals: TArray<TJoinProposal>;
  Executor: TJoinExecutor;
  JoinOpts: TJoinExecutionOptions;
  SelectedIndices: TArray<Integer>;
begin
  Options := ParseOptions;

  if Options.ShowHelp then
  begin
    ShowHelp;
    Exit;
  end;

  if not Options.IsValid then
  begin
    WriteLn('Error: ', Options.ErrorMessage);
    ExitCode := 1;
    Exit;
  end;

  // Disable logger (no UI)
  XL7.Utils.Logger.Active := False;

  // Collect files from all input paths
  var AllFiles := TList<string>.Create;
  try
    for var InputPath in Options.InputPaths do
    begin
      var Collected := CollectExcelFiles(InputPath);
      for var F in Collected do
        AllFiles.Add(F);
    end;
    Files := AllFiles.ToArray;
  finally
    AllFiles.Free;
  end;

  if Length(Files) = 0 then
  begin
    WriteLn('Error: No Excel/CSV files found.');
    ExitCode := 1;
    Exit;
  end;

  WriteLn(Format('Found %d file(s) to process.', [Length(Files)]));

  // Derive project name from first file
  var ProjectName := ChangeFileExt(ExtractFileName(Files[0]), '');

  // Output folder
  if Options.OutputFolder = '' then
    Options.OutputFolder := TPath.Combine(ExtractFilePath(Files[0]), 'xl7c_output');
  ForceDirectories(Options.OutputFolder);

  // Create OExport provider (no Excel dependency)
  Provider := TOExportProvider.Create;

  // --- Phase 1: Create project ---
  WriteLn;
  WriteLn('--- Phase 1: Detecting tables ---');

  ProjectOpts := TProjectCreationOptions.Default(ProjectName);
  ProjectOpts.OutputPath := Options.OutputFolder;

  CreateResult := TProjectManager.CreateProject(
    Files, ProjectOpts,
    procedure(const CurrentFile: string; FileIndex, TotalFiles: Integer; const Msg: string)
    begin
      WriteLn(Format('  [%d/%d] %s', [FileIndex, TotalFiles, Msg]));
    end,
    Provider
  );

  if not CreateResult.Success then
  begin
    WriteLn('Error: ', CreateResult.ErrorMessage);
    ExitCode := 1;
    Exit;
  end;

  WriteLn(CreateResult.Summary);

  // --- Phase 2: Populate databases ---
  WriteLn;
  WriteLn('--- Phase 2: Creating SQLite tables ---');

  PopResult := TProjectManager.PopulateDatabases(
    CreateResult.MetadataFilePath,
    procedure(const CurrentFile: string; FileIndex, TotalFiles: Integer; const Msg: string)
    begin
      WriteLn(Format('  [%d/%d] %s', [FileIndex, TotalFiles, Msg]));
    end,
    False,
    Provider
  );

  if not PopResult.Success then
  begin
    WriteLn('Error: ', PopResult.ErrorMessage);
    ExitCode := 1;
    Exit;
  end;

  WriteLn(PopResult.Summary);

  // --- Phase 3: Analyze joins ---
  WriteLn;
  WriteLn('--- Phase 3: Analyzing joins ---');

  Meta := TXL7MetadataXML.Create(CreateResult.MetadataFilePath);
  try
    Meta.Load;

    Analyzer := TJoinAnalyzer.Create(Meta, CreateResult.DataFolderPath);
    try
      Analyzer.AnalyzeAllRegions;
      WriteLn('  Enhancing with data pattern analysis...');
      Analyzer.EnhanceProposalsWithDataAnalysis;
      Analyzer.SaveProposalsToMetadata;
      Proposals := Analyzer.GetProposals;
    finally
      Analyzer.Free;
    end;

    WriteLn(Format('  Found %d join proposals.', [Length(Proposals)]));

    if Length(Proposals) = 0 then
    begin
      WriteLn;
      WriteLn('No joins found. Nothing to export.');
      Exit;
    end;

    // --- Phase 4: Select proposals ---
    DisplayProposals(Proposals);
    SelectedIndices := SelectProposals(Proposals, Options.AutoMode, Options.Threshold);

    if (SelectedIndices = nil) or (Length(SelectedIndices) = 0) then
    begin
      WriteLn('No proposals selected. Exiting.');
      Exit;
    end;

    // Build accepted proposals array
    var AcceptedProposals: TArray<TJoinProposal>;
    SetLength(AcceptedProposals, Length(SelectedIndices));
    for var I := 0 to High(SelectedIndices) do
      AcceptedProposals[I] := Proposals[SelectedIndices[I]];

    // --- Phase 5: Execute joins ---
    WriteLn;
    WriteLn(Format('--- Phase 5: Executing %d join(s) ---', [Length(AcceptedProposals)]));

    JoinOpts := Default(TJoinExecutionOptions);
    JoinOpts.CreatePermanentTable := True;
    JoinOpts.IncludeAllColumns := True;
    JoinOpts.JoinType := jtLeft;

    Executor := TJoinExecutor.Create(Meta, CreateResult.DataFolderPath);
    try
      var Results := Executor.ExecuteJoins(AcceptedProposals, JoinOpts);

      // Collect successful results for export
      var DbPaths := TList<string>.Create;
      var TableNames := TList<string>.Create;
      var SheetTitles := TList<string>.Create;
      try
        for var I := 0 to High(Results) do
        begin
          if Results[I].Success then
          begin
            WriteLn(Format('  OK: %s (%d rows, %d ms)',
              [Results[I].ResultTableName, Results[I].RowCount,
               Results[I].ExecutionTimeMs]));
            DbPaths.Add(Results[I].ResultDatabasePath);
            TableNames.Add(Results[I].ResultTableName);
            // Sheet title: use result table name (unique), truncated to 31 chars
            var Title := Results[I].ResultTableName;
            if Length(Title) > 31 then
              Title := Copy(Title, 1, 31);
            // Ensure uniqueness by appending suffix if needed
            var BaseName := Title;
            var Suffix := 2;
            while SheetTitles.Contains(Title) do
            begin
              var SuffixStr := '_' + IntToStr(Suffix);
              Title := Copy(BaseName, 1, 31 - Length(SuffixStr)) + SuffixStr;
              Inc(Suffix);
            end;
            SheetTitles.Add(Title);
          end
          else
            WriteLn(Format('  FAIL: %s', [Results[I].ErrorMessage]));
        end;

        if DbPaths.Count = 0 then
        begin
          WriteLn('All joins failed. Nothing to export.');
          ExitCode := 1;
          Exit;
        end;

        // --- Phase 6: Export results ---
        WriteLn;
        WriteLn('--- Phase 6: Exporting results ---');

        if Options.ExportCSV then
        begin
          // CSV export
          for var I := 0 to DbPaths.Count - 1 do
          begin
            var CsvPath := TPath.Combine(Options.OutputFolder,
              TableNames[I] + '.csv');
            var CsvOpts := TCSVExportOptions.Default;
            var CsvResult := TTableToCSV.ExportTableToCSV(
              DbPaths[I], TableNames[I], CsvPath, CsvOpts);
            if CsvResult.Success then
              WriteLn(Format('  CSV: %s (%d rows)', [CsvPath, CsvResult.RowsExported]))
            else
              WriteLn(Format('  CSV FAIL: %s', [CsvResult.ErrorMessage]));
          end;
        end
        else
        begin
          // XLSX export
          var OutputFile := TPath.Combine(Options.OutputFolder,
            ProjectName + '_results.xlsx');
          var XlsxResult := TConsoleXlsxWriter.WriteResultsToXlsx(
            DbPaths.ToArray, TableNames.ToArray, SheetTitles.ToArray,
            OutputFile);
          if XlsxResult.Success then
          begin
            WriteLn(Format('  XLSX: %s', [XlsxResult.FilePath]));
            WriteLn(Format('  %d worksheet(s), %d total rows',
              [XlsxResult.WorksheetsWritten, XlsxResult.TotalRows]));
          end
          else
          begin
            WriteLn('  Export failed: ', XlsxResult.ErrorMessage);
            ExitCode := 1;
          end;
        end;

      finally
        DbPaths.Free;
        TableNames.Free;
        SheetTitles.Free;
      end;
    finally
      Executor.Free;
    end;

  finally
    Meta.Free;
  end;

  WriteLn;
  WriteLn('Done.');
end;

// ---------------------------------------------------------------------------

var
  LogList: TStringList;

begin
  LogList := TStringList.Create;
  try
    XL7.Utils.Logger.LogLines := LogList;

    try
      Run;
    except
      on E: Exception do
      begin
        WriteLn;
        WriteLn('FATAL: ', E.ClassName, ': ', E.Message);
        ExitCode := 1;
      end;
    end;
  finally
    LogList.Free;
  end;
end.
