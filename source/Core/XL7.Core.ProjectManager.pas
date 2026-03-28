unit XL7.Core.ProjectManager;

interface

uses
  System.SysUtils,
  OXmlPDOM,
  XL7.Data.MetadataXML,
  XL7.Data.DataRepository,
  XL7.Core.Types,
  XL7.Core.RegionDetector,
  XL7.Excel.WorkbookProvider,
  XL7.Utils.FileOperations;

type
  // Progress callback for UI updates
  TProjectProgressCallback = reference to procedure(
    const CurrentFile: string;
    FileIndex, TotalFiles: Integer;
    const Message: string
  );

  // Options for creating a new project
  TProjectCreationOptions = record
    ProjectName: string;
    OutputPath: string;
    Author: string;
    Description: string;

    class function Default(const AProjectName: string): TProjectCreationOptions; static;
  end;

  // Result of project creation/update operation
  TProjectCreationResult = record
    Success: Boolean;
    MetadataFilePath: string;
    DataFolderPath: string;
    ProjectRootPath: string;
    FilesProcessed: Integer;
    WorksheetsProcessed: Integer;
    RegionsDetected: Integer;
    ErrorMessage: string;
    ElapsedMs: Int64;

    function Summary: string;
  end;

  // Result of database population operation
  TDatabasePopulationResult = record
    Success: Boolean;
    DatabasesCreated: Integer;
    DatabasesSkipped: Integer;
    TablesCreated: Integer;
    RowsExported: Int64;
    ErrorMessage: string;
    ElapsedMs: Int64;

    function Summary: string;
  end;

  // Column metadata for schema change detection
  TColumnMetadata = record
    Name: string;
    DataType: string;  // INTEGER, REAL, TEXT
  end;
  TColumnMetadataArray = TArray<TColumnMetadata>;

  // Stateless project manager (like TWorkbookProviderFactory)
  TProjectManager = class
  public
    // Create new project from files
    class function CreateProject(
      const Files: TArray<string>;
      const Options: TProjectCreationOptions;
      const ProgressCallback: TProjectProgressCallback = nil;
      const SharedProvider: IWorkbookProvider = nil
    ): TProjectCreationResult;

    // Add files to existing project
    class function AddFilesToProject(
      const MetadataFilePath: string;
      const Files: TArray<string>;
      const ProgressCallback: TProjectProgressCallback = nil;
      const SharedProvider: IWorkbookProvider = nil
    ): TProjectCreationResult;

    // Populate databases from metadata (smart incremental)
    class function PopulateDatabases(
      const MetadataFilePath: string;
      const ProgressCallback: TProjectProgressCallback = nil;
      const ForceRecreate: Boolean = False;
      const SharedProvider: IWorkbookProvider = nil
    ): TDatabasePopulationResult;

    // Generate default project name with timestamp
    class function GenerateDefaultProjectName: string;

    // Validate options before creating project
    class function ValidateOptions(
      const Options: TProjectCreationOptions;
      out ErrorMessage: string
    ): Boolean;

  private
    // Core file processing logic (shared by CreateProject and AddFilesToProject)
    class procedure ProcessFilesCore(
      Meta: TXL7MetadataXML;
      const Files: TArray<string>;
      var Stats: TProjectCreationResult;
      const ProgressCallback: TProjectProgressCallback;
      const SharedProvider: IWorkbookProvider = nil
    );

    // Process single workbook database creation
    class procedure ProcessWorkbookDatabase(
      const WorkbookNode: PXMLNode;
      const DataFolder: string;
      ForceRecreate: Boolean;
      var Stats: TDatabasePopulationResult;
      const ProgressCallback: TProjectProgressCallback;
      WorkbookIndex, TotalWorkbooks: Integer;
      const SharedProvider: IWorkbookProvider = nil
    );

    // Detect schema changes by comparing old and new column metadata
    class function DetectSchemaChange(
      const OldColumns: IXMLNodeList;
      const NewColumns: TColumnMetadataArray
    ): Boolean;

    // Populate column metadata for all regions from SQLite databases
    class procedure PopulateColumnMetadata(
      Meta: TXL7MetadataXML;
      const DataFolder: string
    );

  end;

var
  // Global configurable projects folder
  DefaultProjectsFolder: string = '';

implementation

uses
  System.Classes,
  System.IOUtils,
  Winapi.Windows,
  System.Generics.Collections,
  mormot.core.base,
  mormot.core.text,
  mormot.core.unicode,
  mormot.db.raw.sqlite3,
  XL7.Utils.Logger;

{ TProjectCreationOptions }

class function TProjectCreationOptions.Default(
  const AProjectName: string
): TProjectCreationOptions;
begin
  Result.ProjectName := AProjectName;
  Result.OutputPath := '';  // Will use DefaultProjectsFolder
  Result.Author := GetEnvironmentVariable('USERNAME');
  Result.Description := '';
end;

{ TProjectCreationResult }

function TProjectCreationResult.Summary: string;
begin
  if Success then
    Result := Format('Success: %d files, %d worksheets, %d regions in %.1f s',
      [FilesProcessed, WorksheetsProcessed, RegionsDetected, ElapsedMs / 1000])
  else
    Result := 'Error: ' + ErrorMessage;
end;

{ TDatabasePopulationResult }

function TDatabasePopulationResult.Summary: string;
begin
  if Success then
    Result := Format('Created %d database(s), skipped %d, %d table(s), %d row(s) in %.1f s',
      [DatabasesCreated, DatabasesSkipped, TablesCreated, RowsExported, ElapsedMs / 1000])
  else
    Result := 'Error: ' + ErrorMessage;
end;

{ TProjectManager }

class function TProjectManager.CreateProject(
  const Files: TArray<string>;
  const Options: TProjectCreationOptions;
  const ProgressCallback: TProjectProgressCallback;
  const SharedProvider: IWorkbookProvider
): TProjectCreationResult;
begin
  Result := Default(TProjectCreationResult);

  LogBegin('Creating project');
  try
    try
      // Validate options
      var ErrorMsg: string;
      if not ValidateOptions(Options, ErrorMsg) then
      begin
        Result.ErrorMessage := ErrorMsg;
        Exit;
      end;

      // Use DefaultProjectsFolder if OutputPath not specified
      var OutputPath := Options.OutputPath;
      if OutputPath = '' then
        OutputPath := DefaultProjectsFolder;

      // Create project root folder: {OutputPath}\{ProjectName}\
      var ProjectRoot := TPath.Combine(OutputPath, Options.ProjectName);
      if not TDirectory.Exists(ProjectRoot) then
        ForceDirectories(ProjectRoot);

      // Create data subfolder: {ProjectRoot}\data\
      var DataFolder := TPath.Combine(ProjectRoot, 'data');
      if not TDirectory.Exists(DataFolder) then
        ForceDirectories(DataFolder);

      // Create metadata file path: {ProjectRoot}\metadata.xl7.xml
      var MetaFilePath := TPath.Combine(ProjectRoot, 'metadata.xl7.xml');
      Result.MetadataFilePath := MetaFilePath;
      Result.DataFolderPath := DataFolder;
      Result.ProjectRootPath := ProjectRoot;

      // Create and initialize metadata
      var Meta := TXL7MetadataXML.Create(MetaFilePath);
      try
        Meta.CreateNew(Options.ProjectName, Options.Author, Options.Description);

        // Process files (core logic)
        ProcessFilesCore(Meta, Files, Result, ProgressCallback, SharedProvider);

        // Save metadata
        Meta.Save;

        Result.Success := True;
      finally
        Meta.Free;
      end;

    except
      on E: Exception do
      begin
        Result.Success := False;
        Result.ErrorMessage := E.Message;
      end;
    end;
  finally
    LogEnd;
    Result.ElapsedMs := Round(XL7.Utils.Logger.LastTime * 1000);
  end;
end;

class function TProjectManager.AddFilesToProject(
  const MetadataFilePath: string;
  const Files: TArray<string>;
  const ProgressCallback: TProjectProgressCallback;
  const SharedProvider: IWorkbookProvider
): TProjectCreationResult;
begin
  Result := Default(TProjectCreationResult);

  LogBegin('Adding files to project');
  try
    // Verify metadata file exists
    if not TFile.Exists(MetadataFilePath) then
      raise Exception.CreateFmt('Metadata file not found: %s', [MetadataFilePath]);

    // Load existing metadata
    var Meta := TXL7MetadataXML.Create(MetadataFilePath);
    try
      Meta.Load;

      // Process new files (reuse core logic)
      ProcessFilesCore(Meta, Files, Result, ProgressCallback, SharedProvider);

      // Save updated metadata
      Meta.Save;

      Result.Success := True;
      Result.MetadataFilePath := MetadataFilePath;

      // Derive project paths from metadata file location
      Result.ProjectRootPath := ExtractFilePath(ExcludeTrailingPathDelimiter(MetadataFilePath));
      Result.DataFolderPath := TPath.Combine(Result.ProjectRootPath, 'data');
    finally
      Meta.Free;
      LogEnd;
      Result.ElapsedMs := Round(XL7.Utils.Logger.LastTime * 1000);
    end;

  except
    on E: Exception do
    begin
      Result.Success := False;
      Result.ErrorMessage := E.Message;
    end;
  end;
end;

class procedure TProjectManager.ProcessFilesCore(
  Meta: TXL7MetadataXML;
  const Files: TArray<string>;
  var Stats: TProjectCreationResult;
  const ProgressCallback: TProjectProgressCallback;
  const SharedProvider: IWorkbookProvider
);
begin
  var Scanner := TRangeScanner.Create;
  try
    for var FileIdx := 0 to High(Files) do
    begin
      var FilePath := Files[FileIdx];
      var FileName := ExtractFileName(FilePath);

      // Report progress
      if Assigned(ProgressCallback) then
        ProgressCallback(FileName, FileIdx + 1, Length(Files),
          'Processing ' + FileName);

      // Compute file hash
      var FileHash := ComputeFileHash(FilePath);

      // Check for duplicate workbook before adding
      if Meta.FindWorkbookByPath(FilePath) <> nil then
      begin
        Inc(Stats.FilesProcessed);
        Continue;  // Skip to next file
      end;

      // Add workbook to metadata
      Meta.AddWorkbook(FilePath, FileName, FileHash);

      // Use shared provider if available, else create new one
      var Provider: IWorkbookProvider;
      if Assigned(SharedProvider) then
        Provider := SharedProvider
      else
        Provider := TWorkbookProviderFactory.CreateProviderForFile(FilePath);

      var Workbook := Provider.OpenWorkbook(FilePath, True);
      try
        // Process each worksheet
        for var I := 0 to Workbook.WorksheetCount - 1 do
        begin
          var Worksheet := Workbook.Worksheets[I];
          Meta.AddWorksheet(FileName, Worksheet.Name, I);

          // Detect regions
          var Detections := Scanner.DetectRegions(Worksheet.UsedRange);

          // Add detected regions
          for var J := 0 to High(Detections) do
          begin
            Meta.AddDetectedRegion(FileName, Worksheet.Name, Detections[J]);
            Inc(Stats.RegionsDetected);
          end;

          Inc(Stats.WorksheetsProcessed);
        end;
      finally
        Provider.CloseWorkbook(Workbook);
      end;

      Inc(Stats.FilesProcessed);
      Meta.Save;  // Save incrementally for crash recovery
    end;
  finally
    Scanner.Free;
  end;
end;

class function TProjectManager.GenerateDefaultProjectName: string;
begin
  Result := 'Project_' + FormatDateTime('yyyymmdd_hhnnss', Now);
end;

class function TProjectManager.ValidateOptions(
  const Options: TProjectCreationOptions;
  out ErrorMessage: string
): Boolean;
begin
  Result := False;

  // Check project name
  if Options.ProjectName.Trim = '' then
  begin
    ErrorMessage := 'Project name cannot be empty';
    Exit;
  end;

  // Check invalid characters in project name
  if not IsValidFileName(Options.ProjectName) then
  begin
    ErrorMessage := 'Project name contains invalid characters';
    Exit;
  end;

  // Success
  ErrorMessage := '';
  Result := True;
end;

class function TProjectManager.PopulateDatabases(
  const MetadataFilePath: string;
  const ProgressCallback: TProjectProgressCallback;
  const ForceRecreate: Boolean;
  const SharedProvider: IWorkbookProvider
): TDatabasePopulationResult;
begin
  Result := Default(TDatabasePopulationResult);

  LogBegin('Populating databases');
  try
    // Verify metadata file exists
    if not TFile.Exists(MetadataFilePath) then
      raise Exception.CreateFmt('Metadata file not found: %s', [MetadataFilePath]);

    // Load metadata
    var Meta := TXL7MetadataXML.Create(MetadataFilePath);
    try
      Meta.Load;

      // Get project paths
      var ProjectRoot := ExtractFilePath(ExcludeTrailingPathDelimiter(MetadataFilePath));
      var DataFolder := TPath.Combine(ProjectRoot, 'data');

      // Ensure data folder exists
      if not TDirectory.Exists(DataFolder) then
        ForceDirectories(DataFolder);

      // Get all workbooks
      var Workbooks := Meta.GetAllWorkbooks;

      // Process each workbook
      for var I := 0 to Workbooks.Count - 1 do
      begin
        ProcessWorkbookDatabase(
          Workbooks[I],
          DataFolder,
          ForceRecreate,
          Result,
          ProgressCallback,
          I + 1,
          Workbooks.Count,
          SharedProvider
        );
      end;

      // NEW: Populate column metadata for all regions
      PopulateColumnMetadata(Meta, DataFolder);

      Result.Success := True;
    finally
      Meta.Free;
      LogEnd;
      Result.ElapsedMs := Round(XL7.Utils.Logger.LastTime * 1000);
    end;

  except
    on E: Exception do
    begin
      Result.Success := False;
      Result.ErrorMessage := E.Message;
    end;
  end;
end;

class procedure TProjectManager.ProcessWorkbookDatabase(
  const WorkbookNode: PXMLNode;
  const DataFolder: string;
  ForceRecreate: Boolean;
  var Stats: TDatabasePopulationResult;
  const ProgressCallback: TProjectProgressCallback;
  WorkbookIndex, TotalWorkbooks: Integer;
  const SharedProvider: IWorkbookProvider
);
begin
  // Get workbook info directly from node
  var FilePath := WorkbookNode.GetAttribute('path');
  var FileName := GetNodeText(WorkbookNode, 'filename');
  var StoredHash := GetNodeText(WorkbookNode, 'filehash');

  // Report progress
  if Assigned(ProgressCallback) then
    ProgressCallback(FileName, WorkbookIndex, TotalWorkbooks,
      'Checking ' + FileName);

  // Determine if database needs creation
  var CurrentHash := ComputeFileHash(FilePath);
  var DatabasePath := TPath.Combine(DataFolder,
    ChangeFileExt(ExtractFileName(FilePath), '') + '_' + Copy(CurrentHash, 1, 4) + '.xl7.sqlite');

  var ShouldCreate := ForceRecreate or
                      (CurrentHash <> StoredHash) or
                      not TFile.Exists(DatabasePath);

  if not ShouldCreate then
  begin
    // Skip unchanged workbook
    if Assigned(ProgressCallback) then
      ProgressCallback(FileName, WorkbookIndex, TotalWorkbooks,
        'Skipping ' + FileName + ' (unchanged)');
    Inc(Stats.DatabasesSkipped);
    Exit;
  end;

  // Report progress
  if Assigned(ProgressCallback) then
    ProgressCallback(FileName, WorkbookIndex, TotalWorkbooks,
      'Creating database for ' + FileName);

  // Create database repository
  var Repo := TWorkbookDataRepository.Create(FilePath, DataFolder, 'Auto');
  try
    // Use shared provider if available, else create new one
    var Provider: IWorkbookProvider;
    if Assigned(SharedProvider) then
      Provider := SharedProvider
    else
      Provider := TWorkbookProviderFactory.CreateProviderForFile(FilePath);

    var ExcelWorkbook := Provider.OpenWorkbook(FilePath, True);
    try
      var Scanner := TRangeScanner.Create;
      try
        // Process each worksheet
        for var I := 0 to ExcelWorkbook.WorksheetCount - 1 do
        begin
          var Worksheet := ExcelWorkbook.Worksheets[I];
          var UsedRange := Worksheet.UsedRange;

          // Detect regions
          var Detections := Scanner.DetectRegions(UsedRange);

          // Export to SQLite
          if Length(Detections) > 0 then
            Repo.AddRegions(Worksheet.Name, UsedRange, Detections);

          // Update statistics
          Inc(Stats.TablesCreated, Length(Detections));

          // Count rows exported
          for var K := 0 to High(Detections) do
          begin
            var RowCount := Detections[K].Range.Bottom - Detections[K].Range.Top + 1;
            if Detections[K].HasHeader then
              Dec(RowCount);
            Inc(Stats.RowsExported, RowCount);
          end;
        end;
      finally
        Scanner.Free;
      end;
    finally
      Provider.CloseWorkbook(ExcelWorkbook);
    end;
  finally
    Repo.Free;  // Commits all transactions, closes database
  end;

  Inc(Stats.DatabasesCreated);
end;

/// Helper function: Get all columns from SQLite table in ONE query
function GetAllColumnsFromTable(
  DB: TSqlDatabase;
  const TableName: string): TColumnMetadataArray;
var
  Stmt: TSqlRequest;
  SQL: RawUtf8;
  List: TList<TColumnMetadata>;
  Info: TColumnMetadata;
  ColName, ColType: RawUtf8;
begin
  List := TList<TColumnMetadata>.Create;
  try
    // Use PRAGMA table_info() to get ALL columns in ONE query (efficient!)
    // Returns: cid|name|type|notnull|dflt_value|pk
    SQL := FormatUtf8('PRAGMA table_info(`%`)', [TableName]);
    Stmt.Prepare(DB.DB, SQL);
    try
      while Stmt.Step = SQLITE_ROW do
      begin
        Stmt.FieldUtf8(1, ColName);   // Column 1 = name
        Stmt.FieldUtf8(2, ColType);   // Column 2 = type
        Info.Name := Utf8ToString(ColName);
        Info.DataType := Utf8ToString(ColType);
        List.Add(Info);
      end;
    finally
      Stmt.Close;
    end;
    Result := List.ToArray;
  finally
    List.Free;
  end;
end;

/// Detect if schema has changed by comparing column metadata
class function TProjectManager.DetectSchemaChange(
  const OldColumns: IXMLNodeList;
  const NewColumns: TColumnMetadataArray): Boolean;
var
  I: Integer;
  OldColNode: PXMLNode;
  OldName, OldType: string;
  NameNode, TypeNode: PXMLNode;
begin
  // If column counts differ, schema changed
  if (OldColumns = nil) or (OldColumns.Count <> Length(NewColumns)) then
    Exit(True);

  // Check each column for name or type changes
  for I := 0 to OldColumns.Count - 1 do
  begin
    OldColNode := OldColumns.Get(I);

    // Get old column name and type
    if OldColNode.FindChild('name', NameNode) then
      OldName := NameNode.Text
    else
      Exit(True);  // Column missing name = schema changed

    if OldColNode.FindChild('datatype', TypeNode) then
      OldType := TypeNode.Text
    else
      OldType := '';

    // Compare with new column at same index
    if I > High(NewColumns) then
      Exit(True);  // Fewer new columns

    if (OldName <> NewColumns[I].Name) or (OldType <> NewColumns[I].DataType) then
      Exit(True);  // Name or type changed
  end;

  Result := False;  // No changes detected
end;

class procedure TProjectManager.PopulateColumnMetadata(
  Meta: TXL7MetadataXML;
  const DataFolder: string);
var
  Workbooks: IXMLNodeList;
  WorkbookNode, WorksheetNode, RegionNode: PXMLNode;
  Worksheets, Regions: IXMLNodeList;
  I, J, K: Integer;
  DatabaseInfo: TRegionDatabaseInfo;
  DB: TSqlDatabase;
  Columns: TColumnMetadataArray;
begin
  // Get all workbooks
  Workbooks := Meta.GetAllWorkbooks;
  if Workbooks.Count = 0 then
    Exit;

  // Iterate through all workbooks
  for I := 0 to Workbooks.Count - 1 do
  begin
    WorkbookNode := Workbooks.Get(I);

    // Get all worksheets in this workbook
    Worksheets := WorkbookNode.SelectNodes('worksheets/worksheet');
    if (Worksheets = nil) or (Worksheets.Count = 0) then
      Continue;

    for J := 0 to Worksheets.Count - 1 do
    begin
      WorksheetNode := Worksheets.Get(J);

      // Get all regions in this worksheet
      Regions := WorksheetNode.SelectNodes('regions/region');
      if (Regions = nil) or (Regions.Count = 0) then
        Continue;

      for K := 0 to Regions.Count - 1 do
      begin
        RegionNode := Regions.Get(K);

        // Get database path and table name for this region
        DatabaseInfo := TWorkbookDataRepository.GetRegionDatabaseInfo(RegionNode, DataFolder);

        if not DatabaseInfo.Valid then
          Continue;

        if not FileExists(DatabaseInfo.DatabasePath) then
          Continue;

        // Open database and get column metadata
        DB := TSqlDatabase.Create(DatabaseInfo.DatabasePath);
        try
          Columns := GetAllColumnsFromTable(DB, DatabaseInfo.TableName);

          // Get old columns before clearing
          var OldColumns := Meta.GetColumns(RegionNode);

          // Detect schema change
          var SchemaChanged := DetectSchemaChange(OldColumns, Columns);

          // Clear existing columns and add new ones
          Meta.ClearColumns(RegionNode);
          for var ColIdx := 0 to High(Columns) do
            Meta.AddColumn(RegionNode, ColIdx, Columns[ColIdx].Name, Columns[ColIdx].DataType);

          // If schema changed, update timestamp and invalidate join proposals
          if SchemaChanged then
          begin
            var NaturalKeyNode: PXMLNode;
            if RegionNode.FindChild('naturalkey', NaturalKeyNode) then
            begin
              var RegionKey := NaturalKeyNode.Text;

              // Set structure change timestamp
              Meta.SetRegionLastStructureChange(RegionNode, Now);

              // Invalidate all join proposals involving this region
              Meta.InvalidateJoinProposalsForRegion(RegionKey);
            end;
          end;
        finally
          DB.Free;
        end;
      end;
    end;
  end;

  // Save metadata with populated columns
  Meta.Save;
end;

initialization
  // Set default to executable folder + 'projects\'
  DefaultProjectsFolder := TPath.Combine(
    ExtractFilePath(ParamStr(0)), 'projects');

end.
