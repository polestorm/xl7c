unit XL7.Data.MetadataXML;

{
  XL7 Metadata XML Manager - Natural Key Version

  Uses natural keys (FileName::WorksheetName::Address) instead of synthetic IDs.
  Supports optional aliases for user-friendly naming.

  Natural Key Format:
    Workbook: "Sales.xlsx"
    Worksheet: "Sales.xlsx::Sheet1"
    Region: "Sales.xlsx::Sheet1::C5:G50"

  Usage:
    var
      Meta: TXL7MetadataXML;
      RegionKey: string;
    begin
      Meta := TXL7MetadataXML.Create('MyProject.xl7meta.xml');
      try
        Meta.Load;

        // Add region using natural path components
        RegionKey := Meta.AddRegion('Sales.xlsx', 'Sheet1', 'A1:D10',
                                     'SalesData', True, 9, 4, 1.0);
        // RegionKey = "Sales.xlsx::Sheet1::A1:D10"

        // Use alias for user-friendly reference
        Meta.SetRegionAlias(RegionKey, 'Sales');

        Meta.Save;
      finally
        Meta.Free;
      end;
    end;
}

interface

uses
  {$IFDEF MSWINDOWS}
  Winapi.Windows,
  {$ENDIF}
  System.SysUtils, System.Classes, System.Types,
  OXmlPDOM, OXmlUtils,
  XL7.Core.Types,
  XL7.Core.RegionDetector;  // For TDetectedRegion

type
  TXL7MetadataXML = class
  private
    FDocument: TXMLDocument;
    FFilePath: string;
    FModified: Boolean;

    // Cached nodes for performance
    FProjectNode: PXMLNode;
    FMetadataNode: PXMLNode;
    FWorkbooksNode: PXMLNode;
    FJoinSuggestionsNode: PXMLNode;
    FSchemaChangesNode: PXMLNode;
    FQueryResultsNode: PXMLNode;

    procedure EnsureStructure;
    function GetOrCreateNode(const aParent: PXMLNode; const aName: string): PXMLNode;

    // Helper method (SetNodeText sets FModified flag, GetNodeText is unit-level)
    procedure SetNodeText(const aNode: PXMLNode; const aChildName, aText: string);
  public
    constructor Create(const aFilePath: string);
    destructor Destroy; override;

    // Natural key helpers
    class function BuildWorkbookKey(const aFileName: string): string;
    class function BuildWorksheetKey(const aWorkbookFileName, aWorksheetName: string): string;
    class function BuildRegionKey(const aWorkbookFileName, aWorksheetName, aAddress: string): string;
    class function ParseRegionKey(const aKey: string;
                                   out aWorkbookFileName, aWorksheetName, aAddress: string): Boolean;
    class function ParseWorksheetKey(const aKey: string;
                                      out aWorkbookFileName, aWorksheetName: string): Boolean;

    // Load/Save operations
    function Load: Boolean;
    procedure Save;
    procedure SaveAs(const aNewFilePath: string);

    // Create new project
    procedure CreateNew(const aProjectName, aAuthor: string; const aDescription: string = '');

    // Project metadata access
    function GetProjectName: string;
    procedure SetProjectName(const aName: string);
    function GetProjectAuthor: string;
    procedure SetProjectAuthor(const aAuthor: string);
    function GetProjectDescription: string;
    procedure SetProjectDescription(const aDescription: string);
    function GetProjectCreated: TDateTime;
    function GetProjectModified: TDateTime;
    procedure UpdateModifiedTime;

    // Workbook operations
    function AddWorkbook(const aFilePath, aFileName, aFileHash: string): string; // Returns natural key
    function FindWorkbookByFileName(const aFileName: string): PXMLNode;
    function FindWorkbookByPath(const aFilePath: string): PXMLNode;
    procedure UpdateWorkbookHash(const aWorkbookNode: PXMLNode; const aNewHash: string);
    procedure UpdateWorkbookPath(const aWorkbookNode: PXMLNode; const aNewPath: string);
    procedure UpdateWorkbookScanned(const aWorkbookNode: PXMLNode; const aScannedTime: TDateTime);
    procedure SetWorkbookAlias(const aWorkbookNode: PXMLNode; const aAlias: string);
    function GetAllWorkbooks: IXMLNodeList;
    procedure DeleteWorkbook(const aWorkbookNode: PXMLNode);

    // Worksheet operations
    function AddWorksheet(const aWorkbookFileName, aName: string; aSheetIndex: Integer): string; // Returns natural key
    function FindWorksheet(const aWorkbookFileName, aWorksheetName: string): PXMLNode;
    function FindWorksheetByKey(const aNaturalKey: string): PXMLNode;
    procedure SetWorksheetAlias(const aWorksheetNode: PXMLNode; const aAlias: string);
    procedure UpdateWorksheetName(const aWorksheetNode: PXMLNode; const aNewName: string);
    function GetWorksheets(const aWorkbookFileName: string): IXMLNodeList;
    procedure DeleteWorksheet(const aWorksheetNode: PXMLNode);

    // Region operations
    function AddRegion(const aWorkbookFileName, aWorksheetName, aAddress, aTitle: string;
                       aHasHeader: Boolean;
                       aRowCount, aColumnCount: Integer;
                       aDataDensity: Double;
                       const aNotes: string = ''): string; // Returns natural key
    function AddDetectedRegion(const aWorkbookFileName, aWorksheetName: string;
                               const aDetection: TDetectedRegion;
                               const aNotes: string = ''): PXMLNode;
    function FindRegion(const aWorkbookFileName, aWorksheetName, aAddress: string): PXMLNode; overload;
    function FindRegionByKey(const aNaturalKey: string): PXMLNode;
    function FindRegionByAlias(const aAlias: string): PXMLNode;
    procedure SetRegionAlias(const aRegionNode: PXMLNode; const aAlias: string); overload;
    procedure SetRegionAlias(const aNaturalKey, aAlias: string); overload;
    procedure SetRegionTableName(const aRegionNode: PXMLNode; const aTableName: string);
    procedure SetRegionNotes(const aRegionNode: PXMLNode; const aNotes: string);
    procedure SetRegionLastStructureChange(const aRegionNode: PXMLNode; const aDateTime: TDateTime);
    function GetRegionLastStructureChange(const aRegionNode: PXMLNode): TDateTime;
    function GetRegions(const aWorkbookFileName, aWorksheetName: string): IXMLNodeList;
    function GetAllRegions: IXMLNodeList;
    procedure DeleteRegion(const aRegionNode: PXMLNode);

    // Column operations
    function AddColumn(const aRegionNode: PXMLNode;
                       aIndex: Integer;
                       const aName, aDataType: string): PXMLNode;
    function GetColumns(const aRegionNode: PXMLNode): IXMLNodeList;
    procedure ClearColumns(const aRegionNode: PXMLNode);

    // Join suggestion operations
    function AddJoinSuggestion(const aLeftRegionKey, aRightRegionKey: string;
                               const aLeftColumn, aRightColumn: string;
                               aConfidence: Double;
                               const aSuggestionType, aReason: string;
                               aHeaderSimilarity: Double = 0.0;
                               aCategory: TSuggestionCategory = scJoin): PXMLNode;
    function AddCompoundJoinSuggestion(const aLeftRegionKey, aRightRegionKey: string;
                                       const aColumnPairs: TArray<TColumnPair>;
                                       aConfidence: Double;
                                       const aSuggestionType, aReason: string;
                                       aHeaderSimilarity: Double = 0.0;
                                       aCategory: TSuggestionCategory = scJoin): PXMLNode;
    procedure SetJoinSuggestionEnabled(const aSuggestionNode: PXMLNode; const aEnabled: Boolean);
    function GetAllJoinSuggestions: IXMLNodeList;
    function GetJoinSuggestionsForRegion(const aRegionKey: string): IXMLNodeList;
    procedure DeleteJoinSuggestion(const aSuggestionNode: PXMLNode);
    procedure ClearJoinSuggestions;
    procedure InvalidateJoinProposalsForRegion(const aRegionKey: string);

    // Schema change operations
    function AddSchemaChange(const aRegionKey, aChangeType, aDescription: string;
                            const aOldSchemaXML, aNewSchemaXML: string): PXMLNode;
    procedure AcknowledgeSchemaChange(const aChangeNode: PXMLNode);
    function GetUnacknowledgedChanges: IXMLNodeList;
    function GetAllSchemaChanges: IXMLNodeList;
    function GetSchemaChangesForRegion(const aRegionKey: string): IXMLNodeList;
    procedure DeleteSchemaChange(const aChangeNode: PXMLNode);

    // Query result operations
    function AddQueryResult(const aTableName, aDatabase: string;
                           const aLeftRegionKey, aRightRegionKey: string;
                           aRowCount: Int64;
                           aIsPermanent: Boolean): PXMLNode;
    function GetAllQueryResults: IXMLNodeList;
    procedure DeleteQueryResult(const aTableName: string);
    procedure ClearQueryResults;

    // Rename handling
    procedure HandleWorkbookRename(const aOldFileName, aNewFileName: string);
    procedure HandleWorksheetRename(const aWorkbookFileName, aOldWorksheetName, aNewWorksheetName: string);

    // Utility properties
    property FilePath: string read FFilePath;
    property Modified: Boolean read FModified;
    property Document: TXMLDocument read FDocument;

    // Helper: Get data folder path (project_folder/data/)
    function GetDataFolderPath: string;
    class function GetDataFolderPathFromFile(const aProjectFilePath: string): string;

    // Direct node access (for XPath queries)
    property ProjectNode: PXMLNode read FProjectNode;
    property WorkbooksNode: PXMLNode read FWorkbooksNode;
  end;

// Unit-level helper function for reading child element text (public for callers)
function GetNodeText(const aNode: PXMLNode; const aChildName: string): string;

// Get display name for a region using fallback hierarchy: alias → title → tablename
function GetRegionDisplayName(const aRegionNode: PXMLNode): string;

implementation

uses
  System.StrUtils,
  System.Generics.Collections;

const
  KEY_SEPARATOR = '::';

// Unit-level helper function for reading child element text
function GetNodeText(const aNode: PXMLNode; const aChildName: string): string;
begin
  var ChildNode: PXMLNode;
  if (aNode <> nil) and aNode.FindChild(aChildName, ChildNode) then
    Result := ChildNode.Text
  else
    Result := '';
end;

// Get display name for a region using fallback hierarchy: alias → title → tablename
function GetRegionDisplayName(const aRegionNode: PXMLNode): string;
begin
  // Try alias first
  Result := GetNodeText(aRegionNode, 'alias');

  // If no alias, try title
  if Result = '' then
    Result := GetNodeText(aRegionNode, 'title');

  // If no alias and no title, use tablename as fallback
  if Result = '' then
    Result := GetNodeText(aRegionNode, 'tablename');
end;

{ TXL7MetadataXML }

constructor TXL7MetadataXML.Create(const aFilePath: string);
begin
  inherited Create;
  FFilePath := aFilePath;
  FDocument := TXMLDocument.Create;

  // Configure writer settings for readable XML output
  FDocument.WriterSettings.IndentType := itIndent;
  FDocument.WriterSettings.LineBreak := lbCRLF;  // Windows line endings (CRLF)

  FModified := False;
end;

destructor TXL7MetadataXML.Destroy;
begin
  FDocument.Free;
  inherited;
end;

class function TXL7MetadataXML.BuildWorkbookKey(const aFileName: string): string;
begin
  Result := aFileName;
end;

class function TXL7MetadataXML.BuildWorksheetKey(const aWorkbookFileName, aWorksheetName: string): string;
begin
  Result := aWorkbookFileName + KEY_SEPARATOR + aWorksheetName;
end;

class function TXL7MetadataXML.BuildRegionKey(const aWorkbookFileName, aWorksheetName, aAddress: string): string;
begin
  Result := aWorkbookFileName + KEY_SEPARATOR + aWorksheetName + KEY_SEPARATOR + aAddress;
end;

class function TXL7MetadataXML.ParseRegionKey(const aKey: string;
                                               out aWorkbookFileName, aWorksheetName, aAddress: string): Boolean;
begin
  var Parts := aKey.Split([KEY_SEPARATOR]);
  Result := Length(Parts) = 3;
  if Result then
  begin
    aWorkbookFileName := Parts[0];
    aWorksheetName := Parts[1];
    aAddress := Parts[2];
  end;
end;

class function TXL7MetadataXML.ParseWorksheetKey(const aKey: string;
                                                  out aWorkbookFileName, aWorksheetName: string): Boolean;
begin
  var Parts := aKey.Split([KEY_SEPARATOR]);
  Result := Length(Parts) = 2;
  if Result then
  begin
    aWorkbookFileName := Parts[0];
    aWorksheetName := Parts[1];
  end;
end;

function TXL7MetadataXML.Load: Boolean;
begin
  Result := False;
  if not FileExists(FFilePath) then
    Exit;

  try
    FDocument.LoadFromFile(FFilePath);
    EnsureStructure;
    FModified := False;
    Result := True;
  except
    on E: Exception do
    begin
      raise Exception.CreateFmt('Failed to load metadata file: %s', [E.Message]);
    end;
  end;
end;

procedure TXL7MetadataXML.Save;
begin
  UpdateModifiedTime;
  try
    FDocument.SaveToFile(FFilePath);
    FModified := False;
  except
    on E: Exception do
    begin
      raise Exception.CreateFmt('Failed to save metadata file: %s', [E.Message]);
    end;
  end;
end;

procedure TXL7MetadataXML.SaveAs(const aNewFilePath: string);
begin
  FFilePath := aNewFilePath;
  Save;
end;

procedure TXL7MetadataXML.CreateNew(const aProjectName, aAuthor: string; const aDescription: string = '');
begin
  FDocument.Clear(True);

  // Create root element
  var RootNode := FDocument.CreateElement('xl7project');
  FDocument.DocumentElement := RootNode;
  RootNode.SetAttribute('version', '2.0');

  // Create project node with name attribute
  FProjectNode := RootNode.AddChild('project');
  FProjectNode.SetAttribute('name', aProjectName);

  // Create metadata section under project
  FMetadataNode := FProjectNode.AddChild('metadata');
  SetNodeText(FMetadataNode, 'author', aAuthor);
  SetNodeText(FMetadataNode, 'created', ISODateTimeToStr(Now));
  SetNodeText(FMetadataNode, 'modified', ISODateTimeToStr(Now));
  if aDescription <> '' then
    SetNodeText(FMetadataNode, 'description', aDescription);

  // Create workbooks section under project
  FWorkbooksNode := FProjectNode.AddChild('workbooks');

  // Create top-level sections (outside project)
  FJoinSuggestionsNode := RootNode.AddChild('joinsuggestions');
  FSchemaChangesNode := RootNode.AddChild('schemachanges');

  FModified := True;
end;

procedure TXL7MetadataXML.EnsureStructure;
begin
  var RootNode := FDocument.DocumentElement;
  if RootNode = nil then
    raise Exception.Create('Invalid XML structure: missing root element');

  // Get or create project node
  FProjectNode := GetOrCreateNode(RootNode, 'project');
  FMetadataNode := GetOrCreateNode(FProjectNode, 'metadata');
  FWorkbooksNode := GetOrCreateNode(FProjectNode, 'workbooks');

  // These remain at root level
  FJoinSuggestionsNode := GetOrCreateNode(RootNode, 'joinsuggestions');
  FSchemaChangesNode := GetOrCreateNode(RootNode, 'schemachanges');
  FQueryResultsNode := GetOrCreateNode(RootNode, 'queryresults');
end;

function TXL7MetadataXML.GetOrCreateNode(const aParent: PXMLNode; const aName: string): PXMLNode;
begin
  if not aParent.FindChild(aName, Result) then
    Result := aParent.AddChild(aName);
end;

procedure TXL7MetadataXML.SetNodeText(const aNode: PXMLNode; const aChildName, aText: string);
begin
  var ChildNode: PXMLNode;
  if aNode.FindChild(aChildName, ChildNode) then
    ChildNode.Text := aText
  else
  begin
    ChildNode := aNode.AddChild(aChildName);
    ChildNode.Text := aText;
  end;
  FModified := True;
end;

// Project metadata methods
function TXL7MetadataXML.GetProjectName: string;
begin
  Result := FProjectNode.GetAttribute('name');
end;

procedure TXL7MetadataXML.SetProjectName(const aName: string);
begin
  FProjectNode.SetAttribute('name', aName);
  FModified := True;
end;

function TXL7MetadataXML.GetProjectAuthor: string;
begin
  Result := GetNodeText(FMetadataNode, 'author');
end;

procedure TXL7MetadataXML.SetProjectAuthor(const aAuthor: string);
begin
  SetNodeText(FMetadataNode, 'author', aAuthor);
end;

function TXL7MetadataXML.GetProjectDescription: string;
begin
  Result := GetNodeText(FMetadataNode, 'description');
end;

procedure TXL7MetadataXML.SetProjectDescription(const aDescription: string);
begin
  SetNodeText(FMetadataNode, 'description', aDescription);
end;

function TXL7MetadataXML.GetProjectCreated: TDateTime;
begin
  Result := ISOStrToDateTimeDef(GetNodeText(FMetadataNode, 'created'), 0);
end;

function TXL7MetadataXML.GetProjectModified: TDateTime;
begin
  Result := ISOStrToDateTimeDef(GetNodeText(FMetadataNode, 'modified'), 0);
end;

procedure TXL7MetadataXML.UpdateModifiedTime;
begin
  SetNodeText(FMetadataNode, 'modified', ISODateTimeToStr(Now));
end;

// Workbook operations
function TXL7MetadataXML.AddWorkbook(const aFilePath, aFileName, aFileHash: string): string;
begin
  var WorkbookNode := FWorkbooksNode.AddChild('workbook');
  WorkbookNode.SetAttribute('path', aFilePath);
  WorkbookNode.SetAttribute('enabled', 'true');

  SetNodeText(WorkbookNode, 'filename', aFileName);
  SetNodeText(WorkbookNode, 'filehash', aFileHash);
  SetNodeText(WorkbookNode, 'lastscanned', ISODateTimeToStr(Now));
  SetNodeText(WorkbookNode, 'alias', ''); // Empty initially

  // Add empty worksheets collection
  WorkbookNode.AddChild('worksheets');

  FModified := True;

  // Return natural key (just the filename)
  Result := BuildWorkbookKey(aFileName);
end;

function TXL7MetadataXML.FindWorkbookByFileName(const aFileName: string): PXMLNode;
begin
  Result := nil;
  var ChildEnum: PXMLNode := nil;
  while FWorkbooksNode.GetNextChild(ChildEnum) do
  begin
    if SameText(GetNodeText(ChildEnum, 'filename'), aFileName) then
      Exit(ChildEnum);
  end;
end;

function TXL7MetadataXML.FindWorkbookByPath(const aFilePath: string): PXMLNode;
begin
  Result := nil;
  var ChildEnum: PXMLNode := nil;
  while FWorkbooksNode.GetNextChild(ChildEnum) do
  begin
    if SameText(ChildEnum.GetAttribute('path'), aFilePath) then
      Exit(ChildEnum);
  end;
end;

procedure TXL7MetadataXML.UpdateWorkbookHash(const aWorkbookNode: PXMLNode; const aNewHash: string);
begin
  SetNodeText(aWorkbookNode, 'filehash', aNewHash);
end;

procedure TXL7MetadataXML.UpdateWorkbookPath(const aWorkbookNode: PXMLNode; const aNewPath: string);
begin
  aWorkbookNode.SetAttribute('path', aNewPath);
  FModified := True;
end;

procedure TXL7MetadataXML.UpdateWorkbookScanned(const aWorkbookNode: PXMLNode; const aScannedTime: TDateTime);
begin
  SetNodeText(aWorkbookNode, 'lastscanned', ISODateTimeToStr(aScannedTime));
end;

procedure TXL7MetadataXML.SetWorkbookAlias(const aWorkbookNode: PXMLNode; const aAlias: string);
begin
  SetNodeText(aWorkbookNode, 'alias', aAlias);
end;

function TXL7MetadataXML.GetAllWorkbooks: IXMLNodeList;
begin
  Result := FWorkbooksNode.SelectNodes('workbook');
end;

procedure TXL7MetadataXML.DeleteWorkbook(const aWorkbookNode: PXMLNode);
begin
  FWorkbooksNode.DeleteChild(aWorkbookNode);
  FModified := True;
end;

// Worksheet operations
function TXL7MetadataXML.AddWorksheet(const aWorkbookFileName, aName: string; aSheetIndex: Integer): string;
begin
  var WorkbookNode := FindWorkbookByFileName(aWorkbookFileName);
  if WorkbookNode = nil then
    raise Exception.CreateFmt('Workbook not found: %s', [aWorkbookFileName]);

  var WorksheetsNode: PXMLNode;
  if not WorkbookNode.FindChild('worksheets', WorksheetsNode) then
    WorksheetsNode := WorkbookNode.AddChild('worksheets');

  var WorksheetNode := WorksheetsNode.AddChild('worksheet');
  WorksheetNode.SetAttribute('name', aName);
  WorksheetNode.SetAttribute('enabled', 'true');

  SetNodeText(WorksheetNode, 'sheetindex', IntToStr(aSheetIndex));
  SetNodeText(WorksheetNode, 'alias', ''); // Empty initially

  // Add empty regions collection
  WorksheetNode.AddChild('regions');

  FModified := True;

  // Return natural key
  Result := BuildWorksheetKey(aWorkbookFileName, aName);
end;

function TXL7MetadataXML.FindWorksheet(const aWorkbookFileName, aWorksheetName: string): PXMLNode;
begin
  Result := nil;
  var WorkbookNode := FindWorkbookByFileName(aWorkbookFileName);
  if WorkbookNode = nil then
    Exit;

  var WorksheetsNode: PXMLNode;
  if not WorkbookNode.FindChild('worksheets', WorksheetsNode) then
    Exit;

  var ChildEnum: PXMLNode := nil;
  while WorksheetsNode.GetNextChild(ChildEnum) do
  begin
    if SameText(ChildEnum.GetAttribute('name'), aWorksheetName) then
      Exit(ChildEnum);
  end;
end;

function TXL7MetadataXML.FindWorksheetByKey(const aNaturalKey: string): PXMLNode;
begin
  var WorkbookFileName, WorksheetName: string;
  if ParseWorksheetKey(aNaturalKey, WorkbookFileName, WorksheetName) then
    Result := FindWorksheet(WorkbookFileName, WorksheetName)
  else
    Result := nil;
end;

procedure TXL7MetadataXML.SetWorksheetAlias(const aWorksheetNode: PXMLNode; const aAlias: string);
begin
  SetNodeText(aWorksheetNode, 'alias', aAlias);
end;

procedure TXL7MetadataXML.UpdateWorksheetName(const aWorksheetNode: PXMLNode; const aNewName: string);
begin
  aWorksheetNode.SetAttribute('name', aNewName);
  FModified := True;
end;

function TXL7MetadataXML.GetWorksheets(const aWorkbookFileName: string): IXMLNodeList;
begin
  var WorkbookNode := FindWorkbookByFileName(aWorkbookFileName);
  if WorkbookNode <> nil then
    Result := WorkbookNode.SelectNodes('worksheets/worksheet')
  else
    Result := TXMLResNodeList.Create;
end;

procedure TXL7MetadataXML.DeleteWorksheet(const aWorksheetNode: PXMLNode);
begin
  aWorksheetNode.ParentNode.DeleteChild(aWorksheetNode);
  FModified := True;
end;

// Region operations
function TXL7MetadataXML.AddRegion(const aWorkbookFileName, aWorksheetName, aAddress, aTitle: string;
                                   aHasHeader: Boolean;
                                   aRowCount, aColumnCount: Integer;
                                   aDataDensity: Double;
                                   const aNotes: string = ''): string;
begin
  var WorksheetNode := FindWorksheet(aWorkbookFileName, aWorksheetName);
  if WorksheetNode = nil then
    raise Exception.CreateFmt('Worksheet not found: %s::%s', [aWorkbookFileName, aWorksheetName]);

  var RegionsNode: PXMLNode;
  if not WorksheetNode.FindChild('regions', RegionsNode) then
    RegionsNode := WorksheetNode.AddChild('regions');

  // Extract top-left cell from address
  var TopLeftCell := ExcelAddressToRect(aAddress).TopLeft.AsAddress;

  var RegionNode := RegionsNode.AddChild('region');
  RegionNode.SetAttribute('name', TopLeftCell);
  RegionNode.SetAttribute('enabled', 'true');

  // Store natural key
  Result := BuildRegionKey(aWorkbookFileName, aWorksheetName, TopLeftCell);
  SetNodeText(RegionNode, 'naturalkey', Result);

  SetNodeText(RegionNode, 'title', aTitle);
  SetNodeText(RegionNode, 'alias', '');

  // Use title if present, otherwise use WorksheetName!TopLeft pattern
  var DefaultTableName: string;
  if aTitle <> '' then
    DefaultTableName := aWorksheetName + '!' + aTitle
  else
    DefaultTableName := aWorksheetName + '!' + TopLeftCell;
  SetNodeText(RegionNode, 'tablename', DefaultTableName);

  SetNodeText(RegionNode, 'hasheader', ISOBoolToStr(aHasHeader));
  SetNodeText(RegionNode, 'rowcount', IntToStr(aRowCount));
  SetNodeText(RegionNode, 'columncount', IntToStr(aColumnCount));
  SetNodeText(RegionNode, 'datadensity', FormatFloat('0.00', aDataDensity));
  if aNotes <> '' then
    SetNodeText(RegionNode, 'notes', aNotes);

  // Add empty columns collection
  RegionNode.AddChild('columns');

  FModified := True;
end;

function TXL7MetadataXML.AddDetectedRegion(const aWorkbookFileName, aWorksheetName: string;
                                           const aDetection: TDetectedRegion;
                                           const aNotes: string = ''): PXMLNode;
begin
  var TopLeftCell := aDetection.Range.TopLeft.AsAddress;

  var WorksheetNode := FindWorksheet(aWorkbookFileName, aWorksheetName);
  if WorksheetNode = nil then
    raise Exception.CreateFmt('Worksheet not found: %s::%s', [aWorkbookFileName, aWorksheetName]);

  var RegionsNode: PXMLNode;
  if not WorksheetNode.FindChild('regions', RegionsNode) then
    RegionsNode := WorksheetNode.AddChild('regions');

  var RegionNode := RegionsNode.AddChild('region');
  RegionNode.SetAttribute('name', TopLeftCell);
  RegionNode.SetAttribute('enabled', 'true');

  // Store natural key
  SetNodeText(RegionNode, 'naturalkey', BuildRegionKey(aWorkbookFileName, aWorksheetName, TopLeftCell));

  SetNodeText(RegionNode, 'title', aDetection.Title);
  SetNodeText(RegionNode, 'alias', '');

  // Use detected title if present, otherwise use WorksheetName!TopLeft pattern
  var DefaultTableName: string;
  if aDetection.Title <> '' then
    DefaultTableName := aWorksheetName + '!' + aDetection.Title
  else
    DefaultTableName := aWorksheetName + '!' + TopLeftCell;
  SetNodeText(RegionNode, 'tablename', DefaultTableName);

  SetNodeText(RegionNode, 'hasheader', ISOBoolToStr(aDetection.HasHeader));
  SetNodeText(RegionNode, 'rowcount', IntToStr(aDetection.RowCount));
  SetNodeText(RegionNode, 'columncount', IntToStr(aDetection.ColumnCount));
  SetNodeText(RegionNode, 'datadensity', FormatFloat('0.00', aDetection.DataDensity));
  if aNotes <> '' then
    SetNodeText(RegionNode, 'notes', aNotes);

  // Add empty columns collection
  RegionNode.AddChild('columns');

  FModified := True;
  Result := RegionNode;
end;

function TXL7MetadataXML.FindRegion(const aWorkbookFileName, aWorksheetName, aAddress: string): PXMLNode;
begin
  Result := FindRegionByKey(BuildRegionKey(aWorkbookFileName, aWorksheetName, aAddress));
end;

function TXL7MetadataXML.FindRegionByKey(const aNaturalKey: string): PXMLNode;
begin
  Result := nil;
  for var Reg in GetAllRegions do
  begin
    if SameText(GetNodeText(Reg, 'naturalkey'), aNaturalKey) then
      Exit(Reg);
  end;
end;

function TXL7MetadataXML.FindRegionByAlias(const aAlias: string): PXMLNode;
begin
  Result := nil;
  if aAlias = '' then
    Exit;

  for var Reg in GetAllRegions do
  begin
    if SameText(GetNodeText(Reg, 'alias'), aAlias) then
      Exit(Reg);
  end;
end;

procedure TXL7MetadataXML.SetRegionAlias(const aRegionNode: PXMLNode; const aAlias: string);
begin
  SetNodeText(aRegionNode, 'alias', aAlias);
end;

procedure TXL7MetadataXML.SetRegionAlias(const aNaturalKey, aAlias: string);
begin
  var RegionNode := FindRegionByKey(aNaturalKey);
  if RegionNode <> nil then
    SetRegionAlias(RegionNode, aAlias);
end;

procedure TXL7MetadataXML.SetRegionTableName(const aRegionNode: PXMLNode; const aTableName: string);
begin
  SetNodeText(aRegionNode, 'tablename', aTableName);
end;

procedure TXL7MetadataXML.SetRegionNotes(const aRegionNode: PXMLNode; const aNotes: string);
begin
  SetNodeText(aRegionNode, 'notes', aNotes);
end;

procedure TXL7MetadataXML.SetRegionLastStructureChange(const aRegionNode: PXMLNode; const aDateTime: TDateTime);
begin
  SetNodeText(aRegionNode, 'laststructurechange', ISODateTimeToStr(aDateTime));
  FModified := True;
end;

function TXL7MetadataXML.GetRegionLastStructureChange(const aRegionNode: PXMLNode): TDateTime;
begin
  Result := ISOStrToDateTimeDef(GetNodeText(aRegionNode, 'laststructurechange'), 0);
end;

function TXL7MetadataXML.GetRegions(const aWorkbookFileName, aWorksheetName: string): IXMLNodeList;
begin
  var WorksheetNode := FindWorksheet(aWorkbookFileName, aWorksheetName);
  if WorksheetNode <> nil then
    Result := WorksheetNode.SelectNodes('regions/region')
  else
    Result := TXMLResNodeList.Create;
end;

function TXL7MetadataXML.GetAllRegions: IXMLNodeList;
begin
  Result := FWorkbooksNode.SelectNodes('workbook/worksheets/worksheet/regions/region');
end;

procedure TXL7MetadataXML.DeleteRegion(const aRegionNode: PXMLNode);
begin
  aRegionNode.ParentNode.DeleteChild(aRegionNode);
  FModified := True;
end;

// Column operations
function TXL7MetadataXML.AddColumn(const aRegionNode: PXMLNode;
                                   aIndex: Integer;
                                   const aName, aDataType: string): PXMLNode;
begin
  var ColumnsNode: PXMLNode;
  if not aRegionNode.FindChild('columns', ColumnsNode) then
    ColumnsNode := aRegionNode.AddChild('columns');

  var ColumnNode := ColumnsNode.AddChild('column');
  ColumnNode.SetAttribute('index', IntToStr(aIndex));

  SetNodeText(ColumnNode, 'name', aName);
  SetNodeText(ColumnNode, 'datatype', aDataType);

  FModified := True;
  Result := ColumnNode;
end;

function TXL7MetadataXML.GetColumns(const aRegionNode: PXMLNode): IXMLNodeList;
begin
  if aRegionNode <> nil then
    Result := aRegionNode.SelectNodes('columns/column')
  else
    Result := TXMLResNodeList.Create;
end;

procedure TXL7MetadataXML.ClearColumns(const aRegionNode: PXMLNode);
begin
  var ColumnsNode: PXMLNode;
  if (aRegionNode <> nil) and aRegionNode.FindChild('columns', ColumnsNode) then
  begin
    ColumnsNode.DeleteChildren(True);
    FModified := True;
  end;
end;

// Join suggestion operations
function TXL7MetadataXML.AddJoinSuggestion(const aLeftRegionKey, aRightRegionKey: string;
                                           const aLeftColumn, aRightColumn: string;
                                           aConfidence: Double;
                                           const aSuggestionType, aReason: string;
                                           aHeaderSimilarity: Double = 0.0;
                                           aCategory: TSuggestionCategory = scJoin): PXMLNode;
begin
  var SuggNode := FJoinSuggestionsNode.AddChild('suggestion');
  SuggNode.SetAttribute('enabled', 'true');
  SuggNode.SetAttribute('category', SuggestionCategoryToString(aCategory));

  SetNodeText(SuggNode, 'leftregion', aLeftRegionKey);
  SetNodeText(SuggNode, 'rightregion', aRightRegionKey);

  // Store aliases for display purposes (prefer alias > title > tablename)
  var LeftRegionNode := FindRegionByKey(aLeftRegionKey);
  var RightRegionNode := FindRegionByKey(aRightRegionKey);

  SetNodeText(SuggNode, 'leftregionalias', GetRegionDisplayName(LeftRegionNode));
  SetNodeText(SuggNode, 'rightregionalias', GetRegionDisplayName(RightRegionNode));

  SetNodeText(SuggNode, 'leftcolumn', aLeftColumn);
  SetNodeText(SuggNode, 'rightcolumn', aRightColumn);
  SetNodeText(SuggNode, 'confidence', FormatFloat('0.00', aConfidence));
  SetNodeText(SuggNode, 'suggestiontype', aSuggestionType);
  SetNodeText(SuggNode, 'category', SuggestionCategoryToString(aCategory));
  SetNodeText(SuggNode, 'reason', aReason);
  SetNodeText(SuggNode, 'analyzed', ISODateTimeToStr(Now));

  if aHeaderSimilarity > 0.0 then
    SetNodeText(SuggNode, 'headersimilarity', FormatFloat('0.00', aHeaderSimilarity));

  FModified := True;
  Result := SuggNode;
end;

function TXL7MetadataXML.AddCompoundJoinSuggestion(
  const aLeftRegionKey, aRightRegionKey: string;
  const aColumnPairs: TArray<TColumnPair>;
  aConfidence: Double;
  const aSuggestionType, aReason: string;
  aHeaderSimilarity: Double = 0.0;
  aCategory: TSuggestionCategory = scJoin): PXMLNode;
var
  I: Integer;
  Pair: TColumnPair;
  PairsNode, PairNode: PXMLNode;
begin
  var SuggNode := FJoinSuggestionsNode.AddChild('suggestion');
  SuggNode.SetAttribute('enabled', 'true');
  SuggNode.SetAttribute('type', 'compound');
  SuggNode.SetAttribute('category', SuggestionCategoryToString(aCategory));

  SetNodeText(SuggNode, 'leftregion', aLeftRegionKey);
  SetNodeText(SuggNode, 'rightregion', aRightRegionKey);

  // Store aliases for display purposes
  var LeftRegionNode := FindRegionByKey(aLeftRegionKey);
  var RightRegionNode := FindRegionByKey(aRightRegionKey);

  SetNodeText(SuggNode, 'leftregionalias', GetRegionDisplayName(LeftRegionNode));
  SetNodeText(SuggNode, 'rightregionalias', GetRegionDisplayName(RightRegionNode));

  // Store column pairs with individual confidence scores
  PairsNode := SuggNode.AddChild('columnpairs');
  for I := 0 to Length(aColumnPairs) - 1 do
  begin
    Pair := aColumnPairs[I];
    PairNode := PairsNode.AddChild('pair');
    SetNodeText(PairNode, 'leftcolumn', Pair.LeftColumnName);
    SetNodeText(PairNode, 'rightcolumn', Pair.RightColumnName);
    SetNodeText(PairNode, 'confidence', FormatFloat('0.00', Pair.Confidence));  // Per-pair confidence

    // Convert match type to string
    case Pair.MatchType of
      mtExactName: SetNodeText(PairNode, 'matchtype', 'ExactName');
      mtFuzzyName: SetNodeText(PairNode, 'matchtype', 'FuzzyName');
      mtDataPattern: SetNodeText(PairNode, 'matchtype', 'DataPattern');
    end;
  end;

  SetNodeText(SuggNode, 'confidence', FormatFloat('0.00', aConfidence));
  SetNodeText(SuggNode, 'suggestiontype', aSuggestionType);
  SetNodeText(SuggNode, 'category', SuggestionCategoryToString(aCategory));
  SetNodeText(SuggNode, 'reason', aReason);
  SetNodeText(SuggNode, 'analyzed', ISODateTimeToStr(Now));

  if aHeaderSimilarity > 0.0 then
    SetNodeText(SuggNode, 'headersimilarity', FormatFloat('0.00', aHeaderSimilarity));

  FModified := True;
  Result := SuggNode;
end;

procedure TXL7MetadataXML.SetJoinSuggestionEnabled(const aSuggestionNode: PXMLNode; const aEnabled: Boolean);
begin
  aSuggestionNode.SetAttribute('enabled', ISOBoolToStr(aEnabled));
  FModified := True;
end;

function TXL7MetadataXML.GetAllJoinSuggestions: IXMLNodeList;
begin
  Result := FJoinSuggestionsNode.SelectNodes('suggestion');
end;

function TXL7MetadataXML.GetJoinSuggestionsForRegion(const aRegionKey: string): IXMLNodeList;
begin
  // Cannot use XPath here - need to filter by child element content
  var List := TList<PXMLNode>.Create;
  try
    for var Sugg in GetAllJoinSuggestions do
    begin
      var LeftKey := GetNodeText(Sugg, 'leftregion');
      var RightKey := GetNodeText(Sugg, 'rightregion');
      if SameText(LeftKey, aRegionKey) or SameText(RightKey, aRegionKey) then
        List.Add(Sugg);
    end;
    Result := TXMLResNodeList.Create;
    for var Sugg2 in List do
      Result.Add(Sugg2);
  finally
    List.Free;
  end;
end;

procedure TXL7MetadataXML.DeleteJoinSuggestion(const aSuggestionNode: PXMLNode);
begin
  FJoinSuggestionsNode.DeleteChild(aSuggestionNode);
  FModified := True;
end;

procedure TXL7MetadataXML.ClearJoinSuggestions;
begin
  FJoinSuggestionsNode.DeleteChildren(True);
  FModified := True;
end;

procedure TXL7MetadataXML.InvalidateJoinProposalsForRegion(const aRegionKey: string);
var
  Suggestions: IXMLNodeList;
  I: Integer;
  SuggNode: PXMLNode;
  LeftRegion, RightRegion: string;
begin
  Suggestions := GetAllJoinSuggestions;
  if Suggestions = nil then
    Exit;

  // Iterate backwards to safely delete while iterating
  for I := Suggestions.Count - 1 downto 0 do
  begin
    SuggNode := Suggestions.Get(I);
    LeftRegion := GetNodeText(SuggNode, 'leftregion');
    RightRegion := GetNodeText(SuggNode, 'rightregion');

    // Delete if this suggestion involves the specified region
    if (LeftRegion = aRegionKey) or (RightRegion = aRegionKey) then
    begin
      DeleteJoinSuggestion(SuggNode);
    end;
  end;
end;

// Schema change operations
function TXL7MetadataXML.AddSchemaChange(const aRegionKey, aChangeType, aDescription: string;
                                         const aOldSchemaXML, aNewSchemaXML: string): PXMLNode;
begin
  Result := FSchemaChangesNode.AddChild('change');
  Result.SetAttribute('acknowledged', 'false');

  SetNodeText(Result, 'region', aRegionKey);
  SetNodeText(Result, 'detected', ISODateTimeToStr(Now));
  SetNodeText(Result, 'changetype', aChangeType);
  SetNodeText(Result, 'description', aDescription);

  // Add schema nodes if provided
  if aOldSchemaXML <> '' then
  begin
    var OldSchemaNode := Result.AddChild('oldschema');
    OldSchemaNode.Text := aOldSchemaXML;
  end;

  if aNewSchemaXML <> '' then
  begin
    var NewSchemaNode := Result.AddChild('newschema');
    NewSchemaNode.Text := aNewSchemaXML;
  end;

  FModified := True;
end;

procedure TXL7MetadataXML.AcknowledgeSchemaChange(const aChangeNode: PXMLNode);
begin
  aChangeNode.SetAttribute('acknowledged', 'true');
  FModified := True;
end;

function TXL7MetadataXML.GetUnacknowledgedChanges: IXMLNodeList;
begin
  Result := FSchemaChangesNode.SelectNodes('change[@acknowledged="false"]');
end;

function TXL7MetadataXML.GetAllSchemaChanges: IXMLNodeList;
begin
  Result := FSchemaChangesNode.SelectNodes('change');
end;

function TXL7MetadataXML.GetSchemaChangesForRegion(const aRegionKey: string): IXMLNodeList;
begin
  // Cannot use XPath here - need to filter by child element content
  var List := TList<PXMLNode>.Create;
  try
    for var Change in GetAllSchemaChanges do
    begin
      var RegKey := GetNodeText(Change, 'region');
      if SameText(RegKey, aRegionKey) then
        List.Add(Change);
    end;
    Result := TXMLResNodeList.Create;
    for var Change2 in List do
      Result.Add(Change2);
  finally
    List.Free;
  end;
end;

procedure TXL7MetadataXML.DeleteSchemaChange(const aChangeNode: PXMLNode);
begin
  FSchemaChangesNode.DeleteChild(aChangeNode);
  FModified := True;
end;

// Query result operations
function TXL7MetadataXML.AddQueryResult(const aTableName, aDatabase: string;
                                        const aLeftRegionKey, aRightRegionKey: string;
                                        aRowCount: Int64;
                                        aIsPermanent: Boolean): PXMLNode;
begin
  var ResultNode := FQueryResultsNode.AddChild('result');
  ResultNode.SetAttribute('name', aTableName);
  ResultNode.SetAttribute('permanent', BoolToStr(aIsPermanent, True));

  SetNodeText(ResultNode, 'database', aDatabase);
  SetNodeText(ResultNode, 'created', ISODateTimeToStr(Now));
  SetNodeText(ResultNode, 'rowcount', IntToStr(aRowCount));

  // Store source regions
  var SourceNode := ResultNode.AddChild('sourceproposal');
  SetNodeText(SourceNode, 'leftregion', aLeftRegionKey);
  SetNodeText(SourceNode, 'rightregion', aRightRegionKey);

  Result := ResultNode;
  FModified := True;
end;

function TXL7MetadataXML.GetAllQueryResults: IXMLNodeList;
begin
  Result := FQueryResultsNode.SelectNodes('result');
end;

procedure TXL7MetadataXML.DeleteQueryResult(const aTableName: string);
begin
  var XPath := Format('result[@name=''%s'']', [aTableName]);
  var Nodes := FQueryResultsNode.SelectNodes(XPath);

  if (Nodes <> nil) and (Nodes.Count > 0) then
  begin
    for var I := 0 to Nodes.Count - 1 do
      FQueryResultsNode.DeleteChild(Nodes.Get(I));

    FModified := True;
  end;
end;

procedure TXL7MetadataXML.ClearQueryResults;
begin
  FQueryResultsNode.DeleteChildren(True);
  FModified := True;
end;

// Rename handling
procedure TXL7MetadataXML.HandleWorkbookRename(const aOldFileName, aNewFileName: string);
begin
  // Update all region natural keys
  for var Node in GetAllRegions do
  begin
    var OldKey := GetNodeText(Node, 'naturalkey');
    if OldKey.StartsWith(aOldFileName + KEY_SEPARATOR) then
    begin
      var NewKey := OldKey.Replace(aOldFileName + KEY_SEPARATOR,
                                   aNewFileName + KEY_SEPARATOR);
      SetNodeText(Node, 'naturalkey', NewKey);
    end;
  end;

  // Update join suggestions
  for var Node in GetAllJoinSuggestions do
  begin
    // Update left region key
    var Key := GetNodeText(Node, 'leftregion');
    if Key.StartsWith(aOldFileName + KEY_SEPARATOR) then
    begin
      var NewKey := Key.Replace(aOldFileName + KEY_SEPARATOR,
                                aNewFileName + KEY_SEPARATOR);
      SetNodeText(Node, 'leftregion', NewKey);
    end;

    // Update right region key
    Key := GetNodeText(Node, 'rightregion');
    if Key.StartsWith(aOldFileName + KEY_SEPARATOR) then
    begin
      var NewKey := Key.Replace(aOldFileName + KEY_SEPARATOR,
                                aNewFileName + KEY_SEPARATOR);
      SetNodeText(Node, 'rightregion', NewKey);
    end;
  end;

  // Update schema changes (both acknowledged and unacknowledged)
  for var Node in GetAllSchemaChanges do
  begin
    var Key := GetNodeText(Node, 'region');
    if Key.StartsWith(aOldFileName + KEY_SEPARATOR) then
    begin
      var NewKey := Key.Replace(aOldFileName + KEY_SEPARATOR,
                                aNewFileName + KEY_SEPARATOR);
      SetNodeText(Node, 'region', NewKey);
    end;
  end;

  FModified := True;
end;

procedure TXL7MetadataXML.HandleWorksheetRename(const aWorkbookFileName, aOldWorksheetName, aNewWorksheetName: string);
begin
  var OldPrefix := aWorkbookFileName + KEY_SEPARATOR + aOldWorksheetName + KEY_SEPARATOR;
  var NewPrefix := aWorkbookFileName + KEY_SEPARATOR + aNewWorksheetName + KEY_SEPARATOR;

  // Update all region natural keys
  for var Node in GetAllRegions do
  begin
    var OldKey := GetNodeText(Node, 'naturalkey');
    if OldKey.StartsWith(OldPrefix) then
    begin
      var NewKey := OldKey.Replace(OldPrefix, NewPrefix);
      SetNodeText(Node, 'naturalkey', NewKey);
    end;
  end;

  // Update join suggestions
  for var Node in GetAllJoinSuggestions do
  begin
    // Update left region key
    var Key := GetNodeText(Node, 'leftregion');
    if Key.StartsWith(OldPrefix) then
    begin
      var NewKey := Key.Replace(OldPrefix, NewPrefix);
      SetNodeText(Node, 'leftregion', NewKey);
    end;

    // Update right region key
    Key := GetNodeText(Node, 'rightregion');
    if Key.StartsWith(OldPrefix) then
    begin
      var NewKey := Key.Replace(OldPrefix, NewPrefix);
      SetNodeText(Node, 'rightregion', NewKey);
    end;
  end;

  // Update schema changes (both acknowledged and unacknowledged)
  for var Node in GetAllSchemaChanges do
  begin
    var Key := GetNodeText(Node, 'region');
    if Key.StartsWith(OldPrefix) then
    begin
      var NewKey := Key.Replace(OldPrefix, NewPrefix);
      SetNodeText(Node, 'region', NewKey);
    end;
  end;

  FModified := True;
end;

function TXL7MetadataXML.GetDataFolderPath: string;
begin
  Result := GetDataFolderPathFromFile(FFilePath);
end;

class function TXL7MetadataXML.GetDataFolderPathFromFile(const aProjectFilePath: string): string;
begin
  Result := IncludeTrailingPathDelimiter(
    ExtractFilePath(aProjectFilePath)) + 'data';
end;

end.
