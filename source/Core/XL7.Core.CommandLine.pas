unit XL7.Core.CommandLine;

interface

uses
  System.SysUtils,
  System.IOUtils;

type
  TCommandLineArgs = record
    FilePath: string;
    ProjectName: string;
    HasArguments: Boolean;
    IsValid: Boolean;
    ErrorMessage: string;
  end;

  TCommandLineParser = class
  public
    class function Parse: TCommandLineArgs; static;
    class function ValidateFilePath(const APath: string): Boolean; static;
    class function DeriveProjectName(const AFilePath: string): string; static;
  end;

implementation

uses
  XL7.Utils.FileOperations;

{ TCommandLineParser }

class function TCommandLineParser.Parse: TCommandLineArgs;
begin
  Result := Default(TCommandLineArgs);
  Result.HasArguments := ParamCount > 0;

  if not Result.HasArguments then
    Exit;

  // First parameter is always file path
  Result.FilePath := ParamStr(1);

  // Expand relative path to absolute path
  Result.FilePath := ExpandFileName(Result.FilePath);

  // Validate file path
  if not ValidateFilePath(Result.FilePath) then
  begin
    Result.ErrorMessage := 'Invalid file path: ' + Result.FilePath;
    Exit;
  end;

  // Parse optional -p parameter
  var NextIsProjectName := False;
  for var I := 2 to ParamCount do
  begin
    if NextIsProjectName then
    begin
      Result.ProjectName := ParamStr(I);
      NextIsProjectName := False;
    end
    else if SameText(ParamStr(I), '-p') then
    begin
      NextIsProjectName := True;
    end;
  end;

  // If -p flag found but no name provided
  if NextIsProjectName then
  begin
    Result.ErrorMessage := '-p flag requires project name';
    Exit;
  end;

  // Derive project name from file if not provided
  if Result.ProjectName = '' then
    Result.ProjectName := DeriveProjectName(Result.FilePath);

  // Validate project name (check invalid characters)
  if not IsValidFileName(Result.ProjectName) then
  begin
    Result.ErrorMessage := 'Invalid project name: ' + Result.ProjectName;
    Exit;
  end;

  Result.IsValid := True;
end;

class function TCommandLineParser.ValidateFilePath(const APath: string): Boolean;
begin
  // Check if file or directory exists
  Result := TFile.Exists(APath) or TDirectory.Exists(APath);

  // If file, check if it's a supported format
  if Result and TFile.Exists(APath) then
    Result := IsExcelFile(APath);  // From XL7.Utils.FileOperations
end;

class function TCommandLineParser.DeriveProjectName(const AFilePath: string): string;
begin
  // If directory, use directory name
  if TDirectory.Exists(AFilePath) then
    Result := ExtractFileName(ExcludeTrailingPathDelimiter(AFilePath))
  else
  begin
    // If file, use file name without extension
    var FileName := ExtractFileName(AFilePath);
    Result := ChangeFileExt(FileName, '');
  end;

  // Remove any invalid characters
  Result := SanitizeFileName(Result);
end;

end.
