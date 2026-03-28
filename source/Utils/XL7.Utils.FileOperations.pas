unit XL7.Utils.FileOperations;

interface

uses
  System.SysUtils, System.Classes, System.IOUtils, System.Hash;

// File operations
function ComputeFileHash(const AFilePath: string): string;
function CollectExcelFiles(const APath: string): TArray<string>;
function IsExcelFile(const AFilePath: string): Boolean;
function IsValidFileName(const AName: string): Boolean;
function SanitizeFileName(const AName: string): string;

// SQL helpers
function QuoteSqlId(const AName: string): string;

implementation

function ComputeFileHash(const AFilePath: string): string;
var
  BytesRead: Integer;  // Must be var block: used in repeat-until loop
begin
  try
    var Stream := TFileStream.Create(AFilePath, fmOpenRead or fmShareDenyNone);
    try
      var Hash := THashMD5.Create;
      var Buffer: TBytes;
      SetLength(Buffer, 65536);
      repeat
        BytesRead := Stream.Read(Buffer[0], Length(Buffer));
        if BytesRead > 0 then
          Hash.Update(Buffer, BytesRead);
      until BytesRead = 0;
      Result := Hash.HashAsString;
    finally
      Stream.Free;
    end;
  except
    Result := '';  // Return empty string on error
  end;
end;

function IsExcelFile(const AFilePath: string): Boolean;
begin
  var Ext := ExtractFileExt(AFilePath);
  Result := SameText(Ext, '.xlsx') or SameText(Ext, '.xls') or SameText(Ext, '.csv');
end;

function CollectExcelFiles(const APath: string): TArray<string>;
begin
  Result := nil;

  if TDirectory.Exists(APath) then
  begin
    Result := Result + TDirectory.GetFiles(APath, '*.xlsx', TSearchOption.soAllDirectories);
    Result := Result + TDirectory.GetFiles(APath, '*.xls', TSearchOption.soAllDirectories);
    Result := Result + TDirectory.GetFiles(APath, '*.csv', TSearchOption.soAllDirectories);
  end
  else if TFile.Exists(APath) then
  begin
    if IsExcelFile(APath) then
      Result := [APath];
  end;
end;

function IsValidFileName(const AName: string): Boolean;
begin
  // TPath.HasValidFileNameChars checks for control chars and < > : " * \ | ?
  // We also forbid '/' since project names become folder names
  Result := (AName.Trim <> '') and
            TPath.HasValidFileNameChars(AName, False) and
            (Pos('/', AName) = 0);
end;

function SanitizeFileName(const AName: string): string;
begin
  Result := AName;
  for var C in TPath.GetInvalidFileNameChars do
    Result := Result.Replace(C, '_');
  Result := Result.Replace('/', '_');
  Result := Result.Trim;
end;

function QuoteSqlId(const AName: string): string;
begin
  // SQL standard: quote identifier with double quotes, escape internal quotes by doubling
  Result := AName.QuotedString('"');
end;

end.
