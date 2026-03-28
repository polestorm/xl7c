unit XL7.Excel.DataParser;

/// <summary>
/// Parses tab-delimited clipboard data from Excel into TExcelUsedRange
/// </summary>

interface

uses
  System.SysUtils, XL7.Core.Types;

type
  TDataParser = class
  public
    /// <summary>
    /// Parses Excel clipboard text (tab-delimited, CRLF line endings)
    /// into TExcelUsedRange data structure.
    /// </summary>
    /// <param name="Text">Tab-delimited text from clipboard</param>
    /// <returns>Parsed data as TExcelUsedRange (FirstRow/FirstCol not set)</returns>
    class function ParseTabDelimitedText(const Text: string): TExcelUsedRange; static;
  end;

implementation

uses
  XL7.Utils.Logger;

{ TDataParser }

class function TDataParser.ParseTabDelimitedText(const Text: string): TExcelUsedRange;
begin
  LogBegin('Splitting TSV to Lines');

  var Lines := Text.Split([#13#10]);

  // Remove trailing empty line if present
  if (Length(Lines) > 0) and (Lines[High(Lines)] = '') then
    SetLength(Lines, Length(Lines) - 1);

  LogEnd;

  LogBegin('Splitting Lines to Cells in a loop');
  SetLength(Result.Data, Length(Lines));

  for var i := 0 to High(Lines) do
  begin
    if Lines[i] <> '' then
    begin
      Result.Data[i] := Lines[i].Split([#9]);  // Tab character

      // Normalize each cell value (handle Excel quote escaping)
      for var j := 0 to High(Result.Data[i]) do
        Result.Data[i][j] := AnsiDequotedStr(Result.Data[i][j], '"');
    end
    else
      Result.Data[i] := [];
  end;

  LogEnd;

  // FirstRow and FirstCol must be set by caller from Excel UsedRange info
  Result.FirstRow := 0;
  Result.FirstCol := 0;
end;

end.
