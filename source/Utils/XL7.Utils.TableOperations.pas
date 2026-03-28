unit XL7.Utils.TableOperations;

interface

uses
  System.SysUtils, XL7.Core.Types;

/// Simplified copy for a rectangular, fully-populated jagged array (no nil rows, all rows same length).
/// - Src must be non-empty and each row must have the same number of columns.
/// - Indices are zero-based.
/// - If RowCount or ColCount <= 0 the function returns nil.
/// - Raises ERangeError if the requested rectangle is out of the source bounds.

function CopyRect(const Src: TTableValues;
  StartCol, StartRow, ColCount, RowCount: Integer): TTableValues;

/// Helper with inclusive end coordinates (zero-based).
function CopyRectRange(const Src: TTableValues;
  ColFrom, RowFrom, ColTo, RowTo: Integer): TTableValues;

implementation

function CopyRect(const Src: TTableValues;
  StartCol, StartRow, ColCount, RowCount: Integer): TTableValues;
var
  r, c: Integer;
  srcCols: Integer;
begin
  if (RowCount <= 0) or (ColCount <= 0) then
  begin
    Result := nil;
    Exit;
  end;

  if Length(Src) = 0 then
    raise ERangeError.Create('Source array is empty');

  srcCols := Length(Src[0]);
  if (StartRow < 0) or (StartCol < 0) or
     (StartRow + RowCount > Length(Src)) or
     (StartCol + ColCount > srcCols) then
    raise ERangeError.CreateFmt('Requested rectangle is out of source bounds: ' +
                                '%d + %d > %d, %d + %d > %d',
      [StartRow, RowCount, Length(src),
       StartCol, ColCount, srcCols]);

  SetLength(Result, RowCount);
  for r := 0 to RowCount - 1 do
  begin
    SetLength(Result[r], ColCount);
    for c := 0 to ColCount - 1 do
      Result[r][c] := Src[StartRow + r][StartCol + c];
  end;
end;

function CopyRectRange(const Src: TTableValues;
  ColFrom, RowFrom, ColTo, RowTo: Integer): TTableValues;
begin
  if (RowTo < RowFrom) or (ColTo < ColFrom) then
  begin
    Result := nil;
    Exit;
  end;

  var rowCount := RowTo - RowFrom + 1;
  var colCount := ColTo - ColFrom + 1;

  Result := CopyRect(Src, ColFrom, RowFrom, colCount, rowCount);
end;

end.
