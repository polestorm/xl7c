unit XL7.Core.ComparisonResult;

/// <summary>
/// Unified comparison result type for table/region comparison operations
/// Supports both low-level comparison (Utils layer) and high-level workflow (UI layer)
/// </summary>

interface

uses
  System.Types, System.SysUtils;

type
  /// <summary>
  /// Unified comparison result for table/region comparison operations
  /// Table1 = current database/target, Table2 = Excel source/reference
  /// </summary>
  TComparisonResult = record
    // Core comparison data (populated by TTableComparer.Compare)
    StructureDiffers: Boolean;
    DataDiffers: Boolean;
    FieldCountDiffers: Boolean;
    RecordCountDiffers: Boolean;
    Table1FieldCount: Integer;
    Table2FieldCount: Integer;
    Table1RecordCount: Integer;
    Table2RecordCount: Integer;
    FirstDifferences: TArray<TPoint>;  // (ColIndex, RowIndex) - limited to first 10

    // Context data (populated by UI layer workflows)
    Success: Boolean;           // Workflow success flag
    ErrorMessage: string;       // Error description (if Success=False)
    RegionTitle: string;        // Region context for logging/display

    // Helper methods
    function IsSuccessful: Boolean;
    function DifferenceCount: Integer;
    function GetFormattedMessage: string;
  end;

implementation

function TComparisonResult.IsSuccessful: Boolean;
begin
  Result := Success;
end;

function TComparisonResult.DifferenceCount: Integer;
begin
  Result := Length(FirstDifferences);
end;

function TComparisonResult.GetFormattedMessage: string;
begin
  Result := Format('Comparison Results for "%s"'#13#10#13#10, [RegionTitle]);

  if StructureDiffers then
  begin
    Result := Result + '! STRUCTURE DIFFERS:'#13#10;
    if Table1FieldCount <> Table2FieldCount then
      Result := Result + Format('  - Field count: %d -> %d'#13#10, [Table1FieldCount, Table2FieldCount]);
    if Table1RecordCount <> Table2RecordCount then
      Result := Result + Format('  - Record count: %d -> %d'#13#10, [Table1RecordCount, Table2RecordCount]);
  end
  else if DataDiffers then
  begin
    Result := Result + Format('* DATA DIFFERS:'#13#10 +
      '  - %d difference(s) found (showing first 10)'#13#10, [DifferenceCount]);

    for var Diff in FirstDifferences do
      Result := Result + Format('    - Col=%d, Row=%d'#13#10, [Diff.X, Diff.Y]);
  end
  else
  begin
    Result := Result + '* NO CHANGES'#13#10'SQLite table matches Excel source exactly.';
  end;
end;

end.
