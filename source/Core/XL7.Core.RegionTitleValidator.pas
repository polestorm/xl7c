unit XL7.Core.RegionTitleValidator;

/// <summary>
/// Pure business logic for validating region titles
/// Extracted from FormMain to enable reuse in CLI, batch operations, and testing
/// </summary>

interface

uses
  System.SysUtils,
  OXmlPDOM,
  XL7.Data.MetadataXML;

type
  /// <summary>
  /// Validates region titles for uniqueness and compliance
  /// </summary>
  TRegionTitleValidator = class
  public
    /// <summary>
    /// Checks if a title already exists in the same worksheet (case-insensitive)
    /// </summary>
    /// <param name="ARegionNode">Region node to check</param>
    /// <param name="ANewTitle">Proposed new title</param>
    /// <returns>True if duplicate found, False otherwise</returns>
    class function IsDuplicate(
      const ARegionNode: PXMLNode;
      const ANewTitle: string
    ): Boolean;
  end;

implementation

class function TRegionTitleValidator.IsDuplicate(
  const ARegionNode: PXMLNode;
  const ANewTitle: string
): Boolean;
var
  WorksheetNode: PXMLNode;
  Reg: PXMLNode;
begin
  Result := False;

  if ARegionNode = nil then
    Exit;

  // Navigate: region -> regions -> worksheet
  WorksheetNode := ARegionNode.ParentNode.ParentNode;
  if WorksheetNode = nil then
    Exit;

  // Get all regions in this worksheet using direct XPath
  for Reg in WorksheetNode.SelectNodes('regions/region') do
  begin
    // Skip self
    if Reg = ARegionNode then
      Continue;

    // Compare titles (case-insensitive) using direct node access
    if SameText(GetNodeText(Reg, 'title'), ANewTitle) then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

end.
