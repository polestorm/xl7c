unit XL7.Utils.XMLNodeHelpers;

interface

uses
  OXmlPDOM;

type
  TXMLNodeHelper = record helper for TXMLNode
    // Child element helpers (moved from FormMain)
    function FindChildTextDef(const aName: string; const ADefault: string): string;
    function FindChildIntDef(const aName: string; const ADefault: Integer): Integer;
    function FindChildFloatDef(const aName: string; const ADefault: Extended): Extended;
    function FindChildBoolDef(const aName: string; const ADefault: Boolean): Boolean;

    // NEW: Attribute helper
    function GetAttributeBoolDef(const aName: string; const ADefault: Boolean = False): Boolean;
    procedure SetAttributeBool(const aName: string; const AValue: Boolean = True);
  end;

/// <summary>
/// Gets region display name using fallback hierarchy
/// Tries multiple child elements/attributes in order until a non-empty value is found
/// </summary>
function GetRegionDisplayNameEx(
  const ARegionNode: PXMLNode;
  const AFallback1: string = 'alias';
  const AFallback2: string = 'title';
  const AFallback3: string = 'name';
  const AUseFallback3AsAttribute: Boolean = True
): string;

implementation

uses
  System.SysUtils, OXmlUtils;

function TXMLNodeHelper.FindChildTextDef(const aName: string; const ADefault: string): string;
begin
  var FoundNode: PXMLNode;
  Result := if FindChild(aName, FoundNode) then FoundNode.Text else ADefault;
end;

function TXMLNodeHelper.FindChildIntDef(const aName: string; const ADefault: Integer): Integer;
begin
  var FoundNode: PXMLNode;
  if FindChild(aName, FoundNode) then
    Result := StrToIntDef(FoundNode.Text, ADefault)
  else
    Result := ADefault;
end;

function TXMLNodeHelper.FindChildBoolDef(const aName: string;
  const ADefault: Boolean): Boolean;
begin
  var FoundNode: PXMLNode;
  if FindChild(aName, FoundNode) then
    Result := ISOStrToBoolDef(FoundNode.Text, ADefault)
  else
    Result := ADefault;
end;

function TXMLNodeHelper.FindChildFloatDef(const aName: string;
  const ADefault: Extended): Extended;
begin
  var FoundNode: PXMLNode;
  if FindChild(aName, FoundNode) then
    Result := StrToFloatDef(FoundNode.Text, ADefault)
  else
    Result := ADefault;
end;

function TXMLNodeHelper.GetAttributeBoolDef(const aName: string; const ADefault: Boolean = False): Boolean;
begin
  Result := ISOStrToBoolDef(GetAttribute(aName), ADefault);
end;

procedure TXMLNodeHelper.SetAttributeBool(const aName: string; const AValue: Boolean);
begin
  if AValue then
    SetAttribute(aName, 'true')
  else
    DeleteAttribute(aName)
end;

function GetRegionDisplayNameEx(
  const ARegionNode: PXMLNode;
  const AFallback1: string;
  const AFallback2: string;
  const AFallback3: string;
  const AUseFallback3AsAttribute: Boolean
): string;
begin
  // Try first fallback
  Result := ARegionNode.FindChildTextDef(AFallback1, '');

  // Try second fallback
  if Result = '' then
    Result := ARegionNode.FindChildTextDef(AFallback2, '');

  // Try third fallback
  if Result = '' then
  begin
    if AUseFallback3AsAttribute then
      Result := ARegionNode.GetAttribute(AFallback3)
    else
      Result := ARegionNode.FindChildTextDef(AFallback3, '');
  end;
end;

end.
