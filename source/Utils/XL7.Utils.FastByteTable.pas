unit XL7.Utils.FastByteTable;

interface

type
  TFastByteTable = class
  private
    FData: PByte;
    FWidth: Integer;
    FHeight: Integer;
    FSize: Integer;
    function GetValue(X, Y: Integer): Byte;
    procedure SetValue(X, Y: Integer; const AValue: Byte);
  public
    constructor Create(const AWidth, AHeight: Integer);
    destructor Destroy; override;

    procedure Fill(const AValue: Byte);
    procedure FillRect(const X, Y, AWidth, AHeight: Integer; const AValue: Byte);
    procedure Clear;
    procedure CopyTo(const ADest: TFastByteTable);
    procedure CopyRect(const ADestX, ADestY: Integer; const ASource: TFastByteTable;
      const ASrcX, ASrcY, ASrcWidth, ASrcHeight: Integer);

    function GetRowPointer(const Y: Integer): PByte;
    function GetPointer(const X, Y: Integer): PByte;

    property Value[X, Y: Integer]: Byte read GetValue write SetValue; default;
    property Width: Integer read FWidth;
    property Height: Integer read FHeight;
    property Size: Integer read FSize;
    property Data: PByte read FData;
  end;

implementation

uses
  System.SysUtils;

{ TFastByteTable }

constructor TFastByteTable.Create(const AWidth, AHeight: Integer);
begin
  inherited Create;

  if (AWidth <= 0) or (AHeight <= 0) then
    raise Exception.CreateFmt('Invalid dimensions: Width=%d, Height=%d', [AWidth, AHeight]);

  FWidth := AWidth;
  FHeight := AHeight;
  FSize := FWidth * FHeight;

  GetMem(FData, FSize);
  FillChar(FData^, FSize, 0);
end;

destructor TFastByteTable.Destroy;
begin
  if Assigned(FData) then
  begin
    FreeMem(FData);
    FData := nil;
  end;

  inherited;
end;

procedure TFastByteTable.Fill(const AValue: Byte);
begin
  if Assigned(FData) then
    FillChar(FData^, FSize, AValue);
end;

procedure TFastByteTable.FillRect(const X, Y, AWidth, AHeight: Integer; const AValue: Byte);
var
  RowPtr: PByte;
begin
  {$IFDEF DEBUG}
  // Validate rectangle bounds
  if (X < 0) or (Y < 0) or (AWidth <= 0) or (AHeight <= 0) then
    raise Exception.CreateFmt('Invalid rectangle: X=%d, Y=%d, Width=%d, Height=%d',
      [X, Y, AWidth, AHeight]);

  if (X + AWidth > FWidth) or (Y + AHeight > FHeight) then
    raise Exception.CreateFmt('Rectangle out of bounds: X=%d, Y=%d, Width=%d, Height=%d (Table: %dx%d)',
      [X, Y, AWidth, AHeight, FWidth, FHeight]);
  {$ENDIF}

  for var YD := 0 to AHeight - 1 do
  begin
    RowPtr := GetPointer(X, Y + YD);
    FillChar(RowPtr^, AWidth, AValue);
  end;
end;

procedure TFastByteTable.Clear;
begin
  Fill(0);
end;

function TFastByteTable.GetValue(X, Y: Integer): Byte;
var
  P: PByte;
begin
  {$IFDEF DEBUG}
  if (X < 0) or (X >= FWidth) or (Y < 0) or (Y >= FHeight) then
    raise Exception.CreateFmt('Index out of bounds: X=%d, Y=%d (Size: %dx%d)',
      [X, Y, FWidth, FHeight]);
  {$ENDIF}

  // Calculate pointer: Data + (Y * Width + X)
  P := FData;
  Inc(P, Y * FWidth + X);
  Result := P^;
end;

procedure TFastByteTable.SetValue(X, Y: Integer; const AValue: Byte);
var
  P: PByte;
begin
  {$IFDEF DEBUG}
  if (X < 0) or (X >= FWidth) or (Y < 0) or (Y >= FHeight) then
    raise Exception.CreateFmt('Index out of bounds: X=%d, Y=%d (Size: %dx%d)',
      [X, Y, FWidth, FHeight]);
  {$ENDIF}

  // Calculate pointer: Data + (Y * Width + X)
  P := FData;
  Inc(P, Y * FWidth + X);
  P^ := AValue;
end;

function TFastByteTable.GetRowPointer(const Y: Integer): PByte;
begin
  {$IFDEF DEBUG}
  if (Y < 0) or (Y >= FHeight) then
    raise Exception.CreateFmt('Row index out of bounds: Y=%d (Height: %d)', [Y, FHeight]);
  {$ENDIF}

  Result := FData;
  Inc(Result, Y * FWidth);
end;

function TFastByteTable.GetPointer(const X, Y: Integer): PByte;
begin
  {$IFDEF DEBUG}
  if (X < 0) or (X >= FWidth) or (Y < 0) or (Y >= FHeight) then
    raise Exception.CreateFmt('Index out of bounds: X=%d, Y=%d (Size: %dx%d)',
      [X, Y, FWidth, FHeight]);
  {$ENDIF}

  Result := FData;
  Inc(Result, Y * FWidth + X);
end;

procedure TFastByteTable.CopyTo(const ADest: TFastByteTable);
begin
  if not Assigned(ADest) then
    raise Exception.Create('Destination table is nil');

  if (ADest.Width <> FWidth) or (ADest.Height <> FHeight) then
    raise Exception.Create('Destination table dimensions do not match');

  Move(FData^, ADest.FData^, FSize);
end;

procedure TFastByteTable.CopyRect(const ADestX, ADestY: Integer;
  const ASource: TFastByteTable; const ASrcX, ASrcY, ASrcWidth, ASrcHeight: Integer);
var
  Y: Integer;
  SrcPtr, DestPtr: PByte;
begin
  if not Assigned(ASource) then
    raise Exception.Create('Source table is nil');

  {$IFDEF DEBUG}
  // Validate source rectangle
  if (ASrcX < 0) or (ASrcY < 0) or
     (ASrcX + ASrcWidth > ASource.Width) or
     (ASrcY + ASrcHeight > ASource.Height) then
    raise Exception.Create('Source rectangle out of bounds');

  // Validate destination rectangle
  if (ADestX < 0) or (ADestY < 0) or
     (ADestX + ASrcWidth > FWidth) or
     (ADestY + ASrcHeight > FHeight) then
    raise Exception.Create('Destination rectangle out of bounds');
  {$ENDIF}

  // Copy row by row
  for Y := 0 to ASrcHeight - 1 do
  begin
    SrcPtr := ASource.GetPointer(ASrcX, ASrcY + Y);
    DestPtr := GetPointer(ADestX, ADestY + Y);
    Move(SrcPtr^, DestPtr^, ASrcWidth);
  end;
end;

end.
