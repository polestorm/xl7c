unit XL7.Utils.Logger;

interface

uses
  System.Classes, System.SysUtils;

type
  TStatusChangeProc = reference to procedure(const AMessage: string; AIsComplete: Boolean);

var
  Active         : Boolean = True;
  LogLines       : TStrings;
  OnStatusChange : TStatusChangeProc = nil;
  LastTime       : Real = 0; // in seconds

procedure LogBegin(const AMessage: string);
procedure LogOne(const AMessage: string);
procedure LogEnd();

implementation

uses
  Winapi.Windows;

type
  TLogProcess = record
    StartTime: Cardinal;
    StartLine: Integer;
  end;

const
  MaxStackSize = 128;

var
  Stack: array[0..MaxStackSize - 1] of TLogProcess;
  StackSize : Integer = 0;

procedure Log(const AMessage: string = '');
begin
  if not Active then
    Exit;

  if AMessage <> '' then
    LogBegin(AMessage)
  else
    LogEnd;
end;

procedure LogOne(const AMessage: string);
begin
  if not Active then
    Exit;

  var Indent := StringOfChar(#32, StackSize * 2 - 2);
  LogLines.Add(Indent + AMessage);
end;

procedure LogBegin(const AMessage: string);
begin
  if not Active then
    Exit;

  Assert(Assigned(LogLines), 'no LogLines assigned');
  inc(StackSize);
  Assert(StackSize <= MaxStackSize, 'too many LogStarts');

  var Indent := StringOfChar(#32, StackSize * 2 - 2);
  LogLines.Add(Indent + AMessage);
  Stack[StackSize].StartTime := GetTickCount();
  Stack[StackSize].StartLine := LogLines.Count - 1;

  // Notify StatusBar callback (if assigned)
  if Assigned(OnStatusChange) then
    OnStatusChange(AMessage, False);  // False = operation started
end;

procedure LogEnd();
begin
  if not Active then
    Exit;

  var StartLine := Stack[StackSize].StartLine;
  var Time      := GetTickCount() - Stack[StackSize].StartTime;
  var Spaces    := StringOfChar(#32, 64 - Length(LogLines[StartLine]));
  LogLines[StartLine] := LogLines[StartLine] + Spaces + Format('%f s', [Time / 1000]);

  // Notify StatusBar callback (if assigned)
  if Assigned(OnStatusChange) and (StackSize > 0) then
  begin
    var OriginalMessage := LogLines[StartLine].Trim;
    OnStatusChange(OriginalMessage, True);  // True = operation complete
  end;

  LastTime := Time / 1000;

  // quiet error
  if StackSize = 0 then
    Exit;

  dec(StackSize);
  Assert(StackSize >= 0, 'too many LogEnds');
end;

end.
