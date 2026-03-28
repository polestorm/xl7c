unit XL7.Excel.ClipboardReader;

(*
  2025-11-13, michal@glebowski.pl
  this unit is used to avoid EClipboardException - Access Denied
*)

interface

uses
  System.SysUtils, Vcl.Clipbrd, Winapi.Windows;

type
  TSafeClipboard = class
    class var OldClipboardAsText: string;
  public
    class function TryGetText(out Text: string; MaxAttempts: Integer = 5): Boolean;
    class function TrySetText(const Text: string; MaxAttempts: Integer = 5): Boolean;
    class function TryExecute(const Operation: TProc; MaxAttempts: Integer = 5): Boolean;
    class procedure ClearClipboard;

    class procedure StoreTextClipboard;
    class procedure RestoreTextClipboard;
  end;

implementation

class procedure TSafeClipboard.RestoreTextClipboard;
begin
  TrySetText(OldClipboardAsText);
end;

class procedure TSafeClipboard.StoreTextClipboard;
begin
  TryGetText(OldClipboardAsText);
end;

class function TSafeClipboard.TryExecute(const Operation: TProc; MaxAttempts: Integer = 5): Boolean;
begin
  Result := False;
  var Delay := 50;
  var LastError := '';

  for var Attempt := 1 to MaxAttempts do
  begin
    try
      // Ensure clipboard is closed before attempting to open
      if Clipboard.HasFormat(CF_TEXT) then
        ; // Touch clipboard to verify state

      Clipboard.Open;
      try
        Operation();
        Result := True;
        Exit;
      finally
        Clipboard.Close;
      end;
    except
      on E: EClipboardException do
      begin
        LastError := E.Message;
        if Attempt < MaxAttempts then
        begin
          Sleep(Delay);
          Delay := Delay * 2; // Exponential backoff: 50, 100, 200, 400ms
        end;
      end;
      on E: Exception do
        raise; // Re-raise non-clipboard exceptions immediately
    end;
  end;

  // If we get here, all attempts failed
  if not Result then
    raise EClipboardException.CreateFmt(
      'Clipboard access failed after %d attempts. Last error: %s',
      [MaxAttempts, LastError]);
end;

class function TSafeClipboard.TryGetText(out Text: string; MaxAttempts: Integer = 5): Boolean;
begin
  Text := '';
  var LocalText : string;
  Result := TryExecute(
    procedure
    begin
      if Clipboard.HasFormat(CF_TEXT) or Clipboard.HasFormat(CF_UNICODETEXT) then
        LocalText := Clipboard.AsText;
    end,
    MaxAttempts
  );
  Text := LocalText;
end;

class function TSafeClipboard.TrySetText(const Text: string; MaxAttempts: Integer = 5): Boolean;
begin
  Result := TryExecute(
    procedure
    begin
      Clipboard.AsText := Text;
    end,
    MaxAttempts
  );
end;

class procedure TSafeClipboard.ClearClipboard;
begin
  TryExecute(
    procedure
    begin
      Clipboard.Clear;
    end,
    3 // Fewer attempts for clearing
  );
end;

initialization

  TSafeClipboard.OldClipboardAsText := '';

end.
