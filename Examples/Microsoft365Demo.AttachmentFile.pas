unit Microsoft365Demo.AttachmentFile;

interface

uses
  System.SysUtils;

type
  TAttachmentFile = class
  strict private
    const
      DefaultName = 'attachment';
      ReplacementCharacter = '_';
      NumberedNameFormat = '%s (%d)%s';
      ReservedNamePrefix = '_';
      ReservedDeviceNames: array[0..21] of string = ('CON', 'PRN', 'AUX', 'NUL',
        'COM1', 'COM2', 'COM3', 'COM4', 'COM5', 'COM6', 'COM7', 'COM8', 'COM9',
        'LPT1', 'LPT2', 'LPT3', 'LPT4', 'LPT5', 'LPT6', 'LPT7', 'LPT8', 'LPT9');

    class function LastPathPart(const AttachmentName: string): string; static;
    class function ReplaceUnsafeCharacters(const Name: string): string; static;
    class function IsUnsafeCharacter(const Character: Char): Boolean; static;
    class function IsReservedDeviceName(const Name: string): Boolean; static;
    class function FreePath(const FolderPath: string; const FileName: string): string; static;

  public
    // The result is a plain file name: it holds no folder, drive or stream part
    // and is not a name that Windows reserves for a device.
    class function SafeName(const AttachmentName: string): string; static;

    // Writes into FolderPath only and leaves existing files as they are: a taken
    // name gets a number. Returns the path of the written file.
    class function Save(const FolderPath: string; const AttachmentName: string; const Content: TBytes): string; static;
  end;

implementation

uses
  System.IOUtils;

{ TAttachmentFile }

class function TAttachmentFile.SafeName(const AttachmentName: string): string;
begin
  const NamePart = LastPathPart(AttachmentName);
  const Replaced = ReplaceUnsafeCharacters(NamePart);

  // Windows drops trailing dots and spaces, which turns "report.txt." into "report.txt".
  const Trimmed = Replaced.Trim;
  Result := Trimmed.TrimRight(['.', ' ']);

  if Result.IsEmpty then
    Result := DefaultName;

  if IsReservedDeviceName(Result) then
    Result := ReservedNamePrefix + Result;
end;

class function TAttachmentFile.Save(const FolderPath: string; const AttachmentName: string; const Content: TBytes): string;
begin
  const FileName = SafeName(AttachmentName);

  TDirectory.CreateDirectory(FolderPath);
  Result := FreePath(FolderPath, FileName);

  TFile.WriteAllBytes(Result, Content);
end;

class function TAttachmentFile.LastPathPart(const AttachmentName: string): string;
begin
  const LastSeparator = AttachmentName.LastIndexOfAny(['/', '\', ':']);

  Result := AttachmentName.Substring(LastSeparator + 1);
end;

class function TAttachmentFile.ReplaceUnsafeCharacters(const Name: string): string;
begin
  Result := Name;

  for var Index := Low(Result) to High(Result) do
  begin
    if IsUnsafeCharacter(Result[Index]) then
      Result[Index] := ReplacementCharacter;
  end;
end;

class function TAttachmentFile.IsUnsafeCharacter(const Character: Char): Boolean;
begin
  const IsControlCharacter = (Character < ' ');

  Result := IsControlCharacter or CharInSet(Character, ['<', '>', '"', '|', '?', '*']);
end;

class function TAttachmentFile.IsReservedDeviceName(const Name: string): Boolean;
begin
  Result := False;

  // Windows treats "NUL.txt" as the device NUL, so the part before the first dot decides.
  const FirstDot = Name.IndexOf('.');
  const HasExtension = (FirstDot >= 0);
  var BaseName := Name;
  if HasExtension then
    BaseName := Name.Substring(0, FirstDot);
  BaseName := BaseName.Trim;

  for var DeviceName in ReservedDeviceNames do
  begin
    if SameText(BaseName, DeviceName) then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

class function TAttachmentFile.FreePath(const FolderPath: string; const FileName: string): string;
begin
  Result := TPath.Combine(FolderPath, FileName);

  const BaseName = TPath.GetFileNameWithoutExtension(FileName);
  const Extension = TPath.GetExtension(FileName);
  var Number := 1;
  while TFile.Exists(Result) or TDirectory.Exists(Result) do
  begin
    const NumberedName = Format(NumberedNameFormat, [BaseName, Number, Extension]);
    Result := TPath.Combine(FolderPath, NumberedName);
    Inc(Number);
  end;
end;

end.
