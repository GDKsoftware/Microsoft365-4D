unit Microsoft365Demo.AttachmentFile.Tests;

interface

uses
  System.SysUtils,
  DUnitX.TestFramework;

type
  [TestFixture]
  TAttachmentFileTests = class
  strict private
    FFolderPath: string;
    FWrittenPaths: TArray<string>;

    function SaveAndTrack(const AttachmentName: string; const Content: TBytes): string;
    procedure AssertWrittenInsideFolder(const WrittenPath: string);
  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    [TestCase('PlainName', 'report.pdf,report.pdf')]
    [TestCase('NameWithSpaces', 'Annual report 2026.pdf,Annual report 2026.pdf')]
    [TestCase('ParentFolders', '..\..\report.pdf,report.pdf')]
    [TestCase('ParentFoldersWithSlash', '../../report.pdf,report.pdf')]
    [TestCase('AbsoluteWindowsPath', 'C:\Windows\report.pdf,report.pdf')]
    [TestCase('AbsolutePosixPath', '/etc/report.pdf,report.pdf')]
    [TestCase('NetworkPath', '\\server\share\report.pdf,report.pdf')]
    [TestCase('DriveRelative', 'C:report.pdf,report.pdf')]
    [TestCase('StreamName', 'report.pdf:hidden,hidden')]
    [TestCase('WildcardsAndQuotes', 'a<b>c"d|e?f*.txt,a_b_c_d_e_f_.txt')]
    [TestCase('TrailingDot', 'report.pdf.,report.pdf')]
    [TestCase('TrailingSpace', 'report.pdf ,report.pdf')]
    [TestCase('ParentOnly', '..,attachment')]
    [TestCase('CurrentOnly', '.,attachment')]
    [TestCase('TrailingSeparator', 'folder/,attachment')]
    [TestCase('DeviceName', 'NUL,_NUL')]
    [TestCase('DeviceNameWithExtension', 'con.txt,_con.txt')]
    [TestCase('NameStartingLikeDevice', 'console.txt,console.txt')]
    procedure SafeName_AttachmentName_ReturnsPlainFileName(const AttachmentName, Expected: string);
    [Test]
    procedure SafeName_EmptyName_ReturnsDefaultName;
    [Test]
    procedure SafeName_ControlCharacters_ReplacesThem;

    [Test]
    procedure Save_PlainName_WritesContentInFolder;
    [Test]
    procedure Save_NameWithParentFolders_WritesInsideFolder;
    [Test]
    procedure Save_NameTaken_KeepsExistingFileAndWritesNumberedFile;
    [Test]
    procedure Save_MissingFolder_CreatesIt;
  end;

implementation

uses
  System.IOUtils,
  Microsoft365Demo.AttachmentFile;

const
  FolderNameFormat = 'Microsoft365DemoTests-%s';
  PlainName = 'report.txt';
  NumberedName = 'report (1).txt';
  NameWithParentFolders = '..\..\report.txt';
  NoName = '';
  DefaultName = 'attachment';
  NameWithControlCharacters = 'a'#9'b'#13#10'c.txt';
  NameWithoutControlCharacters = 'a_b__c.txt';
  FirstContent = 'first';
  SecondContent = 'second';

{ TAttachmentFileTests }

procedure TAttachmentFileTests.Setup;
begin
  const UniquePart = TGUID.NewGuid.ToString;
  const FolderName = Format(FolderNameFormat, [UniquePart]);

  FFolderPath   := TPath.Combine(TPath.GetTempPath, FolderName);
  FWrittenPaths := nil;
end;

procedure TAttachmentFileTests.TearDown;
begin
  for var WrittenPath in FWrittenPaths do
  begin
    const IsInsideFolder = SameText(TPath.GetDirectoryName(WrittenPath), FFolderPath);
    if IsInsideFolder then
      TFile.Delete(WrittenPath);
  end;

  if TDirectory.Exists(FFolderPath) then
    TDirectory.Delete(FFolderPath, False);
end;

function TAttachmentFileTests.SaveAndTrack(const AttachmentName: string; const Content: TBytes): string;
begin
  Result := TAttachmentFile.Save(FFolderPath, AttachmentName, Content);

  FWrittenPaths := FWrittenPaths + [Result];
end;

procedure TAttachmentFileTests.AssertWrittenInsideFolder(const WrittenPath: string);
begin
  const FullPath = TPath.GetFullPath(WrittenPath);

  Assert.AreEqual(FFolderPath, TPath.GetDirectoryName(FullPath));
  Assert.IsTrue(TFile.Exists(FullPath));
end;

procedure TAttachmentFileTests.SafeName_AttachmentName_ReturnsPlainFileName(const AttachmentName, Expected: string);
begin
  const SafeName = TAttachmentFile.SafeName(AttachmentName);

  Assert.AreEqual(Expected, SafeName);
end;

procedure TAttachmentFileTests.SafeName_EmptyName_ReturnsDefaultName;
begin
  const SafeName = TAttachmentFile.SafeName(NoName);

  Assert.AreEqual(DefaultName, SafeName);
end;

procedure TAttachmentFileTests.SafeName_ControlCharacters_ReplacesThem;
begin
  const SafeName = TAttachmentFile.SafeName(NameWithControlCharacters);

  Assert.AreEqual(NameWithoutControlCharacters, SafeName);
end;

procedure TAttachmentFileTests.Save_PlainName_WritesContentInFolder;
begin
  const WrittenPath = SaveAndTrack(PlainName, TEncoding.UTF8.GetBytes(FirstContent));

  AssertWrittenInsideFolder(WrittenPath);
  Assert.AreEqual(PlainName, TPath.GetFileName(WrittenPath));
  Assert.AreEqual(FirstContent, TFile.ReadAllText(WrittenPath, TEncoding.UTF8));
end;

procedure TAttachmentFileTests.Save_NameWithParentFolders_WritesInsideFolder;
begin
  const WrittenPath = SaveAndTrack(NameWithParentFolders, TEncoding.UTF8.GetBytes(FirstContent));

  AssertWrittenInsideFolder(WrittenPath);
  Assert.AreEqual(PlainName, TPath.GetFileName(WrittenPath));
end;

procedure TAttachmentFileTests.Save_NameTaken_KeepsExistingFileAndWritesNumberedFile;
begin
  const FirstPath = SaveAndTrack(PlainName, TEncoding.UTF8.GetBytes(FirstContent));

  const SecondPath = SaveAndTrack(PlainName, TEncoding.UTF8.GetBytes(SecondContent));

  Assert.AreEqual(NumberedName, TPath.GetFileName(SecondPath));
  Assert.AreEqual(FirstContent, TFile.ReadAllText(FirstPath, TEncoding.UTF8));
  Assert.AreEqual(SecondContent, TFile.ReadAllText(SecondPath, TEncoding.UTF8));
end;

procedure TAttachmentFileTests.Save_MissingFolder_CreatesIt;
begin
  const FolderExistedBefore = TDirectory.Exists(FFolderPath);

  SaveAndTrack(PlainName, TEncoding.UTF8.GetBytes(FirstContent));

  Assert.IsFalse(FolderExistedBefore);
  Assert.IsTrue(TDirectory.Exists(FFolderPath));
end;

end.
