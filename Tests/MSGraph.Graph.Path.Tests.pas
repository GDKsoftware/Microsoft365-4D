unit MSGraph.Graph.Path.Tests;

interface

uses
  DUnitX.TestFramework;

type
  [TestFixture]
  TGraphPathTests = class
  public
    [Test]
    [TestCase('Unreserved', 'AZaz09-._~,AZaz09-._~')]
    [TestCase('Slash', 'a/b,a%2Fb')]
    [TestCase('Backslash', 'a\b,a%5Cb')]
    [TestCase('Query', 'a?b=c&d,a%3Fb%3Dc%26d')]
    [TestCase('Fragment', 'a#b,a%23b')]
    [TestCase('Percent', 'a%2Fb,a%252Fb')]
    [TestCase('Space', 'a b,a%20b')]
    [TestCase('Plus', 'a+b,a%2Bb')]
    [TestCase('Colon', 'a:b,a%3Ab')]
    [TestCase('At', 'a@b,a%40b')]
    [TestCase('DotsInsideId', 'a..b,a..b')]
    [TestCase('ParentBetweenSlashes', 'a/../b,a%2F..%2Fb')]
    procedure EncodeId_Value_FillsOneSegment(const Id, Expected: string);
    [Test]
    procedure EncodeId_NonAsciiCharacter_EncodesUtf8Bytes;
    [Test]
    procedure EncodeId_LineBreak_EncodesIt;
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure EncodeId_DotSegment_Raises(const Id: string);
    [Test]
    procedure EncodeId_Empty_Raises;
    [Test]
    procedure EncodeId_OnlySpaces_Raises;
    [Test]
    [TestCase('Three', '...')]
    [TestCase('Hidden', '.hidden')]
    [TestCase('Trailing', 'name.')]
    procedure EncodeId_OtherDottedName_IsAccepted(const Id: string);

    [Test]
    procedure ItemEndpoint_IdWithSlash_AppendsItAsOneSegment;
    [Test]
    procedure ItemEndpoint_DotSegment_Raises;

    [Test]
    [TestCase('PathUnderBase', 'https://graph.microsoft.com/v1.0/me,True')]
    [TestCase('OtherCase', 'HTTPS://Graph.Microsoft.com/V1.0/me,True')]
    [TestCase('BaseItself', 'https://graph.microsoft.com/v1.0,False')]
    [TestCase('LongerVersion', 'https://graph.microsoft.com/v1.01/me,False')]
    [TestCase('OtherHost', 'https://files.example/v1.0/me,False')]
    procedure IsUnderBaseUrl_Url_TellsWhetherItStartsWithTheBase(const Url: string; const Expected: Boolean);
  end;

implementation

uses
  MSGraph.Graph.Path;

const
  NoId = '';
  OnlySpaces = '   ';
  IdWithNonAscii = 'caf' + #$00E9;
  EncodedIdWithNonAscii = 'caf%C3%A9';
  IdWithLineBreak = 'a'#13#10'b';
  EncodedIdWithLineBreak = 'a%0D%0Ab';
  EventsEndpoint = '/me/events';
  BaseUrl = 'https://graph.microsoft.com/v1.0';

{ TGraphPathTests }

procedure TGraphPathTests.EncodeId_Value_FillsOneSegment(const Id, Expected: string);
begin
  const Encoded = TGraphPath.EncodeId(Id);

  Assert.AreEqual(Expected, Encoded);
end;

procedure TGraphPathTests.EncodeId_NonAsciiCharacter_EncodesUtf8Bytes;
begin
  const Encoded = TGraphPath.EncodeId(IdWithNonAscii);

  Assert.AreEqual(EncodedIdWithNonAscii, Encoded);
end;

procedure TGraphPathTests.EncodeId_LineBreak_EncodesIt;
begin
  const Encoded = TGraphPath.EncodeId(IdWithLineBreak);

  Assert.AreEqual(EncodedIdWithLineBreak, Encoded);
end;

procedure TGraphPathTests.EncodeId_DotSegment_Raises(const Id: string);
begin
  Assert.WillRaise(
    procedure
    begin
      TGraphPath.EncodeId(Id);
    end,
    EInvalidGraphIdException);
end;

procedure TGraphPathTests.EncodeId_Empty_Raises;
begin
  Assert.WillRaise(
    procedure
    begin
      TGraphPath.EncodeId(NoId);
    end,
    EInvalidGraphIdException);
end;

procedure TGraphPathTests.EncodeId_OnlySpaces_Raises;
begin
  Assert.WillRaise(
    procedure
    begin
      TGraphPath.EncodeId(OnlySpaces);
    end,
    EInvalidGraphIdException);
end;

procedure TGraphPathTests.EncodeId_OtherDottedName_IsAccepted(const Id: string);
begin
  const Encoded = TGraphPath.EncodeId(Id);

  Assert.AreEqual(Id, Encoded);
end;

procedure TGraphPathTests.ItemEndpoint_IdWithSlash_AppendsItAsOneSegment;
begin
  const Endpoint = TGraphPath.ItemEndpoint(EventsEndpoint, 'AAA/BBB');

  Assert.AreEqual('/me/events/AAA%2FBBB', Endpoint);
end;

procedure TGraphPathTests.ItemEndpoint_DotSegment_Raises;
begin
  Assert.WillRaise(
    procedure
    begin
      TGraphPath.ItemEndpoint(EventsEndpoint, '..');
    end,
    EInvalidGraphIdException);
end;

procedure TGraphPathTests.IsUnderBaseUrl_Url_TellsWhetherItStartsWithTheBase(const Url: string; const Expected: Boolean);
begin
  const IsUnder = TGraphPath.IsUnderBaseUrl(Url, BaseUrl);

  Assert.AreEqual(Expected, IsUnder);
end;

end.
