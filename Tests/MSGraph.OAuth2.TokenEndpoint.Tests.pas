unit MSGraph.OAuth2.TokenEndpoint.Tests;

interface

uses
  System.SysUtils,
  System.Classes,
  DUnitX.TestFramework,
  MSGraph.OAuth2.TokenEndpoint,
  MSGraph.Graph.Http.Transport.LoopbackServer;

type
  // Runs TOAuth2TokenEndpoint against a server on the loopback address.
  [TestFixture]
  TOAuth2TokenEndpointTests = class
  strict private
    FServer: TLoopbackHttpServer;
    FTokenEndpoint: TOAuth2TokenEndpoint;
    FForm: TStringList;

    procedure RespondWithBody(const StatusLine: string; const WithContentLength: Boolean; const Body: TBytes);
    procedure AssertPostFormRaisesSizeLimit;

    class function BodyOfLength(const ByteCount: Integer): TBytes; static;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    [TestCase('WithContentLength', 'True')]
    [TestCase('WithoutContentLength', 'False')]
    procedure PostForm_BodyAsLargeAsTheLimit_ReturnsTheBody(const WithContentLength: Boolean);
    [Test]
    [TestCase('WithContentLength', 'True')]
    [TestCase('WithoutContentLength', 'False')]
    procedure PostForm_BodyOneByteOverTheLimit_Raises(const WithContentLength: Boolean);
    [Test]
    [TestCase('WithContentLength', 'True')]
    [TestCase('WithoutContentLength', 'False')]
    procedure PostForm_ErrorStatusBodyOverTheLimit_Raises(const WithContentLength: Boolean);
    [Test]
    procedure PostForm_BodyOverTheLimitOnAnOpenConnection_RaisesBeforeTheResponseEnds;
    [Test]
    procedure PostForm_ErrorStatusWithinTheLimit_ReturnsStatusAndBody;
    [Test]
    procedure PostForm_RedirectAnswer_ReturnsTheRedirect;
  end;

implementation

uses
  System.Diagnostics,
  MSGraph.OAuth2.Exceptions;

const
  OverTheLimit = MaxTokenResponseBytes + 1;
  StatusOk = 'HTTP/1.1 200 OK';
  StatusBadRequest = 'HTTP/1.1 400 Bad Request';
  StatusFound = 'HTTP/1.1 302 Found';
  BadRequestCode = 400;
  FoundCode = 302;
  HeadFormat = '%s'#13#10'Content-Type: application/json'#13#10'%sConnection: close'#13#10#13#10;
  ContentLengthFormat = 'Content-Length: %d'#13#10;
  LocationFormat = 'Location: %s'#13#10'Content-Length: 0'#13#10;
  NoExtraHeader = '';
  BodyByte = Ord('a');
  FormField = 'grant_type=refresh_token';
  ErrorBody = '{"error":"invalid_grant"}';

{ TOAuth2TokenEndpointTests }

class function TOAuth2TokenEndpointTests.BodyOfLength(const ByteCount: Integer): TBytes;
begin
  SetLength(Result, ByteCount);
  FillChar(Result[0], ByteCount, BodyByte);
end;

procedure TOAuth2TokenEndpointTests.Setup;
begin
  FServer := TLoopbackHttpServer.Create;

  const TokenUrl = FServer.Url;
  FTokenEndpoint := TOAuth2TokenEndpoint.Create(TokenUrl);

  FForm := TStringList.Create;
  FForm.Add(FormField);
end;

procedure TOAuth2TokenEndpointTests.TearDown;
begin
  FForm.Free;
  FTokenEndpoint.Free;
  FServer.Free;
end;

procedure TOAuth2TokenEndpointTests.RespondWithBody(const StatusLine: string; const WithContentLength: Boolean; const Body: TBytes);
begin
  const ByteCount: Integer = Length(Body);

  var LengthHeader := NoExtraHeader;
  if WithContentLength then
    LengthHeader := Format(ContentLengthFormat, [ByteCount]);

  const Head = Format(HeadFormat, [StatusLine, LengthHeader]);
  FServer.Respond(Head, Body);
end;

procedure TOAuth2TokenEndpointTests.AssertPostFormRaisesSizeLimit;
begin
  Assert.WillRaise(
    procedure
    begin
      FTokenEndpoint.PostForm(FForm);
    end,
    EOAuth2ResponseSizeLimitException);
end;

procedure TOAuth2TokenEndpointTests.PostForm_BodyAsLargeAsTheLimit_ReturnsTheBody(const WithContentLength: Boolean);
begin
  const Body = BodyOfLength(MaxTokenResponseBytes);
  RespondWithBody(StatusOk, WithContentLength, Body);

  const Response = FTokenEndpoint.PostForm(FForm);

  const BodyLength = Length(Response.Body);
  Assert.AreEqual(MaxTokenResponseBytes, BodyLength);
end;

procedure TOAuth2TokenEndpointTests.PostForm_BodyOneByteOverTheLimit_Raises(const WithContentLength: Boolean);
begin
  const Body = BodyOfLength(OverTheLimit);
  RespondWithBody(StatusOk, WithContentLength, Body);

  AssertPostFormRaisesSizeLimit;
end;

procedure TOAuth2TokenEndpointTests.PostForm_ErrorStatusBodyOverTheLimit_Raises(const WithContentLength: Boolean);
begin
  const Body = BodyOfLength(OverTheLimit);
  RespondWithBody(StatusBadRequest, WithContentLength, Body);

  AssertPostFormRaisesSizeLimit;
end;

procedure TOAuth2TokenEndpointTests.PostForm_BodyOverTheLimitOnAnOpenConnection_RaisesBeforeTheResponseEnds;
begin
  const Head = Format(HeadFormat, [StatusOk, NoExtraHeader]);
  const Body = BodyOfLength(OverTheLimit);
  FServer.RespondAndKeepOpen(Head, Body);
  const Stopwatch = TStopwatch.StartNew;

  AssertPostFormRaisesSizeLimit;

  const RaisedWhileOpen = (Stopwatch.ElapsedMilliseconds < TLoopbackHttpServer.MaxOpenMilliseconds);
  Assert.IsTrue(RaisedWhileOpen, 'the limit must end the request while the server still holds the connection open');
end;

procedure TOAuth2TokenEndpointTests.PostForm_ErrorStatusWithinTheLimit_ReturnsStatusAndBody;
begin
  const Body = TEncoding.ASCII.GetBytes(ErrorBody);
  RespondWithBody(StatusBadRequest, True, Body);

  const Response = FTokenEndpoint.PostForm(FForm);

  Assert.AreEqual(BadRequestCode, Response.StatusCode);
  Assert.AreEqual(ErrorBody, Response.Body);
end;

procedure TOAuth2TokenEndpointTests.PostForm_RedirectAnswer_ReturnsTheRedirect;
begin
  const TokenUrl = FServer.Url;
  const Location = Format(LocationFormat, [TokenUrl]);
  const Head = Format(HeadFormat, [StatusFound, Location]);
  FServer.Respond(Head, nil);

  const Response = FTokenEndpoint.PostForm(FForm);

  Assert.AreEqual(FoundCode, Response.StatusCode);
end;

end.
