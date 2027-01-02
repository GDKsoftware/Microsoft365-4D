unit MSGraph.Graph.Http.Transport.Tests;

interface

uses
  System.SysUtils,
  DUnitX.TestFramework,
  MSGraph.Graph.Http.Types,
  MSGraph.Graph.Http.Interfaces,
  MSGraph.Graph.Http.Transport.LoopbackServer;

type
  // Runs TNetHttpTransport against a server on the loopback address.
  [TestFixture]
  TNetHttpTransportTests = class
  strict private
    FServer: TLoopbackHttpServer;
    FTransport: IGraphHttpTransport;

    function GetRequest: TGraphHttpRequest;
    procedure RespondWithBody(const StatusLine: string; const WithContentLength: Boolean; const Body: TBytes);
    procedure AssertExecuteRaisesSizeLimit;

    class function BodyOfLength(const ByteCount: Integer): TBytes; static;
    class function HeadFor(const StatusLine: string; const ExtraHeader: string): string; static;
    class function ContentLengthHeader(const ByteCount: Integer): string; static;
    class function AsChunkedBody(const Body: TBytes): TBytes; static;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure Create_WithoutLimit_UsesTheDefaultLimit;
    [Test]
    [TestCase('Zero', '0')]
    [TestCase('Negative', '-1')]
    procedure Create_LimitBelowOne_UsesTheDefaultLimit(const MaxResponseBytes: Integer);
    [Test]
    procedure Create_WithLimit_KeepsThatLimit;

    [Test]
    [TestCase('WithContentLength', 'True')]
    [TestCase('WithoutContentLength', 'False')]
    procedure Execute_BodyAsLargeAsTheLimit_ReturnsTheBody(const WithContentLength: Boolean);
    [Test]
    [TestCase('WithContentLength', 'True')]
    [TestCase('WithoutContentLength', 'False')]
    procedure Execute_BodyOneByteOverTheLimit_Raises(const WithContentLength: Boolean);
    [Test]
    procedure Execute_ChunkedBodyOverTheLimit_Raises;
    [Test]
    procedure Execute_ContentLengthBelowTheBodySent_ReturnsTheAnnouncedBytes;
    [Test]
    procedure Execute_ErrorStatusBodyOverTheLimit_Raises;
    [Test]
    procedure Execute_BodyOverTheLimitOnAnOpenConnection_RaisesBeforeTheResponseEnds;

    [Test]
    procedure ExecuteBinary_BodyAsLargeAsTheLimit_ReturnsTheBytes;
    [Test]
    procedure ExecuteBinary_BodyOneByteOverTheLimit_Raises;

    [Test]
    procedure ExecuteToStream_BodyOverTheLimit_WritesTheWholeBody;
    [Test]
    procedure ExecuteToStream_FailureStatus_ReturnsTheBodyAndRestoresDestination;
    [Test]
    procedure ExecuteToStream_FailureBodyOverTheLimit_RaisesAndRestoresDestination;
  end;

implementation

uses
  System.Classes,
  System.Diagnostics,
  MSGraph.Graph.Http.Transport;

const
  ResponseLimit = 4096;
  OverTheLimit = ResponseLimit + 1;
  WellOverTheLimit = 10 * ResponseLimit;
  StatusOk = 'HTTP/1.1 200 OK';
  StatusNotFound = 'HTTP/1.1 404 Not Found';
  StatusServerError = 'HTTP/1.1 500 Internal Server Error';
  NotFoundCode = 404;
  HeadFormat = '%s'#13#10'Content-Type: application/json'#13#10'%sConnection: close'#13#10#13#10;
  ContentLengthFormat = 'Content-Length: %d'#13#10;
  ChunkedHeader = 'Transfer-Encoding: chunked'#13#10;
  NoExtraHeader = '';
  ChunkHeadFormat = '%x'#13#10;
  ChunkTail = #13#10'0'#13#10#13#10;
  MethodGet = 'GET';
  BodyByte = Ord('a');
  AnnouncedByteCount = 10;
  ExistingContent = 'kept';

{ TNetHttpTransportTests }

procedure TNetHttpTransportTests.Setup;
begin
  FServer    := TLoopbackHttpServer.Create;
  FTransport := TNetHttpTransport.Create(ResponseLimit);
end;

procedure TNetHttpTransportTests.TearDown;
begin
  FTransport := nil;
  FServer.Free;
end;

function TNetHttpTransportTests.GetRequest: TGraphHttpRequest;
begin
  Result        := Default(TGraphHttpRequest);
  Result.Method := MethodGet;
  Result.Url    := FServer.Url;
end;

class function TNetHttpTransportTests.BodyOfLength(const ByteCount: Integer): TBytes;
begin
  SetLength(Result, ByteCount);
  FillChar(Result[0], ByteCount, BodyByte);
end;

class function TNetHttpTransportTests.HeadFor(const StatusLine: string; const ExtraHeader: string): string;
begin
  Result := Format(HeadFormat, [StatusLine, ExtraHeader]);
end;

class function TNetHttpTransportTests.ContentLengthHeader(const ByteCount: Integer): string;
begin
  Result := Format(ContentLengthFormat, [ByteCount]);
end;

class function TNetHttpTransportTests.AsChunkedBody(const Body: TBytes): TBytes;
begin
  const ChunkHead = Format(ChunkHeadFormat, [Length(Body)]);

  Result := TEncoding.ASCII.GetBytes(ChunkHead) + Body + TEncoding.ASCII.GetBytes(ChunkTail);
end;

procedure TNetHttpTransportTests.RespondWithBody(const StatusLine: string; const WithContentLength: Boolean; const Body: TBytes);
begin
  var LengthHeader := NoExtraHeader;
  if WithContentLength then
    LengthHeader := ContentLengthHeader(Length(Body));

  FServer.Respond(HeadFor(StatusLine, LengthHeader), Body);
end;

procedure TNetHttpTransportTests.AssertExecuteRaisesSizeLimit;
begin
  Assert.WillRaise(
    procedure
    begin
      FTransport.Execute(GetRequest);
    end,
    EResponseSizeLimitException);
end;

procedure TNetHttpTransportTests.Create_WithoutLimit_UsesTheDefaultLimit;
begin
  const Transport = TNetHttpTransport.Create;
  try
    Assert.AreEqual<Int64>(DefaultMaxResponseBytes, Transport.MaxResponseBytes);
  finally
    Transport.Free;
  end;
end;

procedure TNetHttpTransportTests.Create_LimitBelowOne_UsesTheDefaultLimit(const MaxResponseBytes: Integer);
begin
  const Transport = TNetHttpTransport.Create(MaxResponseBytes);
  try
    Assert.AreEqual<Int64>(DefaultMaxResponseBytes, Transport.MaxResponseBytes);
  finally
    Transport.Free;
  end;
end;

procedure TNetHttpTransportTests.Create_WithLimit_KeepsThatLimit;
begin
  const Transport = TNetHttpTransport.Create(ResponseLimit);
  try
    Assert.AreEqual<Int64>(ResponseLimit, Transport.MaxResponseBytes);
  finally
    Transport.Free;
  end;
end;

procedure TNetHttpTransportTests.Execute_BodyAsLargeAsTheLimit_ReturnsTheBody(const WithContentLength: Boolean);
begin
  RespondWithBody(StatusOk, WithContentLength, BodyOfLength(ResponseLimit));

  const Response = FTransport.Execute(GetRequest);

  const ContentLength = Length(Response.Content);
  Assert.IsTrue(Response.IsSuccess);
  Assert.AreEqual(ResponseLimit, ContentLength);
end;

procedure TNetHttpTransportTests.Execute_BodyOneByteOverTheLimit_Raises(const WithContentLength: Boolean);
begin
  RespondWithBody(StatusOk, WithContentLength, BodyOfLength(OverTheLimit));

  AssertExecuteRaisesSizeLimit;
end;

procedure TNetHttpTransportTests.Execute_ChunkedBodyOverTheLimit_Raises;
begin
  const ChunkedBody = AsChunkedBody(BodyOfLength(OverTheLimit));
  FServer.Respond(HeadFor(StatusOk, ChunkedHeader), ChunkedBody);

  AssertExecuteRaisesSizeLimit;
end;

procedure TNetHttpTransportTests.Execute_ContentLengthBelowTheBodySent_ReturnsTheAnnouncedBytes;
begin
  const AnnouncedLength = ContentLengthHeader(AnnouncedByteCount);
  FServer.Respond(HeadFor(StatusOk, AnnouncedLength), BodyOfLength(OverTheLimit));

  const Response = FTransport.Execute(GetRequest);

  const ContentLength = Length(Response.Content);
  Assert.AreEqual(AnnouncedByteCount, ContentLength);
end;

procedure TNetHttpTransportTests.Execute_ErrorStatusBodyOverTheLimit_Raises;
begin
  RespondWithBody(StatusServerError, True, BodyOfLength(OverTheLimit));

  AssertExecuteRaisesSizeLimit;
end;

procedure TNetHttpTransportTests.Execute_BodyOverTheLimitOnAnOpenConnection_RaisesBeforeTheResponseEnds;
begin
  FServer.RespondAndKeepOpen(HeadFor(StatusOk, NoExtraHeader), BodyOfLength(OverTheLimit));
  const Stopwatch = TStopwatch.StartNew;

  AssertExecuteRaisesSizeLimit;

  const RaisedWhileOpen = (Stopwatch.ElapsedMilliseconds < TLoopbackHttpServer.MaxOpenMilliseconds);
  Assert.IsTrue(RaisedWhileOpen, 'the limit must end the request while the server still holds the connection open');
end;

procedure TNetHttpTransportTests.ExecuteBinary_BodyAsLargeAsTheLimit_ReturnsTheBytes;
begin
  RespondWithBody(StatusOk, False, BodyOfLength(ResponseLimit));

  const Response = FTransport.ExecuteBinary(GetRequest);

  const ByteCount: Integer = Length(Response.ContentBytes);
  Assert.AreEqual(ResponseLimit, ByteCount);
end;

procedure TNetHttpTransportTests.ExecuteBinary_BodyOneByteOverTheLimit_Raises;
begin
  RespondWithBody(StatusOk, False, BodyOfLength(OverTheLimit));

  Assert.WillRaise(
    procedure
    begin
      FTransport.ExecuteBinary(GetRequest);
    end,
    EResponseSizeLimitException);
end;

procedure TNetHttpTransportTests.ExecuteToStream_BodyOverTheLimit_WritesTheWholeBody;
begin
  RespondWithBody(StatusOk, False, BodyOfLength(WellOverTheLimit));

  const Destination = TMemoryStream.Create;
  try
    const Response = FTransport.ExecuteToStream(GetRequest, Destination);

    Assert.IsTrue(Response.IsSuccess);
    Assert.AreEqual<Int64>(WellOverTheLimit, Destination.Size);
  finally
    Destination.Free;
  end;
end;

procedure TNetHttpTransportTests.ExecuteToStream_FailureStatus_ReturnsTheBodyAndRestoresDestination;
begin
  RespondWithBody(StatusNotFound, True, BodyOfLength(AnnouncedByteCount));

  const Destination = TStringStream.Create(ExistingContent, TEncoding.ASCII);
  try
    Destination.Seek(0, TSeekOrigin.soEnd);

    const Response = FTransport.ExecuteToStream(GetRequest, Destination);

    const BodyLength: Integer = Length(Response.ContentBytes);
    Assert.AreEqual(NotFoundCode, Response.StatusCode);
    Assert.AreEqual(AnnouncedByteCount, BodyLength);
    Assert.AreEqual(ExistingContent, Destination.DataString);
  finally
    Destination.Free;
  end;
end;

procedure TNetHttpTransportTests.ExecuteToStream_FailureBodyOverTheLimit_RaisesAndRestoresDestination;
begin
  RespondWithBody(StatusNotFound, True, BodyOfLength(OverTheLimit));

  const Destination = TStringStream.Create(ExistingContent, TEncoding.ASCII);
  try
    Destination.Seek(0, TSeekOrigin.soEnd);

    Assert.WillRaise(
      procedure
      begin
        FTransport.ExecuteToStream(GetRequest, Destination);
      end,
      EResponseSizeLimitException);

    Assert.AreEqual(ExistingContent, Destination.DataString);
  finally
    Destination.Free;
  end;
end;

end.
