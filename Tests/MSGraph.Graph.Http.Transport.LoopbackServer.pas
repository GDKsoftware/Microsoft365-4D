unit MSGraph.Graph.Http.Transport.LoopbackServer;

interface

uses
  System.SysUtils,
  System.SyncObjs,
  IdContext,
  IdTCPServer;

type
  // Answers every request on the loopback address with the bytes it was given, as they are:
  // status line, headers and body. That allows a response without a Content-Length header,
  // or with one that differs from the body.
  TLoopbackHttpServer = class
  strict private
    FServer: TIdTCPServer;
    FResponse: TBytes;
    FKeepsConnectionOpen: Boolean;
    FConnectionRelease: TEvent;

    const
      LoopbackAddress = '127.0.0.1';
      AnyFreePort = 0;
      UrlFormat = 'http://%s:%d/';
      ContentLengthPrefix = 'Content-Length:';

    class function ReadContentLength(const HeaderLine: string): Integer; static;

    procedure Serve(Context: TIdContext);

  public
    const
      MaxOpenMilliseconds = 10000;

    constructor Create;
    destructor Destroy; override;

    procedure Respond(const Head: string; const Body: TBytes);
    // Sends the response and leaves the connection open for MaxOpenMilliseconds, or until the server is freed.
    procedure RespondAndKeepOpen(const Head: string; const Body: TBytes);

    function Url: string;
  end;

implementation

uses
  IdGlobal;

{ TLoopbackHttpServer }

class function TLoopbackHttpServer.ReadContentLength(const HeaderLine: string): Integer;
begin
  const PrefixLength = Length(ContentLengthPrefix);
  const HeaderValue = HeaderLine.Substring(PrefixLength);
  const ByteCount = HeaderValue.Trim;

  Result := StrToInt(ByteCount);
end;

constructor TLoopbackHttpServer.Create;
begin
  inherited Create;

  FConnectionRelease := TEvent.Create(nil, True, False, '');

  FServer := TIdTCPServer.Create(nil);
  FServer.OnExecute := Serve;

  const Binding = FServer.Bindings.Add;
  Binding.IP   := LoopbackAddress;
  Binding.Port := AnyFreePort;

  FServer.Active := True;
end;

destructor TLoopbackHttpServer.Destroy;
begin
  FConnectionRelease.SetEvent;
  FServer.Free;
  FConnectionRelease.Free;

  inherited;
end;

procedure TLoopbackHttpServer.Respond(const Head: string; const Body: TBytes);
begin
  FResponse := TEncoding.ASCII.GetBytes(Head) + Body;
end;

procedure TLoopbackHttpServer.RespondAndKeepOpen(const Head: string; const Body: TBytes);
begin
  Respond(Head, Body);

  FKeepsConnectionOpen := True;
end;

function TLoopbackHttpServer.Url: string;
begin
  const Binding = FServer.Bindings[0];

  Result := Format(UrlFormat, [LoopbackAddress, Binding.Port]);
end;

procedure TLoopbackHttpServer.Serve(Context: TIdContext);
begin
  const Handler = Context.Connection.IOHandler;

  var RequestBodyLength := 0;
  var RequestLine: string;
  repeat
    RequestLine := Handler.ReadLn;

    const IsContentLength = RequestLine.StartsWith(ContentLengthPrefix, True);
    if IsContentLength then
      RequestBodyLength := ReadContentLength(RequestLine);
  until RequestLine.IsEmpty;

  // A connection closed with request bytes unread can be reset before the client has the response.
  Handler.Discard(RequestBodyLength);

  Handler.Write(TIdBytes(FResponse));

  if FKeepsConnectionOpen then
    FConnectionRelease.WaitFor(MaxOpenMilliseconds);

  Context.Connection.Disconnect;
end;

end.
