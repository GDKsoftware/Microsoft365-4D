unit Microsoft365Demo.CallbackServer;

interface

uses
  System.SysUtils,
  System.Classes,
  System.SyncObjs,
  IdHTTPServer,
  IdContext,
  IdCustomHTTPServer,
  Microsoft365Demo.CallbackQuery;

type
  TCallbackServer = class
  strict private
    FHttpServer: TIdHTTPServer;
    FPort: Integer;
    FExpectedState: string;
    FCallbackEvent: TEvent;
    FQuery: TCallbackQuery;

    const
      LoopbackAddress = '127.0.0.1';
      CallbackPath = '/oauth/callback';
      HtmlContentType = 'text/html; charset=utf-8';
      HttpOk = 200;
      HttpBadRequest = 400;
      HttpNotFound = 404;

    procedure ListenOnLoopbackOnly;
    procedure HandleRequest(AContext: TIdContext;
      ARequestInfo: TIdHTTPRequestInfo;
      AResponseInfo: TIdHTTPResponseInfo);
  public
    // The server listens on the loopback address only and accepts the one
    // redirect that carries ExpectedState; every other request gets an error
    // status and leaves WaitForCallback waiting.
    constructor Create(const Port: Integer; const ExpectedState: string);
    destructor Destroy; override;

    procedure Start;
    procedure Stop;
    function WaitForCallback(const TimeoutMs: Cardinal = 120000): Boolean;

    property Code: string read FQuery.Code;
    property State: string read FQuery.State;
    property Error: string read FQuery.Error;
    property Port: Integer read FPort;
  end;

implementation

uses
  IdSocketHandle,
  Microsoft365Demo.CallbackPage;

{ TCallbackServer }

constructor TCallbackServer.Create(const Port: Integer; const ExpectedState: string);
begin
  inherited Create;
  FPort := Port;
  FExpectedState := ExpectedState;
  FCallbackEvent := TEvent.Create(nil, True, False, '');
  FHttpServer := TIdHTTPServer.Create(nil);
  FHttpServer.OnCommandGet := HandleRequest;
  ListenOnLoopbackOnly;
end;

destructor TCallbackServer.Destroy;
begin
  if FHttpServer.Active then
    FHttpServer.Active := False;
  FHttpServer.Free;
  FCallbackEvent.Free;
  inherited;
end;

procedure TCallbackServer.ListenOnLoopbackOnly;
begin
  FHttpServer.Bindings.Clear;

  const Binding = FHttpServer.Bindings.Add;
  Binding.IP   := LoopbackAddress;
  Binding.Port := FPort;
end;

procedure TCallbackServer.Start;
begin
  FCallbackEvent.ResetEvent;
  FQuery := Default(TCallbackQuery);
  FHttpServer.Active := True;
end;

procedure TCallbackServer.Stop;
begin
  if FHttpServer.Active then
    FHttpServer.Active := False;
end;

function TCallbackServer.WaitForCallback(const TimeoutMs: Cardinal): Boolean;
begin
  Result := (FCallbackEvent.WaitFor(TimeoutMs) = wrSignaled);
end;

procedure TCallbackServer.HandleRequest(AContext: TIdContext;
  ARequestInfo: TIdHTTPRequestInfo;
  AResponseInfo: TIdHTTPResponseInfo);
begin
  const IsCallbackPath = (ARequestInfo.Document = CallbackPath);
  if not IsCallbackPath then
  begin
    AResponseInfo.ResponseNo := HttpNotFound;
    AResponseInfo.ContentText := 'Not found';
    Exit;
  end;

  const Query = TCallbackQuery.FromParams(ARequestInfo.Params);
  if not Query.BelongsTo(FExpectedState) then
  begin
    AResponseInfo.ResponseNo := HttpBadRequest;
    AResponseInfo.ContentText := 'This request does not belong to the running sign-in.';
    Exit;
  end;

  AResponseInfo.ResponseNo := HttpOk;
  AResponseInfo.ContentType := HtmlContentType;
  if Query.HasError then
    AResponseInfo.ContentText := TCallbackPage.Failure(Query.Error, Query.ErrorDescription)
  else
    AResponseInfo.ContentText := TCallbackPage.Success;

  FQuery := Query;
  FCallbackEvent.SetEvent;
end;

end.
