unit MSGraph.Graph.Http.Transport;

interface

uses
  System.SysUtils,
  System.Classes,
  System.Net.HttpClient,
  MSGraph.Graph.Http.Types,
  MSGraph.Graph.Http.Interfaces,
  MSGraph.Graph.Http.ResponseBuffer;

type
  TNetHttpTransport = class(TInterfacedObject, IGraphHttpTransport)
  strict private
    FMaxResponseBytes: Int64;

    function CreateHttpClient: THTTPClient;
    function ExecuteOnce(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteBinaryOnce(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteToStreamOnce(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
    function Receive(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TGraphResponseBuffer): IHTTPResponse;
    function Send(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
    function SendPost(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
    function SendPatch(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
    function SendPut(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
    function BuildResponse(const Source: IHTTPResponse): TGraphHttpResponse;
    function TakeBodyBack(const Destination: TStream; const StartSize: Int64): TBytes;

  public
    constructor Create; overload;
    // A response held in memory may be MaxResponseBytes long; a value below 1 means DefaultMaxResponseBytes.
    constructor Create(const MaxResponseBytes: Int64); overload;

    // All three follow redirects themselves: the Authorization header goes only to
    // the scheme, host and port of the request, see TGraphRedirect.
    // Execute and ExecuteBinary raise EResponseSizeLimitException as soon as the body
    // received is larger than MaxResponseBytes, whatever the Content-Length header says.
    function Execute(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteToStream(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;

    property MaxResponseBytes: Int64 read FMaxResponseBytes;
  end;

implementation

uses
  System.Net.URLClient,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http.Redirect.Follower;

const
  MethodGet = 'GET';
  MethodPost = 'POST';
  MethodPatch = 'PATCH';
  MethodPut = 'PUT';
  MethodDelete = 'DELETE';
  UploadConnectionTimeout = 60000;
  UploadResponseTimeout = 120000;

{ TNetHttpTransport }

constructor TNetHttpTransport.Create;
begin
  Create(DefaultMaxResponseBytes);
end;

constructor TNetHttpTransport.Create(const MaxResponseBytes: Int64);
begin
  inherited Create;

  FMaxResponseBytes := MaxResponseBytes;

  const UsesDefaultLimit = (MaxResponseBytes < 1);
  if UsesDefaultLimit then
    FMaxResponseBytes := DefaultMaxResponseBytes;
end;

function TNetHttpTransport.Execute(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TGraphRedirectFollower.Follow(Request, ExecuteOnce);
end;

function TNetHttpTransport.ExecuteBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TGraphRedirectFollower.Follow(Request, ExecuteBinaryOnce);
end;

function TNetHttpTransport.ExecuteToStream(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
begin
  Result := TGraphRedirectFollower.Follow(Request,
    function(const Current: TGraphHttpRequest): TGraphHttpResponse
    begin
      Result := ExecuteToStreamOnce(Current, Destination);
    end);
end;

function TNetHttpTransport.CreateHttpClient: THTTPClient;
begin
  Result := THTTPClient.Create;
  Result.HandleRedirects := False;
end;

function TNetHttpTransport.ExecuteOnce(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  const HttpClient = CreateHttpClient;
  try
    const Body = TGraphResponseBuffer.Create(FMaxResponseBytes);
    try
      const Response = Receive(HttpClient, Request, Body);

      Result := BuildResponse(Response);
      Result.Content := Response.ContentAsString(TEncoding.UTF8);
    finally
      Body.Free;
    end;
  finally
    HttpClient.Free;
  end;
end;

function TNetHttpTransport.ExecuteBinaryOnce(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  var GetRequest := Request;
  GetRequest.Method := MethodGet;

  const HttpClient = CreateHttpClient;
  try
    const Body = TGraphResponseBuffer.Create(FMaxResponseBytes);
    try
      const Response = Receive(HttpClient, GetRequest, Body);

      Result := BuildResponse(Response);
      Result.ContentBytes := Body.ToBytes;
    finally
      Body.Free;
    end;
  finally
    HttpClient.Free;
  end;
end;

function TNetHttpTransport.ExecuteToStreamOnce(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
begin
  const StartSize = Destination.Size;

  const HttpClient = CreateHttpClient;
  try
    const Response = HttpClient.Get(Request.Url, Destination, Request.Headers);

    Result := BuildResponse(Response);
  finally
    HttpClient.Free;
  end;

  if not Result.IsSuccess then
    Result.ContentBytes := TakeBodyBack(Destination, StartSize);
end;

function TNetHttpTransport.TakeBodyBack(const Destination: TStream; const StartSize: Int64): TBytes;
begin
  Result := nil;

  const BodySize = Destination.Size - StartSize;
  const HasBody = (BodySize > 0);
  if not HasBody then
    Exit;

  const Body = TGraphResponseBuffer.Create(FMaxResponseBytes);
  try
    Destination.Position := StartSize;
    try
      Body.CopyFrom(Destination, BodySize);
    finally
      Destination.Size := StartSize;
    end;

    Result := Body.ToBytes;
  finally
    Body.Free;
  end;
end;

function TNetHttpTransport.Receive(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TGraphResponseBuffer): IHTTPResponse;
begin
  try
    Result := Send(HttpClient, Request, Body);
  except
    // The HTTP client can report the write that Body refused as a transport error of its own.
    on E: ENetException do
    begin
      Body.GuardLimit;
      raise;
    end;
  end;

  Body.GuardLimit;
end;

function TNetHttpTransport.Send(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
begin
  if Request.Method = MethodGet then
    Result := HttpClient.Get(Request.Url, Body, Request.Headers)
  else if Request.Method = MethodPost then
    Result := SendPost(HttpClient, Request, Body)
  else if Request.Method = MethodPatch then
    Result := SendPatch(HttpClient, Request, Body)
  else if Request.Method = MethodPut then
    Result := SendPut(HttpClient, Request, Body)
  else if Request.Method = MethodDelete then
    Result := HttpClient.Delete(Request.Url, Body, Request.Headers)
  else
    raise EGraphApiException.CreateFmt('Unsupported HTTP method: %s', [Request.Method]);
end;

function TNetHttpTransport.SendPost(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
begin
  var Content: TStringStream := nil;
  if not Request.Body.IsEmpty then
    Content := TStringStream.Create(Request.Body, TEncoding.UTF8);
  try
    Result := HttpClient.Post(Request.Url, Content, Body, Request.Headers);
  finally
    Content.Free;
  end;
end;

function TNetHttpTransport.SendPatch(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
begin
  var Content := TStringStream.Create(Request.Body, TEncoding.UTF8);
  try
    Result := HttpClient.Patch(Request.Url, Content, Body, Request.Headers);
  finally
    Content.Free;
  end;
end;

function TNetHttpTransport.SendPut(const HttpClient: THTTPClient; const Request: TGraphHttpRequest; const Body: TStream): IHTTPResponse;
begin
  HttpClient.ConnectionTimeout := UploadConnectionTimeout;
  HttpClient.ResponseTimeout   := UploadResponseTimeout;

  var Content := TBytesStream.Create(Request.BodyBytes);
  try
    Result := HttpClient.Put(Request.Url, Content, Body, Request.Headers);
  finally
    Content.Free;
  end;
end;

function TNetHttpTransport.BuildResponse(const Source: IHTTPResponse): TGraphHttpResponse;
begin
  Result := Default(TGraphHttpResponse);

  Result.StatusCode := Source.StatusCode;
  Result.Headers    := Source.Headers;
end;

end.
