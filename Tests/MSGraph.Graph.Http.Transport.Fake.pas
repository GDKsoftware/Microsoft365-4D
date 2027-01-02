unit MSGraph.Graph.Http.Transport.Fake;

interface

uses
  System.SysUtils,
  System.Classes,
  System.Net.URLClient,
  MSGraph.Graph.Http.Types,
  MSGraph.Graph.Http.Interfaces;

type
  IFakeGraphHttpTransport = interface(IGraphHttpTransport)
    ['{DDE14D52-A795-4C90-A1E4-7F2CCAB873CD}']
    procedure EnqueueResponse(const StatusCode: Integer; const Content: string);
    procedure EnqueueResponseTimes(const StatusCode: Integer; const Content: string; const Times: Integer);
    procedure EnqueueResponseWithHeaders(const StatusCode: Integer; const Content: string;
      const Headers: TArray<TNetHeader>);
    procedure EnqueueBinaryResponse(const StatusCode: Integer; const ContentBytes: TBytes);
    procedure EnqueueTransportFailure(const FailureMessage: string);

    function RequestCount: Integer;
    function RequestAt(const Index: Integer): TGraphHttpRequest;
    function LastRequest: TGraphHttpRequest;
    function HeaderValue(const RequestIndex: Integer; const Name: string): string;
  end;

  TFakeGraphHttpTransport = class(TInterfacedObject, IFakeGraphHttpTransport)
  strict private
    type
      TQueuedResponse = record
      public
        Response: TGraphHttpResponse;
        FailureMessage: string;
        Fails: Boolean;
      end;
  strict private
    // Both grow by doubling, so a test can queue and record thousands of exchanges.
    FRequests: TArray<TGraphHttpRequest>;
    FRequestCount: Integer;
    FResponses: TArray<TQueuedResponse>;
    FResponseCount: Integer;
    FNextResponse: Integer;

    procedure Enqueue(const Response: TGraphHttpResponse);
    procedure EnqueueQueued(const Queued: TQueuedResponse);
    procedure RecordRequest(const Request: TGraphHttpRequest);
    function TakeNextResponse(const Request: TGraphHttpRequest): TGraphHttpResponse;
  public
    procedure EnqueueResponse(const StatusCode: Integer; const Content: string);
    procedure EnqueueResponseTimes(const StatusCode: Integer; const Content: string; const Times: Integer);
    procedure EnqueueResponseWithHeaders(const StatusCode: Integer; const Content: string;
      const Headers: TArray<TNetHeader>);
    procedure EnqueueBinaryResponse(const StatusCode: Integer; const ContentBytes: TBytes);
    procedure EnqueueTransportFailure(const FailureMessage: string);

    function RequestCount: Integer;
    function RequestAt(const Index: Integer): TGraphHttpRequest;
    function LastRequest: TGraphHttpRequest;
    function HeaderValue(const RequestIndex: Integer; const Name: string): string;

    function Execute(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;
    // Writes the bytes of a queued success response to Destination, as the real transport does.
    function ExecuteToStream(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
  end;

implementation

uses
  System.Net.HttpClient;

procedure TFakeGraphHttpTransport.Enqueue(const Response: TGraphHttpResponse);
begin
  var Queued := Default(TQueuedResponse);
  Queued.Response := Response;

  EnqueueQueued(Queued);
end;

procedure TFakeGraphHttpTransport.EnqueueQueued(const Queued: TQueuedResponse);
begin
  const IsFull = (FResponseCount = Length(FResponses));
  if IsFull then
    SetLength(FResponses, 2 * FResponseCount + 1);

  FResponses[FResponseCount] := Queued;
  Inc(FResponseCount);
end;

procedure TFakeGraphHttpTransport.RecordRequest(const Request: TGraphHttpRequest);
begin
  const IsFull = (FRequestCount = Length(FRequests));
  if IsFull then
    SetLength(FRequests, 2 * FRequestCount + 1);

  FRequests[FRequestCount] := Request;
  Inc(FRequestCount);
end;

procedure TFakeGraphHttpTransport.EnqueueResponse(const StatusCode: Integer; const Content: string);
begin
  EnqueueResponseWithHeaders(StatusCode, Content, nil);
end;

procedure TFakeGraphHttpTransport.EnqueueResponseTimes(const StatusCode: Integer; const Content: string; const Times: Integer);
begin
  for var Time := 1 to Times do
  begin
    EnqueueResponse(StatusCode, Content);
  end;
end;

procedure TFakeGraphHttpTransport.EnqueueResponseWithHeaders(const StatusCode: Integer;
  const Content: string; const Headers: TArray<TNetHeader>);
begin
  var Response := Default(TGraphHttpResponse);
  Response.StatusCode := StatusCode;
  Response.Content := Content;
  Response.Headers := Headers;

  Enqueue(Response);
end;

procedure TFakeGraphHttpTransport.EnqueueBinaryResponse(const StatusCode: Integer; const ContentBytes: TBytes);
begin
  var Response := Default(TGraphHttpResponse);
  Response.StatusCode := StatusCode;
  Response.ContentBytes := ContentBytes;

  Enqueue(Response);
end;

procedure TFakeGraphHttpTransport.EnqueueTransportFailure(const FailureMessage: string);
begin
  var Queued := Default(TQueuedResponse);
  Queued.FailureMessage := FailureMessage;
  Queued.Fails := True;

  EnqueueQueued(Queued);
end;

function TFakeGraphHttpTransport.RequestCount: Integer;
begin
  Result := FRequestCount;
end;

function TFakeGraphHttpTransport.RequestAt(const Index: Integer): TGraphHttpRequest;
begin
  if (Index < 0) or (Index >= FRequestCount) then
    raise ERangeError.CreateFmt('Fake transport: no request at index %d (%d recorded)',
      [Index, FRequestCount]);

  Result := FRequests[Index];
end;

function TFakeGraphHttpTransport.LastRequest: TGraphHttpRequest;
begin
  Result := RequestAt(FRequestCount - 1);
end;

function TFakeGraphHttpTransport.HeaderValue(const RequestIndex: Integer; const Name: string): string;
begin
  Result := '';
  for var Header in RequestAt(RequestIndex).Headers do
  begin
    if SameText(Header.Name, Name) then
    begin
      Result := Header.Value;
      Exit;
    end;
  end;
end;

function TFakeGraphHttpTransport.TakeNextResponse(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  RecordRequest(Request);

  if FNextResponse >= FResponseCount then
    raise Exception.CreateFmt('Fake transport: unexpected %s %s (no response queued)',
      [Request.Method, Request.Url]);

  const Queued = FResponses[FNextResponse];
  Inc(FNextResponse);

  if Queued.Fails then
    raise ENetHTTPClientException.Create(Queued.FailureMessage);

  Result := Queued.Response;
end;

function TFakeGraphHttpTransport.Execute(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TakeNextResponse(Request);
end;

function TFakeGraphHttpTransport.ExecuteBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TakeNextResponse(Request);
end;

function TFakeGraphHttpTransport.ExecuteToStream(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
begin
  Result := TakeNextResponse(Request);

  if not Result.IsSuccess then
    Exit;

  const BodyLength = Length(Result.ContentBytes);
  const HasBody = (BodyLength > 0);
  if HasBody then
    Destination.WriteBuffer(Result.ContentBytes, BodyLength);

  Result.ContentBytes := nil;
end;

end.
