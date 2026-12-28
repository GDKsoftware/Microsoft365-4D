unit MSGraph.Graph.Http.Redirect.Follower.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.Graph.Http.Types,
  MSGraph.Graph.Http.Transport.Fake;

type
  [TestFixture]
  TGraphRedirectFollowerTests = class
  strict private
    FFake: IFakeGraphHttpTransport;

    procedure EnqueueRedirect(const StatusCode: Integer; const Location: string);
    function NewRequest(const Method: string; const Url: string): TGraphHttpRequest;
    function Follow(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function FollowBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure Follow_NoRedirect_SendsOneRequest;
    [Test]
    procedure Follow_RedirectToSameHost_KeepsAuthorization;
    [Test]
    procedure Follow_RedirectToOtherHost_ContinuesWithoutAuthorization;
    [Test]
    procedure Follow_RedirectToOtherPort_ContinuesWithoutAuthorization;
    [Test]
    procedure Follow_RelativeLocation_StaysOnTheHostWithAuthorization;
    [Test]
    procedure Follow_RedirectFromHttpsToHttp_RaisesWithoutSecondRequest;
    [Test]
    procedure Follow_AsManyRedirectsAsTheLimit_ReturnsTheLastResponse;
    [Test]
    procedure Follow_OneRedirectMoreThanTheLimit_Raises;
    [Test]
    procedure Follow_OtherHostThenBackToOriginalHost_CarriesAuthorizationOnlyThere;
    [Test]
    procedure Follow_PostAnsweredWithFound_ContinuesAsGetWithoutBody;
    [Test]
    procedure Follow_PostAnsweredWithTemporaryRedirect_RepeatsThePost;
    [Test]
    procedure Follow_RedirectStatusWithoutLocation_IsReturnedAsItIs;
    [Test]
    procedure Follow_BinaryRedirectToOtherHost_ReturnsTheBytesWithoutSendingAuthorization;
  end;

implementation

uses
  System.SysUtils,
  System.Net.URLClient,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http.Redirect.Follower;

const
  GraphUrl = 'https://graph.example/v1.0/items/7/content';
  SameHostUrl = 'https://graph.example/v1.0/items/8/content';
  OtherHostUrl = 'https://files.example/d/1';
  OtherPortUrl = 'https://graph.example:8443/d/1';
  PlainHttpUrl = 'http://graph.example/v1.0/items/7/content';
  RelativeLocation = 'content2';
  RelativeTargetUrl = 'https://graph.example/v1.0/items/7/content2';
  HeaderAuthorization = 'Authorization';
  HeaderLocation = 'Location';
  BearerValue = 'Bearer token-1';
  MethodGet = 'GET';
  MethodPost = 'POST';
  RequestBody = '{"a":1}';
  FinalContent = 'content';
  NoContent = '';
  StatusOk = 200;
  StatusFound = 302;
  StatusTemporaryRedirect = 307;
  OneRequest = 1;
  TwoRequests = 2;
  ThreeRequests = 3;

{ TGraphRedirectFollowerTests }

procedure TGraphRedirectFollowerTests.Setup;
begin
  FFake := TFakeGraphHttpTransport.Create;
end;

procedure TGraphRedirectFollowerTests.TearDown;
begin
  FFake := nil;
end;

procedure TGraphRedirectFollowerTests.EnqueueRedirect(const StatusCode: Integer; const Location: string);
begin
  FFake.EnqueueResponseWithHeaders(StatusCode, NoContent, [TNetHeader.Create(HeaderLocation, Location)]);
end;

function TGraphRedirectFollowerTests.NewRequest(const Method: string; const Url: string): TGraphHttpRequest;
begin
  Result := Default(TGraphHttpRequest);
  Result.Method  := Method;
  Result.Url     := Url;
  Result.Headers := [TNetHeader.Create(HeaderAuthorization, BearerValue)];
end;

function TGraphRedirectFollowerTests.Follow(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TGraphRedirectFollower.Follow(Request,
    function(const Hop: TGraphHttpRequest): TGraphHttpResponse
    begin
      Result := FFake.Execute(Hop);
    end);
end;

function TGraphRedirectFollowerTests.FollowBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;
begin
  Result := TGraphRedirectFollower.Follow(Request,
    function(const Hop: TGraphHttpRequest): TGraphHttpResponse
    begin
      Result := FFake.ExecuteBinary(Hop);
    end);
end;

procedure TGraphRedirectFollowerTests.Follow_NoRedirect_SendsOneRequest;
begin
  FFake.EnqueueResponse(StatusOk, FinalContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(FinalContent, Response.Content);
  Assert.AreEqual(OneRequest, FFake.RequestCount);
  Assert.AreEqual(BearerValue, FFake.HeaderValue(0, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RedirectToSameHost_KeepsAuthorization;
begin
  EnqueueRedirect(StatusFound, SameHostUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(FinalContent, Response.Content);
  Assert.AreEqual(SameHostUrl, FFake.LastRequest.Url);
  Assert.AreEqual(BearerValue, FFake.HeaderValue(1, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RedirectToOtherHost_ContinuesWithoutAuthorization;
begin
  EnqueueRedirect(StatusFound, OtherHostUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(FinalContent, Response.Content);
  Assert.AreEqual(OtherHostUrl, FFake.LastRequest.Url);
  Assert.AreEqual(BearerValue, FFake.HeaderValue(0, HeaderAuthorization));
  Assert.IsEmpty(FFake.HeaderValue(1, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RedirectToOtherPort_ContinuesWithoutAuthorization;
begin
  EnqueueRedirect(StatusFound, OtherPortUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(FinalContent, Response.Content);
  Assert.IsEmpty(FFake.HeaderValue(1, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RelativeLocation_StaysOnTheHostWithAuthorization;
begin
  EnqueueRedirect(StatusFound, RelativeLocation);
  FFake.EnqueueResponse(StatusOk, FinalContent);

  Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(RelativeTargetUrl, FFake.LastRequest.Url);
  Assert.AreEqual(BearerValue, FFake.HeaderValue(1, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RedirectFromHttpsToHttp_RaisesWithoutSecondRequest;
begin
  EnqueueRedirect(StatusFound, PlainHttpUrl);

  Assert.WillRaise(
    procedure
    begin
      Follow(NewRequest(MethodGet, GraphUrl));
    end,
    EGraphApiException);

  Assert.AreEqual(OneRequest, FFake.RequestCount);
end;

procedure TGraphRedirectFollowerTests.Follow_AsManyRedirectsAsTheLimit_ReturnsTheLastResponse;
begin
  for var Hop := 1 to TGraphRedirectFollower.MaxRedirects do
  begin
    EnqueueRedirect(StatusFound, SameHostUrl);
  end;
  FFake.EnqueueResponse(StatusOk, FinalContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(FinalContent, Response.Content);
  Assert.AreEqual(TGraphRedirectFollower.MaxRedirects + 1, FFake.RequestCount);
end;

procedure TGraphRedirectFollowerTests.Follow_OneRedirectMoreThanTheLimit_Raises;
begin
  for var Hop := 0 to TGraphRedirectFollower.MaxRedirects do
  begin
    EnqueueRedirect(StatusFound, SameHostUrl);
  end;

  Assert.WillRaise(
    procedure
    begin
      Follow(NewRequest(MethodGet, GraphUrl));
    end,
    EGraphApiException);

  Assert.AreEqual(TGraphRedirectFollower.MaxRedirects + 1, FFake.RequestCount);
end;

procedure TGraphRedirectFollowerTests.Follow_OtherHostThenBackToOriginalHost_CarriesAuthorizationOnlyThere;
begin
  EnqueueRedirect(StatusFound, OtherHostUrl);
  EnqueueRedirect(StatusFound, SameHostUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);

  Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(ThreeRequests, FFake.RequestCount);
  Assert.IsEmpty(FFake.HeaderValue(1, HeaderAuthorization));
  Assert.AreEqual(BearerValue, FFake.HeaderValue(2, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_PostAnsweredWithFound_ContinuesAsGetWithoutBody;
begin
  EnqueueRedirect(StatusFound, SameHostUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);
  var Request := NewRequest(MethodPost, GraphUrl);
  Request.Body := RequestBody;

  Follow(Request);

  Assert.AreEqual(MethodGet, FFake.LastRequest.Method);
  Assert.IsEmpty(FFake.LastRequest.Body);
end;

procedure TGraphRedirectFollowerTests.Follow_PostAnsweredWithTemporaryRedirect_RepeatsThePost;
begin
  EnqueueRedirect(StatusTemporaryRedirect, OtherHostUrl);
  FFake.EnqueueResponse(StatusOk, FinalContent);
  var Request := NewRequest(MethodPost, GraphUrl);
  Request.Body := RequestBody;

  Follow(Request);

  Assert.AreEqual(MethodPost, FFake.LastRequest.Method);
  Assert.AreEqual(RequestBody, FFake.LastRequest.Body);
  Assert.IsEmpty(FFake.HeaderValue(1, HeaderAuthorization));
end;

procedure TGraphRedirectFollowerTests.Follow_RedirectStatusWithoutLocation_IsReturnedAsItIs;
begin
  FFake.EnqueueResponse(StatusFound, NoContent);

  const Response = Follow(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual(StatusFound, Response.StatusCode);
  Assert.AreEqual(OneRequest, FFake.RequestCount);
end;

procedure TGraphRedirectFollowerTests.Follow_BinaryRedirectToOtherHost_ReturnsTheBytesWithoutSendingAuthorization;
begin
  EnqueueRedirect(StatusFound, OtherHostUrl);
  FFake.EnqueueBinaryResponse(StatusOk, [1, 2, 3]);

  const Response = FollowBinary(NewRequest(MethodGet, GraphUrl));

  Assert.AreEqual<NativeInt>(3, Length(Response.ContentBytes));
  Assert.AreEqual(TwoRequests, FFake.RequestCount);
  Assert.IsEmpty(FFake.HeaderValue(1, HeaderAuthorization));
end;

end.
