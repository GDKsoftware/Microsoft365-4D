unit MSGraph.Graph.Http.Redirect.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.Graph.Http.Types;

type
  [TestFixture]
  TGraphRedirectTests = class
  strict private
    function NewRequest(const Method: string; const Url: string): TGraphHttpRequest;
    function NewRedirect(const StatusCode: Integer; const Location: string): TGraphHttpResponse;
    function HeaderOf(const Request: TGraphHttpRequest; const Name: string): string;

  public
    [Test]
    [TestCase('SameAddress', 'https://graph.example/v1.0/me,True')]
    [TestCase('OtherPathAndQuery', 'https://graph.example/other?x=1,True')]
    [TestCase('HostInOtherCase', 'https://GRAPH.Example/v1.0/me,True')]
    [TestCase('SchemeInOtherCase', 'HTTPS://graph.example/v1.0/me,True')]
    [TestCase('DefaultPortWritten', 'https://graph.example:443/v1.0/me,True')]
    [TestCase('SpaceInQuery', 'https://graph.example/me?$filter=a eq b,True')]
    [TestCase('BackslashInPath', 'https://graph.example/a\b,True')]
    [TestCase('OtherHost', 'https://files.example/v1.0/me,False')]
    [TestCase('Subdomain', 'https://cdn.graph.example/v1.0/me,False')]
    [TestCase('HostWithOriginalAsPrefix', 'https://graph.example.files.example/me,False')]
    [TestCase('OriginalAsUserInfo', 'https://graph.example@files.example/me,False')]
    [TestCase('OriginalBeforeBackslash', 'https://graph.example\@files.example/me,False')]
    [TestCase('OtherPort', 'https://graph.example:8443/v1.0/me,False')]
    [TestCase('PortThatIsNoNumber', 'https://graph.example:44x/v1.0/me,False')]
    [TestCase('OtherScheme', 'http://graph.example/v1.0/me,False')]
    [TestCase('HttpOnHttpsPort', 'http://graph.example:443/v1.0/me,False')]
    [TestCase('SpaceInHost', 'https://graph.example /me,False')]
    [TestCase('NoHost', 'https:///me,False')]
    [TestCase('NoAddress', ',False')]
    procedure MayCarryAuthorization_Target_ComparesSchemeHostAndPort(const TargetUrl: string; const Expected: Boolean);
    [Test]
    procedure MayCarryAuthorization_BracketedHostWithPort_ComparesHostAndPort;
    [Test]
    procedure MayCarryAuthorization_UnreadableOriginal_IsFalse;

    [Test]
    [TestCase('Absolute', 'https://files.example/d/1,https://files.example/d/1')]
    [TestCase('RootedPath', '/v1.0/other?x=1,https://graph.example/v1.0/other?x=1')]
    [TestCase('RelativePath', 'content2,https://graph.example/v1.0/items/content2')]
    [TestCase('QueryOnly', '?page=2,https://graph.example/v1.0/items/7?page=2')]
    [TestCase('OtherHostOnSameScheme', '//files.example/d/1,https://files.example/d/1')]
    [TestCase('Fragment', '/v1.0/other#part,https://graph.example/v1.0/other')]
    [TestCase('SurroundingSpaces', ' /v1.0/other ,https://graph.example/v1.0/other')]
    procedure ResolveTarget_Location_GivesTheAbsoluteAddress(const Location, Expected: string);
    [Test]
    procedure ResolveTarget_RelativePathFromAddressWithoutPath_StartsAtTheRoot;
    [Test]
    [TestCase('Http', 'http://graph.example/v1.0/me')]
    [TestCase('HttpOnOtherHost', 'http://files.example/d/1')]
    [TestCase('File', 'file:///c:/x')]
    [TestCase('Ftp', 'ftp://files.example/x')]
    [TestCase('Script', 'javascript:alert(1)')]
    [TestCase('NoHost', 'https:///x')]
    [TestCase('BackslashInHost', 'https://graph.example\@files.example/x')]
    procedure ResolveTarget_FromHttpsToUnusableAddress_Raises(const Location: string);
    [Test]
    procedure ResolveTarget_FromHttpToHttps_IsAccepted;
    [Test]
    procedure ResolveTarget_FromHttpToHttp_IsAccepted;

    [Test]
    [TestCase('MovedPermanently', '301,True')]
    [TestCase('Found', '302,True')]
    [TestCase('SeeOther', '303,True')]
    [TestCase('TemporaryRedirect', '307,True')]
    [TestCase('PermanentRedirect', '308,True')]
    [TestCase('Ok', '200,False')]
    [TestCase('MultipleChoices', '300,False')]
    [TestCase('NotModified', '304,False')]
    [TestCase('NotFound', '404,False')]
    procedure IsRedirect_StatusWithLocation_TellsRedirectStatuses(const StatusCode: Integer; const Expected: Boolean);
    [Test]
    procedure IsRedirect_FoundWithoutLocation_IsFalse;

    [Test]
    [TestCase('PostFound', 'POST,302,GET')]
    [TestCase('PostMovedPermanently', 'POST,301,GET')]
    [TestCase('PostSeeOther', 'POST,303,GET')]
    [TestCase('PutSeeOther', 'PUT,303,GET')]
    [TestCase('PostTemporaryRedirect', 'POST,307,POST')]
    [TestCase('PostPermanentRedirect', 'POST,308,POST')]
    [TestCase('PutFound', 'PUT,302,PUT')]
    [TestCase('DeleteFound', 'DELETE,302,DELETE')]
    [TestCase('GetFound', 'GET,302,GET')]
    procedure NextRequest_MethodAndStatus_GivesTheNextMethod(const Method: string; const StatusCode: Integer; const ExpectedMethod: string);
    [Test]
    procedure NextRequest_PostThatContinuesAsGet_HasNoBody;
    [Test]
    procedure NextRequest_PostThatStaysPost_KeepsItsBody;
    [Test]
    procedure NextRequest_OtherHost_DropsAuthorizationAndKeepsOtherHeaders;
    [Test]
    procedure NextRequest_SameOrigin_KeepsAuthorization;
    [Test]
    procedure NextRequest_BackOnOriginalHostAfterOtherHost_CarriesAuthorizationAgain;
    [Test]
    procedure NextRequest_AuthorizationHeaderInOtherCase_IsDroppedForOtherHost;
  end;

implementation

uses
  System.SysUtils,
  System.Net.URLClient,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http.Redirect;

const
  OriginalUrl = 'https://graph.example/v1.0/me';
  CurrentUrl = 'https://graph.example/v1.0/items/7?expand=x';
  OtherHostUrl = 'https://files.example/d/1';
  PlainHttpUrl = 'http://127.0.0.1:8080/start';
  HeaderAuthorization = 'Authorization';
  HeaderAccept = 'Accept';
  HeaderLocation = 'Location';
  BearerValue = 'Bearer token-1';
  AcceptValue = 'application/json';
  MethodGet = 'GET';
  MethodPost = 'POST';
  RequestBody = '{"a":1}';
  StatusFound = 302;
  StatusTemporaryRedirect = 307;

{ TGraphRedirectTests }

function TGraphRedirectTests.NewRequest(const Method: string; const Url: string): TGraphHttpRequest;
begin
  Result := Default(TGraphHttpRequest);
  Result.Method  := Method;
  Result.Url     := Url;
  Result.Body    := RequestBody;
  Result.Headers := [TNetHeader.Create(HeaderAuthorization, BearerValue), TNetHeader.Create(HeaderAccept, AcceptValue)];
end;

function TGraphRedirectTests.NewRedirect(const StatusCode: Integer; const Location: string): TGraphHttpResponse;
begin
  Result := Default(TGraphHttpResponse);
  Result.StatusCode := StatusCode;
  Result.Headers    := [TNetHeader.Create(HeaderLocation, Location)];
end;

function TGraphRedirectTests.HeaderOf(const Request: TGraphHttpRequest; const Name: string): string;
begin
  Result := '';
  for var Header in Request.Headers do
  begin
    if SameText(Header.Name, Name) then
      Result := Header.Value;
  end;
end;

procedure TGraphRedirectTests.MayCarryAuthorization_Target_ComparesSchemeHostAndPort(const TargetUrl: string; const Expected: Boolean);
begin
  const MayCarry = TGraphRedirect.MayCarryAuthorization(OriginalUrl, TargetUrl);

  Assert.AreEqual(Expected, MayCarry);
end;

procedure TGraphRedirectTests.MayCarryAuthorization_BracketedHostWithPort_ComparesHostAndPort;
begin
  const SamePort = TGraphRedirect.MayCarryAuthorization('http://[::1]:8080/a', 'http://[::1]:8080/b');
  const OtherPort = TGraphRedirect.MayCarryAuthorization('http://[::1]:8080/a', 'http://[::1]:8081/b');

  Assert.IsTrue(SamePort);
  Assert.IsFalse(OtherPort);
end;

procedure TGraphRedirectTests.MayCarryAuthorization_UnreadableOriginal_IsFalse;
begin
  const MayCarry = TGraphRedirect.MayCarryAuthorization('graph.example/v1.0/me', 'graph.example/v1.0/me');

  Assert.IsFalse(MayCarry);
end;

procedure TGraphRedirectTests.ResolveTarget_Location_GivesTheAbsoluteAddress(const Location, Expected: string);
begin
  const Target = TGraphRedirect.ResolveTarget(CurrentUrl, Location);

  Assert.AreEqual(Expected, Target);
end;

procedure TGraphRedirectTests.ResolveTarget_RelativePathFromAddressWithoutPath_StartsAtTheRoot;
begin
  const Target = TGraphRedirect.ResolveTarget('https://graph.example', 'content');

  Assert.AreEqual('https://graph.example/content', Target);
end;

procedure TGraphRedirectTests.ResolveTarget_FromHttpsToUnusableAddress_Raises(const Location: string);
begin
  Assert.WillRaise(
    procedure
    begin
      TGraphRedirect.ResolveTarget(CurrentUrl, Location);
    end,
    EGraphApiException);
end;

procedure TGraphRedirectTests.ResolveTarget_FromHttpToHttps_IsAccepted;
begin
  const Target = TGraphRedirect.ResolveTarget(PlainHttpUrl, OtherHostUrl);

  Assert.AreEqual(OtherHostUrl, Target);
end;

procedure TGraphRedirectTests.ResolveTarget_FromHttpToHttp_IsAccepted;
begin
  const Target = TGraphRedirect.ResolveTarget(PlainHttpUrl, '/next');

  Assert.AreEqual('http://127.0.0.1:8080/next', Target);
end;

procedure TGraphRedirectTests.IsRedirect_StatusWithLocation_TellsRedirectStatuses(const StatusCode: Integer; const Expected: Boolean);
begin
  const Response = NewRedirect(StatusCode, OtherHostUrl);

  Assert.AreEqual(Expected, TGraphRedirect.IsRedirect(Response));
end;

procedure TGraphRedirectTests.IsRedirect_FoundWithoutLocation_IsFalse;
begin
  var Response := Default(TGraphHttpResponse);
  Response.StatusCode := StatusFound;

  Assert.IsFalse(TGraphRedirect.IsRedirect(Response));
end;

procedure TGraphRedirectTests.NextRequest_MethodAndStatus_GivesTheNextMethod(const Method: string; const StatusCode: Integer; const ExpectedMethod: string);
begin
  const Request = NewRequest(Method, OriginalUrl);
  const Response = NewRedirect(StatusCode, '/v1.0/other');

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual(ExpectedMethod, Next.Method);
end;

procedure TGraphRedirectTests.NextRequest_PostThatContinuesAsGet_HasNoBody;
begin
  var Request := NewRequest(MethodPost, OriginalUrl);
  Request.BodyBytes := [1, 2, 3];
  const Response = NewRedirect(StatusFound, '/v1.0/other');

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual(MethodGet, Next.Method);
  Assert.IsEmpty(Next.Body);
  Assert.AreEqual<NativeInt>(0, Length(Next.BodyBytes));
end;

procedure TGraphRedirectTests.NextRequest_PostThatStaysPost_KeepsItsBody;
begin
  const Request = NewRequest(MethodPost, OriginalUrl);
  const Response = NewRedirect(StatusTemporaryRedirect, '/v1.0/other');

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual(RequestBody, Next.Body);
end;

procedure TGraphRedirectTests.NextRequest_OtherHost_DropsAuthorizationAndKeepsOtherHeaders;
begin
  const Request = NewRequest(MethodGet, OriginalUrl);
  const Response = NewRedirect(StatusFound, OtherHostUrl);

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual(OtherHostUrl, Next.Url);
  Assert.IsEmpty(HeaderOf(Next, HeaderAuthorization));
  Assert.AreEqual(AcceptValue, HeaderOf(Next, HeaderAccept));
end;

procedure TGraphRedirectTests.NextRequest_SameOrigin_KeepsAuthorization;
begin
  const Request = NewRequest(MethodGet, OriginalUrl);
  const Response = NewRedirect(StatusFound, '/v1.0/other');

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual(BearerValue, HeaderOf(Next, HeaderAuthorization));
end;

procedure TGraphRedirectTests.NextRequest_BackOnOriginalHostAfterOtherHost_CarriesAuthorizationAgain;
begin
  const Original = NewRequest(MethodGet, OriginalUrl);
  const ToOtherHost = NewRedirect(StatusFound, OtherHostUrl);
  const AtOtherHost = TGraphRedirect.NextRequest(Original, Original, ToOtherHost);
  const Response = NewRedirect(StatusFound, OriginalUrl);

  const Next = TGraphRedirect.NextRequest(Original, AtOtherHost, Response);

  Assert.AreEqual(BearerValue, HeaderOf(Next, HeaderAuthorization));
end;

procedure TGraphRedirectTests.NextRequest_AuthorizationHeaderInOtherCase_IsDroppedForOtherHost;
begin
  var Request := NewRequest(MethodGet, OriginalUrl);
  Request.Headers := [TNetHeader.Create('authorization', BearerValue)];
  const Response = NewRedirect(StatusFound, OtherHostUrl);

  const Next = TGraphRedirect.NextRequest(Request, Request, Response);

  Assert.AreEqual<NativeInt>(0, Length(Next.Headers));
end;

end.
