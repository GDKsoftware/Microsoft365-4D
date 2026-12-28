unit MSGraph.Graph.Http.ErrorSummary.Tests;

interface

uses
  DUnitX.TestFramework;

type
  [TestFixture]
  TGraphErrorSummaryTests = class
  public
    [Test]
    procedure Describe_GraphError_ReturnsStatusCodeAndRequestId;
    [Test]
    procedure Describe_GraphError_LeavesOutTheMessage;
    [Test]
    procedure Describe_LowerCaseInnerError_ReturnsRequestId;
    [Test]
    procedure Describe_ErrorWithoutRequestId_ReturnsStatusAndCode;
    [Test]
    [TestCase('NoJson', '<html>gateway detail</html>')]
    [TestCase('JsonWithoutError', '{"detail":"gateway detail"}')]
    [TestCase('ErrorAsText', '{"error":"gateway detail"}')]
    [TestCase('JsonArray', '["gateway detail"]')]
    procedure Describe_BodyWithoutGraphError_ReturnsStatusOnly(const Body: string);
    [Test]
    procedure Describe_EmptyBody_ReturnsStatusOnly;
  end;

implementation

uses
  MSGraph.Graph.Http.ErrorSummary;

const
  BadRequest = 400;
  BadGateway = 502;
  ErrorMessage = 'The mailbox of jane@example.com is unavailable';
  GraphErrorBody = '{"error":{"code":"ErrorItemNotFound","message":"' + ErrorMessage + '",' +
    '"innerError":{"date":"2026-09-10T07:46:38","request-id":"req-123","client-request-id":"client-456"}}}';
  LowerCaseInnerErrorBody = '{"error":{"code":"ErrorItemNotFound","innererror":{"request-id":"req-123"}}}';
  ErrorWithoutRequestIdBody = '{"error":{"code":"ErrorItemNotFound","message":"' + ErrorMessage + '"}}';
  GraphErrorSummary = 'HTTP 400, code ErrorItemNotFound, request-id req-123';
  StatusAndCodeSummary = 'HTTP 400, code ErrorItemNotFound';
  BadGatewaySummary = 'HTTP 502';
  NoBody = '';

{ TGraphErrorSummaryTests }

procedure TGraphErrorSummaryTests.Describe_GraphError_ReturnsStatusCodeAndRequestId;
begin
  const Summary = TGraphErrorSummary.Describe(BadRequest, GraphErrorBody);

  Assert.AreEqual(GraphErrorSummary, Summary);
end;

procedure TGraphErrorSummaryTests.Describe_GraphError_LeavesOutTheMessage;
begin
  const Summary = TGraphErrorSummary.Describe(BadRequest, GraphErrorBody);

  Assert.DoesNotContain(Summary, ErrorMessage);
end;

procedure TGraphErrorSummaryTests.Describe_LowerCaseInnerError_ReturnsRequestId;
begin
  const Summary = TGraphErrorSummary.Describe(BadRequest, LowerCaseInnerErrorBody);

  Assert.AreEqual(GraphErrorSummary, Summary);
end;

procedure TGraphErrorSummaryTests.Describe_ErrorWithoutRequestId_ReturnsStatusAndCode;
begin
  const Summary = TGraphErrorSummary.Describe(BadRequest, ErrorWithoutRequestIdBody);

  Assert.AreEqual(StatusAndCodeSummary, Summary);
end;

procedure TGraphErrorSummaryTests.Describe_BodyWithoutGraphError_ReturnsStatusOnly(const Body: string);
begin
  const Summary = TGraphErrorSummary.Describe(BadGateway, Body);

  Assert.AreEqual(BadGatewaySummary, Summary);
end;

procedure TGraphErrorSummaryTests.Describe_EmptyBody_ReturnsStatusOnly;
begin
  const Summary = TGraphErrorSummary.Describe(BadGateway, NoBody);

  Assert.AreEqual(BadGatewaySummary, Summary);
end;

end.
