unit MSGraph.OAuth2.Exceptions.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.OAuth2.Exceptions;

type
  [TestFixture]
  TOAuth2TokenRequestExceptionTests = class
  strict private
    FError: EOAuth2TokenRequestException;

  public
    [TearDown]
    procedure TearDown;

    [Test]
    procedure Create_TokenEndpointError_MessageHoldsStatusAndCode;
    [Test]
    procedure Create_TokenEndpointError_MessageLeavesOutTheDescription;
    [Test]
    procedure Create_TokenEndpointError_ExposesCodeAndDescription;
    [Test]
    [TestCase('NoJson', '<html>gateway detail</html>')]
    [TestCase('JsonWithoutError', '{"detail":"gateway detail"}')]
    [TestCase('ErrorAsObject', '{"error":{"detail":"gateway detail"}}')]
    procedure Create_BodyWithoutErrorCode_MessageHoldsStatusOnly(const ResponseBody: string);
  end;

implementation

const
  BadRequest = 400;
  BadGateway = 502;
  ErrorCode = 'invalid_grant';
  ErrorDescription = 'AADSTS70008: The refresh token of jane@example.com has expired. Trace ID: trace-123';
  TokenErrorBody = '{"error":"' + ErrorCode + '","error_description":"' + ErrorDescription + '",' +
    '"trace_id":"trace-123","correlation_id":"correlation-456"}';
  StatusAndCodeMessage = 'Token request failed with status 400: invalid_grant';
  StatusOnlyMessage = 'Token request failed with status 502';
  NoText = '';

{ TOAuth2TokenRequestExceptionTests }

procedure TOAuth2TokenRequestExceptionTests.TearDown;
begin
  FError.Free;
  FError := nil;
end;

procedure TOAuth2TokenRequestExceptionTests.Create_TokenEndpointError_MessageHoldsStatusAndCode;
begin
  FError := EOAuth2TokenRequestException.Create(BadRequest, TokenErrorBody);

  Assert.AreEqual(StatusAndCodeMessage, FError.Message);
end;

procedure TOAuth2TokenRequestExceptionTests.Create_TokenEndpointError_MessageLeavesOutTheDescription;
begin
  FError := EOAuth2TokenRequestException.Create(BadRequest, TokenErrorBody);

  Assert.DoesNotContain(FError.Message, 'AADSTS70008');
  Assert.DoesNotContain(FError.Message, 'trace-123');
end;

procedure TOAuth2TokenRequestExceptionTests.Create_TokenEndpointError_ExposesCodeAndDescription;
begin
  FError := EOAuth2TokenRequestException.Create(BadRequest, TokenErrorBody);

  Assert.AreEqual(BadRequest, FError.StatusCode);
  Assert.AreEqual(ErrorCode, FError.ErrorCode);
  Assert.AreEqual(ErrorDescription, FError.ErrorDescription);
end;

procedure TOAuth2TokenRequestExceptionTests.Create_BodyWithoutErrorCode_MessageHoldsStatusOnly(const ResponseBody: string);
begin
  FError := EOAuth2TokenRequestException.Create(BadGateway, ResponseBody);

  Assert.AreEqual(StatusOnlyMessage, FError.Message);
  Assert.AreEqual(NoText, FError.ErrorCode);
  Assert.AreEqual(NoText, FError.ErrorDescription);
end;

end.
