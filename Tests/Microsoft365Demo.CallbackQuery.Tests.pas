unit Microsoft365Demo.CallbackQuery.Tests;

interface

uses
  System.Classes,
  DUnitX.TestFramework;

type
  [TestFixture]
  TCallbackQueryTests = class
  strict private
    FParams: TStringList;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure FromParams_SuccessRedirect_ReadsCodeAndState;
    [Test]
    procedure FromParams_ErrorRedirect_ReadsErrorAndDescription;
    [Test]
    procedure BelongsTo_ExpectedState_ReturnsTrue;
    [Test]
    [TestCase('OtherState', 'other-state')]
    [TestCase('OtherCase', 'EXPECTED-STATE')]
    [TestCase('ExpectedStateAsPrefix', 'expected-state-and-more')]
    procedure BelongsTo_OtherState_ReturnsFalse(const State: string);
    [Test]
    procedure BelongsTo_RedirectWithoutState_ReturnsFalse;
    [Test]
    procedure BelongsTo_NoExpectedState_ReturnsFalse;
  end;

implementation

uses
  Microsoft365Demo.CallbackQuery;

const
  ExpectedState = 'expected-state';
  NoState = '';
  AuthorizationCode = 'code-123';
  ErrorCode = 'access_denied';
  ErrorDescription = 'The user declined';

{ TCallbackQueryTests }

procedure TCallbackQueryTests.Setup;
begin
  FParams := TStringList.Create;
end;

procedure TCallbackQueryTests.TearDown;
begin
  FParams.Free;
  FParams := nil;
end;

procedure TCallbackQueryTests.FromParams_SuccessRedirect_ReadsCodeAndState;
begin
  FParams.Values['code']  := AuthorizationCode;
  FParams.Values['state'] := ExpectedState;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.AreEqual(AuthorizationCode, Query.Code);
  Assert.AreEqual(ExpectedState, Query.State);
  Assert.IsFalse(Query.HasError);
end;

procedure TCallbackQueryTests.FromParams_ErrorRedirect_ReadsErrorAndDescription;
begin
  FParams.Values['error']             := ErrorCode;
  FParams.Values['error_description'] := ErrorDescription;
  FParams.Values['state']             := ExpectedState;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.IsTrue(Query.HasError);
  Assert.AreEqual(ErrorCode, Query.Error);
  Assert.AreEqual(ErrorDescription, Query.ErrorDescription);
end;

procedure TCallbackQueryTests.BelongsTo_ExpectedState_ReturnsTrue;
begin
  FParams.Values['state'] := ExpectedState;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.IsTrue(Query.BelongsTo(ExpectedState));
end;

procedure TCallbackQueryTests.BelongsTo_OtherState_ReturnsFalse(const State: string);
begin
  FParams.Values['state'] := State;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.IsFalse(Query.BelongsTo(ExpectedState));
end;

procedure TCallbackQueryTests.BelongsTo_RedirectWithoutState_ReturnsFalse;
begin
  FParams.Values['code'] := AuthorizationCode;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.IsFalse(Query.BelongsTo(ExpectedState));
end;

procedure TCallbackQueryTests.BelongsTo_NoExpectedState_ReturnsFalse;
begin
  FParams.Values['code'] := AuthorizationCode;

  const Query = TCallbackQuery.FromParams(FParams);

  Assert.IsFalse(Query.BelongsTo(NoState));
end;

end.
