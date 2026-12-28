unit Microsoft365Demo.CallbackPage.Tests;

interface

uses
  DUnitX.TestFramework;

type
  [TestFixture]
  TCallbackPageTests = class
  public
    [Test]
    procedure Failure_PlainText_ShowsErrorAndDescription;
    [Test]
    procedure Failure_MarkupInDescription_ShowsItAsText;
    [Test]
    procedure Failure_MarkupInError_ShowsItAsText;
    [Test]
    procedure Success_ReturnsSuccessPage;
  end;

implementation

uses
  Microsoft365Demo.CallbackPage;

const
  ErrorCode = 'access_denied';
  ErrorDescription = 'The user declined';
  PlainFailureText = '<p>access_denied: The user declined</p>';
  Markup = '<script>alert("x")</script> & more';
  EscapedMarkup = '&lt;script&gt;alert(&quot;x&quot;)&lt;/script&gt; &amp; more';
  ScriptTag = '<script';
  SuccessHeading = '<h1>Authentication Successful!</h1>';

{ TCallbackPageTests }

procedure TCallbackPageTests.Failure_PlainText_ShowsErrorAndDescription;
begin
  const Page = TCallbackPage.Failure(ErrorCode, ErrorDescription);

  Assert.Contains(Page, PlainFailureText);
end;

procedure TCallbackPageTests.Failure_MarkupInDescription_ShowsItAsText;
begin
  const Page = TCallbackPage.Failure(ErrorCode, Markup);

  Assert.Contains(Page, EscapedMarkup);
  Assert.DoesNotContain(Page, ScriptTag);
end;

procedure TCallbackPageTests.Failure_MarkupInError_ShowsItAsText;
begin
  const Page = TCallbackPage.Failure(Markup, ErrorDescription);

  Assert.Contains(Page, EscapedMarkup);
  Assert.DoesNotContain(Page, ScriptTag);
end;

procedure TCallbackPageTests.Success_ReturnsSuccessPage;
begin
  const Page = TCallbackPage.Success;

  Assert.Contains(Page, SuccessHeading);
end;

end.
