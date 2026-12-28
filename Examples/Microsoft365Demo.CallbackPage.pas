unit Microsoft365Demo.CallbackPage;

interface

type
  TCallbackPage = class
  strict private
    const
      PageFormat =
        '<!DOCTYPE html><html><head><title>%0:s</title>' +
        '<style>body{font-family:Segoe UI,sans-serif;display:flex;justify-content:center;' +
        'align-items:center;min-height:100vh;margin:0;background:#f5f5f5}' +
        '.card{background:white;padding:40px;border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,.1);' +
        'text-align:center;max-width:500px}h1{color:%1:s}p{color:#666}</style></head>' +
        '<body><div class="card"><h1>%2:s</h1>%3:s</div></body></html>';
      SuccessTitle = 'Authentication Successful';
      SuccessHeading = 'Authentication Successful!';
      SuccessColor = '#4caf50';
      SuccessText = '<p>You can close this window and return to the console application.</p>';
      FailureTitle = 'Authentication Failed';
      FailureColor = '#d32f2f';
      FailureTextFormat = '<p>%s: %s</p><p>You can close this window.</p>';

  public
    class function Success: string; static;

    // Error and Description are shown as text: markup in them is escaped.
    class function Failure(const Error: string; const Description: string): string; static;
  end;

implementation

uses
  System.SysUtils,
  System.NetEncoding;

{ TCallbackPage }

class function TCallbackPage.Success: string;
begin
  Result := Format(PageFormat, [SuccessTitle, SuccessColor, SuccessHeading, SuccessText]);
end;

class function TCallbackPage.Failure(const Error: string; const Description: string): string;
begin
  const EncodedError       = TNetEncoding.HTML.Encode(Error);
  const EncodedDescription = TNetEncoding.HTML.Encode(Description);
  const FailureText        = Format(FailureTextFormat, [EncodedError, EncodedDescription]);

  Result := Format(PageFormat, [FailureTitle, FailureColor, FailureTitle, FailureText]);
end;

end.
