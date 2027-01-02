unit MSGraph.OAuth2.Exceptions;

interface

uses
  MSGraph.OAuth2.Types;

type
  // Message holds the status and the error code of the token endpoint. The
  // description, which can name accounts, tenants and trace ids, is only
  // available through ErrorDescription.
  EOAuth2TokenRequestException = class(EOAuth2Exception)
  strict private
    FStatusCode: Integer;
    FErrorCode: string;
    FErrorDescription: string;

    const
      KeyError = 'error';
      KeyErrorDescription = 'error_description';
      StatusFormat = 'Token request failed with status %d';
      StatusAndCodeFormat = 'Token request failed with status %d: %s';

    class function BuildMessage(const StatusCode: Integer; const ErrorCode: string): string; static;

  public
    constructor Create(const StatusCode: Integer; const ResponseBody: string);

    property StatusCode: Integer read FStatusCode;
    property ErrorCode: string read FErrorCode;
    property ErrorDescription: string read FErrorDescription;
  end;

  // The token endpoint sent more than MaxTokenResponseBytes, with any status.
  EOAuth2ResponseSizeLimitException = class(EOAuth2Exception);

implementation

uses
  System.SysUtils,
  System.JSON,
  MSGraph.Graph.JsonHelper;

{ EOAuth2TokenRequestException }

class function EOAuth2TokenRequestException.BuildMessage(const StatusCode: Integer; const ErrorCode: string): string;
begin
  if ErrorCode.Trim.IsEmpty then
    Result := Format(StatusFormat, [StatusCode])
  else
    Result := Format(StatusAndCodeFormat, [StatusCode, ErrorCode]);
end;

constructor EOAuth2TokenRequestException.Create(const StatusCode: Integer; const ResponseBody: string);
begin
  const Parsed = TJSONObject.ParseJSONValue(ResponseBody);
  try
    var Body: TJSONObject := nil;
    if Parsed is TJSONObject then
      Body := TJSONObject(Parsed);

    const ErrorCode = TGraphJson.GetString(Body, KeyError);
    inherited Create(BuildMessage(StatusCode, ErrorCode));

    FStatusCode       := StatusCode;
    FErrorCode        := ErrorCode;
    FErrorDescription := TGraphJson.GetString(Body, KeyErrorDescription);
  finally
    Parsed.Free;
  end;
end;

end.
