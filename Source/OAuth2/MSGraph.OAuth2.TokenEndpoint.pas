unit MSGraph.OAuth2.TokenEndpoint;

interface

uses
  System.Classes,
  System.Net.HttpClient,
  MSGraph.Graph.Http.ResponseBuffer;

const
  // A token response holds a few tokens of some kilobytes each.
  MaxTokenResponseBytes = 1024 * 1024;

type
  TOAuth2TokenEndpointResponse = record
  public
    StatusCode: Integer;
    Body: string;
  end;

  TOAuth2TokenEndpoint = class
  strict private
    FUrl: string;

    const
      ContentTypeFormUrlEncoded = 'application/x-www-form-urlencoded';
      LimitExceededFormat = 'The response of the token endpoint is larger than the limit of %d bytes';

    function PostWithinLimit(const Form: TStrings): TOAuth2TokenEndpointResponse;
    function Receive(const HttpClient: THTTPClient; const Form: TStrings; const Body: TGraphResponseBuffer): IHTTPResponse;

  public
    constructor Create(const Url: string);

    // Raises EOAuth2ResponseSizeLimitException as soon as the body received is larger than
    // MaxTokenResponseBytes, whatever the status and the Content-Length header say.
    function PostForm(const Form: TStrings): TOAuth2TokenEndpointResponse;
  end;

implementation

uses
  System.SysUtils,
  System.NetConsts,
  System.Net.URLClient,
  MSGraph.Graph.Http.Types,
  MSGraph.OAuth2.Exceptions;

{ TOAuth2TokenEndpoint }

constructor TOAuth2TokenEndpoint.Create(const Url: string);
begin
  inherited Create;

  FUrl := Url;
end;

function TOAuth2TokenEndpoint.PostForm(const Form: TStrings): TOAuth2TokenEndpointResponse;
begin
  try
    Result := PostWithinLimit(Form);
  except
    on EResponseSizeLimitException do
      raise EOAuth2ResponseSizeLimitException.CreateFmt(LimitExceededFormat, [MaxTokenResponseBytes]);
  end;
end;

function TOAuth2TokenEndpoint.PostWithinLimit(const Form: TStrings): TOAuth2TokenEndpointResponse;
begin
  const HttpClient = THTTPClient.Create;
  try
    // The form holds the client secret, the code or the refresh token, so it
    // goes to the token endpoint only: a redirect is returned as the answer.
    HttpClient.HandleRedirects := False;
    HttpClient.ContentType     := ContentTypeFormUrlEncoded;

    const Body = TGraphResponseBuffer.Create(MaxTokenResponseBytes);
    try
      const Response = Receive(HttpClient, Form, Body);

      Result.StatusCode := Response.StatusCode;
      Result.Body       := Response.ContentAsString;
    finally
      Body.Free;
    end;
  finally
    HttpClient.Free;
  end;
end;

function TOAuth2TokenEndpoint.Receive(const HttpClient: THTTPClient; const Form: TStrings; const Body: TGraphResponseBuffer): IHTTPResponse;
begin
  try
    Result := HttpClient.Post(FUrl, Form, Body);
  except
    // The HTTP client can report the write that Body refused as a transport error of its own.
    on ENetException do
    begin
      Body.GuardLimit;
      raise;
    end;
  end;

  Body.GuardLimit;
end;

end.
