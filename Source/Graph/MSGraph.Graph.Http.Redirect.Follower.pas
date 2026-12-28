unit MSGraph.Graph.Http.Redirect.Follower;

interface

uses
  MSGraph.Graph.Http.Types;

type
  // Sends one request and returns its response as it is, a redirect included.
  TGraphHttpExchange = reference to function(const Request: TGraphHttpRequest): TGraphHttpResponse;

  TGraphRedirectFollower = class
  strict private
    const
      TooManyRedirectsFormat = 'Stopped following redirects: the limit is %d';

  public
    const
      MaxRedirects = 5;

    // Sends Request through Exchange and follows up to MaxRedirects redirects by
    // the rules of TGraphRedirect. One redirect more raises EGraphApiException.
    class function Follow(const Request: TGraphHttpRequest; const Exchange: TGraphHttpExchange): TGraphHttpResponse; static;
  end;

implementation

uses
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http.Redirect;

{ TGraphRedirectFollower }

class function TGraphRedirectFollower.Follow(const Request: TGraphHttpRequest; const Exchange: TGraphHttpExchange): TGraphHttpResponse;
begin
  var Current := Request;
  var Followed := 0;

  Result := Exchange(Current);
  while TGraphRedirect.IsRedirect(Result) do
  begin
    const LimitReached = (Followed = MaxRedirects);
    if LimitReached then
      raise EGraphApiException.CreateFmt(TooManyRedirectsFormat, [MaxRedirects]);

    Current := TGraphRedirect.NextRequest(Request, Current, Result);
    Inc(Followed);

    Result := Exchange(Current);
  end;
end;

end.
