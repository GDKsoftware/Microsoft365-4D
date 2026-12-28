unit MSGraph.Graph.Http.Redirect;

interface

uses
  System.Net.URLClient,
  MSGraph.Graph.Http.Types;

type
  TGraphRedirect = class
  strict private
    type
      TOrigin = record
        Scheme: string;
        Host: string;
        Port: Integer;
      end;

    const
      SchemeHttp = 'http';
      SchemeHttps = 'https';
      SchemeSeparator = '://';
      HeaderAuthorization = 'Authorization';
      HeaderLocation = 'Location';
      MethodGet = 'GET';
      MethodPost = 'POST';
      StatusMovedPermanently = 301;
      StatusFound = 302;
      StatusSeeOther = 303;
      StatusTemporaryRedirect = 307;
      StatusPermanentRedirect = 308;
      DefaultHttpPort = 80;
      DefaultHttpsPort = 443;
      PathSeparator = '/';
      AuthorityStartMarker = '//';
      MaxPortDigits = 5;
      QueryStart = '?';
      FragmentStart = '#';
      Backslash = '\';
      UserInfoEnd = '@';
      PortStart = ':';
      BracketedHostEnd = ']';
      NoPort = -1;
      SchemeAndRestFormat = '%s:%s';
      OriginAndRestFormat = '%s://%s%s';
      UnsupportedSchemeFormat = 'Refusing a redirect to a "%s" address: only http and https are followed';
      LeavesHttpsMessage = 'Refusing a redirect from https to http';
      UnusableLocationMessage = 'Refusing a redirect: its Location is not a usable address';

    class function ReadScheme(const Url: string): string; static;
    class function HasScheme(const Location: string): Boolean; static;
    class function MakeAbsolute(const CurrentUrl: string; const Location: string): string; static;
    class function ResolveRelativePath(const CurrentUrl: string; const Location: string): string; static;
    class function CutAt(const Text: string; const Marker: Char): string; static;
    class function ReadAuthority(const Url: string): string; static;
    class function ReadPort(const PortText: string; const Scheme: string): Integer; static;
    class function TryReadOrigin(const Url: string; out Origin: TOrigin): Boolean; static;
    class function ChangesToGet(const Method: string; const StatusCode: Integer): Boolean; static;
    class function WithoutAuthorization(const Headers: TArray<TNetHeader>): TArray<TNetHeader>; static;

  public
    // True for a 301, 302, 303, 307 or 308 that names a Location.
    class function IsRedirect(const Response: TGraphHttpResponse): Boolean; static;

    // The absolute address that Location names, seen from CurrentUrl. Raises
    // EGraphApiException for an address outside http and https, and for a step
    // from https to http.
    class function ResolveTarget(const CurrentUrl: string; const Location: string): string; static;

    // True when TargetUrl has the scheme, host and port of OriginalUrl.
    class function MayCarryAuthorization(const OriginalUrl: string; const TargetUrl: string): Boolean; static;

    // The request that follows Response. A 303, and a 301 or 302 that answers a
    // POST, continue as a GET without body. The Authorization header stays only
    // while the target has the scheme, host and port of Original.
    class function NextRequest(const Original: TGraphHttpRequest; const Current: TGraphHttpRequest; const Response: TGraphHttpResponse): TGraphHttpRequest; static;
  end;

implementation

uses
  System.SysUtils,
  System.Character,
  MSGraph.OAuth2.Types;

{ TGraphRedirect }

class function TGraphRedirect.IsRedirect(const Response: TGraphHttpResponse): Boolean;
begin
  const Location = Response.HeaderValue(HeaderLocation);
  const HasLocation = not Location.Trim.IsEmpty;

  case Response.StatusCode of
    StatusMovedPermanently,
    StatusFound,
    StatusSeeOther,
    StatusTemporaryRedirect,
    StatusPermanentRedirect : Result := HasLocation;
  else
    Result := False;
  end;
end;

class function TGraphRedirect.ResolveTarget(const CurrentUrl: string; const Location: string): string;
begin
  const TrimmedLocation = Location.Trim;
  const LocationWithoutFragment = CutAt(TrimmedLocation, FragmentStart);
  const Target = MakeAbsolute(CurrentUrl, LocationWithoutFragment);

  const TargetScheme = ReadScheme(Target);
  const IsHttps = SameText(TargetScheme, SchemeHttps);
  const IsHttp = SameText(TargetScheme, SchemeHttp);
  if not (IsHttps or IsHttp) then
    raise EGraphApiException.CreateFmt(UnsupportedSchemeFormat, [TargetScheme]);

  const CurrentScheme = ReadScheme(CurrentUrl);
  const CurrentIsHttps = SameText(CurrentScheme, SchemeHttps);
  if CurrentIsHttps and IsHttp then
    raise EGraphApiException.Create(LeavesHttpsMessage);

  var TargetOrigin: TOrigin;
  if not TryReadOrigin(Target, TargetOrigin) then
    raise EGraphApiException.Create(UnusableLocationMessage);

  Result := Target;
end;

class function TGraphRedirect.MayCarryAuthorization(const OriginalUrl: string; const TargetUrl: string): Boolean;
begin
  Result := False;

  var Original: TOrigin;
  var Target: TOrigin;
  const BothReadable = (TryReadOrigin(OriginalUrl, Original) and TryReadOrigin(TargetUrl, Target));
  if not BothReadable then
    Exit;

  const SameScheme = SameText(Original.Scheme, Target.Scheme);
  const SameHost = SameText(Original.Host, Target.Host);
  const SamePort = (Original.Port = Target.Port);

  Result := SameScheme and SameHost and SamePort;
end;

class function TGraphRedirect.NextRequest(const Original: TGraphHttpRequest; const Current: TGraphHttpRequest; const Response: TGraphHttpResponse): TGraphHttpRequest;
begin
  const Location = Response.HeaderValue(HeaderLocation);

  Result := Current;
  Result.Url := ResolveTarget(Current.Url, Location);

  if ChangesToGet(Current.Method, Response.StatusCode) then
  begin
    Result.Method    := MethodGet;
    Result.Body      := '';
    Result.BodyBytes := nil;
  end;

  if MayCarryAuthorization(Original.Url, Result.Url) then
    Result.Headers := Original.Headers
  else
    Result.Headers := WithoutAuthorization(Original.Headers);
end;

class function TGraphRedirect.ChangesToGet(const Method: string; const StatusCode: Integer): Boolean;
begin
  const IsPost = SameText(Method, MethodPost);

  case StatusCode of
    StatusSeeOther          : Result := True;
    StatusMovedPermanently,
    StatusFound             : Result := IsPost;
  else
    Result := False;
  end;
end;

class function TGraphRedirect.WithoutAuthorization(const Headers: TArray<TNetHeader>): TArray<TNetHeader>;
begin
  Result := nil;

  for var Header in Headers do
  begin
    if not SameText(Header.Name, HeaderAuthorization) then
      Result := Result + [Header];
  end;
end;

class function TGraphRedirect.MakeAbsolute(const CurrentUrl: string; const Location: string): string;
begin
  if HasScheme(Location) then
    Exit(Location);

  const CurrentScheme = ReadScheme(CurrentUrl);
  const IsOtherHostOnSameScheme = Location.StartsWith(AuthorityStartMarker);
  if IsOtherHostOnSameScheme then
    Exit(Format(SchemeAndRestFormat, [CurrentScheme, Location]));

  Result := ResolveRelativePath(CurrentUrl, Location);
end;

class function TGraphRedirect.ResolveRelativePath(const CurrentUrl: string; const Location: string): string;
begin
  const CurrentWithoutFragment = CutAt(CurrentUrl, FragmentStart);
  const CurrentWithoutQuery = CutAt(CurrentWithoutFragment, QueryStart);

  const IsQueryOnly = Location.StartsWith(QueryStart);
  if IsQueryOnly then
    Exit(CurrentWithoutQuery + Location);

  const AuthorityStart = CurrentWithoutQuery.IndexOf(SchemeSeparator) + SchemeSeparator.Length;
  const PathStart = CurrentWithoutQuery.IndexOf(PathSeparator, AuthorityStart);
  const HasPath = (PathStart >= 0);

  var Authority := CurrentWithoutQuery.Substring(AuthorityStart);
  var Folder: string := PathSeparator;
  if HasPath then
  begin
    Authority := CurrentWithoutQuery.Substring(AuthorityStart, PathStart - AuthorityStart);

    const LastSeparator = CurrentWithoutQuery.LastIndexOf(PathSeparator);
    Folder := CurrentWithoutQuery.Substring(PathStart, LastSeparator - PathStart + 1);
  end;

  const IsRootedPath = Location.StartsWith(PathSeparator);
  var Path := Folder + Location;
  if IsRootedPath then
    Path := Location;

  const CurrentScheme = ReadScheme(CurrentUrl);
  Result := Format(OriginAndRestFormat, [CurrentScheme, Authority, Path]);
end;

class function TGraphRedirect.HasScheme(const Location: string): Boolean;
begin
  Result := not ReadScheme(Location).IsEmpty;
end;

class function TGraphRedirect.ReadScheme(const Url: string): string;
begin
  Result := '';

  const Colon = Url.IndexOf(':');
  if Colon <= 0 then
    Exit;

  const Candidate = Url.Substring(0, Colon);
  if not Candidate[Low(Candidate)].IsLetter then
    Exit;

  for var Character in Candidate do
  begin
    const IsSchemeCharacter = Character.IsLetterOrDigit or CharInSet(Character, ['+', '-', '.']);
    if not IsSchemeCharacter then
      Exit;
  end;

  Result := Candidate;
end;

class function TGraphRedirect.CutAt(const Text: string; const Marker: Char): string;
begin
  const MarkerIndex = Text.IndexOf(Marker);
  if MarkerIndex < 0 then
    Exit(Text);

  Result := Text.Substring(0, MarkerIndex);
end;

class function TGraphRedirect.TryReadOrigin(const Url: string; out Origin: TOrigin): Boolean;
begin
  Result := False;
  Origin := Default(TOrigin);

  const Authority = ReadAuthority(Url);

  // HTTP stacks disagree on whether a backslash, a space or a control character
  // ends the host, so an authority that holds one has no host to rely on.
  for var Character in Authority do
  begin
    const IsAmbiguous = (Character = Backslash) or (Character <= ' ');
    if IsAmbiguous then
      Exit;
  end;

  const UserInfoEndIndex = Authority.LastIndexOf(UserInfoEnd);
  const HostAndPort = Authority.Substring(UserInfoEndIndex + 1);
  const BracketEnd = HostAndPort.LastIndexOf(BracketedHostEnd);
  const PortColon = HostAndPort.LastIndexOf(PortStart);
  const HasPort = (PortColon > BracketEnd);

  var Host := HostAndPort;
  var PortText := '';
  if HasPort then
  begin
    Host     := HostAndPort.Substring(0, PortColon);
    PortText := HostAndPort.Substring(PortColon + 1);
  end;

  Origin.Scheme := ReadScheme(Url);
  Origin.Host   := Host;
  Origin.Port   := ReadPort(PortText, Origin.Scheme);

  Result := not Host.IsEmpty and (Origin.Port <> NoPort);
end;

class function TGraphRedirect.ReadAuthority(const Url: string): string;
begin
  Result := '';

  const Scheme = ReadScheme(Url);
  const AuthorityPrefix = Scheme + SchemeSeparator;
  const HasAuthority = not Scheme.IsEmpty and Url.StartsWith(AuthorityPrefix);
  if not HasAuthority then
    Exit;

  const Rest = Url.Substring(AuthorityPrefix.Length);
  const AuthorityEnd = Rest.IndexOfAny([PathSeparator, QueryStart, FragmentStart]);
  if AuthorityEnd < 0 then
    Exit(Rest);

  Result := Rest.Substring(0, AuthorityEnd);
end;

class function TGraphRedirect.ReadPort(const PortText: string; const Scheme: string): Integer;
begin
  for var Character in PortText do
  begin
    if not CharInSet(Character, ['0'..'9']) then
      Exit(NoPort);
  end;

  if PortText.Length > MaxPortDigits then
    Exit(NoPort);

  if not PortText.IsEmpty then
    Exit(PortText.ToInteger);

  if SameText(Scheme, SchemeHttps) then
    Result := DefaultHttpsPort
  else
    Result := DefaultHttpPort;
end;

end.
