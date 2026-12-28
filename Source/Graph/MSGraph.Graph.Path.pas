unit MSGraph.Graph.Path;

interface

uses
  MSGraph.OAuth2.Types;

type
  EInvalidGraphIdException = class(EGraphApiException);

  TGraphPath = class
  strict private
    const
      CurrentSegment = '.';
      ParentSegment = '..';
      PercentFormat = '%%%.2X';
      ItemEndpointFormat = '%s/%s';
      BaseUrlPrefixFormat = '%s/';
      InvalidIdFormat = '"%s" is not a usable id: an id is not empty, "." or ".."';

    class function IsUnreserved(const Value: Byte): Boolean; static;

  public
    // An id fills exactly one path segment: every character outside the RFC 3986
    // unreserved set is percent-encoded, and a value that would address another
    // segment raises EInvalidGraphIdException.
    class function EncodeId(const Id: string): string; static;
    class function EncodeSegment(const Segment: string): string; static;

    // The endpoint of one item of a collection: CollectionEndpoint, a slash and the encoded id.
    class function ItemEndpoint(const CollectionEndpoint: string; const Id: string): string; static;

    class function IsDotSegment(const Segment: string): Boolean; static;

    // True when Url starts with BaseUrl and a slash, compared case-insensitively.
    class function IsUnderBaseUrl(const Url: string; const BaseUrl: string): Boolean; static;
  end;

implementation

uses
  System.SysUtils;

{ TGraphPath }

class function TGraphPath.EncodeId(const Id: string): string;
begin
  const IsUsable = (not Id.Trim.IsEmpty and not IsDotSegment(Id));
  if not IsUsable then
    raise EInvalidGraphIdException.CreateFmt(InvalidIdFormat, [Id]);

  Result := EncodeSegment(Id);
end;

class function TGraphPath.EncodeSegment(const Segment: string): string;
begin
  const Bytes = TEncoding.UTF8.GetBytes(Segment);
  const Builder = TStringBuilder.Create;
  try
    for var Value in Bytes do
    begin
      if IsUnreserved(Value) then
        Builder.Append(Char(Value))
      else
        Builder.AppendFormat(PercentFormat, [Value]);
    end;

    Result := Builder.ToString;
  finally
    Builder.Free;
  end;
end;

class function TGraphPath.ItemEndpoint(const CollectionEndpoint: string; const Id: string): string;
begin
  const EncodedId = EncodeId(Id);

  Result := Format(ItemEndpointFormat, [CollectionEndpoint, EncodedId]);
end;

class function TGraphPath.IsDotSegment(const Segment: string): Boolean;
begin
  Result := ((Segment = CurrentSegment) or (Segment = ParentSegment));
end;

class function TGraphPath.IsUnderBaseUrl(const Url: string; const BaseUrl: string): Boolean;
begin
  const Prefix = Format(BaseUrlPrefixFormat, [BaseUrl]);

  Result := Url.StartsWith(Prefix, True);
end;

class function TGraphPath.IsUnreserved(const Value: Byte): Boolean;
begin
  Result := CharInSet(Char(Value), ['A'..'Z', 'a'..'z', '0'..'9', '-', '.', '_', '~']);
end;

end.
