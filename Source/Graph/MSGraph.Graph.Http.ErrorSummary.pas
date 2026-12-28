unit MSGraph.Graph.Http.ErrorSummary;

interface

uses
  System.JSON;

type
  TGraphErrorSummary = class
  strict private
    const
      KeyError = 'error';
      KeyCode = 'code';
      KeyInnerError = 'innerError';
      KeyInnerErrorLowerCase = 'innererror';
      KeyRequestId = 'request-id';
      StatusFormat = 'HTTP %d';
      CodeFormat = '%s, code %s';
      RequestIdFormat = '%s, request-id %s';

    class function DescribeError(const StatusText: string; const Error: TJSONObject): string; static;
    class function ReadRequestId(const Error: TJSONObject): string; static;

  public
    // The summary holds the status, Graph's error code and the request id; the
    // message and every other part of the response body stay out of it.
    class function Describe(const StatusCode: Integer; const ResponseText: string): string; static;
  end;

implementation

uses
  System.SysUtils,
  MSGraph.Graph.JsonHelper;

{ TGraphErrorSummary }

class function TGraphErrorSummary.Describe(const StatusCode: Integer; const ResponseText: string): string;
begin
  const StatusText = Format(StatusFormat, [StatusCode]);

  const Parsed = TJSONObject.ParseJSONValue(ResponseText);
  try
    if Parsed is TJSONObject then
    begin
      const Error = TGraphJson.GetObject(TJSONObject(Parsed), KeyError);
      Result := DescribeError(StatusText, Error);
    end
    else
    begin
      Result := StatusText;
    end;
  finally
    Parsed.Free;
  end;
end;

class function TGraphErrorSummary.DescribeError(const StatusText: string; const Error: TJSONObject): string;
begin
  Result := StatusText;

  const Code = TGraphJson.GetString(Error, KeyCode);
  if not Code.Trim.IsEmpty then
    Result := Format(CodeFormat, [Result, Code]);

  const RequestId = ReadRequestId(Error);
  if not RequestId.Trim.IsEmpty then
    Result := Format(RequestIdFormat, [Result, RequestId]);
end;

class function TGraphErrorSummary.ReadRequestId(const Error: TJSONObject): string;
begin
  var InnerError := TGraphJson.GetObject(Error, KeyInnerError);
  if not Assigned(InnerError) then
    InnerError := TGraphJson.GetObject(Error, KeyInnerErrorLowerCase);

  Result := TGraphJson.GetString(InnerError, KeyRequestId);
end;

end.
