unit MSGraph.Graph.Http.Interfaces;

interface

uses
  System.Classes,
  MSGraph.Graph.Http.Types;

const
  DefaultMaxResponseBytes = 64 * 1024 * 1024;

type
  IGraphHttpTransport = interface
    ['{529F25D2-F41C-4F0D-BFA1-EF799BC954D0}']
    // Both return the whole body in memory. A transport with a response size limit raises
    // EResponseSizeLimitException for a body larger than that limit.
    function Execute(const Request: TGraphHttpRequest): TGraphHttpResponse;
    function ExecuteBinary(const Request: TGraphHttpRequest): TGraphHttpResponse;

    // Sends a GET and writes the body of a successful response to Destination, without a size limit.
    // Destination receives the body at its end and has to support Seek and Size: the body of any
    // other response is taken out again and returned in ContentBytes.
    function ExecuteToStream(const Request: TGraphHttpRequest; const Destination: TStream): TGraphHttpResponse;
  end;

implementation

end.
