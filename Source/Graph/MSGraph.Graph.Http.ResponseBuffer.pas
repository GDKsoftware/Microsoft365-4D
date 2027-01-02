unit MSGraph.Graph.Http.ResponseBuffer;

interface

uses
  System.SysUtils,
  System.Classes;

type
  // Holds a response body in memory and refuses a write that takes it past MaxBytes.
  // A direct TStream descendant: an HTTP client reaches the Write of a memory stream
  // descendant only on some platforms.
  TGraphResponseBuffer = class(TStream)
  strict private
    FContent: TBytesStream;
    FMaxBytes: Int64;
    FLimitExceeded: Boolean;

    const
      LimitExceededFormat = 'The response is larger than the limit of %d bytes';

  protected
    procedure SetSize(const NewSize: Int64); override;

  public
    constructor Create(const MaxBytes: Int64);
    destructor Destroy; override;

    function Read(var Buffer; Count: Longint): Longint; override;
    function Write(const Buffer; Count: Longint): Longint; override;
    function Seek(const Offset: Int64; Origin: TSeekOrigin): Int64; override;

    // Raises EResponseSizeLimitException once a write was refused.
    procedure GuardLimit;
    function ToBytes: TBytes;
  end;

implementation

uses
  MSGraph.Graph.Http.Types;

{ TGraphResponseBuffer }

constructor TGraphResponseBuffer.Create(const MaxBytes: Int64);
begin
  inherited Create;

  FContent  := TBytesStream.Create;
  FMaxBytes := MaxBytes;
end;

destructor TGraphResponseBuffer.Destroy;
begin
  FContent.Free;

  inherited;
end;

function TGraphResponseBuffer.Read(var Buffer; Count: Longint): Longint;
begin
  Result := FContent.Read(Buffer, Count);
end;

function TGraphResponseBuffer.Write(const Buffer; Count: Longint): Longint;
begin
  const SizeAfterWrite = FContent.Position + Count;
  const ExceedsLimit = (SizeAfterWrite > FMaxBytes);
  if ExceedsLimit then
  begin
    FLimitExceeded := True;
    GuardLimit;
  end;

  Result := FContent.Write(Buffer, Count);
end;

function TGraphResponseBuffer.Seek(const Offset: Int64; Origin: TSeekOrigin): Int64;
begin
  Result := FContent.Seek(Offset, Origin);
end;

procedure TGraphResponseBuffer.SetSize(const NewSize: Int64);
begin
  FContent.Size := NewSize;
end;

procedure TGraphResponseBuffer.GuardLimit;
begin
  if FLimitExceeded then
    raise EResponseSizeLimitException.CreateFmt(LimitExceededFormat, [FMaxBytes]);
end;

function TGraphResponseBuffer.ToBytes: TBytes;
begin
  Result := Copy(FContent.Bytes, 0, FContent.Size);
end;

end.
