unit MSGraph.Graph.Http.ResponseBuffer.Tests;

interface

uses
  System.SysUtils,
  System.Classes,
  DUnitX.TestFramework,
  MSGraph.Graph.Http.ResponseBuffer;

type
  [TestFixture]
  TGraphResponseBufferTests = class
  strict private
    FBuffer: TGraphResponseBuffer;

    procedure WriteBytes(const ByteCount: Integer);

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure Write_SeveralBlocksUpToTheLimit_KeepsEveryByte;
    [Test]
    procedure Write_BlockThatPassesTheLimit_Raises;
    [Test]
    procedure Write_SingleBlockLargerThanTheLimit_Raises;
    [Test]
    procedure Write_BlockThatPassesTheLimit_KeepsTheBytesBeforeIt;
    [Test]
    procedure GuardLimit_WithinTheLimit_DoesNotRaise;
    [Test]
    procedure GuardLimit_AfterARefusedWrite_Raises;
  end;

implementation

uses
  MSGraph.Graph.Http.Types;

const
  BufferLimit = 8;
  HalfTheLimit = 4;
  OverTheLimit = BufferLimit + 1;
  BufferByte = Ord('a');

{ TGraphResponseBufferTests }

procedure TGraphResponseBufferTests.Setup;
begin
  FBuffer := TGraphResponseBuffer.Create(BufferLimit);
end;

procedure TGraphResponseBufferTests.TearDown;
begin
  FBuffer.Free;
end;

procedure TGraphResponseBufferTests.WriteBytes(const ByteCount: Integer);
begin
  var Block: TBytes;
  SetLength(Block, ByteCount);
  FillChar(Block[0], ByteCount, BufferByte);

  FBuffer.WriteBuffer(Block, ByteCount);
end;

procedure TGraphResponseBufferTests.Write_SeveralBlocksUpToTheLimit_KeepsEveryByte;
begin
  WriteBytes(HalfTheLimit);
  WriteBytes(HalfTheLimit);

  const ByteCount: Integer = Length(FBuffer.ToBytes);
  Assert.AreEqual(BufferLimit, ByteCount);
end;

procedure TGraphResponseBufferTests.Write_BlockThatPassesTheLimit_Raises;
begin
  WriteBytes(BufferLimit);

  Assert.WillRaise(
    procedure
    begin
      WriteBytes(1);
    end,
    EResponseSizeLimitException);
end;

procedure TGraphResponseBufferTests.Write_SingleBlockLargerThanTheLimit_Raises;
begin
  Assert.WillRaise(
    procedure
    begin
      WriteBytes(OverTheLimit);
    end,
    EResponseSizeLimitException);
end;

procedure TGraphResponseBufferTests.Write_BlockThatPassesTheLimit_KeepsTheBytesBeforeIt;
begin
  WriteBytes(HalfTheLimit);

  Assert.WillRaise(
    procedure
    begin
      WriteBytes(BufferLimit);
    end,
    EResponseSizeLimitException);

  const ByteCount: Integer = Length(FBuffer.ToBytes);
  Assert.AreEqual(HalfTheLimit, ByteCount);
end;

procedure TGraphResponseBufferTests.GuardLimit_WithinTheLimit_DoesNotRaise;
begin
  WriteBytes(BufferLimit);

  Assert.WillNotRaise(
    procedure
    begin
      FBuffer.GuardLimit;
    end);
end;

procedure TGraphResponseBufferTests.GuardLimit_AfterARefusedWrite_Raises;
begin
  Assert.WillRaise(
    procedure
    begin
      WriteBytes(OverTheLimit);
    end,
    EResponseSizeLimitException);

  Assert.WillRaise(
    procedure
    begin
      FBuffer.GuardLimit;
    end,
    EResponseSizeLimitException);
end;

end.
