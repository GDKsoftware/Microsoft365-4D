unit MSGraph.Graph.Http.Download.Tests;

interface

uses
  System.Classes,
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake;

type
  // The calls that write a file, attachment or message to a stream of the caller.
  [TestFixture]
  TGraphStreamDownloadTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FDestination: TStringStream;

    procedure EnqueueContent;
    procedure AssertContentDownloadedFrom(const ExpectedUrl: string);

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure GetRawToStream_Success_WritesContentAndSendsAuthorizationOnly;
    [Test]
    procedure GetRawToStream_NonSuccess_RaisesGraphApiException;
    [Test]
    procedure GetRawToStream_EmptyAccessToken_RaisesWithoutRequest;

    [Test]
    procedure DownloadMessageMimeContent_RequestsTheRawValueOfTheMessage;
    [Test]
    procedure DownloadAttachmentContent_RequestsTheRawValueOfTheAttachment;
    [Test]
    procedure DownloadDriveItemToStream_RequestsTheContentOfTheItem;

    [Test]
    procedure DownloadContentToStream_WritesContentWithoutAuthorization;
    [Test]
    procedure DownloadContentToStream_EmptyUrl_RaisesWithoutRequest;
    [Test]
    procedure DownloadContentToStream_NotFound_RaisesNotFoundError;
  end;

implementation

uses
  System.SysUtils,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Mail.Interfaces,
  MSGraph.Graph.Mail,
  MSGraph.Graph.SharePoint.Types,
  MSGraph.Graph.SharePoint.Interfaces,
  MSGraph.Graph.SharePoint,
  MSGraph.Graph.Drive.Types,
  MSGraph.Graph.Drive.Interfaces,
  MSGraph.Graph.Drive.Exceptions,
  MSGraph.Graph.Drive;

const
  DummyAccessToken = 'unit-test-token';
  ExpectedAuthorization = 'Bearer ' + DummyAccessToken;
  HeaderAuthorization = 'Authorization';
  StatusOk = 200;
  StatusNotFound = 404;
  Content = 'file content';
  GraphBaseUrl = 'https://graph.microsoft.com/v1.0';
  MessageId = 'MSG-1';
  AttachmentId = 'ATT-1';
  SiteId = 'SITE-1';
  ItemId = 'ITEM-1';
  RawEndpoint = '/me/messages/' + MessageId + '/$value';
  MessageValueUrl = GraphBaseUrl + RawEndpoint;
  AttachmentValueUrl = GraphBaseUrl + '/me/messages/' + MessageId + '/attachments/' + AttachmentId + '/$value';
  DriveItemContentUrl = GraphBaseUrl + '/sites/' + SiteId + '/drive/items/' + ItemId + '/content';
  DownloadUrl = 'https://files.example/f1';
  NoRequests = 0;

{ TGraphStreamDownloadTests }

procedure TGraphStreamDownloadTests.Setup;
begin
  FFake        := TFakeGraphHttpTransport.Create;
  FGraphClient := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FDestination := TStringStream.Create('', TEncoding.UTF8);
end;

procedure TGraphStreamDownloadTests.TearDown;
begin
  FDestination.Free;
  FGraphClient.Free;
  FFake := nil;
end;

procedure TGraphStreamDownloadTests.EnqueueContent;
begin
  FFake.EnqueueBinaryResponse(StatusOk, TEncoding.UTF8.GetBytes(Content));
end;

procedure TGraphStreamDownloadTests.AssertContentDownloadedFrom(const ExpectedUrl: string);
begin
  Assert.AreEqual(Content, FDestination.DataString);
  Assert.AreEqual(ExpectedUrl, FFake.LastRequest.Url);
end;

procedure TGraphStreamDownloadTests.GetRawToStream_Success_WritesContentAndSendsAuthorizationOnly;
begin
  EnqueueContent;

  FGraphClient.GetRawToStream(RawEndpoint, FDestination);

  const HeaderCount: Integer = Length(FFake.LastRequest.Headers);
  AssertContentDownloadedFrom(MessageValueUrl);
  Assert.AreEqual(1, HeaderCount, 'the raw variant sends Authorization only');
  Assert.AreEqual(ExpectedAuthorization, FFake.HeaderValue(0, HeaderAuthorization));
end;

procedure TGraphStreamDownloadTests.GetRawToStream_NonSuccess_RaisesGraphApiException;
begin
  FFake.EnqueueBinaryResponse(StatusNotFound, nil);

  Assert.WillRaise(
    procedure
    begin
      FGraphClient.GetRawToStream(RawEndpoint, FDestination);
    end,
    EGraphApiException);

  Assert.AreEqual<Int64>(0, FDestination.Size);
end;

procedure TGraphStreamDownloadTests.GetRawToStream_EmptyAccessToken_RaisesWithoutRequest;
begin
  FGraphClient.SetAccessToken('');

  Assert.WillRaise(
    procedure
    begin
      FGraphClient.GetRawToStream(RawEndpoint, FDestination);
    end,
    EGraphApiException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TGraphStreamDownloadTests.DownloadMessageMimeContent_RequestsTheRawValueOfTheMessage;
begin
  const MailClient: IMailClient = TMailClient.Create(FGraphClient);
  EnqueueContent;

  MailClient.DownloadMessageMimeContent(MessageId, FDestination);

  AssertContentDownloadedFrom(MessageValueUrl);
end;

procedure TGraphStreamDownloadTests.DownloadAttachmentContent_RequestsTheRawValueOfTheAttachment;
begin
  const MailClient: IMailClient = TMailClient.Create(FGraphClient);
  EnqueueContent;

  MailClient.DownloadAttachmentContent(MessageId, AttachmentId, FDestination);

  AssertContentDownloadedFrom(AttachmentValueUrl);
end;

procedure TGraphStreamDownloadTests.DownloadDriveItemToStream_RequestsTheContentOfTheItem;
begin
  const SharePointClient: ISharePointClient = TSharePointClient.Create(FGraphClient);
  var Item := Default(TDriveItem);
  Item.Id := ItemId;
  EnqueueContent;

  SharePointClient.DownloadDriveItemToStream(SiteId, Item, FDestination);

  AssertContentDownloadedFrom(DriveItemContentUrl);
end;

procedure TGraphStreamDownloadTests.DownloadContentToStream_WritesContentWithoutAuthorization;
begin
  const Drive: IGraphDriveClient = TGraphDriveClient.Create(TGraphDriveConfig.ForMyDrive(DummyAccessToken), FFake);
  EnqueueContent;

  Drive.DownloadContentToStream(DownloadUrl, FDestination);

  AssertContentDownloadedFrom(DownloadUrl);
  Assert.AreEqual('', FFake.HeaderValue(0, HeaderAuthorization));
end;

procedure TGraphStreamDownloadTests.DownloadContentToStream_EmptyUrl_RaisesWithoutRequest;
begin
  const Drive: IGraphDriveClient = TGraphDriveClient.Create(TGraphDriveConfig.ForMyDrive(DummyAccessToken), FFake);

  Assert.WillRaise(
    procedure
    begin
      Drive.DownloadContentToStream('', FDestination);
    end,
    EGraphDriveValidationError);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TGraphStreamDownloadTests.DownloadContentToStream_NotFound_RaisesNotFoundError;
begin
  const Drive: IGraphDriveClient = TGraphDriveClient.Create(TGraphDriveConfig.ForMyDrive(DummyAccessToken), FFake);
  FFake.EnqueueBinaryResponse(StatusNotFound, nil);

  Assert.WillRaise(
    procedure
    begin
      Drive.DownloadContentToStream(DownloadUrl, FDestination);
    end,
    EGraphDriveNotFoundError);
end;

end.
