unit MSGraph.Graph.SharePoint.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake,
  MSGraph.Graph.SharePoint.Interfaces;

type
  [TestFixture]
  TSharePointClientTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FSharePointClient: ISharePointClient;

    procedure AssertRequestSelectsDownloadUrl;
  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure GetDriveItemContent_ResponseWithDownloadUrl_ReturnsDownloadUrl;
    [Test]
    procedure ListDriveItems_ResponseWithDownloadUrl_ReturnsDownloadUrl;
    [Test]
    procedure GetDriveItemContent_SelectsDownloadUrl;
    [Test]
    procedure ListDriveItems_SelectsDownloadUrl;
    [Test]
    procedure SearchDriveItems_SelectsDownloadUrl;
  end;

implementation

uses
  System.SysUtils,
  MSGraph.Graph.SharePoint;

const
  DummyAccessToken = 'unit-test-token';
  SiteId = 'contoso.sharepoint.com,site-guid,web-guid';
  FolderId = 'folder-id';
  ItemId = 'item-id';
  DownloadUrl = 'https://files.example/download/item-id';
  DownloadUrlKey = '@microsoft.graph.downloadUrl';
  DriveItemJson = '{"id":"' + ItemId + '","name":"Report.docx","size":42,' +
    '"file":{"mimeType":"application/vnd.openxmlformats-officedocument.wordprocessingml.document"},' +
    '"' + DownloadUrlKey + '":"' + DownloadUrl + '"}';
  DriveItemListJson = '{"value":[' + DriveItemJson + ']}';
  EmptyListJson = '{"value":[]}';
  SelectNotRequestingDownloadUrlFormat = '$select must request the download URL: %s';

procedure TSharePointClientTests.Setup;
begin
  FFake := TFakeGraphHttpTransport.Create;
  FGraphClient := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FSharePointClient := TSharePointClient.Create(FGraphClient, True);
end;

procedure TSharePointClientTests.TearDown;
begin
  FSharePointClient := nil;
  FGraphClient := nil;
  FFake := nil;
end;

procedure TSharePointClientTests.AssertRequestSelectsDownloadUrl;
begin
  const LastRequest = FFake.LastRequest;
  const RequestUrl = LastRequest.Url;
  const SelectsDownloadUrl = RequestUrl.Contains(DownloadUrlKey);

  Assert.IsTrue(SelectsDownloadUrl, Format(SelectNotRequestingDownloadUrlFormat, [RequestUrl]));
end;

procedure TSharePointClientTests.GetDriveItemContent_ResponseWithDownloadUrl_ReturnsDownloadUrl;
begin
  FFake.EnqueueResponse(200, DriveItemJson);

  const Item = FSharePointClient.GetDriveItemContent(SiteId, ItemId);

  Assert.AreEqual(DownloadUrl, Item.DownloadUrl);
end;

procedure TSharePointClientTests.ListDriveItems_ResponseWithDownloadUrl_ReturnsDownloadUrl;
begin
  FFake.EnqueueResponse(200, DriveItemListJson);

  const Items = FSharePointClient.ListDriveItems(SiteId, FolderId);

  Assert.AreEqual(1, Integer(Length(Items)));
  Assert.AreEqual(DownloadUrl, Items[0].DownloadUrl);
end;

procedure TSharePointClientTests.GetDriveItemContent_SelectsDownloadUrl;
begin
  FFake.EnqueueResponse(200, DriveItemJson);

  FSharePointClient.GetDriveItemContent(SiteId, ItemId);

  AssertRequestSelectsDownloadUrl;
end;

procedure TSharePointClientTests.ListDriveItems_SelectsDownloadUrl;
begin
  FFake.EnqueueResponse(200, EmptyListJson);

  FSharePointClient.ListDriveItems(SiteId, FolderId);

  AssertRequestSelectsDownloadUrl;
end;

procedure TSharePointClientTests.SearchDriveItems_SelectsDownloadUrl;
begin
  FFake.EnqueueResponse(200, EmptyListJson);

  FSharePointClient.SearchDriveItems(SiteId, 'report');

  AssertRequestSelectsDownloadUrl;
end;

end.
