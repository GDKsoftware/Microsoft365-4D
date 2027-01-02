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
    procedure GetDriveItemContent_DownloadUrlThatIsNoText_LeavesDownloadUrlEmpty;
    [Test]
    procedure GetDriveItemContent_SelectsDownloadUrl;
    [Test]
    procedure ListDriveItems_SelectsDownloadUrl;
    [Test]
    procedure SearchDriveItems_SelectsDownloadUrl;
    [Test]
    procedure GetDriveItemContent_IdsWithSlash_KeepEachIdInOneSegment;
    [Test]
    procedure ListDriveItems_FolderIdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure GetSitePageContent_PageIdWithSlash_KeepsIdInOneSegment;
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure GetSite_DotSiteId_RaisesWithoutRequest(const SiteId: string);
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure GetDriveItemContent_DotItemId_RaisesWithoutRequest(const ItemId: string);
  end;

implementation

uses
  System.SysUtils,
  MSGraph.Graph.Path,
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
  DriveItemWithNumericDownloadUrlJson = '{"id":"' + ItemId + '","name":"Report.docx","' + DownloadUrlKey + '":42}';
  EmptyListJson = '{"value":[]}';
  SelectNotRequestingDownloadUrlFormat = '$select must request the download URL: %s';
  IdWithSlash = 'AAA/BBB';
  SitesUrl = 'https://graph.microsoft.com/v1.0/sites';
  DriveItemUrlWithEncodedSlashes = SitesUrl + '/AAA%2FBBB/drive/items/AAA%2FBBB?';
  ChildrenUrlWithEncodedSlash = SitesUrl + '/root/drive/items/AAA%2FBBB/children?';
  SitePageUrlWithEncodedSlash = SitesUrl + '/root/pages/AAA%2FBBB/microsoft.graph.sitePage?';
  RootSite = 'root';
  NoRequests = 0;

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

procedure TSharePointClientTests.GetDriveItemContent_DownloadUrlThatIsNoText_LeavesDownloadUrlEmpty;
begin
  FFake.EnqueueResponse(200, DriveItemWithNumericDownloadUrlJson);

  const Item = FSharePointClient.GetDriveItemContent(SiteId, ItemId);

  Assert.IsEmpty(Item.DownloadUrl);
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

procedure TSharePointClientTests.GetDriveItemContent_IdsWithSlash_KeepEachIdInOneSegment;
begin
  FFake.EnqueueResponse(200, DriveItemJson);

  FSharePointClient.GetDriveItemContent(IdWithSlash, IdWithSlash);

  Assert.StartsWith(DriveItemUrlWithEncodedSlashes, FFake.LastRequest.Url);
end;

procedure TSharePointClientTests.ListDriveItems_FolderIdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, EmptyListJson);

  FSharePointClient.ListDriveItems(RootSite, IdWithSlash);

  Assert.StartsWith(ChildrenUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TSharePointClientTests.GetSitePageContent_PageIdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, '{}');

  FSharePointClient.GetSitePageContent(RootSite, IdWithSlash);

  Assert.StartsWith(SitePageUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TSharePointClientTests.GetSite_DotSiteId_RaisesWithoutRequest(const SiteId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FSharePointClient.GetSite(SiteId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TSharePointClientTests.GetDriveItemContent_DotItemId_RaisesWithoutRequest(const ItemId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FSharePointClient.GetDriveItemContent(SiteId, ItemId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TSharePointClientTests.SearchDriveItems_SelectsDownloadUrl;
begin
  FFake.EnqueueResponse(200, EmptyListJson);

  FSharePointClient.SearchDriveItems(SiteId, 'report');

  AssertRequestSelectsDownloadUrl;
end;

end.
