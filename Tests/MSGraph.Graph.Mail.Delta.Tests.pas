unit MSGraph.Graph.Mail.Delta.Tests;

interface

uses
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake,
  MSGraph.Graph.Mail.Interfaces,
  MSGraph.Graph.Mail.Types;

type
  [TestFixture]
  TMailDeltaSyncTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FMailClient: IMailClient;

    // Queues a sync of PageCount pages with one message each; the last page carries the delta link.
    procedure EnqueueSyncOfPages(const PageCount: Integer);
    // Queues PageCount pages that each point at a following page.
    procedure EnqueuePagesWithNextLink(const PageCount: Integer);

    class function NextLinkOfPage(const PageNumber: Integer): string; static;
    class function PageWithNextLink(const PageNumber: Integer): string; static;
    class function LastPage(const PageNumber: Integer): string; static;

  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure DeltaSyncMessagesPage_EmptyLink_RequestsTheFolderDelta;
    [Test]
    procedure DeltaSyncMessagesPage_PageWithNextLink_ReturnsChangesAndNextLink;
    [Test]
    procedure DeltaSyncMessagesPage_LastPage_ReturnsDeltaLinkWithoutNextLink;
    [Test]
    procedure DeltaSyncMessagesPage_NextLink_RequestsThatLink;
    [Test]
    procedure DeltaSyncMessagesPage_RemovedMessage_IsMarkedRemoved;
    [Test]
    procedure DeltaSyncMessagesPage_FollowedUntilTheDeltaLink_ReadsOnePagePerCall;
    [Test]
    procedure DeltaSyncMessagesPage_LinkOutsideGraph_RaisesWithoutRequest;

    [Test]
    procedure DeltaSyncMessages_SeveralPages_ReturnsEveryChangeAndTheDeltaLink;
    [Test]
    procedure DeltaSyncMessages_AsManyPagesAsTheLimit_ReturnsTheDeltaLink;
    [Test]
    procedure DeltaSyncMessages_MorePagesThanTheLimit_RaisesAtTheLimit;
    [Test]
    procedure DeltaSyncMessages_MorePagesThanTheDefaultLimit_RaisesAtTheDefaultLimit;
    [Test]
    [TestCase('Zero', '0')]
    [TestCase('Negative', '-1')]
    procedure DeltaSyncMessages_LimitBelowOne_UsesTheDefaultLimit(const MaxPages: Integer);

    [Test]
    procedure InitializeDeltaLink_SeveralPages_ReturnsTheDeltaLink;
    [Test]
    procedure InitializeDeltaLink_MorePagesThanTheLimit_RaisesAtTheLimit;
  end;

implementation

uses
  System.SysUtils,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Mail;

const
  DummyAccessToken = 'unit-test-token';
  InboxFolder = 'inbox';
  StatusOk = 200;
  DeltaUrl = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages/delta';
  FullSyncUrlStart = DeltaUrl + '?$select=';
  NextLinkFormat = DeltaUrl + '?$skiptoken=page%d';
  DeltaLink = DeltaUrl + '?$deltatoken=done';
  ForeignLink = 'https://files.example/v1.0/me/mailFolders/inbox/messages/delta';
  MessageIdFormat = 'AAMk%d';
  PageWithNextLinkFormat = '{"value":[{"id":"' + MessageIdFormat + '"}],"@odata.nextLink":"%s"}';
  LastPageFormat = '{"value":[{"id":"' + MessageIdFormat + '"}],"@odata.deltaLink":"' + DeltaLink + '"}';
  RemovedMessageId = 'AAMkRemoved';
  PageWithRemovedMessage = '{"value":[{"id":"' + RemovedMessageId + '","@removed":{"reason":"deleted"}}],' +
    '"@odata.deltaLink":"' + DeltaLink + '"}';
  FirstPage = 1;
  SecondPage = 2;
  ThreePages = 3;
  NoRequests = 0;
  OneRequest = 1;

{ TMailDeltaSyncTests }

procedure TMailDeltaSyncTests.Setup;
begin
  FFake        := TFakeGraphHttpTransport.Create;
  FGraphClient := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FMailClient  := TMailClient.Create(FGraphClient, True);
end;

procedure TMailDeltaSyncTests.TearDown;
begin
  FMailClient  := nil;
  FGraphClient := nil;
  FFake        := nil;
end;

class function TMailDeltaSyncTests.NextLinkOfPage(const PageNumber: Integer): string;
begin
  Result := Format(NextLinkFormat, [PageNumber + 1]);
end;

class function TMailDeltaSyncTests.PageWithNextLink(const PageNumber: Integer): string;
begin
  const NextLink = NextLinkOfPage(PageNumber);

  Result := Format(PageWithNextLinkFormat, [PageNumber, NextLink]);
end;

class function TMailDeltaSyncTests.LastPage(const PageNumber: Integer): string;
begin
  Result := Format(LastPageFormat, [PageNumber]);
end;

procedure TMailDeltaSyncTests.EnqueueSyncOfPages(const PageCount: Integer);
begin
  EnqueuePagesWithNextLink(PageCount - 1);

  FFake.EnqueueResponse(StatusOk, LastPage(PageCount));
end;

procedure TMailDeltaSyncTests.EnqueuePagesWithNextLink(const PageCount: Integer);
begin
  for var PageNumber := 1 to PageCount do
  begin
    FFake.EnqueueResponse(StatusOk, PageWithNextLink(PageNumber));
  end;
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_EmptyLink_RequestsTheFolderDelta;
begin
  FFake.EnqueueResponse(StatusOk, LastPage(FirstPage));

  FMailClient.DeltaSyncMessagesPage(InboxFolder, '');

  Assert.StartsWith(FullSyncUrlStart, FFake.LastRequest.Url);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_PageWithNextLink_ReturnsChangesAndNextLink;
begin
  FFake.EnqueueResponse(StatusOk, PageWithNextLink(FirstPage));

  const Page = FMailClient.DeltaSyncMessagesPage(InboxFolder, '');

  const ChangeCount: Integer = Length(Page.Changes);
  Assert.AreEqual(1, ChangeCount);
  Assert.AreEqual(Format(MessageIdFormat, [FirstPage]), Page.Changes[0].Message.Id);
  Assert.AreEqual(NextLinkOfPage(FirstPage), Page.NextLink);
  Assert.AreEqual('', Page.DeltaLink);
  Assert.IsTrue(Page.HasMore);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_LastPage_ReturnsDeltaLinkWithoutNextLink;
begin
  FFake.EnqueueResponse(StatusOk, LastPage(FirstPage));

  const Page = FMailClient.DeltaSyncMessagesPage(InboxFolder, '');

  Assert.AreEqual(DeltaLink, Page.DeltaLink);
  Assert.AreEqual('', Page.NextLink);
  Assert.IsFalse(Page.HasMore);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_NextLink_RequestsThatLink;
begin
  const NextLink = NextLinkOfPage(FirstPage);
  FFake.EnqueueResponse(StatusOk, LastPage(SecondPage));

  FMailClient.DeltaSyncMessagesPage(InboxFolder, NextLink);

  Assert.AreEqual(NextLink, FFake.LastRequest.Url);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_RemovedMessage_IsMarkedRemoved;
begin
  FFake.EnqueueResponse(StatusOk, PageWithRemovedMessage);

  const Page = FMailClient.DeltaSyncMessagesPage(InboxFolder, DeltaLink);

  Assert.IsTrue(Page.Changes[0].IsRemoved);
  Assert.AreEqual(RemovedMessageId, Page.Changes[0].Message.Id);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_FollowedUntilTheDeltaLink_ReadsOnePagePerCall;
begin
  EnqueueSyncOfPages(ThreePages);

  var ChangeCount := 0;
  var Page := FMailClient.DeltaSyncMessagesPage(InboxFolder, '');
  Inc(ChangeCount, Length(Page.Changes));
  Assert.AreEqual(OneRequest, FFake.RequestCount, 'one call reads one page');

  while Page.HasMore do
  begin
    const PageLink = Page.NextLink;
    Page := FMailClient.DeltaSyncMessagesPage(InboxFolder, PageLink);
    Inc(ChangeCount, Length(Page.Changes));
  end;

  Assert.AreEqual(ThreePages, FFake.RequestCount);
  Assert.AreEqual(ThreePages, ChangeCount);
  Assert.AreEqual(DeltaLink, Page.DeltaLink);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessagesPage_LinkOutsideGraph_RaisesWithoutRequest;
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessagesPage(InboxFolder, ForeignLink);
    end,
    EGraphApiException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessages_SeveralPages_ReturnsEveryChangeAndTheDeltaLink;
begin
  EnqueueSyncOfPages(ThreePages);

  const SyncResult = FMailClient.DeltaSyncMessages(InboxFolder, '');

  const ChangeCount: Integer = Length(SyncResult.Changes);
  Assert.AreEqual(ThreePages, ChangeCount);
  Assert.AreEqual(Format(MessageIdFormat, [ThreePages]), SyncResult.Changes[ThreePages - 1].Message.Id);
  Assert.AreEqual(DeltaLink, SyncResult.DeltaLink);
  Assert.AreEqual(NextLinkOfPage(SecondPage), FFake.LastRequest.Url);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessages_AsManyPagesAsTheLimit_ReturnsTheDeltaLink;
begin
  EnqueueSyncOfPages(ThreePages);

  const SyncResult = FMailClient.DeltaSyncMessages(InboxFolder, '', ThreePages);

  Assert.AreEqual(DeltaLink, SyncResult.DeltaLink);
  Assert.AreEqual(ThreePages, FFake.RequestCount);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessages_MorePagesThanTheLimit_RaisesAtTheLimit;
begin
  EnqueuePagesWithNextLink(ThreePages + 1);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessages(InboxFolder, '', ThreePages);
    end,
    EDeltaSyncLimitException);

  Assert.AreEqual(ThreePages, FFake.RequestCount, 'no request may follow the page limit');
end;

procedure TMailDeltaSyncTests.DeltaSyncMessages_MorePagesThanTheDefaultLimit_RaisesAtTheDefaultLimit;
begin
  FFake.EnqueueResponseTimes(StatusOk, PageWithNextLink(FirstPage), DefaultMaxDeltaSyncPages + 1);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessages(InboxFolder, '');
    end,
    EDeltaSyncLimitException);

  Assert.AreEqual(DefaultMaxDeltaSyncPages, FFake.RequestCount);
end;

procedure TMailDeltaSyncTests.DeltaSyncMessages_LimitBelowOne_UsesTheDefaultLimit(const MaxPages: Integer);
begin
  FFake.EnqueueResponseTimes(StatusOk, PageWithNextLink(FirstPage), DefaultMaxDeltaSyncPages + 1);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessages(InboxFolder, '', MaxPages);
    end,
    EDeltaSyncLimitException);

  Assert.AreEqual(DefaultMaxDeltaSyncPages, FFake.RequestCount);
end;

procedure TMailDeltaSyncTests.InitializeDeltaLink_SeveralPages_ReturnsTheDeltaLink;
begin
  EnqueueSyncOfPages(ThreePages);

  const ReturnedLink = FMailClient.InitializeDeltaLink(InboxFolder);

  Assert.AreEqual(DeltaLink, ReturnedLink);
  Assert.AreEqual(ThreePages, FFake.RequestCount);
end;

procedure TMailDeltaSyncTests.InitializeDeltaLink_MorePagesThanTheLimit_RaisesAtTheLimit;
begin
  EnqueuePagesWithNextLink(ThreePages + 1);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.InitializeDeltaLink(InboxFolder, ThreePages);
    end,
    EDeltaSyncLimitException);

  Assert.AreEqual(ThreePages, FFake.RequestCount);
end;

end.
