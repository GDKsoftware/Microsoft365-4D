unit MSGraph.Graph.Mail.Tests;

interface

uses
  System.JSON,
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake,
  MSGraph.Graph.Mail.Interfaces,
  MSGraph.Graph.Mail.Types;

type
  [TestFixture]
  TMailClientTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FMailClient: IMailClient;

    class function JsonString(const Obj: TJSONObject; const Name: string): string; static;
    procedure EnqueueCreateDraftResponses;
    class function NumberedHeaders(const Count: Integer): TArray<TMailHeader>; static;
    procedure CreateDraftWithHeaders(const Headers: TArray<TMailHeader>);
    procedure AssertHeaderRejected(const Headers: TArray<TMailHeader>;
      const ExpectedMessage: string);
    function RequestJsonAt(const RequestIndex: Integer): TJSONObject;
    function PostedDraftJson: TJSONObject;
    procedure EnqueueReplyResponses;
    function PostedForwardMessageJson(const Body: TJSONObject): TJSONObject;
    function ExtendedPropertyValue(const RequestIndex: Integer; const PropertyId: string): string;
    procedure EnqueuePageOfOneMessage(const HasNextLink: Boolean);
  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure CreateDraft_ComposesMessageBody;
    [Test]
    procedure CreateDraft_SharedMailbox_UsesDraftsFolderAndAnchorHeader;
    [Test]
    procedure AddAttachment_SendsBase64FileAttachment;
    [Test]
    procedure AddAttachmentAndGetId_ReturnsAttachmentId;
    [Test]
    procedure UnstubbedRequest_RaisesException;

    [Test]
    procedure CreateDraft_WithCustomHeaders_AddsInternetMessageHeaders;
    [Test]
    procedure CreateDraft_UppercaseXPrefix_IsAccepted;
    [Test]
    procedure CreateDraft_EmptyHeaderArray_OmitsInternetMessageHeaders;
    [Test]
    [TestCase('MissingXPrefix', 'Example-Id;42;Custom mail header "Example-Id" is not allowed: a custom header name must start with "x-".', ';')]
    [TestCase('EmptyName', '   ;42;A custom mail header name must not be empty.', ';')]
    [TestCase('NameWithColon', 'x-example-id:42;value;Custom mail header "x-example-id:42" must contain printable characters only, and no ":".', ';')]
    [TestCase('NameWithTrailingSpace', 'x-example-id ;42;Custom mail header "x-example-id " must contain printable characters only, and no ":".', ';')]
    [TestCase('ValueWithLineBreak', 'x-example-id;42' + #13#10 + 'x-injected: yes;The value of custom mail header "x-example-id" must not contain line breaks or control characters.', ';')]
    [TestCase('ValueWithDeleteCharacter', 'x-example-id;42' + #127 + ';The value of custom mail header "x-example-id" must not contain line breaks or control characters.', ';')]
    [TestCase('ValueWithUnicodeSeparator', 'x-example-id;42' + #$2028 + 'more;The value of custom mail header "x-example-id" must not contain line breaks or control characters.', ';')]
    procedure CreateDraft_InvalidHeader_RaisesReadableException(const Name, Value, ExpectedMessage: string);
    [Test]
    procedure CreateDraft_DuplicateHeaderName_RaisesReadableException;
    [Test]
    procedure CreateDraft_DuplicateAfterOtherHeaders_RaisesReadableException;
    [Test]
    procedure CreateDraft_MoreThanFiveHeaders_RaisesReadableException;
    [Test]
    procedure CreateDraft_FiveHeaders_IsAccepted;
    [Test]
    procedure UpdateDraft_OmitsInternetMessageHeaders;
    [Test]
    procedure CreateDraft_ResponseWithSubject_ReturnsSubject;
    [Test]
    procedure UpdateDraft_ResponseWithSubject_ReturnsSubject;

    [Test]
    procedure CreateReplyDraft_ReplyAll_MarksOriginalAsRepliedToAll;
    [Test]
    procedure CreateReplyDraft_ReplyToSender_MarksOriginalAsRepliedToSender;
    [Test]
    procedure CreateReplyDraft_MarkOriginalDisabled_SkipsLastVerbPatch;
    [Test]
    procedure CreateReplyDraft_PlainText_QuotesOriginalAsPlainText;
    [Test]
    procedure SetMessageLastVerb_SendsExecutionTimeInUtc;
    [Test]
    procedure ForwardMessage_MarksOriginalAsForwarded;

    [Test]
    [TestCase('Html', 'Html,outlook.body-content-type="html"')]
    [TestCase('Text', 'Text,outlook.body-content-type="text"')]
    procedure GetMessage_BodyFormat_SendsPreferHeader(const BodyFormat: TMailBodyFormat;
      const ExpectedPrefer: string);
    [Test]
    procedure GetMessage_IncludeUniqueBody_SelectsAndReadsUniqueBody;
    [Test]
    procedure GetMessage_WithoutUniqueBody_DoesNotSelectUniqueBody;
    [Test]
    procedure CreateForwardDraft_PostsRecipientsAndQuotedOriginal;
    [Test]
    procedure CreateForwardDraft_PlainText_QuotesOriginalAsPlainText;
    [Test]
    procedure CreateForwardDraft_MarksOriginalAsForwarded;
    [Test]
    procedure CreateForwardDraft_NoRecipients_RaisesBeforeAnyRequest;

    [Test]
    [TestCase('FileAttachment', '#microsoft.graph.fileAttachment,File')]
    [TestCase('MissingType', ',File')]
    [TestCase('ItemAttachment', '#microsoft.graph.itemAttachment,Item')]
    [TestCase('ReferenceAttachment', '#microsoft.graph.referenceAttachment,Reference')]
    [TestCase('UnknownType', '#microsoft.graph.somethingElse,Unknown')]
    procedure FromODataType_PerAttachmentType_ReturnsKind(const ODataType: string;
      const Expected: TMailAttachmentKind);
    [Test]
    procedure GetAttachmentContent_FileAttachment_ReturnsContentBytes;
    [Test]
    procedure GetAttachmentContent_ItemAttachment_ReturnsMimeContent;
    [Test]
    [TestCase('ReferenceAttachment', '#microsoft.graph.referenceAttachment')]
    [TestCase('UnknownType', '#microsoft.graph.somethingElse')]
    procedure GetAttachmentContent_NoDownloadableContent_Raises(const ODataType: string);

    [Test]
    [TestCase('FewerThanTopWithNextLink', '20,True')]
    [TestCase('FewerThanTopWithoutNextLink', '20,False')]
    [TestCase('TopReachedWithNextLink', '1,True')]
    [TestCase('TopReachedWithoutNextLink', '1,False')]
    procedure SearchMessages_PageOfOneMessage_HasMoreFollowsNextLink(const Top: Integer;
      const HasNextLink: Boolean);
    [Test]
    [TestCase('FewerThanTopWithNextLink', '20,True')]
    [TestCase('FewerThanTopWithoutNextLink', '20,False')]
    [TestCase('TopReachedWithNextLink', '1,True')]
    [TestCase('TopReachedWithoutNextLink', '1,False')]
    procedure ListFolderMessages_PageOfOneMessage_HasMoreFollowsNextLink(const Top: Integer;
      const HasNextLink: Boolean);

    [Test]
    procedure ListMailFolders_ParentIdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure GetMessage_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure ListMailFolders_DotParentId_RaisesWithoutRequest(const ParentFolderId: string);
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    procedure DeleteDraft_DotMessageId_RaisesWithoutRequest(const MessageId: string);
    [Test]
    procedure SearchMessages_SharedMailbox_KeepsAddressInOneSegment;

    [Test]
    procedure DeltaSyncMessages_GraphDeltaLink_RequestsThatLink;
    [Test]
    [TestCase('OtherHost', 'https://files.example/v1.0/me/mailFolders/inbox/messages/delta')]
    [TestCase('HostWithGraphPrefix', 'https://graph.microsoft.com.files.example/v1.0/delta')]
    [TestCase('GraphHostAsUserInfo', 'https://graph.microsoft.com@files.example/v1.0/delta')]
    [TestCase('PlainHttp', 'http://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages/delta')]
    [TestCase('RelativePath', '/me/mailFolders/inbox/messages/delta')]
    procedure DeltaSyncMessages_LinkOutsideGraph_RaisesWithoutRequest(const DeltaLink: string);
    [Test]
    procedure DeltaSyncMessages_NextLinkOutsideGraph_RaisesAfterFirstPage;
  end;

implementation

uses
  System.SysUtils,
  System.DateUtils,
  System.NetEncoding,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.JsonHelper,
  MSGraph.Graph.Path,
  MSGraph.Graph.Mail;

const
  DummyAccessToken = 'unit-test-token';
  SharedMailbox = 'shared@example.com';
  EncodedSharedMailbox = 'shared%40example.com';
  Recipient = 'to@example.com';
  DraftSubject = 'Subject';
  DraftBody = 'Body';
  SignatureResponse = '{}';
  DraftCreatedResponse = '{"id":"AAMkHeaders"}';
  DraftId = 'AAMkDraft';
  DraftWithSubjectResponse = '{"id":"' + DraftId + '","subject":"' + DraftSubject + '"}';
  SubjectFromResponse = 'subject must come from the response';
  DraftRequestIndex = 1;
  DraftRequestCount = 2;
  RejectedBeforeRequest = 'an invalid header must be rejected before any request';
  InternetMessageHeadersKey = 'internetMessageHeaders';
  OriginalMessageId = 'AAMkOriginal';
  OriginalMessageResponse = '{"id":"AAMkOriginal","subject":"Question","from":{"emailAddress":' +
    '{"name":"Jane","address":"jane@example.com"}},"receivedDateTime":"2026-09-10T07:46:38Z",' +
    '"body":{"contentType":"html","content":"<p>Hi</p>"}}';
  ReplyDraftResponse = '{"id":"AAMkReply"}';
  ReplyBody = '<p>Answer</p>';
  EmptyJsonResponse = '{}';
  ExtendedPropertiesKey = 'singleValueExtendedProperties';
  ExtendedPropertyIdKey = 'id';
  ExtendedPropertyValueKey = 'value';
  IconIndexId = 'Integer 0x1080';
  IconReplied = '261';
  IconForwarded = '262';
  LastVerbExecutedId = 'Integer 0x1081';
  LastVerbExecutionTimeId = 'SystemTime 0x1082';
  UtcSuffix = 'Z';
  VerbReplyToSender = '102';
  VerbReplyToAll = '103';
  VerbForward = '104';
  ReplyRequestCount = 3;
  ReplyWithoutMarkerRequestCount = 2;
  LastVerbRequestIndex = 2;
  PreferHeaderName = 'Prefer';
  UniqueBodyMessageResponse = '{"id":"AAMkOriginal","subject":"Question",' +
    '"body":{"contentType":"text","content":"Answer\r\n\r\nFrom: Jane\r\nHi"},' +
    '"uniqueBody":{"contentType":"text","content":"Answer"}}';
  UniqueBodyField = 'uniqueBody';
  ForwardDraftResponse = '{"id":"AAMkForward","subject":"FW: Question"}';
  ForwardBody = '<div>Can you pick this up?</div>';
  ForwardRecipient = 'colleague@example.com';
  ForwardCcRecipient = 'manager@example.com';
  ForwardRequestIndex = 1;
  ForwardRequestCount = 3;
  OriginalBodyContent = '<p>Hi</p>';
  OriginalTextMessageResponse = '{"id":"AAMkOriginal","subject":"Question","from":{"emailAddress":' +
    '{"name":"Jane","address":"jane@example.com"}},"receivedDateTime":"2026-09-10T07:46:38Z",' +
    '"body":{"contentType":"text","content":"Hi"}}';
  OriginalTextBodyContent = 'Hi';
  PreferTextValue = 'outlook.body-content-type="text"';
  PlainTextReplyBody = 'See below';
  PlainTextQuoteLines: array[0..6] of string = (
    PlainTextReplyBody,
    '',
    '---',
    'From: jane@example.com',
    'Subject: Question',
    '',
    OriginalTextBodyContent);
  ReplyPostRequestIndex = 1;
  AttachmentMessageId = 'MSG-1';
  AttachmentId = 'ATT-1';
  FileAttachmentContentBytes = 'SGVsbG8=';
  FileAttachmentResponse = '{"@odata.type":"#microsoft.graph.fileAttachment","id":"' + AttachmentId + '",' +
    '"name":"note.txt","contentType":"text/plain","contentBytes":"' + FileAttachmentContentBytes + '"}';
  ItemAttachmentResponse = '{"@odata.type":"#microsoft.graph.itemAttachment","id":"' + AttachmentId + '",' +
    '"name":"Forwarded message","contentType":null}';
  UndownloadableAttachmentResponseFormat = '{"@odata.type":"%s","id":"' + AttachmentId + '","name":"Link"}';
  AttachedMimeMessage = 'Subject: Forwarded message'#13#10#13#10'Hello';
  MimeMessageContentType = 'message/rfc822';
  RawValueRequestIndex = 1;
  RawValueUrlSuffix = '/me/messages/' + AttachmentMessageId + '/attachments/' + AttachmentId + '/$value';
  UnexpectedUrlFormat = 'unexpected url: %s';
  GraphBaseUrl = 'https://graph.microsoft.com/v1.0';
  IdWithSlash = 'AAA/BBB';
  EmptyListResponse = '{"value":[]}';
  NoRequests = 0;
  InboxFolder = 'inbox';
  GraphDeltaLink = GraphBaseUrl + '/me/mailFolders/inbox/messages/delta?$deltatoken=abc';
  DeltaPageResponse = '{"value":[],"@odata.deltaLink":"' + GraphDeltaLink + '"}';
  PageWithForeignNextLinkResponse = '{"value":[],"@odata.nextLink":"https://files.example/v1.0/next"}';
  HasMoreFollowsNextLink = 'only @odata.nextLink decides whether there is more';
  SingleMessageArray = '"value":[{"id":"AAMk1"}]';
  SinglePageResponse = '{' + SingleMessageArray + '}';
  FirstOfMorePagesResponse = '{' + SingleMessageArray + ',' +
    '"@odata.nextLink":"https://graph.microsoft.com/v1.0/me/messages?$skip=1"}';

class function TMailClientTests.JsonString(const Obj: TJSONObject; const Name: string): string;
begin
  Result := '';
  if not Assigned(Obj) then
    Exit;

  const Value = Obj.Values[Name];
  if Assigned(Value) then
    Result := Value.Value;
end;

procedure TMailClientTests.EnqueueCreateDraftResponses;
begin
  FFake.EnqueueResponse(200, SignatureResponse);
  FFake.EnqueueResponse(201, DraftCreatedResponse);
end;

class function TMailClientTests.NumberedHeaders(const Count: Integer): TArray<TMailHeader>;
begin
  SetLength(Result, Count);
  for var Index := 0 to High(Result) do
  begin
    Result[Index] := TMailHeader.Create('x-example-' + Index.ToString, Index.ToString);
  end;
end;

procedure TMailClientTests.CreateDraftWithHeaders(const Headers: TArray<TMailHeader>);
begin
  FMailClient.CreateDraft(DraftSubject, DraftBody, [Recipient], [], [], False, Headers);
end;

procedure TMailClientTests.AssertHeaderRejected(const Headers: TArray<TMailHeader>;
  const ExpectedMessage: string);
begin
  Assert.WillRaiseWithMessage(
    procedure
    begin
      CreateDraftWithHeaders(Headers);
    end,
    EInvalidMailHeaderException,
    ExpectedMessage);

  Assert.AreEqual(0, FFake.RequestCount, RejectedBeforeRequest);
end;

function TMailClientTests.RequestJsonAt(const RequestIndex: Integer): TJSONObject;
begin
  const Posted = FFake.RequestAt(RequestIndex);
  const Parsed = TJSONObject.ParseJSONValue(Posted.Body);
  if Parsed is TJSONObject then
    Result := TJSONObject(Parsed)
  else
  begin
    Parsed.Free;
    Result := nil;
  end;

  Assert.IsNotNull(Result, 'body is not a JSON object: ' + Posted.Body);
end;

function TMailClientTests.PostedDraftJson: TJSONObject;
begin
  Assert.AreEqual(DraftRequestCount, FFake.RequestCount,
    'CreateDraft fetches the signature first, then posts the draft');
  Result := RequestJsonAt(DraftRequestIndex);
end;

procedure TMailClientTests.EnqueueReplyResponses;
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);
  FFake.EnqueueResponse(201, ReplyDraftResponse);
  FFake.EnqueueResponse(200, EmptyJsonResponse);
end;

function TMailClientTests.PostedForwardMessageJson(const Body: TJSONObject): TJSONObject;
begin
  Result := TGraphJson.GetObject(Body, 'message');
  Assert.IsNotNull(Result, 'createForward takes the draft content in a message object');
end;

function TMailClientTests.ExtendedPropertyValue(const RequestIndex: Integer;
  const PropertyId: string): string;
begin
  Result := '';

  const Body = RequestJsonAt(RequestIndex);
  try
    const Properties = TGraphJson.GetArray(Body, ExtendedPropertiesKey);
    Assert.IsNotNull(Properties, Format('the patch must carry %s', [ExtendedPropertiesKey]));

    for var ExtendedProperty in Properties do
    begin
      const PropertyObject = ExtendedProperty as TJSONObject;
      const IsRequestedProperty = (JsonString(PropertyObject, ExtendedPropertyIdKey) = PropertyId);
      if IsRequestedProperty then
      begin
        Result := JsonString(PropertyObject, ExtendedPropertyValueKey);
        Break;
      end;
    end;
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.Setup;
begin
  FFake := TFakeGraphHttpTransport.Create;
  FGraphClient := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FMailClient := TMailClient.Create(FGraphClient, True);
end;

procedure TMailClientTests.TearDown;
begin
  FMailClient := nil;
  FGraphClient := nil;
  FFake := nil;
end;

procedure TMailClientTests.CreateDraft_ComposesMessageBody;
begin
  FFake.EnqueueResponse(200, '{}');
  FFake.EnqueueResponse(201, '{"id":"AAMkTest123"}');

  const Draft = FMailClient.CreateDraft('Quarterly report', '<p>Hello</p>',
    [Recipient], [], [], True);

  Assert.AreEqual('AAMkTest123', Draft.Id, 'id must come from the response');

  const Posted = FFake.RequestAt(DraftRequestIndex);
  Assert.AreEqual('POST', Posted.Method);
  Assert.IsTrue(Posted.Url.EndsWith('/me/messages'), 'unexpected url: ' + Posted.Url);

  const Body = PostedDraftJson;
  try
    Assert.AreEqual('Quarterly report', JsonString(Body, 'subject'));

    const BodyObj = TGraphJson.GetObject(Body, 'body');
    Assert.IsNotNull(BodyObj, 'body object is missing');
    Assert.AreEqual('HTML', JsonString(BodyObj, 'contentType'));
    Assert.AreEqual('<p>Hello</p>', JsonString(BodyObj, 'content'));

    const Recipients = TGraphJson.GetArray(Body, 'toRecipients');
    Assert.IsNotNull(Recipients, 'toRecipients is missing');
    Assert.AreEqual(1, Recipients.Count);

    const Email = TGraphJson.GetObject(TGraphJson.ArrayItem(Recipients, 0), 'emailAddress');
    Assert.AreEqual(Recipient, JsonString(Email, 'address'));

    Assert.IsNull(TGraphJson.GetArray(Body, 'ccRecipients'), 'an empty cc must not appear in the body');
    Assert.IsNull(TGraphJson.GetArray(Body, 'bccRecipients'), 'an empty bcc must not appear in the body');
    Assert.IsNull(TGraphJson.GetArray(Body, InternetMessageHeadersKey),
      'a call without custom headers must not add internetMessageHeaders');
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateDraft_SharedMailbox_UsesDraftsFolderAndAnchorHeader;
begin
  FGraphClient.MailboxAddress := SharedMailbox;

  FFake.EnqueueResponse(200, '{}');
  FFake.EnqueueResponse(201, '{"id":"AAMkShared"}');

  FMailClient.CreateDraft(DraftSubject, DraftBody, [Recipient], [], [], False);

  const Posted = FFake.RequestAt(DraftRequestIndex);
  Assert.IsTrue(Posted.Url.EndsWith('/users/' + EncodedSharedMailbox + '/mailFolders/Drafts/messages'),
    'unexpected url: ' + Posted.Url);
  Assert.AreEqual(SharedMailbox, FFake.HeaderValue(1, 'X-AnchorMailbox'),
    'a shared mailbox must send an anchor header');
end;

procedure TMailClientTests.AddAttachment_SendsBase64FileAttachment;
begin
  FFake.EnqueueResponse(201, '{"id":"attachment-1"}');

  Assert.IsTrue(FMailClient.AddAttachment('MSG-1', 'note.txt', 'text/plain',
    TEncoding.UTF8.GetBytes('Hello')));

  Assert.AreEqual(1, FFake.RequestCount);

  const Posted = FFake.RequestAt(0);
  Assert.AreEqual('POST', Posted.Method);
  Assert.IsTrue(Posted.Url.EndsWith('/me/messages/MSG-1/attachments'), 'unexpected url: ' + Posted.Url);

  const Body = RequestJsonAt(0);
  try
    Assert.AreEqual('#microsoft.graph.fileAttachment', JsonString(Body, '@odata.type'));
    Assert.AreEqual('note.txt', JsonString(Body, 'name'));
    Assert.AreEqual('text/plain', JsonString(Body, 'contentType'));
    Assert.AreEqual('SGVsbG8=', JsonString(Body, 'contentBytes'));
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.AddAttachmentAndGetId_ReturnsAttachmentId;
begin
  FFake.EnqueueResponse(201, '{"id":"attachment-1"}');

  const AttachmentId = FMailClient.AddAttachmentAndGetId('MSG-1', 'note.txt', 'text/plain', TEncoding.UTF8.GetBytes('Hello'));

  Assert.AreEqual('attachment-1', AttachmentId);
end;

procedure TMailClientTests.UnstubbedRequest_RaisesException;
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.SendDraft('MSG-1');
    end,
    Exception,
    'a request without a stubbed response must not pass silently');
end;

procedure TMailClientTests.CreateDraft_WithCustomHeaders_AddsInternetMessageHeaders;
begin
  EnqueueCreateDraftResponses;

  CreateDraftWithHeaders([TMailHeader.Create('x-example-id', '42'),
    TMailHeader.Create('x-example-source', 'integration')]);

  const Body = PostedDraftJson;
  try
    const Headers = TGraphJson.GetArray(Body, InternetMessageHeadersKey);
    Assert.IsNotNull(Headers, 'internetMessageHeaders is missing');
    Assert.AreEqual(2, Headers.Count);

    const First = TGraphJson.ArrayItem(Headers, 0);
    Assert.IsTrue(JsonString(First, 'name') = 'x-example-id', 'unexpected first header name');
    Assert.IsTrue(JsonString(First, 'value') = '42', 'unexpected first header value');

    const Second = TGraphJson.ArrayItem(Headers, 1);
    Assert.IsTrue(JsonString(Second, 'name') = 'x-example-source', 'unexpected second header name');
    Assert.IsTrue(JsonString(Second, 'value') = 'integration', 'unexpected second header value');
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateDraft_UppercaseXPrefix_IsAccepted;
begin
  EnqueueCreateDraftResponses;

  CreateDraftWithHeaders([TMailHeader.Create('X-Example-Id', '42')]);

  const Body = PostedDraftJson;
  try
    const Headers = TGraphJson.GetArray(Body, InternetMessageHeadersKey);
    Assert.IsNotNull(Headers, 'the prefix check must be case insensitive');
    Assert.AreEqual(1, Headers.Count);

    const PostedName = JsonString(TGraphJson.ArrayItem(Headers, 0), 'name');
    Assert.IsTrue(PostedName = 'X-Example-Id',
      'the name must be sent exactly as supplied, but was: ' + PostedName);
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateDraft_EmptyHeaderArray_OmitsInternetMessageHeaders;
begin
  EnqueueCreateDraftResponses;

  CreateDraftWithHeaders([]);

  const Body = PostedDraftJson;
  try
    Assert.IsNull(TGraphJson.GetArray(Body, InternetMessageHeadersKey),
      'an empty header array must not appear in the body');
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateDraft_InvalidHeader_RaisesReadableException(const Name, Value,
  ExpectedMessage: string);
begin
  AssertHeaderRejected([TMailHeader.Create(Name, Value)], ExpectedMessage);
end;

procedure TMailClientTests.CreateDraft_DuplicateHeaderName_RaisesReadableException;
begin
  AssertHeaderRejected([TMailHeader.Create('x-example-id', '1'), TMailHeader.Create('X-Example-Id', '2')],
    'Custom mail header "x-example-id" is specified more than once.');
end;

procedure TMailClientTests.CreateDraft_DuplicateAfterOtherHeaders_RaisesReadableException;
begin
  AssertHeaderRejected([TMailHeader.Create('x-example-a', '1'), TMailHeader.Create('x-example-b', '2'),
    TMailHeader.Create('x-example-b', '3')],
    'Custom mail header "x-example-b" is specified more than once.');
end;

procedure TMailClientTests.CreateDraft_MoreThanFiveHeaders_RaisesReadableException;
begin
  AssertHeaderRejected(NumberedHeaders(6),
    'A message accepts at most 5 custom mail headers, but 6 were supplied.');
end;

procedure TMailClientTests.CreateDraft_FiveHeaders_IsAccepted;
begin
  EnqueueCreateDraftResponses;

  CreateDraftWithHeaders(NumberedHeaders(5));

  const Body = PostedDraftJson;
  try
    const Headers = TGraphJson.GetArray(Body, InternetMessageHeadersKey);
    Assert.IsNotNull(Headers, 'five headers is the documented maximum and must be accepted');
    Assert.AreEqual(5, Headers.Count);
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.UpdateDraft_OmitsInternetMessageHeaders;
begin
  FFake.EnqueueResponse(200, '{"id":"MSG-1"}');

  FMailClient.UpdateDraft('MSG-1', DraftSubject, DraftBody, [Recipient], [], [], False);

  Assert.AreEqual('PATCH', FFake.LastRequest.Method);

  const Body = RequestJsonAt(0);
  try
    Assert.IsNull(TGraphJson.GetArray(Body, InternetMessageHeadersKey),
      'Graph accepts internetMessageHeaders only when creating a message, not on a patch');
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateDraft_ResponseWithSubject_ReturnsSubject;
begin
  FFake.EnqueueResponse(200, SignatureResponse);
  FFake.EnqueueResponse(201, DraftWithSubjectResponse);

  const Draft = FMailClient.CreateDraft(DraftSubject, DraftBody, [Recipient], [], [], False);

  Assert.AreEqual(DraftSubject, Draft.Subject, SubjectFromResponse);
end;

procedure TMailClientTests.UpdateDraft_ResponseWithSubject_ReturnsSubject;
begin
  FFake.EnqueueResponse(200, DraftWithSubjectResponse);

  const Draft = FMailClient.UpdateDraft(DraftId, DraftSubject, DraftBody, [Recipient], [], [], False);

  Assert.AreEqual(DraftSubject, Draft.Subject, SubjectFromResponse);
end;

procedure TMailClientTests.CreateReplyDraft_ReplyAll_MarksOriginalAsRepliedToAll;
begin
  EnqueueReplyResponses;

  FMailClient.CreateReplyDraft(OriginalMessageId, ReplyBody, [], True);

  Assert.AreEqual(ReplyRequestCount, FFake.RequestCount,
    'a reply reads the original, posts the reply and then marks the original');

  const Patched = FFake.RequestAt(LastVerbRequestIndex);
  Assert.AreEqual('PATCH', Patched.Method);
  Assert.IsTrue(Patched.Url.EndsWith(Format('/me/messages/%s', [OriginalMessageId])),
    Format('the last verb belongs on the original message: %s', [Patched.Url]));
  Assert.AreEqual(VerbReplyToAll, ExtendedPropertyValue(LastVerbRequestIndex, LastVerbExecutedId),
    'reply all must be recorded as MAPI verb 103');
  Assert.AreEqual(IconReplied, ExtendedPropertyValue(LastVerbRequestIndex, IconIndexId),
    'Outlook draws the reply arrow in the message list from the icon index');
end;

procedure TMailClientTests.CreateReplyDraft_ReplyToSender_MarksOriginalAsRepliedToSender;
begin
  EnqueueReplyResponses;

  FMailClient.CreateReplyDraft(OriginalMessageId, ReplyBody, [], True, False);

  Assert.AreEqual(VerbReplyToSender, ExtendedPropertyValue(LastVerbRequestIndex, LastVerbExecutedId),
    'a reply to the sender only must be recorded as MAPI verb 102');
  Assert.AreEqual(IconReplied, ExtendedPropertyValue(LastVerbRequestIndex, IconIndexId),
    'both reply verbs share the same replied icon');
end;

procedure TMailClientTests.CreateReplyDraft_MarkOriginalDisabled_SkipsLastVerbPatch;
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);
  FFake.EnqueueResponse(201, ReplyDraftResponse);

  FMailClient.CreateReplyDraft(OriginalMessageId, ReplyBody, [], True, True, False);

  Assert.AreEqual(ReplyWithoutMarkerRequestCount, FFake.RequestCount,
    'without marking, a reply only reads the original and posts the reply');
end;

procedure TMailClientTests.CreateReplyDraft_PlainText_QuotesOriginalAsPlainText;
begin
  FFake.EnqueueResponse(200, OriginalTextMessageResponse);
  FFake.EnqueueResponse(201, ReplyDraftResponse);

  FMailClient.CreateReplyDraft(OriginalMessageId, PlainTextReplyBody, [], False, True, False);

  Assert.AreEqual(PreferTextValue, FFake.HeaderValue(0, PreferHeaderName),
    'a plain text reply reads the original as plain text, so no markup ends up in the quote');

  const Body = RequestJsonAt(ReplyPostRequestIndex);
  try
    const MessageJson = TGraphJson.GetObject(Body, 'message');
    const BodyJson = TGraphJson.GetObject(MessageJson, 'body');
    const Expected = string.Join(#13#10, PlainTextQuoteLines);
    Assert.AreEqual(Expected, TGraphJson.GetString(BodyJson, 'content'));
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.SetMessageLastVerb_SendsExecutionTimeInUtc;
begin
  FFake.EnqueueResponse(200, EmptyJsonResponse);

  Assert.IsTrue(FMailClient.SetMessageLastVerb(OriginalMessageId, TMailLastVerb.ReplyToSender));

  const ExecutedAt = ExtendedPropertyValue(0, LastVerbExecutionTimeId);
  const IsUtc = ExecutedAt.EndsWith(UtcSuffix);
  Assert.IsTrue(IsUtc, Format('the execution time must be in UTC: %s', [ExecutedAt]));

  const Parsed = ISO8601ToDate(ExecutedAt, True);
  const IsValidTimestamp = (Parsed > 0);
  Assert.IsTrue(IsValidTimestamp,
    Format('the execution time must be a valid ISO 8601 timestamp: %s', [ExecutedAt]));
end;

procedure TMailClientTests.ForwardMessage_MarksOriginalAsForwarded;
begin
  FFake.EnqueueResponse(202, EmptyJsonResponse);
  FFake.EnqueueResponse(200, EmptyJsonResponse);

  Assert.IsTrue(FMailClient.ForwardMessage(OriginalMessageId, 'FYI', [Recipient]));

  Assert.AreEqual(VerbForward, ExtendedPropertyValue(1, LastVerbExecutedId),
    'a forward must be recorded as MAPI verb 104');
  Assert.AreEqual(IconForwarded, ExtendedPropertyValue(1, IconIndexId),
    'a forward carries its own icon index');
end;

procedure TMailClientTests.GetMessage_BodyFormat_SendsPreferHeader(const BodyFormat: TMailBodyFormat;
  const ExpectedPrefer: string);
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);

  FMailClient.GetMessage(OriginalMessageId, BodyFormat);

  Assert.AreEqual(ExpectedPrefer, FFake.HeaderValue(0, PreferHeaderName),
    'Graph converts the body only when the Prefer header asks for it');
end;

procedure TMailClientTests.GetMessage_IncludeUniqueBody_SelectsAndReadsUniqueBody;
begin
  FFake.EnqueueResponse(200, UniqueBodyMessageResponse);

  const MailMessage = FMailClient.GetMessage(OriginalMessageId, TMailBodyFormat.Text, True);

  const RequestedUrl = FFake.RequestAt(0).Url;
  Assert.IsTrue(RequestedUrl.Contains(UniqueBodyField),
    Format('uniqueBody is only returned when selected: %s', [RequestedUrl]));
  Assert.AreEqual('Answer', MailMessage.UniqueBody);
  Assert.IsTrue(MailMessage.Body.Contains('From: Jane'), 'the full body stays available next to the unique body');
end;

procedure TMailClientTests.GetMessage_WithoutUniqueBody_DoesNotSelectUniqueBody;
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);

  const MailMessage = FMailClient.GetMessage(OriginalMessageId, TMailBodyFormat.Html);

  const RequestedUrl = FFake.RequestAt(0).Url;
  Assert.IsFalse(RequestedUrl.Contains(UniqueBodyField),
    Format('uniqueBody doubles the payload and must be opt-in: %s', [RequestedUrl]));
  Assert.AreEqual('', MailMessage.UniqueBody);
end;

procedure TMailClientTests.CreateForwardDraft_PostsRecipientsAndQuotedOriginal;
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);
  FFake.EnqueueResponse(201, ForwardDraftResponse);
  FFake.EnqueueResponse(200, EmptyJsonResponse);

  const Draft = FMailClient.CreateForwardDraft(OriginalMessageId, ForwardBody,
                                               [ForwardRecipient], [ForwardCcRecipient], True);

  Assert.AreEqual('AAMkForward', Draft.Id);
  Assert.AreEqual(ForwardRequestCount, FFake.RequestCount,
    'a forward reads the original, creates the draft and then marks the original');

  const Posted = FFake.RequestAt(ForwardRequestIndex);
  const ExpectedPath = Format('/me/messages/%s/createForward', [OriginalMessageId]);
  Assert.AreEqual('POST', Posted.Method);
  Assert.IsTrue(Posted.Url.EndsWith(ExpectedPath),
    Format('a forward draft is created with createForward, never with forward: %s', [Posted.Url]));

  const Body = RequestJsonAt(ForwardRequestIndex);
  try
    const MessageJson = PostedForwardMessageJson(Body);
    const ToRecipients = TGraphJson.GetArray(MessageJson, 'toRecipients');
    const CcRecipients = TGraphJson.GetArray(MessageJson, 'ccRecipients');
    Assert.AreEqual(1, ToRecipients.Count);
    Assert.AreEqual(1, CcRecipients.Count);

    const BodyJson = TGraphJson.GetObject(MessageJson, 'body');
    const Content = TGraphJson.GetString(BodyJson, 'content');
    Assert.IsTrue(Content.StartsWith(ForwardBody), 'the new text goes above the forwarded message');
    Assert.IsTrue(Content.Contains(OriginalBodyContent), 'the forwarded message is quoted below');
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateForwardDraft_PlainText_QuotesOriginalAsPlainText;
begin
  FFake.EnqueueResponse(200, OriginalTextMessageResponse);
  FFake.EnqueueResponse(201, ForwardDraftResponse);

  FMailClient.CreateForwardDraft(OriginalMessageId, PlainTextReplyBody, [ForwardRecipient], [], False, False);

  Assert.AreEqual(PreferTextValue, FFake.HeaderValue(0, PreferHeaderName),
    'a plain text forward reads the original as plain text, so no markup ends up in the quote');

  const Body = RequestJsonAt(ForwardRequestIndex);
  try
    const MessageJson = PostedForwardMessageJson(Body);
    const BodyJson = TGraphJson.GetObject(MessageJson, 'body');
    const Expected = string.Join(#13#10, PlainTextQuoteLines);
    Assert.AreEqual(Expected, TGraphJson.GetString(BodyJson, 'content'));
    Assert.AreEqual('Text', TGraphJson.GetString(BodyJson, 'contentType'));
  finally
    Body.Free;
  end;
end;

procedure TMailClientTests.CreateForwardDraft_MarksOriginalAsForwarded;
begin
  FFake.EnqueueResponse(200, OriginalMessageResponse);
  FFake.EnqueueResponse(201, ForwardDraftResponse);
  FFake.EnqueueResponse(200, EmptyJsonResponse);

  FMailClient.CreateForwardDraft(OriginalMessageId, ForwardBody, [ForwardRecipient], [], True);

  Assert.AreEqual(VerbForward, ExtendedPropertyValue(LastVerbRequestIndex, LastVerbExecutedId),
    'a forward draft must be recorded as MAPI verb 104');
  Assert.AreEqual(IconForwarded, ExtendedPropertyValue(LastVerbRequestIndex, IconIndexId));
end;

procedure TMailClientTests.CreateForwardDraft_NoRecipients_RaisesBeforeAnyRequest;
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.CreateForwardDraft(OriginalMessageId, ForwardBody, [], [], True);
    end,
    EInvalidRecipientException,
    'a forward without recipients must be rejected');

  Assert.AreEqual(0, FFake.RequestCount, 'no request may go out for a forward without recipients');
end;

procedure TMailClientTests.FromODataType_PerAttachmentType_ReturnsKind(const ODataType: string;
  const Expected: TMailAttachmentKind);
begin
  const Actual = TMailAttachmentKind.FromODataType(ODataType);

  Assert.AreEqual<TMailAttachmentKind>(Expected, Actual);
end;

procedure TMailClientTests.GetAttachmentContent_FileAttachment_ReturnsContentBytes;
begin
  FFake.EnqueueResponse(200, FileAttachmentResponse);

  const Attachment = FMailClient.GetAttachmentContent(AttachmentMessageId, AttachmentId);

  Assert.AreEqual<TMailAttachmentKind>(TMailAttachmentKind.&File, Attachment.Kind);
  Assert.AreEqual(FileAttachmentContentBytes, Attachment.ContentBytes);
  Assert.AreEqual(1, FFake.RequestCount, 'a file attachment carries its content in the first response');
end;

procedure TMailClientTests.GetAttachmentContent_ItemAttachment_ReturnsMimeContent;
begin
  const MimeMessageBytes = TEncoding.UTF8.GetBytes(AttachedMimeMessage);
  FFake.EnqueueResponse(200, ItemAttachmentResponse);
  FFake.EnqueueBinaryResponse(200, MimeMessageBytes);

  const Attachment = FMailClient.GetAttachmentContent(AttachmentMessageId, AttachmentId);

  Assert.AreEqual<TMailAttachmentKind>(TMailAttachmentKind.Item, Attachment.Kind);
  Assert.AreEqual(MimeMessageContentType, Attachment.ContentType);

  const DecodedBytes   = TNetEncoding.Base64String.DecodeStringToBytes(Attachment.ContentBytes);
  const DecodedMessage = TEncoding.UTF8.GetString(DecodedBytes);
  Assert.AreEqual(AttachedMimeMessage, DecodedMessage);

  const RawValueRequest = FFake.RequestAt(RawValueRequestIndex);
  const RawValueUrl     = RawValueRequest.Url;
  Assert.IsTrue(RawValueUrl.EndsWith(RawValueUrlSuffix), Format(UnexpectedUrlFormat, [RawValueUrl]));
end;

procedure TMailClientTests.GetAttachmentContent_NoDownloadableContent_Raises(const ODataType: string);
begin
  const AttachmentResponse = Format(UndownloadableAttachmentResponseFormat, [ODataType]);
  FFake.EnqueueResponse(200, AttachmentResponse);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.GetAttachmentContent(AttachmentMessageId, AttachmentId);
    end,
    EAttachmentContentUnavailableException,
    'an attachment without downloadable content must not return empty content');
end;

procedure TMailClientTests.SearchMessages_PageOfOneMessage_HasMoreFollowsNextLink(const Top: Integer;
  const HasNextLink: Boolean);
begin
  EnqueuePageOfOneMessage(HasNextLink);

  const SearchResult = FMailClient.SearchMessages('', '', Top, 0);

  Assert.AreEqual(HasNextLink, SearchResult.HasMore, HasMoreFollowsNextLink);
end;

procedure TMailClientTests.ListFolderMessages_PageOfOneMessage_HasMoreFollowsNextLink(const Top: Integer;
  const HasNextLink: Boolean);
begin
  EnqueuePageOfOneMessage(HasNextLink);

  const ListResult = FMailClient.ListFolderMessages('', Top, 0);

  Assert.AreEqual(HasNextLink, ListResult.HasMore, HasMoreFollowsNextLink);
end;

procedure TMailClientTests.EnqueuePageOfOneMessage(const HasNextLink: Boolean);
begin
  if HasNextLink then
    FFake.EnqueueResponse(200, FirstOfMorePagesResponse)
  else
    FFake.EnqueueResponse(200, SinglePageResponse);
end;

procedure TMailClientTests.ListMailFolders_ParentIdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, EmptyListResponse);

  FMailClient.ListMailFolders(IdWithSlash);

  Assert.StartsWith(GraphBaseUrl + '/me/mailFolders/AAA%2FBBB/childFolders?', FFake.LastRequest.Url);
end;

procedure TMailClientTests.GetMessage_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, EmptyJsonResponse);

  FMailClient.GetMessage(IdWithSlash);

  Assert.StartsWith(GraphBaseUrl + '/me/messages/AAA%2FBBB?', FFake.LastRequest.Url);
end;

procedure TMailClientTests.ListMailFolders_DotParentId_RaisesWithoutRequest(const ParentFolderId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.ListMailFolders(ParentFolderId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TMailClientTests.DeleteDraft_DotMessageId_RaisesWithoutRequest(const MessageId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeleteDraft(MessageId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TMailClientTests.SearchMessages_SharedMailbox_KeepsAddressInOneSegment;
begin
  FGraphClient.MailboxAddress := 'shared/other@example.com';
  FFake.EnqueueResponse(200, EmptyListResponse);

  FMailClient.SearchMessages('', '', 10, 0);

  Assert.StartsWith(GraphBaseUrl + '/users/shared%2Fother%40example.com/mailFolders/Inbox/messages?',
    FFake.LastRequest.Url);
end;

procedure TMailClientTests.DeltaSyncMessages_GraphDeltaLink_RequestsThatLink;
begin
  FFake.EnqueueResponse(200, DeltaPageResponse);

  const SyncResult = FMailClient.DeltaSyncMessages(InboxFolder, GraphDeltaLink);

  Assert.AreEqual(GraphDeltaLink, FFake.LastRequest.Url);
  Assert.AreEqual(GraphDeltaLink, SyncResult.DeltaLink);
end;

procedure TMailClientTests.DeltaSyncMessages_LinkOutsideGraph_RaisesWithoutRequest(const DeltaLink: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessages(InboxFolder, DeltaLink);
    end,
    EGraphApiException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TMailClientTests.DeltaSyncMessages_NextLinkOutsideGraph_RaisesAfterFirstPage;
begin
  FFake.EnqueueResponse(200, PageWithForeignNextLinkResponse);

  Assert.WillRaise(
    procedure
    begin
      FMailClient.DeltaSyncMessages(InboxFolder, GraphDeltaLink);
    end,
    EGraphApiException);

  Assert.AreEqual(1, FFake.RequestCount);
end;

initialization
  TDUnitX.RegisterTestFixture(TMailClientTests);

end.
