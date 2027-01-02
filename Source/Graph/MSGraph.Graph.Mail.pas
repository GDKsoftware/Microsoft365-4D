unit MSGraph.Graph.Mail;

interface

uses
  System.SysUtils,
  System.Classes,
  System.JSON,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http,
  MSGraph.Graph.Mail.Types,
  MSGraph.Graph.Mail.Interfaces;

type
  TMailClient = class(TInterfacedObject, IMailClient)
  strict private
    type
      // The changes of the pages read so far; grows by doubling, so adding a page stays cheap in a long sync.
      TDeltaChangeList = record
      strict private
        FChanges: TArray<TDeltaMessageChange>;
        FCount: Integer;
      public
        procedure Add(const PageChanges: TArray<TDeltaMessageChange>);
        function ToArray: TArray<TDeltaMessageChange>;
      end;

  strict private
    FGraphClient: TGraphHttpClient;
    FOwnsClient: Boolean;

    function BuildRecipientArray(const Recipients: TArray<string>): TJSONArray;
    function BuildInternetMessageHeaders(const Headers: TArray<TMailHeader>): TJSONArray;
    class function ContainsControlCharacter(const Value: string): Boolean; static;
    class function ContainsInvalidNameCharacter(const Value: string): Boolean; static;
    class function IsDuplicateHeaderName(const Headers: TArray<TMailHeader>;
      const HeaderIndex: Integer): Boolean; static;
    class procedure ValidateCustomHeaders(const Headers: TArray<TMailHeader>); static;
    function BuildMessageBody(const Subject: string; const Body: string;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
      const BccRecipients: TArray<string>; const IsHtml: Boolean;
      const Headers: TArray<TMailHeader>): TJSONObject;
    function MessageEndpoint(const MessageId: string): string;
    function FolderEndpoint(const FolderId: string): string;
    function AttachmentEndpoint(const MessageId: string; const AttachmentId: string): string;
    function FetchAttachment(const Endpoint: string): TMailAttachment;
    class procedure GuardDownloadableAttachment(const Attachment: TMailAttachment); static;
    function FetchItemAttachmentContent(const Endpoint: string): string;

    function FetchWellKnownFolders: TArray<TMailFolder>;

    function EndpointMessages: string;
    function EndpointMailFolders: string;
    function EndpointMailboxSettings: string;

    class function ParseEmailAddress(const Obj: TJSONObject): TEmailAddress; static;
    class function ParseRecipients(const MsgObj: TJSONObject; const FieldName: string): TArray<TEmailAddress>; static;
    class function ParseMessage(const MsgObj: TJSONObject): TMailMessage; static;
    class function ParseFolder(const FolderObj: TJSONObject): TMailFolder; static;
    class function ParseAttachment(const AttachObj: TJSONObject): TMailAttachment; static;
    class function ParseDraftResult(const Response: TJSONObject): TDraftResult; static;
    class function ReadODataType(const Obj: TJSONObject): string; static;
    class function BuildSearchQueryParams(const SearchQuery: string; const UseSearch: Boolean;
      const FilterUnread: Boolean; const ActualTop: Integer; const Skip: Integer): string; static;
    class function FormatRecipients(const Recipients: TArray<TEmailAddress>): string; static;
    class function BuildQuotedOriginal(const Original: TMailMessage): string; static;
    class function BuildBodyWithOriginal(const Body: string; const Original: TMailMessage;
      const IsHtml: Boolean): string; static;
    class function ContentTypeFor(const IsHtml: Boolean): string; static;
    class function BodyFormatFor(const IsHtml: Boolean): TMailBodyFormat; static;
    class function MessageSelectQuery(const IncludeUniqueBody: Boolean): string; static;
    class procedure GuardForwardRecipients(const ToRecipients: TArray<string>); static;
    function PostDraftCreation(const Endpoint: string; const RequestBody: TJSONObject): TDraftResult;
    function ReplyEndpoint(const MessageId: string; const ReplyAll: Boolean): string;
    function BuildCreateForwardBody(const CombinedBody: string; const IsHtml: Boolean;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>): TJSONObject;
    class function BuildCreateReplyBody(const CombinedBody: string;
      const ContentType: string): TJSONObject; static;
    class function BuildLastVerbBody(const Verb: TMailLastVerb;
      const ExecutedAtUtc: TDateTime): TJSONObject; static;
    class function VerbForReply(const ReplyAll: Boolean): TMailLastVerb; static;
    function SyncDeltaPages(const FolderId: string; const DeltaLink: string; const MaxPages: Integer; const KeepChanges: Boolean): TDeltaSyncResult;
    function ReadDeltaPage(const FolderId: string; const Link: string; const KeepChanges: Boolean): TDeltaSyncPage;
    function RequestDeltaPage(const FolderId: string; const Link: string): TJSONObject;
    class procedure GuardDeltaResponse(const Response: TJSONObject); static;
    class function ParseDeltaChanges(const Response: TJSONObject): TArray<TDeltaMessageChange>; static;
    class function ParseDeltaChange(const ItemObj: TJSONObject): TDeltaMessageChange; static;
    class function ReadDeltaLink(const Response: TJSONObject; const Key: string): string; static;
    class function ResolveDeltaPageLimit(const MaxPages: Integer): Integer; static;

    const
      ContentTypeHtml = 'HTML';
      ContentTypeText = 'Text';
      CustomHeaderPrefix = 'x-';
      MaxCustomHeaders = 5;
      HeaderNameSeparator = ':';
      FirstPrintableAsciiCharIndex = Ord('!');
      LastPrintableAsciiCharIndex = Ord('~');
      UnicodeLineSeparator = #$2028;
      UnicodeParagraphSeparator = #$2029;
      UnreadMarker = 'is:unread';
      IsReadFalseMarker = 'isread:false';
      ExtendedPropertiesKey = 'singleValueExtendedProperties';
      ExtendedPropertyIdKey = 'id';
      ExtendedPropertyValueKey = 'value';
      IconIndexPropertyId = 'Integer 0x1080';
      LastVerbExecutedPropertyId = 'Integer 0x1081';
      LastVerbExecutionTimePropertyId = 'SystemTime 0x1082';
      MessageSelectFields = 'id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,' +
        'isRead,hasAttachments,bodyPreview,body,importance,parentFolderId';
      UniqueBodyKey = 'uniqueBody';
      MessageKey = 'message';
      ContentKey = 'content';
      ToRecipientsKey = 'toRecipients';
      CcRecipientsKey = 'ccRecipients';
      SelectQueryFormat = '$select=%s';
      SelectQueryWithUniqueBodyFormat = '$select=%s,%s';
      CreateForwardEndpointFormat = '%s/createForward';
      CreateReplyEndpointFormat = '%s/createReply';
      CreateReplyAllEndpointFormat = '%s/createReplyAll';
      ForwardNeedsRecipient = 'A forward needs at least one recipient';
      AttachmentsEndpointFormat = '%s/attachments';
      RawValueEndpointFormat = '%s/$value';
      ODataTypeKey = '@odata.type';
      MimeMessageContentType = 'message/rfc822';
      AttachmentContentUnavailable = 'Attachment "%s" has no downloadable content (%s)';
      DeltaEndpointFormat = '%s/messages/delta';
      DeltaLinkKey = '@odata.deltaLink';
      NextLinkKey = '@odata.nextLink';
      RemovedKey = '@removed';
      DeltaSyncLimitReached = 'The delta sync stopped after %d pages while Graph has more: raise the page limit or read the sync page by page';
      PlainTextQuoteLines: array[0..6] of string = (
        '%s',
        '',
        '---',
        'From: %s',
        'Subject: %s',
        '',
        '%s');
  public
    constructor Create(const AccessToken: string; const LogProc: TLogProc = nil); overload;
    constructor Create(const GraphClient: TGraphHttpClient; const OwnsClient: Boolean = False); overload;
    destructor Destroy; override;

    function SearchMessages(const Query: string; const FolderId: string;
      const Top: Integer; const Skip: Integer): TSearchMessagesResult;
    function GetMessage(const MessageId: string; const IncludeBody: Boolean = True): TMailMessage; overload;
    function GetMessage(const MessageId: string; const BodyFormat: TMailBodyFormat;
      const IncludeUniqueBody: Boolean = False): TMailMessage; overload;
    function GetMessageAttachments(const MessageId: string): TArray<TMailAttachment>;
    function GetAttachmentContent(const MessageId: string; const AttachmentId: string): TMailAttachment;
    function CreateDraft(const Subject: string; const Body: string;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
      const BccRecipients: TArray<string>; const IsHtml: Boolean): TDraftResult; overload;
    function CreateDraft(const Subject: string; const Body: string;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
      const BccRecipients: TArray<string>; const IsHtml: Boolean;
      const Headers: TArray<TMailHeader>): TDraftResult; overload;
    function UpdateDraft(const MessageId: string; const Subject: string; const Body: string;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
      const BccRecipients: TArray<string>; const IsHtml: Boolean): TDraftResult;
    function SendDraft(const MessageId: string): Boolean;
    function DeleteDraft(const MessageId: string): Boolean;
    function GetMailboxSignature: string;
    function CreateReplyDraft(const MessageId: string; const Body: string;
      const CcRecipients: TArray<string>; const IsHtml: Boolean;
      const ReplyAll: Boolean = True;
      const MarkOriginalAsReplied: Boolean = True): TDraftResult;
    function CreateForwardDraft(const MessageId: string; const Body: string;
      const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
      const IsHtml: Boolean; const MarkOriginalAsForwarded: Boolean = True): TDraftResult;
    function SetMessageLastVerb(const MessageId: string; const Verb: TMailLastVerb): Boolean;
    function MoveMessage(const MessageId: string; const DestinationFolderId: string): TMoveMessageResult;
    function ListMailFolders(const ParentFolderId: string = ''): TArray<TMailFolder>;
    function ListFolderMessages(const FolderId: string; const Top: Integer = 50;
      const Skip: Integer = 0): TSearchMessagesResult;
    function ForwardMessage(const MessageId, Comment: string;
      const Recipients: TArray<string>;
      const MarkOriginalAsForwarded: Boolean = True): Boolean;
    function MarkMessageAsRead(const MessageId: string; const IsRead: Boolean = True): Boolean;
    function AddAttachment(const MessageId, FileName, ContentType: string;
      const ContentBytes: TBytes): Boolean;
    function AddAttachmentAndGetId(const MessageId, FileName, ContentType: string;
      const ContentBytes: TBytes): string;
    function GetMessageMimeContent(const MessageId: string): TBytes;

    procedure DownloadMessageMimeContent(const MessageId: string; const Destination: TStream);
    procedure DownloadAttachmentContent(const MessageId: string; const AttachmentId: string; const Destination: TStream);

    function DeltaSyncMessages(const FolderId: string; const DeltaLink: string): TDeltaSyncResult; overload;
    function DeltaSyncMessages(const FolderId: string; const DeltaLink: string; const MaxPages: Integer): TDeltaSyncResult; overload;
    function InitializeDeltaLink(const FolderId: string): string; overload;
    function InitializeDeltaLink(const FolderId: string; const MaxPages: Integer): string; overload;

    function DeltaSyncMessagesPage(const FolderId: string; const Link: string): TDeltaSyncPage;

    property GraphClient: TGraphHttpClient read FGraphClient;
  end;

implementation

uses
  System.Character,
  System.DateUtils,
  System.Math,
  System.NetEncoding,
  System.TypInfo,
  MSGraph.Graph.JsonHelper,
  MSGraph.Graph.Path,
  MSGraph.Graph.Mail.Attachments;

constructor TMailClient.Create(const AccessToken: string; const LogProc: TLogProc);
begin
  inherited Create;
  FGraphClient := TGraphHttpClient.Create(AccessToken, LogProc);
  FOwnsClient := True;
end;

constructor TMailClient.Create(const GraphClient: TGraphHttpClient; const OwnsClient: Boolean);
begin
  inherited Create;
  FGraphClient := GraphClient;
  FOwnsClient := OwnsClient;
end;

destructor TMailClient.Destroy;
begin
  if FOwnsClient then
    FGraphClient.Free;
  inherited;
end;

function TMailClient.BuildRecipientArray(const Recipients: TArray<string>): TJSONArray;
begin
  Result := TJSONArray.Create;
  for var Recipient in Recipients do
  begin
    var RecipientObj := TJSONObject.Create;
    var EmailObj := TJSONObject.Create;
    EmailObj.AddPair('address', Recipient);
    RecipientObj.AddPair('emailAddress', EmailObj);
    Result.Add(RecipientObj);
  end;
end;

function TMailClient.BuildInternetMessageHeaders(const Headers: TArray<TMailHeader>): TJSONArray;
begin
  Result := TJSONArray.Create;
  for var Header in Headers do
  begin
    var HeaderObj := TJSONObject.Create;
    HeaderObj.AddPair('name', Header.Name);
    HeaderObj.AddPair('value', Header.Value);
    Result.Add(HeaderObj);
  end;
end;

class function TMailClient.ContainsControlCharacter(const Value: string): Boolean;
begin
  Result := False;
  for var Character in Value do
  begin
    const IsControlCharacter = Character.IsControl;
    const IsUnicodeSeparator = (Character = UnicodeLineSeparator) or (Character = UnicodeParagraphSeparator);
    if IsControlCharacter or IsUnicodeSeparator then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

class function TMailClient.ContainsInvalidNameCharacter(const Value: string): Boolean;
begin
  Result := False;
  for var Character in Value do
  begin
    const IsPrintableAscii = (Ord(Character) >= FirstPrintableAsciiCharIndex) and (Ord(Character) <= LastPrintableAsciiCharIndex);
    const IsAllowed = IsPrintableAscii and (Character <> HeaderNameSeparator);
    if not IsAllowed then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

class function TMailClient.IsDuplicateHeaderName(const Headers: TArray<TMailHeader>;
  const HeaderIndex: Integer): Boolean;
begin
  Result := False;
  for var Index := Low(Headers) to High(Headers) do
  begin
    const IsOwnIndex = (Index = HeaderIndex);
    if IsOwnIndex then
      Continue;

    const HasSameName = SameText(Headers[Index].Name, Headers[HeaderIndex].Name);
    if HasSameName then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

class procedure TMailClient.ValidateCustomHeaders(const Headers: TArray<TMailHeader>);
begin
  const HasTooManyHeaders = (Length(Headers) > MaxCustomHeaders);
  if HasTooManyHeaders then
  begin
    raise EInvalidMailHeaderException.CreateFmt(
      'A message accepts at most %d custom mail headers, but %d were supplied.',
      [MaxCustomHeaders, Length(Headers)]);
  end;

  for var Index := Low(Headers) to High(Headers) do
  begin
    const Header = Headers[Index];
    const TrimmedName = Header.Name.Trim;

    const HasEmptyName = TrimmedName.IsEmpty;
    if HasEmptyName then
    begin
      raise EInvalidMailHeaderException.Create('A custom mail header name must not be empty.');
    end;

    const HasCustomPrefix = Header.Name.StartsWith(CustomHeaderPrefix, True);
    if not HasCustomPrefix then
    begin
      raise EInvalidMailHeaderException.CreateFmt(
        'Custom mail header "%s" is not allowed: a custom header name must start with "%s".',
        [Header.Name, CustomHeaderPrefix]);
    end;

    const HasInvalidNameCharacter = ContainsInvalidNameCharacter(Header.Name);
    if HasInvalidNameCharacter then
    begin
      raise EInvalidMailHeaderException.CreateFmt(
        'Custom mail header "%s" must contain printable characters only, and no "%s".',
        [Header.Name, HeaderNameSeparator]);
    end;

    const HasControlCharacterInValue = ContainsControlCharacter(Header.Value);
    if HasControlCharacterInValue then
    begin
      raise EInvalidMailHeaderException.CreateFmt(
        'The value of custom mail header "%s" must not contain line breaks or control characters.',
        [Header.Name]);
    end;

    const HasDuplicateName = IsDuplicateHeaderName(Headers, Index);
    if HasDuplicateName then
    begin
      raise EInvalidMailHeaderException.CreateFmt(
        'Custom mail header "%s" is specified more than once.', [Header.Name]);
    end;
  end;
end;

function TMailClient.BuildMessageBody(const Subject: string; const Body: string;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
  const BccRecipients: TArray<string>; const IsHtml: Boolean;
  const Headers: TArray<TMailHeader>): TJSONObject;
begin
  Result := TJSONObject.Create;
  Result.AddPair('subject', Subject);

  var BodyObj := TJSONObject.Create;
  if IsHtml then
    BodyObj.AddPair('contentType', ContentTypeHtml)
  else
    BodyObj.AddPair('contentType', ContentTypeText);
  BodyObj.AddPair('content', Body);
  Result.AddPair('body', BodyObj);

  Result.AddPair(ToRecipientsKey, BuildRecipientArray(ToRecipients));

  const HasCcRecipients = (Length(CcRecipients) > 0);
  if HasCcRecipients then
    Result.AddPair(CcRecipientsKey, BuildRecipientArray(CcRecipients));

  const HasBccRecipients = (Length(BccRecipients) > 0);
  if HasBccRecipients then
    Result.AddPair('bccRecipients', BuildRecipientArray(BccRecipients));

  const HasHeaders = (Length(Headers) > 0);
  if HasHeaders then
    Result.AddPair('internetMessageHeaders', BuildInternetMessageHeaders(Headers));
end;

function TMailClient.EndpointMessages: string;
begin
  Result := FGraphClient.GetUserPrefix + '/messages';
end;

function TMailClient.EndpointMailFolders: string;
begin
  Result := FGraphClient.GetUserPrefix + '/mailFolders';
end;

function TMailClient.EndpointMailboxSettings: string;
begin
  Result := FGraphClient.GetUserPrefix + '/mailboxSettings';
end;

function TMailClient.MessageEndpoint(const MessageId: string): string;
begin
  Result := TGraphPath.ItemEndpoint(EndpointMessages, MessageId);
end;

function TMailClient.FolderEndpoint(const FolderId: string): string;
begin
  Result := TGraphPath.ItemEndpoint(EndpointMailFolders, FolderId);
end;

class function TMailClient.ParseEmailAddress(const Obj: TJSONObject): TEmailAddress;
begin
  Result := Default(TEmailAddress);
  var EmailAddr := TGraphJson.GetObject(Obj, 'emailAddress');
  if not Assigned(EmailAddr) then
    Exit;
  Result.Name := TGraphJson.GetString(EmailAddr, 'name');
  Result.Address := TGraphJson.GetString(EmailAddr, 'address');
end;

class function TMailClient.ParseRecipients(const MsgObj: TJSONObject; const FieldName: string): TArray<TEmailAddress>;
begin
  Result := nil;
  var Arr := TGraphJson.GetArray(MsgObj, FieldName);
  if not Assigned(Arr) then
    Exit;
  SetLength(Result, Arr.Count);
  for var Index := 0 to Arr.Count - 1 do
    Result[Index] := ParseEmailAddress(TGraphJson.ArrayItem(Arr, Index));
end;

class function TMailClient.ParseMessage(const MsgObj: TJSONObject): TMailMessage;
begin
  Result := Default(TMailMessage);
  if not Assigned(MsgObj) then
    Exit;
  Result.Id := TGraphJson.GetString(MsgObj, 'id');
  Result.ConversationId := TGraphJson.GetString(MsgObj, 'conversationId');
  Result.Subject := TGraphJson.GetString(MsgObj, 'subject');
  Result.From := ParseEmailAddress(TGraphJson.GetObject(MsgObj, 'from'));
  Result.ToRecipients := ParseRecipients(MsgObj, 'toRecipients');
  Result.CcRecipients := ParseRecipients(MsgObj, 'ccRecipients');
  Result.ReceivedDateTime := TGraphJson.GetString(MsgObj, 'receivedDateTime');
  Result.IsRead := TGraphJson.GetBool(MsgObj, 'isRead');
  Result.HasAttachments := TGraphJson.GetBool(MsgObj, 'hasAttachments');
  Result.BodyPreview := TGraphJson.GetString(MsgObj, 'bodyPreview');
  Result.Importance := TGraphJson.GetString(MsgObj, 'importance');
  Result.ParentFolderId := TGraphJson.GetString(MsgObj, 'parentFolderId');
  Result.MeetingMessageType := TGraphJson.GetString(MsgObj, 'meetingMessageType');

  if Result.MeetingMessageType.IsEmpty then
  begin
    var ODataTypeValue := MsgObj.GetValue('@odata.type');
    if Assigned(ODataTypeValue) and ODataTypeValue.Value.Contains('eventMessage') then
      Result.MeetingMessageType := 'meetingRequest';
  end;

  const UniqueBodyObj = TGraphJson.GetObject(MsgObj, UniqueBodyKey);
  if Assigned(UniqueBodyObj) then
    Result.UniqueBody := TGraphJson.GetString(UniqueBodyObj, ContentKey);

  var BodyObj := TGraphJson.GetObject(MsgObj, 'body');
  if not Assigned(BodyObj) then
    Exit;
  Result.Body := TGraphJson.GetString(BodyObj, ContentKey);
  Result.BodyType := TGraphJson.GetString(BodyObj, 'contentType');
end;

class function TMailClient.ParseFolder(const FolderObj: TJSONObject): TMailFolder;
begin
  Result := Default(TMailFolder);
  if not Assigned(FolderObj) then
    Exit;
  Result.Id := TGraphJson.GetString(FolderObj, 'id');
  Result.DisplayName := TGraphJson.GetString(FolderObj, 'displayName');
  Result.ParentFolderId := TGraphJson.GetString(FolderObj, 'parentFolderId');
  Result.ChildFolderCount := TGraphJson.GetInt(FolderObj, 'childFolderCount');
  Result.TotalItemCount := TGraphJson.GetInt(FolderObj, 'totalItemCount');
  Result.UnreadItemCount := TGraphJson.GetInt(FolderObj, 'unreadItemCount');
end;

class function TMailClient.ParseAttachment(const AttachObj: TJSONObject): TMailAttachment;
begin
  Result := Default(TMailAttachment);
  if not Assigned(AttachObj) then
    Exit;
  Result.Id := TGraphJson.GetString(AttachObj, 'id');
  Result.Name := TGraphJson.GetString(AttachObj, 'name');
  Result.ContentType := TGraphJson.GetString(AttachObj, 'contentType');
  Result.Size := TGraphJson.GetInt64(AttachObj, 'size');
  Result.IsInline := TGraphJson.GetBool(AttachObj, 'isInline');
  Result.ContentId := TGraphJson.GetString(AttachObj, 'contentId');
  Result.ContentBytes := TGraphJson.GetString(AttachObj, 'contentBytes');

  const ODataType = ReadODataType(AttachObj);
  Result.Kind := TMailAttachmentKind.FromODataType(ODataType);
end;

class function TMailClient.ParseDraftResult(const Response: TJSONObject): TDraftResult;
begin
  Result := Default(TDraftResult);
  Result.Id      := TGraphJson.GetString(Response, 'id');
  Result.Subject := TGraphJson.GetString(Response, 'subject');
end;

class function TMailClient.ReadODataType(const Obj: TJSONObject): string;
begin
  Result := '';

  const ODataTypeValue = Obj.GetValue(ODataTypeKey);
  if Assigned(ODataTypeValue) then
    Result := ODataTypeValue.Value;
end;

class function TMailClient.BuildSearchQueryParams(const SearchQuery: string; const UseSearch: Boolean;
  const FilterUnread: Boolean; const ActualTop: Integer; const Skip: Integer): string;
begin
  Result := '$select=id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,hasAttachments,bodyPreview,importance,parentFolderId';

  const IncludeBody = (ActualTop <= 5);
  if IncludeBody then
    Result := Result + ',body';

  if not UseSearch then
    Result := Result + '&$orderby=receivedDateTime desc';

  Result := Result + '&$top=' + ActualTop.ToString;

  const HasSkip = (Skip > 0) and (not UseSearch);
  if HasSkip then
    Result := Result + '&$skip=' + Skip.ToString;

  const ApplyUnreadFilter = FilterUnread and (not UseSearch);
  if ApplyUnreadFilter then
    Result := Result + '&$filter=isRead eq false'
  else if UseSearch then
    Result := Result + '&$search="' + TNetEncoding.URL.Encode(SearchQuery) + '"';
end;

function TMailClient.SearchMessages(const Query: string; const FolderId: string;
  const Top: Integer; const Skip: Integer): TSearchMessagesResult;
begin
  Result := Default(TSearchMessagesResult);

  const LoweredQuery = Query.ToLower;
  const HasUnreadMarker = LoweredQuery.Contains(UnreadMarker);
  const HasIsReadFalseMarker = LoweredQuery.Contains(IsReadFalseMarker);
  const FilterUnread = (HasUnreadMarker or HasIsReadFalseMarker);

  var SearchQuery := Query;

  if FilterUnread then
  begin
    SearchQuery := SearchQuery.Replace(UnreadMarker, '', [rfReplaceAll, rfIgnoreCase]);
    SearchQuery := SearchQuery.Replace(IsReadFalseMarker, '', [rfReplaceAll, rfIgnoreCase]);
    SearchQuery := SearchQuery.Trim;
  end;

  const UseSearch = ((not SearchQuery.IsEmpty) and (SearchQuery <> '*'));

  var Endpoint: string;
  const HasFolderId = not FolderId.IsEmpty;
  if HasFolderId then
    Endpoint := FolderEndpoint(FolderId) + '/messages'
  else if FGraphClient.IsSharedMailbox then
    Endpoint := EndpointMailFolders + '/Inbox/messages'
  else
    Endpoint := EndpointMessages;

  var ActualTop := Top;
  if ActualTop > 50 then
    ActualTop := 50;
  if ActualTop < 1 then
    ActualTop := 20;

  var QueryParams := BuildSearchQueryParams(SearchQuery, UseSearch, FilterUnread, ActualTop, Skip);

  var Response := FGraphClient.Get(Endpoint, QueryParams);
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if not Assigned(ValueArray) then
      Exit;

    SetLength(Result.Messages, ValueArray.Count);
    for var Index := 0 to ValueArray.Count - 1 do
      Result.Messages[Index] := ParseMessage(TGraphJson.ArrayItem(ValueArray, Index));

    Result.HasMore := TGraphJson.HasNextPage(Response);
  finally
    Response.Free;
  end;
end;

function TMailClient.GetMessage(const MessageId: string; const IncludeBody: Boolean): TMailMessage;
begin
  Result := GetMessage(MessageId, TMailBodyFormat.Html);
end;

function TMailClient.GetMessage(const MessageId: string; const BodyFormat: TMailBodyFormat;
  const IncludeUniqueBody: Boolean): TMailMessage;
begin
  const Endpoint     = MessageEndpoint(MessageId);
  const SelectQuery  = MessageSelectQuery(IncludeUniqueBody);
  const PreferHeader = BodyFormat.ToPreferHeader;

  const Response = FGraphClient.GetWithHeaders(Endpoint, SelectQuery, [PreferHeader]);
  try
    if TGraphJson.HasError(Response) then
    begin
      const ErrorMessage = TGraphJson.GetErrorMessage(Response);
      raise EGraphApiException.Create(ErrorMessage);
    end;

    Result := ParseMessage(Response);
  finally
    Response.Free;
  end;
end;

class function TMailClient.MessageSelectQuery(const IncludeUniqueBody: Boolean): string;
begin
  if IncludeUniqueBody then
    Result := Format(SelectQueryWithUniqueBodyFormat, [MessageSelectFields, UniqueBodyKey])
  else
    Result := Format(SelectQueryFormat, [MessageSelectFields]);
end;

function TMailClient.GetMessageAttachments(const MessageId: string): TArray<TMailAttachment>;
begin
  Result := nil;

  var Response := FGraphClient.Get(MessageEndpoint(MessageId) + '/attachments',
    '$select=id,name,contentType,size,isInline');
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if not Assigned(ValueArray) then
      Exit;

    SetLength(Result, ValueArray.Count);
    for var Index := 0 to ValueArray.Count - 1 do
      Result[Index] := ParseAttachment(TGraphJson.ArrayItem(ValueArray, Index));
  finally
    Response.Free;
  end;
end;

function TMailClient.GetAttachmentContent(const MessageId: string; const AttachmentId: string): TMailAttachment;
begin
  const Endpoint = AttachmentEndpoint(MessageId, AttachmentId);

  Result := FetchAttachment(Endpoint);
  GuardDownloadableAttachment(Result);

  const IsItemAttachment = (Result.Kind = TMailAttachmentKind.Item);
  if IsItemAttachment then
  begin
    Result.ContentBytes := FetchItemAttachmentContent(Endpoint);
    Result.ContentType  := MimeMessageContentType;
  end;
end;

function TMailClient.AttachmentEndpoint(const MessageId: string; const AttachmentId: string): string;
begin
  const MessagePath     = MessageEndpoint(MessageId);
  const AttachmentsPath = Format(AttachmentsEndpointFormat, [MessagePath]);

  Result := TGraphPath.ItemEndpoint(AttachmentsPath, AttachmentId);
end;

function TMailClient.FetchAttachment(const Endpoint: string): TMailAttachment;
begin
  const Response = FGraphClient.Get(Endpoint);
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    Result := ParseAttachment(Response);
  finally
    Response.Free;
  end;
end;

class procedure TMailClient.GuardDownloadableAttachment(const Attachment: TMailAttachment);
begin
  const IsDownloadable = (Attachment.Kind in [TMailAttachmentKind.&File, TMailAttachmentKind.Item]);
  if IsDownloadable then
    Exit;

  const KindName = GetEnumName(TypeInfo(TMailAttachmentKind), Ord(Attachment.Kind));
  raise EAttachmentContentUnavailableException.CreateFmt(AttachmentContentUnavailable,
                                                         [Attachment.Name, KindName]);
end;

function TMailClient.FetchItemAttachmentContent(const Endpoint: string): string;
begin
  const RawValueEndpoint = Format(RawValueEndpointFormat, [Endpoint]);
  const MimeContent = FGraphClient.GetRawBytes(RawValueEndpoint);

  Result := TNetEncoding.Base64String.EncodeBytesToString(MimeContent);
end;

function TMailClient.GetMailboxSignature: string;
begin
  Result := '';
  var Response := FGraphClient.Get(EndpointMailboxSettings);
  if not Assigned(Response) then
    Exit;

  try
    if TGraphJson.HasError(Response) then
      Exit;

    Result := TGraphJson.GetString(Response, 'signatureHtml');
  finally
    Response.Free;
  end;
end;

function TMailClient.CreateDraft(const Subject: string; const Body: string;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
  const BccRecipients: TArray<string>; const IsHtml: Boolean): TDraftResult;
begin
  Result := CreateDraft(Subject, Body, ToRecipients, CcRecipients, BccRecipients, IsHtml, nil);
end;

function TMailClient.CreateDraft(const Subject: string; const Body: string;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
  const BccRecipients: TArray<string>; const IsHtml: Boolean;
  const Headers: TArray<TMailHeader>): TDraftResult;
begin
  ValidateCustomHeaders(Headers);

  Result := Default(TDraftResult);
  var Signature := GetMailboxSignature;
  var FinalBody := Body;

  const HasSignature = not Signature.IsEmpty;
  if HasSignature then
  begin
    if IsHtml then
      FinalBody := FinalBody + '<br><br>' + Signature
    else
      FinalBody := FinalBody + #13#10#13#10 + Signature;
  end;

  var MessageObj := BuildMessageBody(Subject, FinalBody, ToRecipients, CcRecipients, BccRecipients, IsHtml, Headers);
  try
    var DraftEndpoint: string;
    if FGraphClient.IsSharedMailbox then
      DraftEndpoint := EndpointMailFolders + '/Drafts/messages'
    else
      DraftEndpoint := EndpointMessages;

    var Response := FGraphClient.Post(DraftEndpoint, MessageObj.ToJSON);
    try
      if TGraphJson.HasError(Response) then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

      Result := ParseDraftResult(Response);
    finally
      Response.Free;
    end;
  finally
    MessageObj.Free;
  end;
end;

function TMailClient.UpdateDraft(const MessageId: string; const Subject: string; const Body: string;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
  const BccRecipients: TArray<string>; const IsHtml: Boolean): TDraftResult;
begin
  Result := Default(TDraftResult);
  var MessageObj := BuildMessageBody(Subject, Body, ToRecipients, CcRecipients, BccRecipients, IsHtml, nil);
  try
    var Response := FGraphClient.Patch(MessageEndpoint(MessageId), MessageObj.ToJSON);
    try
      if TGraphJson.HasError(Response) then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

      Result := ParseDraftResult(Response);
    finally
      Response.Free;
    end;
  finally
    MessageObj.Free;
  end;
end;

function TMailClient.SendDraft(const MessageId: string): Boolean;
begin
  var Response := FGraphClient.Post(MessageEndpoint(MessageId) + '/send');
  try
    Result := not TGraphJson.HasError(Response);
  finally
    Response.Free;
  end;
end;

function TMailClient.DeleteDraft(const MessageId: string): Boolean;
begin
  var Response := FGraphClient.Delete(MessageEndpoint(MessageId));
  try
    Result := not TGraphJson.HasError(Response);
  finally
    Response.Free;
  end;
end;

class function TMailClient.FormatRecipients(const Recipients: TArray<TEmailAddress>): string;
begin
  Result := '';
  for var Index := 0 to High(Recipients) do
  begin
    if Index > 0 then
      Result := Result + '; ';
    if not Recipients[Index].Name.IsEmpty then
      Result := Result + Recipients[Index].Name + ' &lt;' + Recipients[Index].Address + '&gt;'
    else
      Result := Result + Recipients[Index].Address;
  end;
end;

class function TMailClient.BuildQuotedOriginal(const Original: TMailMessage): string;
begin
  Result :=
    '<hr style="display:inline-block;width:98%">' +
    '<div id="divRplyFwdMsg" dir="ltr">' +
    '<font face="Calibri, sans-serif" color="#000000" style="font-size:11pt">' +
    '<b>From:</b> ' + FormatRecipients([Original.From]) + '<br>' +
    '<b>Sent:</b> ' + Original.ReceivedDateTime + '<br>' +
    '<b>To:</b> ' + FormatRecipients(Original.ToRecipients) + '<br>';
  const HasCc = (Length(Original.CcRecipients) > 0);
  if HasCc then
    Result := Result + '<b>Cc:</b> ' + FormatRecipients(Original.CcRecipients) + '<br>';
  Result := Result +
    '<b>Subject:</b> ' + Original.Subject +
    '</font><br><br>' + Original.Body + '</div>';
end;

class function TMailClient.BuildBodyWithOriginal(const Body: string; const Original: TMailMessage;
  const IsHtml: Boolean): string;
begin
  if IsHtml then
  begin
    const QuotedOriginal = BuildQuotedOriginal(Original);
    Result := Body + QuotedOriginal;
  end
  else
  begin
    const QuoteFormat = string.Join(#13#10, PlainTextQuoteLines);
    Result := Format(QuoteFormat, [Body, Original.From.Address, Original.Subject, Original.Body]);
  end;
end;

class function TMailClient.ContentTypeFor(const IsHtml: Boolean): string;
begin
  if IsHtml then
    Result := ContentTypeHtml
  else
    Result := ContentTypeText;
end;

class function TMailClient.BodyFormatFor(const IsHtml: Boolean): TMailBodyFormat;
begin
  if IsHtml then
    Result := TMailBodyFormat.Html
  else
    Result := TMailBodyFormat.Text;
end;

class procedure TMailClient.GuardForwardRecipients(const ToRecipients: TArray<string>);
begin
  const HasRecipients = (Length(ToRecipients) > 0);
  if not HasRecipients then
    raise EInvalidRecipientException.Create(ForwardNeedsRecipient);
end;

function TMailClient.PostDraftCreation(const Endpoint: string; const RequestBody: TJSONObject): TDraftResult;
begin
  Result := Default(TDraftResult);

  const RequestJson = RequestBody.ToJSON;
  const Response = FGraphClient.Post(Endpoint, RequestJson);
  try
    if TGraphJson.HasError(Response) then
    begin
      const ErrorMessage = TGraphJson.GetErrorMessage(Response);
      raise EGraphApiException.Create(ErrorMessage);
    end;

    Result := ParseDraftResult(Response);
  finally
    Response.Free;
  end;
end;

function TMailClient.ReplyEndpoint(const MessageId: string; const ReplyAll: Boolean): string;
begin
  const Endpoint = MessageEndpoint(MessageId);

  if ReplyAll then
    Result := Format(CreateReplyAllEndpointFormat, [Endpoint])
  else
    Result := Format(CreateReplyEndpointFormat, [Endpoint]);
end;

function TMailClient.BuildCreateForwardBody(const CombinedBody: string; const IsHtml: Boolean;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>): TJSONObject;
begin
  const ContentType = ContentTypeFor(IsHtml);
  Result := BuildCreateReplyBody(CombinedBody, ContentType);

  const MessageObj = TGraphJson.GetObject(Result, MessageKey);
  const ToRecipientArray = BuildRecipientArray(ToRecipients);
  MessageObj.AddPair(ToRecipientsKey, ToRecipientArray);

  const HasCcRecipients = (Length(CcRecipients) > 0);
  if HasCcRecipients then
  begin
    const CcRecipientArray = BuildRecipientArray(CcRecipients);
    MessageObj.AddPair(CcRecipientsKey, CcRecipientArray);
  end;
end;

class function TMailClient.BuildCreateReplyBody(const CombinedBody: string;
  const ContentType: string): TJSONObject;
begin
  Result := TJSONObject.Create;
  var MessageObj := TJSONObject.Create;
  var BodyObj := TJSONObject.Create;
  BodyObj.AddPair('contentType', ContentType);
  BodyObj.AddPair(ContentKey, CombinedBody);
  MessageObj.AddPair('body', BodyObj);
  Result.AddPair(MessageKey, MessageObj);
end;

function TMailClient.CreateReplyDraft(const MessageId: string; const Body: string;
  const CcRecipients: TArray<string>; const IsHtml: Boolean;
  const ReplyAll: Boolean = True;
  const MarkOriginalAsReplied: Boolean = True): TDraftResult;
begin
  const OriginalMessage = GetMessage(MessageId, BodyFormatFor(IsHtml));
  const CombinedBody = BuildBodyWithOriginal(Body, OriginalMessage, IsHtml);
  const ContentType = ContentTypeFor(IsHtml);

  const Endpoint = ReplyEndpoint(MessageId, ReplyAll);

  const RequestBody = BuildCreateReplyBody(CombinedBody, ContentType);
  try
    Result := PostDraftCreation(Endpoint, RequestBody);
  finally
    RequestBody.Free;
  end;

  const HasAdditionalCc = (Length(CcRecipients) > 0);
  if HasAdditionalCc then
  begin
    var DraftMessage := GetMessage(Result.Id);

    var MergedCc: TArray<string>;
    SetLength(MergedCc, Length(DraftMessage.CcRecipients));
    for var Index := 0 to High(DraftMessage.CcRecipients) do
      MergedCc[Index] := DraftMessage.CcRecipients[Index].Address;

    for var NewCc in CcRecipients do
    begin
      var AlreadyExists := False;
      for var Existing in MergedCc do
      begin
        if Existing.ToLower = NewCc.ToLower then
        begin
          AlreadyExists := True;
          Break;
        end;
      end;
      if not AlreadyExists then
      begin
        SetLength(MergedCc, Length(MergedCc) + 1);
        MergedCc[High(MergedCc)] := NewCc;
      end;
    end;

    var PatchObj := TJSONObject.Create;
    try
      PatchObj.AddPair('ccRecipients', BuildRecipientArray(MergedCc));
      var PatchResponse := FGraphClient.Patch(MessageEndpoint(Result.Id), PatchObj.ToJSON);
      try
        if TGraphJson.HasError(PatchResponse) then
          raise EGraphApiException.Create(TGraphJson.GetErrorMessage(PatchResponse));
      finally
        PatchResponse.Free;
      end;
    finally
      PatchObj.Free;
    end;
  end;

  if MarkOriginalAsReplied then
    SetMessageLastVerb(MessageId, VerbForReply(ReplyAll));
end;

function TMailClient.CreateForwardDraft(const MessageId: string; const Body: string;
  const ToRecipients: TArray<string>; const CcRecipients: TArray<string>;
  const IsHtml: Boolean; const MarkOriginalAsForwarded: Boolean): TDraftResult;
begin
  GuardForwardRecipients(ToRecipients);

  const OriginalMessage = GetMessage(MessageId, BodyFormatFor(IsHtml));
  const CombinedBody = BuildBodyWithOriginal(Body, OriginalMessage, IsHtml);
  const Endpoint = Format(CreateForwardEndpointFormat, [MessageEndpoint(MessageId)]);

  const RequestBody = BuildCreateForwardBody(CombinedBody, IsHtml, ToRecipients, CcRecipients);
  try
    Result := PostDraftCreation(Endpoint, RequestBody);
  finally
    RequestBody.Free;
  end;

  if MarkOriginalAsForwarded then
    SetMessageLastVerb(MessageId, TMailLastVerb.Forwarded);
end;

class function TMailClient.VerbForReply(const ReplyAll: Boolean): TMailLastVerb;
begin
  if ReplyAll then
    Result := TMailLastVerb.ReplyToAll
  else
    Result := TMailLastVerb.ReplyToSender;
end;

function TMailClient.SetMessageLastVerb(const MessageId: string; const Verb: TMailLastVerb): Boolean;
begin
  const ExecutedAtUtc = TTimeZone.Local.ToUniversalTime(Now);

  var RequestBody := BuildLastVerbBody(Verb, ExecutedAtUtc);
  try
    var Response := FGraphClient.Patch(MessageEndpoint(MessageId), RequestBody.ToJSON);
    try
      Result := not TGraphJson.HasError(Response);
      if not Result then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));
    finally
      Response.Free;
    end;
  finally
    RequestBody.Free;
  end;
end;

class function TMailClient.BuildLastVerbBody(const Verb: TMailLastVerb;
  const ExecutedAtUtc: TDateTime): TJSONObject;
begin
  const MapiValue = Verb.ToMapiValue;
  const IconIndex = Verb.ToIconIndex;
  const ExecutedAtText = DateToISO8601(ExecutedAtUtc, True);

  var IconProperty := TJSONObject.Create;
  IconProperty.AddPair(ExtendedPropertyIdKey, IconIndexPropertyId);
  IconProperty.AddPair(ExtendedPropertyValueKey, IconIndex.ToString);

  var VerbProperty := TJSONObject.Create;
  VerbProperty.AddPair(ExtendedPropertyIdKey, LastVerbExecutedPropertyId);
  VerbProperty.AddPair(ExtendedPropertyValueKey, MapiValue.ToString);

  var TimeProperty := TJSONObject.Create;
  TimeProperty.AddPair(ExtendedPropertyIdKey, LastVerbExecutionTimePropertyId);
  TimeProperty.AddPair(ExtendedPropertyValueKey, ExecutedAtText);

  var Properties := TJSONArray.Create;
  Properties.Add(IconProperty);
  Properties.Add(VerbProperty);
  Properties.Add(TimeProperty);

  Result := TJSONObject.Create;
  Result.AddPair(ExtendedPropertiesKey, Properties);
end;

function TMailClient.MoveMessage(const MessageId: string; const DestinationFolderId: string): TMoveMessageResult;
begin
  Result := Default(TMoveMessageResult);
  var RequestBody := TJSONObject.Create;
  try
    RequestBody.AddPair('destinationId', DestinationFolderId);
    var Response := FGraphClient.Post(MessageEndpoint(MessageId) + '/move', RequestBody.ToJSON);
    try
      if TGraphJson.HasError(Response) then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

      Result.NewMessageId := TGraphJson.GetString(Response, 'id');
    finally
      Response.Free;
    end;
  finally
    RequestBody.Free;
  end;
end;

function TMailClient.FetchWellKnownFolders: TArray<TMailFolder>;
const
  WellKnownFolderNames: array[0..5] of string = (
    'Inbox', 'SentItems', 'Drafts', 'DeletedItems', 'Archive', 'JunkEmail'
  );
  SelectFields = '$select=id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount';
begin
  Result := nil;
  var Folders: TArray<TMailFolder>;
  SetLength(Folders, 0);
  for var FolderName in WellKnownFolderNames do
  begin
    var Response := FGraphClient.Get(FolderEndpoint(FolderName), SelectFields);
    try
      if TGraphJson.HasError(Response) then
        Continue;
      SetLength(Folders, Length(Folders) + 1);
      Folders[High(Folders)] := ParseFolder(Response);
    finally
      Response.Free;
    end;
  end;
  Result := Folders;
end;

function TMailClient.ListMailFolders(const ParentFolderId: string): TArray<TMailFolder>;
begin
  Result := nil;

  if ParentFolderId.IsEmpty and FGraphClient.IsSharedMailbox then
  begin
    Result := FetchWellKnownFolders;
    Exit;
  end;

  var Endpoint: string;
  if ParentFolderId.IsEmpty then
    Endpoint := EndpointMailFolders
  else
    Endpoint := FolderEndpoint(ParentFolderId) + '/childFolders';

  var Response := FGraphClient.Get(Endpoint,
    '$select=id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount&$top=100');
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if not Assigned(ValueArray) then
      Exit;

    SetLength(Result, ValueArray.Count);
    for var Index := 0 to ValueArray.Count - 1 do
      Result[Index] := ParseFolder(TGraphJson.ArrayItem(ValueArray, Index));
  finally
    Response.Free;
  end;
end;

function TMailClient.ListFolderMessages(const FolderId: string;
  const Top: Integer; const Skip: Integer): TSearchMessagesResult;
begin
  Result := Default(TSearchMessagesResult);

  var Endpoint: string;
  if not FolderId.IsEmpty then
    Endpoint := FolderEndpoint(FolderId) + '/messages'
  else
    Endpoint := EndpointMessages;

  var QueryParams := '$select=' + MessageSelectFields +
    '&$orderby=receivedDateTime desc' +
    '&$top=' + Top.ToString;

  const HasSkip = (Skip > 0);
  if HasSkip then
    QueryParams := QueryParams + '&$skip=' + Skip.ToString;

  var Response := FGraphClient.Get(Endpoint, QueryParams);
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if not Assigned(ValueArray) then
      Exit;

    SetLength(Result.Messages, ValueArray.Count);
    for var Index := 0 to ValueArray.Count - 1 do
      Result.Messages[Index] := ParseMessage(TGraphJson.ArrayItem(ValueArray, Index));

    Result.HasMore := TGraphJson.HasNextPage(Response);
  finally
    Response.Free;
  end;
end;

function TMailClient.MarkMessageAsRead(const MessageId: string; const IsRead: Boolean): Boolean;
begin
  var RequestBody := TJSONObject.Create;
  try
    RequestBody.AddPair('isRead', TJSONBool.Create(IsRead));
    var Response := FGraphClient.Patch(MessageEndpoint(MessageId), RequestBody.ToJSON);
    try
      Result := not TGraphJson.HasError(Response);
      if not Result then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));
    finally
      Response.Free;
    end;
  finally
    RequestBody.Free;
  end;
end;

function TMailClient.AddAttachment(const MessageId, FileName, ContentType: string;
  const ContentBytes: TBytes): Boolean;
begin
  AddAttachmentAndGetId(MessageId, FileName, ContentType, ContentBytes);

  Result := True;
end;

function TMailClient.AddAttachmentAndGetId(const MessageId, FileName, ContentType: string;
  const ContentBytes: TBytes): string;
begin
  const Uploader: IAttachmentUploader = TAttachmentUploader.Create(FGraphClient);

  Result := Uploader.Upload(MessageEndpoint(MessageId), FileName, ContentType, ContentBytes);
end;

function TMailClient.GetMessageMimeContent(const MessageId: string): TBytes;
begin
  Result := FGraphClient.GetRawBytes(MessageEndpoint(MessageId) + '/$value');
end;

procedure TMailClient.DownloadMessageMimeContent(const MessageId: string; const Destination: TStream);
begin
  const MessagePath      = MessageEndpoint(MessageId);
  const RawValueEndpoint = Format(RawValueEndpointFormat, [MessagePath]);

  FGraphClient.GetRawToStream(RawValueEndpoint, Destination);
end;

procedure TMailClient.DownloadAttachmentContent(const MessageId: string; const AttachmentId: string; const Destination: TStream);
begin
  const AttachmentPath   = AttachmentEndpoint(MessageId, AttachmentId);
  const RawValueEndpoint = Format(RawValueEndpointFormat, [AttachmentPath]);

  FGraphClient.GetRawToStream(RawValueEndpoint, Destination);
end;

function TMailClient.ForwardMessage(const MessageId, Comment: string;
  const Recipients: TArray<string>;
  const MarkOriginalAsForwarded: Boolean = True): Boolean;
begin
  var RequestBody := TJSONObject.Create;
  try
    RequestBody.AddPair('comment', Comment);
    RequestBody.AddPair('toRecipients', BuildRecipientArray(Recipients));

    var Response := FGraphClient.Post(MessageEndpoint(MessageId) + '/forward', RequestBody.ToJSON);
    try
      Result := not TGraphJson.HasError(Response);
      if not Result then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));
    finally
      Response.Free;
    end;
  finally
    RequestBody.Free;
  end;

  if MarkOriginalAsForwarded then
    SetMessageLastVerb(MessageId, TMailLastVerb.Forwarded);
end;

function TMailClient.DeltaSyncMessages(const FolderId: string; const DeltaLink: string): TDeltaSyncResult;
begin
  Result := SyncDeltaPages(FolderId, DeltaLink, DefaultMaxDeltaSyncPages, True);
end;

function TMailClient.DeltaSyncMessages(const FolderId: string; const DeltaLink: string; const MaxPages: Integer): TDeltaSyncResult;
begin
  Result := SyncDeltaPages(FolderId, DeltaLink, MaxPages, True);
end;

function TMailClient.InitializeDeltaLink(const FolderId: string): string;
begin
  Result := InitializeDeltaLink(FolderId, DefaultMaxDeltaSyncPages);
end;

function TMailClient.InitializeDeltaLink(const FolderId: string; const MaxPages: Integer): string;
begin
  const FullSync = SyncDeltaPages(FolderId, '', MaxPages, False);

  Result := FullSync.DeltaLink;
end;

function TMailClient.DeltaSyncMessagesPage(const FolderId: string; const Link: string): TDeltaSyncPage;
begin
  Result := ReadDeltaPage(FolderId, Link, True);
end;

function TMailClient.SyncDeltaPages(const FolderId: string; const DeltaLink: string; const MaxPages: Integer; const KeepChanges: Boolean): TDeltaSyncResult;
begin
  const PageLimit = ResolveDeltaPageLimit(MaxPages);

  var Changes   := Default(TDeltaChangeList);
  var Page      := ReadDeltaPage(FolderId, DeltaLink, KeepChanges);
  var PagesRead := 1;
  Changes.Add(Page.Changes);

  while Page.HasMore do
  begin
    const LimitReached = (PagesRead = PageLimit);
    if LimitReached then
      raise EDeltaSyncLimitException.CreateFmt(DeltaSyncLimitReached, [PageLimit]);

    // A copy: ReadDeltaPage resets its result, which is Page, before it requests the link.
    const PageLink = Page.NextLink;
    Page := ReadDeltaPage(FolderId, PageLink, KeepChanges);
    Inc(PagesRead);
    Changes.Add(Page.Changes);
  end;

  Result           := Default(TDeltaSyncResult);
  Result.Changes   := Changes.ToArray;
  Result.DeltaLink := Page.DeltaLink;
end;

class function TMailClient.ResolveDeltaPageLimit(const MaxPages: Integer): Integer;
begin
  Result := MaxPages;

  const UsesDefaultLimit = (MaxPages < 1);
  if UsesDefaultLimit then
    Result := DefaultMaxDeltaSyncPages;
end;

function TMailClient.ReadDeltaPage(const FolderId: string; const Link: string; const KeepChanges: Boolean): TDeltaSyncPage;
begin
  Result := Default(TDeltaSyncPage);

  const Response = RequestDeltaPage(FolderId, Link);
  try
    GuardDeltaResponse(Response);

    if KeepChanges then
      Result.Changes := ParseDeltaChanges(Response);

    Result.DeltaLink := ReadDeltaLink(Response, DeltaLinkKey);

    const IsLastPage = not Result.DeltaLink.IsEmpty;
    if not IsLastPage then
      Result.NextLink := ReadDeltaLink(Response, NextLinkKey);
  finally
    Response.Free;
  end;
end;

function TMailClient.RequestDeltaPage(const FolderId: string; const Link: string): TJSONObject;
begin
  // Not trimmed: a link of spaces only is no Graph URL and GetAbsoluteUrl refuses it.
  const StartsFullSync = Link.IsEmpty;
  if not StartsFullSync then
  begin
    Result := FGraphClient.GetAbsoluteUrl(Link);
    Exit;
  end;

  const FolderPath   = FolderEndpoint(FolderId);
  const DeltaEndpoint = Format(DeltaEndpointFormat, [FolderPath]);
  const SelectQuery   = Format(SelectQueryFormat, [MessageSelectFields]);

  Result := FGraphClient.Get(DeltaEndpoint, SelectQuery);
end;

class procedure TMailClient.GuardDeltaResponse(const Response: TJSONObject);
begin
  if not TGraphJson.HasError(Response) then
    Exit;

  const ErrorMessage = TGraphJson.GetErrorMessage(Response);
  const IsDeltaExpired = (ErrorMessage.Contains('HTTP 410') or
                          ErrorMessage.Contains('resyncRequired') or
                          ErrorMessage.Contains('syncStateNotFound'));
  if IsDeltaExpired then
    raise EDeltaLinkExpiredException.Create(ErrorMessage);

  raise EGraphApiException.Create(ErrorMessage);
end;

class function TMailClient.ParseDeltaChanges(const Response: TJSONObject): TArray<TDeltaMessageChange>;
begin
  Result := nil;

  const ValueArray = TGraphJson.GetArray(Response, 'value');
  if not Assigned(ValueArray) then
    Exit;

  var ChangeCount := 0;
  SetLength(Result, ValueArray.Count);
  for var Index := 0 to ValueArray.Count - 1 do
  begin
    const ItemObj = TGraphJson.ArrayItem(ValueArray, Index);
    if Assigned(ItemObj) then
    begin
      Result[ChangeCount] := ParseDeltaChange(ItemObj);
      Inc(ChangeCount);
    end;
  end;

  SetLength(Result, ChangeCount);
end;

class function TMailClient.ParseDeltaChange(const ItemObj: TJSONObject): TDeltaMessageChange;
begin
  Result := Default(TDeltaMessageChange);

  const RemovedMarker = TGraphJson.GetObject(ItemObj, RemovedKey);
  Result.IsRemoved := Assigned(RemovedMarker);

  if Result.IsRemoved then
    Result.Message.Id := TGraphJson.GetString(ItemObj, 'id')
  else
    Result.Message := ParseMessage(ItemObj);
end;

class function TMailClient.ReadDeltaLink(const Response: TJSONObject; const Key: string): string;
begin
  Result := '';

  // GetValue takes the key as it is; a path lookup reads the dot in an @odata key as a separator.
  const LinkValue = Response.GetValue(Key);
  if Assigned(LinkValue) then
    Result := LinkValue.Value;
end;

{ TMailClient.TDeltaChangeList }

procedure TMailClient.TDeltaChangeList.Add(const PageChanges: TArray<TDeltaMessageChange>);
begin
  const RequiredLength = FCount + Length(PageChanges);
  const NeedsToGrow = (RequiredLength > Length(FChanges));
  if NeedsToGrow then
  begin
    const DoubledLength = 2 * Length(FChanges);
    const GrownLength   = Max(RequiredLength, DoubledLength);
    SetLength(FChanges, GrownLength);
  end;

  for var Change in PageChanges do
  begin
    FChanges[FCount] := Change;
    Inc(FCount);
  end;
end;

function TMailClient.TDeltaChangeList.ToArray: TArray<TDeltaMessageChange>;
begin
  Result := Copy(FChanges, 0, FCount);
end;

end.
