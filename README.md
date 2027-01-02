# Microsoft365-4D

<img src="logo.png" align="right" width="128" alt="Microsoft365-4D logo"/>

![Delphi Version](https://img.shields.io/badge/Delphi-11%2C%2012%2C%2013-red)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux-blue)
![License](https://img.shields.io/badge/license-MIT-green)

Pure Delphi library for Microsoft Graph API integration. Provides OAuth2 authentication with PKCE and typed clients for Mail, Calendar, Contacts, and SharePoint.

## Table of Contents

- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Project Structure](#project-structure)
- [API Reference](#api-reference)
- [Demo Application](#demo-application)
- [Azure AD App Registration](#azure-ad-app-registration)
- [Token Storage](#token-storage)
- [License](#license)
- [About GDK Software](#about-gdk-software)

## Features

- **OAuth2 + PKCE** authentication flow for Microsoft identity platform
- **Mail** -search, read, draft, send, delete, move messages, list folders, attachments
- **Calendar** -list, create, update, delete events, check schedule availability
- **Contacts** -search, create, update, delete contacts
- **SharePoint** -browse sites, list/search drive items, get file content
- **Drive** -read, write, move and delete files in OneDrive or a SharePoint library, with optimistic concurrency and delta queries
- **Pluggable logging** -`TLogProc` callback, no global logger
- **Shared HTTP client** -all Graph clients can share a single `TGraphHttpClient`
- **Shared mailbox support** -access shared/delegated mailboxes via `MailboxAddress` property
- **Typed responses** -all API calls return strongly-typed records (`TMailMessage`, `TCalendarEvent`, etc.)
- **Interface-based** -all clients implement interfaces (`IMailClient`, `ICalendarClient`, etc.) for dependency injection

## Requirements

- Delphi 11 Alexandria or later (RAD Studio 11.x+)
- Azure AD App Registration with appropriate API permissions

## Installation

### Using as a Library

Add the `Source/OAuth2` and `Source/Graph` directories to your project's search path:

```
Source\OAuth2;Source\Graph
```

Then add the units you need to your uses clause:

```pascal
uses
  MSGraph.OAuth2.Types,
  MSGraph.OAuth2.PKCE,
  MSGraph.OAuth2.Client,
  MSGraph.OAuth2.TokenStore,
  MSGraph.Graph.Http,
  MSGraph.Graph.Mail.Interfaces,
  MSGraph.Graph.Mail,
  MSGraph.Graph.Calendar.Interfaces,
  MSGraph.Graph.Calendar,
  MSGraph.Graph.Contacts.Interfaces,
  MSGraph.Graph.Contacts,
  MSGraph.Graph.SharePoint.Interfaces,
  MSGraph.Graph.SharePoint;
```

## Quick Start

### 1. Configure OAuth2

```pascal
var Config: TOAuth2Config;
Config.ClientId := 'your-client-id';
Config.ClientSecret := 'your-client-secret';
Config.TenantId := 'your-tenant-id';
Config.RedirectUri := 'http://localhost:8080/oauth/callback';
Config.Scopes := TArray<string>.Create(
  'openid', 'offline_access',
  'Mail.Read', 'Mail.ReadWrite', 'Mail.Send',
  'Calendars.ReadWrite', 'Contacts.ReadWrite',
  'Sites.Read.All', 'User.Read'
);
```

### 2. Authenticate with PKCE

```pascal
var PKCESession := TOAuth2PKCE.Generate;
var OAuthClient := TOAuth2Client.Create(Config);

var AuthUrl := OAuthClient.GenerateAuthorizationUrl(PKCESession);
// Open AuthUrl in browser, handle callback to receive authorization code

var Tokens := OAuthClient.ExchangeCodeForToken(Code, PKCESession.CodeVerifier);
```

### 3. Use Graph Clients

```pascal
var Mail: IMailClient := TMailClient.Create(Tokens.AccessToken);
var SearchResult := Mail.SearchMessages('*', '', 10, 0);
for var Msg in SearchResult.Messages do
  WriteLn(Msg.Subject, ' - ', Msg.From.Address);
```

### 4. Refresh Tokens

```pascal
if Tokens.IsExpiringSoon(300) then
begin
  var NewTokens := OAuthClient.RefreshAccessToken(Tokens.RefreshToken);
  if NewTokens.RefreshToken.IsEmpty then
    NewTokens.RefreshToken := Tokens.RefreshToken;
end;
```

### 5. Share a Single HTTP Client

All Graph clients accept an existing `TGraphHttpClient`, allowing you to share one connection across multiple services:

```pascal
var Http := TGraphHttpClient.Create(Tokens.AccessToken);
var Mail: IMailClient := TMailClient.Create(Http);
var Calendar: ICalendarClient := TCalendarClient.Create(Http);
```

### 6. Access Shared Mailboxes

Set `MailboxAddress` on `TGraphHttpClient` to target a shared or delegated mailbox. When empty (default), endpoints use `/me`. When set, endpoints use `/users/{address}`:

```pascal
var Http := TGraphHttpClient.Create(Tokens.AccessToken);
Http.MailboxAddress := 'projects@company.com';
var Mail: IMailClient := TMailClient.Create(Http);
var Messages := Mail.SearchMessages('*', '', 10, 0);
```

This requires the `Mail.Read.Shared` and/or `Mail.Send.Shared` delegated permissions in your Azure AD app registration.

One restriction applies to large attachments: with delegated permissions Microsoft Graph refuses to attach a file larger than 3 MB to a message in a shared or delegated mailbox and answers `HTTP 403 Forbidden`. Only the signed-in user's own mailbox works that way. Use application permissions when a shared mailbox has to send large attachments. When `AddAttachment` gets a `403` on a request against another mailbox, it appends this as a hint to the error message. The hint is only a hint: `MailboxAddress` being set does not prove the mailbox is shared, so Microsoft's own message is always reported alongside it and never replaced.

### 7. Add Custom Internet Message Headers

`CreateDraft` has an overload that takes custom headers. They are written to the message as `internetMessageHeaders` and travel with it when the draft is sent:

```pascal
var Draft := Mail.CreateDraft('Subject', 'Body', ['recipient@company.com'], [], [], False,
  [TMailHeader.Create('x-example-id', '42')]);
Mail.SendDraft(Draft.Id);
```

Microsoft Graph requires a custom header name to start with `x-`, and accepts at most five custom headers per message. The library validates the headers before sending anything and raises `EInvalidMailHeaderException` with a readable message when a rule is broken:

| Rule | Rejected example |
|------|------------------|
| At most five custom headers per message | six headers |
| The name must not be empty | `''` |
| The name must start with `x-` (case insensitive) | `Example-Id` |
| The name may contain printable ASCII only, and no `:` | `x-example-id:42`, `x-example-id ` |
| The value must not contain control characters or line separators | `42<CR><LF>x-injected: yes` |
| The same name must not be supplied twice (case insensitive) | `x-example-id` and `X-Example-Id` |

Names are sent exactly as supplied — the library does not change their casing.

Graph accepts `internetMessageHeaders` only when a message is created, so `UpdateDraft` does not offer this parameter.

Two things to know about the receiving side. Exchange Online maps a custom header name to a named property on first use, and does not store the value on that very first message — only later messages carrying the same header name keep their value. A transport rule or the header firewall can also strip custom headers in transit.

### 8. Attach Files of Any Supported Size

`AddAttachment` picks its own route based on the size of the file. Callers pass the bytes and do not choose:

```pascal
var Draft := Mail.CreateDraft('Report', 'See attached', ['recipient@company.com'], [], [], False);
Mail.AddAttachment(Draft.Id, 'report.pdf', 'application/pdf', TFile.ReadAllBytes(ReportPath));
Mail.SendDraft(Draft.Id);
```

A caller that needs the attachment id afterwards — to remove or inspect the attachment later — calls `AddAttachmentAndGetId` instead, which returns the id in place of the plain success flag:

```pascal
var AttachmentId := Mail.AddAttachmentAndGetId(Draft.Id, 'report.pdf', 'application/pdf',
  TFile.ReadAllBytes(ReportPath));
```

Both methods raise the same exceptions on failure; `AddAttachmentAndGetId` only ever returns once the upload succeeded and its id is known.

| Size | Route |
|------|-------|
| Below 3 MB | The file is posted as part of the message itself |
| 3 MB up to 25 MB | An upload session is created on the existing draft and the file is uploaded in chunks of 3 MiB |

Microsoft does not document the exact byte count behind "3 MB", so both routes can refuse a file that sits right on the boundary. The library handles that itself: a message-body upload rejected with `HTTP 413` is retried once through an upload session, and an upload session rejected with `ErrorAttachmentSizeShouldNotBeLessThanMinimumSize` is retried once through the message body. It never switches more than once.

An empty file and a file over 25 MB are rejected with `EInvalidAttachmentException` before any request is sent.

When a chunk fails, the library cancels the upload session and raises `EGraphApiException` naming the file, its size, the byte range that failed and the HTTP status. The draft is never sent and is left untouched, so the caller can retry or call `DeleteDraft`. There is no automatic retry: every non-success status ends the upload.

A connection that drops halfway is treated the same way. The transport error is caught, the upload session is cancelled, and an `EGraphApiException` naming the file, its size, the byte range that was in flight and the original error message is raised in its place, so a caller never sees a bare socket error and never leaves an upload session behind.

Cancelling that session can itself fail. When the `DELETE` answers with a non-success status or does not answer at all, that is logged and appended to the exception the caller already gets, rather than replacing it: the reason the upload failed stays the headline, and the fact that a session was left behind at Microsoft is visible right after it.

The last `PUT` of a successful upload answers `HTTP 201 Created` with a `Location` header holding the attachment id. If that header is missing or holds no id, `EGraphApiException` is raised as well. The upload itself did succeed in that case, and the message says so: the attachment is on the draft, but its id could not be determined, so `AddAttachmentAndGetId` tells the caller instead of handing back an empty string. The upload session is not cancelled, because there is nothing left to cancel.

Graph itself accepts attachments up to 150 MB, but the library caps at 25 MB. That stays under the message size limit of the mailbox, 35 MB by default in Exchange Online, so an upload accepted by the library is not expected to fail later at `SendDraft` for size reasons alone.

`Mail.ReadWrite` is required to create the upload session; `Mail.Send` remains required to send the draft.

### 9. Keep Outlook's Replied and Forwarded Markers in Sync

Graph creates a correctly threaded reply, but it leaves the original message untouched. Outlook draws its arrow in the message list and the "You replied to this message on ..." bar from MAPI properties on that original, so without them a reply made through Graph looks unanswered in Outlook.

`CreateReplyDraft`, `CreateForwardDraft` and `ForwardMessage` write those properties themselves:

```delphi
Mail.CreateReplyDraft(MessageId, '<p>Thanks!</p>', [], True);
Mail.CreateForwardDraft(MessageId, '<p>Can you pick this up?</p>', ['colleague@example.com'], [], True);
Mail.ForwardMessage(MessageId, 'FYI', ['colleague@example.com']);
```

`CreateForwardDraft` leaves the forward in Drafts, like `CreateReplyDraft` does for a reply; `ForwardMessage` sends it at once and needs `Mail.Send`. The draft keeps the attachments of the original, and your text goes above the quoted message. A plain text draft quotes the original as plain text. A forward without recipients raises `EInvalidRecipientException` before any request is sent.

| Property | Value |
|----------|-------|
| `Integer 0x1080` (`PidTagIconIndex`) | 261 replied, 262 forwarded |
| `Integer 0x1081` (`PidTagLastVerbExecuted`) | 102 reply to sender, 103 reply all, 104 forward |
| `SystemTime 0x1082` (`PidTagLastVerbExecutionTime`) | The moment the verb ran, in UTC |

The three belong together. The bar in the reading pane comes from the verb and its timestamp, the arrow in the message list from the icon index, so writing only the verb leaves the list looking unanswered.

For a reply the marker is written when the draft is created, because the library never sends it: the user does that from Outlook. A draft that is deleted afterwards therefore leaves the original marked as replied. Pass `False` as the last argument to skip the marker, or call `SetMessageLastVerb` yourself at the moment that suits your flow:

```delphi
Mail.CreateReplyDraft(MessageId, Body, [], True, True, False);
Mail.SendDraft(DraftId);
Mail.SetMessageLastVerb(MessageId, TMailLastVerb.ReplyToAll);
```

### 10. Read a Message as Plain Text

Most mail arrives as HTML, and the body of a reply carries the whole thread below it. For a summary or a search that is mostly markup and repetition. Ask Graph for plain text, and optionally for the unique body: only the part that this message added to the conversation.

```delphi
const MailMessage = Mail.GetMessage(MessageId, TMailBodyFormat.Text, True);
Writeln(MailMessage.UniqueBody);
```

Graph does the conversion itself, triggered by the header `Prefer: outlook.body-content-type="text"`. `Body` is always filled; `UniqueBody` only when you pass `True`, because selecting it roughly doubles the response.

### 11. Read and Write Files in a Drive

`IGraphDriveClient` works on one drive: the signed-in user's OneDrive (`TGraphDriveConfig.ForMyDrive`), a SharePoint document library (`TGraphDriveConfig.ForDrive` with the drive id), or a folder in someone else's drive such as a shared folder (`TGraphDriveConfig.ForFolder` with the drive id and the folder's item id). Paths are relative to the drive root, or to the folder for `ForFolder`, and are percent-encoded by the client.

```delphi
const Drive: IGraphDriveClient = TGraphDriveClient.Create(TGraphDriveConfig.ForMyDrive(Tokens.AccessToken));

const Item = Drive.GetItem('Notes/2026-10-14 Idea.md');
const Content = Drive.DownloadContent(Item.DownloadUrl);

var Request := TGraphDriveUploadRequest.ForPath('Notes/2026-10-14 Idea.md', TGraphDriveWriteMode.IfMatch);
Request.ETag := Item.ETag;
Drive.Upload(Request, TEncoding.UTF8.GetBytes('# Idea'));
```

A drive id and a folder id each fill one path segment: `ForDrive` and `ForFolder` percent-encode them and raise `EGraphDriveValidationError` for an empty id, `.` or `..`.

`IfMatch` fails with `EGraphDrivePreconditionFailedError` when someone else changed the file since `GetItem`; `FailIfExists` fails with `EGraphDriveConflictError` when the name is taken. `Delta('')` starts a delta query and `LatestDeltaLink` returns a link that only reports changes from now on; follow `NextLink` until the page carries a `DeltaLink`, and start over when a link raises `EGraphDriveResyncRequiredError`. The client only follows next and delta links that point at its own Graph base URL, so the access token never leaves for another host, and `DownloadContent` sends no token at all because download URLs are pre-authenticated. `DownloadContent` returns the file in memory, up to the response size limit of the transport; `DownloadContentToStream` writes a file of any size to a stream of yours.

### 12. Ids, Links and Error Details

Every id a client puts in a Graph path fills exactly one path segment. Message, folder, attachment, event, contact, site, drive item and page ids and the `MailboxAddress` are percent-encoded: everything outside `A-Z a-z 0-9 - . _ ~` becomes `%XX`, so a `/`, `?`, `#` or `%` in an id stays part of the id. An id that is empty, `.` or `..` raises `EInvalidGraphIdException` before any request is sent. Pass ids as Graph returned them, not percent-encoded.

`DeltaSyncMessages`, `DeltaSyncMessagesPage` and the paging of `SearchEvents` follow a delta link or next link only when it starts with the Graph base URL (`https://graph.microsoft.com/v1.0/`). `GetAbsoluteUrl` and `GetAbsoluteUrlWithHeaders` raise `EGraphApiException` for any other URL, so these calls send the access token to Microsoft Graph only.

`SearchEvents` reads the calendar view page by page and filters on subject and body itself. It reads at most `DefaultMaxEventSearchPages` pages (50) and raises `EEventSearchLimitException` when Graph has more pages than that, so the result is either complete or an exception. `SearchEventPages` takes the page limit as an argument and returns a `TSearchEventsResult`: the matches of the pages it read in `Events`, and `HasMore` set when it stopped at the limit while Graph had more pages. A limit below 1 means the default.

A delta sync of a mail folder comes in pages. `DeltaSyncMessagesPage` reads one page and returns a `TDeltaSyncPage` with the changes of that page and the link to go on with, so you decide how far to read and can store each page before asking for the following one:

```pascal
var Page := Mail.DeltaSyncMessagesPage('inbox', StoredDeltaLink);
StoreChanges(Page.Changes);
while Page.HasMore do
begin
  const NextLink = Page.NextLink;
  Page := Mail.DeltaSyncMessagesPage('inbox', NextLink);
  StoreChanges(Page.Changes);
end;
StoredDeltaLink := Page.DeltaLink;
```

An empty link starts a full sync, the `NextLink` of a page continues the sync, and the `DeltaLink` of the last page asks for the changes since that sync. `DeltaSyncMessages` walks the pages itself and returns every change in one `TDeltaSyncResult`; `InitializeDeltaLink` walks them to return the delta link alone. Both read at most `DefaultMaxDeltaSyncPages` pages (10,000) and raise `EDeltaSyncLimitException` when Graph has more pages than that, so the result is either complete or an exception. Each has an overload that takes the page limit as `MaxPages`; a limit below 1 means the default. An expired delta link raises `EDeltaLinkExpiredException` in all of them.

The transport holds a response in memory up to a size limit: `DefaultMaxResponseBytes` (64 MiB), or the limit you pass to `TNetHttpTransport.Create`; a limit below 1 means the default. A larger response raises `EResponseSizeLimitException` while it comes in, whatever its `Content-Length` header says and whatever its status is. The limit covers every call that returns JSON and every call that returns content in memory: `GetAttachmentContent`, `GetMessageMimeContent`, `DownloadDriveItemBytes`, `GetRawBytes` and the drive client's `DownloadContent`. To set your own limit, create the transport and hand it to the client:

```pascal
const Transport: IGraphHttpTransport = TNetHttpTransport.Create(8 * 1024 * 1024);
var Http := TGraphHttpClient.Create(Tokens.AccessToken, Transport);
var Mail: IMailClient := TMailClient.Create(Http);
```

Content of any size goes to a stream of yours, outside that limit: `DownloadAttachmentContent` and `DownloadMessageMimeContent` on the mail client, `DownloadDriveItemToStream` on the SharePoint client, `DownloadContentToStream` on the drive client and `GetRawToStream` on `TGraphHttpClient`. They append to the stream, which has to support `Seek` and `Size` (a `TFileStream` or `TMemoryStream` does). When the call fails with an HTTP status, the stream is back at the size it had before the call; when the connection breaks halfway, it holds the part that arrived.

```pascal
const Target = TFileStream.Create(FileName, fmCreate);
try
  Mail.DownloadAttachmentContent(MessageId, AttachmentId, Target);
finally
  Target.Free;
end;
```

`DownloadAttachmentContent` asks Graph for the raw content of the attachment: the file itself for a file attachment, the MIME content for an attached message or event. A reference attachment (a link to a file in OneDrive) has no content of its own and raises `EGraphApiException`.

When Graph answers with an error, the log callback gets one `ERROR` line with the HTTP status, Graph's error code and the request id, for example `Graph API HTTP 404, code ErrorItemNotFound, request-id 0f6c...`. The response body is logged at `DEBUG` only. The exception text holds the status and Graph's own error message; a response without a Graph error object gives the status alone.

The transport (`TNetHttpTransport`, used by every client including the drive client) follows redirects itself, up to five in a row; one more raises `EGraphApiException`. The `Authorization` header travels along only while the redirect stays on the scheme, host and port of the original request. A redirect to another host, such as the download address behind a `/content` call, is followed without that header. A redirect from `https` to `http` raises `EGraphApiException`. A `303`, and a `301` or `302` that answers a `POST`, continues as a `GET` without body.

A failed token request raises `EOAuth2TokenRequestException`. Its message holds the HTTP status and the error code of the token endpoint, such as `invalid_grant`. The description that Microsoft sends along, which can name accounts and trace ids, is available in `ErrorDescription`; `StatusCode` and `ErrorCode` are properties as well. The token request goes to the token endpoint only: a redirect answer is not followed and raises this exception with its status. The response of the token endpoint is held in memory up to `MaxTokenResponseBytes` (1 MiB), a fixed limit; a larger response raises `EOAuth2ResponseSizeLimitException` while it comes in, whatever its `Content-Length` header says and whatever its status is.

## Project Structure

```
Source/
  OAuth2/
    MSGraph.OAuth2.Types.pas              -Config records, token response, PKCE session, exceptions
    MSGraph.OAuth2.PKCE.pas               -PKCE code_verifier + code_challenge generation
    MSGraph.OAuth2.PKCE.Random.Interfaces.pas -IOAuth2PKCERandom, to supply your own random source
    MSGraph.OAuth2.PKCE.Random.pas        -Base class: encodes random bytes into verifier and state
    MSGraph.OAuth2.PKCE.Random.Windows.pas -Random bytes from BCryptGenRandom
    MSGraph.OAuth2.PKCE.Random.Posix.pas  -Random bytes from /dev/urandom
    MSGraph.OAuth2.Client.pas             -OAuth2 flow: auth URL, token exchange, refresh
    MSGraph.OAuth2.Exceptions.pas         -EOAuth2TokenRequestException with status, error code and description
    MSGraph.OAuth2.TokenEndpoint.pas      -Posts a form to the token endpoint, with the response size limit
    MSGraph.OAuth2.TokenStore.pas         -Thread-safe in-memory token + PKCE storage
  Graph/
    MSGraph.Graph.Http.pas                -Graph API HTTP client with error handling
    MSGraph.Graph.Http.Redaction.pas      -Masks sensitive query parameters before logging a URL
    MSGraph.Graph.Http.ErrorSummary.pas   -Status, error code and request id of a failed response, for the log
    MSGraph.Graph.Http.Redirect.pas       -Rules for following a redirect and for keeping the Authorization header
    MSGraph.Graph.Http.Redirect.Follower.pas -Follows redirects up to the limit
    MSGraph.Graph.Http.ResponseBuffer.pas -Holds a response in memory up to the size limit
    MSGraph.Graph.Http.Transport.pas      -TNetHttpTransport: sends requests, with the response size limit
    MSGraph.Graph.Path.pas                -Percent-encodes an id into one path segment
    MSGraph.Graph.JsonHelper.pas          -JSON parsing utilities (TGraphJson)
    MSGraph.Graph.Mail.Types.pas          -Mail record types (TMailMessage, TMailFolder, etc.)
    MSGraph.Graph.Mail.Interfaces.pas     -IMailClient and IAttachmentUploader interfaces
    MSGraph.Graph.Mail.Attachments.pas    -Attachment upload, small route and upload session
    MSGraph.Graph.Mail.pas                -TMailClient implementation
    MSGraph.Graph.Calendar.Types.pas      -Calendar record types (TCalendarEvent, TAttendee, etc.)
    MSGraph.Graph.Calendar.Interfaces.pas -ICalendarClient interface
    MSGraph.Graph.Calendar.pas            -TCalendarClient implementation
    MSGraph.Graph.Contacts.Types.pas      -Contact record types (TContact, TPostalAddress, etc.)
    MSGraph.Graph.Contacts.Interfaces.pas -IContactsClient interface
    MSGraph.Graph.Contacts.pas            -TContactsClient implementation
    MSGraph.Graph.SharePoint.Types.pas    -SharePoint record types (TSite, TDriveItem)
    MSGraph.Graph.SharePoint.Interfaces.pas -ISharePointClient interface
    MSGraph.Graph.SharePoint.pas          -TSharePointClient implementation
    MSGraph.Graph.Drive.Types.pas         -Drive config, item, page and upload request records
    MSGraph.Graph.Drive.Exceptions.pas    -EGraphDriveError and one class per HTTP failure
    MSGraph.Graph.Drive.Interfaces.pas    -IGraphDriveClient interface
    MSGraph.Graph.Drive.Path.pas          -Path-based item addresses with percent-encoding
    MSGraph.Graph.Drive.Mapper.pas        -JSON to drive records, HTTP status to exception
    MSGraph.Graph.Drive.pas               -TGraphDriveClient implementation
Examples/
    Microsoft365Demo.dpr                  -Console demo with interactive menu
    Microsoft365Demo.App.pas              -Demo application logic
    Microsoft365Demo.CallbackServer.pas   -Indy HTTP server for OAuth callback, on the loopback address
    Microsoft365Demo.CallbackQuery.pas    -Parameters of the OAuth redirect and the state check
    Microsoft365Demo.CallbackPage.pas     -HTML pages the callback server answers with
    Microsoft365Demo.AttachmentFile.pas   -Saves an attachment under a plain file name in one folder
```

## API Reference

### Exception Hierarchy

All library exceptions inherit from `EMSGraphException`:

| Exception | Inherits from | Raised by |
|-----------|---------------|-----------|
| `EMSGraphException` | `Exception` | Base exception for all Microsoft365-4D errors |
| `EOAuth2Exception` | `EMSGraphException` | Token exchange failures, invalid responses |
| `EOAuth2RandomException` | `EOAuth2Exception` | The system random source is unavailable while generating a PKCE session |
| `EOAuth2TokenRequestException` | `EOAuth2Exception` | The token endpoint answered with an error; carries `StatusCode`, `ErrorCode` and `ErrorDescription` |
| `EOAuth2ResponseSizeLimitException` | `EOAuth2Exception` | A response of the token endpoint that is larger than `MaxTokenResponseBytes` |
| `EGraphApiException` | `EMSGraphException` | Anything that stops a Graph call from succeeding: an HTTP error, a missing access token, an interrupted upload, or a request the library refuses to send |
| `ETokenStoreException` | `EMSGraphException` | Missing tokens, expired PKCE sessions |
| `EInvalidMailHeaderException` | `EGraphApiException` | Invalid custom mail header supplied by the caller |
| `EInvalidAttachmentException` | `EGraphApiException` | Attachment that is empty or larger than the supported maximum |
| `EInvalidRecipientException` | `EGraphApiException` | A forward without recipients |
| `EInvalidGraphIdException` | `EGraphApiException` | An id or mailbox address that is empty, `.` or `..` |
| `EEventSearchLimitException` | `EGraphApiException` | An event search over more pages than the default page limit |
| `EDeltaSyncLimitException` | `EGraphApiException` | A mail delta sync over more pages than the page limit |
| `EResponseSizeLimitException` | `EGraphApiException` | A response held in memory that is larger than the response size limit of the transport |
| `EGraphDriveError` | `EGraphApiException` | Any drive-client failure, with `StatusCode` and Graph's `ErrorCode`; subclasses per failure (`...AuthenticationError`, `...NotFoundError`, `...ConflictError`, `...PreconditionFailedError`, `...ResyncRequiredError`, `...RateLimitError`, `...ServerError`, `...NetworkError`, `...MappingError`, `...ValidationError`) |
| `EDeltaLinkExpiredException` | `EGraphApiException` | An expired delta link, so a full resynchronisation is needed |

The validation exceptions sit under `EGraphApiException` on purpose: they report a Graph call that will not succeed, in the same way as a rejected access token does. A caller that handles `EGraphApiException` therefore catches every reason a mail operation can fail, and can still catch the specific class when it wants to tell the cases apart.

### TMailClient

| Method | Description |
|--------|-------------|
| `SearchMessages(Query, FolderId, Top, Skip)` | Search or list messages |
| `GetMessage(MessageId)` | Get full message by ID |
| `GetMessage(MessageId, BodyFormat, IncludeUniqueBody)` | Get a message with its body as HTML or plain text, optionally with the unique body |
| `GetMessageAttachments(MessageId)` | List attachments |
| `GetAttachmentContent(MessageId, AttachmentId)` | Get attachment content in memory, up to the response size limit |
| `DownloadAttachmentContent(MessageId, AttachmentId, Destination)` | Write the content of an attachment of any size to a stream |
| `GetMessageMimeContent(MessageId)` | The message as MIME in memory, up to the response size limit |
| `DownloadMessageMimeContent(MessageId, Destination)` | Write the message as MIME to a stream |
| `DeltaSyncMessagesPage(FolderId, Link)` | One page of a delta sync, with the `NextLink` or `DeltaLink` to go on with |
| `DeltaSyncMessages(FolderId, DeltaLink)` / `DeltaSyncMessages(FolderId, DeltaLink, MaxPages)` | Every change since a delta link; raises `EDeltaSyncLimitException` when Graph has more pages than the limit |
| `InitializeDeltaLink(FolderId)` / `InitializeDeltaLink(FolderId, MaxPages)` | The delta link of a folder as it is at the moment of the call, under the same page limit |
| `CreateDraft(Subject, Body, To, Cc, Bcc, IsHtml)` | Create draft |
| `CreateDraft(Subject, Body, To, Cc, Bcc, IsHtml, Headers)` | Create draft with custom internet message headers |
| `UpdateDraft(MessageId, Subject, Body, To, Cc, Bcc, IsHtml)` | Update existing draft |
| `AddAttachment(MessageId, FileName, ContentType, ContentBytes)` | Attach a file to a draft, picking the message-body route or an upload session by size |
| `AddAttachmentAndGetId(MessageId, FileName, ContentType, ContentBytes)` | Same as `AddAttachment`, but returns the attachment id instead of a plain success flag |
| `SendDraft(MessageId)` | Send a draft message |
| `DeleteDraft(MessageId)` | Delete a draft |
| `CreateReplyDraft(MessageId, Body, Cc, IsHtml, ReplyAll, MarkOriginalAsReplied)` | Create a threaded reply as a draft; marks the original as replied unless you pass `False` |
| `CreateForwardDraft(MessageId, Body, To, Cc, IsHtml, MarkOriginalAsForwarded)` | Create a forward as a draft, with the original's attachments; marks the original as forwarded unless you pass `False` |
| `ForwardMessage(MessageId, Comment, Recipients, MarkOriginalAsForwarded)` | Forward a message; marks the original as forwarded unless you pass `False` |
| `SetMessageLastVerb(MessageId, Verb)` | Record replied/forwarded on a message, so Outlook shows the arrow and the "You replied on ..." bar |
| `MoveMessage(MessageId, FolderId)` | Move message to folder |
| `ListMailFolders(ParentFolderId)` | List mail folders |
| `GetMailboxSignature` | Get HTML signature |

### TCalendarClient

| Method | Description |
|--------|-------------|
| `ListEvents(Start, End, Top, Timezone)` | List calendar events in range |
| `SearchEvents(Query, Start, End, Timezone, BodyAsText)` | Events in range whose subject or body contains `Query`; raises `EEventSearchLimitException` when the range holds more pages than `DefaultMaxEventSearchPages` |
| `SearchEventPages(Query, Start, End, MaxPages, Timezone, BodyAsText)` | The same search over at most `MaxPages` pages; returns the matches so far with `HasMore` set when Graph has more pages |
| `GetEvent(EventId)` | Get event details; `Organizer` holds the organizer's name and `OrganizerEmail` the address as Graph sends it |
| `CreateEvent(Subject, Start, End, Location, Body, Attendees, IsAllDay, TimeZone, Sensitivity, IsOnlineMeeting)` | Create event; `Sensitivity` is a `TEventSensitivity` (`Normal`, `Personal`, `Private`, `Confidential`), default `Normal`. `IsOnlineMeeting` makes it a Teams meeting and returns the join link in `OnlineMeetingUrl`. Graph sends the invitations as soon as an event has attendees |
| `UpdateEvent(EventId, Subject, Start, End, Location, Body, Attendees, IsAllDay, TimeZone, Sensitivity)` | Update event; a `Normal` sensitivity leaves the stored value untouched |
| `ChangeEvent(EventId, Changes)` | Update only the fields set in a `TEventChanges` record (subject, start, end, location, attendees, online meeting); a field left at its default keeps its stored value. `Attendees` replaces the whole list |
| `DeleteEvent(EventId)` | Delete event |
| `GetScheduleAvailability(Schedules, Start, End, Timezone)` | Check availability |

### TContactsClient

| Method | Description |
|--------|-------------|
| `SearchContacts(Query, Top)` | Search or list contacts |
| `GetContact(ContactId)` | Get contact details |
| `CreateContact(GivenName, Surname, Email, Phone, Company, JobTitle)` | Create contact |
| `UpdateContact(ContactId, GivenName, Surname, Email, Phone, Company, JobTitle)` | Update contact |
| `DeleteContact(ContactId)` | Delete contact |

### TSharePointClient

| Method | Description |
|--------|-------------|
| `ListSites(Query, Top)` | Search SharePoint sites |
| `GetSite(SiteId)` | Get site details |
| `ListDriveItems(SiteId, FolderId, Top)` | List items in drive/folder |
| `SearchDriveItems(SiteId, Query, Top)` | Search drive items |
| `GetDriveItemContent(SiteId, ItemId)` | Get item details + download URL |
| `DownloadDriveItemBytes(SiteId, Item)` | File bytes in memory, up to the response size limit |
| `DownloadDriveItemToStream(SiteId, Item, Destination)` | Write a file of any size to a stream |

### TGraphDriveClient

| Method | Description |
|--------|-------------|
| `GetItem(Path)` | Item metadata, including eTag and download URL |
| `ListChildren(Path)` / `ListNext(NextLink)` | Children of a folder, page by page |
| `DownloadContent(DownloadUrl)` | File bytes in memory, up to the response size limit, without sending the token |
| `DownloadContentToStream(DownloadUrl, Destination)` | Write a file of any size to a stream, without sending the token |
| `Upload(Request, Content)` | Create or replace a file (`Replace`, `FailIfExists`, `IfMatch`) |
| `CreateFolder(ParentPath, Name)` | Create a folder; fails when the name exists |
| `Move(Path, NewParentId, NewName)` | Move and/or rename an item |
| `Delete(Path)` | Move an item to the recycle bin |
| `Delta(Link)` / `LatestDeltaLink` | Changes since a delta link |

## Demo Application

The `Examples/` folder contains a console application demonstrating the full OAuth2 flow and all Graph API operations.

### Running the Demo

```bash
Microsoft365Demo.exe --client-id "your-id" --client-secret "your-secret" --tenant-id "your-tenant" --redirect-uri "http://localhost:8080/oauth/callback"
```

All parameters can also be provided interactively when omitted. Available options:

| Parameter | Description | Default |
|-----------|-------------|---------|
| `--client-id` | Azure AD application ID | *(prompted)* |
| `--client-secret` | Azure AD client secret | *(prompted)* |
| `--tenant-id` | Azure AD tenant ID | *(prompted)* |
| `--redirect-uri` | OAuth2 redirect URI | `http://localhost:8080/oauth/callback` |
| `--port` | Local callback server port | `8080` |

The callback server listens on `127.0.0.1` only and accepts the one redirect that carries the `state` of the running sign-in. Any other request gets an error status and the demo keeps waiting.

### Demo Menu

The demo provides an interactive menu with the following options:

1. Authenticate (opens browser for Microsoft login)
2. List messages
3. Read message by ID (saves its attachments in `Microsoft365Demo` under your Downloads folder, without overwriting existing files)
4. Send email (create draft + send)
5. List mail folders
6. List calendar events
7. Create calendar event
8. Search contacts
9. List SharePoint sites
10. Refresh token manually

## Azure AD App Registration

1. Go to [Azure Portal](https://portal.azure.com) > **Microsoft Entra ID** > **App registrations** > **New registration**
2. Set **Redirect URI** to your callback URL (Web platform), e.g. `http://localhost:8080/oauth/callback`
3. Create a **Client secret** under **Certificates & secrets**
4. Add **API permissions** (Microsoft Graph, Delegated):

| Permission | Description |
|---|---|
| `openid` | Sign-in |
| `profile` | User profile |
| `offline_access` | Refresh tokens |
| `Mail.Read` | Read mail |
| `Mail.ReadWrite` | Create/edit drafts |
| `Mail.Send` | Send mail |
| `MailboxSettings.Read` | Read mailbox signature |
| `Calendars.ReadWrite` | Calendar access |
| `Contacts.ReadWrite` | Contacts access |
| `Sites.Read.All` | SharePoint read access |
| `Files.ReadWrite` | OneDrive read and write access for `TGraphDriveClient` |
| `Sites.ReadWrite.All` | SharePoint library write access for `TGraphDriveClient` |
| `User.Read` | User info |
| `Mail.Read.Shared` | Read shared/delegated mailboxes |
| `Mail.Send.Shared` | Send from shared/delegated mailboxes |

5. Click **Grant admin consent** if you have admin rights

## Token Storage

The included `TTokenStore` stores tokens **in-memory only** and is intended for demo/development use. For production:

- Persist tokens to a database, file, or OS-level credential store
- **Encrypt** refresh tokens and access tokens before storage
- Implement your own storage by subclassing or replacing `TTokenStore`

## License

MIT License. See [LICENSE](LICENSE) for details.

## Commercial Support

This library is MIT licensed and free to use. For companies that depend on it commercially we offer support and maintenance agreements with guaranteed response times, and sponsored development of features you need. Contact us at [gdksoftware.com/contact-us](https://gdksoftware.com/contact-us) or open an issue to get in touch.

## About GDK Software

Microsoft365-4D is developed by [GDK Software](https://gdksoftware.com), a Delphi-focused software company building developer tools, MCP integrations, and enterprise applications.
