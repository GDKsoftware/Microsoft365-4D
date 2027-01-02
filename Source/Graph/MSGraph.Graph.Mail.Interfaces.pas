unit MSGraph.Graph.Mail.Interfaces;

interface

uses
  System.SysUtils,
  System.Classes,
  MSGraph.Graph.Mail.Types;

const
  DefaultMaxDeltaSyncPages = 10000;

type
  IAttachmentUploader = interface
    ['{6E1C0A73-58B4-4F2D-9A6E-4C7D18B5E930}']
    function Upload(const MessageEndpoint: string; const FileName: string;
      const ContentType: string; const ContentBytes: TBytes): string;
  end;

  IMailClient = interface
    ['{B2C3D4E5-F6A7-4B5C-9D0E-1F2A3B4C5D6E}']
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

    // Write the content to the end of Destination, outside the response size limit of the transport.
    procedure DownloadMessageMimeContent(const MessageId: string; const Destination: TStream);
    procedure DownloadAttachmentContent(const MessageId: string; const AttachmentId: string; const Destination: TStream);

    // Read at most DefaultMaxDeltaSyncPages or MaxPages pages and raise EDeltaSyncLimitException
    // when Graph has more pages than that. A MaxPages below 1 means DefaultMaxDeltaSyncPages.
    function DeltaSyncMessages(const FolderId: string; const DeltaLink: string): TDeltaSyncResult; overload;
    function DeltaSyncMessages(const FolderId: string; const DeltaLink: string; const MaxPages: Integer): TDeltaSyncResult; overload;
    function InitializeDeltaLink(const FolderId: string): string; overload;
    function InitializeDeltaLink(const FolderId: string; const MaxPages: Integer): string; overload;

    // Reads one page. An empty Link starts a full sync, the NextLink of a page continues
    // the sync and a DeltaLink asks for the changes since the sync that returned it.
    function DeltaSyncMessagesPage(const FolderId: string; const Link: string): TDeltaSyncPage;
  end;

implementation

end.
