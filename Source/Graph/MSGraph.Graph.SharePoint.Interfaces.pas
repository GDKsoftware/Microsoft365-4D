unit MSGraph.Graph.SharePoint.Interfaces;

interface

uses
  System.SysUtils,
  System.Classes,
  MSGraph.Graph.SharePoint.Types;

type
  ISharePointClient = interface
    ['{E5F6A7B8-C9D0-4E5F-2A3B-4C5D6E7F8A9B}']
    function ListSites(const Query: string; const Top: Integer = 25): TArray<TSite>;
    function GetSite(const SiteId: string): TSite;
    function ListDriveItems(const SiteId: string; const FolderId: string;
      const Top: Integer = 50; const OrderBy: string = ''): TArray<TDriveItem>;
    function SearchDriveItems(const SiteId: string; const Query: string;
      const Top: Integer = 25; const OrderBy: string = ''): TArray<TDriveItem>;
    function GetDriveItemContent(const SiteId: string; const ItemId: string): TDriveItem;
    function DownloadDriveItemBytes(const SiteId: string; const Item: TDriveItem): TBytes;
    // Writes the file to the end of Destination, outside the response size limit of the transport.
    procedure DownloadDriveItemToStream(const SiteId: string; const Item: TDriveItem; const Destination: TStream);

    function ListSitePages(const SiteId: string; const Top: Integer = 25): TArray<TSitePage>;
    function GetSitePageContent(const SiteId: string; const PageId: string): TSitePage;
  end;

implementation

end.
