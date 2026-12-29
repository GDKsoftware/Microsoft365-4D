unit MSGraph.Graph.Calendar;

interface

uses
  System.JSON,
  MSGraph.OAuth2.Types,
  MSGraph.Graph.Http,
  MSGraph.Graph.Calendar.Types,
  MSGraph.Graph.Calendar.Interfaces;

type
  TCalendarClient = class(TInterfacedObject, ICalendarClient)
  strict private
    FGraphClient: TGraphHttpClient;
    FOwnsClient: Boolean;

    const
      SensitivityKey = 'sensitivity';
      SubjectKey = 'subject';
      StartKey = 'start';
      EndKey = 'end';
      LocationKey = 'location';
      DisplayNameKey = 'displayName';
      AttendeesKey = 'attendees';
      IsOnlineMeetingKey = 'isOnlineMeeting';
      OnlineMeetingKey = 'onlineMeeting';
      OnlineMeetingProviderKey = 'onlineMeetingProvider';
      JoinUrlKey = 'joinUrl';
      CommentKey = 'comment';
      SendResponseKey = 'sendResponse';
      AcceptAction = 'accept';
      DeclineAction = 'decline';
      TentativelyAcceptAction = 'tentativelyAccept';
      TeamsProvider = 'teamsForBusiness';
      NoEventChanges = 'The event changes are empty: set at least one field';
      EventActionEndpointFormat = '%s/%s';
      SearchLimitReached = 'The event search stopped after %d pages while Graph has more: search a shorter period';

    function DateTimeToISO8601(const Value: TDateTime): string;
    function DateTimeTimeZone(const Value: TDateTime; const TimeZone: string): TJSONObject;
    function LocationObject(const DisplayName: string): TJSONObject;
    function BuildAttendeesArray(const Attendees: TArray<string>): TJSONArray;
    procedure AddOnlineMeeting(const EventObj: TJSONObject);
    function BuildEventBody(const Subject: string; const StartDateTime: TDateTime;
      const EndDateTime: TDateTime; const Location: string; const Body: string;
      const Attendees: TArray<string>; const IsAllDay: Boolean; const TimeZone: string;
      const Sensitivity: TEventSensitivity; const IsOnlineMeeting: Boolean): TJSONObject;
    function BuildChangesBody(const Changes: TEventChanges): TJSONObject;
    function PatchEvent(const EventId: string; const EventObj: TJSONObject): TCreateEventResult;
    function RespondToEvent(const EventId: string; const Action: string; const Comment: string; const SendResponse: Boolean): Boolean;
    function BuildResponseBody(const Comment: string; const SendResponse: Boolean): TJSONObject;
    function PostResponse(const EventId: string; const Action: string; const RequestObj: TJSONObject): Boolean;

    function EndpointCalendarView: string;
    function EndpointEvents: string;
    function EventEndpoint(const EventId: string): string;
    function EndpointGetSchedule: string;

    class function ParseAttendee(const AttendeeObj: TJSONObject): TAttendee; static;
    class function ParseAttendees(const EventObj: TJSONObject): TArray<TAttendee>; static;
    class function ParseEvent(const EventObj: TJSONObject): TCalendarEvent; static;
    class function ParseOnlineMeetingUrl(const EventObj: TJSONObject): string; static;
    class function ParseEventResult(const Response: TJSONObject): TCreateEventResult; static;
    class function ParseScheduleItem(const ItemObj: TJSONObject): TScheduleItemEntry; static;
    class function ParseScheduleResult(const ScheduleObj: TJSONObject): TScheduleResult; static;

    // PreferTokens are tokens that go in the HTTP "Prefer:" header
    // (e.g. 'outlook.timezone="Europe/Amsterdam"', 'outlook.body-content-type="text"').
    // The helper joins them comma-separated into a single Prefer header line.
    function FetchCalendarPage(const QueryParams: string; const PreferTokens: TArray<string>;
      out NextLink: string): TArray<TCalendarEvent>;
    function FetchCalendarPageFromUrl(const FullUrl: string; const PreferTokens: TArray<string>;
      out NextLink: string): TArray<TCalendarEvent>;

    function SearchQueryParams(const StartDateTime: TDateTime; const EndDateTime: TDateTime): string;
    class function SearchPreferTokens(const Timezone: string; const BodyAsText: Boolean): TArray<string>; static;
    class function SelectMatches(const Page: TArray<TCalendarEvent>; const QueryLower: string): TArray<TCalendarEvent>; static;
  public
    constructor Create(const AccessToken: string; const LogProc: TLogProc = nil); overload;
    constructor Create(const GraphClient: TGraphHttpClient; const OwnsClient: Boolean = False); overload;
    destructor Destroy; override;

    function ListEvents(const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const Top: Integer = 50; const Timezone: string = ''): TArray<TCalendarEvent>;
    function SearchEvents(const Query: string;
      const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const Timezone: string = ''; const BodyAsText: Boolean = True): TArray<TCalendarEvent>;
    function SearchEventPages(const Query: string;
                              const StartDateTime: TDateTime;
                              const EndDateTime: TDateTime;
                              const MaxPages: Integer;
                              const Timezone: string;
                              const BodyAsText: Boolean): TSearchEventsResult;
    function GetEvent(const EventId: string): TCalendarEvent;
    function CreateEvent(const Subject: string; const StartDateTime: TDateTime;
      const EndDateTime: TDateTime; const Location: string; const Body: string;
      const Attendees: TArray<string>; const IsAllDay: Boolean;
      const TimeZone: string = DefaultCalendarTimeZone;
      const Sensitivity: TEventSensitivity = TEventSensitivity.Normal;
      const IsOnlineMeeting: Boolean = False): TCreateEventResult;
    function UpdateEvent(const EventId: string; const Subject: string;
      const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const Location: string; const Body: string; const Attendees: TArray<string>;
      const IsAllDay: Boolean; const TimeZone: string = DefaultCalendarTimeZone;
      const Sensitivity: TEventSensitivity = TEventSensitivity.Normal): TCreateEventResult;
    function ChangeEvent(const EventId: string; const Changes: TEventChanges): TCreateEventResult;
    function DeleteEvent(const EventId: string): Boolean;
    function GetScheduleAvailability(const Schedules: TArray<string>;
      const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const TimeZone: string = DefaultCalendarTimeZone): TArray<TScheduleResult>;

    function AcceptEvent(const EventId: string; const Comment: string = ''; const SendResponse: Boolean = True): Boolean;
    function DeclineEvent(const EventId: string; const Comment: string = ''; const SendResponse: Boolean = True): Boolean;
    function TentativelyAcceptEvent(const EventId: string; const Comment: string = ''; const SendResponse: Boolean = True): Boolean;
    function ProposeNewTime(const EventId: string; const NewTime: TProposedNewTime; const Comment: string = ''; const SendResponse: Boolean = True): Boolean;

    property GraphClient: TGraphHttpClient read FGraphClient;
  end;

implementation

uses
  System.SysUtils,
  System.NetEncoding,
  System.Generics.Collections,
  MSGraph.Graph.Path,
  MSGraph.Graph.JsonHelper;

constructor TCalendarClient.Create(const AccessToken: string; const LogProc: TLogProc);
begin
  inherited Create;
  FGraphClient := TGraphHttpClient.Create(AccessToken, LogProc);
  FOwnsClient := True;
end;

constructor TCalendarClient.Create(const GraphClient: TGraphHttpClient; const OwnsClient: Boolean);
begin
  inherited Create;
  FGraphClient := GraphClient;
  FOwnsClient := OwnsClient;
end;

destructor TCalendarClient.Destroy;
begin
  if FOwnsClient then
    FGraphClient.Free;
  inherited;
end;

function TCalendarClient.EndpointCalendarView: string;
begin
  Result := FGraphClient.GetUserPrefix + '/calendarView';
end;

function TCalendarClient.EndpointEvents: string;
begin
  Result := FGraphClient.GetUserPrefix + '/events';
end;

function TCalendarClient.EventEndpoint(const EventId: string): string;
begin
  Result := TGraphPath.ItemEndpoint(EndpointEvents, EventId);
end;

function TCalendarClient.EndpointGetSchedule: string;
begin
  Result := FGraphClient.GetUserPrefix + '/calendar/getSchedule';
end;

function TCalendarClient.DateTimeToISO8601(const Value: TDateTime): string;
begin
  Result := FormatDateTime('yyyy-mm-dd"T"HH:nn:ss', Value, TFormatSettings.Invariant);
end;

function TCalendarClient.DateTimeTimeZone(const Value: TDateTime; const TimeZone: string): TJSONObject;
begin
  Result := TJSONObject.Create;
  Result.AddPair('dateTime', DateTimeToISO8601(Value));
  Result.AddPair('timeZone', TimeZone);
end;

function TCalendarClient.LocationObject(const DisplayName: string): TJSONObject;
begin
  Result := TJSONObject.Create;
  Result.AddPair(DisplayNameKey, DisplayName);
end;

procedure TCalendarClient.AddOnlineMeeting(const EventObj: TJSONObject);
begin
  EventObj.AddPair(IsOnlineMeetingKey, TJSONBool.Create(True));
  EventObj.AddPair(OnlineMeetingProviderKey, TeamsProvider);
end;

function TCalendarClient.BuildAttendeesArray(const Attendees: TArray<string>): TJSONArray;
begin
  Result := TJSONArray.Create;
  for var Attendee in Attendees do
  begin
    if Attendee.Trim.IsEmpty then
      Continue;

    var AttendeeObj := TJSONObject.Create;
    var EmailObj := TJSONObject.Create;
    EmailObj.AddPair('address', Attendee.Trim);
    AttendeeObj.AddPair('emailAddress', EmailObj);
    AttendeeObj.AddPair('type', 'required');
    Result.Add(AttendeeObj);
  end;
end;

function TCalendarClient.BuildEventBody(const Subject: string; const StartDateTime: TDateTime;
  const EndDateTime: TDateTime; const Location: string; const Body: string;
  const Attendees: TArray<string>; const IsAllDay: Boolean; const TimeZone: string;
  const Sensitivity: TEventSensitivity; const IsOnlineMeeting: Boolean): TJSONObject;
begin
  Result := TJSONObject.Create;
  Result.AddPair(SubjectKey, Subject);
  Result.AddPair(StartKey, DateTimeTimeZone(StartDateTime, TimeZone));
  Result.AddPair(EndKey, DateTimeTimeZone(EndDateTime, TimeZone));

  Result.AddPair('isAllDay', TJSONBool.Create(IsAllDay));

  const HasNonDefaultSensitivity = (Sensitivity <> TEventSensitivity.Normal);
  const SensitivityValue = Sensitivity.GraphValue;
  if HasNonDefaultSensitivity then
    Result.AddPair(SensitivityKey, SensitivityValue);

  if not Location.Trim.IsEmpty then
    Result.AddPair(LocationKey, LocationObject(Location));

  if not Body.Trim.IsEmpty then
  begin
    var BodyObj := TJSONObject.Create;
    BodyObj.AddPair('contentType', 'HTML');
    BodyObj.AddPair('content', Body);
    Result.AddPair('body', BodyObj);
  end;

  if Length(Attendees) > 0 then
    Result.AddPair(AttendeesKey, BuildAttendeesArray(Attendees));

  if IsOnlineMeeting then
    AddOnlineMeeting(Result);
end;

function TCalendarClient.BuildChangesBody(const Changes: TEventChanges): TJSONObject;
begin
  Result := TJSONObject.Create;

  if not Changes.Subject.Trim.IsEmpty then
    Result.AddPair(SubjectKey, Changes.Subject);

  var TimeZone := Changes.TimeZone.Trim;
  if TimeZone.IsEmpty then
    TimeZone := DefaultCalendarTimeZone;

  const HasStart = (Changes.StartDateTime <> 0);
  if HasStart then
    Result.AddPair(StartKey, DateTimeTimeZone(Changes.StartDateTime, TimeZone));

  const HasEnd = (Changes.EndDateTime <> 0);
  if HasEnd then
    Result.AddPair(EndKey, DateTimeTimeZone(Changes.EndDateTime, TimeZone));

  if not Changes.Location.Trim.IsEmpty then
    Result.AddPair(LocationKey, LocationObject(Changes.Location));

  const HasAttendees = (Length(Changes.Attendees) > 0);
  if HasAttendees then
    Result.AddPair(AttendeesKey, BuildAttendeesArray(Changes.Attendees));

  if Changes.IsOnlineMeeting then
    AddOnlineMeeting(Result);
end;

class function TCalendarClient.ParseAttendee(const AttendeeObj: TJSONObject): TAttendee;
begin
  Result := Default(TAttendee);
  if not Assigned(AttendeeObj) then
    Exit;

  var EmailAddr := TGraphJson.GetObject(AttendeeObj, 'emailAddress');
  if Assigned(EmailAddr) then
  begin
    Result.Name := TGraphJson.GetString(EmailAddr, 'name');
    Result.Email := TGraphJson.GetString(EmailAddr, 'address');
  end;

  var StatusObj := TGraphJson.GetObject(AttendeeObj, 'status');
  if Assigned(StatusObj) then
    Result.Response := TGraphJson.GetString(StatusObj, 'response');
end;

class function TCalendarClient.ParseAttendees(const EventObj: TJSONObject): TArray<TAttendee>;
begin
  Result := nil;
  var Arr := TGraphJson.GetArray(EventObj, AttendeesKey);
  if not Assigned(Arr) then
    Exit;
  SetLength(Result, Arr.Count);
  for var Index := 0 to Arr.Count - 1 do
    Result[Index] := ParseAttendee(TGraphJson.ArrayItem(Arr, Index));
end;

class function TCalendarClient.ParseEvent(const EventObj: TJSONObject): TCalendarEvent;
begin
  Result := Default(TCalendarEvent);
  if not Assigned(EventObj) then
    Exit;

  Result.Id := TGraphJson.GetString(EventObj, 'id');
  Result.Subject := TGraphJson.GetString(EventObj, SubjectKey);
  Result.IsAllDay := TGraphJson.GetBool(EventObj, 'isAllDay');
  Result.IsCancelled := TGraphJson.GetBool(EventObj, 'isCancelled');
  Result.WebLink := TGraphJson.GetString(EventObj, 'webLink');
  Result.BodyPreview := TGraphJson.GetString(EventObj, 'bodyPreview');
  Result.ShowAs := TGraphJson.GetString(EventObj, 'showAs');

  const SensitivityValue = TGraphJson.GetString(EventObj, SensitivityKey);
  Result.Sensitivity := TEventSensitivity.FromGraphValue(SensitivityValue);

  var StartObj := TGraphJson.GetObject(EventObj, StartKey);
  if Assigned(StartObj) then
    Result.StartDateTime := TGraphJson.GetString(StartObj, 'dateTime');

  var EndObj := TGraphJson.GetObject(EventObj, EndKey);
  if Assigned(EndObj) then
    Result.EndDateTime := TGraphJson.GetString(EndObj, 'dateTime');

  var LocationObj := TGraphJson.GetObject(EventObj, LocationKey);
  if Assigned(LocationObj) then
    Result.Location := TGraphJson.GetString(LocationObj, DisplayNameKey);

  var OrganizerObj := TGraphJson.GetObject(EventObj, 'organizer');
  if Assigned(OrganizerObj) then
  begin
    var EmailAddr := TGraphJson.GetObject(OrganizerObj, 'emailAddress');
    if Assigned(EmailAddr) then
    begin
      Result.Organizer      := TGraphJson.GetString(EmailAddr, 'name');
      Result.OrganizerEmail := TGraphJson.GetString(EmailAddr, 'address');
    end;
  end;

  var BodyObj := TGraphJson.GetObject(EventObj, 'body');
  if Assigned(BodyObj) then
    Result.Body := TGraphJson.GetString(BodyObj, 'content');

  Result.Attendees := ParseAttendees(EventObj);

  Result.IsOnlineMeeting  := TGraphJson.GetBool(EventObj, IsOnlineMeetingKey);
  Result.OnlineMeetingUrl := ParseOnlineMeetingUrl(EventObj);
end;

class function TCalendarClient.ParseOnlineMeetingUrl(const EventObj: TJSONObject): string;
begin
  Result := '';

  const OnlineMeeting = TGraphJson.GetObject(EventObj, OnlineMeetingKey);
  if Assigned(OnlineMeeting) then
    Result := TGraphJson.GetString(OnlineMeeting, JoinUrlKey);
end;

class function TCalendarClient.ParseEventResult(const Response: TJSONObject): TCreateEventResult;
begin
  Result := Default(TCreateEventResult);
  Result.Id               := TGraphJson.GetString(Response, 'id');
  Result.WebLink          := TGraphJson.GetString(Response, 'webLink');
  Result.OnlineMeetingUrl := ParseOnlineMeetingUrl(Response);
end;

class function TCalendarClient.ParseScheduleItem(const ItemObj: TJSONObject): TScheduleItemEntry;
begin
  Result := Default(TScheduleItemEntry);
  if not Assigned(ItemObj) then
    Exit;
  Result.Status := TGraphJson.GetString(ItemObj, 'status');
  Result.Subject := TGraphJson.GetString(ItemObj, 'subject');

  var StartObj := TGraphJson.GetObject(ItemObj, 'start');
  if Assigned(StartObj) then
    Result.StartDateTime := TGraphJson.GetString(StartObj, 'dateTime');

  var EndObj := TGraphJson.GetObject(ItemObj, 'end');
  if Assigned(EndObj) then
    Result.EndDateTime := TGraphJson.GetString(EndObj, 'dateTime');
end;

class function TCalendarClient.ParseScheduleResult(const ScheduleObj: TJSONObject): TScheduleResult;
begin
  Result := Default(TScheduleResult);
  if not Assigned(ScheduleObj) then
    Exit;
  Result.Email := TGraphJson.GetString(ScheduleObj, 'scheduleId');
  Result.AvailabilityView := TGraphJson.GetString(ScheduleObj, 'availabilityView');

  var ItemsArr := TGraphJson.GetArray(ScheduleObj, 'scheduleItems');
  if not Assigned(ItemsArr) then
    Exit;
  SetLength(Result.Items, ItemsArr.Count);
  for var Index := 0 to ItemsArr.Count - 1 do
    Result.Items[Index] := ParseScheduleItem(TGraphJson.ArrayItem(ItemsArr, Index));
end;

function BuildPreferHeaders(const PreferTokens: TArray<string>): TArray<string>;
begin
  Result := nil;
  if Length(PreferTokens) = 0 then
    Exit;

  var Combined := '';
  for var Token in PreferTokens do
  begin
    if Token.Trim.IsEmpty then
      Continue;
    if not Combined.IsEmpty then
      Combined := Combined + ', ';
    Combined := Combined + Token;
  end;

  if Combined.IsEmpty then
    Exit;

  Result := TArray<string>.Create('Prefer: ' + Combined);
end;

function TCalendarClient.FetchCalendarPage(const QueryParams: string;
  const PreferTokens: TArray<string>; out NextLink: string): TArray<TCalendarEvent>;
begin
  Result := nil;
  NextLink := '';

  const Headers = BuildPreferHeaders(PreferTokens);

  var Response: TJSONObject;
  if Length(Headers) > 0 then
    Response := FGraphClient.GetWithHeaders(EndpointCalendarView, QueryParams, Headers)
  else
    Response := FGraphClient.Get(EndpointCalendarView, QueryParams);

  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if Assigned(ValueArray) then
    begin
      SetLength(Result, ValueArray.Count);
      for var Index := 0 to ValueArray.Count - 1 do
        Result[Index] := ParseEvent(TGraphJson.ArrayItem(ValueArray, Index));
    end;

    var NextLinkValue := Response.GetValue('@odata.nextLink');
    if Assigned(NextLinkValue) then
      NextLink := NextLinkValue.Value;
  finally
    Response.Free;
  end;
end;

function TCalendarClient.FetchCalendarPageFromUrl(const FullUrl: string;
  const PreferTokens: TArray<string>; out NextLink: string): TArray<TCalendarEvent>;
begin
  Result := nil;
  NextLink := '';

  const Headers = BuildPreferHeaders(PreferTokens);

  var Response: TJSONObject;
  if Length(Headers) > 0 then
    Response := FGraphClient.GetAbsoluteUrlWithHeaders(FullUrl, Headers)
  else
    Response := FGraphClient.GetAbsoluteUrl(FullUrl);

  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    var ValueArray := TGraphJson.GetArray(Response, 'value');
    if Assigned(ValueArray) then
    begin
      SetLength(Result, ValueArray.Count);
      for var Index := 0 to ValueArray.Count - 1 do
        Result[Index] := ParseEvent(TGraphJson.ArrayItem(ValueArray, Index));
    end;

    var NextLinkValue := Response.GetValue('@odata.nextLink');
    if Assigned(NextLinkValue) then
      NextLink := NextLinkValue.Value;
  finally
    Response.Free;
  end;
end;

function TCalendarClient.ListEvents(const StartDateTime: TDateTime;
  const EndDateTime: TDateTime; const Top: Integer; const Timezone: string): TArray<TCalendarEvent>;
begin
  var ActualTop := Top;
  if ActualTop < 1 then
    ActualTop := 50
  else if ActualTop > 100 then
    ActualTop := 100;

  var StartISO := DateTimeToISO8601(StartDateTime);
  var EndISO := DateTimeToISO8601(EndDateTime);

  var QueryParams := Format(
    'startDateTime=%s&endDateTime=%s&$top=%d&$orderby=start/dateTime&$select=id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,webLink,bodyPreview,sensitivity,isOnlineMeeting,onlineMeeting',
    [TNetEncoding.URL.Encode(StartISO), TNetEncoding.URL.Encode(EndISO), ActualTop]);

  var PreferTokens: TArray<string> := nil;
  if not Timezone.Trim.IsEmpty then
    PreferTokens := TArray<string>.Create('outlook.timezone="' + Timezone + '"');

  var IgnoredNextLink := '';
  Result := FetchCalendarPage(QueryParams, PreferTokens, IgnoredNextLink);
end;

function TCalendarClient.SearchEvents(const Query: string;
  const StartDateTime: TDateTime; const EndDateTime: TDateTime;
  const Timezone: string; const BodyAsText: Boolean): TArray<TCalendarEvent>;
begin
  const Found = SearchEventPages(Query, StartDateTime, EndDateTime, DefaultMaxEventSearchPages, Timezone, BodyAsText);
  if Found.HasMore then
    raise EEventSearchLimitException.CreateFmt(SearchLimitReached, [DefaultMaxEventSearchPages]);

  Result := Found.Events;
end;

function TCalendarClient.SearchEventPages(const Query: string;
                                          const StartDateTime: TDateTime;
                                          const EndDateTime: TDateTime;
                                          const MaxPages: Integer;
                                          const Timezone: string;
                                          const BodyAsText: Boolean): TSearchEventsResult;
begin
  Result := Default(TSearchEventsResult);
  if Query.Trim.IsEmpty then
    Exit;

  var PageLimit := MaxPages;
  const UsesDefaultLimit = (MaxPages < 1);
  if UsesDefaultLimit then
    PageLimit := DefaultMaxEventSearchPages;

  const QueryParams  = SearchQueryParams(StartDateTime, EndDateTime);
  const PreferTokens = SearchPreferTokens(Timezone, BodyAsText);
  const QueryLower   = Query.ToLower;

  const Matches = TList<TCalendarEvent>.Create;
  try
    var NextLink    := '';
    var Page        := FetchCalendarPage(QueryParams, PreferTokens, NextLink);
    var PagesRead   := 1;
    var PageMatches := SelectMatches(Page, QueryLower);
    Matches.AddRange(PageMatches);

    while (not NextLink.IsEmpty) and (PagesRead < PageLimit) do
    begin
      // A copy: FetchCalendarPageFromUrl resets NextLink, its out parameter, before it requests the URL.
      const PageUrl = NextLink;
      Page := FetchCalendarPageFromUrl(PageUrl, PreferTokens, NextLink);
      Inc(PagesRead);

      PageMatches := SelectMatches(Page, QueryLower);
      Matches.AddRange(PageMatches);
    end;

    Result.Events  := Matches.ToArray;
    Result.HasMore := not NextLink.IsEmpty;
  finally
    Matches.Free;
  end;
end;

function TCalendarClient.SearchQueryParams(const StartDateTime: TDateTime; const EndDateTime: TDateTime): string;
const
  GraphMaxPageSize = 1000;
begin
  const StartISO     = DateTimeToISO8601(StartDateTime);
  const EndISO       = DateTimeToISO8601(EndDateTime);
  const EncodedStart = TNetEncoding.URL.Encode(StartISO);
  const EncodedEnd   = TNetEncoding.URL.Encode(EndISO);

  Result := Format(
    'startDateTime=%s&endDateTime=%s&$top=%d&$orderby=start/dateTime&$select=id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,webLink,body,bodyPreview,sensitivity,isOnlineMeeting,onlineMeeting',
    [EncodedStart, EncodedEnd, GraphMaxPageSize]);
end;

class function TCalendarClient.SearchPreferTokens(const Timezone: string; const BodyAsText: Boolean): TArray<string>;
begin
  Result := nil;

  const TimezoneToken = Format('outlook.timezone="%s"', [Timezone]);
  if not Timezone.Trim.IsEmpty then
    Result := Result + [TimezoneToken];

  if BodyAsText then
    Result := Result + ['outlook.body-content-type="text"'];
end;

class function TCalendarClient.SelectMatches(const Page: TArray<TCalendarEvent>; const QueryLower: string): TArray<TCalendarEvent>;
begin
  Result := nil;

  for var Event in Page do
  begin
    const SubjectLower = Event.Subject.ToLower;
    const BodyLower    = Event.Body.ToLower;
    const IsMatch      = (SubjectLower.Contains(QueryLower) or
                          BodyLower.Contains(QueryLower));
    if IsMatch then
      Result := Result + [Event];
  end;
end;

function TCalendarClient.GetEvent(const EventId: string): TCalendarEvent;
begin
  const Endpoint = EventEndpoint(EventId);
  var Response := FGraphClient.Get(Endpoint,
    '$select=id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,webLink,body,bodyPreview,recurrence,sensitivity,showAs,isOnlineMeeting,onlineMeeting');
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    Result := ParseEvent(Response);
  finally
    Response.Free;
  end;
end;

function TCalendarClient.CreateEvent(const Subject: string; const StartDateTime: TDateTime;
  const EndDateTime: TDateTime; const Location: string; const Body: string;
  const Attendees: TArray<string>; const IsAllDay: Boolean; const TimeZone: string;
  const Sensitivity: TEventSensitivity; const IsOnlineMeeting: Boolean): TCreateEventResult;
begin
  var EventObj := BuildEventBody(Subject, StartDateTime, EndDateTime, Location, Body, Attendees, IsAllDay, TimeZone,
                                 Sensitivity, IsOnlineMeeting);
  try
    var Response := FGraphClient.Post(EndpointEvents, EventObj.ToJSON);
    try
      if TGraphJson.HasError(Response) then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

      Result := ParseEventResult(Response);
    finally
      Response.Free;
    end;
  finally
    EventObj.Free;
  end;
end;

function TCalendarClient.UpdateEvent(const EventId: string; const Subject: string;
  const StartDateTime: TDateTime; const EndDateTime: TDateTime;
  const Location: string; const Body: string; const Attendees: TArray<string>;
  const IsAllDay: Boolean; const TimeZone: string;
  const Sensitivity: TEventSensitivity): TCreateEventResult;
begin
  const NotOnlineMeeting = False;
  var EventObj := BuildEventBody(Subject, StartDateTime, EndDateTime, Location, Body, Attendees, IsAllDay, TimeZone,
                                 Sensitivity, NotOnlineMeeting);
  try
    Result := PatchEvent(EventId, EventObj);
  finally
    EventObj.Free;
  end;
end;

function TCalendarClient.ChangeEvent(const EventId: string; const Changes: TEventChanges): TCreateEventResult;
begin
  const EventObj = BuildChangesBody(Changes);
  try
    const HasChanges = (EventObj.Count > 0);
    if not HasChanges then
      raise EArgumentException.Create(NoEventChanges);

    Result := PatchEvent(EventId, EventObj);
  finally
    EventObj.Free;
  end;
end;

function TCalendarClient.PatchEvent(const EventId: string; const EventObj: TJSONObject): TCreateEventResult;
begin
  const Endpoint = EventEndpoint(EventId);
  const Response = FGraphClient.Patch(Endpoint, EventObj.ToJSON);
  try
    if TGraphJson.HasError(Response) then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

    Result := ParseEventResult(Response);
  finally
    Response.Free;
  end;
end;

function TCalendarClient.DeleteEvent(const EventId: string): Boolean;
begin
  const Endpoint = EventEndpoint(EventId);
  var Response := FGraphClient.Delete(Endpoint);
  try
    Result := not TGraphJson.HasError(Response);
  finally
    Response.Free;
  end;
end;

function TCalendarClient.GetScheduleAvailability(const Schedules: TArray<string>;
  const StartDateTime: TDateTime; const EndDateTime: TDateTime;
  const TimeZone: string): TArray<TScheduleResult>;
begin
  Result := nil;
  var RequestObj := TJSONObject.Create;
  try
    var SchedulesArray := TJSONArray.Create;
    for var Schedule in Schedules do
      SchedulesArray.Add(Schedule);
    RequestObj.AddPair('schedules', SchedulesArray);

    var StartObj := TJSONObject.Create;
    StartObj.AddPair('dateTime', DateTimeToISO8601(StartDateTime));
    StartObj.AddPair('timeZone', TimeZone);
    RequestObj.AddPair('startTime', StartObj);

    var EndObj := TJSONObject.Create;
    EndObj.AddPair('dateTime', DateTimeToISO8601(EndDateTime));
    EndObj.AddPair('timeZone', TimeZone);
    RequestObj.AddPair('endTime', EndObj);

    RequestObj.AddPair('availabilityViewInterval', TJSONNumber.Create(30));

    var Response := FGraphClient.Post(EndpointGetSchedule, RequestObj.ToJSON);
    try
      if TGraphJson.HasError(Response) then
        raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));

      var ValueArray := TGraphJson.GetArray(Response, 'value');
      if not Assigned(ValueArray) then
        Exit;

      SetLength(Result, ValueArray.Count);
      for var Index := 0 to ValueArray.Count - 1 do
        Result[Index] := ParseScheduleResult(TGraphJson.ArrayItem(ValueArray, Index));
    finally
      Response.Free;
    end;
  finally
    RequestObj.Free;
  end;
end;

function TCalendarClient.AcceptEvent(const EventId: string; const Comment: string; const SendResponse: Boolean): Boolean;
begin
  Result := RespondToEvent(EventId, AcceptAction, Comment, SendResponse);
end;

function TCalendarClient.DeclineEvent(const EventId: string; const Comment: string; const SendResponse: Boolean): Boolean;
begin
  Result := RespondToEvent(EventId, DeclineAction, Comment, SendResponse);
end;

function TCalendarClient.TentativelyAcceptEvent(const EventId: string; const Comment: string; const SendResponse: Boolean): Boolean;
begin
  Result := RespondToEvent(EventId, TentativelyAcceptAction, Comment, SendResponse);
end;

function TCalendarClient.RespondToEvent(const EventId: string; const Action: string; const Comment: string; const SendResponse: Boolean): Boolean;
begin
  const RequestObj = BuildResponseBody(Comment, SendResponse);
  try
    Result := PostResponse(EventId, Action, RequestObj);
  finally
    RequestObj.Free;
  end;
end;

function TCalendarClient.BuildResponseBody(const Comment: string; const SendResponse: Boolean): TJSONObject;
begin
  // The comment only travels in the response mail. With a comment member, even an empty one, Graph answered 400 to
  // sendResponse false on an invitation whose organizer requested no response; without it the same call succeeded.
  Result := TJSONObject.Create;
  Result.AddPair(SendResponseKey, TJSONBool.Create(SendResponse));

  const HasComment = (SendResponse and not Comment.Trim.IsEmpty);
  if HasComment then
    Result.AddPair(CommentKey, Comment);
end;

function TCalendarClient.PostResponse(const EventId: string; const Action: string; const RequestObj: TJSONObject): Boolean;
begin
  const EventPath = EventEndpoint(EventId);
  const Endpoint  = Format(EventActionEndpointFormat, [EventPath, Action]);
  const Response = FGraphClient.Post(Endpoint, RequestObj.ToJSON);
  try
    Result := not TGraphJson.HasError(Response);
    if not Result then
      raise EGraphApiException.Create(TGraphJson.GetErrorMessage(Response));
  finally
    Response.Free;
  end;
end;

function TCalendarClient.ProposeNewTime(const EventId: string; const NewTime: TProposedNewTime; const Comment: string; const SendResponse: Boolean): Boolean;
begin
  const RequestObj = BuildResponseBody(Comment, SendResponse);
  try
    var ProposedObj := TJSONObject.Create;
    var StartObj := TJSONObject.Create;
    StartObj.AddPair('dateTime', NewTime.StartDateTime);
    StartObj.AddPair('timeZone', NewTime.TimeZone);
    ProposedObj.AddPair('start', StartObj);
    var EndObj := TJSONObject.Create;
    EndObj.AddPair('dateTime', NewTime.EndDateTime);
    EndObj.AddPair('timeZone', NewTime.TimeZone);
    ProposedObj.AddPair('end', EndObj);
    RequestObj.AddPair('proposedNewTime', ProposedObj);

    Result := PostResponse(EventId, TentativelyAcceptAction, RequestObj);
  finally
    RequestObj.Free;
  end;
end;

end.
