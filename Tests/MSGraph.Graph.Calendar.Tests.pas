unit MSGraph.Graph.Calendar.Tests;

interface

uses
  System.SysUtils,
  System.JSON,
  DUnitX.TestFramework,
  MSGraph.Graph.Http,
  MSGraph.Graph.Http.Transport.Fake,
  MSGraph.Graph.Calendar.Interfaces,
  MSGraph.Graph.Calendar.Types;

const
  NormalValue = 'normal';
  PersonalValue = 'personal';
  PrivateValue = 'private';
  ConfidentialValue = 'confidential';

type
  [TestFixture]
  TEventSensitivityTests = class
  public
    [Test]
    [TestCase('Normal', NormalValue)]
    [TestCase('Personal', PersonalValue)]
    [TestCase('Private', PrivateValue)]
    [TestCase('Confidential', ConfidentialValue)]
    procedure FromGraphValue_KnownValue_RoundTripsThroughGraphValue(const Value: string);
    [Test]
    procedure FromGraphValue_MixedCase_IsAccepted;
    [Test]
    procedure FromGraphValue_UnknownValue_FallsBackToNormal;
  end;

  [TestFixture]
  TCalendarClientTests = class
  strict private
    FFake: IFakeGraphHttpTransport;
    FGraphClient: TGraphHttpClient;
    FCalendarClient: ICalendarClient;
    FEventStart: TDateTime;
    FEventEnd: TDateTime;
    FSavedFormatSettings: TFormatSettings;

    function CreateEventJson(const Sensitivity: TEventSensitivity): TJSONObject;
    function PostedEventJson: TJSONObject;
    procedure AssertSensitivityOmitted(const Body: TJSONObject);
    procedure UseDottedTimeLocale;
    procedure EnqueuePage(const Subject: string; const NextLink: string);
    procedure EnqueuePagesLinkedToSamePage(const Count: Integer);
    function SearchPages(const MaxPages: Integer): TSearchEventsResult;
    function GetEventFromResponse(const EventResponse: string): TCalendarEvent;
    function GetEventWithOrganizerAddress(const Address: string): TCalendarEvent;
  public
    [Setup]
    procedure Setup;
    [TearDown]
    procedure TearDown;

    [Test]
    procedure CreateEvent_PrivateSensitivity_PostsSensitivity;
    [Test]
    procedure CreateEvent_NormalSensitivity_OmitsSensitivity;
    [Test]
    procedure CreateEvent_WithoutSensitivityArgument_OmitsSensitivity;
    [Test]
    procedure UpdateEvent_ConfidentialSensitivity_PatchesSensitivity;
    [Test]
    procedure GetEvent_ResponseWithSensitivity_ParsesSensitivity;
    [Test]
    procedure GetEvent_ResponseWithoutSensitivity_DefaultsToNormal;
    [Test]
    procedure ListEvents_SelectsSensitivity;
    [Test]
    procedure CreateEvent_OnlineMeeting_PostsTeamsProvider;
    [Test]
    procedure CreateEvent_WithoutOnlineMeetingArgument_OmitsOnlineMeeting;
    [Test]
    procedure CreateEvent_OnlineMeetingResponse_ReturnsJoinUrl;
    [Test]
    procedure GetEvent_OnlineMeetingResponse_ParsesJoinUrl;
    [Test]
    procedure ChangeEvent_AttendeesOnly_PatchesOnlyAttendees;
    [Test]
    procedure ChangeEvent_NewPeriod_PatchesStartAndEnd;
    [Test]
    procedure ChangeEvent_OnlineMeeting_PatchesTeamsProvider;
    [Test]
    procedure AcceptEvent_NotSent_OmitsComment;
    [Test]
    procedure AcceptEvent_SentWithComment_PostsComment;
    [Test]
    procedure AcceptEvent_SentWithoutComment_OmitsComment;
    [Test]
    procedure DeclineEvent_PostsToDeclineAction;
    [Test]
    procedure ChangeEvent_NoChanges_RaisesWithoutRequest;
    [Test]
    procedure CreateEvent_DottedTimeLocale_PostsColonSeparatedTime;
    [Test]
    procedure ListEvents_DottedTimeLocale_QueriesColonSeparatedTime;

    [Test]
    procedure SearchEvents_SinglePage_ReturnsMatchingEvents;
    [Test]
    procedure SearchEvents_SecondPage_RequestsTheNextLink;
    [Test]
    procedure SearchEvents_MorePagesThanTheDefaultLimit_RaisesAtTheLimit;
    [Test]
    procedure SearchEventPages_EmptyQuery_SendsNoRequest;
    [Test]
    procedure SearchEventPages_FewerPagesThanTheLimit_ReadsEveryPage;
    [Test]
    procedure SearchEventPages_AsManyPagesAsTheLimit_ReadsEveryPage;
    [Test]
    procedure SearchEventPages_MorePagesThanTheLimit_StopsAtTheLimit;
    [Test]
    procedure SearchEventPages_NextLinkToTheSamePage_StopsAtTheLimit;
    [Test]
    [TestCase('Zero', '0')]
    [TestCase('Negative', '-1')]
    procedure SearchEventPages_LimitBelowOne_UsesTheDefaultLimit(const MaxPages: Integer);

    [Test]
    procedure GetEvent_OrganizerWithAddress_ParsesNameAndAddress;
    [Test]
    procedure GetEvent_OrganizerAddressInAnotherForm_ReturnsItAsGraphSentIt;
    [Test]
    procedure GetEvent_OrganizerWithEmptyAddress_LeavesAddressEmpty;
    [Test]
    procedure GetEvent_OrganizerWithoutAddress_LeavesAddressEmpty;
    [Test]
    procedure GetEvent_OrganizerAddressThatIsNoText_LeavesAddressEmpty;
    [Test]
    procedure GetEvent_WithoutOrganizer_LeavesAddressEmpty;

    [Test]
    [TestCase('Slash', 'AAA/cancel,AAA%2Fcancel')]
    [TestCase('Query', 'AAA?x=1,AAA%3Fx%3D1')]
    [TestCase('Fragment', 'AAA#x,AAA%23x')]
    [TestCase('Percent', 'AAA%2Fx,AAA%252Fx')]
    [TestCase('ParentInsideId', 'AAA/../BBB,AAA%2F..%2FBBB')]
    [TestCase('Base64Padding', 'AAMk-_x=,AAMk-_x%3D')]
    procedure AcceptEvent_IdWithReservedCharacters_KeepsIdInOneSegment(const EventId, EncodedId: string);
    [Test]
    procedure GetEvent_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure ChangeEvent_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    procedure DeleteEvent_IdWithSlash_KeepsIdInOneSegment;
    [Test]
    [TestCase('Current', '.')]
    [TestCase('Parent', '..')]
    [TestCase('Blank', ' ')]
    procedure DeleteEvent_UnusableId_RaisesWithoutRequest(const EventId: string);
    [Test]
    procedure AcceptEvent_EmptyId_RaisesWithoutRequest;
  end;

implementation

uses
  System.DateUtils,
  MSGraph.Graph.JsonHelper,
  MSGraph.Graph.Path,
  MSGraph.Graph.Calendar;

const
  DummyAccessToken = 'unit-test-token';
  EventSubject = 'Quarterly review';
  EventId = 'AAMkEvent';
  EventCreatedResponse = '{"id":"AAMkEvent","webLink":"https://outlook.office365.com/owa/?itemid=AAMkEvent"}';
  ConfidentialEventResponse = '{"id":"AAMkEvent","subject":"Quarterly review","sensitivity":"confidential"}';
  PlainEventResponse = '{"id":"AAMkEvent","subject":"Quarterly review"}';
  EmptyListResponse = '{"value":[]}';
  SensitivityKey = 'sensitivity';
  UnknownValue = 'secret';
  MixedCaseValue = 'Private';
  SingleRequest = 1;
  FirstRequest = 0;
  NoRequests = 0;
  PatchMethod = 'PATCH';
  JoinUrl = 'https://teams.microsoft.com/l/meetup-join/unit-test';
  OnlineEventResponse = '{"id":"AAMkEvent","isOnlineMeeting":true,"onlineMeeting":{"joinUrl":"' + JoinUrl + '"}}';
  IsOnlineMeetingKey = 'isOnlineMeeting';
  OnlineMeetingProviderKey = 'onlineMeetingProvider';
  TeamsProvider = 'teamsForBusiness';
  AttendeesKey = 'attendees';
  SubjectKey = 'subject';
  StartKey = 'start';
  EndKey = 'end';
  DateTimeKey = 'dateTime';
  AttendeeAddress = 'attendee@example.com';
  EventStartIso = '2026-09-20T09:00:00';
  EventEndIso = '2026-09-20T09:30:00';
  AsOnlineMeeting = True;
  SingleField = 1;
  SingleAttendee = 1;
  ResponseComment = 'See you there';
  CommentKey = 'comment';
  SendResponseKey = 'sendResponse';
  AcceptPath = '/AAMkEvent/accept';
  DeclinePath = '/AAMkEvent/decline';
  Sent = True;
  NotSent = False;
  NoComment = '';
  FinnishLocale = 'fi-FI';
  DottedTimeSeparator = '.';
  EventPeriodQuery = 'startDateTime=2026-09-20T09%3A00%3A00&endDateTime=2026-09-20T09%3A30%3A00';
  EventsUrl = 'https://graph.microsoft.com/v1.0/me/events';
  AcceptUrlFormat = EventsUrl + '/%s/accept';
  EventIdWithSlash = 'AAA/BBB';
  EventUrlWithEncodedSlash = EventsUrl + '/AAA%2FBBB';
  NoEventId = '';
  DeleteMethod = 'DELETE';
  SearchQuery = 'review';
  NoQuery = '';
  MatchingSubject = EventSubject;
  OtherSubject = 'Lunch';
  NoNextLink = '';
  NoTimezone = '';
  BodyAsText = True;
  NextPageUrl = 'https://graph.microsoft.com/v1.0/me/calendarView?$skip=1000';
  LastPageJsonFormat = '{"value":[{"id":"AAMkEvent","subject":"%s"}]}';
  LinkedPageJsonFormat = '{"value":[{"id":"AAMkEvent","subject":"%s"}],"@odata.nextLink":"%s"}';
  OnePage = 1;
  TwoPages = 2;
  ThreePages = 3;
  SecondRequest = 1;
  OneMatch = 1;
  TwoMatches = 2;
  OrganizerName = 'Jane Doe';
  OrganizerAddress = 'jane.doe@example.com';
  DirectoryStyleAddress = '/O=EXAMPLE/OU=RECIPIENTS/CN=JANE';
  NoAddress = '';
  OrganizerStart = '{"id":"AAMkEvent","organizer":{"emailAddress":{"name":"' + OrganizerName + '"';
  OrganizerEnd = '}}}';
  OrganizerResponseFormat = OrganizerStart + ',"address":"%s"' + OrganizerEnd;
  OrganizerWithoutAddressResponse = OrganizerStart + OrganizerEnd;
  OrganizerWithNumericAddressResponse = OrganizerStart + ',"address":42' + OrganizerEnd;

procedure TEventSensitivityTests.FromGraphValue_KnownValue_RoundTripsThroughGraphValue(const Value: string);
begin
  const Sensitivity = TEventSensitivity.FromGraphValue(Value);

  const Mapped = Sensitivity.GraphValue;

  Assert.AreEqual(Value, Mapped);
end;

procedure TEventSensitivityTests.FromGraphValue_MixedCase_IsAccepted;
begin
  const Sensitivity = TEventSensitivity.FromGraphValue(MixedCaseValue);

  Assert.AreEqual<TEventSensitivity>(TEventSensitivity.Private, Sensitivity);
end;

procedure TEventSensitivityTests.FromGraphValue_UnknownValue_FallsBackToNormal;
begin
  const Sensitivity = TEventSensitivity.FromGraphValue(UnknownValue);

  Assert.AreEqual<TEventSensitivity>(TEventSensitivity.Normal, Sensitivity);
end;

procedure TCalendarClientTests.Setup;
begin
  FFake                := TFakeGraphHttpTransport.Create;
  FGraphClient         := TGraphHttpClient.Create(DummyAccessToken, FFake);
  FCalendarClient      := TCalendarClient.Create(FGraphClient, True);
  FEventStart          := EncodeDateTime(2026, 9, 20, 9, 0, 0, 0);
  FEventEnd            := IncMinute(FEventStart, 30);
  FSavedFormatSettings := FormatSettings;
end;

procedure TCalendarClientTests.TearDown;
begin
  FormatSettings := FSavedFormatSettings;

  FCalendarClient := nil;
  FGraphClient := nil;
  FFake := nil;
end;

procedure TCalendarClientTests.CreateEvent_PrivateSensitivity_PostsSensitivity;
begin
  const Body = CreateEventJson(TEventSensitivity.Private);
  try
    const PostedSensitivity = TGraphJson.GetString(Body, SensitivityKey);

    Assert.AreEqual(PrivateValue, PostedSensitivity);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.CreateEvent_NormalSensitivity_OmitsSensitivity;
begin
  const Body = CreateEventJson(TEventSensitivity.Normal);
  try
    AssertSensitivityOmitted(Body);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.CreateEvent_WithoutSensitivityArgument_OmitsSensitivity;
begin
  FFake.EnqueueResponse(201, EventCreatedResponse);

  FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False);

  const Body = PostedEventJson;
  try
    AssertSensitivityOmitted(Body);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.UpdateEvent_ConfidentialSensitivity_PatchesSensitivity;
begin
  FFake.EnqueueResponse(200, EventCreatedResponse);

  FCalendarClient.UpdateEvent(EventId, EventSubject, FEventStart, FEventEnd, '', '', [], False,
                              DefaultCalendarTimeZone, TEventSensitivity.Confidential);

  const Patched = FFake.RequestAt(FirstRequest);
  Assert.AreEqual(PatchMethod, Patched.Method);

  const Body = PostedEventJson;
  try
    const PostedSensitivity = TGraphJson.GetString(Body, SensitivityKey);

    Assert.AreEqual(ConfidentialValue, PostedSensitivity);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.GetEvent_ResponseWithSensitivity_ParsesSensitivity;
begin
  FFake.EnqueueResponse(200, ConfidentialEventResponse);

  const CalendarEvent = FCalendarClient.GetEvent(EventId);

  Assert.AreEqual<TEventSensitivity>(TEventSensitivity.Confidential, CalendarEvent.Sensitivity);
end;

procedure TCalendarClientTests.GetEvent_ResponseWithoutSensitivity_DefaultsToNormal;
begin
  FFake.EnqueueResponse(200, PlainEventResponse);

  const CalendarEvent = FCalendarClient.GetEvent(EventId);

  Assert.AreEqual<TEventSensitivity>(TEventSensitivity.Normal, CalendarEvent.Sensitivity);
end;

procedure TCalendarClientTests.ListEvents_SelectsSensitivity;
begin
  FFake.EnqueueResponse(200, EmptyListResponse);

  FCalendarClient.ListEvents(FEventStart, FEventEnd);

  const Requested = FFake.RequestAt(FirstRequest);
  const SelectsSensitivity = Requested.Url.Contains(SensitivityKey);
  Assert.IsTrue(SelectsSensitivity, Format('the calendar view must select sensitivity: %s', [Requested.Url]));
end;

procedure TCalendarClientTests.CreateEvent_OnlineMeeting_PostsTeamsProvider;
begin
  FFake.EnqueueResponse(201, OnlineEventResponse);

  FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False,
                              DefaultCalendarTimeZone, TEventSensitivity.Normal, AsOnlineMeeting);

  const Body = PostedEventJson;
  try
    const IsOnlineMeeting = TGraphJson.GetBool(Body, IsOnlineMeetingKey);
    const Provider = TGraphJson.GetString(Body, OnlineMeetingProviderKey);

    Assert.IsTrue(IsOnlineMeeting, 'an online meeting must post isOnlineMeeting');
    Assert.AreEqual(TeamsProvider, Provider);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.CreateEvent_WithoutOnlineMeetingArgument_OmitsOnlineMeeting;
begin
  FFake.EnqueueResponse(201, EventCreatedResponse);

  FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False);

  const Body = PostedEventJson;
  try
    const HasOnlineMeeting = Assigned(Body.Values[IsOnlineMeetingKey]);
    const HasProvider = Assigned(Body.Values[OnlineMeetingProviderKey]);

    Assert.IsFalse(HasOnlineMeeting, 'a plain event must not post isOnlineMeeting');
    Assert.IsFalse(HasProvider, 'a plain event must not post an online meeting provider');
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.CreateEvent_OnlineMeetingResponse_ReturnsJoinUrl;
begin
  FFake.EnqueueResponse(201, OnlineEventResponse);

  const Created = FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False,
                                              DefaultCalendarTimeZone, TEventSensitivity.Normal, AsOnlineMeeting);

  Assert.AreEqual(JoinUrl, Created.OnlineMeetingUrl);
end;

procedure TCalendarClientTests.GetEvent_OnlineMeetingResponse_ParsesJoinUrl;
begin
  FFake.EnqueueResponse(200, OnlineEventResponse);

  const CalendarEvent = FCalendarClient.GetEvent(EventId);

  Assert.IsTrue(CalendarEvent.IsOnlineMeeting, 'the event must be marked as an online meeting');
  Assert.AreEqual(JoinUrl, CalendarEvent.OnlineMeetingUrl);
end;

procedure TCalendarClientTests.ChangeEvent_AttendeesOnly_PatchesOnlyAttendees;
begin
  FFake.EnqueueResponse(200, EventCreatedResponse);
  var Changes := Default(TEventChanges);
  Changes.Attendees := [AttendeeAddress];

  FCalendarClient.ChangeEvent(EventId, Changes);

  const Patched = FFake.RequestAt(FirstRequest);
  Assert.AreEqual(PatchMethod, Patched.Method);

  const Body = PostedEventJson;
  try
    const Attendees = TGraphJson.GetArray(Body, AttendeesKey);

    Assert.AreEqual(SingleField, Body.Count, Format('only the attendees may be patched: %s', [Patched.Body]));
    Assert.IsNotNull(Attendees, 'the patch must carry the attendees');
    Assert.AreEqual(SingleAttendee, Attendees.Count);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.ChangeEvent_NewPeriod_PatchesStartAndEnd;
begin
  FFake.EnqueueResponse(200, EventCreatedResponse);
  var Changes := Default(TEventChanges);
  Changes.StartDateTime := FEventStart;
  Changes.EndDateTime   := FEventEnd;

  FCalendarClient.ChangeEvent(EventId, Changes);

  const Body = PostedEventJson;
  try
    const StartObj = TGraphJson.GetObject(Body, StartKey);
    const EndObj = TGraphJson.GetObject(Body, EndKey);
    const PatchedStart = TGraphJson.GetString(StartObj, DateTimeKey);
    const PatchedEnd = TGraphJson.GetString(EndObj, DateTimeKey);
    const HasSubject = Assigned(Body.Values[SubjectKey]);

    Assert.AreEqual(EventStartIso, PatchedStart);
    Assert.AreEqual(EventEndIso, PatchedEnd);
    Assert.IsFalse(HasSubject, 'an unchanged subject must not be patched');
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.ChangeEvent_OnlineMeeting_PatchesTeamsProvider;
begin
  FFake.EnqueueResponse(200, OnlineEventResponse);
  var Changes := Default(TEventChanges);
  Changes.IsOnlineMeeting := AsOnlineMeeting;

  const Changed = FCalendarClient.ChangeEvent(EventId, Changes);

  const Body = PostedEventJson;
  try
    const Provider = TGraphJson.GetString(Body, OnlineMeetingProviderKey);

    Assert.AreEqual(TeamsProvider, Provider);
    Assert.AreEqual(JoinUrl, Changed.OnlineMeetingUrl);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.ChangeEvent_NoChanges_RaisesWithoutRequest;
begin
  const NoChanges = Default(TEventChanges);

  Assert.WillRaise(
    procedure
    begin
      FCalendarClient.ChangeEvent(EventId, NoChanges);
    end,
    EArgumentException);

  Assert.AreEqual(NoRequests, FFake.RequestCount, 'an empty change must not reach Graph');
end;

procedure TCalendarClientTests.CreateEvent_DottedTimeLocale_PostsColonSeparatedTime;
begin
  UseDottedTimeLocale;
  FFake.EnqueueResponse(201, EventCreatedResponse);

  FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False);

  const Body = PostedEventJson;
  try
    const StartDateTimeZone = TGraphJson.GetObject(Body, StartKey);
    const EndDateTimeZone = TGraphJson.GetObject(Body, EndKey);
    const PostedStart = TGraphJson.GetString(StartDateTimeZone, DateTimeKey);
    const PostedEnd = TGraphJson.GetString(EndDateTimeZone, DateTimeKey);

    Assert.AreEqual(EventStartIso, PostedStart);
    Assert.AreEqual(EventEndIso, PostedEnd);
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.ListEvents_DottedTimeLocale_QueriesColonSeparatedTime;
begin
  UseDottedTimeLocale;
  FFake.EnqueueResponse(200, EmptyListResponse);

  FCalendarClient.ListEvents(FEventStart, FEventEnd);

  const Requested = FFake.RequestAt(FirstRequest);
  const RequestedUrl = Requested.Url;
  const QueriesPeriod = RequestedUrl.Contains(EventPeriodQuery);
  Assert.IsTrue(QueriesPeriod, Format('the calendar view must query the period in ISO 8601: %s', [RequestedUrl]));
end;

procedure TCalendarClientTests.SearchEvents_SinglePage_ReturnsMatchingEvents;
begin
  EnqueuePage(MatchingSubject, NoNextLink);

  const Events = FCalendarClient.SearchEvents(SearchQuery, FEventStart, FEventEnd);

  const EventCount: Integer = Length(Events);
  Assert.AreEqual(OneMatch, EventCount);
  Assert.AreEqual(MatchingSubject, Events[0].Subject);
  Assert.AreEqual(OnePage, FFake.RequestCount);
end;

procedure TCalendarClientTests.SearchEvents_SecondPage_RequestsTheNextLink;
begin
  EnqueuePage(MatchingSubject, NextPageUrl);
  EnqueuePage(MatchingSubject, NoNextLink);

  const Events = FCalendarClient.SearchEvents(SearchQuery, FEventStart, FEventEnd);

  const SecondPageRequest = FFake.RequestAt(SecondRequest);
  const EventCount: Integer = Length(Events);
  Assert.AreEqual(NextPageUrl, SecondPageRequest.Url);
  Assert.AreEqual(TwoMatches, EventCount);
end;

procedure TCalendarClientTests.SearchEvents_MorePagesThanTheDefaultLimit_RaisesAtTheLimit;
begin
  EnqueuePagesLinkedToSamePage(DefaultMaxEventSearchPages + 1);

  Assert.WillRaise(
    procedure
    begin
      FCalendarClient.SearchEvents(SearchQuery, FEventStart, FEventEnd);
    end,
    EEventSearchLimitException);

  Assert.AreEqual(DefaultMaxEventSearchPages, FFake.RequestCount, 'the search must stop at the default page limit');
end;

procedure TCalendarClientTests.SearchEventPages_EmptyQuery_SendsNoRequest;
begin
  const Found = FCalendarClient.SearchEventPages(NoQuery, FEventStart, FEventEnd, TwoPages, NoTimezone, BodyAsText);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
  Assert.IsFalse(Found.HasMore);
end;

procedure TCalendarClientTests.SearchEventPages_FewerPagesThanTheLimit_ReadsEveryPage;
begin
  EnqueuePage(MatchingSubject, NextPageUrl);
  EnqueuePage(OtherSubject, NoNextLink);

  const Found = SearchPages(ThreePages);

  const EventCount: Integer = Length(Found.Events);
  Assert.AreEqual(TwoPages, FFake.RequestCount);
  Assert.AreEqual(OneMatch, EventCount);
  Assert.IsFalse(Found.HasMore, 'a search that read the last page has no more pages');
end;

procedure TCalendarClientTests.SearchEventPages_AsManyPagesAsTheLimit_ReadsEveryPage;
begin
  EnqueuePage(MatchingSubject, NextPageUrl);
  EnqueuePage(MatchingSubject, NoNextLink);

  const Found = SearchPages(TwoPages);

  const EventCount: Integer = Length(Found.Events);
  Assert.AreEqual(TwoPages, FFake.RequestCount);
  Assert.AreEqual(TwoMatches, EventCount);
  Assert.IsFalse(Found.HasMore, 'a search that read the last page has no more pages');
end;

procedure TCalendarClientTests.SearchEventPages_MorePagesThanTheLimit_StopsAtTheLimit;
begin
  EnqueuePage(MatchingSubject, NextPageUrl);
  EnqueuePage(MatchingSubject, NextPageUrl);
  EnqueuePage(MatchingSubject, NoNextLink);

  const Found = SearchPages(TwoPages);

  const EventCount: Integer = Length(Found.Events);
  Assert.AreEqual(TwoPages, FFake.RequestCount, 'the search must not request a page past the limit');
  Assert.AreEqual(TwoMatches, EventCount);
  Assert.IsTrue(Found.HasMore, 'a search that stopped at the limit must report more pages');
end;

procedure TCalendarClientTests.SearchEventPages_NextLinkToTheSamePage_StopsAtTheLimit;
begin
  EnqueuePagesLinkedToSamePage(ThreePages + 1);

  const Found = SearchPages(ThreePages);

  Assert.AreEqual(ThreePages, FFake.RequestCount);
  Assert.IsTrue(Found.HasMore);
end;

procedure TCalendarClientTests.SearchEventPages_LimitBelowOne_UsesTheDefaultLimit(const MaxPages: Integer);
begin
  EnqueuePagesLinkedToSamePage(DefaultMaxEventSearchPages + 1);

  const Found = SearchPages(MaxPages);

  Assert.AreEqual(DefaultMaxEventSearchPages, FFake.RequestCount);
  Assert.IsTrue(Found.HasMore);
end;

procedure TCalendarClientTests.GetEvent_OrganizerWithAddress_ParsesNameAndAddress;
begin
  const CalendarEvent = GetEventWithOrganizerAddress(OrganizerAddress);

  Assert.AreEqual(OrganizerName, CalendarEvent.Organizer);
  Assert.AreEqual(OrganizerAddress, CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.GetEvent_OrganizerAddressInAnotherForm_ReturnsItAsGraphSentIt;
begin
  const CalendarEvent = GetEventWithOrganizerAddress(DirectoryStyleAddress);

  Assert.AreEqual(DirectoryStyleAddress, CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.GetEvent_OrganizerWithEmptyAddress_LeavesAddressEmpty;
begin
  const CalendarEvent = GetEventWithOrganizerAddress(NoAddress);

  Assert.AreEqual(OrganizerName, CalendarEvent.Organizer);
  Assert.IsEmpty(CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.GetEvent_OrganizerWithoutAddress_LeavesAddressEmpty;
begin
  const CalendarEvent = GetEventFromResponse(OrganizerWithoutAddressResponse);

  Assert.AreEqual(OrganizerName, CalendarEvent.Organizer);
  Assert.IsEmpty(CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.GetEvent_OrganizerAddressThatIsNoText_LeavesAddressEmpty;
begin
  const CalendarEvent = GetEventFromResponse(OrganizerWithNumericAddressResponse);

  Assert.IsEmpty(CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.GetEvent_WithoutOrganizer_LeavesAddressEmpty;
begin
  const CalendarEvent = GetEventFromResponse(PlainEventResponse);

  Assert.IsEmpty(CalendarEvent.Organizer);
  Assert.IsEmpty(CalendarEvent.OrganizerEmail);
end;

procedure TCalendarClientTests.EnqueuePage(const Subject: string; const NextLink: string);
begin
  var PageJson := Format(LastPageJsonFormat, [Subject]);

  const HasNextPage = not NextLink.IsEmpty;
  if HasNextPage then
    PageJson := Format(LinkedPageJsonFormat, [Subject, NextLink]);

  FFake.EnqueueResponse(200, PageJson);
end;

procedure TCalendarClientTests.EnqueuePagesLinkedToSamePage(const Count: Integer);
begin
  for var Page := 1 to Count do
  begin
    EnqueuePage(MatchingSubject, NextPageUrl);
  end;
end;

function TCalendarClientTests.SearchPages(const MaxPages: Integer): TSearchEventsResult;
begin
  Result := FCalendarClient.SearchEventPages(SearchQuery, FEventStart, FEventEnd, MaxPages, NoTimezone, BodyAsText);
end;

function TCalendarClientTests.GetEventWithOrganizerAddress(const Address: string): TCalendarEvent;
begin
  const EventResponse = Format(OrganizerResponseFormat, [Address]);

  Result := GetEventFromResponse(EventResponse);
end;

function TCalendarClientTests.GetEventFromResponse(const EventResponse: string): TCalendarEvent;
begin
  FFake.EnqueueResponse(200, EventResponse);

  Result := FCalendarClient.GetEvent(EventId);
end;

function TCalendarClientTests.CreateEventJson(const Sensitivity: TEventSensitivity): TJSONObject;
begin
  FFake.EnqueueResponse(201, EventCreatedResponse);

  FCalendarClient.CreateEvent(EventSubject, FEventStart, FEventEnd, '', '', [], False,
                              DefaultCalendarTimeZone, Sensitivity);

  Result := PostedEventJson;
end;

procedure TCalendarClientTests.AcceptEvent_NotSent_OmitsComment;
begin
  FFake.EnqueueResponse(202, NoComment);

  FCalendarClient.AcceptEvent(EventId, ResponseComment, NotSent);

  const Body = PostedEventJson;
  try
    Assert.IsNull(Body.GetValue(CommentKey), 'a response that is not sent must not carry a comment');
    Assert.IsFalse(Body.GetValue<Boolean>(SendResponseKey));
    Assert.IsTrue(FFake.LastRequest.Url.EndsWith(AcceptPath));
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.AcceptEvent_SentWithComment_PostsComment;
begin
  FFake.EnqueueResponse(202, NoComment);

  FCalendarClient.AcceptEvent(EventId, ResponseComment, Sent);

  const Body = PostedEventJson;
  try
    Assert.AreEqual(ResponseComment, TGraphJson.GetString(Body, CommentKey));
    Assert.IsTrue(Body.GetValue<Boolean>(SendResponseKey));
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.AcceptEvent_SentWithoutComment_OmitsComment;
begin
  FFake.EnqueueResponse(202, NoComment);

  FCalendarClient.AcceptEvent(EventId, NoComment, Sent);

  const Body = PostedEventJson;
  try
    Assert.IsNull(Body.GetValue(CommentKey), 'an empty comment must not be posted');
  finally
    Body.Free;
  end;
end;

procedure TCalendarClientTests.DeclineEvent_PostsToDeclineAction;
begin
  FFake.EnqueueResponse(202, NoComment);

  FCalendarClient.DeclineEvent(EventId, NoComment, NotSent);

  Assert.IsTrue(FFake.LastRequest.Url.EndsWith(DeclinePath));
end;

procedure TCalendarClientTests.AcceptEvent_IdWithReservedCharacters_KeepsIdInOneSegment(const EventId, EncodedId: string);
begin
  FFake.EnqueueResponse(202, NoComment);

  FCalendarClient.AcceptEvent(EventId, NoComment, NotSent);

  Assert.AreEqual(Format(AcceptUrlFormat, [EncodedId]), FFake.LastRequest.Url);
end;

procedure TCalendarClientTests.GetEvent_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, PlainEventResponse);

  FCalendarClient.GetEvent(EventIdWithSlash);

  const RequestUrl = FFake.LastRequest.Url;
  Assert.StartsWith(EventUrlWithEncodedSlash + '?', RequestUrl);
end;

procedure TCalendarClientTests.ChangeEvent_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(200, EventCreatedResponse);
  var Changes := Default(TEventChanges);
  Changes.Subject := EventSubject;

  FCalendarClient.ChangeEvent(EventIdWithSlash, Changes);

  Assert.AreEqual(PatchMethod, FFake.LastRequest.Method);
  Assert.AreEqual(EventUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TCalendarClientTests.DeleteEvent_IdWithSlash_KeepsIdInOneSegment;
begin
  FFake.EnqueueResponse(204, NoComment);

  FCalendarClient.DeleteEvent(EventIdWithSlash);

  Assert.AreEqual(DeleteMethod, FFake.LastRequest.Method);
  Assert.AreEqual(EventUrlWithEncodedSlash, FFake.LastRequest.Url);
end;

procedure TCalendarClientTests.DeleteEvent_UnusableId_RaisesWithoutRequest(const EventId: string);
begin
  Assert.WillRaise(
    procedure
    begin
      FCalendarClient.DeleteEvent(EventId);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

procedure TCalendarClientTests.AcceptEvent_EmptyId_RaisesWithoutRequest;
begin
  Assert.WillRaise(
    procedure
    begin
      FCalendarClient.AcceptEvent(NoEventId, NoComment, NotSent);
    end,
    EInvalidGraphIdException);

  Assert.AreEqual(NoRequests, FFake.RequestCount);
end;

function TCalendarClientTests.PostedEventJson: TJSONObject;
begin
  Assert.AreEqual(SingleRequest, FFake.RequestCount, 'the event call must send exactly one request');

  const Posted = FFake.RequestAt(FirstRequest);
  const Parsed = TJSONObject.ParseJSONValue(Posted.Body);
  const IsObject = (Parsed is TJSONObject);
  if IsObject then
  begin
    Result := TJSONObject(Parsed);
  end
  else
  begin
    Parsed.Free;
    Result := nil;
  end;

  Assert.IsNotNull(Result, Format('body is not a JSON object: %s', [Posted.Body]));
end;

procedure TCalendarClientTests.AssertSensitivityOmitted(const Body: TJSONObject);
begin
  const HasSensitivity = Assigned(Body.Values[SensitivityKey]);

  Assert.IsFalse(HasSensitivity, 'a normal event must not carry a sensitivity');
end;

procedure TCalendarClientTests.UseDottedTimeLocale;
begin
  FormatSettings := TFormatSettings.Create(FinnishLocale);
  FormatSettings.TimeSeparator := DottedTimeSeparator;
end;

end.
