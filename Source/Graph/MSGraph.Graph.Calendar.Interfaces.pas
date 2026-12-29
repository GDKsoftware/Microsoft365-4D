unit MSGraph.Graph.Calendar.Interfaces;

interface

uses
  MSGraph.Graph.Calendar.Types;

const
  DefaultCalendarTimeZone = 'Europe/Amsterdam';
  DefaultMaxEventSearchPages = 50;

type
  ICalendarClient = interface
    ['{C3D4E5F6-A7B8-4C5D-0E1F-2A3B4C5D6E7F}']
    function ListEvents(const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const Top: Integer = 50; const Timezone: string = ''): TArray<TCalendarEvent>;

    // Reads at most DefaultMaxEventSearchPages pages of the calendar view and raises
    // EEventSearchLimitException when Graph has more pages than that.
    function SearchEvents(const Query: string;
      const StartDateTime: TDateTime; const EndDateTime: TDateTime;
      const Timezone: string = ''; const BodyAsText: Boolean = True): TArray<TCalendarEvent>;
    // Reads at most MaxPages pages of the calendar view; a value below 1 means DefaultMaxEventSearchPages.
    // Returns the matches of the pages read, with HasMore set when Graph has more pages.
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
  end;

implementation

end.
