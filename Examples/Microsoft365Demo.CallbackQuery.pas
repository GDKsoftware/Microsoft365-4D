unit Microsoft365Demo.CallbackQuery;

interface

uses
  System.Classes;

type
  TCallbackQuery = record
  strict private
    const
      ParamCode = 'code';
      ParamState = 'state';
      ParamError = 'error';
      ParamErrorDescription = 'error_description';

  public
    Code: string;
    State: string;
    Error: string;
    ErrorDescription: string;

    // Params holds the decoded name=value pairs of the redirect.
    class function FromParams(const Params: TStrings): TCallbackQuery; static;

    function BelongsTo(const ExpectedState: string): Boolean;
    function HasError: Boolean;
  end;

implementation

uses
  System.SysUtils;

{ TCallbackQuery }

class function TCallbackQuery.FromParams(const Params: TStrings): TCallbackQuery;
begin
  Result.Code             := Params.Values[ParamCode];
  Result.State            := Params.Values[ParamState];
  Result.Error            := Params.Values[ParamError];
  Result.ErrorDescription := Params.Values[ParamErrorDescription];
end;

function TCallbackQuery.BelongsTo(const ExpectedState: string): Boolean;
begin
  const HasExpectedState = not ExpectedState.Trim.IsEmpty;

  Result := HasExpectedState and (State = ExpectedState);
end;

function TCallbackQuery.HasError: Boolean;
begin
  Result := not Error.Trim.IsEmpty;
end;

end.
