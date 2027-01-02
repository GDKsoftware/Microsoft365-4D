program Microsoft365_Tests;

{$IFNDEF TESTINSIGHT}
{$APPTYPE CONSOLE}
{$ENDIF}
{$STRONGLINKTYPES ON}
uses
  System.SysUtils,
  {$IFDEF TESTINSIGHT}
  TestInsight.DUnitX,
  {$ELSE}
  DUnitX.Loggers.Console,
  DUnitX.Loggers.Xml.NUnit,
  {$ENDIF }
  DUnitX.TestFramework,
  MSGraph.Graph.Http.Transport.Fake in 'MSGraph.Graph.Http.Transport.Fake.pas',
  MSGraph.Graph.Http.Tests in 'MSGraph.Graph.Http.Tests.pas',
  MSGraph.Graph.Http.Redaction.Tests in 'MSGraph.Graph.Http.Redaction.Tests.pas',
  MSGraph.Graph.Http.ErrorSummary.Tests in 'MSGraph.Graph.Http.ErrorSummary.Tests.pas',
  MSGraph.Graph.Http.Redirect.Tests in 'MSGraph.Graph.Http.Redirect.Tests.pas',
  MSGraph.Graph.Http.Redirect.Follower.Tests in 'MSGraph.Graph.Http.Redirect.Follower.Tests.pas',
  MSGraph.Graph.Http.ResponseBuffer.Tests in 'MSGraph.Graph.Http.ResponseBuffer.Tests.pas',
  MSGraph.Graph.Http.Transport.LoopbackServer in 'MSGraph.Graph.Http.Transport.LoopbackServer.pas',
  MSGraph.Graph.Http.Transport.Tests in 'MSGraph.Graph.Http.Transport.Tests.pas',
  MSGraph.Graph.Http.Download.Tests in 'MSGraph.Graph.Http.Download.Tests.pas',
  MSGraph.Graph.Path.Tests in 'MSGraph.Graph.Path.Tests.pas',
  MSGraph.Graph.Contacts.Tests in 'MSGraph.Graph.Contacts.Tests.pas',
  MSGraph.Graph.Mail.Tests in 'MSGraph.Graph.Mail.Tests.pas',
  MSGraph.Graph.Mail.Delta.Tests in 'MSGraph.Graph.Mail.Delta.Tests.pas',
  MSGraph.Graph.Mail.Attachments.Tests in 'MSGraph.Graph.Mail.Attachments.Tests.pas',
  MSGraph.Graph.Calendar.Tests in 'MSGraph.Graph.Calendar.Tests.pas',
  MSGraph.Graph.Drive.Path.Tests in 'MSGraph.Graph.Drive.Path.Tests.pas',
  MSGraph.Graph.Drive.Tests in 'MSGraph.Graph.Drive.Tests.pas',
  MSGraph.Graph.SharePoint.Tests in 'MSGraph.Graph.SharePoint.Tests.pas',
  MSGraph.OAuth2.Exceptions.Tests in 'MSGraph.OAuth2.Exceptions.Tests.pas',
  MSGraph.OAuth2.TokenEndpoint.Tests in 'MSGraph.OAuth2.TokenEndpoint.Tests.pas',
  MSGraph.OAuth2.PKCE.Characters in 'MSGraph.OAuth2.PKCE.Characters.pas',
  MSGraph.OAuth2.PKCE.Tests in 'MSGraph.OAuth2.PKCE.Tests.pas',
  MSGraph.OAuth2.PKCE.Random.Stub in 'MSGraph.OAuth2.PKCE.Random.Stub.pas',
  Microsoft365Demo.AttachmentFile in '..\Examples\Microsoft365Demo.AttachmentFile.pas',
  Microsoft365Demo.AttachmentFile.Tests in 'Microsoft365Demo.AttachmentFile.Tests.pas',
  Microsoft365Demo.CallbackQuery in '..\Examples\Microsoft365Demo.CallbackQuery.pas',
  Microsoft365Demo.CallbackQuery.Tests in 'Microsoft365Demo.CallbackQuery.Tests.pas',
  Microsoft365Demo.CallbackPage in '..\Examples\Microsoft365Demo.CallbackPage.pas',
  Microsoft365Demo.CallbackPage.Tests in 'Microsoft365Demo.CallbackPage.Tests.pas',
  MSGraph.OAuth2.PKCE.Random.Tests in 'MSGraph.OAuth2.PKCE.Random.Tests.pas'{$IFDEF MSWINDOWS},
  MSGraph.OAuth2.PKCE.Random.Windows.Stub in 'MSGraph.OAuth2.PKCE.Random.Windows.Stub.pas',
  MSGraph.OAuth2.PKCE.Random.Windows.Tests in 'MSGraph.OAuth2.PKCE.Random.Windows.Tests.pas'{$ENDIF};

{ keep comment here to protect the following conditional from being removed by the IDE when adding a unit }
{$IFNDEF TESTINSIGHT}
var
  runner: ITestRunner;
  results: IRunResults;
  logger: ITestLogger;
  nunitLogger : ITestLogger;
{$ENDIF}
begin
{$IFDEF TESTINSIGHT}
  TestInsight.DUnitX.RunRegisteredTests;
{$ELSE}
  try
    //Check command line options, will exit if invalid
    TDUnitX.CheckCommandLine;

    //Ensure that DUnitX will stop after running the tests
    TDUnitX.Options.ExitBehavior := TDUnitXExitBehavior.Pause;

    //Create the test runner
    runner := TDUnitX.CreateRunner;
    //Tell the runner to use RTTI to find Fixtures
    runner.UseRTTI := True;
    //When true, Assertions must be made during tests;
    runner.FailsOnNoAsserts := False;

    //tell the runner how we will log things
    //Log to the console window if desired
    if TDUnitX.Options.ConsoleMode <> TDunitXConsoleMode.Off then
    begin
      logger := TDUnitXConsoleLogger.Create(TDUnitX.Options.ConsoleMode = TDunitXConsoleMode.Quiet);
      runner.AddLogger(logger);
    end;
    //Generate an NUnit compatible XML File
    nunitLogger := TDUnitXXMLNUnitFileLogger.Create(TDUnitX.Options.XMLOutputFile);
    runner.AddLogger(nunitLogger);

    //Run tests
    results := runner.Execute;
    if not results.AllPassed then
      System.ExitCode := EXIT_ERRORS;

    {$IFNDEF CI}
    //We don't want this happening when running under CI.
    if TDUnitX.Options.ExitBehavior = TDUnitXExitBehavior.Pause then
    begin
      System.Write('Done.. press <Enter> key to quit.');
      System.Readln;
    end;
    {$ENDIF}
  except
    on E: Exception do
      System.Writeln(E.ClassName, ': ', E.Message);
  end;
{$ENDIF}
end.
