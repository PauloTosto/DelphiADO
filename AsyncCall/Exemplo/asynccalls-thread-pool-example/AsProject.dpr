program AsProject;

uses
  Forms,
  asUnitMain in 'asUnitMain.pas' {AsyncCallsForm},
  AsyncCalls in 'AsyncCalls.pas',
  AsyncCallsHelper in 'AsyncCallsHelper.pas';

{$R *.res}

begin

  ReportMemoryLeaksOnShutdown := DebugHook <> 0;

  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TAsyncCallsForm, AsyncCallsForm);
  Application.Run;
end.
