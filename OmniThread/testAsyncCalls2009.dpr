program testAsyncCalls2009;

uses
  Forms,
  testAsyncCalls2009_1 in 'testAsyncCalls2009_1.pas' {frmTestAsyncCalls},
  AsyncCalls in '..\AsyncCall\AsyncCalls.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestAsyncCalls, frmTestAsyncCalls);
  Application.Run;
end.
