program testAsyncCalls;

uses
  Forms,
  testAsyncCalls1 in 'testAsyncCalls1.pas' {frmTestAsyncCalls},
  AsyncCalls in '..\AsyncCall\AsyncCalls.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestAsyncCalls, frmTestAsyncCalls);
  Application.Run;
end.
