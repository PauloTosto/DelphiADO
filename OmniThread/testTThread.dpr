program testTThread;

uses
  Forms,
  testTThread1 in 'testTThread1.pas' {frmTestTThread};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestTThread, frmTestTThread);
  Application.Run;
end.
