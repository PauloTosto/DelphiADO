program testWinAPI;

uses
  Forms,
  testWinAPI1 in 'testWinAPI1.pas' {frmTestWinAPI};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestWinAPI, frmTestWinAPI);
  Application.Run;
end.
