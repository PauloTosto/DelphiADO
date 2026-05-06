program testOTL;

uses
  Forms,
  testOTL1 in 'testOTL1.pas' {frmTestOTL};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestOTL, frmTestOTL);
  Application.Run;
end.
