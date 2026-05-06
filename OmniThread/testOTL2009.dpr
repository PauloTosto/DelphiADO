program testOTL2009;

uses
  Forms,
  testOTL2009_1 in 'testOTL2009_1.pas' {frmTestOTL};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTestOTL, frmTestOTL);
  Application.Run;
end.
