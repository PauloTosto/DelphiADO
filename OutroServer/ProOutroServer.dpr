program ProOutroServer;

uses
  Forms,
  uform in 'uform.pas' {Form1},
  ProOutroServer_TLB in 'ProOutroServer_TLB.pas',
  URDM in 'URDM.pas' {OutroServer: TRemoteDataModule} {OutroServer: CoClass},
  UDM in 'UDM.pas' {DataModule1: TDataModule};

{$R *.TLB}

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TDataModule1, DataModule1);
  Application.Run;
end.
