program ProjServidorAdo_Berlin;

uses
  Forms,
  ProjServidorAdo_TLB in 'ProjServidorAdo_TLB.pas',
  UMain in 'UMain.pas' {Form1},
  UDataModule in 'UDataModule.pas' {DataModule1: TDataModule},
  URDM in 'URDM.pas' {ServidorAdo: TRemoteDataModule};


{$R *.TLB}

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TDataModule1, DataModule1);
  Application.Run;
end.
