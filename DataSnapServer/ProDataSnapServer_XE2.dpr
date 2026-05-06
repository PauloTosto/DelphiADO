program ProDataSnapServer_XE2;

uses
  Forms,
  UMain in 'UMain.pas' {Form1},
  ServerContainerUnit1 in 'ServerContainerUnit1.pas' {ServerContainer1: TDataModule},
  ProDataSnapServer_TLB in 'ProDataSnapServer_TLB.pas',
  UServerParceiro in 'UServerParceiro.pas' {ServerParceiro: TRemoteDataModule} {ServerParceiro: CoClass},
  UServerMetodos in 'UServerMetodos.pas' {DSServerModule1: TDSServerModule};

{$R *.TLB}

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TServerContainer1, ServerContainer1);
  Application.Run;
end.

