program ProDataSnapServer;

uses
  Forms,
  UMain in 'UMain.pas' {Form1},
  ServerMethodsUnit1 in 'ServerMethodsUnit1.pas' {ServerMethods1: TDataModule},
  ServerContainerUnit1 in 'ServerContainerUnit1.pas' {ServerContainer1: TDataModule},
  ProDataSnapServer_TLB in 'ProDataSnapServer_TLB.pas',
  UServerParceiro in 'UServerParceiro.pas' {ServerParceiro: TRemoteDataModule} {ServerParceiro: CoClass};

{$R *.TLB}

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TServerContainer1, ServerContainer1);
  Application.Run;
end.

