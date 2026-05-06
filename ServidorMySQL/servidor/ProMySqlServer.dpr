program ProMySqlServer;

uses
  Vcl.Forms,
  UForm in 'UForm.pas' {Form1},
  ServerContainerUnit1 in 'ServerContainerUnit1.pas' {ServerContainer1: TDataModule},
  UDataModule in 'UDataModule.pas' {DMServidorAdo: TDataModule},
  AdoParsePt in '..\..\JSon_Class\AdoParsePt.pas',
  ServerMethodsUnit1 in '..\Servidor_Service\ServerMethodsUnit1.pas' {ServerMethods1: TDSServerModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TServerContainer1, ServerContainer1);
  Application.CreateForm(TDMServidorAdo, DMServidorAdo);
  Application.Run;
end.

