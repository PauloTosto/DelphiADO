program ProMySqlCliente;

uses
  Vcl.Forms,
  UFrmCliente in 'UFrmCliente.pas' {Form2},
  UDataModule in 'UDataModule.pas' {DataModule1: TDataModule},
  UMethodsServer in 'UMethodsServer.pas',
  UServerMySqlQuery in 'UServerMySqlQuery.pas',
  AdoParsePt in '..\..\JSon_Class\AdoParsePt.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm2, Form2);
  Application.CreateForm(TDataModule1, DataModule1);
  Application.Run;
end.
