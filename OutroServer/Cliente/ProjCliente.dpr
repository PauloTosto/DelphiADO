program ProjCliente;

uses
  Forms,
  UfrmClient in 'UfrmClient.pas' {Form2},
  uDm in 'uDm.pas' {DataModule2: TDataModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm2, Form2);
  Application.CreateForm(TDataModule2, DataModule2);
  Application.Run;
end.
