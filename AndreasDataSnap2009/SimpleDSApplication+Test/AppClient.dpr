program AppClient;

uses
  Forms,
  MainClient in 'MainClient.pas' {Form2},
  ClientProxy in 'ClientProxy.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm2, Form2);
  Application.Run;
end.
