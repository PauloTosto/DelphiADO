program AppServer;

uses
  Forms,
  MainServer in 'MainServer.pas' {Form1},
  ServerContainer in 'ServerContainer.pas' {DMServerContainer: TDataModule},
  DSCalculator in 'DSCalculator.pas' {Calculator: TDSServerModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TDMServerContainer, DMServerContainer);
  Application.Run;
end.
