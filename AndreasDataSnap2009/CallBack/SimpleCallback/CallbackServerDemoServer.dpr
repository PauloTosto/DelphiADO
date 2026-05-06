program CallbackServerDemoServer;

uses
  Forms,
  FormServer in 'FormServer.pas' {Form1},
  CallBackServerMethod in 'CallBackServerMethod.pas' {DSServerModule1: TDSServerModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TDSServerModule1, DSServerModule1);
  Application.Run;
end.
