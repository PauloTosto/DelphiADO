program DataSnapCallback_Server;

uses
  Forms,
  lservermain in 'lservermain.pas' {Form2},
  lservermodule in 'lservermodule.pas' {CallbacksServerModule: TDSServerModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm2, Form2);
  Application.CreateForm(TCallbacksServerModule, CallbacksServerModule);
  Application.Run;
end.
