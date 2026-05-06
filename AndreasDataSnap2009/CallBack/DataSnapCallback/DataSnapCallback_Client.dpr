program DataSnapCallback_Client;

uses
  Forms,
  lclientmain in 'lclientmain.pas' {CallbackClientForm},
  lclientproxy in 'lclientproxy.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TCallbackClientForm, CallbackClientForm);
  Application.Run;
end.
