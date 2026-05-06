program ParceiroREST;

uses
  Vcl.Forms,
  fTesteRequest in 'fTesteRequest.pas' {frmTesteRequest},
  RequestApi in 'RequestApi.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TfrmTesteRequest, frmTesteRequest);
  Application.Run;
end.
