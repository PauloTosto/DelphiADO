program Failover;

uses
  Forms,
  HTPServerTest in 'HTPServerTest.pas' {Form6},
  DSUtilityUnit in 'DSUtilityUnit.pas' {DSUtilityMethods: TDSServerModule};

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.CreateForm(TForm6, Form6);
  Application.CreateForm(TDSUtilityMethods, DSUtilityMethods);
  Application.Run;
end.
