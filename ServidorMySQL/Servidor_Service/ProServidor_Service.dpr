program ProServidor_Service;

uses
  Vcl.SvcMgr,
  ServerContainer_Service in 'ServerContainer_Service.pas' {ServerContainer2: TService},
  AdoParsePt in '..\..\JSon_Class\AdoParsePt.pas',
  estoque_atualiza in '..\Estoque_Atualizacao\estoque_atualiza.pas',
  funcoes_trab_Servidor in '..\Trabalho_Atualizacao\funcoes_trab_Servidor.pas',
  classes_uti in '..\classes_uti.pas',
  fServidor_Ponto_Thread in '..\fServidor_Ponto_Thread.pas',
  Queries_Ponto in '..\Queries_Ponto.pas',
  API_ConstruaGrave in '..\..\AcessoApiRest\API_ConstruaGrave.pas',
  funcoes_uti_servidor in '..\funcoes_uti_servidor.pas',
  ServerMethodsUnit1 in 'ServerMethodsUnit1.pas' {ServerMethods1: TDSServerModule};

{$R *.RES}

begin
  // Windows 2003 Server requires StartServiceCtrlDispatcher to be
  // called before CoRegisterClassObject, which can be called indirectly
  // by Application.Initialize. TServiceApplication.DelayInitialize allows
  // Application.Initialize to be called from TService.Main (after
  // StartServiceCtrlDispatcher has been called).
  //
  // Delayed initialization of the Application object may affect
  // events which then occur prior to initialization, such as
  // TService.OnCreate. It is only recommended if the ServiceApplication
  // registers a class object with OLE and is intended for use with
  // Windows 2003 Server.
  //
  // Application.DelayInitialize := True;
  //
  Application.DelayInitialize := True;
  if not Application.DelayInitialize or Application.Installing then
    Application.Initialize;
  Application.CreateForm(TServerContainer2, ServerContainer2);
  Application.Run;
end.

