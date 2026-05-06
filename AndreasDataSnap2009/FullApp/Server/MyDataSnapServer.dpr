program MyDataSnapServer;

{$R *.dres}

uses
  Forms,
  MainForm in 'MainForm.pas' {FrmMain},
  DMImages in 'DMImages.pas' {MyDMImages: TDataModule},
  ServerContainer in 'ServerContainer.pas' {DMServerContainer: TDataModule},
  EmployeeRDM in 'ServerModules\EmployeeRDM.pas' {EmployeeServerRDM: TDSServerModule},
  LookupRDM in 'ServerModules\LookupRDM.pas' {LookupServerRDM: TDSServerModule},
  MainServerModule in 'ServerModules\MainServerModule.pas' {DMMainServerModule: TDSServerModule},
  BaseServerClass in 'Classes\BaseServerClass.pas',
  Department in 'Classes\Department.pas',
  MethodsServerModule in 'ServerModules\MethodsServerModule.pas' {DSServerMethods: TDSServerModule},
  DSServerLogDB in 'Classes\DSServerLogDB.pas',
  DBXMetadataHelper in 'Classes\DBXMetadataHelper.pas',
  User in 'Classes\User.pas',
  DebugHelper in 'DebugHelper.pas',
  ServerBatch in 'ServerModules\ServerBatch.pas' {DSServerBatch: TDSServerModule},
  Customer in 'Classes\Customer.pas',
  BaseObject in 'Classes\BaseObject.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.Title := 'DataSnap Server Demo';
  Application.CreateForm(TFrmMain, FrmMain);
  Application.CreateForm(TMyDMImages, MyDMImages);
  Application.CreateForm(TDMServerContainer, DMServerContainer);
  Application.CreateForm(TEmployeeServerRDM, EmployeeServerRDM);
  Application.CreateForm(TLookupServerRDM, LookupServerRDM);
  Application.CreateForm(TDMMainServerModule, DMMainServerModule);
  Application.CreateForm(TDSServerMethods, DSServerMethods);
  Application.CreateForm(TDSServerBatch, DSServerBatch);
  Application.Run;
  DMServerContainer.Shutdown;
end.
