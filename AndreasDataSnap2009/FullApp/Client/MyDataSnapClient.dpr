program MyDataSnapClient;

uses
  Forms,
  MainForm in 'MainForm.pas' {FrmMain},
  Login in 'Login.pas' {FrmLogin},
  DMClient in 'DMClient.pas' {DMClientContainer: TDataModule},
  RecError in 'RecError.pas' {ReconcileErrorForm},
  DSClientProxy in 'DSClientProxy.pas',
  BaseObject in '..\Server\Classes\BaseObject.pas',
  Customer in '..\Server\Classes\Customer.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.Title := 'DataSnap Client Example - Win32';
  Application.CreateForm(TFrmMain, FrmMain);
  Application.CreateForm(TFrmLogin, FrmLogin);
  Application.CreateForm(TDMClientContainer, DMClientContainer);
  Application.Run;
  DMClientContainer.MyDSServer.Close;
end.
