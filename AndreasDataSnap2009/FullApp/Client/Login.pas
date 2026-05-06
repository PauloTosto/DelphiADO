unit Login;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls;

type
  TFrmLogin = class(TForm)
    Button1: TButton;
    Label1: TLabel;
    Label2: TLabel;
    Panel1: TPanel;
    Button2: TButton;
    Label3: TLabel;
    edUserName: TButtonedEdit;
    edPassowrd: TButtonedEdit;
    edDSServer: TButtonedEdit;
    Label4: TLabel;
    edDSPort: TButtonedEdit;
    procedure Button1Click(Sender: TObject);
    procedure edUserNameRightButtonClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmLogin: TFrmLogin;

implementation

uses MainForm, DSClientProxy, DMClient;

{$R *.dfm}

{ TFrmLogin }

procedure TFrmLogin.Button1Click(Sender: TObject);
begin
  if Trim(edUserName.Text) = '' then
  begin
    edUserName.SetFocus;
    raise Exception.Create('User Name field is required');
  end;

  if Trim(edPassowrd.Text) = '' then
  begin
    edPassowrd.SetFocus;
    raise Exception.Create('Password field is required');
  end;

  if Trim(edDSServer.Text) = '' then
  begin
    edDSServer.SetFocus;
    raise Exception.Create('DataSnap Server - HostName field is required');
  end;

  Self.ModalResult := mrOk;

end;

procedure TFrmLogin.edUserNameRightButtonClick(Sender: TObject);
begin
  (Sender as TButtonedEdit).Clear;
end;

end.
