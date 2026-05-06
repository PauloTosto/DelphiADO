unit fSenha;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.Mask;

type
  TfrmSenha = class(TForm)
    meSenha: TMaskEdit;
    Label1: TLabel;
    btnOk: TButton;
    btnCancele: TButton;
    procedure btnOkClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
    senha : string;
  end;

var
  frmSenha: TfrmSenha;

implementation

{$R *.dfm}

procedure TfrmSenha.btnOkClick(Sender: TObject);
begin
  senha := mesenha.Text;
end;

procedure TfrmSenha.FormClose(Sender: TObject; var Action: TCloseAction);
begin
action := cafree;
end;

end.
