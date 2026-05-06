unit fSplash;

interface

uses Windows, SysUtils, Classes, Graphics, Forms, Controls, StdCtrls,
  Buttons, ExtCtrls,funcoes_conversao;//,funcoes;

type
  TFrmSplash = class(TForm)
    Panel1: TPanel;
    ProgramIcon: TImage;
    ProductName: TLabel;
    Version: TLabel;
    Copyright: TLabel;
    Comments: TLabel;
    Label1: TLabel;
    procedure BitBtn1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmSplash: TFrmSplash;

implementation

{$R *.DFM}

procedure TFrmSplash.BitBtn1Click(Sender: TObject);
begin
close;
end;

procedure TFrmSplash.FormCreate(Sender: TObject);
var
usuario,companhia : string;
begin
   PegaUsuarioeCompanhia(Usuario,companhia);
   if Companhia <> '' then
      Comments.Caption := companhia + '- Sistema Integrado de Informaçoes Gerenciais';

end;

end.

