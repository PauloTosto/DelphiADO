unit SelFerias;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Mask, ExtCtrls, ufuncoes,funcoes_trab_cliente;

type
  TfSelFerias = class(TForm)
    Panel2: TPanel;
    Label1: TLabel;
    medDataDe: TMaskEdit;
    Panel1: TPanel;
    btnOk: TButton;
    btnCancele: TButton;
    Label2: TLabel;
    medatapag: TMaskEdit;
    rgConsulte: TRadioGroup;
    procedure btnOkClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);
    procedure rgConsulteClick(Sender: TObject);
    procedure btnCanceleClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    oAtualFolha: TAtualizaFolha_Cliente;
    { Private declarations }
  public
    { Public declarations }
  end;

var
  fSelFerias: TfSelFerias;

implementation

uses FFerias,u_dmadofinan;

{$R *.DFM}

procedure TfSelFerias.btnOkClick(Sender: TObject);
begin

  Application.CreateForm(TFrmFerias,FrmFerias);

  oAtualFolha.salmin := oAtualFolha.Valor_SalMin(FrmFerias.DataMes);
  oAtualFolha.Fgts := oAtualFolha.Valor_TaxaFgts(FrmFerias.DataMes);
 //
  FrmFerias.OAtualFolha := oAtualFolha;

  FrmFerias.Show;

 end;

procedure TfSelFerias.FormClose(Sender: TObject; var Action: TCloseAction);
begin
 If ExisteForm(TFrmFerias,FrmFerias) then
 begin
   frmFerias.show;
   abort;
 end
 else
 begin
    action := caFree;
 end;

end;

procedure TfSelFerias.FormCreate(Sender: TObject);
begin
oAtualFolha := TAtualizaFolha_Cliente.Create(self);
oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;

oAtualFolha.Gera_Arquivo();
oAtualFolha.TabCodigo := oAtualFolha.Enche_TabCodigo;

//Application.CreateForm(TFrmFerias,FrmFerias);
end;

procedure TfSelFerias.FormDestroy(Sender: TObject);
begin
oAtualFolha.Destroy;
end;

procedure TfSelFerias.rgConsulteClick(Sender: TObject);
begin
with sender as TRadioGroup do
begin
  if Itemindex = 0 then
  begin
      meddatade.Enabled := true;
      medatapag.Enabled := false;
      meddatade.SetFocus;
  end
  else
  begin
      meddatade.Enabled := false;
      medatapag.Enabled := true;
      medatapag.SetFocus;
  end;

end;


end;

procedure TfSelFerias.btnCanceleClick(Sender: TObject);
begin
  Close;
end;

end.
