unit fFiltroNewProd;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  DBCtrls, NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Db, DBGrids,
  Vcl.Samples.Spin; //funcoes_obj,

type
  TfrmFiltroNewProd = class(TForm)
    Panel1: TPanel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    CbProdutos: TComboBox;
    Label1: TLabel;
    Label3: TLabel;
    CbSafra: TComboBox;
    Label2: TLabel;
    cbTipoProd: TComboBox;
    btnConsulta: TButton;
    Button1: TButton;
    rgEstagio: TRadioGroup;
    rgDestinos: TRadioGroup;
    rgVendas: TRadioGroup;
    EdContratos: TEdit;
    lbContratos: TLabel;
    seAnos: TSpinEdit;
    procedure rgVendasClick(Sender: TObject);
    procedure btnConsultaClick(Sender: TObject);
    procedure Button1Click(Sender: TObject);
   // procedure spMontaClick(Sender: TObject);


  public





  end;


var
  frmFiltroNewProd: TfrmFiltroNewProd;

implementation


{$R *.DFM}

procedure TfrmFiltroNewProd.btnConsultaClick(Sender: TObject);
begin
if rgVendas.ItemIndex <> 1 then
   edContratos.text := '';
end;

procedure TfrmFiltroNewProd.Button1Click(Sender: TObject);
begin
if rgVendas.ItemIndex <> 1 then
   edContratos.text := '';

end;

procedure TfrmFiltroNewProd.rgVendasClick(Sender: TObject);
begin
if (sender as TradioGroup).ItemIndex = 1 then
begin
  lbContratos.Visible := true;
  edContratos.Visible := true;
end
else
begin

  lbContratos.Visible := false;
  edContratos.Visible := false;
end

end;


end.
