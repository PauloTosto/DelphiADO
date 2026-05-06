unit ffrmrastreamento;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls,
  Vcl.ComCtrls, Vcl.Grids, Vcl.DBGrids, eventos_rastreamento, ffiltrofiscal,
  Vcl.ToolWin, Vcl.ImgList, Vcl.DBActns, System.Actions, Vcl.ActnList, Data.DB,
  adodb,
  ExcelXP, Excel_MestreDetalhe, System.ImageList;

type
  TfrmRastreamento = class(TForm)
    pgLink: TPageControl;
    tsDisponiveis: TTabSheet;
    DBGLoteDisp: TDBGrid;
    sbDisponivel: TStatusBar;
    tsLigados: TTabSheet;
    dbgLot_Venda: TDBGrid;
    sbLigados: TStatusBar;
    GbMestre: TGroupBox;
    DBGVenda: TDBGrid;
    sbVenda: TStatusBar;
    Panel1: TPanel;
    lbPeriodo: TLabel;
    ActionList1: TActionList;
    Sair: TDataSetInsert;
    Consulta: TDataSetInsert;
    Imprime: TDataSetInsert;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Disp_Vendas: TDataSetInsert;
    acDisponibilidade: TDataSetInsert;
    ImageList1: TImageList;
    dsdados: TDataSource;
    ToolBar1: TToolBar;
    ToolButton11: TToolButton;
    ToolButton5: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ToolButton18: TToolButton;
    ToolButton19: TToolButton;
    ToolButton20: TToolButton;
    pnEdite: TPanel;
    Label1: TLabel;
    edFazenda: TEdit;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    Excel: TDataSetInsert;
    SaveDialog1: TSaveDialog;
    procedure FormCreate(Sender: TObject);
    procedure acDisponibilidadeExecute(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ToolButton18Click(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure dbgLot_VendaEnter(Sender: TObject);
    procedure DBGLoteDispEnter(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure dbgLot_VendaExit(Sender: TObject);
    procedure edFazendaChange(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Disp_VendasUpdate(Sender: TObject);
    procedure ExcelUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure ExcelExecute(Sender: TObject);
  private
    { Private declarations }
    oencapsulaVendas: TRastreaLoteVenda;
    ofrmFiltro: TfrmFiltroFiscal;
    recomece: Boolean;
    ExcelApplication1: TExcelApplication;
    procedure ExcelMestreDetalhe;
    procedure Configure_inicial;
  public
    { Public declarations }
  end;

var
  frmRastreamento: TfrmRastreamento;

implementation

uses u_dmadofinan;

{$R *.dfm}

procedure TfrmRastreamento.Configure_inicial;
begin
  // pgGeral.Visible := false;
  with oencapsulaVendas do
  begin

    // rgFiltroCritica.Visible := false;
    GbMestre.Visible := false;
    oVenda.DBGrid.DataSource := dsVenda;
    oVenda.sbTotal := sbVenda;

    DBGVenda.DataSource := dsVenda;

    dsdados := dsVenda;

    oVenda.ConfigureDBGrid;

    with DBGVenda do
    begin

      Left := ((DBGVenda.parent.Width - Width) div 2) - 1;
    end;

    GbMestre.Visible := true;
    pgLink.Visible := false;

    oLoteDisp.DBGrid := DBGLoteDisp;
    oLoteDisp.DBGrid.DataSource := dsLoteDisp;
    oLoteDisp.ConfigureDBGrid;

    oLot_Venda.DBGrid := dbgLot_Venda;
    oLot_Venda.DBGrid.DataSource := dsLot_Venda;
    // oLot_Venda.sbTotal := sbligados;
    oLot_Venda.ConfigureDBGrid;

    pgLink.Visible := true;
    oVenda.oTable.First;

    oVenda.ColocaTotal;

  end;

  // pgGeral.Visible := true;
  lbPeriodo.caption := 'Periodo:' + oencapsulaVendas.Periodo;

  oencapsulaVendas.oVenda.DBGrid.SetFocus;

end;

procedure TfrmRastreamento.ConsultaExecute(Sender: TObject);
var
  result: integer;
begin
  //
  if not(dsdados.DataSet.state in [dsBrowse]) then
    exit;
  // if (EditeDados <> nil) and EditeDados.Focused then
  // EditeDados.Close;

  if (dsdados <> nil) and not(dsdados.DataSet.state in [dsBrowse]) then
    exit;
  result := ofrmFiltro.ShowModal;
  if (result = mrOk) then
  begin
    // oEncapsulaVendas.;
    oencapsulaVendas.Consulte;
    Configure_inicial;
  end;

end;

procedure TfrmRastreamento.DataSetDelete1Execute(Sender: TObject);
begin
  dsdados.DataSet.Delete;
end;

procedure TfrmRastreamento.DataSetDelete1Update(Sender: TObject);
begin
  //

  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    (uppercase((dsdados.DataSet as TADODataSet).Name) = 'TABLOT_VENDA') and
    (dsdados.DataSet.state in [dsBrowse]) then
    if (oencapsulaVendas.dsVenda.DataSet.FieldByName('COMPLEM').AsInteger = 1)
        OR (oencapsulaVendas.dsVenda.DataSet.FieldByName('ID_CMP').AsInteger <> 0)
        OR (oencapsulaVendas.dsVenda.DataSet.FieldByName('ID_CMP_SOBRA').AsInteger <> 0)
    then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true
    else
      (Sender as TAction).enabled := false;

end;

procedure TfrmRastreamento.DataSetEdit1Update(Sender: TObject);
begin

  (Sender as TAction).enabled := false;

end;

procedure TfrmRastreamento.DBGLoteDispEnter(Sender: TObject);
begin
  dsdados := oencapsulaVendas.dsLoteDisp;
end;

procedure TfrmRastreamento.dbgLot_VendaEnter(Sender: TObject);
begin
  dsdados := oencapsulaVendas.dsLot_Venda;

end;

procedure TfrmRastreamento.dbgLot_VendaExit(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    (uppercase(dsdados.DataSet.Name) = 'TABLOT_VENDA') and
    (dsdados.DataSet.state in [dsEdit]) then
  begin
    dsdados.DataSet.Post;
  end;

end;

procedure TfrmRastreamento.Disp_VendasUpdate(Sender: TObject);
begin
  if oencapsulaVendas.dsVenda.DataSet.FieldByName('COMPLEM').AsInteger = 1 then
    (Sender as TAction).enabled := false
  else
    (Sender as TAction).enabled := true;
end;

procedure TfrmRastreamento.edFazendaChange(Sender: TObject);
begin
  oencapsulaVendas.Selecao_AtiveFiltro;
end;

procedure TfrmRastreamento.FormActivate(Sender: TObject);
begin

  if recomece = true then
  begin
    oencapsulaVendas.Consulte;
    Configure_inicial;
    recomece := false;

  end;

end;

procedure TfrmRastreamento.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CaFree;
end;

procedure TfrmRastreamento.FormCreate(Sender: TObject);
// var
// OBJguarde: TObjDoc;
begin
  ExcelApplication1 := TExcelApplication.Create(self);

  pgLink.Visible := false;
  // pgVenda.Visible := false;

  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroFiscal.Create(Application);
  LockWindowUpdate(0);

  oencapsulaVendas := TRastreaLoteVenda.Create(self, ofrmFiltro,
    frmRastreamento, ofrmFiltro.dtData1, ofrmFiltro.dtData2, edFazenda);

  // FrmAcBr_NF : TFrmAcBr_NF;

  { oEncapsulaFiscais := TNFiscais_Novo.Create(self, ofrmFiltro, FrmFiscal_Novo,
    ofrmFiltro.dtData1, ofrmFiltro.dtData2, ofrmFiltro.cbPesquiseAvancado,
    FrmFiscal_Novo.rgSelecao, FrmFiscal_Novo.edFazenda, FrmFiscal_Novo.EdCFOP);

    oEncapsulaFiscais.ACBrNFe1 := ACBrNFe1;
  }
  with oencapsulaVendas.oPesquisa do
  begin
    Top := ofrmFiltro.Panel1.Top + ofrmFiltro.Panel1.Height + 1;
    Width := ofrmFiltro.Width - 2;
    Height := ofrmFiltro.Height - Top - 2;
  end;

  ofrmFiltro.sbMonta.OnClick := oencapsulaVendas.spMontaClick;
  ofrmFiltro.sbLimpaFiltro.OnClick := oencapsulaVendas.sbLimpaFiltroClick;

  recomece := true;
  // EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  // EditeItens := TArmeEdicao.Create(self, DBGItens);

  with oencapsulaVendas.oVenda do
  begin
    DBGrid := DBGVenda;
    // sbTotal := sbMestre;
  end;

  with oencapsulaVendas.oLot_Venda do
  begin
    DBGrid := dbgLot_Venda;
    sbTotal := sbLigados;
  end;

  with oencapsulaVendas.oLoteDisp do
  begin
    DBGrid := DBGLoteDisp;
    sbTotal := sbDisponivel;
  end;
  dmadofinan.AtualQuery('CATPROD');

  inherited;

end;

procedure TfrmRastreamento.FormDestroy(Sender: TObject);
begin
  ExcelApplication1.Destroy;
end;

procedure TfrmRastreamento.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmRastreamento.ToolButton18Click(Sender: TObject);
begin
  oencapsulaVendas.LoteDisp_to_Lot_Venda;
end;

procedure TfrmRastreamento.acDisponibilidadeExecute(Sender: TObject);
begin
  oencapsulaVendas.MosTreDisponivel;
end;

procedure TfrmRastreamento.ExcelExecute(Sender: TObject);
begin
  ExcelMestreDetalhe;
end;

procedure TfrmRastreamento.ExcelMestreDetalhe;
var
  oExcel: TExcel_MstDetalhe;
  BMark, BMarkDet: TBytes;
  olist: TStrings;
begin
  //
  olist := TStringList.Create;
  olist.Add('SAFRA');
  olist.Add('CONT');
  olist.Add('DATA');

  BMark := DBGVenda.DataSource.DataSet.GetBookmark();
  // BMarkDet := oEncapsulaVendas..DataSource.DataSet.GetBookmark();
  DBGVenda.DataSource.DataSet.DisableControls;
  dbgLot_Venda.DataSource.DataSet.DisableControls;
  DBGLoteDisp.DataSource.DataSet.DisableControls;

  // DBGVenda
  oExcel := TExcel_MstDetalhe.Create(DBGVenda, dbgLot_Venda);

  oExcel.MestreDetalheModeloPastas('Mestre/Detahe', 'Periodo', SaveDialog1,
    ExcelApplication1, olist, false);

  DBGVenda.DataSource.DataSet.GotoBookMark(BMark);
  oencapsulaVendas.dsVenda.DataSet.EnableControls;
  // dbgLot_venda.DataSource.DataSet.GotoBookMark(BMarkDet);
  dbgLot_Venda.DataSource.DataSet.EnableControls;
  DBGLoteDisp.DataSource.DataSet.EnableControls;

  oExcel.Destroy;

end;

procedure TfrmRastreamento.ExcelUpdate(Sender: TObject);
begin
  // oencapsulaVendas
end;

end.
