unit fFiscal_Novo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  stdctrls, ComCtrls, Grids, DBGrids, Db, Buttons, ExtCtrls, ADODB,
  Funcoes_Edite,
  DBCtrls, ufuncoes, ActnList, DBActns, ImgList, dbedit1, Menus, ToolWin,
  funcoes_hist,
  Mask, NumEdit, funcoes_obj, funcoes_prev,
  funcoes_NovoSelecao, fPadraoOk, funcoes_imprime, funcoes_server,
  funcoes_conversao, System.Actions, ntableado, eventos_NF_Novo,
  ffiltroFiscal,    ACBrNFE, pcnConversao, AcBrUtil, TypInfo, ACBrDFeUtil,
  IniFiles, JSon, funcoes_uti, ffirmas, ACBrBase, ACBrDFe, System.ImageList;
// , uFormPad;

type

  TFrmFiscal_Novo = class(TForm)
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    pgGeral: TPageControl;
    GbMestre: TGroupBox;
    DBGMestre: TDBGrid;
    DBCBOrigem: TDBComboBox;
    DBCBDestino: TDBComboBox;
    PnEditar: TPanel;
    tsItens: TTabSheet;
    DBGItens: TDBGrid;
    DBCBProdutos: TDBComboBox;
    ToolButton14: TToolButton;
    DBCBTipo: TDBComboBox;
    DBCBCodigoFiscal: TDBComboBox;
    DBCBSdoContratos: TDBComboBox;
    QrSaldo: TADODataSet;
    QrEncontreFirma: TADODataSet;
    dsdados: TDataSource;
    ActionList1: TActionList;
    Sair: TDataSetInsert;
    Consulta: TDataSetInsert;
    Imprime: TDataSetInsert;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ImageList1: TImageList;
    Panel1: TPanel;
    lbPeriodo: TLabel;
    OpenDialog1: TOpenDialog;
    rgSelecao: TRadioGroup;
    pgLink: TPageControl;
    tsDisponiveis: TTabSheet;
    tsLigados: TTabSheet;
    dbLink: TDBGrid;
    ToolButton1: TToolButton;
    ToolButton15: TToolButton;
    ToolButton16: TToolButton;
    Disp_NFe: TDataSetInsert;
    sbLigados: TStatusBar;
    edFazenda: TEdit;
    DBDisponivel: TDBGrid;
    sbDisponivel: TStatusBar;
    pgVenda: TPageControl;
    tsDisponivelVenda: TTabSheet;
    DBDispVenda: TDBGrid;
    sbDispVenda: TStatusBar;
    tsLigadosVenda: TTabSheet;
    DBLinkVenda: TDBGrid;
    sbLigadosVenda: TStatusBar;
    sbNFiscal: TStatusBar;
    Disp_Vendas: TDataSetInsert;
    ToolButton17: TToolButton;
    ToolButton18: TToolButton;
    EdCFOP: TEdit;
    Label1: TLabel;
    lbFazenda: TLabel;
    ToolButton19: TToolButton;
    ToolButton20: TToolButton;
    acDisponibilidade: TDataSetInsert;
    rgFiltroCritica: TRadioGroup;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);

    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure ConsultarExecute(Sender: TObject);
    procedure SairExecute(Sender: TObject);

    procedure SairUpdate(Sender: TObject);
    procedure ConsultarUpdate(Sender: TObject);

    procedure DBCBOrigemEnter(Sender: TObject);

    procedure DBCBDestinoEnter(Sender: TObject);
    procedure DBGMestreKeyPress(Sender: TObject; var Key: Char);
    procedure tsMestreEnter(Sender: TObject);
    procedure tsMestreExit(Sender: TObject);
    procedure tsItensEnter(Sender: TObject);
    procedure tsItensExit(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure rgSelecaoClick(Sender: TObject);
    procedure Disp_NFeExecute(Sender: TObject);
    procedure DBGItensEnter(Sender: TObject);
    procedure dbLinkExit(Sender: TObject);
    procedure dbLinkEnter(Sender: TObject);
    procedure Disp_NFeUpdate(Sender: TObject);
    procedure DBDisponivelEnter(Sender: TObject);
    procedure Disp_VendasUpdate(Sender: TObject);
    procedure Disp_VendasExecute(Sender: TObject);
    procedure DBLinkVendaEnter(Sender: TObject);
    procedure DBLinkVendaExit(Sender: TObject);
    procedure EdCFOPExit(Sender: TObject);
    procedure edFazendaExit(Sender: TObject);
    procedure acDisponibilidadeUpdate(Sender: TObject);
    procedure acDisponibilidadeExecute(Sender: TObject);
    procedure rgFiltroCriticaClick(Sender: TObject);

  private
    { Private declarations }

    oListaAprop: TStrings;
    // procedure MonteEdits;



    procedure Configure_Inicial;


    // procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    // procedure Change_AtualTotal(Sender: TField);

    // procedure Valide_RangeDetalhe(Sender: TField);
    procedure tblCodigoFiscalSetText(Sender: TField; const Text: String);
    procedure tblContratoSetText(Sender: TField; const Text: String);
    procedure tblDestinoSetText(Sender: TField; const Text: String);
    procedure tblOrigemSetText(Sender: TField; const Text: String);

    procedure tblSdoCOntratoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure Mst_DataExit(Sender: TObject);

    procedure Valide_TipoMov(Sender: TField);

    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    // procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Change_AtualTotal(Sender: TField);



    // procedure DBcbModelo2Change(Sender: TObject);

    procedure tblItensProdSetText(Sender: TField; const Text: String);

    procedure DocumentoEnter(Sender: TObject);
    procedure DocumentoValide(Sender: TField);

    // procedure DBCBSdoContratoEnter(Sender: TObject);
    procedure QuantValide(Sender: TField);

  public
    EditeDados, EditeMestre, EditeItens: TArmeEdicao;
    oList: TCheckList_edite;
    Recomece: Boolean;
    oEncapsulaFiscais: TNFiscais_Novo;
    ofrmFiltro: TfrmFiltroFiscal;
    oacbrnf: TACBrNFe;
    frmFirma: TfrmFirmas;
    //ACBrNFe1 :TacbrNfe;
    // procedure sbCarregarNFeXML;
    // oEncapsulaFiscais.AdoNFiscal,AdoItens :TadoDataSet;

    { Public declarations }
  end;

Function ProxDocFisc(temissor: string): string;

// número dos campos pela ordem que aparece no dbgrid ( definido no Filtro pra q as somas antecipdas tenham efeito )
const
  // mestre
  CODIGOF_mst = 0;
  TP_EMISSOR_mst = 1;
  DATA_EMI_mst = 2;
  DATA_mst = 3;
  E_ORIG_mst = 4;
  FORN_CLI_mst = 5;
  DOC_mst = 6;
  VALOR_mst = 7;
  TIPO_mst = 8;
  SELO_mst = 9;

  PROD_Iten = 0;
  CONT_Iten = 1;
  QUANT_Iten = 2;
  VALOR_Iten = 3;
  VUNIT_Iten = 4;
  TIPO_Iten = 5;
  SELO_Iten = 6;

  NPAD_CLI = '11110';

{$U+}

var
  FrmFiscal_Novo: TFrmFiscal_Novo;

implementation

uses u_dmadofinan; // ffiltrofinan,
{$R *.DFM}

procedure TFrmFiscal_Novo.FormCreate(Sender: TObject);
var
  OBJguarde: TObjDoc;
begin

  pgLink.Visible := false;
  pgVenda.Visible := false;


  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroFiscal.Create(Application);
  LockWindowUpdate(0);


  // FrmAcBr_NF : TFrmAcBr_NF;

  oEncapsulaFiscais := TNFiscais_Novo.Create(self, ofrmFiltro, FrmFiscal_Novo,
    ofrmFiltro.dtData1, ofrmFiltro.dtData2, ofrmFiltro.cbPesquiseAvancado,
    FrmFiscal_Novo.rgSelecao, FrmFiscal_Novo.rgFiltroCritica, FrmFiscal_Novo.edFazenda, FrmFiscal_Novo.EdCFOP);

   //ACBrNFe1 :=

  oEncapsulaFiscais.ACBrNFe1 := TacbrNfe.Create(self);//;ACBrNFe1;

  with oEncapsulaFiscais.oPesquisa do
  begin
    Top := ofrmFiltro.Panel1.Top + ofrmFiltro.Panel1.Height + 1;
    Width := ofrmFiltro.Width - 2;
    Height := ofrmFiltro.Height - Top - 2;
  end;

  ofrmFiltro.sbMonta.OnClick := oEncapsulaFiscais.spMontaClick;
  ofrmFiltro.sbLimpaFiltro.OnClick := oEncapsulaFiscais.sbLimpaFiltroClick;

  Recomece := true;
  // EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  // EditeItens := TArmeEdicao.Create(self, DBGItens);

  with oEncapsulaFiscais.oMestre do
  begin
    DBGrid := DBGMestre;
    // sbTotal := sbMestre;
  end;

  with oEncapsulaFiscais.oItens do
  begin
    DBGrid := DBGItens;
    // sbTotal := sbItens;
  end;

  with oEncapsulaFiscais.oLoteDisp do
  begin
    DBGrid := DBDisponivel;
    sbTotal := sbDisponivel;
  end;

  with oEncapsulaFiscais.oNfeLote do
  begin
    DBGrid := dbLink;
    sbTotal := sbLigados;
  end;

  with oEncapsulaFiscais.oVendaDisp do
  begin
    DBGrid := DBDispVenda;
    sbTotal := sbDispVenda;
  end;

  with oEncapsulaFiscais.oVendaPoDisp do
  begin
    DBGrid := DBDispVenda;
    sbTotal := sbDispVenda;
  end;



  with oEncapsulaFiscais.oNfeVenda do
  begin
    DBGrid := DBLinkVenda;
    sbTotal := sbLigadosVenda;
  end;

  dmadofinan.AtualQuery('CATPROD');

  { with DBCBOrigem do
    begin
    Items.clear;
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsMestre;
    DataField := 'E_ORIG';
    CharCase := ecuppercase;
    onEnter := DBCBOrigemEnter;
    Field.onSetText := tblOrigemSetText;
    end;

    With DBCBDestino do
    begin
    Items.clear;
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsMestre;
    DataField := 'FORN_CLI';
    CharCase := ecuppercase;
    onEnter := DBCBDestinoEnter;
    Field.onSetText := tblDestinoSetText;
    end;

    With DBCBCodigoFiscal do
    begin
    Items.clear;
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsMestre;
    DataField := 'CODIGOF';
    CharCase := ecuppercase;
    // onChange := ChangeCodigoFiscal;
    Field.onSetText := tblCodigoFiscalSetText;
    end;

    dmadofinan.AtualQuery('CODFISC');

    dmadofinan.QrCodFisc.First;

    with dmadofinan.QrCodFisc do
    begin
    DBCBCodigoFiscal.clear;
    while not eof do
    begin
    OBJguarde := TObjDoc.Create;
    OBJguarde.tdoc := fieldbyName('COD').asString;
    DBCBCodigoFiscal.Items.AddObject(fieldbyName('COD').asString + ' ' +
    fieldbyName(esc').asString, OBJguarde);
    next;
    end;
    // Active := false;
    end;

    with DBCBProdutos do
    begin
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsItens;
    DataField := 'cPROD';
    CharCase := ecuppercase;
    Field.onSetText := tblItensProdSetText;

    end;

    with DBCBSdoContratos do
    begin
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsItens;
    DataField := 'CONT';
    CharCase := ecuppercase;
    Field.onSetText := tblContratoSetText;
    onEnter := DBCBSdoContratoEnter;
    Field.onGetText := tblSdoCOntratoGetText;
    end;

    dmadofinan.AtualQuery('CATPROD');

    dmadofinan.QrCatProd.First;

    // preenche Produtos
    with dmadofinan.QrCatProd do
    begin
    First;
    DBCBProdutos.Items.clear;
    while not eof do
    begin
    OBJguarde := TObjDoc.Create;
    OBJguarde.tdoc := fieldbyName('ST_FISC').asString;
    DBCBProdutos.Items.AddObject(fieldbyName(ESC').asString, OBJguarde);
    next;
    end;
    // Active := false;
    end;

    with DBCBTipo do
    begin
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsMestre;
    DataField := 'TP_EMISSOR';
    CharCase := ecuppercase;
    end;


    // preenche Depósitos

    DBCBTipo.Items.clear;
    DBCBTipo.Items.Add('DESTINO');
    DBCBTipo.Items.Add('ORIGEM ');
    // dbcbTipo.Items.Add('ORIGEM ');
  }
  inherited;
end;

procedure TFrmFiscal_Novo.FormDestroy(Sender: TObject);
var
  i: integer;
begin

  //EditeMestre.Free;
  //EditeItens.Free;

  oEncapsulaFiscais.Destroy;
  ofrmFiltro.Destroy;

  inherited;

end;

// criar uma procedure separada que controle pelo filtro
procedure TFrmFiscal_Novo.FormActivate(Sender: TObject);
var
  i: integer;

begin

  if Recomece = true then
  begin
    self.pgGeral.Visible := false;
    oEncapsulaFiscais.Lerconfiguracao;
    oEncapsulaFiscais.CarregarNFeXML;
    oEncapsulaFiscais.Consulte;
    Configure_Inicial;
    self.pgGeral.Visible := true;
    Recomece := false;

  end;

end;

{ procedure TFrmFiscal_Novo.MonteEdits;
  begin

  with EditeMestre do
  begin
  clear;
  Add('');
  Cabecalho[Count - 1, 0] := DBGMestre.Columns[CODIGOF_mst].Title.caption;
  OEdite[Count - 1, 0] := DBCBCodigoFiscal;
  Add('');

  Cabecalho[Count - 1, 0] := DBGMestre.Columns[TP_EMISSOR_mst].Title.caption;
  OEdite[Count - 1, 0] := DBCBTipo;

  Cabecalho[Count - 1, 1] := DBGMestre.Columns[DATA_EMI_mst].Title.caption;
  OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[DATA_EMI_mst]);

  Cabecalho[Count - 1, 2] := DBGMestre.Columns[DATA_mst].Title.caption;
  OEdite[Count - 1, 2] := CrieDBEDit(DBGMestre.Columns[DATA_mst]);

  Add('');
  Cabecalho[Count - 1, 0] := DBGMestre.Columns[E_ORIG_mst].Title.caption;
  OEdite[Count - 1, 0] := DBCBOrigem;

  Cabecalho[Count - 1, 1] := DBGMestre.Columns[FORN_CLI_mst].Title.caption;
  OEdite[Count - 1, 1] := DBCBDestino;

  Add('');
  Cabecalho[Count - 1, 0] := DBGMestre.Columns[DOC_mst].Title.caption;
  OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[DOC_mst]);
  (OEdite[Count - 1, 0] as TDBEdit).onEnter := DocumentoEnter;
  (OEdite[Count - 1, 0] as TDBEdit).Field.OnValidate := DocumentoValide;
  (OEdite[Count - 1, 0] as TDBEdit).Field.Alignment := taRightJustify;

  end;

  with EditeItens do
  begin
  clear;
  Add('');

  Cabecalho[Count - 1, 0] := DBGItens.Columns[PROD_Iten].Title.caption;
  OEdite[Count - 1, 0] := DBCBProdutos;

  Cabecalho[Count - 1, 1] := DBGItens.Columns[CONT_Iten].Title.caption;
  OEdite[Count - 1, 1] := DBCBSdoContratos;

  Add('');
  Cabecalho[Count - 1, 0] := DBGItens.Columns[QUANT_Iten].Title.caption;
  OEdite[Count - 1, 0] := CrieDBEDit(DBGItens.Columns[QUANT_Iten]);
  OEdite[Count - 1, 0].Width := OEdite[Count - 1, 0].Width + 16;
  with OEdite[Count - 1, 0] as TDBEdit do
  begin
  Field.OnValidate := QuantValide;
  Field.onSetText := SetEdit_AtualTotal;
  Field.onChange := Change_AtualTotal;
  end;

  Cabecalho[Count - 1, 1] := DBGItens.Columns[VALOR_Iten].Title.caption;
  OEdite[Count - 1, 1] := CrieDBEDit(DBGItens.Columns[VALOR_Iten]);
  OEdite[Count - 1, 1].Width := OEdite[Count - 1, 1].Width + 16;
  with OEdite[Count - 1, 1] as TDBEdit do
  begin
  Field.onSetText := SetEdit_AtualTotal;
  Field.onChange := Change_AtualTotal;
  end;

  end;

  EditeMestre.ArmeEdicao;
  EditeItens.ArmeEdicao;

  end;
}

// Navegação entre browses

procedure TFrmFiscal_Novo.FormClose(Sender: TObject; var Action: TCloseAction);
var
  i: integer;
begin
 // if (oEncapsulaFiscais <> nil) and (oEncapsulaFiscais.FFormDisponivel <> nil) then
 // oEncapsulaFiscais.FFormDisponivel.Close;
  if (dsdados <> nil) and not(dsdados.DataSet.state in [dsBrowse]) then
    abort;
  if (ofrmFiltro <> nil) then
    ofrmFiltro.Close;
  //if oEncapsulafiscai then


  Action := caFree;
end;

procedure TFrmFiscal_Novo.SairExecute(Sender: TObject);
begin

  Close;
end;

procedure TFrmFiscal_Novo.SairUpdate(Sender: TObject);
begin

  if dsdados.DataSet <> nil then
  begin
    if (dsdados.DataSet.state in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;


// const
// TIPOPRODFISCAL = 8;

procedure TFrmFiscal_Novo.Configure_Inicial;
begin
  pgGeral.Visible := false;
  with oEncapsulaFiscais do
  begin
    // MonteGrids;
    rgFiltroCritica.Visible := false;
    oMestre.DBGrid.DataSource := dsMestre;
    oMestre.sbTotal := sbNFiscal;
    oItens.DBGrid.DataSource := dsItens;

    DBGMestre.DataSource := dsMestre;
    DBGItens.DataSource := dsItens;

    dsdados := dsMestre;

    oMestre.ConfigureDBGrid;

    oItens.ConfigureDBGrid;

    with DBGMestre do
    begin

      Left := ((DBGMestre.parent.Width - Width) div 2) - 1;
    end;

    with DBGItens do
    begin

      Left := ((DBGItens.parent.Width - Width) div 2) - 1;
    end;

    pgLink.Visible := false;
    pgVenda.Visible := false;
    if (rgSelecao.ItemIndex = 1) then
    begin
      pgLink.Visible := true;
      oLoteDisp.DBGrid.Visible := true;
      oNfeLote.DBGrid.Visible := true;
      oItens.oTable.AfterScroll := FiltrosNFeDisp;
      rgFiltroCritica.Visible := true;
    end
    else if (rgSelecao.ItemIndex = 2) then
    begin
      pgVenda.Visible := true;
      oVendaPoDisp.DBGrid.Visible := false;
      oVendaDisp.DBGrid.Visible := true;
      oNfeVenda.DBGrid.Visible := true;

      oItens.oTable.AfterScroll := FiltrosVendaDisp;
       rgFiltroCritica.Visible := false;
    end
    else if (rgSelecao.ItemIndex = 3) then
    begin
      pgVenda.Visible := true;
      oVendaDisp.DBGrid.Visible := false;
      oVendaPoDisp.DBGrid.Visible := true;
      oNfeVenda.DBGrid.Visible := true;
      oItens.oTable.AfterScroll := FiltrosVendaPoDisp;
       rgFiltroCritica.Visible := false;
    end
    else
    begin
       rgFiltroCritica.Visible := false;
      pgLink.Visible := false;
      pgVenda.Visible := false;
      oItens.oTable.AfterScroll := nil;
      oLoteDisp.DBGrid.Visible := false;
      oNfeLote.DBGrid.Visible := false;
    end;

    oLoteDisp.DBGrid.DataSource := dsLoteDisp;
    oLoteDisp.ConfigureDBGrid;

    oNfeLote.DBGrid.DataSource := dsNFeLote;
    oNfeLote.ConfigureDBGrid;

    oVendaDisp.DBGrid.DataSource := dsVendaDisp;
    oVendaDisp.ConfigureDBGrid;

    oVendaDisp.DBGrid.Columns[2].Title.Alignment := taLeftJustify;
    // oVendaDisp.DBGrid.Columns[2].Width :=
    // oVendaDisp.Campos.tamanho[2] * 6);
    oVendaDisp.DBGrid.Columns[2].Alignment := taLeftJustify;


    oVendaPoDisp.DBGrid.DataSource := dsVendaPoDisp;
    oVendaPoDisp.ConfigureDBGrid;

    oVendaPoDisp.DBGrid.Columns[2].Title.Alignment := taLeftJustify;
    // oVendaDisp.DBGrid.Columns[2].Width :=
    // oVendaDisp.Campos.tamanho[2] * 6);
    oVendaPoDisp.DBGrid.Columns[2].Alignment := taLeftJustify;





    oNfeVenda.DBGrid.DataSource := dsNFeVenda;
    oNfeVenda.ConfigureDBGrid;

    oMestre.oTable.First;
    oMestre.DBGrid.Refresh;
    oItens.DBGrid.Refresh;

    oMestre.ColocaTotal;
    oItens.ColocaTotal;

  end;

  { MonteEdits;

    with EditeMestre do
    begin
    EPanel.parent := PnEditar.parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;
    with EditeItens do
    begin
    EPanel.parent := PnEditar.parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    Recomece := false;
  }
  pgGeral.Visible := true;
  lbPeriodo.caption := 'Periodo:' + oEncapsulaFiscais.Periodo;

  oEncapsulaFiscais.oMestre.DBGrid.SetFocus;

end;

procedure TFrmFiscal_Novo.ConsultarExecute(Sender: TObject);
var
  result: integer;
begin
  if not(dsdados.DataSet.state in [dsBrowse]) then
    exit;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;

  if (dsdados <> nil) and not(dsdados.DataSet.state in [dsBrowse]) then
    exit;
  result := ofrmFiltro.ShowModal;
  if (result = mrOk) then
  begin
    oEncapsulaFiscais.CarregarNFeXML;
    oEncapsulaFiscais.Consulte;
    Configure_Inicial;
  end;

end;

procedure TFrmFiscal_Novo.ConsultarUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFiscal_Novo.Mst_DataExit(Sender: TObject);
begin

end;

{ procedure TFrmFiscal.ComboBoxValideConta(Sender: TField);
  begin
  with Sender as TStringField do
  begin
  if (DbComboConta.Items.IndexOf(Text) = - 1) and (copy(text,1,1) <> '*') then
  raise EInvalidOp.CreateFmt('campo Invalido',[]) ;
  end;

  end;
}

procedure TFrmFiscal_Novo.SetEdit_AtualTotal(Sender: TField;
  const Text: String);
var
  tvalor: double;
  tnomecampo: string;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;

  with Sender as TBCDField do
  begin
    tnomecampo := FieldName;
    IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, tnomecampo, value,
      false, false);
    IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, tnomecampo, tvalor,
      true, false);
    try
      value := tvalor;
    except
      IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, tnomecampo, value,
        true, false);
      IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, tnomecampo, tvalor,
        false, false);
    end;
  end;
end;

procedure TFrmFiscal_Novo.acDisponibilidadeExecute(Sender: TObject);
begin
//
oEncapsulaFiscais.Mostre_Disponivel;
end;

procedure TFrmFiscal_Novo.acDisponibilidadeUpdate(Sender: TObject);
begin
//
(Sender as TAction).enabled := true;


end;

procedure TFrmFiscal_Novo.Change_AtualTotal(Sender: TField);
var
  tvalor: double;
begin
  with Sender as TField do
  begin
    with oEncapsulaFiscais.oItens do
      if (Campos.IndexOf(FieldName) <> -1) and
        Campos.Soma[Campos.IndexOf(FieldName)] then
        ColocaTotal;
  end;

end;

procedure TFrmFiscal_Novo.tblItensProdSetText(Sender: TField;
  const Text: String);
begin
  if DBCBProdutos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBProdutos.Items.Objects[DBCBProdutos.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_Novo.tblCodigoFiscalSetText(Sender: TField;
  const Text: String);
begin
  if DBCBCodigoFiscal.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBCodigoFiscal.Items.Objects
      [DBCBCodigoFiscal.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_Novo.tblDestinoSetText(Sender: TField; const Text: String);
begin
  if DBCBDestino.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBDestino.Items.Objects[DBCBDestino.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_Novo.tblOrigemSetText(Sender: TField; const Text: String);
begin
  if DBCBOrigem.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBOrigem.Items.Objects[DBCBOrigem.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_Novo.DocumentoEnter(Sender: TObject);
var
  i: integer;
  temissor: string;
  tdoc: string;
begin
  if (oEncapsulaFiscais.oMestre.oTable.fieldbyName('TP_EMISSOR').isnull) then
  begin
    showMessage('Defina Primeiro se a Emissão  é da Origem ou do Destino');
    DBCBTipo.SetFocus;
    exit;
  end;
  if (oEncapsulaFiscais.oMestre.oTable.fieldbyName('TP_EMISSOR').asString = 'D')
  then
    temissor := oEncapsulaFiscais.oMestre.oTable.fieldbyName
      ('FORN_CLI').asString
  else
    temissor := oEncapsulaFiscais.oMestre.oTable.fieldbyName('E_ORIG').asString;

  if (oEncapsulaFiscais.oMestre.oTable.fieldbyName('DOC').asString = '') or
    (oEncapsulaFiscais.oMestre.oTable.fieldbyName('DOC').isnull) then
  begin
    if not(oEncapsulaFiscais.oMestre.oTable.state in [dsEdit, dsInsert]) then
      exit;
    tdoc := ProxDocFisc(temissor);
    if tdoc <> '' then
    begin
      oEncapsulaFiscais.oMestre.oTable.fieldbyName('DOC').asString :=
        inttostr(strtoint(trim(tdoc)) + 1);
    end;
  end;
end;

procedure TFrmFiscal_Novo.DocumentoValide(Sender: TField);
  function VerifiqueDocFiscal(temissor, tdoc: string; tdata_emi: TDateTime;
    regAnt: LongInt): Boolean;
  var
    adoFiscal: TADODataSet;
  begin
    result := false;
    adoFiscal := TADODataSet.Create(self);
    adoFiscal := DevolveQuery('SELECT ID FROM NFISCAL WHERE ' + ' (EMISSOR = '''
      + temissor + ''') AND ' + ' (DOC = ''' + tdoc + ''') AND ' +
      ' (DATA_EMI = CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata_emi) +
      ''') ) ', dmadofinan.PATH_ESCRITOR, '', adoFiscal);

    with adoFiscal do
    begin
      if RecordCount > 0 then
      BEGIN
        if (recno = fieldbyName('ID').asInteger) then
          result := false
        else
          result := true;
      END;
    end;

  end;

var
  temissor: string;
  tdoc: string;
begin
  if (oEncapsulaFiscais.oMestre.oTable.fieldbyName('TP_EMISSOR').isnull) then
  begin
    showMessage('Defina Primeiro se a Emissão  é da Origem ou do Destino');
    DBCBTipo.SetFocus;
    exit;
  end;
  if (oEncapsulaFiscais.oMestre.oTable.fieldbyName('TP_EMISSOR').asString = 'D')
  then
    temissor := oEncapsulaFiscais.oMestre.oTable.fieldbyName
      ('FORN_CLI').asString
  else
    temissor := oEncapsulaFiscais.oMestre.oTable.fieldbyName('E_ORIG').asString;
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if VerifiqueDocFiscal(temissor, Text,
      oEncapsulaFiscais.oMestre.oTable.fieldbyName('DATA_EMI').asDateTime,
      (DataSet as TADODataSet).fieldbyName('ID').asInteger)

    then
      raise ERangeError.CreateFmt('Nota Já Lancada', []);
  end;
end;

procedure TFrmFiscal_Novo.EdCFOPExit(Sender: TObject);
begin
  //
  oEncapsulaFiscais.SelecaoIndex(rgSelecao.ItemIndex, edFazenda.Text,
    (Sender as TEdit).Text,rgFiltroCritica.ItemIndex);
end;

procedure TFrmFiscal_Novo.edFazendaExit(Sender: TObject);
begin
  oEncapsulaFiscais.SelecaoIndex(rgSelecao.ItemIndex, (Sender as TEdit).Text,
    EdCFOP.Text,rgFiltroCritica.ItemIndex);
end;

Function ProxDocFisc(temissor: string): string;

begin
  result := '';
  if copy(temissor, 1, 4) <> '    ' then
    exit;
  dmadofinan.AtualQuery('LIVRO');
  with dmadofinan.QrLivro do
  begin
    Filter := 'COD = ''' + copy(temissor, 5, 2) + '''';
    Filtered := true;
    // FieldbyName('COD').asString := copy(temissor,5,2);
    if RecordCount > 0 then
      result := fieldbyName('ULTDOC').asString;
    Filtered := false;
  end;
end;

{



}

procedure TFrmFiscal_Novo.DBCBOrigemEnter(Sender: TObject);
var
  OBJguarde: TObjDoc;
  tcodfisc, tcod, tdesc: string;
  tvet, tvettodos: TStrings;
  i: integer;
  tsort: string;
begin
  tvettodos := TStringList.Create;
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) and (Items.Objects[0] <> nil) and
      (oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF')
      .asString = TObjDoc(Items.Objects[0]).tnum) then
      exit
    else
      Items.clear;
    tcodfisc := oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF')
      .asString;

    if (tcodfisc = '122') or (copy(tcodfisc, 1, 1) = '5') then
    begin
      dmadofinan.AtualQuery('LIVRO');
      with dmadofinan.QrLivro do
      begin
        tsort := dmadofinan.QrLivro.Sort;
        dmadofinan.QrLivro.Sort := 'COD';
        First;

        while not eof do
        begin
          tcod := fieldbyName('COD').asString;
          tdesc := '';
          tvettodos.clear;
          while (tcod = fieldbyName('COD').asString) and (not eof) do
          begin
            if (fieldbyName('TIPO').asString = '') or fieldbyName('TIPO').isnull
            then
              tdesc := fieldbyName('DESCRI').asString
            else if (fieldbyName('TIPO').asString = 'E') then
            begin
              tvet := Descomprime(trim(fieldbyName('CENTROS').asString));
              for i := 0 to tvet.Count - 1 do
              begin
                if Length(tvet[i]) > 2 then
                  tvettodos.Add
                    (complete(inttostr(strtoint(copy(tvet[i], 1, 2))), 2))
                else
                  tvettodos.Add(complete(inttostr(strtoint(tvet[i])), 2));
              end;
              tvet.Free;
            end;
            next;
          end;
          if tvettodos.Count > 0 then
            for i := 0 to tvettodos.Count - 1 do
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tcodfisc;
              OBJguarde.tdoc := '    ' + tcod + tvettodos[i];
              Items.AddObject(tdesc + OBJguarde.tdoc, OBJguarde);
            end
          else
          begin
            if tdesc <> '' then
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tcodfisc;
              OBJguarde.tdoc := '    ' + tcod + '  ';
              Items.AddObject(tdesc + OBJguarde.tdoc, OBJguarde);
            end;
          end;
        end;
        dmadofinan.QrLivro.Sort := tsort;
        // Active := false;
      end;
    end
    else
    // if (tcodfisc = '122') or (copy(tcodfisc,1,1) = '5') then
    begin
      dmadofinan.AtualQuery('PLACON');
      with dmadofinan.QrPesqDesc2 do
      begin
        Filter := 'NUMCONTA = ''' + NPAD_CLI + '''';
        Filtered := true;
        while not eof and (copy(fieldbyName('NUMCONTA').asString, 1, 5)
          = NPAD_CLI) do
        begin
          if copy(fieldbyName('NUMCONTA').asString, 6, 3) = '000' then
          begin
            next;
            continue;
          end;
          OBJguarde := TObjDoc.Create;
          OBJguarde.tnum := tcodfisc;
          OBJguarde.tdoc := fieldbyName('NUMCONTA').asString;
          Items.AddObject(fieldbyName('NUMCONTA').asString + ' - ' +
            fieldbyName('DESCRICAO').asString, OBJguarde);
          next;
        end;
        Filtered := false;

      end;
    end;

  end;
  tvettodos.Free;
end;

procedure TFrmFiscal_Novo.DBCBDestinoEnter(Sender: TObject);
var
  OBJguarde: TObjDoc;
  tcodfisc, tcod, tdesc: string;
  tvet, tvettodos: TStrings;
  i: integer;
  tsort: string;
begin
  tvettodos := TStringList.Create;
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) and (Items.Objects[0] <> nil) and
      (oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF')
      .asString = TObjDoc(Items.Objects[0]).tnum) then
      exit
    else
      Items.clear;
    tcodfisc := oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF')
      .asString;

    if ((tcodfisc = '122') or (copy(tcodfisc, 1, 1) <> '5')) then
    begin
      dmadofinan.AtualQuery('LIVRO');
      with dmadofinan.QrLivro do
      begin
        tsort := Sort;
        Sort := 'COD';
        First;

        while not eof do
        begin
          tcod := fieldbyName('COD').asString;
          tdesc := '';
          tvettodos.clear;
          while (tcod = fieldbyName('COD').asString) and (not eof) do
          begin
            if (fieldbyName('TIPO').asString = '') or fieldbyName('TIPO').isnull
            then
              tdesc := fieldbyName('DESCRI').asString
            else if (fieldbyName('TIPO').asString = 'E') then
            begin
              tvet := Descomprime(trim(fieldbyName('CENTROS').asString));
              for i := 0 to tvet.Count - 1 do
              begin
                if Length(tvet[i]) > 2 then
                  tvettodos.Add(inttostr(strtoint(copy(tvet[i], 1, 2))))
                else
                  tvettodos.Add(inttostr(strtoint(tvet[i])));
              end;
              tvet.Free;
            end;
            next;
          end;
          if tvettodos.Count > 0 then
            for i := 0 to tvettodos.Count - 1 do
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tcodfisc;
              OBJguarde.tdoc := '    ' + tcod + tvettodos[i];
              Items.AddObject(tdesc + OBJguarde.tdoc, OBJguarde);
            end
          else
          begin
            if tdesc <> '' then
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tcodfisc;
              OBJguarde.tdoc := '    ' + tcod + '  ';
              Items.AddObject(tdesc + OBJguarde.tdoc, OBJguarde);
            end;
          end;
        end;
        Sort := tsort;
      end;
    end
    else
    // if (tcodfisc = '122') or (copy(tcodfisc,1,1) = '5') then
    begin
      dmadofinan.AtualQuery('FIRMA');
      with dmadofinan.qrFirmas do
      begin
        First;
        while not eof do
        begin
          OBJguarde := TObjDoc.Create;
          OBJguarde.tnum := tcodfisc;
          OBJguarde.tdoc := fieldbyName('CONTABIL').asString;
          Items.AddObject(fieldbyName('CONTABIL').asString + ' - ' +
            fieldbyName('DESCRI').asString, OBJguarde);
          next;
        end;
        // Active := false;
      end;
    end;

  end;
  tvettodos.Free;

end;

procedure TFrmFiscal_Novo.Valide_TipoMov(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBTipo.ItemIndex = -1) then
      raise ERangeError.CreateFmt('Tipo Invalido', []);
  end;
end;

/// / NAVEGAÇÃO

procedure TFrmFiscal_Novo.DBGItensEnter(Sender: TObject);
begin

  dsdados := oEncapsulaFiscais.dsItens;

end;

procedure TFrmFiscal_Novo.DBGMestreEnter(Sender: TObject);
begin
  if (dsdados.DataSet <> nil) and (dsdados.DataSet.state in dsEditModes) and
    (dsdados.Name <> oEncapsulaFiscais.dsMestre.Name) then
    abort;

  (Sender as TDBGrid).color := clwhite;
  inherited;

  // EditeDados := EditeMestre;
  dsdados := oEncapsulaFiscais.dsMestre;

end;

procedure TFrmFiscal_Novo.tsMestreEnter(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmFiscal_Novo.tsMestreExit(Sender: TObject);
begin

  (Sender as TTabSheet).HighLighted := false;
end;

procedure TFrmFiscal_Novo.DBGMestreKeyPress(Sender: TObject; var Key: Char);
begin

  if (Key in [#32 .. #255]) then
  begin
    ToolButton3.Click;
  end;

end;

procedure TFrmFiscal_Novo.tsItensEnter(Sender: TObject);
begin
  if (oEncapsulaFiscais.oMestre.oTable.eof and
    oEncapsulaFiscais.oMestre.oTable.bof) then
  begin
    SelectNext(Sender as TWincontrol, true, true);
    exit;
  end;

  dsdados := oEncapsulaFiscais.dsItens;
  EditeDados := EditeItens;

  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmFiscal_Novo.tsItensExit(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := false;

end;

procedure TFrmFiscal_Novo.ImprimeExecute(Sender: TObject);

var
  oImprime: TObjImprime;
begin
  if (dsdados.DataSet as TADODataSet).Name <> 'TabMestre' then
    exit;
  oImprime := TObjImprime.Create;
  oImprime.empresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libanio Agric. S.A.';

  // dtData1.Date := UltimodiaMes(Date); //EncodeDate(Ano,Mes,Dia);

  oImprime.Cabecalho := 'Listagem NFs pela Emissão';
  oImprime.DBGrid := oEncapsulaFiscais.oMestre.DBGrid;
  oImprime.TotalImp := oEncapsulaFiscais.oMestre.Campos.total
    [oEncapsulaFiscais.oMestre.Campos.IndexOf('VALOR')];

  oImprime.ImprimeDBGrid;
  oImprime.Destroy;

end;

procedure TFrmFiscal_Novo.ImprimeUpdate(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    ((dsdados.DataSet as TADODataSet).Name = 'TabMestre') and
    (dsdados.DataSet.state in [dsBrowse]) and (not EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := true
  end
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFiscal_Novo.QuantValide(Sender: TField);
var
  preco, tvalor, tsdoquant, tsdovalor, testevalor: double;
  adoVendas: TADODataSet;
  str: string;
begin
  with Sender as TBCDField do
  begin
    if value = 0 then
      exit;
    if trim(DataSet.fieldbyName('CONT').asString) = '' then
      exit;
  end;

  testevalor := (Sender as TField).AsFloat;
  tsdoquant := 0;
  tsdovalor := 0;
  str := 'SELECT vendas.Id, vendas.VENDAS_ID,vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.CONT,QUANT,'
      +'(valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
    +'vendas.DOC,vendas.FIRMA,vendas.MOV_ID,vendas.OUTRO_ID,vendas.MUDA_INT,vendas.PROD_TP,vendas.CERTIF, vendas.COMPLEM '
  +' FROM VENDAS '
   + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
 + ' WHERE ' + ' (vendas.PROD = ''' +
    oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD').asString + ''') AND ' +
    ' (vendas.CONT = ''' + copy(oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT')
    .asString, 5, 3) + ''') AND ' + ' (vendas.SAFRA = ''' +
    copy(oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT').asString, 1,
    4) + ''') ';
  adoVendas := TADODataSet.Create(self);
  adoVendas := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoVendas);
  with adoVendas do
  begin
    if RecordCount > 0 then
    begin
      preco := 0;
      if (fieldbyName('QUANT').AsFloat <> 0) then
        preco := fieldbyName('VALOR').AsFloat / fieldbyName('QUANT').AsFloat;

      QrSaldo := DevolveQuery
        (' SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
        + ' where (PROD = ''' + fieldbyName('PROD').asString + ''') and  ' +
        '(FORN_CLI = ''' + oEncapsulaFiscais.oMestre.oTable.fieldbyName
        ('FORN_CLI').asString + ''') and  ' + '(CONT = ''' +
        oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT').asString + ''' ) ',
        dmadofinan.PATH_ESCRITOR, '', QrSaldo);

      tsdoquant := fieldbyName('QUANT').AsFloat;
      tsdovalor := fieldbyName('VALOR').AsFloat;
      if QrSaldo.RecordCount > 0 then
      begin
        tsdoquant := tsdoquant - QrSaldo.fieldbyName('TotQuant').AsFloat;
        tsdovalor := tsdovalor - QrSaldo.fieldbyName('TotValor').AsFloat;
      end;

      if (ptround(tsdoquant, 2) < ptround(testevalor, 2)) then
        raise ERangeError.CreateFmt
          ('Quantidade Maior que Sdo Ordem de Venda', [])
      else
      begin
        tvalor := ptround(preco * (Sender as TBCDField).value, 2);
        if ptround(tsdovalor, 2) < tvalor then
        begin
          raise ERangeError.CreateFmt('Valor Maior que Sdo Ordem de Venda', []);
        end;
        if ((tsdovalor - tvalor) < 0.05) then
          tvalor := tsdovalor;
      end;
      if oEncapsulaFiscais.oItens.oTable.state in [dsInsert, dsEdit] then
      begin
        IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, 'VALOR',
          oEncapsulaFiscais.oItens.oTable.fieldbyName('VALOR').AsFloat,
          false, false);
        IndFuncaoSoma(oEncapsulaFiscais.oItens.Campos, 'VALOR', tvalor,
          true, false);
        oEncapsulaFiscais.oItens.oTable.fieldbyName('VALOR').AsFloat := tvalor;
        oEncapsulaFiscais.oItens.ColocaTotal;
        //
      end;
    end;
  end;
end;

procedure TFrmFiscal_Novo.rgFiltroCriticaClick(Sender: TObject);
begin
 oEncapsulaFiscais.SelecaoIndex(rgSelecao.ItemIndex,
    edFazenda.Text, EdCFOP.Text,(Sender as TRadioGroup).ItemIndex);

end;

procedure TFrmFiscal_Novo.rgSelecaoClick(Sender: TObject);
begin

  case (Sender as TRadioGroup).ItemIndex of
    0:
      begin
        rgFiltroCritica.Visible := false;
        //rgFiltroCritica.ItemIndex := 0;
        pgLink.Visible := false;
        pgVenda.Visible := false;
        edFazenda.Visible := false;
        EdCFOP.Visible := false;
        Label1.Visible := false;
        lbFazenda.Visible := false;
      end;
    1:

      begin
        edFazenda.Visible := true;
        rgFiltroCritica.Visible := true;
        EdCFOP.Visible := true;
        Label1.Visible := true;
        lbFazenda.Visible := true;
        lbFazenda.caption := 'FAZENDA:';
        pgLink.Visible := true;
        pgVenda.Visible := false;
      end;
    2:
      begin
       rgFiltroCritica.Visible := false;
        pgLink.Visible := false;
        pgVenda.Visible := true;
        edFazenda.Visible := true;
        EdCFOP.Visible := true;
        Label1.Visible := true;
        lbFazenda.Visible := true;
        lbFazenda.caption := 'CONTABIL:';

      end;
      3:
      begin
        rgFiltroCritica.Visible := false;
        pgLink.Visible := false;
        pgVenda.Visible := true;
        edFazenda.Visible := true;
        EdCFOP.Visible := true;
        Label1.Visible := true;
        lbFazenda.Visible := true;
        lbFazenda.caption := 'CONTABIL:';

      end;
  end;

  oEncapsulaFiscais.SelecaoIndex((Sender as TRadioGroup).ItemIndex,
    edFazenda.Text, EdCFOP.Text,rgFiltroCritica.ItemIndex);
  // Configure_Inicial;
end;

procedure TFrmFiscal_Novo.tblContratoSetText(Sender: TField;
  const Text: String);
begin
  if DBCBSdoContratos.Items.IndexOf(Text) <> -1 then
  begin
    (Sender as TStringField).value :=
      TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).tdoc;
    oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD_TP').asInteger :=
      TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).tipo;
    oEncapsulaFiscais.oItens.oTable.fieldbyName('CERTIF').asInteger :=
      TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).certif;

    if trim(TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).tdoc) = '' then
      exit;

    if (oEncapsulaFiscais.oItens.oTable.fieldbyName('QUANT').AsFloat >
      TObjDoc(DBCBSdoContratos.Items.Objects[DBCBSdoContratos.Items.IndexOf
      (Text)]).SdoQuant) then
    begin

      oEncapsulaFiscais.oItens.oTable.fieldbyName('QUANT').AsFloat :=
        TObjDoc(DBCBSdoContratos.Items.Objects
        [DBCBSdoContratos.Items.IndexOf(Text)]).SdoQuant;
      oEncapsulaFiscais.oItens.oTable.fieldbyName('VALOR').AsFloat :=
        TObjDoc(DBCBSdoContratos.Items.Objects
        [DBCBSdoContratos.Items.IndexOf(Text)]).SdoValor;
      oEncapsulaFiscais.oItens.oTable.fieldbyName('Vunit').AsFloat :=
        ptround(oEncapsulaFiscais.oItens.oTable.fieldbyName('VALOR').AsFloat /
        oEncapsulaFiscais.oItens.oTable.fieldbyName('quant').AsFloat, 2)

    end;
  end
  else
    (Sender as TStringField).value := Text;

end;

{
  procedure TFrmFiscal_Novo.DBCBSdoContratoEnter(Sender: TObject);
  function EncontreFirma(tforn_cli: STRING): string;
  var
  str: string;
  begin
  result := tforn_cli;
  str := ' SELECT CONTABIL,ESTABEL FROM FIRMA where (ESTABEL = ''' + tforn_cli
  + ''')  ';
  QrEncontreFirma := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  QrEncontreFirma);
  with QrEncontreFirma do
  begin
  if RecordCount > 0 then
  result := fieldbyName('CONTABIL').asString;

  end;
  end;

  function PrepareDBCBSdoProduto(tprod, tforn_cli, tipocod,
  tsafra: string): Boolean;
  var
  QrPrincipal: TADODataSet;
  OBJguarde: TObjDoc;
  podeparar: Boolean;
  tipocontrato: string;
  str, tcont: string;
  begin
  if (copy(tipocod, 1, 1) <> '5') and (copy(tipocod, 1, 1) <> '1') then
  exit;
  QrPrincipal := TADODataSet.Create(self);
  if copy(tipocod, 1, 1) = '5' then
  begin
  str := ' SELECT FIRMA,PROD,SAFRA, CONT,QUANT,VALOR,PROD_TP,CERTIF FROM VENDAS '
  + ' where (PROD = ''' + tprod + ''') and  ' + '(FIRMA = ''' + tforn_cli
  + ''')  order by SAFRA DESC, CONT DESC ';
  QrPrincipal := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  QrPrincipal);
  with QrPrincipal do
  begin
  begin
  if RecordCount > 0 then
  begin
  First;
  while not eof do
  begin
  tcont := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  QrSaldo :=
  DevolveQuery
  (' SELECT SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
  + ' where (PROD = ''' + tprod + ''') and  ' + '(FORN_CLI = ''' +
  tforn_cli + ''') and  ' + '(CONT = ''' + tcont + ''' ) ',
  dmadofinan.PATH_ESCRITOR, '', QrSaldo);

  if QrSaldo.RecordCount > 0 then
  begin
  if fieldbyName('QUANT').AsFloat > QrSaldo.fieldbyName
  ('TotQuant').AsFloat then
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat -
  QrSaldo.fieldbyName('TotQuant').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat -
  QrSaldo.fieldbyName('TotValor').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' + trim(inttostr(OBJguarde.tipo));
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';
  DBCBSdoContratos.Items.AddObject(OBJguarde.tdoc + ' Sdo(Kgs):'
  + checkfloattostr(OBJguarde.SdoQuant) + tipocontrato,
  OBJguarde);
  end
  else if fieldbyName('valor').AsFloat >
  QrSaldo.fieldbyName('Totvalor').AsFloat then
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat -
  QrSaldo.fieldbyName('TotQuant').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat -
  QrSaldo.fieldbyName('TotValor').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' + trim(inttostr(OBJguarde.tipo));
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';
  DBCBSdoContratos.Items.AddObject(OBJguarde.tdoc + ' Sdo(Kgs):'
  + checkfloattostr(OBJguarde.SdoQuant) + ' (R$):' +
  checkfloattostr(OBJguarde.SdoValor) + tipocontrato,
  OBJguarde);
  end
  else
  begin
  // QrSaldo.active := false;
  if (oEncapsulaFiscais.PesquiseChecked = true) then
  begin
  next;
  continue;
  end
  else
  break;
  // break;
  end;
  end
  else
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' + trim(inttostr(OBJguarde.tipo));
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';
  DBCBSdoContratos.Items.AddObject(OBJguarde.tdoc + ' Sdo(Kgs):' +
  checkfloattostr(OBJguarde.SdoQuant) + tipocontrato,
  OBJguarde);
  end;
  next;
  end;
  end;
  end;
  // active := false;
  end;
  end
  else if copy(tipocod, 1, 1) = '1' then
  begin
  tsafra := inttostr(strtoint(tsafra) - 2);
  str := ' SELECT FIRMA,PROD,SAFRA, CONT,QUANT,PROD_TP,CERTIF,VALOR  FROM VENDAS '
  + ' where (PROD = ''' + tprod + ''') ' +
  ' order by SAFRA DESC, CONT DESC ';
  QrPrincipal := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  QrPrincipal);

  with QrPrincipal do
  begin
  if RecordCount > 0 then
  begin
  First;
  while not eof do
  begin
  if fieldbyName('SAFRA').asString < tsafra then
  begin
  if (oEncapsulaFiscais.PesquiseChecked = false) then
  break
  else
  begin
  next;
  continue;
  end;
  end;
  // Caso Estranho: NO BDE a query de uma select agregada devolve 1 registro
  // SEMPRE, mesmo que as condições dos parametros não sejam encontradas...
  tcont := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  QrSaldo :=
  DevolveQuery
  ('SELECT FORN_CLI, SUM(QUANT) as totQuant, SUM(VALOR) as TotValor from ITENSFIS '
  + ' where (PROD = ''' + tprod + ''') and  ' +
  '( CODIGOF = ''122'' ) and  ' + '(CONT = ''' + tcont +
  ''' ) group by FORN_CLI ', dmadofinan.PATH_ESCRITOR, '', QrSaldo);

  podeparar := false;
  if QrSaldo.RecordCount > 0 then
  begin

  QrSaldo.First;
  while not QrSaldo.eof do
  begin
  if (QrSaldo.fieldbyName('TotQuant').AsFloat = 0) then
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat -
  QrSaldo.fieldbyName('TotQuant').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat -
  QrSaldo.fieldbyName('TotValor').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' +
  trim(inttostr(OBJguarde.tipo)) + ')';
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';

  DBCBSdoContratos.Items.AddObject(OBJguarde.tdoc + ' Sdo(Kgs):'
  + checkfloattostr(OBJguarde.SdoQuant) + tipocontrato,
  OBJguarde);
  QrSaldo.next;
  continue;
  end
  else if (trim(QrSaldo.fieldbyName('FORN_CLI').asString)
  = trim(tforn_cli)) then
  begin
  if (fieldbyName('QUANT').AsFloat >
  QrSaldo.fieldbyName('TotQuant').AsFloat) then
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat -
  QrSaldo.fieldbyName('TotQuant').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat -
  QrSaldo.fieldbyName('TotValor').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' +
  trim(inttostr(OBJguarde.tipo)) + ')';
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';

  DBCBSdoContratos.Items.AddObject
  (OBJguarde.tdoc + ' Sdo(Kgs):' +
  checkfloattostr(OBJguarde.SdoQuant) + tipocontrato,
  OBJguarde);
  end
  else
  begin
  if (oEncapsulaFiscais.PesquiseChecked = false) then
  begin
  podeparar := true;
  break;
  end;

  end;
  end;
  QrSaldo.next;
  end;
  end
  else
  begin
  OBJguarde := TObjDoc.Create;
  OBJguarde.tipo := fieldbyName('PROD_TP').asInteger;
  OBJguarde.certif := fieldbyName('CERTIF').asInteger;
  OBJguarde.tdoc := fieldbyName('SAFRA').asString +
  fieldbyName('CONT').asString;
  OBJguarde.SdoQuant := fieldbyName('QUANT').AsFloat -
  QrSaldo.fieldbyName('TotQuant').AsFloat;
  OBJguarde.SdoValor := fieldbyName('VALOR').AsFloat -
  QrSaldo.fieldbyName('TotValor').AsFloat;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' + trim(inttostr(OBJguarde.tipo)) + ')';
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';

  DBCBSdoContratos.Items.AddObject(OBJguarde.tdoc + ' Sdo(Kgs):' +
  checkfloattostr(OBJguarde.SdoQuant) + tipocontrato, OBJguarde);

  end;
  // QrSaldo.active := false;
  if podeparar then
  break;
  next;
  end;
  end;
  end;
  end;
  // QrPrincipal.Active := false;
  QrPrincipal.Destroy;
  end;

  var
  tprod, tforn_cli, tipocod, tsafra: string;
  i: integer;
  OBJguarde: TObjDoc;
  ret: Boolean;
  velhoCursor: TCUrsor;
  tipocontrato: string;
  begin
  if ((copy(oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF').asString, 1,
  1) = '5') or (copy(oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF')
  .asString, 1, 1) = '1')) and
  (oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD').isnull or
  (trim(oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD').asString) = ''))
  then
  begin
  showMessage('Informe Produto');
  DBCBProdutos.SetFocus;
  exit;
  end;
  tipocod := oEncapsulaFiscais.oMestre.oTable.fieldbyName('CODIGOF').asString;
  tprod := oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD').asString;
  tforn_cli := oEncapsulaFiscais.oMestre.oTable.fieldbyName('FORN_CLI')
  .asString;
  for i := 0 to DBCBSdoContratos.Items.Count - 1 do
  if DBCBSdoContratos.Items.Objects[i] <> nil then
  TObjDoc(DBCBSdoContratos.Items.Objects[i]).Free;
  DBCBSdoContratos.clear;
  OBJguarde := TObjDoc.Create;
  OBJguarde.SdoQuant := 0;
  OBJguarde.SdoValor := 0;
  OBJguarde.tdoc := '       ';
  OBJguarde.tipo := 0;
  OBJguarde.certif := 0;
  DBCBSdoContratos.Items.AddObject('        ', OBJguarde);
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  tsafra := FormatDateTime('yyyy', oEncapsulaFiscais.oMestre.oTable.fieldbyName
  ('DATA_EMI').asDateTime);
  PrepareDBCBSdoProduto(tprod, tforn_cli, tipocod, tsafra);
  Screen.Cursor := velhoCursor;
  if oEncapsulaFiscais.oItens.oTable.state in [dsInsert] then
  exit;
  if trim(oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT').asString) <> ''
  then
  begin
  ret := false;
  for i := 0 to DBCBSdoContratos.Items.Count - 1 do
  begin
  if (copy(DBCBSdoContratos.Items[i], 1, 7)
  = oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT').asString) then
  begin
  TObjDoc(DBCBSdoContratos.Items.Objects[i]).SdoQuant :=
  TObjDoc(DBCBSdoContratos.Items.Objects[i]).SdoQuant +
  oEncapsulaFiscais.oItens.oTable.fieldbyName('QUANT').AsFloat;
  TObjDoc(DBCBSdoContratos.Items.Objects[i]).SdoValor :=
  TObjDoc(DBCBSdoContratos.Items.Objects[i]).SdoValor +
  oEncapsulaFiscais.oItens.oTable.fieldbyName('VALOR').AsFloat;
  ret := true;
  break;
  end;
  end;
  if ret then
  exit;
  OBJguarde := TObjDoc.Create;
  OBJguarde.SdoQuant := oEncapsulaFiscais.oItens.oTable.fieldbyName
  ('QUANT').AsFloat;
  OBJguarde.SdoValor := oEncapsulaFiscais.oItens.oTable.fieldbyName
  ('VALOR').AsFloat;
  OBJguarde.tdoc := oEncapsulaFiscais.oItens.oTable.fieldbyName
  ('CONT').asString;
  OBJguarde.tipo := oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD_TP')
  .asInteger;
  OBJguarde.certif := oEncapsulaFiscais.oItens.oTable.fieldbyName('CERTIF')
  .asInteger;
  tipocontrato := '';
  if (OBJguarde.tipo <> 0) then
  tipocontrato := ' (TP=' + trim(inttostr(OBJguarde.tipo) + ')');
  if (OBJguarde.certif <> 0) then
  tipocontrato := ' (RF)';
  DBCBSdoContratos.Items.InsertObject(1, OBJguarde.tdoc + ' Sdo(Kgs):' +
  checkfloattostr(OBJguarde.SdoQuant) + tipocontrato, OBJguarde);
  DBCBSdoContratos.Items.IndexOf(OBJguarde.tdoc + '  Sdo(Kgs):' +
  checkfloattostr(OBJguarde.SdoQuant) + tipocontrato);

  end;
  end;
}
procedure TFrmFiscal_Novo.DBDisponivelEnter(Sender: TObject);
begin
  dsdados := oEncapsulaFiscais.dsLoteDisp;
end;

procedure TFrmFiscal_Novo.tblSdoCOntratoGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: integer;
  ret: Boolean;
begin
  if not DisplayText then
  begin
    Text := (Sender as TStringField).value;
    exit;
  end;
  if DBCBSdoContratos.Items.Count < 1 then
  begin
    Text := (Sender as TStringField).value;
    exit;
  end;
  ret := false;
  if not DisplayText then
    exit;
  for i := 0 to DBCBSdoContratos.Items.Count - 1 do
  begin
    if (copy(DBCBSdoContratos.Items[i], 1, 7) = oEncapsulaFiscais.oItens.oTable.
      fieldbyName('CONT').asString) then
    begin
      Text := DBCBSdoContratos.Items[i];
      ret := true;
      break;
    end;
  end;
  if not ret then
    Text := (Sender as TStringField).value;

end;

procedure TFrmFiscal_Novo.dbLinkEnter(Sender: TObject);
begin
  dsdados := oEncapsulaFiscais.dsNFeLote;
  EditeDados := nil;

end;

procedure TFrmFiscal_Novo.dbLinkExit(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    (uppercase((dsdados.DataSet as TADODataSet).Name) = 'TABNFELOTE') and
    (dsdados.DataSet.state in [dsEdit]) then
  begin
    dsdados.DataSet.Post;
  end;

end;

procedure TFrmFiscal_Novo.DBLinkVendaEnter(Sender: TObject);
begin
  dsdados := oEncapsulaFiscais.dsNFeVenda;
  EditeDados := nil;

end;

procedure TFrmFiscal_Novo.DBLinkVendaExit(Sender: TObject);
begin
  //
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    (uppercase((dsdados.DataSet as TADODataSet).Name) = 'TABNFEVENDA') and
    (dsdados.DataSet.state in [dsEdit]) then
  begin
    dsdados.DataSet.Post;
  end;

end;

procedure TFrmFiscal_Novo.Disp_NFeExecute(Sender: TObject);
begin
  try
    oEncapsulaFiscais.LoteDisp_to_NFeLote;
  except

  end;

end;

procedure TFrmFiscal_Novo.Disp_NFeUpdate(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin
    (Sender as TAction).enabled := pgLink.Visible;
  end
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_Novo.Disp_VendasExecute(Sender: TObject);
begin
  try
    if (rgSelecao.ItemIndex = 3) then
    begin
      oEncapsulaFiscais.VendaPoDisp_to_NFeVenda;
    end
    else
      oEncapsulaFiscais.VendaDisp_to_NFeVenda;


  except

  end;

end;

procedure TFrmFiscal_Novo.Disp_VendasUpdate(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin
    (Sender as TAction).enabled := pgVenda.Visible;
  end
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_Novo.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) then // pecando por excesso
  begin
    EditeDados.Edite;
    dsdados.Edit;
  end;

end;

procedure TFrmFiscal_Novo.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and not(dsdados.DataSet.state in [dsEdit])
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFiscal_Novo.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeDados <> nil then
  begin
    EditeDados.Inserte;
    dsdados.DataSet.Insert;

  end;

end;

procedure TFrmFiscal_Novo.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and
      not(dsdados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFiscal_Novo.DataSetDelete1Execute(Sender: TObject);
begin
  dsdados.DataSet.Delete;
end;

procedure TFrmFiscal_Novo.DataSetDelete1Update(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) and
    ((uppercase((dsdados.DataSet as TADODataSet).Name) = 'TABNFELOTE') or
    (uppercase((dsdados.DataSet as TADODataSet).Name) = 'TABNFEVENDA')) and
    (dsdados.DataSet.state in [dsBrowse]) then
    (Sender as TAction).enabled := true
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_Novo.DataSetPost1Execute(Sender: TObject);
// var
// lNx: Integer;
begin

  if dsdados.DataSet.state in [dsInsert, dsEdit] then
    try
      dsdados.DataSet.Post;
    except
      dsdados.DataSet.Cancel;
    end
  else
    dsdados.DataSet.Cancel;

end;

procedure TFrmFiscal_Novo.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_Novo.DataSetCancel1Execute(Sender: TObject);
begin
  dsdados.DataSet.Cancel;
end;

procedure TFrmFiscal_Novo.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

end.
