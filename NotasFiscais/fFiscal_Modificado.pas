unit fFiscal_Modificado;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  stdctrls, ComCtrls, Grids, DBGrids, Db, Buttons, ExtCtrls, ADODB,
  Funcoes_Edite,
  DBCtrls, ufuncoes, ActnList, DBActns, ImgList, dbedit1, Menus, ToolWin,
  funcoes_hist,
  Mask, NumEdit, funcoes_obj, funcoes_prev,
  funcoes_NovoSelecao, fPadraoOk, funcoes_imprime, funcoes_server,
  funcoes_conversao, System.Actions, ntableado, eventos_NF_Modificado,
  ffiltroFiscal, ACBrNFE, pcnConversao, AcBrUtil, TypInfo, ACBrDFeUtil,
  IniFiles;
// , uFormPad;

type

  TFrmFiscal_modificado = class(TForm)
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
    sbMestre: TStatusBar;
    DBCBOrigem: TDBComboBox;
    DBCBDestino: TDBComboBox;
    PnEditar: TPanel;
    tsItens: TTabSheet;
    DBGItens: TDBGrid;
    DBCBProdutos: TDBComboBox;
    sbItens: TStatusBar;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ToolButton19: TToolButton;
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
    sbCarregarNFeXML: TSpeedButton;
    OpenDialog1: TOpenDialog;
    ACBrNFe1: TACBrNFe;
    Memo1: TMemo;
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
    procedure sbCarregarNFeXMLClick(Sender: TObject);

  private
    { Private declarations }

    oListaAprop: TStrings;
    procedure MonteEdits;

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

    procedure DBCBSdoContratoEnter(Sender: TObject);
    procedure QuantValide(Sender: TField);

  public
    EditeDados, EditeMestre, EditeItens: TArmeEdicao;
    oList: TCheckList_edite;
    Recomece: Boolean;
    oEncapsulaFiscais: TNFiscais_Modificado;
    ofrmFiltro: TfrmFiltroFiscal;
    oacbrnf: TACBrNFe;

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
  FrmFiscal_modificado: TFrmFiscal_modificado;

implementation

uses u_dmadofinan; // ffiltrofinan,
{$R *.DFM}

procedure TFrmFiscal_modificado.FormCreate(Sender: TObject);
var
  OBJguarde: TObjDoc;
begin

  // oacbrnf := TACBrNFe.Create(self);

  // oacbrnf.Configuracoes.Geral.ModeloDF := TpcnModeloDF;
  // oacbrnf.Configuracoes.Geral.VersaoDF.ve310;

  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroFiscal.Create(Application);
  LockWindowUpdate(0);


  // FrmAcBr_NF : TFrmAcBr_NF;

  oEncapsulaFiscais := TNFiscais_Modificado.Create(self, ofrmFiltro,
    FrmFiscal_modificado, ofrmFiltro.dtData1, ofrmFiltro.dtData2,
    ofrmFiltro.cbPesquiseAvancado);

  oEncapsulaFiscais.ACBrNFe1 := ACBrNFe1;

  with oEncapsulaFiscais.oPesquisa do
  begin
    Top := ofrmFiltro.Panel1.Top + ofrmFiltro.Panel1.Height + 1;
    Width := ofrmFiltro.Width - 2;
    Height := ofrmFiltro.Height - Top - 2;
  end;

  ofrmFiltro.sbMonta.OnClick := oEncapsulaFiscais.spMontaClick;
  ofrmFiltro.sbLimpaFiltro.OnClick := oEncapsulaFiscais.sbLimpaFiltroClick;

  Recomece := true;
  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeItens := TArmeEdicao.Create(self, DBGItens);

  with oEncapsulaFiscais.oMestre do
  begin
    DBGrid := DBGMestre;
    sbTotal := sbMestre;
  end;

  with oEncapsulaFiscais.oItens do
  begin
    DBGrid := DBGItens;
    sbTotal := sbItens;
  end;

  with DBCBOrigem do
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
        fieldbyName('Desc').asString, OBJguarde);
      next;
    end;
    // Active := false;
  end;

  with DBCBProdutos do
  begin
    Sorted := true;
    DataSource := oEncapsulaFiscais.dsItens;
    DataField := 'PROD';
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
      OBJguarde.tdoc := fieldbyName('COD').asString;
      DBCBProdutos.Items.AddObject(fieldbyName('DESC').asString, OBJguarde);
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

  inherited;
end;

procedure TFrmFiscal_modificado.FormDestroy(Sender: TObject);
var
  i: integer;
begin

  EditeMestre.Free;
  EditeItens.Free;

  oEncapsulaFiscais.Destroy;
  ofrmFiltro.Destroy;

  inherited;

end;

// criar uma procedure separada que controle pelo filtro
procedure TFrmFiscal_modificado.FormActivate(Sender: TObject);
var
  i: integer;

begin

  if Recomece = true then
  begin
    self.pgGeral.Visible := false;
    oEncapsulaFiscais.Consulte;
    Configure_Inicial;
    self.pgGeral.Visible := true;
    Recomece := false;
    oEncapsulaFiscais.Lerconfiguracao;

  end;

end;

procedure TFrmFiscal_modificado.MonteEdits;
begin

  { with oEncapsulaFiscais.DBCBTipoProdFiscal do
    begin
    parent := self;
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'PROD_TP';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
    end;

    with oEncapsulaFiscais.DBCBTipoProdItens do
    begin
    parent := self;
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'PROD_TP';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
    end;

  }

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


// Navegação entre browses

procedure TFrmFiscal_modificado.FormClose(Sender: TObject;
  var Action: TCloseAction);
var
  i: integer;
begin
  if (dsdados <> nil) and not(dsdados.DataSet.state in [dsBrowse]) then
    abort;
  if (ofrmFiltro <> nil) then
    ofrmFiltro.Close;
  Action := caFree;
end;

procedure TFrmFiscal_modificado.SairExecute(Sender: TObject);
begin

  Close;
end;

procedure TFrmFiscal_modificado.SairUpdate(Sender: TObject);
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

procedure TFrmFiscal_modificado.sbCarregarNFeXMLClick(Sender: TObject);
  function PreenchaMemo: Boolean;
  var
    i: integer;
  begin
    with ACBrNFe1.NotasFiscais.Items[0].NFe do
    begin

      Memo1.Lines.Add('n.Fiscal:' + inttostr(Ide.cNF));
      // Caso não seja preenchido será gerado um número aleatório pelo componente
      Memo1.Lines[Memo1.Lines.Count - 1] := Memo1.Lines[Memo1.Lines.Count - 1] +
        '  Nat.Op.:' + Ide.natOp + ' IndPag ' +
        GetEnumName(TypeInfo(TpcnIndicadorPagamento), integer(Ide.indPag)) +
      // Ide.indPag    := ipVista;// := ipVista;
        ' Modelo ' + inttostr(Ide.modelo) + // := 55;
        ' Serie ' + inttostr(Ide.serie) + // := 1;
        ' NF ' + inttostr(Ide.nNF) + // := StrToInt(NumNFe);
        ' dEmi ' + DateTostr(Ide.dEmi) + // := Date;
        ' dsaiEnt ' + DateTostr(Ide.dSaiEnt) + // := Date;
        ' Ide.hSaiEnt ' + TimetoStr(Ide.hSaiEnt) + // := Now;
        '  Ide.tpNF ' + inttostr(integer(Ide.tpNF)) + // := tnSaida;
        '  Ide.tpEmis ' + inttostr(integer(Ide.tpEmis)) +
      // := TpcnTipoEmissao(cbFormaEmissao.ItemIndex); ;
        '  Ide.tpAmb  ' + inttostr(integer(Ide.tpAmb)) +
      // := taHomologacao;  //Lembre-se de trocar esta variável quando for para ambiente de produção
        '  Ide.verProc  ' + Ide.verProc + '  Ide.cUF ' + inttostr(Ide.cUF) +
      // := NotaUtil.UFtoCUF(edtEmitUF.Text);
        ' Ide.cMunFG ' + inttostr(Ide.cMunFG) +
      // := StrToInt(edtEmitCodCidade.Text);
        ' Ide.finNFe ' + inttostr(integer(Ide.finNFe)); // := fnNormal;
      if Assigned(ACBrNFe1.DANFE) then
        Ide.tpImp := ACBrNFe1.DANFE.TipoDANFE;

      // Ide.dhCont := date;
      // Ide.xJust  := 'Justificativa Contingencia';

      // Para NFe referenciada use os campos abaixo
      { with Ide.NFref.Add do
        begin
        refNFe       := ''; //NFe Eletronica

        RefNF.cUF    := 0;  // |
        RefNF.AAMM   := ''; // |
        RefNF.CNPJ   := ''; // |
        RefNF.modelo := 1;  // |- NFe Modelo 1/1A
        RefNF.serie  := 1;  // |
        RefNF.nNF    := 0;  // |

        RefNFP.cUF     := 0;  // |
        RefNFP.AAMM    := ''; // |
        RefNFP.CNPJCPF := ''; // |
        RefNFP.IE      := ''; // |- NF produtor Rural
        RefNFP.modelo  := ''; // |
        RefNFP.serie   := 1;  // |
        RefNFP.nNF     := 0;  // |

        RefECF.modelo  := ECFModRef2B; // |
        RefECF.nECF    := '';          // |- Cupom Fiscal
        RefECF.nCOO    := '';          // |
        end;
      }
      { Emit.CNPJCPF           := edtEmitCNPJ.Text;
        Emit.IE                := edtEmitIE.Text;
        Emit.xNome             := edtEmitRazao.Text;
        Emit.xFant             := edtEmitFantasia.Text;

        Emit.EnderEmit.fone    := edtEmitFone.Text;
        Emit.EnderEmit.CEP     := StrToInt(edtEmitCEP.Text);
        Emit.EnderEmit.xLgr    := edtEmitLogradouro.Text;
        Emit.EnderEmit.nro     := edtEmitNumero.Text;
        Emit.EnderEmit.xCpl    := edtEmitComp.Text;
        Emit.EnderEmit.xBairro := edtEmitBairro.Text;
        Emit.EnderEmit.cMun    := StrToInt(edtEmitCodCidade.Text);
        Emit.EnderEmit.xMun    := edtEmitCidade.Text;
        Emit.EnderEmit.UF      := edtEmitUF.Text;
        Emit.enderEmit.cPais   := 1058;
        Emit.enderEmit.xPais   := 'BRASIL';

        Emit.IEST              := '';
        Emit.IM                := '2648800'; // Preencher no caso de existir serviços na nota
        Emit.CNAE              := '6201500'; // Verifique na cidade do emissor da NFe se é permitido
        // a inclusão de serviços na NFe
        Emit.CRT               := crtRegimeNormal;// (1-crtSimplesNacional, 2-crtSimplesExcessoReceita, 3-crtRegimeNormal)
      }
      // Para NFe Avulsa preencha os campos abaixo
      { Avulsa.CNPJ    := '';
        Avulsa.xOrgao  := '';
        Avulsa.matr    := '';
        Avulsa.xAgente := '';
        Avulsa.fone    := '';
        Avulsa.UF      := '';
        Avulsa.nDAR    := '';
        Avulsa.dEmi    := now;
        Avulsa.vDAR    := 0;
        Avulsa.repEmi  := '';
        Avulsa.dPag    := now; }

      { Dest.CNPJCPF           := '05481336000137';
        Dest.IE                := '687138770110';
        Dest.ISUF              := '';
        Dest.xNome             := 'D.J. COM. E LOCAÇÃO DE SOFTWARES LTDA - ME';

        Dest.EnderDest.Fone    := '1532599600';
        Dest.EnderDest.CEP     := 18270170;
        Dest.EnderDest.xLgr    := 'Rua Coronel Aureliano de Camargo';
        Dest.EnderDest.nro     := '973';
        Dest.EnderDest.xCpl    := '';
        Dest.EnderDest.xBairro := 'Centro';
        Dest.EnderDest.cMun    := 3554003;
        Dest.EnderDest.xMun    := 'Tatui';
        Dest.EnderDest.UF      := 'SP';
        Dest.EnderDest.cPais   := 1058;
        Dest.EnderDest.xPais   := 'BRASIL';
      }
      // Use os campos abaixo para informar o endereço de retirada quando for diferente do Remetente/Destinatário
      { Retirada.CNPJCPF := '';
        Retirada.xLgr    := '';
        Retirada.nro     := '';
        Retirada.xCpl    := '';
        Retirada.xBairro := '';
        Retirada.cMun    := 0;
        Retirada.xMun    := '';
        Retirada.UF      := ''; }

      // Use os campos abaixo para informar o endereço de entrega quando for diferente do Remetente/Destinatário
      { Entrega.CNPJCPF := '';
        Entrega.xLgr    := '';
        Entrega.nro     := '';
        Entrega.xCpl    := '';
        Entrega.xBairro := '';
        Entrega.cMun    := 0;
        Entrega.xMun    := '';
        Entrega.UF      := ''; }

      // Adicionando Produtos

      Memo1.Lines.Add('Produtos ');
      for i := 0 to Det.Count - 1 do
      begin
        with Det.Items[i] do
        begin
          Memo1.Lines.Add('Produto Item :' + inttostr(Prod.nItem));
          Memo1.Lines[Memo1.Lines.Count - 1] :=
            Memo1.Lines[Memo1.Lines.Count - 1] +
          // Prod.nItem    := 1; // Número sequencial, para cada item deve ser incrementado
            ' Prod.cProd ' + Prod.cProd + // := '123456';
            ' Prod.cEAN ' + Prod.cEAN + // := '7896523206646';
            ' Prod.xProd ' + Prod.xProd + // := 'TESTE DE PRODUTO';
            ' Prod.NCM  ' + Prod.NCM +
          // := '94051010'; // Tabela NCM disponível em  http://www.receita.fazenda.gov.br/Aliquotas/DownloadArqTIPI.htm
            ' Prod.EXTIPI ' + Prod.EXTIPI + // := '';
            ' Prod.CFOP ' + Prod.CFOP + // := '5101';
            ' Prod.uCom ' + Prod.uCom + // := 'UN';
            ' Prod.qCom ' + floattostr(Prod.qCom) + // := 1 ;
            ' Prod.vUnCom ' + floattostr(Prod.vUnCom) + // := 100;
            ' Prod.vProd ' + floattostr(Prod.vProd); // := 100 ;

          // Prod.cEANTrib  := '7896523206646';
          // Prod.uTrib     := 'UN';
          // Prod.qTrib     := 1;
          // Prod.vUnTrib   := 100;

          // Prod.vOutro    := 0;
          // Prod.vFrete    := 0;
          // Prod.vSeg      := 0;
          // Prod.vDesc     := 0;

          // infAdProd      := 'Informacao Adicional do Produto';

          // Declaração de Importação. Pode ser adicionada várias através do comando Prod.DI.Add
          { with Prod.DI.Add do
            begin
            nDi         := '';
            dDi         := now;
            xLocDesemb  := '';
            UFDesemb    := '';
            dDesemb     := now;
            cExportador := '';

            with adi.Add do
            begin
            nAdicao     := 1;
            nSeqAdi     := 1;
            cFabricante := '';
            vDescDI     := 0;
            end;
            end;
          }
          // Campos para venda de veículos novos
          { with Prod.veicProd do
            begin
            tpOP    := toVendaConcessionaria;
            chassi  := '';
            cCor    := '';
            xCor    := '';
            pot     := '';
            Cilin   := '';
            pesoL   := '';
            pesoB   := '';
            nSerie  := '';
            tpComb  := '';
            nMotor  := '';
            CMT     := '';
            dist    := '';
            RENAVAM := '';
            anoMod  := 0;
            anoFab  := 0;
            tpPint  := '';
            tpVeic  := 0;
            espVeic := 0;
            VIN     := '';
            condVeic := cvAcabado;
            cMod    := '';
            end;
          }
          // Campos específicos para venda de medicamentos
          { with Prod.med.Add do
            begin
            nLote := '';
            qLote := 0 ;
            dFab  := now ;
            dVal  := now ;
            vPMC  := 0 ;
            end; }
          // Campos específicos para venda de armamento
          { with Prod.arma.Add do
            begin
            nSerie := 0;
            tpArma := taUsoPermitido ;
            nCano  := 0 ;
            descr  := '' ;
            end; }
          // Campos específicos para venda de combustível(distribuidoras)
          { with Prod.comb do
            begin
            cProdANP := 0;
            CODIF    := '';
            qTemp    := 0;
            UFcons   := '';

            CIDE.qBCprod   := 0 ;
            CIDE.vAliqProd := 0 ;
            CIDE.vCIDE     := 0 ;

            ICMS.vBCICMS   := 0 ;
            ICMS.vICMS     := 0 ;
            ICMS.vBCICMSST := 0 ;
            ICMS.vICMSST   := 0 ;

            ICMSInter.vBCICMSSTDest := 0 ;
            ICMSInter.vICMSSTDest   := 0 ;

            ICMSCons.vBCICMSSTCons := 0 ;
            ICMSCons.vICMSSTCons   := 0 ;
            ICMSCons.UFcons        := '' ;
            end; }

          with Imposto do
          begin
            // lei da transparencia nos impostos
            vTotTrib := 0;

            with ICMS do
            begin
              CST := cst00;
              ICMS.orig := oeNacional;
              ICMS.modBC := dbiValorOperacao;
              ICMS.vBC := 100;
              ICMS.pICMS := 18;
              ICMS.vICMS := 18;
              ICMS.modBCST := dbisMargemValorAgregado;
              ICMS.pMVAST := 0;
              ICMS.pRedBCST := 0;
              ICMS.vBCST := 0;
              ICMS.pICMSST := 0;
              ICMS.vICMSST := 0;
              ICMS.pRedBC := 0;
            end;

            { with IPI do
              begin
              CST      := ipi99 ;
              clEnq    := '999';
              CNPJProd := '';
              cSelo    := '';
              qSelo    := 0;
              cEnq     := '';

              vBC    := 100;
              qUnid  := 0;
              vUnid  := 0;
              pIPI   := 5;
              vIPI   := 5;
              end; }
            {
              with II do
              begin
              vBc      := 0;
              vDespAdu := 0;
              vII      := 0;
              vIOF     := 0;
              end;

              with PIS do
              begin
              CST      := pis99;
              PIS.vBC  := 0;
              PIS.pPIS := 0;
              PIS.vPIS := 0;

              PIS.qBCProd   := 0;
              PIS.vAliqProd := 0;
              PIS.vPIS      := 0;
              end;

              with PISST do
              begin
              vBc       := 0;
              pPis      := 0;
              qBCProd   := 0;
              vAliqProd := 0;
              vPIS      := 0;
              end;

              with COFINS do
              begin
              CST            := cof99;
              COFINS.vBC     := 0;
              COFINS.pCOFINS := 0;
              COFINS.vCOFINS := 0;

              COFINS.qBCProd   := 0;
              COFINS.vAliqProd := 0;
              end;

              with COFINSST do
              begin
              vBC       := 0;
              pCOFINS   := 0;
              qBCProd   := 0;
              vAliqProd := 0;
              vCOFINS   := 0;
              end;
            }
            // Grupo para serviços
            { with ISSQN do
              begin
              vBC       := 0;
              vAliq     := 0;
              vISSQN    := 0;
              cMunFG    := 0;
              cListServ := 1402; // Preencha este campo usando a tabela disponível
              // em http://www.planalto.gov.br/Ccivil_03/LEIS/LCP/Lcp116.htm
              end; }
            // end;
            // end ;
            {
              //Adicionando Serviços
              with Det.Add do
              begin
              Prod.nItem    := 1; // Número sequencial, para cada item deve ser incrementado
              Prod.cProd    := '123457';
              Prod.cEAN     := '';
              Prod.xProd    := 'Descrição do Serviço';
              Prod.NCM      := '99';
              Prod.EXTIPI   := '';
              Prod.CFOP     := '5933';
              Prod.uCom     := 'UN';
              Prod.qCom     := 1 ;
              Prod.vUnCom   := 100;
              Prod.vProd    := 100 ;

              Prod.cEANTrib  := '';
              Prod.uTrib     := 'UN';
              Prod.qTrib     := 1;
              Prod.vUnTrib   := 100;

              Prod.vFrete    := 0;
              Prod.vSeg      := 0;
              Prod.vDesc     := 0;

              infAdProd      := 'Informação Adicional do Serviço';

              //Grupo para serviços
              with Imposto.ISSQN do
              begin
              cSitTrib  := ISSQNcSitTribNORMAL;
              vBC       := 100;
              vAliq     := 2;
              vISSQN    := 2;
              cMunFG    := 3554003;
              cListServ := '1402'; // Preencha este campo usando a tabela disponível
              // em http://www.planalto.gov.br/Ccivil_03/LEIS/LCP/Lcp116.htm
              end;
              end ; }

            { Total.ICMSTot.vBC := 100;
              Total.ICMSTot.vICMS := 18;
              Total.ICMSTot.vBCST := 0;
              Total.ICMSTot.vST := 0;
              Total.ICMSTot.vProd := 100;
              Total.ICMSTot.vFrete := 0;
              Total.ICMSTot.vSeg := 0;
              Total.ICMSTot.vDesc := 0;
              Total.ICMSTot.vII := 0;
              Total.ICMSTot.vIPI := 0;
              Total.ICMSTot.vPIS := 0;
              Total.ICMSTot.vCOFINS := 0;
              Total.ICMSTot.vOutro := 0;
              Total.ICMSTot.vNF := 100;

              // lei da transparencia de impostos
              Total.ICMSTot.vTotTrib := 0;

              { Total.ISSQNtot.vServ   := 100;
              Total.ISSQNTot.vBC     := 100;
              Total.ISSQNTot.vISS    := 2;
              Total.ISSQNTot.vPIS    := 0;
              Total.ISSQNTot.vCOFINS := 0;

              {      Total.retTrib.vRetPIS    := 0;
              Total.retTrib.vRetCOFINS := 0;
              Total.retTrib.vRetCSLL   := 0;
              Total.retTrib.vBCIRRF    := 0;
              Total.retTrib.vIRRF      := 0;
              Total.retTrib.vBCRetPrev := 0;
              Total.retTrib.vRetPrev   := 0; }

            // Transp.modFrete := mfContaEmitente;
            { Transp.Transporta.CNPJCPF := '';
              Transp.Transporta.xNome := '';
              Transp.Transporta.IE := '';
              Transp.Transporta.xEnder := '';
              Transp.Transporta.xMun := '';
              Transp.Transporta.UF := '';

              { Transp.retTransp.vServ    := 0;
              Transp.retTransp.vBCRet   := 0;
              Transp.retTransp.pICMSRet := 0;
              Transp.retTransp.vICMSRet := 0;
              Transp.retTransp.CFOP     := '';
              Transp.retTransp.cMunFG   := 0; }

            { Transp.veicTransp.placa := '';
              Transp.veicTransp.UF := '';
              Transp.veicTransp.RNTC := '';
              // Dados do Reboque
              { with Transp.Reboque.Add do
              begin
              placa := '';
              UF    := '';
              RNTC  := '';
              end; }

            { with Transp.Vol.Add do
              begin
              qVol := 1;
              esp := 'Especie';
              marca := 'Marca';
              nVol := 'Numero';
              pesoL := 100;
              pesoB := 110;

              // Lacres do volume. Pode ser adicionado vários
              // Lacres.Add.nLacre := '';
              end;

              Cobr.Fat.nFat := 'Numero da Fatura';
              Cobr.Fat.vOrig := 100;
              Cobr.Fat.vDesc := 0;
              Cobr.Fat.vLiq := 100;

              with Cobr.Dup.Add do
              begin
              nDup := '1234';
              dVenc := now + 10;
              vDup := 50;
              end;

              with Cobr.Dup.Add do
              begin
              nDup := '1235';
              dVenc := now + 10;
              vDup := 50;
              end;

              InfAdic.infCpl := '';
              InfAdic.infAdFisco := '';

              with InfAdic.obsCont.Add do
              begin
              xCampo := 'ObsCont';
              xTexto := 'Texto';
              end;

              with InfAdic.obsFisco.Add do
              begin
              xCampo := 'ObsFisco';
              xTexto := 'Texto';
              end;
              // Processo referenciado
              { with InfAdic.procRef.Add do
              begin
              nProc := '';
              indProc := ipSEFAZ;
              end; }

            { exporta.UFembarq := '';;
              exporta.xLocEmbarq := '';

              compra.xNEmp := '';
              compra.xPed := '';
              compra.xCont := ''; }
          end;

        end;
      end;
    end;

  end;

var
  i, j: integer;
  AdoPegNFs: TADODataSet;
  SR: TSearchRec;
  Lista, Eventos: TStrings;
  IniFile: String;
  Ini: TIniFile;
  CNPJ: string;
  cUF: string;
  modelo, serie: string;
  nf: string;
  mm, aa: string;
  incremento: integer;
  CNPJ_pad, cUF_pad, str: string;
  adocidade: TADODataSet;
  anomes_ini, anomes_fim: string;
  adoPegNumero: TADODataSet;
  onovos: TListaNovos;
  ofiltro: TAdoFiltroEspecial;
begin

  anomes_ini := copy(FormatDateTime('yyyymm', ofrmFiltro.dtData1.Date), 3);
  anomes_fim := copy(FormatDateTime('yyyymm', ofrmFiltro.dtData2.Date), 3);
  adocidade := TADODataSet.Create(self);
  adocidade := DevolveQuery
    ('SELECT DISTINCT uf, subst(alltrim(str(codigo)), 1, 2) AS cUF ' +
    ' FROM   UF_Cidade', dmadofinan.PATH_TRABALHO, '', adocidade);
  adocidade.Filter := 'UF = ' + QuotedStr('BA');
  adocidade.Filtered := true;
  cUF_pad := '';
  if (adocidade.RecordCount > 0) then
    cUF_pad := adocidade.fieldbyName('cUF').asString;

  IniFile := ChangeFileExt(Application.ExeName, '.ini');

  Ini := TIniFile.Create(IniFile);
  try
    CNPJ_pad := Ini.ReadString('Emitente', 'CNPJ', '');

  finally
    Ini.Free;
  end;

  str := 'SELECT data, valor, CAST(CAST (doc AS NUMERIC(19,4)) AS INT) AS NumNFiscal, emissor, codigof, quant, '
    + 'e_orig, forn_cli, tp_ordem, tp_emissor FROM  nfiscal WHERE ' +
    ' (SUBSTR(DTOS(data),1,6) BETWEEN ' +
    QuotedStr(FormatDateTime('yyyymm', ofrmFiltro.dtData1.Date)) + ' and ' +
    QuotedStr(FormatDateTime('yyyymm', ofrmFiltro.dtData2.Date)) + ') ' +
    ' AND (alltrim(emissor) = ''20'') ' + ' ORDER BY NumNFiscal ';

  adoPegNumero := TADODataSet.Create(self);
  adoPegNumero := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoPegNumero);

  AdoPegNFs := TADODataSet.Create(self);
  with AdoPegNFs do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Nome';
      DataType := ftString;
      Size := 58;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'NATOP';
      DataType := ftString;
      Size := 25;
    end;
    { with FieldDefs.AddFieldDef do
      begin
      Name := 'INDPAG';
      DataType := ftString;
      Size := 10;
      end; }
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Evento';
      DataType := ftString;
      Size := 30;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'NFiscal';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'VlrNF';
      DataType := ftFloat;
    end;
  //codigof
    with FieldDefs.AddFieldDef do
    begin
      Name := 'CFOP';
      DataType := ftString;
      Size := 10;
    end;


    // destino
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_CNPJ';
      DataType := ftString;
      Size := 14;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_TPDOC';
      DataType := ftString;
      Size := 4;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEST_NOME';
      DataType := ftString;
      Size := 50;
    end;



    with FieldDefs.AddFieldDef do
    begin
      Name := 'ObsEvento';
      DataType := ftString;
      Size := 600;
    end;


    { with FieldDefs.AddFieldDef do
      begin
      Name := 'TIPOEMI';
      DataType := ftString;
      Size := 10;
      end; }

  end;
  AdoPegNFs.CreateDataSet;

  Lista := TStringList.Create;
  Eventos := TStringList.Create;

  { FindFirst searches the directory given by Path for the first entry that
    matches the filename given by Path and the attributes given by Attr. The
    result is returned in the search record given by SearchRec. The return
    value is zero if the function was successful. Otherwise the return value
    is a system error code. After calling FindFirst, always call FindClose.
    FindFirst is typically used with FindNext and FindClose as follows:

    Result := FindFirst(Path, Attr, SearchRec);
    while Result = 0 do
    begin
    ProcessSearchRec(SearchRec);
    Result := FindNext(SearchRec);
    end;
    FindClose(SearchRec);

    where ProcessSearchRec represents user-defined code that processes the
    information in a search record. }
  ACBrNFe1.NotasFiscais.clear;
  if FindFirst(ACBrNFe1.Configuracoes.Arquivos.PathNFe + '\' + '*.XML',
    faAnyFile, SR) = 0 then

  begin

    repeat

      if SR.Attr <> 0 then
      begin
        incremento := 0;
        if (Pos('-procNfe', SR.Name) <> 0) or
          (Pos('-procEventoNfe', SR.Name) <> 0) then
        begin
          if (Pos('-procEventoNfe', SR.Name) <> 0) then
            incremento := 7;
          cUF := copy(SR.Name, incremento + 1, 2);
          aa := copy(SR.Name, incremento + 3, 2);
          mm := copy(SR.Name, incremento + 5, 2);
          CNPJ := copy(SR.Name, incremento + 7, 14);
          modelo := copy(SR.Name, incremento + 21, 2);
          serie := copy(SR.Name, incremento + 23, 3);
          nf := copy(SR.Name, incremento + 26, 9);

          if (cUF = cUF_pad) and (CNPJ = CNPJ_pad) and
            (((aa + mm) >= anomes_ini) and ((aa + mm) <= anomes_fim)) then
          begin
            {if (strtoint(nf) = 688) then
            begin
              if incremento = 0 then
                Lista.Add(SR.Name)
              else
                Eventos.Add(SR.Name)
            end
            else
            begin }
             // adoPegNumero.Filter := 'NumNFiscal = ' + inttostr(strtoint(nf));
             // adoPegNumero.Filtered := true;
             // if adoPegNumero.RecordCount = 0 then
             // begin
                if incremento = 0 then
                  Lista.Add(SR.Name)
                else
                  Eventos.Add(SR.Name)
              //end;
            //end;
          end;
        end;
      end;
    until FindNext(SR) <> 0;

    FindClose(SR);

  end;

  for i := 0 to Lista.Count - 1 do
  begin
    ACBrNFe1.NotasFiscais.LoadFromFile(ACBrNFe1.Configuracoes.Arquivos.PathNFe +
      '\' + Lista[i]);

    { ACBrNFe1.EventoNFe.Evento.Clear;
      ACBrNFe1.EventoNFe.idLote := StrToInt(idLote) ;
      with ACBrNFe1.EventoNFe.Evento.Add do
      begin
      infEvento.dhEvento := now;
      infEvento.tpEvento := teCancelamento;
      infEvento.detEvento.xJust := vAux;
      end;
      ACBrNFe1.EnviarEventoNFe(StrToInt(idLote));
    }

    with ACBrNFe1.NotasFiscais[ACBrNFe1.NotasFiscais.Count - 1].NFe do
    begin
      if not((Ide.dEmi >= ofrmFiltro.dtData1.Date) and
        (Ide.dEmi <= ofrmFiltro.dtData2.Date)) then
        continue;


      for j := 0 to Eventos.Count - 1 do
      begin
        if (copy(Lista[i], 1, 35) = copy(Eventos[j], 7 + 1, 35)) then
          ACBrNFe1.EventoNFe.LerXML(ACBrNFe1.Configuracoes.Arquivos.PathNFe +
            '\' + Eventos[j])
      end;

      AdoPegNFs.Insert;

      AdoPegNFs.fieldbyName('NOME').asString := Lista[i];
      AdoPegNFs.fieldbyName('NATOP').asString := Ide.natOp;
      // AdoPegNFs.fieldbyName('INDPAG').asString :=
      // GetEnumName(TypeInfo(TpcnIndicadorPagamento), integer(Ide.indPag));
      AdoPegNFs.fieldbyName('NFISCAL').AsInteger := Ide.nNF;

      AdoPegNFs.fieldbyName('DEST_CNPJ').asString :=Dest.CNPJCPF;
      if (Length(AdoPegNFs.fieldbyName('DEST_CNPJ').asString) > 11) then
          AdoPegNFs.fieldbyName('DEST_TPDOC').asString := 'CNPJ'
      else if (Length(AdoPegNFs.fieldbyName('DEST_CNPJ').asString) > 1) then
          AdoPegNFs.fieldbyName('DEST_TPDOC').asString := 'CPF'
     else
        AdoPegNFs.fieldbyName('DEST_TPDOC').asString := '';
     if (Dest.idEstrangeiro <> '') then
        AdoPegNFs.fieldbyName('DEST_CNPJ').asString := Dest.idEstrangeiro;
                              //              Dest.
      AdoPegNFs.fieldbyName('DEST_NOME').asString :=Dest.xNome;
      //AdoPegNFs.fieldbyName('DEST_TPDOC').asString := Ide.idDest;
    //  Dest.idEstrangeiro;
     // if (Dest.idEstrangeiro <> '') then


     // AdoPegNFs.fieldbyName('VlrNF').AsFloat := ;



      // AdoPegNFs.fieldbyName('TIPOEMI').asString :=
      // GetEnumName(TypeInfo(TpcnTipoEmissao), integer(Ide.tpEmis));

      // informações que preciso
      // valor nf
      // cliente : codigo emitente
      // faz :=




      ACBrNFe1.EventoNFe.idLote := ACBrNFe1.NotasFiscais.Count - 1;
      for j := 0 to ACBrNFe1.EventoNFe.Evento.Count - 1 do
      begin
        // if (ACBrNFe1.EventoNFe.Evento.Items[j]
        // .InfEvento.tpEvento = teCancelamento) then
        AdoPegNFs.fieldbyName('Evento').asString :=
          ACBrNFe1.EventoNFe.Evento.Items[j].InfEvento.DescEvento;
        if  (ACBrNFe1.EventoNFe.Evento.Items[j].InfEvento.tpEvento = teCancelamento) then
             AdoPegNFs.fieldbyName('ObsEvento').asString :=
              UTF8Encode(ACBrNFe1.EventoNFe.Evento.Items[j].InfEvento.detEvento.xJust)
        else
        begin
            AdoPegNFs.fieldbyName('ObsEvento').asString :=
              UTF8Encode(ACBrNFe1.EventoNFe.Evento.Items[j].InfEvento.detEvento.xCorrecao);
        end;

        // ACBrNFe1.EventoNFe.Evento.Items[j].
          //  FCorrecao: String;     // Carta de Correção
   // FCondUso: String;      // Carta de Correção
   // FnProt: String;        // Cancelamento
  //  FxJust: String;        // Cancelamento e Manif. Destinatario

      end;
      ACBrNFe1.EventoNFe.Evento.clear;


      // ACBrNFe1.NotasFiscais[ACBrNFe1.NotasFiscais.Count-1].EventoNFe.

      { // Ide.natOp
        '  Nat.Op.:' + Ide.natOp + ' IndPag ' +
        GetEnumName(TypeInfo(TpcnIndicadorPagamento), integer(Ide.indPag)) +
        // Ide.indPag    := ipVista;// := ipVista;
        ' Modelo ' + inttostr(Ide.modelo) + // := 55;
        ' Serie ' + inttostr(Ide.serie) + // := 1;
        ' NF ' + inttostr(Ide.nNF) + // := StrToInt(NumNFe);
        ' dEmi ' + DateTostr(Ide.dEmi) + // := Date;
        ' dsaiEnt ' + DateTostr(Ide.dSaiEnt) + // := Date;
        ' Ide.hSaiEnt ' + TimetoStr(Ide.hSaiEnt) + // := Now;
        '  Ide.tpNF ' + inttostr(integer(Ide.tpNF)) + // := tnSaida;
        '  Ide.tpEmis ' + inttostr(integer(Ide.tpEmis)) +
        // := TpcnTipoEmissao(cbFormaEmissao.ItemIndex); ;
        '  Ide.tpAmb  ' + inttostr(integer(Ide.tpAmb)) +
        // := taHomologacao;  //Lembre-se de trocar esta variável quando for para ambiente de produção
        '  Ide.verProc  ' + Ide.verProc + '  Ide.cUF ' + inttostr(Ide.cUF) +
        // := NotaUtil.UFtoCUF(edtEmitUF.Text);
        ' Ide.cMunFG ' + inttostr(Ide.cMunFG) +
        // := StrToInt(edtEmitCodCidade.Text);
        ' Ide.finNFe ' + inttostr(integer(Ide.finNFe)); // := fnNormal;
      }

    end;

    AdoPegNFs.Post;
  end;

  onovos := TListaNovos.Create(self);
  ofiltro := TAdoFiltroEspecial.Create(self);
  ofiltro.oTable := AdoPegNFs;
  onovos.InibeRadioGroup1 := true;
  onovos.BuscaAuto := false;
  onovos.incremento_tam := 6;

  onovos.cabecalhos.Add('Lista de NF');
  onovos.cabecalhos.Add('NFiscal e');
  onovos.Campos.Add('NOME');
  onovos.cabecalhos.Add('NatOp');
  onovos.Campos.Add('NatOp');
  onovos.cabecalhos.Add('n.NFiscal');
  onovos.Campos.Add('NFISCAL');
  onovos.cabecalhos.Add('Tipo ');
  onovos.Campos.Add('DEST_TPDOC');
  onovos.cabecalhos.Add('Doc Destino');
  onovos.Campos.Add('DEST_CNPJ');
  onovos.cabecalhos.Add('Destinatario');
  onovos.Campos.Add('DEST_NOME');

  // onovos.cabecalhos.Add('TipoEmissao');
  // onovos.Campos.Add('TIPOEMI');

  // onovos.cabecalhos.Add('INDPAG');
  // onovos.Campos.Add('INDPAG');

  onovos.cabecalhos.Add('Evento');
  onovos.Campos.Add('Evento');
  onovos.cabecalhos.Add('ObsEvento');
  onovos.Campos.Add('ObsEvento');



  AdoPegNFs := onovos.AdoPegNotasFiscais(ofiltro);

  { OpenDialog1.Title := 'Selecione a NFE';
    OpenDialog1.DefaultExt := '*.XML';
    OpenDialog1.Filter :=
    'Arquivos Arquivos XML (*.XML)|*.XML|NFE (*-nfe.XML)|*-nfe.XML|Todos os Arquivos (*.*)|*.*';
    OpenDialog1.InitialDir := ACBrNFe1.Configuracoes.Arquivos.PathNFe;
    if OpenDialog1.Execute then
    begin
    ACBrNFe1.NotasFiscais.clear;
    ACBrNFe1.NotasFiscais.LoadFromFile(OpenDialog1.FileName);

    end;
  }

  { ACBrNFe1.NotasFiscais.LoadFromFile(ACBrNFe1.Configuracoes.Arquivos.PathNFe +'\'+SR.Name);
    with ACBrNFe1.NotasFiscais[ACBrNFe1.NotasFiscais.Count-1].NFe do
    begin

    if (Ide.dEmi >= ofrmFiltro.dtData1.Date) and
    (Ide.dEmi <= ofrmFiltro.dtData1.Date)


    //
    //end; }

  adoPegNumero.Destroy;
end;

{

  cUF	Código da UF do emitente do Documento Fiscal	02 caracteres
  AAMM	Ano e Mês de emissão da NFe	04 caracteres
  CNPJ	CNPJ do emitente	14 caracteres
  mod	Modelo do Documento Fiscal	02 caracteres
  serie	Série do Documento Fiscal	03 caracteres
  nNF	Número do Documento Fiscal	09 caracteres
  cNF	Código Numérico que compõe a Chave de Acesso	09 caracteres
  cDV	Dígito Verificador da Chave de Acesso	01 caracter
  Com exceção do código numérico da chave de acesso e do dígito verificador, os demais campos são gerados pelas informações da base de dados.
  Para compor a chave da NFe gerada no XML, foi disponibilizado um algoritmo que faz a inversão do número da Nota Fiscal. Exemplo: Nº 135000002 fica 864999997, pois:
  Nº NF Conversão para chave
  0 = 9
  1 = 8
  2 = 7
  3 = 6
  4 = 5
  5 = 4
  6 = 3
  7 = 2
  8 = 1
  9 = 0


}


// const
// TIPOPRODFISCAL = 8;

procedure TFrmFiscal_modificado.Configure_Inicial;
begin
  pgGeral.Visible := false;
  with oEncapsulaFiscais do
  begin

    oMestre.DBGrid.DataSource := dsMestre;
    oItens.DBGrid.DataSource := dsItens;

    DBGMestre.DataSource := dsMestre;
    DBGItens.DataSource := dsItens;

    dsdados := dsMestre;

    oMestre.ConfigureDBGrid;
    // oMestre.DBGrid.Columns[TIPOPRODFISCAL].Title.Alignment :=
    // taLeftJustify;
    // oMestre.DBGrid.Columns[TIPOPRODFISCAL].Width :=
    // (oMestre.Campos.tamanho[TIPOPRODFISCAL] * 6);
    // oMestre.DBGrid.Columns[TIPOPRODFISCAL].Alignment := taLeftJustify;

    oItens.ConfigureDBGrid;

    with DBGMestre do
    begin

      Left := ((DBGMestre.parent.Width - Width) div 2) - 1;
    end;

    with DBGItens do
    begin

      Left := ((DBGItens.parent.Width - Width) div 2) - 1;
    end;

    oMestre.oTable.First;
    oMestre.DBGrid.Refresh;
    oItens.DBGrid.Refresh;

    oMestre.ColocaTotal;
    oItens.ColocaTotal;

  end;
  MonteEdits;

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

  pgGeral.Visible := true;
  lbPeriodo.caption := 'Periodo:' + oEncapsulaFiscais.Periodo;

  oEncapsulaFiscais.oMestre.DBGrid.SetFocus;

end;

procedure TFrmFiscal_modificado.ConsultarExecute(Sender: TObject);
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
    oEncapsulaFiscais.Consulte;
    Configure_Inicial;
  end;

end;

procedure TFrmFiscal_modificado.ConsultarUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmFiscal_modificado.Mst_DataExit(Sender: TObject);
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

procedure TFrmFiscal_modificado.SetEdit_AtualTotal(Sender: TField;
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

procedure TFrmFiscal_modificado.Change_AtualTotal(Sender: TField);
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

procedure TFrmFiscal_modificado.tblItensProdSetText(Sender: TField;
  const Text: String);
begin
  if DBCBProdutos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBProdutos.Items.Objects[DBCBProdutos.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_modificado.tblCodigoFiscalSetText(Sender: TField;
  const Text: String);
begin
  if DBCBCodigoFiscal.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBCodigoFiscal.Items.Objects
      [DBCBCodigoFiscal.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_modificado.tblDestinoSetText(Sender: TField;
  const Text: String);
begin
  if DBCBDestino.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBDestino.Items.Objects[DBCBDestino.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_modificado.tblOrigemSetText(Sender: TField;
  const Text: String);
begin
  if DBCBOrigem.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBOrigem.Items.Objects[DBCBOrigem.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmFiscal_modificado.DocumentoEnter(Sender: TObject);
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

procedure TFrmFiscal_modificado.DocumentoValide(Sender: TField);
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
        if (recno = fieldbyName('ID').AsInteger) then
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
      (DataSet as TADODataSet).fieldbyName('ID').AsInteger)

    then
      raise ERangeError.CreateFmt('Nota Já Lancada', []);
  end;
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

procedure TFrmFiscal_modificado.DBCBOrigemEnter(Sender: TObject);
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
              tdesc := fieldbyName('DESC').asString
            else if (fieldbyName('TIPO').asString = 'E') then
            begin
              tvet := Descomprime(trim(fieldbyName('CENTROS').asString));
              for i := 0 to tvet.Count - 1 do
              begin
                if length(tvet[i]) > 2 then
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

procedure TFrmFiscal_modificado.DBCBDestinoEnter(Sender: TObject);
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
              tdesc := fieldbyName('DESC').asString
            else if (fieldbyName('TIPO').asString = 'E') then
            begin
              tvet := Descomprime(trim(fieldbyName('CENTROS').asString));
              for i := 0 to tvet.Count - 1 do
              begin
                if length(tvet[i]) > 2 then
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
            fieldbyName('DESC').asString, OBJguarde);
          next;
        end;
        // Active := false;
      end;
    end;

  end;
  tvettodos.Free;

end;

procedure TFrmFiscal_modificado.Valide_TipoMov(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBTipo.ItemIndex = -1) then
      raise ERangeError.CreateFmt('Tipo Invalido', []);
  end;
end;

{ procedure TFrmFiscal.Valide_NF(Sender: TField);
  function EmissorExiste(tcampo:string;regAnt:LongInt):Boolean;
  var
  BMark : TBookMark;
  tindexName : string;
  tativo : boolean;
  begin
  result := false;
  try
  with dmtrab.tblnfiscal do
  begin
  tativo := Active;
  if Active = false then Active := true;
  BMark := GetBookmark;
  tindexname := IndexName;
  IndexName := 'INFIS3';
  //     AddIndex('INFIS3','EMISSOR+DOC+SUBS(DTOS(DATA_EMI),1,6)',[ixExpression]);
  IndexDefs.Update;
  setkey;
  fieldbyName('DOC').asString := tcampo;
  fieldbyName('EMISSOR').asString := oEncapsulaFiscais.oMestre.oTable.FieldbyName('EMISSOR').asString;
  fieldbyName('DATA_EMI').asDAteTIme := oEncapsulaFiscais.oMestre.oTable.FieldbyName('DATA_EMI').asDAteTime;
  if gotokey then
  begin
  if (recno = regAnt) then
  result := false
  else
  result := true;
  end;
  if tativo then
  begin
  IndexName := tindexName;
  IndexDefs.Update;
  GotoBookmark(BMark);
  FreeBookmark(BMark);
  end
  else
  active := false;
  end;
  except
  on  EDBEngineError do EDBEngineError.CreateFmt('Erro db',[]);
  end;

  end;


  begin
  with Sender as TStringField do
  begin
  if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value,(DataSet as TTable1).recno) = true ) then
  begin
  raise EInvalidOp.CreateFmt('N.Fiscal já Existe',[]);
  end;
  end;

  end;
  ]

}

/// / NAVEGAÇÃO

procedure TFrmFiscal_modificado.DBGMestreEnter(Sender: TObject);
begin
  if (dsdados.DataSet <> nil) and (dsdados.DataSet.state in dsEditModes) and
    (dsdados.Name <> oEncapsulaFiscais.dsMestre.Name) then
    abort;

  (Sender as TDBGrid).color := clwhite;
  inherited;

  EditeDados := EditeMestre;
  dsdados := oEncapsulaFiscais.dsMestre;

end;

procedure TFrmFiscal_modificado.tsMestreEnter(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmFiscal_modificado.tsMestreExit(Sender: TObject);
begin

  (Sender as TTabSheet).HighLighted := false;
end;

procedure TFrmFiscal_modificado.DBGMestreKeyPress(Sender: TObject;
  var Key: Char);
begin

  if (Key in [#32 .. #255]) then
  begin
    ToolButton3.Click;
  end;

end;

procedure TFrmFiscal_modificado.tsItensEnter(Sender: TObject);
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

procedure TFrmFiscal_modificado.tsItensExit(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := false;

end;

procedure TFrmFiscal_modificado.ImprimeExecute(Sender: TObject);

var
  oImprime: TObjImprime;
begin
  if (dsdados.DataSet as TADODataSet).Name <> 'TabMestre' then
    exit;
  oImprime := TObjImprime.Create;
{$IFDEF MLSA}
  oImprime.empresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libanio Agric. S.A.';
{$ELSE}
  oImprime.empresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}

  // dtData1.Date := UltimodiaMes(Date); //EncodeDate(Ano,Mes,Dia);

  oImprime.Cabecalho := 'Listagem NFs pela Emissão';
  oImprime.DBGrid := oEncapsulaFiscais.oMestre.DBGrid;
  oImprime.TotalImp := oEncapsulaFiscais.oMestre.Campos.Total
    [oEncapsulaFiscais.oMestre.Campos.IndexOf('VALOR')];

  oImprime.ImprimeDBGrid;
  oImprime.Destroy;

end;

procedure TFrmFiscal_modificado.ImprimeUpdate(Sender: TObject);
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

procedure TFrmFiscal_modificado.QuantValide(Sender: TField);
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
  str := 'SELECT * FROM VENDAS WHERE ' + ' (PROD = ''' +
    oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD').asString + ''') AND ' +
    ' (CONT = ''' + copy(oEncapsulaFiscais.oItens.oTable.fieldbyName('CONT')
    .asString, 5, 3) + ''') AND ' + ' (SAFRA = ''' +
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

procedure TFrmFiscal_modificado.tblContratoSetText(Sender: TField;
  const Text: String);
begin
  if DBCBSdoContratos.Items.IndexOf(Text) <> -1 then
  begin
    (Sender as TStringField).value :=
      TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).tdoc;
    oEncapsulaFiscais.oItens.oTable.fieldbyName('PROD_TP').AsInteger :=
      TObjDoc(DBCBSdoContratos.Items.Objects
      [DBCBSdoContratos.Items.IndexOf(Text)]).tipo;
    oEncapsulaFiscais.oItens.oTable.fieldbyName('CERTIF').AsInteger :=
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

procedure TFrmFiscal_modificado.DBCBSdoContratoEnter(Sender: TObject);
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
                  OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
                  OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
                  OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
                  OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
                OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
                OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
                  OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
                  OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
                    OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
                    OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
              OBJguarde.tipo := fieldbyName('PROD_TP').AsInteger;
              OBJguarde.certif := fieldbyName('CERTIF').AsInteger;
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
  velhoCursor: TCursor;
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
      .AsInteger;
    OBJguarde.certif := oEncapsulaFiscais.oItens.oTable.fieldbyName('CERTIF')
      .AsInteger;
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

procedure TFrmFiscal_modificado.tblSdoCOntratoGetText(Sender: TField;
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

procedure TFrmFiscal_modificado.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) then // pecando por excesso
  begin
    EditeDados.Edite;
    dsdados.Edit;
  end;

end;

procedure TFrmFiscal_modificado.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and not(dsdados.DataSet.state in [dsEdit])
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFiscal_modificado.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeDados <> nil then
  begin
    EditeDados.Inserte;
    dsdados.DataSet.Insert;

  end;

end;

procedure TFrmFiscal_modificado.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and
      not(dsdados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmFiscal_modificado.DataSetDelete1Execute(Sender: TObject);
begin
  dsdados.DataSet.delete;
end;

procedure TFrmFiscal_modificado.DataSetDelete1Update(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and
      not(dsdados.DataSet.bof and dsdados.DataSet.eof) and
      not(dsdados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_modificado.DataSetPost1Execute(Sender: TObject);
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

procedure TFrmFiscal_modificado.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmFiscal_modificado.DataSetCancel1Execute(Sender: TObject);
begin
  dsdados.DataSet.Cancel;
end;

procedure TFrmFiscal_modificado.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    (Sender as TAction).enabled := dsdados.DataSet.Active and
      dsdados.DataSet.CanModify and (dsdados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

end.
