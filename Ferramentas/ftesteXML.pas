unit ftesteXML;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.DB, Vcl.Grids, Vcl.DBGrids,
  Vcl.DBCtrls,
  Vcl.ExtCtrls, Vcl.Buttons, ComObj, MSXML, Xml.xmldom, Xml.XMLIntf,
  Xml.Win.msxmldom, Xml.XMLDoc, Vcl.StdCtrls, class_xml, ntableado,
  Vcl.ComCtrls,
  Vcl.DBActns, System.Actions, adodb, Vcl.ActnList, Vcl.ImgList, Vcl.ToolWin,
  funcoes_server, funcoes_edite, funcoes_conversao, AcroPDFLib_TLB, Acrobat_TLB,
  Vcl.OleServer, Eventos_SetGet_Text, funcoes_prev, Vcl.StdActns, Clipbrd,
  metodoexposto, JSON, funcoes_uti;

type
  TfrmTesteXML = class(TForm)
    Panel1: TPanel;
    dsMestre: TDataSource;
    OpenDialog1: TOpenDialog;
    dsMaterial: TDataSource;
    SpeedButton2: TSpeedButton;
    PageControl1: TPageControl;
    tsAlmoxarifado: TTabSheet;
    tsGerencial: TTabSheet;
    DsDados: TDataSource;
    ImageList1: TImageList;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Sair: TDataSetInsert;
    Consulta: TDataSetInsert;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton15: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton9: TToolButton;
    ToolButton1: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton17: TToolButton;
    ToolButton2: TToolButton;
    pnAlmoxarifado: TPanel;
    pnGerencial: TPanel;
    DBGAlmoxarifado: TDBGrid;
    DBGGerencial: TDBGrid;
    pnEdite: TPanel;
    dsAlmoxarifado: TDataSource;
    dsGerencial: TDataSource;
    NewAlmox: TDataSetInsert;
    ToolButton10: TToolButton;
    pcItens: TPageControl;
    tsItensMaterial: TTabSheet;
    dbgMaterial: TDBGrid;
    tsItensAlmox: TTabSheet;
    DBGItensAlmox: TDBGrid;
    dsItensAlmox: TDataSource;
    tsItensGerencial: TTabSheet;
    DBGItensGerencial: TDBGrid;
    dsItensgerencial: TDataSource;
    EditCopy1: TEditCopy;
    EditPaste1: TEditPaste;
    Memo1: TMemo;
    ToolButton8: TToolButton;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    ToolButton14: TToolButton;
    Dataset_transfere: TDataSetInsert;
    ToolButton16: TToolButton;
    Dataset_nfsGerencial: TDataSetInsert;
    pcMestre: TPageControl;
    tsMestre: TTabSheet;
    Panel3: TPanel;
    DBGMestre: TDBGrid;
    tsPagar: TTabSheet;
    pnAPagar: TPanel;
    DBGPagamento: TDBGrid;
    dsPagamento: TDataSource;
    sbPagar: TStatusBar;
    lbFornecedor: TLabel;
    lbValor: TLabel;
    ToolButton18: TToolButton;
    ToolButton19: TToolButton;
    lbData: TLabel;

    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    // procedure FormClose(Sender: TObject; var Action: TCloseAction);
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
    procedure DBGMestreEnter(Sender: TObject);
    procedure dbgMaterialEnter(Sender: TObject);
    procedure DBGGerencialEnter(Sender: TObject);
    procedure DBGAlmoxarifadoEnter(Sender: TObject);
    procedure NewAlmoxUpdate(Sender: TObject);
    procedure NewAlmoxExecute(Sender: TObject);
    procedure EditPaste1Execute(Sender: TObject);
    procedure EditPaste1Update(Sender: TObject);
    procedure EditCopy1Update(Sender: TObject);
    procedure EditCopy1Execute(Sender: TObject);
    procedure DBGItensAlmoxEnter(Sender: TObject);
    procedure DBGItensGerencialEnter(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure tsItensAlmoxEnter(Sender: TObject);
    procedure tsItensGerencialEnter(Sender: TObject);
    procedure Dataset_transfereUpdate(Sender: TObject);
    procedure Dataset_transfereExecute(Sender: TObject);
    procedure Dataset_nfsGerencialUpdate(Sender: TObject);
    procedure Dataset_nfsGerencialExecute(Sender: TObject);
    procedure DBGPagamentoEnter(Sender: TObject);
    procedure DBGItensGerencialExit(Sender: TObject);
    procedure DBGItensAlmoxExit(Sender: TObject);

  private
    oMestre, oMaterial, oAlmoxarifado, oGerencial,
      oPagamento: TAdoFiltroEspecial;

    oItensAlmoxarifado, oItensGerencial: TAdoFiltroEspecial;
    QrPagamento, QrAlmoxarifado, QrGerencial: TAdoDataset;

    QrItensAlmoxarifado, QrItensGerencial: TAdoDataset;

    { Private declarations }
    EditeDados, EditeMestre, EditeMateriais, EditeAlmoxarifado, EditeCentro,
      EditePagamento: TArmeEdicao;

    ID_PAGAMENTO, ID_ALMOX, ID_GERENCIAL, ID_ITENSGERENCIAL,
      ID_ITENSALMOXARIFADO: integer;

    dbcomboConta, dbcbsetores, dbcbcentro, dbcbQuadra: TDBComboBox;
    dbCbModelo, dbCbServicos, DBCBBAncos: TDBComboBox;
    dbcbItemsMat, DBCBGlebas, DBCBQuadras, DBCBTipo, DBCBDeposito: TDBComboBox;

    // dbCbModelo_Alm, dbCbServicos_Alm, dbcbsetores_Alm, DBCBGlebas_Alm
    // : TDBComboBox;

    cbTipoMov: TComboBox;
    sbNovo: TButton;

    procedure MonteEdite;
    procedure Filtro_Material(DataSet: TDataSet);
    procedure Filtro_ItensGerencial(DataSet: TDataSet);
    procedure Filtro_ItensAlmoxarifado(DataSet: TDataSet);

    procedure ComboBoxValideConta(Sender: TField);
    procedure ComboBoxValideItemsMat(Sender: TField);

    procedure Mov_PgRcAfterPost(DataSet: TDataSet);
    procedure Mov_PgRcBeforePost(DataSet: TDataSet);

    procedure Mov_FinBeforePost(DataSet: TDataSet);
    procedure Mov_FinAfter(DataSet: TDataSet);
    procedure Mov_FinBeforeDelete(DataSet: TDataSet);
    procedure Mov_FinBeforeCancel(DataSet: TDataSet);
    procedure Mov_FinAfterCancel(DataSet: TDataSet);

    // oTable.BeforeCancel := TFinancMethodo.tblMovFinBeforeCancel;
    // oTable.AfterCancel := TFinancMethodo.tblMovFinAfterCancel;

    procedure oMaterialBeforePost(DataSet: TDataSet);

    procedure GerencialBeforePost(DataSet: TDataSet);
    procedure GerencialBeforeDelete(DataSet: TDataSet);
    procedure GerencialAfterPost(DataSet: TDataSet);

    procedure AlmoxarifadoNewRecord(DataSet: TDataSet);
    procedure GerencialNewRecord(DataSet: TDataSet);

    procedure PagamentoNewRecord(DataSet: TDataSet);

    procedure ItemsGerencialNewRecord(DataSet: TDataSet);
    procedure ItemsAlmoxarifadoNewRecord(DataSet: TDataSet);

    procedure ItemsBeforePost(DataSet: TDataSet);
    procedure ItemsBeforeDelete(DataSet: TDataSet);


    // procedure ItemsGerencialBeforePost(DataSet: TDataSet);

    procedure ItemsMatSetText(Sender: TField; const Text: String);

    procedure tblModeloCodSetText(Sender: TField; const Text: String);

    procedure Valide_RangeDetalhe(Sender: TField);

    procedure Change_AtualTotal(Sender: TField);

    procedure DBCbModeloEnter(Sender: TObject);
    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);

    procedure DBCBGlebasChange(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);

    { procedure DBcbModeloChange_alm(Sender: TObject);
      procedure DBCBGlebasEnter_Alm(Sender: TObject);
      procedure DBCBSetoresChange_Alm(Sender: TObject);
    }
    procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblBancosSetText(Sender: TField; const Text: String);

    procedure SetEdit_PonhaValor(Sender: TField; const Text: String);

    procedure DEPOSITOSetText(Sender: TField; const Text: String);
    procedure Valide_Deposito(Sender: TField);

    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);
    procedure Valide_Quadra(Sender: TField);
    procedure Valide_Quant(Sender: TField);
    procedure ComboBoxValideBco(Sender: TField);

  public
    { Public declarations }
    oClassXml: TClassXml;

  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
  end;

var
  frmTesteXML: TfrmTesteXML;

const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;
  TAM_DEPOSITO = 2;
  TAM_BANCOS = 2;

implementation

uses u_dmadofinan, fCadEstoque;
{$R *.dfm}

procedure TfrmTesteXML.FormCreate(Sender: TObject);
var
  objGuarde: TObjDOc;
  tcod: string;
begin

  pcMestre.TabIndex := 0;
  tsItensGerencial.TabVisible := false;
  tsItensAlmox.TabVisible := false;
  DsDados := TDataSource.Create(self);

  dbcomboConta := TDBComboBox.Create(self);
  with dbcomboConta do
  begin
    Visible := false;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbcbItemsMat := TDBComboBox.Create(self);
  with dbcbItemsMat do
  begin
    CharCase := ecUpperCase;
    Visible := false;
    Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbCbModelo := TDBComboBox.Create(self);
  with dbCbModelo do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
    CharCase := ecUpperCase;
    onChange := DBcbModeloChange;
    // onEnter := DBCbModeloEnter;

  end;

  { dbCbModelo_Alm := TDBComboBox.Create(self);
    with dbCbModelo_Alm do
    begin
    Visible := false;
    Width := 250;
    Height := 21;
    parent := self;
    CharCase := ecUpperCase;
    onChange := DBcbModeloChange_alm;
    end;
  }
  DBCBTipo := TDBComboBox.Create(self);
  with DBCBTipo do
  begin
    parent := self;
    Visible := false;

    Left := 384;
    Top := 75;
    Width := 250;
    Height := 21;
  end;

  dbCbServicos := TDBComboBox.Create(self);
  with dbCbServicos do
  begin
    parent := self;
    Visible := false;
    Left := 115;
    Top := 126;
    Width := 235;
    Height := 21;
    OnEnter := DBCbServicosEnter;

  end;

  { dbCbServicos_Alm := TDBComboBox.Create(self);
    with dbCbServicos_Alm do
    begin
    parent := self;
    Visible := false;
    Left := 115;
    Top := 126;
    Width := 235;
    Height := 21;
    OnEnter := DBCbServicosEnter;

    end;
  }
  DBCBDeposito := TDBComboBox.Create(self);
  with DBCBDeposito do
  begin
    parent := self;
    Visible := false;
    Left := 88;
    Top := 184;
    Width := 250;
    Height := 21;
  end;

  dbcbsetores := TDBComboBox.Create(self);
  with dbcbsetores do
  begin
    CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
    onChange := DBCBSetoresChange;
  end;

  DBCBGlebas := TDBComboBox.Create(self);
  with DBCBGlebas do
  begin
    Left := 287;
    Top := 107;
    Width := 183;
    Height := 21;
    Visible := false;
    parent := self;
    onChange := DBCBGlebasChange;
    OnEnter := DBCBGlebasEnter;
  end;

  DBCBBAncos := TDBComboBox.Create(self);
  With DBCBBAncos do
  begin
    Visible := false;
    parent := self;

    Items.clear;
    Sorted := True;

    CharCase := ecUpperCase;
  end;
  Dmadofinan.AtualQuery('BANCOS');
  with Dmadofinan.QrBancos do
  begin
    First;
    DBCBBAncos.Items.clear;
    while not eof do
    begin
      DBCBBAncos.Items.Add(ConvertaStrZero(FieldbyName('NBANCO').asString, 2) +
        ' ' + FieldbyName('NOME_BANCO').asString);
      next;
    end;
    // Active := false;
  end;

  Dmadofinan.AtualQuery('TIPOMOV');
  with Dmadofinan.QrTipoMov do
  begin
    // if active = false then active := true;
    First;
    DBCBTipo.Items.clear;
    while not eof do
    begin
      DBCBTipo.Items.Add(uppercase(FieldbyName('DESCRICAO').asString));
      next;
    end;
  end;

  DBCBQuadras := TDBComboBox.Create(self);
  with DBCBQuadras do
  begin
    Left := 0;
    Top := 125;
    Width := 145;
    Height := 21;
    Visible := false;
    parent := self;
    OnEnter := DBCBQuadrasEnter;
  end;

  Dmadofinan.AtualQuery('PLACON');
  with Dmadofinan.QrPesqDesc2 do
  begin
    // open;
    filtered := false;
    First;
    dbcomboConta.Items.clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('NUMCONTA').asString;
      dbcomboConta.Items.AddObject(FieldbyName('Desc2').asString, objGuarde);
      next;
    end;
    filtered := false;
  end;

  Dmadofinan.AtualQuery('MODELO');
  with Dmadofinan.QrModelo do
  begin
    // if active = false then active := true;
    filtered := false;
    First;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('NUM').asString;
      dbCbModelo.Items.AddObject(FieldbyName('Descricao').asString, objGuarde);
      // dbCbModelo_Alm.Items.AddObject(fieldbyName('Descricao').asString,
      // objGuarde);
      next;
    end;
    First;
  end;

  // preenche Depósitos
  Dmadofinan.AtualQuery('ARMAZEM');
  with Dmadofinan.QrDeposito do
  begin
    // if active = false then active := true;
    First;
    DBCBDeposito.Items.clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('COD').asString;

      DBCBDeposito.Items.AddObject(FieldbyName('COD').asString + ' ' +
        FieldbyName('NOME_DEP').asString, objGuarde);
      next;
    end;
    // Active := false;
  end;

  Dmadofinan.AtualQuery('SETORES');
  with Dmadofinan.Qrsetores do
  begin
    // if active = false then active := true;
    filtered := false;
    First;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('COD').asString;
      dbcbsetores.Items.AddObject(FieldbyName('COD').asString + ' ' +
        FieldbyName('Desc').asString, objGuarde);
      next;
    end;
  end;
  Dmadofinan.AtualQuery('CADEST');
  with Dmadofinan.QrCadMat do
  begin
    // if active = false then active := true;
    filtered := false;
    First;
    dbcbItemsMat.Items.clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('COD').asString;
      objGuarde.tnum := FieldbyName('UNID').asString;
      dbcbItemsMat.Items.AddObject(FieldbyName('Descr').asString, objGuarde);
      next;
    end;
    // Active := false;
  end;

end;

const
  // Data_centro = 0;
  // Valor_centro = 1;
  Tipo_centro = 0;
  Modelo_centro = 1;
  Servico_centro = 2;
  Setor_centro = 3;
  Gleba_centro = 4;
  Quadra_centro = 5;

  // valor_Est = 1;
  // Quant_est = 2;
  Deposito_Est = 0;
  Setor_Est = 5 - 4;
  Gleba_est = 6 - 4;
  Modelo_est = 7 - 4;
  Servico_est = 8 - 4;

  mat_historico = 0;
  mat_sdo = 1;
  mat_unid = 2;
  mat_quant = 3;

  mat_codmat = 4;
  mat_unidnovo = 5;
  mat_quantnovo = 6;
  mat_valor = 7;

  DATA_pagar = 0;
  VALOR_pagar = 1;
  CONTA_pagar = 2;
  // FORN_pagar = 3;
  // HIST_pagar = 4;
  OBS_pagar = 3;

procedure TfrmTesteXML.FormDestroy(Sender: TObject);
begin
  if (EditeMestre <> nil) then
    EditeMestre.Destroy;
  if (EditeMateriais <> nil) then
    EditeMateriais.Destroy;
  if (EditeAlmoxarifado <> nil) then
    EditeAlmoxarifado.Destroy;
  if (EditeCentro <> nil) then
    EditeCentro.Destroy;
  if (EditePagamento <> nil) then
    EditePagamento.Destroy;

end;

procedure TfrmTesteXML.MonteEdite;
begin

  with dbcomboConta do
  begin
    Sorted := True;
    DataSource := oMestre.DbGrid.DataSource;
    CharCase := ecUpperCase;
    DataField := 'CREDITO';
    Field.onValidate := ComboBoxValideConta;
  end;

  with dbcbItemsMat do
  begin
    Sorted := True;
    DataSource := oMaterial.DbGrid.DataSource;
    DataField := 'CODMAT';
    CharCase := ecUpperCase;
    Field.onSetText := ItemsMatSetText;
    Field.onGetText := TGetSet.EstoqueDescGetText;
    Field.onValidate := ComboBoxValideItemsMat;
    // OnEnter :=  OnEnterDBCBItemsMat;
  end;

  with DBCBDeposito do
  begin
    Sorted := True;
    DataSource := oAlmoxarifado.DbGrid.DataSource;
    DataField := 'DEPOSITO';
    CharCase := ecUpperCase;
    Field.onSetText := DEPOSITOSetText;
  end;

  With DBCBBAncos do
  begin

    Sorted := True;
    DataSource := oPagamento.DbGrid.DataSource;
    DataField := 'CREDITO';
    CharCase := ecUpperCase;
    Field.onValidate := ComboBoxValideBco;
    Field.onSetText := tblBancosSetText;
  end;

  with dbCbModelo do
  begin
    DataField := 'NUM_MOD';
    CharCase := ecUpperCase;
    DataSource := oGerencial.DbGrid.DataSource;
    Field.onSetText := tblModeloCodSetText;
    Field.onValidate := Valide_Modelo;
  end;

  with dbCbServicos do
  begin
    DataSource := oGerencial.DbGrid.DataSource;
    DataField := 'CODSER';
    Sorted := True;
    CharCase := ecUpperCase;
    Field.onSetText := tblServicoCodSerSetText;
    // Field.onGetText := TgetSet.ServicoDescGetText;
    Field.onValidate := Valide_Servico;
  end;

  with DBCBTipo do
  begin
    Sorted := True;
    DataSource := oGerencial.DbGrid.DataSource;
    DataField := 'ICODSER';
    CharCase := ecUpperCase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  dbcbsetores.DataSource := oGerencial.DbGrid.DataSource;;
  dbcbsetores.DataField := 'SETOR';
  dbcbsetores.Field.onValidate := Valide_Setor;

  DBCBGlebas.DataSource := oGerencial.DbGrid.DataSource;;
  DBCBGlebas.DataField := 'GLEBA';
  DBCBGlebas.Field.onValidate := Valide_Gleba;

  DBCBQuadras.DataSource := oGerencial.DbGrid.DataSource;;
  DBCBQuadras.DataField := 'QUADRA';
  DBCBQuadras.Field.onValidate := Valide_Quadra;

  with EditeMestre do
  begin
    clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[2].Title.Caption;
    OEdite[Count - 1, 0] := dbcomboConta;

  end;

  EditeMestre.ArmeEdicao;

  with EditeMestre do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeMateriais do
  begin
    clear;

    Add('');
    Cabecalho[Count - 1, 0] := dbgMaterial.Columns[mat_historico].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(dbgMaterial.Columns[mat_historico]);

    Add('');
    Cabecalho[Count - 1, 0] := dbgMaterial.Columns[mat_quant].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(dbgMaterial.Columns[mat_quant]);

    Cabecalho[Count - 1, 1] := dbgMaterial.Columns[mat_valor].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(dbgMaterial.Columns[mat_valor]);

    Cabecalho[Count - 1, 2] := dbgMaterial.Columns[mat_unid].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(dbgMaterial.Columns[mat_unid]);

    Add('');
    // Cabecalho[Count - 1, 0] := 'Material';
    // OEdite[Count - 1, 0] := sbNovo;

    Cabecalho[Count - 1, 0] := dbgMaterial.Columns[mat_codmat].Title.Caption;
    OEdite[Count - 1, 0] := dbcbItemsMat;

    Add('');

    Cabecalho[Count - 1, 0] := dbgMaterial.Columns[mat_quantnovo].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(dbgMaterial.Columns[mat_quantnovo]);

    Cabecalho[Count - 1, 1] := dbgMaterial.Columns[mat_unidnovo].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(dbgMaterial.Columns[mat_unidnovo]);

  end;

  EditeMateriais.ArmeEdicao;

  // linha 0 , posicao 0
  EditeMateriais.OEdite[0, 0].TabStop := false;
  // linha 1 , posicao 0
  EditeMateriais.OEdite[1, 0].TabStop := false;
  // linha 1 , posicao 1
  EditeMateriais.OEdite[1, 1].TabStop := false;
  EditeMateriais.OEdite[1, 2].TabStop := false;
  // linha 3 , posicao 1
  EditeMateriais.OEdite[3, 1].TabStop := false;

  with EditeMateriais do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  DBCBDeposito.Field.onValidate := Valide_Deposito;
  with EditeAlmoxarifado do
  begin
    clear;

    Add('');

    Cabecalho[Count - 1, 0] := DBGAlmoxarifado.Columns[Deposito_Est]
      .Title.Caption;
    OEdite[Count - 1, 0] := DBCBDeposito;

  end;
  EditeAlmoxarifado.ArmeEdicao;

  with EditeAlmoxarifado do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeCentro do
  begin
    clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGGerencial.Columns[Tipo_centro].Title.Caption;
    OEdite[Count - 1, 0] := DBCBTipo;

    Add('');

    Cabecalho[Count - 1, 0] := DBGGerencial.Columns[Modelo_centro]
      .Title.Caption;
    OEdite[Count - 1, 0] := dbCbModelo;

    Cabecalho[Count - 1, 1] := DBGGerencial.Columns[Servico_centro]
      .Title.Caption;
    OEdite[Count - 1, 1] := dbCbServicos;

    Add('');

    Cabecalho[Count - 1, 0] := DBGGerencial.Columns[Setor_centro].Title.Caption;
    OEdite[Count - 1, 0] := dbcbsetores;

    Cabecalho[Count - 1, 1] := DBGGerencial.Columns[Gleba_centro].Title.Caption;
    OEdite[Count - 1, 1] := DBCBGlebas;

    Cabecalho[Count - 1, 2] := DBGGerencial.Columns[Quadra_centro]
      .Title.Caption;
    OEdite[Count - 1, 2] := DBCBQuadras;

  end;

  EditeCentro.ArmeEdicao;

  with EditeCentro do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditePagamento do
  begin
    clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGPagamento.Columns[DATA_pagar].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGPagamento.Columns[DATA_pagar]);

    Cabecalho[Count - 1, 1] := DBGPagamento.Columns[VALOR_pagar].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGPagamento.Columns[VALOR_pagar]);

    (OEdite[Count - 1, 1] as TDBEdit).Field.onSetText := SetEdit_PonhaValor;
    (OEdite[Count - 1, 1] as TDBEdit).Field.onChange := Change_AtualTotal;
    (OEdite[Count - 1, 1] as TDBEdit).Field.onValidate := Valide_RangeDetalhe;

    Add('');
    Cabecalho[Count - 1, 0] := DBGPagamento.Columns[CONTA_pagar].Title.Caption;
    OEdite[Count - 1, 0] := DBCBBAncos;

    // Add('');
    Cabecalho[Count - 1, 1] := DBGPagamento.Columns[OBS_pagar].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGPagamento.Columns[OBS_pagar]);

  end;
  EditePagamento.ArmeEdicao;

  with EditePagamento do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.Width - EPanel.Width) div 2) - 1;
  end;

end;

procedure TfrmTesteXML.SpeedButton1Click(Sender: TObject);
var
  oQuery: TAdoDataset;
begin
  pcMestre.TabIndex := 0;
  oClassXml := TClassXml.Create(self);
  oClassXml.Execute;
  if (oClassXml.vtMov_Pgrc.ReCordCount = 0) then
    exit;

  if (oMestre <> nil) then
    oMestre.Destroy;

  if (oPagamento <> nil) then
    oPagamento.Destroy;

  if (oMaterial <> nil) then
    oMaterial.Destroy;

  if (oAlmoxarifado <> nil) then
    oAlmoxarifado.Destroy;
  if (oGerencial <> nil) then
    oGerencial.Destroy;

  if (oItensGerencial <> nil) then
    oItensGerencial.Destroy;

  if (oItensAlmoxarifado <> nil) then
    oItensAlmoxarifado.Destroy;

  if (QrPagamento <> nil) then
    QrPagamento.Destroy;

  if (QrAlmoxarifado <> nil) then
    QrAlmoxarifado.Destroy;

  if (QrGerencial <> nil) then
    QrGerencial.Destroy;

  if (QrItensAlmoxarifado <> nil) then
    QrItensAlmoxarifado.Destroy;

  if (QrItensGerencial <> nil) then
    QrItensGerencial.Destroy;

  if EditeMestre <> nil then
    EditeMestre.Destroy;

  if (EditeMateriais <> nil) then
    EditeMateriais.Destroy;
  if (EditeAlmoxarifado <> nil) then
    EditeAlmoxarifado.Destroy;
  if (EditeCentro <> nil) then
    EditeCentro.Destroy;

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeMateriais := TArmeEdicao.Create(self, dbgMaterial);
  EditeAlmoxarifado := TArmeEdicao.Create(self, DBGAlmoxarifado);
  EditeCentro := TArmeEdicao.Create(self, DBGGerencial);
  EditePagamento := TArmeEdicao.Create(self, DBGPagamento);

  ID_PAGAMENTO := 0;
  ID_ALMOX := 0;
  ID_GERENCIAL := 0;
  ID_ITENSALMOXARIFADO := 0;
  ID_ITENSGERENCIAL := 0;

  QrPagamento := TAdoDataset.Create(self);

  oQuery := TAdoDataset.Create(self);
  oQuery := DevolveQuery('Select * from mov_fin where id = null',
    Dmadofinan.path_escritor, '', oQuery);

  QrPagamento.Clone(oQuery);
  QrPagamento.RecordSet := nil;
  QrPagamento.Fields.clear;
  with QrPagamento.FieldDefs.AddFieldDef do
  begin
    Name := 'NF_ID';
    DataType := ftInteger;
  end;
  with QrPagamento.FieldDefs.AddFieldDef do
  begin
    Name := 'VALOR_ANT';
    DataType := ftbcd;
  end;

  QrPagamento.CreateDataSet;
  oQuery.Destroy;

  QrAlmoxarifado := TAdoDataset.Create(self);

  oQuery := TAdoDataset.Create(self);
  oQuery := DevolveQuery('Select * from movest where id = null',
    Dmadofinan.path_escritor, '', oQuery);

  QrAlmoxarifado.Clone(oQuery);
  QrAlmoxarifado.RecordSet := nil;
  QrAlmoxarifado.Fields.clear;
  with QrAlmoxarifado.FieldDefs.AddFieldDef do
  begin
    Name := 'NF_ID';
    DataType := ftInteger;
  end;
  QrAlmoxarifado.CreateDataSet;

  oQuery.Destroy;
  oQuery := TAdoDataset.Create(self);
  QrGerencial := TAdoDataset.Create(self);
  oQuery := DevolveQuery('Select * from ctacentr where id = null',
    Dmadofinan.path_escritor, '', oQuery);

  QrGerencial.Clone(oQuery);
  QrGerencial.RecordSet := nil;
  QrGerencial.Fields.clear;
  with QrGerencial.FieldDefs.AddFieldDef do
  begin
    Name := 'NF_ID';
    DataType := ftInteger;
  end;
  QrGerencial.CreateDataSet;

  oQuery.Destroy;

  QrItensAlmoxarifado := TAdoDataset.Create(self);

  QrItensAlmoxarifado.Clone(oClassXml.vtCtaCentr);
  QrItensAlmoxarifado.RecordSet := nil;
  QrItensAlmoxarifado.Fields.clear;
  with QrItensAlmoxarifado.FieldDefs.AddFieldDef do
  begin
    Name := 'NF_ID';
    DataType := ftInteger;
  end;
  with QrItensAlmoxarifado.FieldDefs.AddFieldDef do
  begin
    Name := 'MAT_ID';
    DataType := ftInteger;
  end;
  with QrItensAlmoxarifado.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_ANT';
    DataType := ftFloat;
  end;

  QrItensAlmoxarifado.CreateDataSet;

  QrItensGerencial := TAdoDataset.Create(self);
  QrItensGerencial.Clone(oClassXml.vtCtaCentr);
  QrItensGerencial.RecordSet := nil;
  QrItensGerencial.Fields.clear;
  with QrItensGerencial.FieldDefs.AddFieldDef do
  begin
    Name := 'NF_ID';
    DataType := ftInteger;
  end;

  with QrItensGerencial.FieldDefs.AddFieldDef do
  begin
    Name := 'MAT_ID';
    DataType := ftInteger;
  end;
  with QrItensGerencial.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_ANT';
    DataType := ftFloat;
  end;

  QrItensGerencial.CreateDataSet;

  oMestre := TAdoFiltroEspecial.Create(self);
  oPagamento := TAdoFiltroEspecial.Create(self);
  oMaterial := TAdoFiltroEspecial.Create(self);
  oAlmoxarifado := TAdoFiltroEspecial.Create(self);
  oGerencial := TAdoFiltroEspecial.Create(self);
  oItensAlmoxarifado := TAdoFiltroEspecial.Create(self);
  oItensGerencial := TAdoFiltroEspecial.Create(self);

  oMestre.oTable := oClassXml.vtMov_Pgrc;
  oMestre.oTable.Name := 'MOV_PGRC';
  oMestre.DbGrid := DBGMestre;
  dsMestre.DataSet := oMestre.oTable;
  oMestre.DbGrid.DataSource := dsMestre;

  oMestre.oTable.BeforePost := Mov_PgRcBeforePost;
  oMestre.oTable.AfterPost := Mov_PgRcAfterPost;

  with oMestre do
  begin
    Campos.clear;
    Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('VALOR', 'Valor', 12, True, 0);
    Campos.AddValores('CREDITO', 'Credito', 30, false, 0);
    Campos.AddValores('DOC_FISC', 'N.Fiscal', 13, false, 0);
    Campos.AddValores('DATA_EMI', 'Dta Emissão', 10, false, 0);
    Campos.AddValores('FORN', 'Fornecedor', 40, false, 0);
    Campos.AddValores('CNPJ', 'CNPJ', 20, false, 0);
    Campos.AddValores('NOME', 'Nome', 60, false, 0);
  end;
  oMestre.ConfigureDBGrid;
  oMestre.oTable.AfterScroll := Filtro_Material;

  oPagamento.oTable := QrPagamento;
  oPagamento.oTable.Name := 'MOV_FIN';
  oPagamento.DbGrid := DBGPagamento;
  dsPagamento.DataSet := oPagamento.oTable;
  oPagamento.DbGrid.DataSource := dsPagamento;
  oPagamento.sbTotal := sbPagar;
  oPagamento.oTable.OnNewRecord := PagamentoNewRecord;
  oPagamento.oTable.BeforePost := Mov_FinBeforePost;
  oPagamento.oTable.AfterCancel := Mov_FinAfterCancel;
  oPagamento.oTable.BeforeCancel := Mov_FinBeforeCancel;
  oPagamento.oTable.AfterPost := Mov_FinAfter;
  oPagamento.oTable.BeforeDelete := Mov_FinBeforeDelete;
  // oPagamento.oTable.AfterDelete := Mov_FinAfter;

  // oPagamento.oTable.FindField('VALOR').onSetText := SetEdit_PonhaValor;
  with oPagamento do
  begin
    Campos.clear;
    Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('VALOR', 'Valor R$', 12, True, 0);
    Campos.AddValores('CREDITO', 'Bco', 3, false, 0);
    Campos.Add('OBS');
    Campos.Cabecalho[Campos.Count - 1] := 'Forma Pagamento/Recebimento';
    Campos.tamanho[Campos.Count - 1] := 30;

  end;
  oPagamento.ConfigureDBGrid;
  // TBCDField(oPagamento.oTable.FieldbyName('VALOR')).DisplayFormat :=
  // '###,##0.00';
  // TBCDField(oPagamento.oTable.FieldbyName('VALOR')).EditFormat := '###,##0.00';

  // oPagamento.oTable.AfterScroll := Filtro_Material;

  // oMaterial.oTable.BeforePost := QrCtaCentrBeforePost;
  oMaterial.oTable := oClassXml.vtCtaCentr;
  oMaterial.DbGrid := dbgMaterial;
  dsMaterial.DataSet := oMaterial.oTable;
  oMaterial.DbGrid.DataSource := dsMaterial;
  oMaterial.oTable.Name := 'CTACENTR';

  oMaterial.oTable.BeforePost := oMaterialBeforePost;

  with oMaterial do
  begin
    Campos.clear;
    // Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('HISTORICO', 'Historico', 40, false, 0);
    Campos.AddValores('SDOQUANT', 'Sdo Quant', 10, True, 0);

    Campos.AddValores('UNID', 'Unid Frn', 6, false, 0);
    Campos.AddValores('QUANT', 'Quant Frn', 10, True, 0);

    Campos.AddValores('CODMAT', 'Codigo', 22, false, 0);
    Campos.AddValores('UNID_NOVO', 'Unid ', 6, false, 0);
    Campos.AddValores('QUANT_NOVO', 'Quant ', 10, True, 0);
    Campos.AddValores('VALOR', 'Valor', 12, True, 0);
  end;
  oMaterial.ConfigureDBGrid;
  // oMaterial.oTable.AfterScroll := Filtro_Gerencial_Detalhe;
  TBCDField(oMaterial.oTable.FieldbyName('QUANT')).DisplayFormat :=
    '###,##0.000';
  TBCDField(oMaterial.oTable.FieldbyName('QUANT_NOVO')).EditFormat :=
    '#,###,##0.000';
  TBCDField(oMaterial.oTable.FieldbyName('SDOQUANT')).DisplayFormat :=
    '#,###,##0.000';
  // onvalidate := Valide_Valor;

  oGerencial.oTable := QrGerencial;
  oGerencial.oTable.Name := 'GERENCIAL';
  oGerencial.DbGrid := DBGGerencial;
  dsGerencial.DataSet := oGerencial.oTable;
  oGerencial.DbGrid.DataSource := dsGerencial;

  oGerencial.oTable.BeforePost := GerencialBeforePost;
  oGerencial.oTable.OnNewRecord := GerencialNewRecord;
  oGerencial.oTable.BeforeDelete := GerencialBeforeDelete;
  oGerencial.oTable.AfterPost := GerencialAfterPost;

  with oGerencial do
  begin
    oTable.FindField('NUM_MOD').onGetText := TGetSet.ModeloDescGetText;
    oTable.FindField('CODSER').onGetText := TGetSet.ServicoDescGetText;
    oTable.FindField('ICODSER').onSetText := TGetSet.TpMovSetText;
    oTable.FindField('ICODSER').onGetText := TGetSet.TpMovGetText;

    // oTable.FindField('ICODSER').onSetText := TGetSet.TpMovSetText;
    // oTable.FindField('ICODSER').onGetText := TGetSet.TpMovGetText;

    Campos.clear;
    { Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';
      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true; }

    Campos.Add('ICODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Tp.Mov.';
    Campos.tamanho[Campos.Count - 1] := 25;

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo ';
    Campos.tamanho[Campos.Count - 1] := 15;
    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.tamanho[Campos.Count - 1] := 25;
    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Add('GLEBA');
    Campos.Cabecalho[Campos.Count - 1] := 'Gleba';
    Campos.Add('QUADRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';
    { Campos.Add('ICODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Tp.Mov.';
      Campos.Tamanho[Campos.Count - 1] := 20; }
    // Campos.Add('HISTORICO');
    // Campos.Cabecalho[Campos.Count - 1] := 'Histórico';

    // Campos.Add('CODMAT');
    // Campos.Cabecalho[Campos.Count - 1] := 'Material';

  end;
  oGerencial.ConfigureDBGrid;
  oGerencial.oTable.AfterScroll := Filtro_ItensGerencial;

  oAlmoxarifado.oTable := QrAlmoxarifado;
  oAlmoxarifado.oTable.Name := 'ALMOXARIFADO';
  oAlmoxarifado.DbGrid := DBGAlmoxarifado;
  dsAlmoxarifado.DataSet := oAlmoxarifado.oTable;
  oAlmoxarifado.DbGrid.DataSource := dsAlmoxarifado;

  oAlmoxarifado.oTable.BeforePost := GerencialBeforePost;
  oAlmoxarifado.oTable.OnNewRecord := AlmoxarifadoNewRecord;
  oAlmoxarifado.oTable.BeforeDelete := GerencialBeforeDelete;
  oAlmoxarifado.oTable.AfterPost := GerencialAfterPost;
  with oAlmoxarifado do
  begin

    // oTable.FindField('COD').onGetText := TGetSet.EstoqueDescGetText;;
    // oTable.FindField('NUM_MOD').onGetText := TGetSet.ModeloDescGetText;;
    // oTable.FindField('CODSER').onGetText := TGetSet.ServicoDescGetText;;
    oTable.FindField('DEPOSITO').onGetText := TGetSet.DepositoDescGetText;
    Campos.clear;
    { Campos.Add('DATAC');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      Campos.Add('QUANT');
      Campos.Cabecalho[Campos.Count - 1] := 'Quantidade';
      Campos.Soma[Campos.Count - 1] := true;

      Campos.Add('COD');
      Campos.Cabecalho[Campos.Count - 1] := 'Item de Estoque';
      Campos.Tamanho[Campos.Count - 1] := 30; }

    Campos.Add('DEPOSITO');
    Campos.Cabecalho[Campos.Count - 1] := 'Depósito Entrada';
    Campos.tamanho[Campos.Count - 1] := 30;

    { Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Setor Destinado';

      Campos.Add('GLEBA');
      Campos.Cabecalho[Campos.Count - 1] := 'Centro';

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
      Campos.Tamanho[Campos.Count - 1] := 15;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.Tamanho[Campos.Count - 1] := 25;

      { Campos.Add('DOC');
      Campos.Cabecalho[Campos.Count - 1] := 'Documento'; }
  end;
  oAlmoxarifado.ConfigureDBGrid;
  oAlmoxarifado.oTable.AfterScroll := Filtro_ItensAlmoxarifado;

  oItensGerencial.oTable := QrItensGerencial;
  oItensGerencial.DbGrid := DBGItensGerencial;
  dsItensgerencial.DataSet := oItensGerencial.oTable;
  oItensGerencial.DbGrid.DataSource := dsItensgerencial;
  oItensGerencial.oTable.Name := 'ITENSGERENCIAL';

  oItensGerencial.oTable.OnNewRecord := ItemsGerencialNewRecord;
  oItensGerencial.oTable.BeforePost := ItemsBeforePost;
  oItensGerencial.oTable.BeforeDelete := ItemsBeforeDelete;

  with oItensGerencial do
  begin
    oTable.FindField('QUANT').onValidate := Valide_Quant;
    oTable.FindField('CODMAT').onGetText := TGetSet.EstoqueDescGetText;
    Campos.clear;
    // Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('HISTORICO', 'Historico', 45, false, 0);
    Campos.AddValores('UNID', 'Unid', 6, false, 0);
    Campos.AddValores('QUANT', 'Quant', 12, True, 0);
    // Campos.AddValores('VALOR', 'Valor', 12, True, 0);
    Campos.AddValores('CODMAT', 'Codigo', 22, false, 0);
    // Campos.AddValores('UNID_NOVO', 'UNID MLSA', 6, false, 0);
    // Campos.AddValores('QUANT_NOVO', 'Quant.MLSA ', 12, True, 0);

  end;
  oItensGerencial.ConfigureDBGrid;
  // oItensGerencial.oTable.AfterScroll := Filtro_Gerencial_Detalhe;
  TBCDField(oItensGerencial.oTable.FieldbyName('QUANT')).DisplayFormat :=
    '###,##0.000';
  oItensGerencial.DbGrid.Columns[0].ReadOnly := True;
  oItensGerencial.DbGrid.Columns[1].ReadOnly := True;
  oItensGerencial.DbGrid.Columns[3].ReadOnly := True;

  oItensAlmoxarifado.oTable := QrItensAlmoxarifado;
  oItensAlmoxarifado.DbGrid := DBGItensAlmox;
  dsItensAlmox.DataSet := oItensAlmoxarifado.oTable;
  oItensAlmoxarifado.DbGrid.DataSource := dsItensAlmox;
  oItensAlmoxarifado.oTable.Name := 'ITENSALMOXARIFADO';

  oItensAlmoxarifado.oTable.OnNewRecord := ItemsAlmoxarifadoNewRecord;
  oItensAlmoxarifado.oTable.BeforePost := ItemsBeforePost;
  oItensAlmoxarifado.oTable.BeforeDelete := ItemsBeforeDelete;
  with oItensAlmoxarifado do
  begin
    oTable.FindField('QUANT').onValidate := Valide_Quant;
    oTable.FindField('CODMAT').onGetText := TGetSet.EstoqueDescGetText;
    Campos.clear;
    Campos.AddValores('HISTORICO', 'Historico', 45, false, 0);
    Campos.AddValores('UNID', 'Unid', 6, false, 0);
    Campos.AddValores('QUANT', 'Quant', 12, True, 0);
    Campos.AddValores('CODMAT', 'Codigo', 22, false, 0);

  end;
  oItensAlmoxarifado.ConfigureDBGrid;
  TBCDField(oItensAlmoxarifado.oTable.FieldbyName('QUANT')).DisplayFormat :=
    '###,##0.000';
  oItensAlmoxarifado.DbGrid.Columns[0].ReadOnly := True;
  oItensAlmoxarifado.DbGrid.Columns[1].ReadOnly := True;
  oItensAlmoxarifado.DbGrid.Columns[3].ReadOnly := True;

  MonteEdite;

  oMestre.oTable.First;
  DsDados := dsMestre;
  EditeDados := EditeMestre;

  oMestre.DbGrid.SetFocus;

end;

procedure TfrmTesteXML.tblBancosSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_BANCOS)
  else
    TStringField(Sender).value := '';
end;

procedure TfrmTesteXML.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if dbCbModelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDOc(dbCbModelo.Items.Objects[dbCbModelo.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TfrmTesteXML.tblServicoCodSerSetText(Sender: TField;
  const Text: String);
begin
  if dbCbServicos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDOc(dbCbServicos.Items.Objects[dbCbServicos.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TfrmTesteXML.tsItensAlmoxEnter(Sender: TObject);
begin
  if PageControl1.TabIndex <> 1 then
    PageControl1.TabIndex := 1;
end;

procedure TfrmTesteXML.tsItensGerencialEnter(Sender: TObject);
begin
  if PageControl1.TabIndex <> 0 then
    PageControl1.TabIndex := 0;

end;

procedure TfrmTesteXML.Valide_Deposito(Sender: TField);
begin
  with Sender as TField do
  begin
    // if (Text = '') and (DBCBDeposito.Text = '') then
    // exit;
    if DBCBDeposito.Items.IndexOf(DBCBDeposito.Text) = -1 then
      raise ERangeError.CreateFmt('Deposito Invalido', []);
  end;

end;

procedure TfrmTesteXML.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
  begin
    // if (Text = '') and (dbCbModelo.Text = '') then
    // exit;
    if dbCbModelo.Items.IndexOf(dbCbModelo.Text) = -1 then
      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;

end;

procedure TfrmTesteXML.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (dbCbServicos.Text = '') then
      exit;
    if dbCbServicos.Items.IndexOf(dbCbServicos.Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;
end;

procedure TfrmTesteXML.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
  begin
    // if Text = '' then
    // exit;
    if (dbcbsetores.ItemIndex <> -1) and
      (Text = TObjDOc(dbcbsetores.Items.Objects[dbcbsetores.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(dbcbsetores), Text) = -1 then
      raise ERangeError.CreateFmt('Setor Invalido', []);
  end;
end;

procedure TfrmTesteXML.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebas.ItemIndex <> -1) and
      (Text = TObjDOc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc) then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBGlebas), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TfrmTesteXML.Valide_Quadra(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBQuadras.ItemIndex <> -1) and
      (Text = TObjDOc(DBCBQuadras.Items.Objects[DBCBQuadras.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBQuadras), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

procedure TfrmTesteXML.Mov_PgRcAfterPost(DataSet: TDataSet);
//
var
  desc2, cnpj, numconta: string;
  BMark: TBytes;
  mudou_forn: Boolean;
  i: integer;
begin

  if (DataSet.FieldbyName('CREDITO').asString = '') then
    exit;

  cnpj := DataSet.FieldbyName('CNPJ').asString;
  desc2 := DataSet.FieldbyName('CREDITO').asString;
  DataSet.FieldbyName('EMISSOR').asString :=
    Ache_Emissor(DataSet.FieldbyName('CREDITO').asString);

  numconta := '';
  i := dbcomboConta.Items.IndexOf(desc2);
  if (i <> -1) then
  begin
    numconta := TObjDOc(dbcomboConta.Items.Objects[i]).tDoc;
  end;

  Dmadofinan.AtualQuery('FORN_CLI');
  // ´primeiro verifica se existe esta conta cadastrada no FORN_CLI
  with Dmadofinan.QrFornCli do
  begin
    filtered := false;
    Filter := 'DESC2 = ' + QuotedStr(trim(desc2));
    filtered := True;
    if (ReCordCount > 0) then
    begin
      if (FieldbyName('CGC').asString <> cnpj) or
        (numconta <> FieldbyName('NUMCONTA').asString) then
      begin
        Edit;
        FieldbyName('CGC').asString := cnpj;
        FieldbyName('NUMCONTA').asString := numconta;
      end;
    end
    else
    begin
      Insert;
      FieldbyName('CGC').asString := cnpj;
      FieldbyName('NUMCONTA').asString := numconta;
      FieldbyName('DESCRICAO').asString := DataSet.FieldbyName('FORN').asString;
    end;
  end;
  if (Dmadofinan.QrFornCli.State in [dsInsert, dsEdit]) then
  begin
    GraveRegistro(Dmadofinan.QrFornCli, Dmadofinan.path_escritor, 'FORN_CLI');
    Dmadofinan.QrFornCli.Post;
  end;

  BMark := DataSet.GetBookmark;
  DataSet.DisableControls;
  DataSet.BeforePost := nil;
  DataSet.AfterPost := nil;
  DataSet.FieldbyName('CREDITO').onValidate := nil;
  DataSet.Filter := 'CNPJ = ' + QuotedStr(trim(cnpj));
  DataSet.filtered := True;

  while (not DataSet.eof) do
  begin
    DataSet.Edit;
    DataSet.FieldbyName('CREDITO').asString := desc2;
    DataSet.Post;
    DataSet.next;
  end;
  DataSet.Filter := '';
  DataSet.filtered := false;
  DataSet.GotoBookmark(BMark);

  DataSet.BeforePost := Mov_PgRcBeforePost;
  DataSet.AfterPost := Mov_PgRcAfterPost;
  DataSet.FieldbyName('CREDITO').onValidate := ComboBoxValideConta;
  DataSet.EnableControls;

end;

procedure TfrmTesteXML.Mov_PgRcBeforePost(DataSet: TDataSet);
begin

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if (DataSet.FieldbyName('CREDITO').asString = '') then
  begin
    ShowMessage('Credito Vazio??');
    Abort;
  end;

end;

procedure TfrmTesteXML.Mov_FinBeforeCancel(DataSet: TDataSet);
begin
  // FuncaoSub(oPagamento.Campos, DataSet, True);
end;

procedure TfrmTesteXML.Mov_FinBeforeDelete(DataSet: TDataSet);
begin

  if not(MessageDlg('Deleta?', mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  FuncaoSub(oPagamento.Campos, DataSet, false);
  oPagamento.ColocaTotal;
end;

procedure TfrmTesteXML.Mov_FinAfter(DataSet: TDataSet);
var
  BMark: TBytes;
  i: integer;
begin
  // oPagamento.oTable.Filter := 'MOV_ID = '+oMestre.oTable.FieldByName('ID').AsString;
  // oPagamento.otable.Filtered := true;

  with oPagamento do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  if oPagamento.oTable.ReCordCount = 0 then
  begin
    oPagamento.oTable.DisableControls;
    oPagamento.ColocaTotal;
    exit;
  end;

  BMark := oPagamento.oTable.GetBookmark;

  with oPagamento do
  begin
    oTable.First;
    while not oTable.eof do
    begin
      FuncaoSoma(Campos, oTable, false);
      oTable.next;
    end;
    oTable.GotoBookmark(BMark);

    oTable.EnableControls;
    ColocaTotal;
  end;
end;

procedure TfrmTesteXML.Mov_FinAfterCancel(DataSet: TDataSet);
begin
  // FuncaoSoma(oPagamento.Campos, DataSet, false);
end;

procedure TfrmTesteXML.Mov_FinBeforePost(DataSet: TDataSet);
begin

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;

    Abort;
  end;

  if (DataSet.FieldbyName('VALOR').asFloat = 0) then
  begin
    ShowMessage('Valor Zero??');
    DataSet.Cancel;
    Abort;

  end;

end;

procedure TfrmTesteXML.oMaterialBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if (DataSet.FieldbyName('CODMAT').asString = '') and
    (DataSet.FieldbyName('QUANT_NOVO').asFloat <> 0) then
    DataSet.FieldbyName('QUANT_NOVO').asFloat := 0;

  if (DataSet.FieldbyName('QUANT_NOVO').asFloat <> 0) then
    DataSet.FieldbyName('SDOQUANT').asFloat :=
      DataSet.FieldbyName('QUANT_NOVO').asFloat
  else
    DataSet.FieldbyName('SDOQUANT').asFloat :=
      DataSet.FieldbyName('QUANT').asFloat;

end;

procedure TfrmTesteXML.PageControl1Change(Sender: TObject);
begin
  With (Sender as TPageControl) do
  begin
    if (TabIndex = 0) and (tsItensGerencial.TabVisible)  then
      pcItens.TabIndex := 1
    else if (TabIndex = 1) and (tsItensAlmox.TabVisible) then
      pcItens.TabIndex := 2;
  end;

end;

procedure TfrmTesteXML.GerencialBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if DataSet.Name = 'GERENCIAL' then
  begin
    if (DataSet.FieldbyName('CODSER').asString = '') or
      (DataSet.FieldbyName('NUM_MOD').asString = '') or
      (DataSet.FieldbyName('SETOR').asString = '') or
      (DataSet.FieldbyName('GLEBA').asString = '') or
      (DataSet.FieldbyName('ICODSER').asString = '') then
    begin
      ShowMessage('Preencha. Campos Incompletos');
      Abort;
    end;
  end
  else if DataSet.Name = 'ALMOXARIFADO' then
  begin
    if (DataSet.FieldbyName('DEPOSITO').asString = '') then
    begin
      ShowMessage('Preencha. Campos Incompletos');
      Abort;
    end;
  end;

  if DataSet.State in [dsInsert] then
  begin
    DataSet.FieldbyName('NF_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
      .AsInteger;
    if DataSet.Name = 'GERENCIAL' then
    begin
      INC(ID_GERENCIAL, 1);
      DataSet.FieldbyName('ID').AsInteger := ID_GERENCIAL;
    end
    else if DataSet.Name = 'ALMOXARIFADO' then
    begin
      INC(ID_ALMOX, 1);
      DataSet.FieldbyName('ID').AsInteger := ID_ALMOX;
    end;

  end;

end;

procedure TfrmTesteXML.GerencialAfterPost(DataSet: TDataSet);
begin
  if DataSet.State in [dsBrowse] then
  begin
    DataSet.AfterScroll(DataSet);
  end;
end;

procedure TfrmTesteXML.GerencialNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldbyName('NF_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
    .AsInteger;
end;

procedure TfrmTesteXML.PagamentoNewRecord(DataSet: TDataSet);
var
  i: integer;
  tvalor: double;
begin
  DataSet.FieldbyName('MOV_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
    .AsInteger;
  // DataSet.FieldbyName('DATA').AsDateTime := Date;
  DataSet.FieldbyName('FORN').asString :=
    Ache_Descricao(oMestre.oTable.FieldbyName('EMISSOR').asString);
  DataSet.FieldbyName('CREDITO').asString := '00';

  { tvalor := 0;
    i := oPagamento.Campos.IndexOf('VALOR');
    if (i <> -1) and oPagamento.Campos.Soma[i] then
    tvalor := oPagamento.Campos.Total[i];
    tvalor := oMestre.oTable.fieldbyName('VALOR').asFloat - tvalor;
    if (tvalor < 0) then
    begin
    ShowMessage('Valor Total Excede Valor Nota!!!');
    DataSet.Cancel;

    end
    else
    DataSet.fieldbyName('VALOR').asFloat := tvalor; }
end;

procedure TfrmTesteXML.ItemsGerencialNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldbyName('MOV_ID').AsInteger := oGerencial.oTable.FieldbyName('ID')
    .AsInteger;
  INC(ID_ITENSGERENCIAL, 1);
  DataSet.FieldbyName('ID').AsInteger := ID_ITENSGERENCIAL;

end;

procedure TfrmTesteXML.ItemsAlmoxarifadoNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldbyName('MOV_ID').AsInteger := oAlmoxarifado.oTable.FieldbyName
    ('ID').AsInteger;
  INC(ID_ITENSALMOXARIFADO, 1);
  DataSet.FieldbyName('ID').AsInteger := ID_ITENSALMOXARIFADO;

end;

procedure TfrmTesteXML.AlmoxarifadoNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldbyName('NF_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
    .AsInteger;
  DataSet.FieldbyName('DATAC').AsDateTime := oMestre.oTable.FieldbyName('DATA')
    .AsDateTime;

  // DataSet.fieldbyName('COD').asString := oMaterial.oTable.fieldbyName
  // ('CODMAT').asString;

  DataSet.FieldbyName('DOC').asString := oMestre.oTable.FieldbyName
    ('DOC_FISC').asString;

end;

procedure TfrmTesteXML.Filtro_Material(DataSet: TDataSet);
var
  i: integer;
begin
  if (DataSet.FieldbyName('ID').asString = '') then
  begin
    lbValor.Caption := '';
    lbFornecedor.Caption := '';
    lbData.Caption := '';
    exit;
  end;

  with oPagamento do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  oPagamento.oTable.filtered := false;
  oPagamento.oTable.Filter := 'MOV_ID = ' + DataSet.FieldbyName('ID').asString;
  oPagamento.oTable.filtered := True;
  oPagamento.oTable.First;
  with oPagamento do
  begin
    oTable.First;
    while not oTable.eof do
    begin
      FuncaoSoma(Campos, oTable, false);
      oTable.next;
    end;
    oTable.First;
    oTable.EnableControls;
    ColocaTotal;
  end;
  lbValor.Caption := 'Valor(R$)...:' + DataSet.FieldbyName('VALOR').asString;
  lbFornecedor.Caption := 'Fornecedor:' +
    Ache_Descricao(DataSet.FieldbyName('EMISSOR').asString);
  lbData.Caption :=  'Data N.F....:' + DataSet.FieldbyName('DATA').asString;
  // DataSet.FieldbyName('CREDITO')
  // .asString;;

  oMaterial.oTable.filtered := false;
  oMaterial.oTable.Filter := 'MOV_ID = ' + DataSet.FieldbyName('ID').asString;
  oMaterial.oTable.filtered := True;
  oMaterial.oTable.First;

  oGerencial.oTable.filtered := false;
  oGerencial.oTable.Filter := 'NF_ID = ' + DataSet.FieldbyName('ID').asString;
  oGerencial.oTable.filtered := True;
  oGerencial.oTable.First;

  if (oGerencial.oTable.ReCordCount > 0) then
  begin
    oItensGerencial.oTable.filtered := false;
    oItensGerencial.oTable.Filter := 'MOV_ID = ' + oGerencial.oTable.FieldbyName
      ('ID').asString;
    oItensGerencial.oTable.filtered := True;
    oItensGerencial.oTable.First;
  end;

  oAlmoxarifado.oTable.filtered := false;
  oAlmoxarifado.oTable.Filter := 'NF_ID = ' + DataSet.FieldbyName('ID')
    .asString;
  oAlmoxarifado.oTable.filtered := True;
  oAlmoxarifado.oTable.First;

end;

procedure TfrmTesteXML.Filtro_ItensGerencial(DataSet: TDataSet);
begin
  if (DataSet.FieldbyName('ID').asString = '') then
  begin
    oItensGerencial.oTable.filtered := false;
    oItensGerencial.oTable.Filter := 'MOV_ID = 0';
    oItensGerencial.oTable.filtered := True;
    tsItensGerencial.TabVisible := false;
    exit;
  end;

  oItensGerencial.oTable.filtered := false;
  oItensGerencial.oTable.Filter := 'MOV_ID = ' + DataSet.FieldbyName
    ('ID').asString;
  oItensGerencial.oTable.filtered := True;
  oItensGerencial.oTable.First;

  tsItensGerencial.TabVisible := True;

end;

procedure TfrmTesteXML.Filtro_ItensAlmoxarifado(DataSet: TDataSet);
begin
  if (DataSet.FieldbyName('ID').asString = '') then
  begin
    oItensAlmoxarifado.oTable.filtered := false;
    oItensAlmoxarifado.oTable.Filter := 'MOV_ID = 0';
    oItensAlmoxarifado.oTable.filtered := True;
    tsItensAlmox.TabVisible := false;
    exit;
  end;

  oItensAlmoxarifado.oTable.filtered := false;
  oItensAlmoxarifado.oTable.Filter := 'MOV_ID = ' +
    DataSet.FieldbyName('ID').asString;
  oItensAlmoxarifado.oTable.filtered := True;
  oItensAlmoxarifado.oTable.First;
  tsItensAlmox.TabVisible := True;

end;

procedure TfrmTesteXML.ComboBoxValideConta(Sender: TField);
begin
  with (Sender as TStringField) do
  begin
    if (dbcomboConta.Items.IndexOf(Text) = -1) // and (copy(Text, 1, 1) <> '*')
    then
      raise EInvalidOp.CreateFmt('campo Invalido', []);
  end;

end;

procedure TfrmTesteXML.ComboBoxValideItemsMat(Sender: TField);
var
  retorno: Boolean;
  i: integer;
begin
  retorno := false;
  if ((Sender as TStringField).Text = '') then
  begin
    ShowMessage('campo vazio');
    oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat := 0;
  end
  else

    with (Sender as TStringField) do
    begin
      i := dbcbItemsMat.Items.IndexOf(Text);
      if (i = -1) then
        raise EInvalidOp.CreateFmt('campo Invalido', [])
      else
      begin
        //
        oMaterial.oTable.FieldbyName('UNID_NOVO').asString :=
          TObjDOc(dbcbItemsMat.Items.Objects[i]).tnum;
      end;
    end;
end;

procedure TfrmTesteXML.ItemsMatSetText(Sender: TField; const Text: String);
begin
  if dbcbItemsMat.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDOc(dbcbItemsMat.Items.Objects[dbcbItemsMat.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;
end;

procedure TfrmTesteXML.DBCBGlebasChange(Sender: TObject);
begin
  DBCBQuadras.Items.clear;
  DBCBQuadras.Text := '';

end;

procedure TfrmTesteXML.DBCBGlebasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(dbcbsetores, copy(dbcbsetores.Text, 1, TAM_SETOR)) = -1 then
    exit;
  PreenchaServer_CbCentro(TCustomComboBox(Sender),
    TObjDOc(dbcbsetores.Items.Objects[dbcbsetores.ItemIndex]).tDoc);

end;

procedure TfrmTesteXML.DBcbModeloChange(Sender: TObject);
var
  i: integer;
begin
  for i := 0 to dbCbServicos.Items.Count - 1 do
  begin
    if dbCbServicos.Items.Objects[i] <> nil then
      TObjDOc(dbCbServicos.Items.Objects[i]).Free;
  end;
  dbCbServicos.Items.clear;
  dbCbServicos.Text := '';
  dbCbServicos.Field.asString := '';

end;

{
  procedure TfrmTesteXML.DBcbModeloChange_alm(Sender: TObject);
  var
  i: integer;
  begin
  for i := 0 to dbCbServicos_Alm.Items.Count - 1 do
  begin
  if dbCbServicos_Alm.Items.Objects[i] <> nil then
  TObjDOc(dbCbServicos_Alm.Items.Objects[i]).Free;
  end;
  dbCbServicos_Alm.Items.Clear;
  dbCbServicos_Alm.Text := '';
  dbCbServicos_Alm.Field.asString := '';

  end;
}
procedure TfrmTesteXML.DBCbModeloEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
  begin
    if (trim(Field.asString) = '') then
    begin
      Text := '';
      ItemIndex := -1;
    end;
  end;

end;

procedure TfrmTesteXML.DBCBQuadrasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebas, copy(DBCBGlebas.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDOc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc);

end;

procedure TfrmTesteXML.DBCbServicosEnter(Sender: TObject);
var
  objGuarde: TObjDOc;
  tnum: string;

begin
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) and (Items.Objects[0] <> nil) and
      (DsDados.DataSet.FieldbyName('NUM_MOD').asString = TObjDOc
      (Items.Objects[0]).tnum) then
      exit
    else
      Items.clear;
  end;
  tnum := DsDados.DataSet.FieldbyName('NUM_MOD').asString;
  // Dmadofinan.oMaterialCentro.Otable
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) and (Items.Objects[0] <> nil) and
      (tnum = TObjDOc(Items.Objects[0]).tnum) then
      exit
    else
      Items.clear;
  end;

  with Sender as TDBComboBox do
  begin
    Dmadofinan.AtualQuery('SERVICOMODELO');
    Dmadofinan.QrServicoModelo.Filter := 'NUM = ''' + tnum + '''';
    Dmadofinan.QrServicoModelo.filtered := True;
    with Dmadofinan.QrServicoModelo do
    begin
      while not eof do
      begin
        objGuarde := TObjDOc.Create;
        objGuarde.tnum := tnum;
        objGuarde.tDoc := FieldbyName('CodServ').asString;
        Items.AddObject(FieldbyName('DescServ').asString, objGuarde);
        next;
      end;
    end;
    Dmadofinan.QrServicoModelo.filtered := false;
  end;

end;

procedure TfrmTesteXML.DBCBSetoresChange(Sender: TObject);
begin

  DBCBGlebas.clear;
  DBCBGlebas.Text := '';
  DBCBGlebas.Field.asString := '';

  DBCBQuadras.Items.clear;
  DBCBQuadras.Text := '';
  DBCBQuadras.Field.asString := '';

end;

{ procedure TfrmTesteXML.DBCBSetoresChange_Alm(Sender: TObject);
  begin

  DBCBGlebas_Alm.Clear;
  DBCBGlebas_Alm.Text := '';
  DBCBGlebas_Alm.Field.asString := '';

  end;
}
{
  procedure TFrmpgrc.DBCbModeloEnter(Sender: TObject);

  begin
  with Sender as TDBComboBox do
  begin
  if (trim(Field.asString) = '') then
  begin
  Text := '';
  ItemIndex := -1;
  end;
  end;
  end;




  procedure TFrmpgrc.DBCBQuadrasEnter(Sender: TObject);
  begin

  end;

}

procedure TfrmTesteXML.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) then // pecando por excesso
  begin
    EditeDados.Edite;
    DsDados.Edit;
  end;
end;

procedure TfrmTesteXML.DataSetEdit1Update(Sender: TObject);
var
  verdade: Boolean;
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
  begin
    verdade := DsDados.DataSet.Active and DsDados.DataSet.CanModify and
      not(DsDados.DataSet.State in [dsEdit]) and
      (DsDados.DataSet.ReCordCount > 0);

    if ((DsDados.DataSet as TAdoDataset).Name = 'CTACENTR') and verdade then
    begin
      if (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat <> 0.0) then
      begin
        if (oMaterial.oTable.FieldbyName('SDOQUANT').asFloat <>
          oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat) then
          verdade := false;
      end
      else if (oMaterial.oTable.FieldbyName('QUANT').asFloat <> 0.0) then
      begin
        if (oMaterial.oTable.FieldbyName('SDOQUANT').asFloat <>
          oMaterial.oTable.FieldbyName('QUANT').asFloat) then
          verdade := false;
      end;
    end;
    (Sender as TAction).Enabled := verdade;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeDados <> nil then
  begin
    EditeDados.Inserte;
    DsDados.DataSet.Insert;

  end;

end;

procedure TfrmTesteXML.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (((DsDados.DataSet as TAdoDataset).Name = 'GERENCIAL') or
    ((DsDados.DataSet as TAdoDataset).Name = 'ALMOXARIFADO') or
    ((DsDados.DataSet as TAdoDataset).Name = 'MOV_FIN'))

  then
    (Sender as TAction).Enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and
      not(DsDados.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmTesteXML.DataSetDelete1Execute(Sender: TObject);
begin
  DsDados.DataSet.delete;
end;

procedure TfrmTesteXML.DataSetDelete1Update(Sender: TObject);
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (((DsDados.DataSet as TAdoDataset).Name = 'GERENCIAL') or
    ((DsDados.DataSet as TAdoDataset).Name = 'ALMOXARIFADO') or
    ((DsDados.DataSet as TAdoDataset).Name = 'ITENSGERENCIAL') or
    ((DsDados.DataSet as TAdoDataset).Name = 'ITENSALMOXARIFADO') or
    ((DsDados.DataSet as TAdoDataset).Name = 'MOV_FIN')) then

    (Sender as TAction).Enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and
      not(DsDados.DataSet.Bof and DsDados.DataSet.eof) and
      not(DsDados.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.DataSetPost1Execute(Sender: TObject);
// var
// lNx: Integer;
begin

  if DsDados.DataSet.State in [dsInsert, dsEdit] then
    try
      DsDados.DataSet.Post;
    except
      DsDados.DataSet.Cancel;
    end
  else
    DsDados.DataSet.Cancel;

end;

procedure TfrmTesteXML.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).Enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.Dataset_transfereExecute(Sender: TObject);
// funcão que cria mov_id e id para mov_fin,mov_pgrc e mov_apro
  function Trig_INC_PgRC(DataSet: TDataSet; nometabela: string): Boolean;
  var
    tid, tmov_id: integer;
    ClassTeste: TServerMethods1Client;
    arrayjson: TJsonArray;
    str: string;
  begin
    result := True;
    // if DataSet.State in [dsInsert] then
    // begin
    try
      tid := 1;
      tmov_id := 1;
      if (not Dmadofinan.SQLConnection1.Connected) then
        Dmadofinan.SQLConnection1.Connected := True;
      ClassTeste := TServerMethods1Client.Create
        (Dmadofinan.SQLConnection1.DBXConnection);
      str := 'Select MAX(ID),MAX(MOV_ID)  from ' + nometabela;
      arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
        Dmadofinan.path_escritor, str, '');
      if (arrayjson.Size > 0) then
      begin
        tid := StrtoInt(arrayjson.Get(0).value) + 1;
        tmov_id := StrtoInt(arrayjson.Get(1).value) + 1;
      end;
      if tmov_id <> 0 then
        with DataSet do
          FieldbyName('MOV_ID').AsInteger := tmov_id;
      if tid <> 0 then
        with DataSet do
          FieldbyName('ID').AsInteger := tid;
    except
      result := false;
    end;
    // end;

  end;
  function Crie_Id(DataSet: TDataSet; nometabela: string): integer;
  var
    tid, tmov_id: integer;
    ClassTeste: TServerMethods1Client;
    arrayjson: TJsonArray;
    str: string;
  begin
    result := 1;
    try
      if (not Dmadofinan.SQLConnection1.Connected) then
        Dmadofinan.SQLConnection1.Connected := True;
      ClassTeste := TServerMethods1Client.Create
        (Dmadofinan.SQLConnection1.DBXConnection);
      str := 'Select MAX(ID)  from ' + nometabela;
      arrayjson := ClassTeste.PesquisaNomes(Dmadofinan.UD_SERVER +
        Dmadofinan.path_escritor, str, '');
      if (arrayjson.Size > 0) then
      begin
        try
          result := StrtoInt(arrayjson.Get(0).value) + 1;
        except
        end;
      end;

    except

    end;
  end;

  function RateieValores_Material_para_Outros(id_mestre: integer;
    valornota, desconto: double): Boolean;
  var
    BMark_mat, BMark_IAlmox, BMark_IGerencial: TBytes;
    tfilter_mat, tfilter_IAlmox, tfilter_IGerencial: string;
    filtered_mat, filtered_IAlmox, filtered_IGerencial: Boolean;
    valoritens: double;
    valor, resto: double;
    quant, maior: double;
    bMarkPivo: TBytes;
    tipoarq: string;
    obeforepost: TDataSetNotifyEvent;

  begin
    tfilter_mat := oMaterial.oTable.Filter;
    filtered_mat := oMaterial.oTable.filtered;
    BMark_mat := oMaterial.oTable.GetBookmark;

    oMaterial.oTable.DisableControls;
    ///
    tfilter_IAlmox := oItensAlmoxarifado.oTable.Filter;
    filtered_IAlmox := oItensAlmoxarifado.oTable.filtered;
    BMark_IAlmox := oItensAlmoxarifado.oTable.GetBookmark;
    oItensAlmoxarifado.oTable.DisableControls;

    tfilter_IGerencial := oItensGerencial.oTable.Filter;
    filtered_IGerencial := oItensGerencial.oTable.filtered;
    BMark_IGerencial := oItensGerencial.oTable.GetBookmark;
    oItensGerencial.oTable.DisableControls;

    // rotina..coloca valores descontados
    oMaterial.oTable.filtered := false;
    oMaterial.oTable.Filter := 'MOV_ID_ORIG = ' + inttostr(id_mestre);
    oMaterial.oTable.filtered := True;

    // if (oMaterial.oTable.

    valoritens := 0;
    oMaterial.oTable.First;
    while not oMaterial.oTable.eof do
    begin
      valoritens := valoritens + oMaterial.oTable.FieldbyName('VALOR').asFloat;
      oMaterial.oTable.next;
    end;

    if (valoritens <> valornota) then
    begin
      obeforepost  := oMaterial.oTable.BeforePost;
      oMaterial.oTable.BeforePost := nil;

      maior := 0;
      tipoarq := '';
      bMarkPivo := nil;
      resto := valornota;
      // valor := valornota + desconto;

      oMaterial.oTable.First;
      while not oMaterial.oTable.eof do
      begin
        oMaterial.oTable.Edit;
        oMaterial.oTable.FieldbyName('VALOR').asFloat :=
          ptRound((oMaterial.oTable.FieldbyName('VALOR').asFloat / valoritens) *
          valornota, 2);
        if oMaterial.oTable.FieldbyName('VALOR').asFloat > maior then
        begin
          maior := oMaterial.oTable.FieldbyName('VALOR').asFloat;
          bMarkPivo := oMaterial.oTable.GetBookmark;
        end;
        resto := resto - oMaterial.oTable.FieldbyName('VALOR').asFloat;
        oMaterial.oTable.Post;
        oMaterial.oTable.next;
      end;
      if (resto <> 0) and (bMarkPivo <> nil) then
      begin
        oMaterial.oTable.GotoBookmark(bMarkPivo);
        oMaterial.oTable.Edit;
        oMaterial.oTable.FieldbyName('VALOR').asFloat :=
          oMaterial.oTable.FieldbyName('VALOR').asFloat + resto;
        oMaterial.oTable.Post;
      end;
      oMaterial.oTable.BeforePost :=obeforepost;
    end;

    // rotina..............
    oMaterial.oTable.First;
    oMaterial.oTable.filtered := false;
    oMaterial.oTable.Filter := 'MOV_ID_ORIG = ' + inttostr(id_mestre);
    oMaterial.oTable.filtered := True;
    while not oMaterial.oTable.eof do
    begin
      valor := oMaterial.oTable.FieldbyName('VALOR').asFloat;
      // valorForn :=  oMaterial.oTable.FieldbyName('VALOR').asFloat +
      // oMaterial.oTable.FieldbyName('VALOR').asFloat
      if (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat <> 0) then
        quant := oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat
      else
        quant := oMaterial.oTable.FieldbyName('QUANT').asFloat;
      maior := 0;
      tipoarq := '';
      bMarkPivo := nil;
      resto := valor;
      oItensAlmoxarifado.oTable.filtered := false;
      oItensAlmoxarifado.oTable.Filter := 'MAT_ID = ' +
        inttostr(oMaterial.oTable.FieldbyName('ID').AsInteger);
      oItensAlmoxarifado.oTable.filtered := True;
      while not(oItensAlmoxarifado.oTable.eof) do
      begin
        oItensAlmoxarifado.oTable.Edit;
        oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat :=
          ptRound(valor * (oItensAlmoxarifado.oTable.FieldbyName('QUANT')
          .asFloat / quant), 2);
        oItensAlmoxarifado.oTable.Post;
        if (oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat > maior) then
        begin
          maior := oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;
          tipoarq := 'ALMOX';
          bMarkPivo := oItensAlmoxarifado.oTable.GetBookmark;
        end;
        resto := resto - oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;
        oItensAlmoxarifado.oTable.next;
      end;
      oItensGerencial.oTable.filtered := false;
      oItensGerencial.oTable.Filter := 'MAT_ID = ' +
        inttostr(oMaterial.oTable.FieldbyName('ID').AsInteger);
      oItensGerencial.oTable.filtered := True;
      while not(oItensGerencial.oTable.eof) do
      begin
        oItensGerencial.oTable.Edit;
        oItensGerencial.oTable.FieldbyName('VALOR').asFloat :=
          ptRound(valor * (oItensGerencial.oTable.FieldbyName('QUANT').asFloat /
          quant), 2);
        oItensGerencial.oTable.Post;
        if (oItensGerencial.oTable.FieldbyName('VALOR').asFloat > maior) then
        begin
          maior := oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
          tipoarq := 'GERENCIAL';
          bMarkPivo := oItensGerencial.oTable.GetBookmark;
        end;
        resto := resto - oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
        oItensGerencial.oTable.next;
      end;
      if (resto <> 0.0) and (bMarkPivo <> nil) then
      begin
        if tipoarq = 'GERENCIAL' then
        begin
          oItensGerencial.oTable.GotoBookmark(bMarkPivo);
          oItensGerencial.oTable.Edit;
          oItensGerencial.oTable.FieldbyName('VALOR').asFloat :=
            oItensGerencial.oTable.FieldbyName('VALOR').asFloat + resto;
          oItensGerencial.oTable.Post;
        end
        else
        begin
          oItensAlmoxarifado.oTable.GotoBookmark(bMarkPivo);
          oItensAlmoxarifado.oTable.Edit;
          oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat :=
            oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat + resto;
          oItensAlmoxarifado.oTable.Post;
        end;
      end;
      oMaterial.oTable.next;
    end;

    oMaterial.oTable.Filter := tfilter_mat;
    oMaterial.oTable.filtered := filtered_mat;
    oMaterial.oTable.GotoBookmark(BMark_mat);
    oMaterial.oTable.EnableControls;

    oItensAlmoxarifado.oTable.Filter := tfilter_IAlmox;
    oItensAlmoxarifado.oTable.filtered := filtered_IAlmox;
    oItensAlmoxarifado.oTable.GotoBookmark(BMark_IAlmox);
    oItensAlmoxarifado.oTable.EnableControls;

    oItensGerencial.oTable.Filter := tfilter_IGerencial;
    oItensGerencial.oTable.filtered := filtered_IGerencial;
    oItensGerencial.oTable.GotoBookmark(BMark_IGerencial);
    oItensGerencial.oTable.EnableControls;

  end;
  function retirezerosfinais(tcampo: string): string;
  begin
    result := tcampo;
    if copy(tcampo, length(tcampo) - 2) = '000' then
      result := copy(tcampo, 1, length(tcampo) - 3)
    else if copy(tcampo, length(tcampo) - 1) = '00' then
      result := copy(tcampo, 1, length(tcampo) - 2)
    else if copy(tcampo, length(tcampo)) = '0' then
      result := copy(tcampo, 1, length(tcampo) - 1);
  end;

  function Arme_Almoxarifado(oQrMov_PgRc: TDataSet): TAdoDataset;
  var

    BMark_Almox, BMark_IAlmox: TBytes;
    tfilter_Almox, tfilter_IAlmox: string;
    filtered_IAlmox, filtered_Almox: Boolean;

  begin
    result := TAdoDataset.Create(self);
    result := DevolveQuery('Select * from movest where id = null',
      Dmadofinan.path_escritor, '', result);
    // SELECT  id, data, cod, tipo, quant, punit, deposito, forn, setor, gleba, quadra,
    // valor, doc, datac, tipo2, codser, tipo_cat, prod, num_mod, centro, obs, mov_id,
    // quant_pa, quant_fr, vlr_pa, vlr_fr, muda_int, numero
    {
      data
      datac
      cod
      tipo = 'E'
      tipo2 = ''
      quant
      valor
      forn -> EMISSOR (NUMCONTA)
      DEPOSITO
      DOC = NF
      MOV_ID - > ref mov_pgrc
      NUMERO - antigo gerado
    }
    oAlmoxarifado.oTable.DisableControls;
    BMark_Almox := oAlmoxarifado.oTable.GetBookmark;

    tfilter_IAlmox := oItensAlmoxarifado.oTable.Filter;
    filtered_IAlmox := oItensAlmoxarifado.oTable.filtered;
    BMark_IAlmox := oItensAlmoxarifado.oTable.GetBookmark;
    oItensAlmoxarifado.oTable.DisableControls;

    with oAlmoxarifado.oTable do
    begin
      // para cada entrada de almoxarifado = 1 record
      First;
      while not eof do
      begin
        oItensAlmoxarifado.oTable.filtered := false;
        oItensAlmoxarifado.oTable.Filter := 'MOV_ID = ' +
          FieldbyName('ID').asString;
        oItensAlmoxarifado.oTable.filtered := True;
        if (oItensAlmoxarifado.oTable.ReCordCount > 0) then
        begin
          oItensAlmoxarifado.oTable.First;
          while (not oItensAlmoxarifado.oTable.eof) do
          begin
            result.Insert;
            result.FieldbyName('DATA').AsDateTime :=
              oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
            result.FieldbyName('DATAC').AsDateTime := result.FieldbyName('DATA')
              .AsDateTime;
            result.FieldbyName('TIPO').asString := 'E';
            result.FieldbyName('TIPO2').asString := '';
            result.FieldbyName('DEPOSITO').asString :=
              oAlmoxarifado.oTable.FieldbyName('DEPOSITO').asString;
            result.FieldbyName('DOC').asString :=
              oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
            result.FieldbyName('MOV_ID').AsInteger :=
              oQrMov_PgRc.FieldbyName('ID').AsInteger;
            result.FieldbyName('FORN').asString :=
              oQrMov_PgRc.FieldbyName('EMISSOR').asString;

            // codigo do material, quant, valor
            result.FieldbyName('COD').asString :=
              oItensAlmoxarifado.oTable.FieldbyName('CODMAT').asString;
            result.FieldbyName('QUANT').asFloat :=
              oItensAlmoxarifado.oTable.FieldbyName('QUANT').asFloat;
            result.FieldbyName('VALOR').asFloat :=
              oItensAlmoxarifado.oTable.FieldbyName('VALOR').asFloat;

            result.Post;
            oItensAlmoxarifado.oTable.next;
          end;
        end;
        next;
      end;
    end;

    oItensAlmoxarifado.oTable.Filter := tfilter_IAlmox;
    oItensAlmoxarifado.oTable.filtered := filtered_IAlmox;
    oItensAlmoxarifado.oTable.GotoBookmark(BMark_IAlmox);
    oItensAlmoxarifado.oTable.EnableControls;

    oAlmoxarifado.oTable.GotoBookmark(BMark_Almox);
    oAlmoxarifado.oTable.EnableControls;

  end;
  function Arme_Gerencial(oQrMov_PgRc: TDataSet): TAdoDataset;
  var

    BMark_Gerencial, BMark_IGerencial: TBytes;
    tfilter_Gerencial, tfilter_IGerencial, tsort: string;
    filtered_IGerencial, filtered_Gerencial: Boolean;
    // primeiravez, Inserte: Boolean;
    tcampo, thistorico: string;
    valor: double;
    virgula: string;
  begin
    result := TAdoDataset.Create(self);
    result := DevolveQuery('Select * from ctacentr where id = null',
      Dmadofinan.path_escritor, '', result);

    // SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat,
    // mov_id, quadra, dbcr, historico, icodser, muda_int
    {
      data
      setor
      gleba
      quadra
      num_mod
      codser
      icodser -> importante
      DBCR = 'D'
      VALOR
      tipomov
    }

    oGerencial.oTable.DisableControls;
    BMark_Gerencial := oGerencial.oTable.GetBookmark;

    tfilter_IGerencial := oItensGerencial.oTable.Filter;
    filtered_IGerencial := oItensGerencial.oTable.filtered;
    tsort := oItensGerencial.oTable.Sort;
    BMark_IGerencial := oItensGerencial.oTable.GetBookmark;
    oItensGerencial.oTable.DisableControls;

    with oGerencial.oTable do
    begin
      First;
      while not eof do
      begin

        oItensGerencial.oTable.filtered := false;
        oItensGerencial.oTable.Filter := '(MOV_ID = ' + FieldbyName('ID')
          .asString + ')' + ' AND ' + '(CODMAT <> '''' )';
        oItensGerencial.oTable.filtered := True;

        if (oItensGerencial.oTable.ReCordCount > 0) then
        begin
          oItensGerencial.oTable.First;
          while (not oItensGerencial.oTable.eof) do
          begin
            result.Insert;
            result.FieldbyName('DATA').AsDateTime :=
              oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
            result.FieldbyName('DBCR').asString := 'D';

            result.FieldbyName('DOC').asString :=
              oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
            result.FieldbyName('MOV_ID').AsInteger :=
              oQrMov_PgRc.FieldbyName('ID').AsInteger;
            // result.FieldbyName('FORN').asString :=
            // oQrMov_PgRc.FieldbyName('EMISSOR').asString;

            result.FieldbyName('CODSER').asString :=
              oGerencial.oTable.FieldbyName('CODSER').asString;
            result.FieldbyName('NUM_MOD').asString :=
              oGerencial.oTable.FieldbyName('NUM_MOD').asString;
            result.FieldbyName('SETOR').asString :=
              oGerencial.oTable.FieldbyName('SETOR').asString;
            result.FieldbyName('GLEBA').asString :=
              oGerencial.oTable.FieldbyName('GLEBA').asString;
            result.FieldbyName('QUADRA').asString :=
              oGerencial.oTable.FieldbyName('QUADRA').asString;
            // codigo do material, quant, valor

            result.FieldbyName('CODMAT').asString :=
              oItensGerencial.oTable.FieldbyName('CODMAT').asString;
            result.FieldbyName('QUANT').asFloat :=
              oItensGerencial.oTable.FieldbyName('QUANT').asFloat;
            result.FieldbyName('VALOR').asFloat :=
              oItensGerencial.oTable.FieldbyName('VALOR').asFloat;
            result.FieldbyName('ICODSER').AsInteger :=
                ICodser_ClassMat(ESTOQUE_TPMAT(result.FieldbyName('CODMAT').asString));
            if result.FieldbyName('ICODSER').AsInteger = 0 then
              result.FieldbyName('ICODSER').AsFloat :=
                oGerencial.oTable.FieldbyName('ICODSER').AsFloat;

            result.FieldbyName('HISTORICO').asString := 'PG ' +
              result.FieldbyName('QUANT').asString + ' ' +
              EstoqueDesc_Unid(result.FieldbyName('CODMAT').asString);

            result.Post;
            oItensGerencial.oTable.next;

          end;
        end;
        oItensGerencial.oTable.filtered := false;
        oItensGerencial.oTable.Filter := '(MOV_ID = ' + FieldbyName('ID')
          .asString + ') ' + ' AND ' + '(CODMAT = '''' )';
        oItensGerencial.oTable.filtered := True;
        oItensGerencial.oTable.Sort := 'VALOR';

        if (oItensGerencial.oTable.ReCordCount > 0) then
        begin
          valor := 0;
          thistorico := '';
          virgula := ' ';
          result.Insert;
          result.FieldbyName('DATA').AsDateTime :=
            oQrMov_PgRc.FieldbyName('DATA').AsDateTime;
          result.FieldbyName('DBCR').asString := 'D';

          result.FieldbyName('DOC').asString :=
            oQrMov_PgRc.FieldbyName('DOC_FISC').asString;
          result.FieldbyName('MOV_ID').AsInteger :=
            oQrMov_PgRc.FieldbyName('ID').AsInteger;
          result.FieldbyName('ICODSER').asFloat := oGerencial.oTable.FieldbyName
            ('ICODSER').asFloat;
          result.FieldbyName('CODSER').asString := oGerencial.oTable.FieldbyName
            ('CODSER').asString;
          result.FieldbyName('NUM_MOD').asString :=
            oGerencial.oTable.FieldbyName('NUM_MOD').asString;
          result.FieldbyName('SETOR').asString := oGerencial.oTable.FieldbyName
            ('SETOR').asString;
          result.FieldbyName('GLEBA').asString := oGerencial.oTable.FieldbyName
            ('GLEBA').asString;
          result.FieldbyName('QUADRA').asString := oGerencial.oTable.FieldbyName
            ('QUADRA').asString;

          oItensGerencial.oTable.First;

          while (not oItensGerencial.oTable.eof) do
          begin
            valor := valor + oItensGerencial.oTable.FieldbyName
              ('VALOR').asFloat;
            tcampo :=
              oItensGerencial.oTable.FieldbyName('QUANT').asString +
              ' '+
              Palavras(oItensGerencial.oTable.FieldbyName('HISTORICO')
              .asString, 2) + ' (' +
              trim(oItensGerencial.oTable.FieldbyName('UNID').asString)+')';
            if (thistorico <> '') then
              virgula := ','
            else
              thistorico := 'PG ';
            thistorico := thistorico + virgula + tcampo;

            oItensGerencial.oTable.next;
          end;

          result.FieldbyName('VALOR').asFloat := valor;
          result.FieldbyName('HISTORICO').asString := thistorico;
          result.Post;

        end;

        next;
      end;
    end;

    oItensGerencial.oTable.Filter := tfilter_IGerencial;
    oItensGerencial.oTable.filtered := filtered_IGerencial;
    oItensGerencial.oTable.GotoBookmark(BMark_IGerencial);
    oItensGerencial.oTable.EnableControls;
    oItensGerencial.oTable.Sort := tsort;
    oGerencial.oTable.GotoBookmark(BMark_Gerencial);
    oGerencial.oTable.EnableControls;

  end;

var
  tliteral, temissor: string;
  id_mestre, id: integer;
  qrMov_pgrc, QrMov_fin, Qr_aprop, Qrmovest, QrCtacentr,QrENF: TAdoDataset;
begin
  //
  // Verifica primeiro se os dados do oMestre estão consistentes
  if oMestre.oTable.FieldbyName('CREDITO').asString = '' then
  begin
    ShowMessage('Falta Preencher o Crédito');
    exit;
  end;

try

  qrMov_pgrc := TAdoDataset.Create(self);
  QrMov_fin := TAdoDataset.Create(self);

  qrMov_pgrc := DevolveQuery('Select * from mov_Pgrc where id = null',
    Dmadofinan.path_escritor, '', qrMov_pgrc);
  // SELECT id, data, valor, debito, credito, tipo, tp_fin, doc,
  // hist, tipo_doc, forn, venc, doc_dupl, nhist, doc_fisc, emissor, data_emi, obs,
  // mov_id, outro_id, serienf, basecalc, isento, outros, icms, livro, codigof, muda_int
  with oMestre.oTable do
  begin
    qrMov_pgrc.Insert;
    qrMov_pgrc.FieldbyName('DATA').AsDateTime := FieldbyName('DATA').AsDateTime;
    qrMov_pgrc.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
      .AsDateTime;
    qrMov_pgrc.FieldbyName('VALOR').asFloat := FieldbyName('VALOR').asFloat;
    qrMov_pgrc.FieldbyName('EMISSOR').asString :=
      Ache_Emissor(FieldbyName('CREDITO').asString);
    qrMov_pgrc.FieldbyName('CREDITO').asString :=
      FieldbyName('CREDITO').asString;
    qrMov_pgrc.FieldbyName('TIPO').asString := 'P';
    qrMov_pgrc.FieldbyName('TP_FIN').AsBoolean := false;
    qrMov_pgrc.FieldbyName('DOC').asString := FieldbyName('DOC').asString;
    // n.NF
    qrMov_pgrc.FieldbyName('DOC_FISC').asString := FieldbyName('DOC_FISC')
      .asString; // n.NF + n.serie
    qrMov_pgrc.FieldbyName('FORN').asString := FieldbyName('FORN').asString;
    Trig_INC_PgRC(qrMov_pgrc, 'MOV_PGRC.DBF');
    qrMov_pgrc.Post;
  end;

  // verificar como vai ser o rateio do desconto
  RateieValores_Material_para_Outros(oMestre.oTable.FieldbyName('ID')
    .AsInteger,oMestre.oTable.FieldbyName('VALOR').AsFloat,oMestre.oTable.FieldbyName('DESCONTO')
    .AsFloat);

  QrMov_fin := DevolveQuery('Select * from mov_fin where id = null',
    Dmadofinan.path_escritor, '', QrMov_fin);
  // select id, data, valor, debito, credito, tipo, tp_fin, tp_ok, doc,
  // mov_id, outro_id, serienf, basecalc, isento, outros, icms, livro, codigof,muda_int

  try
  with oMestre.oTable do
  begin

    oPagamento.oTable.First;
    while not oPagamento.oTable.eof do
    begin
      QrMov_fin.Insert;
      // rever a DATA
      QrMov_fin.FieldbyName('DATA').AsDateTime := oPagamento.oTable.FieldbyName
        ('DATA').AsDateTime;

      QrMov_fin.FieldbyName('VENC').AsDateTime := QrMov_fin.FieldbyName('DATA')
        .AsDateTime;

      QrMov_fin.FieldbyName('DATA_EMI').AsDateTime := FieldbyName('DATA_EMI')
        .AsDateTime;

      QrMov_fin.FieldbyName('VALOR').asFloat := oPagamento.oTable.FieldbyName
        ('VALOR').asFloat;
      QrMov_fin.FieldbyName('TP_FIN').AsBoolean := True;
      QrMov_fin.FieldbyName('TIPO').asString := 'P';
      if QrMov_fin.FieldbyName('HIST').asString = '' then
        QrMov_fin.FieldbyName('HIST').asString := 'PAGAM '+'NF '+FieldbyName('DOC_FISC').asString;
      QrMov_fin.FieldbyName('DEBITO').asString :=
        FieldbyName('CREDITO').asString;
      QrMov_fin.FieldbyName('DOC_FISC').asString :=
        FieldbyName('DOC_FISC').asString;
      QrMov_fin.FieldbyName('EMISSOR').asString :=
        FieldbyName('EMISSOR').asString;

      QrMov_fin.FieldbyName('OUTRO_ID').AsInteger :=
        oMestre.oTable.FieldbyName('MOV_ID').AsInteger;

      QrMov_fin.FieldbyName('FORN').asString := oPagamento.oTable.FieldbyName
        ('FORN').asString;

      QrMov_fin.FieldbyName('CREDITO').asString := oPagamento.oTable.FieldbyName
        ('CREDITO').asString;;
      QrMov_fin.Post;
      oPagamento.oTable.next;
    end;
  end;
  except
      ShowMessage('Erro ao Preparar a Pagar');
      raise;
  end;

  try
    Qrmovest := Arme_Almoxarifado(qrMov_pgrc);
  except
     ShowMessage('Erro ao Preparar Almoxarifado');
     raise;
  end;

  try
    QrCtacentr := Arme_Gerencial(qrMov_pgrc);
  except
    ShowMessage('Erro ao Preparar Gerencial');
    raise;
  end;

except
    ShowMessage('Gravação não foi realizada');
    exit;
end;
// começa gravação
try
  try
    qrMov_pgrc.Edit;
    Trig_INC_PgRC(qrMov_pgrc, 'MOV_PGRC');
    qrMov_pgrc.Post;
    InsereRegistroComID(qrMov_pgrc, Dmadofinan.path_escritor,
      'MOV_PGRC', 0, nil);
  except
    ShowMessage('Erro ao gravar MOV_PGRC');
    raise;
  end;
  try
    QrMov_fin.First;
    while not QrMov_fin.eof do
    begin
      QrMov_fin.Edit;
      Trig_INC_PgRC(QrMov_fin, 'MOV_FIN.DBF');
      QrMov_fin.FieldbyName('OUTRO_ID').AsInteger :=
        qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
      QrMov_fin.Post;
      InsereRegistroComID(QrMov_fin, Dmadofinan.path_escritor,
        'MOV_FIN', 0, nil);
      QrMov_fin.next;
    end;
  except
    ShowMessage('Erro ao gravar MOV_FIN');
    raise;
  end;
  try
    QrCtacentr.First;
    id := Crie_Id(QrCtacentr, 'CTACENTR');
    while not QrCtacentr.eof do
    begin
      QrCtacentr.Edit;
      QrCtacentr.FieldbyName('ID').AsInteger := id;
      QrCtacentr.FieldbyName('MOV_ID').AsInteger :=
        qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
      INC(id, 1);
      QrCtacentr.Post;
      InsereRegistroComID(QrCtacentr, Dmadofinan.path_escritor,
        'CTACENTR', 0, nil);
      QrCtacentr.next;
    end;
  except
    ShowMessage('Erro ao gravar CTACENTR');
    raise;
  end;
  try
    Qrmovest.First;
    id := Crie_Id(Qrmovest, 'MOVEST');
    while not Qrmovest.eof do
    begin
      Qrmovest.Edit;
      Qrmovest.FieldbyName('ID').AsInteger := id;
      Qrmovest.FieldbyName('MOV_ID').AsInteger :=
        qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
      INC(id, 1);
      Qrmovest.Post;
      InsereRegistroComID(Qrmovest, Dmadofinan.path_escritor, 'MOVEST', 0, nil);
      Qrmovest.next;
    end;
  except
     ShowMessage('Erro ao gravar MOVEST');
     raise;
  end;

  try
    QrENF := TAdoDataset.Create(self);
    qrENF := DevolveQuery('SELECT * FROM NF_REFER where id = null',dmadofinan.PATH_ESCRITOR,'',QrENF);
    qrENF.Insert;
    qrENf.FieldByName('ID').AsInteger := Crie_Id(qrENF, 'NF_REFER');
    qrENf.FieldByName('ID_ENF').asString := oMestre.oTable.FieldByName('ID_ENF').AsString;
    qrENf.FieldByName('SERIE').asString := oMestre.oTable.FieldByName('VERSAO').AsString;
    qrENf.FieldByName('MOV_ID').AsInteger := qrMov_pgrc.FieldbyName('MOV_ID').AsInteger;
    qrENF.Post;
    InsereRegistroComID(QrENF, Dmadofinan.path_escritor, 'NF_REFER', 0, nil);
  except
    ShowMessage('Erro ao gravar NF_REFER');
    raise;
  end;

except
    ShowMessage('Problemas ao Gravar! Exclua o que foi ainda Gravado no PG_RC!');
    exit;
end;

ShowMessage('Sucesso Gravação');
oMestre.oTable.Delete;

  // DevolveQuery('Select * from ctacentr where id = null',
  // Dmadofinan.path_escritor, '', QrCtacentr);
  // SELECT id, data, doc, setor, gleba, num_mod, codser, perc, valor, tipomov, quant, codmat,
  // mov_id, quadra, dbcr, historico, icodser, muda_int
  {
    data
    setor
    gleba
    quadra
    num_mod
    codser
    icodser -> importante
    DBCR = 'D'
    VALOR
    tipomov
  }

{  id_mestre := oMestre.oTable.FieldbyName('ID').AsInteger;
  tliteral := 'Credito:' + oMestre.oTable.FieldbyName('CREDITO').asString +
    Chr(13) + Chr(10);
  tliteral := tliteral + 'Valor:' + oMestre.oTable.FieldbyName('VALOR').asString
    + Chr(13) + Chr(10);

  { tliteral := 'Periodo:' + FormatDateTime('dd/mm/yyyy', dtData1.date) + ' a '
    + FormatDateTime('dd/mm/yyyy', dtData2.date) + Chr(13) + Chr(10);
    tliteral := tliteral + 'Altera Tabela ' + cbTabelas.Text + Chr(13)
    + Chr(10);
    if (tsetor <> tsetor2) and (tsetor2 <> '') AND (tsetor <> '') then
    begin
    tliteral := tliteral + 'Setor: ' + tsetor + ' para ' + tsetor2 + Chr(13)
    + Chr(10);
    end;
    if (tcentro <> tcentro2) and (tcentro2 <> '') AND (tcentro <> '') then
    begin
    tliteral := tliteral + 'Centro: ' + tcentro + ' para ' + tcentro2 +
    Chr(13) + Chr(10);
    end;
    if (tquadra <> tquadra2) and (tquadra2 <> '') AND (tquadra <> '') then
    begin
    tliteral := tliteral + 'Quadra: ' + tquadra + ' para ' + tquadra2 +
    Chr(13) + Chr(10);
    end;
    if (tnum <> tnum2) and (tnum2 <> '') AND (tnum <> '') then
    begin
    tliteral := tliteral + 'Modelo: ' + tnum + ' para ' + tnum2 + Chr(13)
    + Chr(10);
    end;
    if (tcodser <> tcodser2) and (tcodser2 <> '') AND (tcodser <> '') then
    begin
    tliteral := tliteral + 'Servico: ' + tcodser + ' para ' + tcodser2 +
    Chr(13) + Chr(10);
    end;
  }

 // if Application.MessageBox(PwideChar(tliteral + 'Confirma?'), 'Decida',
   // MB_YESNO) = IDNO then
   // exit;

end;

procedure TfrmTesteXML.Dataset_transfereUpdate(Sender: TObject);
var
  BMark: TBytes;
  zerado: Boolean;
begin
  //
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    ((DsDados.DataSet as TAdoDataset).Name = 'MOV_PGRC') then
  begin
    if oMaterial.oTable.ReCordCount = 0 then
    begin
      (Sender as TAction).Enabled := True;
      if (oPagamento.Campos.Total[oPagamento.Campos.IndexOf('VALOR')] <>
        oMestre.oTable.FieldbyName('VALOR').asFloat) then
        (Sender as TAction).Enabled := false;

    end
    else
    begin
      (Sender as TAction).Enabled := false;
    end;

  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.NewAlmoxExecute(Sender: TObject);
var
  oform: TfrmCadEstoque;
  objGuarde: TObjDOc;
  lvlwidthmain, lvlwidthwind: integer;
  lvlheightmain, lvlheightwind: integer;
  opala: string;
  result: integer;
  obeforepost: TDataSetNotifyEvent;
begin
  oform := TfrmCadEstoque.Create(Application);
  oform.FormStyle := fsNormal;
  oform.Visible := false;
  // 'Descrição do Material:';
  if oMaterial.oTable.ReCordCount > 0 then
  begin
    // oform.spMonta.Click;

    opala := Palavras(oMaterial.oTable.FieldbyName('HISTORICO').asString, 1);
    oform.ofiltro_extra := ' (DESC LIKE ' + QuotedStr('%' + opala + '%') + ') ';
    oform.odesc_extra := Palavras(oMaterial.oTable.FieldbyName('HISTORICO')
      .asString, 4);
    oform.ounid_extra := oMaterial.oTable.FieldbyName('UNID').asString;
    // oform.oPesquisa.Linhas.Dado[1,0] := opala;
    oform.btnOk.Visible := True;
    oform.btnCancel.Visible := True;

  end;
  result := oform.ShowModal;

  Dmadofinan.AtualQuery('CADEST');
  with Dmadofinan.QrCadMat do
  begin
    // if active = false then active := true;
    filtered := false;
    First;
    dbcbItemsMat.Items.clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldbyName('COD').asString;
      objGuarde.tnum := FieldbyName('UNID').asString;
      dbcbItemsMat.Items.AddObject(FieldbyName('Descr').asString, objGuarde);
      next;
    end;
    // Active := false;
  end;

  if (result = mrOk) and (oform.oMestre.oTable.ReCordCount > 0) then
  begin
    //
    if oMaterial.oTable.State in [dsInsert, dsEdit] then
    begin
      oMaterial.oTable.FieldbyName('CODMAT').asString :=
        oform.oMestre.oTable.FieldbyName('COD').asString;
      oMaterial.oTable.FieldbyName('UNID_NOVO').asString :=
        oform.oMestre.oTable.FieldbyName('UNID').asString;
      if (trim(oMaterial.oTable.FieldbyName('UNID_NOVO').asString)
        = trim(oMaterial.oTable.FieldbyName('UNID').asString)) and
        (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat = 0.0) then
        oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat :=
          oMaterial.oTable.FieldbyName('QUANT').asFloat;
    end
    else
    begin
      obeforepost := oMaterial.oTable.BeforePost;
      try
        oMaterial.oTable.BeforePost := nil;
        oMaterial.oTable.DisableControls;
        oMaterial.oTable.Edit;
        oMaterial.oTable.FieldbyName('CODMAT').asString :=
          oform.oMestre.oTable.FieldbyName('COD').asString;
        oMaterial.oTable.FieldbyName('UNID_NOVO').asString :=
          oform.oMestre.oTable.FieldbyName('UNID').asString;
        if (trim(oMaterial.oTable.FieldbyName('UNID_NOVO').asString)
          = trim(oMaterial.oTable.FieldbyName('UNID').asString)) and
          (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat = 0.0) then
          oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat :=
            oMaterial.oTable.FieldbyName('QUANT').asFloat;
        oMaterial.oTable.Post;
      finally
        oMaterial.DbGrid.Refresh;
        oMaterial.oTable.EnableControls;
        oMaterial.oTable.BeforePost := obeforepost;
      end;

    end;

  end;
  // oform.Destroy;

end;

procedure TfrmTesteXML.NewAlmoxUpdate(Sender: TObject);
var
  verdade: Boolean;
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    ((DsDados.DataSet as TAdoDataset).Name = 'CTACENTR') then
  begin
    verdade := True;
    if (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat <> 0.0) then
    begin
      if (oMaterial.oTable.FieldbyName('SDOQUANT').asFloat <>
        oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat) then
        verdade := false;
    end
    else if (oMaterial.oTable.FieldbyName('QUANT').asFloat <> 0.0) then
    begin
      if (oMaterial.oTable.FieldbyName('SDOQUANT').asFloat <>
        oMaterial.oTable.FieldbyName('QUANT').asFloat) then
        verdade := false;

    end;

    (Sender as TAction).Enabled := verdade;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.dbgMaterialEnter(Sender: TObject);
begin
  EditeDados := EditeMateriais;
  DsDados := dsMaterial;
end;

procedure TfrmTesteXML.DBGGerencialEnter(Sender: TObject);
begin
  EditeDados := EditeCentro;
  DsDados := dsGerencial;
  if (tsItensGerencial.TabVisible) and (oitensGerencial.oTable.RecordCount > 0) then
     pcItens.ActivePage := tsItensGerencial
  else
  begin
    if pcItens.TabIndex <> 0 then
       pcItens.ActivePage := tsItensMaterial;
  end;
end;

procedure TfrmTesteXML.DBGAlmoxarifadoEnter(Sender: TObject);
begin
  DsDados := dsAlmoxarifado;
  EditeDados := EditeAlmoxarifado;
  if (tsItensAlmox.TabVisible) and (oitensAlmoxarifado.oTable.RecordCount > 0)  then
    pcItens.ActivePage := tsItensAlmox
  else
    begin
    if pcItens.TabIndex <> 0 then
       pcItens.ActivePage := tsItensMaterial;
  end;



end;



procedure TfrmTesteXML.DBGItensAlmoxEnter(Sender: TObject);
begin
  DsDados := dsItensAlmox;
  EditeDados := nil;
end;

procedure TfrmTesteXML.DBGItensAlmoxExit(Sender: TObject);
begin
if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSALMOXARIFADO')
    and  (DsDados.DataSet.State in [dsEdit])  then
  begin
    DsDados.DataSet.Post;
  end;

end;

procedure TfrmTesteXML.DBGItensGerencialEnter(Sender: TObject);
begin
  DsDados := dsItensgerencial;
  EditeDados := nil;

end;

procedure TfrmTesteXML.DBGItensGerencialExit(Sender: TObject);
begin
if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSGerencial')
    and  (DsDados.DataSet.State in [dsEdit])    then
  begin
    DsDados.DataSet.Post;
  end;
end;

procedure TfrmTesteXML.DBGMestreEnter(Sender: TObject);
begin
  EditeDados := EditeMestre;
  DsDados := dsMestre;
  // tsItensDetalhe.Enabled := true;
  // tsItensAlmox.Enabled := false;
  // tsItensGerencial.Enabled := false;
  pcItens.ActivePage := tsItensMaterial;
end;

procedure TfrmTesteXML.DBGPagamentoEnter(Sender: TObject);
begin
  DsDados := dsPagamento;
  EditeDados := EditePagamento;
end;


procedure TfrmTesteXML.DEPOSITOSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_DEPOSITO)
  else
    TStringField(Sender).value := '';

end;

procedure TfrmTesteXML.DataSetCancel1Execute(Sender: TObject);
begin
  DsDados.DataSet.Cancel;
end;

procedure TfrmTesteXML.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).Enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.EditCopy1Update(Sender: TObject);
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (uppercase((DsDados.DataSet as TAdoDataset).Name) <> 'CTACENTR') then
  begin
    (Sender as TAction).Enabled := false;
  end
  else
  begin
    if (DsDados <> nil) and (DsDados.DataSet <> nil) and
      (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'CTACENTR') and
      (dbgMaterial.SelectedRows.Count > 0) then
      (Sender as TAction).Enabled := True
    else
      (Sender as TAction).Enabled := false;
  end;

end;

procedure TfrmTesteXML.EditCopy1Execute(Sender: TObject);
var
  MeuClip: TClipBoard;
  i, j: integer;
  linha, coluna: integer;

begin
  MeuClip := ClipBoard;

  MeuClip.Open;
  MeuClip.clear;
  Memo1.clear;
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'CTACENTR') then
  Begin
    with (dbgMaterial.DataSource.DataSet as TAdoDataset) do
      for i := 0 to dbgMaterial.SelectedRows.Count - 1 do
      begin
        try
          GotoBookmark(dbgMaterial.SelectedRows.Items[i]);
        except
          continue;
        end;
        Memo1.Lines.Add('');
        Memo1.Lines.Strings[i] := dbgMaterial.DataSource.DataSet.Name + ':' +
          dbgMaterial.DataSource.DataSet.FieldbyName('ID').asString;
      end;
    MeuClip.SetComponent(Memo1);

    MeuClip.Close;
  end;
end;

procedure TfrmTesteXML.EditPaste1Update(Sender: TObject);
var
  MeuClip: TClipBoard;
  i: integer;
  verdade: Boolean;
  // objTrab: TRecTrab;

begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    ((uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSALMOXARIFADO') or
    (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSGERENCIAL')) then
  begin
    verdade := ((uppercase((DsDados.DataSet as TAdoDataset).Name)
      = 'ITENSALMOXARIFADO') and (dsAlmoxarifado.DataSet.ReCordCount > 0)) or
      ((uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSGERENCIAL') and
      (dsGerencial.DataSet.ReCordCount > 0));

    MeuClip := ClipBoard;
    if MeuClip.HasFormat(CF_COMPONENT) and verdade then
      (Sender as TAction).Enabled := True
    else
      (Sender as TAction).Enabled := false;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.Dataset_nfsGerencialExecute(Sender: TObject);
var
  { ind, i: integer;
    subcampo: string;
    tabela: string;
    id: integer; }
  adodataset: TAdoDataset;
  BMark: TBytes;
  fieldNotify: TFieldNotifyEvent;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: Boolean;
  lista: TStrings;
  i: integer;
begin
  if (oMaterial.oTable.ReCordCount = 0) then
    exit;

  lista := TStringList.Create();

  adodataset := oMaterial.oTable;

  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;
  adodataset.First;
  while (not adodataset.eof) do
  begin
    lista.Add(adodataset.FieldbyName('ID').asString);
    adodataset.next;
  end;
  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  // adodataset.filtered := false;

  fieldNotify := oItensGerencial.oTable.FindField('QUANT').onValidate;
  oItensGerencial.oTable.FindField('QUANT').onValidate := nil;

  for i := 0 to lista.Count - 1 do
  begin
    adodataset.filtered := false;
    adodataset.Filter := 'ID = ' + lista[i];
    adodataset.filtered := True;

    with oItensGerencial.oTable do
    begin
      try
        Append;

        INC(ID_ITENSGERENCIAL, 1);
        FieldbyName('MOV_ID').AsInteger := oGerencial.oTable.FieldbyName('ID')
          .AsInteger;
        FieldbyName('ID').AsInteger := ID_ITENSGERENCIAL;

        FieldbyName('NF_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
          .AsInteger;

        FieldbyName('MAT_ID').asString := adodataset.FieldbyName('ID').asString;
        FieldbyName('HISTORICO').asString :=
          adodataset.FieldbyName('HISTORICO').asString;
        FieldbyName('UNID').asString := adodataset.FieldbyName('UNID').asString;
        FieldbyName('QUANT').asString :=
          adodataset.FieldbyName('QUANT').asString;
        FieldbyName('VALOR').asString :=
          adodataset.FieldbyName('VALOR').asString;
        FieldbyName('CODMAT').asString :=
          adodataset.FieldbyName('CODMAT').asString;
        FieldbyName('UNID_NOVO').asString :=
          adodataset.FieldbyName('UNID_NOVO').asString;
        FieldbyName('QUANT_NOVO').asString :=
          adodataset.FieldbyName('QUANT_NOVO').asString;
        FieldbyName('QUANT').asString :=
          adodataset.FieldbyName('SDOQUANT').asString;
        FieldbyName('QUANT_ANT').asFloat := FieldbyName('QUANT').asFloat;
        if (FieldbyName('QUANT_NOVO').asFloat <> 0.0) then
        begin
          FieldbyName('UNID').asString := FieldbyName('UNID_NOVO').asString
        end;
        Post;
      finally
      end;
    end;

    adodataset.Edit;
    adodataset.FieldbyName('MOV_ID').AsInteger :=
      adodataset.FieldbyName('MOV_ID_ORIG').AsInteger + 90000;
    adodataset.FieldbyName('SDOVALOR').asFloat := 0;
    adodataset.FieldbyName('SDOQUANT').asFloat := 0;
    adodataset.Post;
  end;
  oItensGerencial.oTable.FindField('QUANT').onValidate := fieldNotify;

  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;

  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  lista.Destroy;
  pcItens.ActivePage := tsItensGerencial;

  // oGerencial.oTable.AfterScroll(oGerencial.oTable);
end;

procedure TfrmTesteXML.Dataset_nfsGerencialUpdate(Sender: TObject);
var
  verdade: Boolean;
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    ((DsDados.DataSet as TAdoDataset).Name = 'GERENCIAL') then
  begin
    verdade := not(DsDados.DataSet.Bof and DsDados.DataSet.eof) and
      not(DsDados.DataSet.State in [dsEdit, dsInsert]);
    if oMaterial.oTable.ReCordCount = 0 then
      verdade := false;
    (Sender as TAction).Enabled := verdade;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmTesteXML.EditPaste1Execute(Sender: TObject);

  function LeiaCampos(tabela_id: string; almox_codmat: Boolean): TStringList;
  var
    ind, i: integer;
    subcampo: string;
    tabela: string;
    id: integer;
    adodataset: TAdoDataset;
    BMark: TBytes;
    BeforePost, AfterPost: TDataSetNotifyEvent;
    tfilter: string;
    filtered: Boolean;
  begin
    result := TStringList.Create;
    i := pos(':', tabela_id);
    tabela := copy(tabela_id, 1, i - 1);
    try
      tabela_id := copy(tabela_id, i + 1);
      id := StrtoInt(tabela_id)
    except
    end;
    if tabela = 'CTACENTR' then
    begin
      adodataset := oMaterial.oTable;
    end
    else
      exit;

    adodataset.DisableControls;
    BeforePost := adodataset.BeforePost;
    AfterPost := adodataset.AfterPost;
    adodataset.BeforePost := nil;
    adodataset.AfterPost := nil;

    BMark := adodataset.GetBookmark;
    tfilter := adodataset.Filter;
    filtered := adodataset.filtered;
    adodataset.filtered := false;
    adodataset.Filter := 'ID = ' + inttostr(id);
    adodataset.filtered := True;
    if adodataset.ReCordCount > 0 then
    begin
      if almox_codmat and (trim(adodataset.FieldbyName('CODMAT').asString) = '')
      then
      begin
        adodataset.Filter := tfilter;
        adodataset.filtered := filtered;
        // adodataset.GotoBookmark(BMark);
        adodataset.EnableControls;
        adodataset.BeforePost := BeforePost;
        adodataset.AfterPost := AfterPost;
        exit;
      end;

      result.Add(adodataset.FieldbyName('ID').asString);
      result.Add(adodataset.FieldbyName('HISTORICO').asString);
      result.Add(adodataset.FieldbyName('UNID').asString);
      result.Add(adodataset.FieldbyName('QUANT').asString);
      result.Add(adodataset.FieldbyName('VALOR').asString);
      result.Add(adodataset.FieldbyName('CODMAT').asString);
      result.Add(adodataset.FieldbyName('UNID_NOVO').asString);
      result.Add(adodataset.FieldbyName('QUANT_NOVO').asString);
      result.Add(adodataset.FieldbyName('SDOQUANT').asString);
    end;

    adodataset.Edit;
    adodataset.FieldbyName('MOV_ID').AsInteger :=
      adodataset.FieldbyName('MOV_ID_ORIG').AsInteger + 90000;
    adodataset.FieldbyName('SDOVALOR').asFloat := 0;
    adodataset.FieldbyName('SDOQUANT').asFloat := 0;
    adodataset.Post;
    adodataset.Filter := tfilter;
    adodataset.filtered := filtered;
    // adodataset.GotoBookmark(BMark);
    adodataset.EnableControls;
    adodataset.BeforePost := BeforePost;
    adodataset.AfterPost := AfterPost;
  end;

var
  MeuClip: TClipBoard;
  i: integer;
  // objTrab: TRecTrab;
  oMemo: TMemo;
  ocampos: TStringList;
  curcontrol: TwinCOntrol;
  oFiltro: TAdoFiltroEspecial;
  fieldNotify: TFieldNotifyEvent;
  almox_codmat: Boolean;
begin
  try
    curcontrol := self.ActiveControl;
    MeuClip := ClipBoard;
    MeuClip.Open;
    Memo1.Width := 250; // atenção o tamanho condiciona as pegadas
    oMemo := MeuClip.GetComponent(self, Memo1.parent) as TMemo;
    if (DsDados <> nil) and
      ((uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSALMOXARIFADO')
      or (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSGERENCIAL'))
    then
    begin
      if (uppercase((DsDados.DataSet as TAdoDataset).Name) = 'ITENSALMOXARIFADO')
      then
        oFiltro := oItensAlmoxarifado
      else
        oFiltro := oItensGerencial;

      for i := 0 to oMemo.Lines.Count - 1 do
      begin
        almox_codmat := false;
        if (oFiltro.oTable.Name = 'ITENSALMOXARIFADO') then
          almox_codmat := True;
        ocampos := LeiaCampos(oMemo.Lines.Strings[i], almox_codmat);
        if (ocampos.Count = 0) then
          continue;

        { if (trim(ocampos.Strings[5]) = '') and
          (oFiltro.oTable.Name = 'ITENSALMOXARIFADO') then
          continue; }

        fieldNotify := oFiltro.oTable.FindField('QUANT').onValidate;
        oFiltro.oTable.FindField('QUANT').onValidate := nil;
        with oFiltro.oTable do
        begin
          try
            // Edit;
            Append;

            if (oFiltro.oTable.Name = 'ITENSALMOXARIFADO') then
            begin
              FieldbyName('MOV_ID').AsInteger :=
                oAlmoxarifado.oTable.FieldbyName('ID').AsInteger;
              INC(ID_ITENSALMOXARIFADO, 1);
              FieldbyName('ID').AsInteger := ID_ITENSALMOXARIFADO;
            end
            else if (oFiltro.oTable.Name = 'ITENSGERENCIAL') then
            begin
              INC(ID_ITENSGERENCIAL, 1);
              FieldbyName('MOV_ID').AsInteger := oGerencial.oTable.FieldbyName
                ('ID').AsInteger;
              FieldbyName('ID').AsInteger := ID_ITENSGERENCIAL;
            end;
            FieldbyName('NF_ID').AsInteger := oMestre.oTable.FieldbyName('ID')
              .AsInteger;

            FieldbyName('MAT_ID').asString := ocampos.Strings[0];
            FieldbyName('HISTORICO').asString := ocampos.Strings[1];
            FieldbyName('UNID').asString := ocampos.Strings[2];
            FieldbyName('QUANT').asString := ocampos.Strings[3];
            FieldbyName('VALOR').asString := ocampos.Strings[4];
            FieldbyName('CODMAT').asString := ocampos.Strings[5];
            FieldbyName('UNID_NOVO').asString := ocampos.Strings[6];
            FieldbyName('QUANT_NOVO').asString := ocampos.Strings[7];
            FieldbyName('QUANT').asString := ocampos.Strings[8];
            FieldbyName('QUANT_ANT').asFloat := FieldbyName('QUANT').asFloat;
            if (FieldbyName('QUANT_NOVO').asFloat <> 0.0) then
            begin
              FieldbyName('UNID').asString := FieldbyName('UNID_NOVO').asString
            end;
            Post;
          finally
          end;
        end;
        oFiltro.oTable.FindField('QUANT').onValidate := fieldNotify;
      end;
    end;
    // apague as selecões que foram utilizadas
    dbgMaterial.SelectedRows.clear;
    MeuClip.clear;
    MeuClip.Close;
    curcontrol.SetFocus;
  except
    ShowMessage('Ocorreu um erro ao colar linhas');
  end;
end;

procedure TfrmTesteXML.ItemsBeforePost(DataSet: TDataSet);

var
  id_item_nf: integer;
  adodataset: TAdoDataset;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: Boolean;
  totquant: double;
  sdo_item: double;
begin
  //
  if (DataSet.State in [dsEdit]) then
  begin
    // valor que irá entrar no sdo das nfs
    // se for positivo soma ao saldo
    // se for negativo abate do saldo //
    totquant := DataSet.FieldbyName('QUANT_ANT').asFloat -
      DataSet.FieldbyName('QUANT').asFloat;
    id_item_nf := DataSet.FieldbyName('MAT_ID').AsInteger;

    adodataset := oMaterial.oTable;

    adodataset.DisableControls;
    BeforePost := adodataset.BeforePost;
    AfterPost := adodataset.AfterPost;
    adodataset.BeforePost := nil;
    adodataset.AfterPost := nil;

    BMark := adodataset.GetBookmark;
    tfilter := adodataset.Filter;
    filtered := adodataset.filtered;
    adodataset.filtered := false;
    adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
    adodataset.filtered := True;
    if (adodataset.ReCordCount > 0) then
    begin
      sdo_item := adodataset.FieldbyName('SDOQUANT').asFloat;
      sdo_item := sdo_item + totquant;
      if (sdo_item < 0) then
      begin
        ShowMessage('Saldo Resultante Negativo!!!');
        adodataset.Filter := tfilter;
        adodataset.filtered := filtered;
        adodataset.GotoBookmark(BMark);
        adodataset.EnableControls;
        adodataset.BeforePost := BeforePost;
        adodataset.AfterPost := AfterPost;
        DataSet.Cancel;
        Abort;
      end;
      adodataset.Edit;
      adodataset.FieldbyName('MOV_ID').AsInteger :=
        adodataset.FieldbyName('MOV_ID_ORIG').AsInteger;
      adodataset.FieldbyName('SDOVALOR').asFloat := 0;
      adodataset.FieldbyName('SDOQUANT').asFloat := sdo_item;
      adodataset.Post;
    end;
    adodataset.Filter := tfilter;
    adodataset.filtered := filtered;
    adodataset.GotoBookmark(BMark);
    adodataset.EnableControls;
    adodataset.BeforePost := BeforePost;
    adodataset.AfterPost := AfterPost;
    DataSet.FieldbyName('QUANT_ANT').asFloat :=
      DataSet.FieldbyName('QUANT').asFloat;
  end;

end;

procedure TfrmTesteXML.ItemsBeforeDelete(DataSet: TDataSet);
var
  id_item_nf: integer;
  adodataset: TAdoDataset;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: Boolean;
  totquant: double;
  sdo_item: double;
begin
  //
  adodataset := oMaterial.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;

  totquant := DataSet.FieldbyName('QUANT').asFloat;
  id_item_nf := DataSet.FieldbyName('MAT_ID').AsInteger;

  adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
  adodataset.filtered := True;
  if (adodataset.ReCordCount > 0) then
  begin
    sdo_item := adodataset.FieldbyName('SDOQUANT').asFloat;
    sdo_item := sdo_item + totquant;
    adodataset.Edit;
    adodataset.FieldbyName('MOV_ID').AsInteger :=
      adodataset.FieldbyName('MOV_ID_ORIG').AsInteger;
    adodataset.FieldbyName('SDOQUANT').asFloat := sdo_item;
    adodataset.Post;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(BMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
end;

procedure TfrmTesteXML.Valide_Quant(Sender: TField);

//
var
  id_item_nf: integer;
  adodataset: TAdoDataset;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  filtered: Boolean;
  totquant: double;
  sdo_item: double;
  oDataSet: TDataSet;
begin
  //
  if TFloatField(Sender).value < 0 then
    raise EInvalidOp.CreateFmt('Numero Negativo???', []);

  if TFloatField(Sender).value = 0 then
    raise EInvalidOp.CreateFmt('Quant ZERO???', []);

  oDataSet := (Sender as TField).DataSet;
  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
  totquant := oDataSet.FieldbyName('QUANT_ANT').asFloat -
    TFloatField(Sender).value;
  id_item_nf := oDataSet.FieldbyName('MAT_ID').AsInteger;
  adodataset := oMaterial.oTable;

  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;
  adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
  adodataset.filtered := True;
  if (adodataset.ReCordCount > 0) then
  begin
    sdo_item := adodataset.FieldbyName('SDOQUANT').asFloat;
    sdo_item := sdo_item + totquant;
    if (sdo_item < 0) then
    begin
      adodataset.Filter := tfilter;
      adodataset.filtered := filtered;
      adodataset.GotoBookmark(BMark);
      adodataset.EnableControls;
      adodataset.BeforePost := BeforePost;
      adodataset.AfterPost := AfterPost;
      raise EInvalidOp.CreateFmt('Quant > Saldo ?', []);
    end;
  end;
  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(BMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
end;

procedure TfrmTesteXML.GerencialBeforeDelete(DataSet: TDataSet);
var
  id_item_nf: integer;
  adodataset: TAdoDataset;
  BMark: TBytes;
  BeforePost, AfterPost, BeforeDelete: TDataSetNotifyEvent;
  tfilter: string;
  filtered: Boolean;
  totquant: double;
  sdo_item: double;
  oDataSet: TDataSet;
  oFiltro: TAdoFiltroEspecial;
begin
  if not(MessageDlg('Confirma Delete?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  // verifica se existem itemns ligados a este lançamento e os libera..
  if (uppercase(DataSet.Name) = 'ALMOXARIFADO') then
    oFiltro := oItensAlmoxarifado
  else if (uppercase(DataSet.Name) = 'GERENCIAL') then
    oFiltro := oItensGerencial
  else
    exit;

  if (oFiltro.oTable.ReCordCount < 1) then
    exit;

  adodataset := oMaterial.oTable;

  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  filtered := adodataset.filtered;
  adodataset.filtered := false;

  oFiltro.oTable.First;
  while (not oFiltro.oTable.eof) do
  begin
    totquant := oFiltro.oTable.FieldbyName('QUANT').asFloat;
    id_item_nf := oFiltro.oTable.FieldbyName('MAT_ID').AsInteger;

    adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
    adodataset.filtered := True;
    if (adodataset.ReCordCount > 0) then
    begin
      sdo_item := adodataset.FieldbyName('SDOQUANT').asFloat;
      sdo_item := sdo_item + totquant;
      adodataset.Edit;
      adodataset.FieldbyName('MOV_ID').AsInteger :=
        adodataset.FieldbyName('MOV_ID_ORIG').AsInteger;
      adodataset.FieldbyName('SDOQUANT').asFloat := sdo_item;
      adodataset.Post;
    end;
    oFiltro.oTable.next;
  end;

  // exclui todos
  BeforeDelete := oFiltro.oTable.BeforeDelete;
  oFiltro.oTable.BeforeDelete := nil;
  oFiltro.oTable.First;
  while (not oFiltro.oTable.eof) do
    oFiltro.oTable.delete;
  oFiltro.oTable.BeforeDelete := BeforeDelete;

  adodataset.Filter := tfilter;
  adodataset.filtered := filtered;
  adodataset.GotoBookmark(BMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
end;

/// VALIDAçÃO
///
procedure TfrmTesteXML.Valide_RangeDetalhe(Sender: TField);
var
  ttotal, tvalor: double;
begin
  with Sender as TField do
  begin
    if DataSet.Name = 'MOV_FIN' then
    begin
      // SetEdit_PonhaValor(Sender,Tfield(sender).Text);
      // Tfield(sender).OnSetText(Sender,Tfield(sender).Text);
      // tvalor := TFloatField(Sender).value;
      tvalor := value;
      tvalor := checkstrtofloat(Text);
      with oPagamento do
        if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] and
          Emaior(Campos.Total[Campos.IndexOf(FieldName)],
          oMestre.oTable.FieldbyName(FieldName).asFloat) then
          raise ERangeError.CreateFmt('Número Ultrapassa Valor Mestre',
            [oMestre.oTable.FieldbyName(FieldName).asFloat]);

    end

  end;

end;

procedure TfrmTesteXML.SetEdit_PonhaValor(Sender: TField; const Text: String);
var
  tvalor: double;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;

  with Sender as TBCDField do
  begin
    if DataSet.Name = 'MOV_FIN' then
    begin
      IndFuncaoSoma(oPagamento.Campos, 'VALOR', value, false, True);
      IndFuncaoSoma(oPagamento.Campos, 'VALOR', tvalor, True, True);
    end;
    try
      value := tvalor;
    except
      if DataSet.Name = 'MOV_FIN' then
      begin
        IndFuncaoSoma(oPagamento.Campos, 'VALOR', value, True, True);
        IndFuncaoSoma(oPagamento.Campos, 'VALOR', tvalor, false, True);
      end;

    end;

  end;

end;

procedure TfrmTesteXML.Change_AtualTotal(Sender: TField);
begin
  with Sender as TField do
  begin
    if DataSet.Name = 'MOV_FIN' then
    begin
      with oPagamento do
        if (Campos.IndexOf(FieldName) <> -1) and
          Campos.Soma[Campos.IndexOf(FieldName)] then
        begin
          ColocaTotal;
        end;
    end
  end;
end;

procedure TfrmTesteXML.ComboBoxValideBco(Sender: TField);
var
  i: integer;
  ok: Boolean;
begin
  with Sender as TStringField do
  begin
    if copy(Text, 1, 1) = '*' then
      exit;
    if Text = '00' then
      exit;
    ok := false;
    for i := 0 to DBCBBAncos.Items.Count - 1 do
      if (copy(DBCBBAncos.Items[i], 1, 2) = Text) then
      begin
        ok := True;
        break;
      end;
    if ok = false then
      raise EInvalidOp.CreateFmt('campo banco Invalido', []);
  end;

end;

end.

{ var
  tfile: string;
  Xml: IXMLDOMDocument;
  node: IXMLDomNode;
  nodes_row, nodes_se: IXMLDomNodeList;
  i, j, numarq: Integer;
  url: string;

  begin
  with OpenDialog1 do
  begin
  Options  := Options + [ofAllowMultiSelect];
  FileName := '';
  Filter := 'Documentos do XML|*.XML;Todos Arquivos|*.*';
  DefaultExt := 'XML';
  Title := 'N.F. em XML';
  if Execute then
  begin
  tfile := FileName;
  end
  else
  exit;
  end;
  // tfile:= 'X:\RECEPÇÃO\Notas Fiscais\Coopag\NF-e JAN e FEV\29110213735600000140550010000014572452101890-nfe-sign.xml';
  // put url or file name
  // url := 'http://softez.pp.ua/gg.xml';
  url := tfile;
  Xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  Xml.async := False;
  Memo1.Clear;
  Memo1.Lines.Add('- NOVA NOTA -');
  for numarq := 0 to OpenDialog1.Files.count - 1 do
  begin
  url := OpenDialog1.Files.strings[numarq];

  Xml.load(url);
  // or use loadXML to load XML document using a supplied string
  if Xml.parseError.errorCode <> 0 then
  raise Exception.Create('XML Load error:' + Xml.parseError.reason);

  nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/ide');
  for i := 0 to nodes_row.length - 1 do
  begin
  node := nodes_row.item[i];
  Memo1.Lines.Add('NFiscal/Serie=' + node.selectSingleNode('nNF').text + '/'
  + node.selectSingleNode('serie').text);
  try
  Memo1.Lines.Add('Dta emissao:' + node.selectSingleNode('dhEmi').text);

  except
  // oldfashion
  Memo1.Lines.Add('Dta emissao:' + node.selectSingleNode('dEmi').text);
  end;
  end;

  nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/emit');
  for i := 0 to nodes_row.length - 1 do
  begin
  node := nodes_row.item[i];
  Memo1.Lines.Add('Emitente=' + node.selectSingleNode('xNome').text);
  Memo1.Lines.Add('Nome Fantasia:' + node.selectSingleNode('xFant').text);
  Memo1.Lines.Add('CNPJ:' + node.selectSingleNode('CNPJ').text);

  end;

  nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/total/ICMSTot');
  for i := 0 to nodes_row.length - 1 do
  begin
  node := nodes_row.item[i];
  Memo1.Lines.Add('Total=' + node.selectSingleNode('vProd').text);
  Memo1.Lines.Add('Desconto:' + node.selectSingleNode('vDesc').text);
  end;

  nodes_row := Xml.selectNodes('nfeProc/NFe/infNFe/det');
  for i := 0 to nodes_row.length - 1 do
  begin
  node := nodes_row.item[i];
  // Memo1.Lines.Add('produto=' + node.selectSingleNode('prod').text);
  // Memo1.Lines.Add('Destino' + node.selectSingleNode('dest').text);
  nodes_se := node.selectNodes('prod');
  for j := 0 to nodes_se.length - 1 do
  begin
  node := nodes_se.item[j];
  Memo1.Lines.Add('produto=' + node.selectSingleNode('xProd').text);
  Memo1.Lines.Add('Unid=' + node.selectSingleNode('uCom').text);
  Memo1.Lines.Add('Quant=' + node.selectSingleNode('qCom').text);
  Memo1.Lines.Add('Preço Unit=' + node.selectSingleNode('vUnCom').text);
  Memo1.Lines.Add('ValorProduto=' + node.selectSingleNode('vProd').text);

  end;
  Memo1.Lines.Add('--------------');
  end;
  if (numarq <> OpenDialog1.Files.count- 1) then
  Memo1.Lines.Add('- NOVA NOTA -');

  end;
  end; }
{
  - <ide>
  <cUF>29</cUF>
  <cNF>00321349</cNF>
  <natOp>OUT. SAIDA</natOp>
  <indPag>2</indPag>
  <mod>55</mod>
  <serie>1</serie>
  <nNF>321349</nNF>
  <dEmi>2011-10-21</dEmi>
  <dSaiEnt>2011-10-21</dSaiEnt>
  <tpNF>1</tpNF>
  <cMunFG>2933307</cMunFG>
  - <NFref>
  <refNFe>29110917359233000420550010002965981002965980</refNFe>
  </NFref>
  <tpImp>1</tpImp>
  <tpEmis>1</tpEmis>
  <cDV>2</cDV>
  <tpAmb>2</tpAmb>
  <finNFe>1</finNFe>
  <procEmi>0</procEmi>
  <verProc>NDDigital NFe 2.5.7</verProc>
  </ide>

  - <emit>
  <CNPJ>17359233000420</CNPJ>
  <xNome>TECIDOS E ARMARINHOS MIGUEL BARTOLOMEU S/A</xNome>
  <xFant>TAMBASA - Filial Bahia</xFant>
  - <enderEmit>
  <xLgr>AV BARTOLOMEU DE GUSMAO</xLgr>
  <nro>472</nro>
  <xBairro>CENTRO</xBairro>
  <cMun>2933307</cMun>
  <xMun>VITORIA DA CONQUISTA</xMun>
  <UF>BA</UF>
  <CEP>45020107</CEP>
  <cPais>1058</cPais>
  <xPais>BRASIL</xPais>
  <fone>7734214535</fone>
  </enderEmit>
  <IE>66436044</IE>
  <CRT>3</CRT>
  </emit>
  + <dest>
  <CNPJ>99999999000191</CNPJ>
  <xNome>NF-E EMITIDA EM AMBIENTE DE HOMOLOGACAO - SEM VALOR FISCAL</xNome>
  - <enderDest>
  <xLgr>RUA MANOEL LIBANIO SILVA</xLgr>
  <nro>100</nro>
  <xBairro>CENTRO</xBairro>
  <cMun>2911204</cMun>
  <xMun>GANDU</xMun>
  <UF>BA</UF>
  <CEP>45450000</CEP>
  <cPais>1058</cPais>
  <xPais>BRASIL</xPais>
  <fone>7332541293</fone>
  </enderDest>
  <IE />
  <email>mlibanio@mlibanio.com.br</email>
  </dest>
  - <det nItem="1">
  - <prod>
  <cProd>02703</cProd>
  <cEAN>07898946476057</cEAN>
  <xProd>PERNEIRA CORTES/PICADA 3T S/VELCRO</xProd>
  <NCM>42032900</NCM>
  <CFOP>5949</CFOP>
  <uCom>PR</uCom>
  <qCom>25.0000</qCom>
  <vUnCom>11.4200000000</vUnCom>
  <vProd>285.50</vProd>
  <cEANTrib>07898946476057</cEANTrib>
  <uTrib>PR</uTrib>
  <qTrib>25.0000</qTrib>
  <vUnTrib>11.4200000000</vUnTrib>
  <indTot>1</indTot>
  </prod>
  - <imposto>
  - <ICMS>
  - <ICMS00>
  <orig>0</orig>
  <CST>00</CST>
  <modBC>0</modBC>
  <vBC>0.00</vBC>
  <pICMS>17.00</pICMS>
  <vICMS>0.00</vICMS>
  </ICMS00>
  </ICMS>
  - <PIS>
  - <PISAliq>
  <CST>01</CST>
  <vBC>0.00</vBC>
  <pPIS>0.00</pPIS>
  <vPIS>0.00</vPIS>
  </PISAliq>
  </PIS>
  - <COFINS>
  - <COFINSAliq>
  <CST>01</CST>
  <vBC>0.00</vBC>
  <pCOFINS>0.00</pCOFINS>
  <vCOFINS>0.00</vCOFINS>
  </COFINSAliq>
  </COFINS>
  </imposto>
  </det>
  - <total>
  - <ICMSTot>
  <vBC>0.00</vBC>
  <vICMS>0.00</vICMS>
  <vBCST>0.00</vBCST>
  <vST>0.00</vST>
  <vProd>285.50</vProd>
  <vFrete>0.00</vFrete>
  <vSeg>0.00</vSeg>
  <vDesc>0.00</vDesc>
  <vII>0.00</vII>
  <vIPI>0.00</vIPI>
  <vPIS>0.00</vPIS>
  <vCOFINS>0.00</vCOFINS>
  <vOutro>0.00</vOutro>
  <vNF>285.50</vNF>
  </ICMSTot>
  </total>
  + <transp>
  <modFrete>0</modFrete>
  - <transporta>
  <xNome>FRANCISCO AMANTINO RIBEIRO</xNome>
  <xEnder>RUA SETE, 32</xEnder>
  <xMun>RIBEIRAO DAS NEVES</xMun>
  <UF>MG</UF>
  </transporta>
  - <retTransp>
  <vServ>0.00</vServ>
  <vBCRet>0.00</vBCRet>
  <pICMSRet>0.00</pICMSRet>
  <vICMSRet>0.00</vICMSRet>
  <CFOP>5353</CFOP>
  <cMunFG>2911204</cMunFG>
  </retTransp>
  - <veicTransp>
  <placa>BUX9065</placa>
  <UF>MG</UF>
  </veicTransp>
  - <vol>
  <qVol>2</qVol>
  <esp>VOLUMES</esp>
  <pesoL>20.250</pesoL>
  <pesoB>20.453</pesoB>
  </vol>
  </transp>
  + <cobr>
  - <fat>
  <nFat>321349</nFat>
  <vOrig>285.50</vOrig>
  <vLiq>285.50</vLiq>
  </fat>
  </cobr>

}

{

  <doc>
  <date2>20120214</date2>
  <date1>20120214</date1>
  <data count="116">
  <row>
  <search_engines count="2">
  <search_engine>
  <se_url>link1_1</se_url>
  <se_page>1</se_page>
  <se_id>2</se_id>
  </search_engine>
  <search_engine>
  <se_url>link1_2</se_url>
  <se_page>1</se_page>
  <se_id>3</se_id>
  </search_engine>
  </search_engines>
  <denial>0.4889</denial>
  <visits>45</visits>
  <page_views>52</page_views>
  <phrase>key1</phrase>
  <visit_time>126</visit_time>
  <depth>1.1556</depth>
  </row>
  <row>
  <search_engines count="2">
  <search_engine>
  <se_url>link2_1</se_url>
  <se_page>1</se_page>
  <se_id>3</se_id>
  </search_engine>
  <search_engine>
  <se_url>link2_2</se_url>
  <se_page>1</se_page>
  <se_id>6</se_id>
  </search_engine>
  </search_engines>
  <denial>0.5714</denial>
  <visits>42</visits>
  <page_views>50</page_views>
  <phrase>key2</phrase>
  <visit_time>109</visit_time>
  <depth>1.1905</depth>
  </row>
  </data>
  </doc>
  xml delphi x

}

{



  procedure TForm1.Button1Click(Sender: TObject);
  var
  xml: IXMLDOMDocument;
  node: IXMLDomNode;
  nodes_row, nodes_se: IXMLDomNodeList;
  i, j: Integer;
  url: string;
  begin
  // put url or file name
  url := 'http://softez.pp.ua/gg.xml';

  xml := CreateOleObject('Microsoft.XMLDOM') as IXMLDOMDocument;
  xml.async := False;
  xml.load(url); // or use loadXML to load XML document using a supplied string
  if xml.parseError.errorCode <> 0 then
  raise Exception.Create('XML Load error:' + xml.parseError.reason);

  Memo1.Clear;
  nodes_row := xml.selectNodes('/doc/data/row');
  for i := 0 to nodes_row.length - 1 do
  begin
  node := nodes_row.item[i];
  Memo1.Lines.Add('phrase=' + node.selectSingleNode('phrase').text);
  nodes_se := node.selectNodes('search_engines/search_engine/se_url');
  for j := 0 to nodes_se.length - 1 do
  begin
  node := nodes_se.item[j];
  Memo1.Lines.Add('url=' + node.text);
  end;
  Memo1.Lines.Add('--------------');
  end;
  end;

}
