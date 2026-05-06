unit ArvorePlacon;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, ExtCtrls, Menus, StdCtrls, DBCtrls, Db, Grids,
  DBGrids, ImgList, DBActns, ActnList, Funcoes_Edite, ToolWin,
  funcoes_obj, funcoes_prev, variants,
  //dbfuncoes,
  ntableAdo,
  ADODB, criteriaclass, funcoes_server, MetodoExposto, DBXJSON, funcoes_uti,
  System.Actions, System.JSON, funcoes_conversao,Eventos_SetGet_text,
  System.ImageList;
// ,funcoes,NTable1, DBTables

type

  TfrmArvorePlacon = class(TForm)
    PopupMenu1: TPopupMenu;
    Renomear1: TMenuItem;
    Novo1: TMenuItem;
    PageControl1: TPageControl;
    tsAnalitica: TTabSheet;
    Delete1: TMenuItem;
    dsPlano: TDataSource;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ImageList1: TImageList;
    DBGAnalitica: TDBGrid;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEdite: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirme: TToolButton;
    ToolButton8: TToolButton;
    ToolCancele: TToolButton;
    ToolButton14: TToolButton;
    ToolConsulta: TToolButton;
    ToolSair: TToolButton;
    DsAnalitica: TDataSource;
    MesmoNivel1: TMenuItem;
    Nivelinferior1: TMenuItem;
    dsFornecedor: TDataSource;
    DsFinanceiro: TDataSource;
    DsGeral: TDataSource;
    PnEditar: TPanel;
    ToolButton1: TToolButton;
    ToolDadosCli: TDataSetInsert;
    ToolFin: TDataSetInsert;
    ToolAprop: TDataSetInsert;
    DsApropriacao: TDataSource;
    pgDetalhe: TPageControl;
    tsDados: TTabSheet;
    DBText1: TDBText;
    DBGGeral: TDBGrid;
    DBCBSetores: TDBComboBox;
    DBcbModelo: TDBComboBox;
    DBCbServicos: TDBComboBox;
    DBCBCentros: TDBComboBox;
    DBCBTipo: TDBComboBox;
    ToolBar2: TToolBar;
    ToolCliForn: TToolButton;
    ToolButton5: TToolButton;
    ToolFinan: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton11: TToolButton;
    pnCabecalho: TPanel;
    pgSinteticas: TPageControl;
    tsArvore: TTabSheet;
    tvProgramas: TTreeView;
    tsGrid: TTabSheet;
    Panel1: TPanel;
    DBGSintetica: TDBGrid;
    procedure tvProgramasEdited(Sender: TObject; Node: TTreeNode;
      var S: String);
    procedure tvProgramasMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure tvProgramasEndDrag(Sender, Target: TObject; X, Y: Integer);
    // procedure OrdeneSubGrupo1Click(Sender: TObject);
    procedure Delete1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    // procedure FiltroAnaliticas(tconta: string);
    procedure FiltroAnaliticas(DataSet: TdataSet);
    procedure FiltrocomDBGrid(DataSet: TdataSet);
    // chama o filtrofornecedor e navega
    procedure FiltroFornecedor(DataSet: TdataSet);
    procedure Novo1Click(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure tvProgramasChange(Sender: TObject; Node: TTreeNode);
    procedure tvProgramasEditing(Sender: TObject; Node: TTreeNode;
      var AllowEdit: Boolean);
    procedure Renomear1Click(Sender: TObject);
    procedure Nivelinferior1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure tblNUMCONTASetText(Sender: TField; const Text: String);
    procedure Valide_NumConta(Sender: TField);
    procedure Valide_Desc2(Sender: TField);
    procedure Valide_NBanco(Sender: TField);
    procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblServicoTpMovSetText(Sender: TField; const Text: String);
    procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblModeloCodSetText(Sender: TField; const Text: String);
    procedure tblSetorSetText(Sender: TField; const Text: String);
    procedure tblCentroSetText(Sender: TField; const Text: String);
    procedure DBcbModeloChange(Sender: TObject);
    procedure DBCbServicosEnter(Sender: TObject);
    // procedure EditNumcontaExit(Sender: TObject);

    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBCBCentrosEnter(Sender: TObject);

    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);

    procedure DBGAnaliticaEnter(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure PageControl1Exit(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure DBGAnaliticaKeyPress(Sender: TObject; var Key: Char);
    procedure DBGGeralKeyPress(Sender: TObject; var Key: Char);
    procedure PageControl1Enter(Sender: TObject);
    procedure tsAnaliticaEnter(Sender: TObject);
    procedure tvProgramasEnter(Sender: TObject);
    procedure ToolDadosCliUpdate(Sender: TObject);
    procedure ToolDadosCliExecute(Sender: TObject);
    procedure ToolFinExecute(Sender: TObject);
    procedure ToolApropExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure acDeleteSinteticaUpdate(Sender: TObject);
    procedure pgDetalheEnter(Sender: TObject);
    procedure tvProgramasCancelEdit(Sender: TObject; Node: TTreeNode);

  private

    tabanalitica, adoplano, tabforn, tabfinan, tabaprop: TadoDataSet;

    procedure tblPlanoNumContaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure mONTEeDITS;
    procedure MonteGrids;
    procedure tblAnaliticaBeforePost(DataSet: TdataSet);
    procedure tblAnaliticaBeforeDelete(DataSet: TdataSet);
    procedure tblDivsOnNewRecord(DataSet: TdataSet);
    function NovoCrieDbEdit(oField: TField): TDBEdit;

    procedure tblAnaliticasOnNewRecord(DataSet: TdataSet);


    procedure MonteArvore;

    procedure PosicioneNo(DataSet: TdataSet);

    { Private declarations }
  public
    { Public declarations }
    oSinteticas, oAnalitica, oFornecedor, oFinanceiro,
      aPropriacao: TAdoFiltroEspecial;
    EditeAna, EditeFornecedor, EditeFinanceiro, EditeApropriacao,
      EditeGeral: TArmeEdicao;
    ContaSintetica: string;
    adofiltroservico: TadoDataSet;
  end;

  TObjMudou = class(TObject)
    bMark: TBytes;
    numconta : string;
  end;

function CorteosZeros(pre: string): String;
Function FormateNumConta(Nova_numConta: String): string;

const
  NUM_ana = 0;
  DESC2_ana = 1;
  DESCRICAO_ana = 2;

  NBANCO_fin = 0;
  NOME_fin = 1;

  END_forn = 0;
  CIDADE_forn = 1;
  UF_forn = 2;
  CEP_forn = 3;
  TELE_forn = 4;
  CGC_forn = 5;
  INSCEST_forn = 6;

  NUMMOD_aprop = 2;
  CODSER_aprop = 3;
  ICODSER_aprop = 4; // origem dos Arquivos associados
  SETOR_aprop = 0;
  CENTRO_aprop = 1;

  TAM_ANA = 3; // tamanho dos digitos editáveis das analiticas
  TAM_SETOR = 2;
  TAM_CENTRO = 4;

var
  frmArvorePlacon: TfrmArvorePlacon;

implementation

uses U_dmadofinan, FrmNovoModelo; // ordene

{$R *.DFM}

procedure TfrmArvorePlacon.FormCreate(Sender: TObject);
var
  campo: TField;
  objGuarde: TObjDoc;
  tnum, tnum_mod: string;

begin

  tabanalitica := TadoDataSet.Create(self);
  adoplano := TadoDataSet.Create(self);
  tabforn := TadoDataSet.Create(self);
  tabfinan := TadoDataSet.Create(self);
  tabaprop := TadoDataSet.Create(self);

  // só para auxiliar no filtro...

  adofiltroservico := TadoDataSet.Create(self);

  DsGeral := nil;
  EditeGeral := nil;

  oSinteticas := TAdoFiltroEspecial.Create(self);
  oAnalitica := TAdoFiltroEspecial.Create(self);
  oFornecedor := TAdoFiltroEspecial.Create(self);
  oFinanceiro := TAdoFiltroEspecial.Create(self);
  aPropriacao := TAdoFiltroEspecial.Create(self);

  dsPlano.DataSet := adoplano;

  // dsAnalitica.DataSet :=  adoanaliticaplano;
  { oFornecedor.oTable :=
    DevolveQuery('Select * from FORN_CLI  ORDER BY NUMCONTA',
    dmadofinan.PATH_ESCRITOR, '', oFornecedor.oTable);

    oFinanceiro.oTable :=
    DevolveQuery('Select * from BANCOS   ORDER BY CONTAB',
    dmadofinan.PATH_ESCRITOR, '', oFinanceiro.oTable);

    aPropriacao.oTable :=
    DevolveQuery('Select * from LINKCON ORDER BY NUMCONTA',
    dmadofinan.PATH_ESCRITOR, '', aPropriacao.oTable);

  }

  tabanalitica := DevolveQuery('select * from placon where id = null ',
    dmadofinan.PATH_ESCRITOR, '', tabanalitica);
  tabforn := DevolveQuery
    ('select * from FORN_CLI where id = null order by numconta',
    dmadofinan.PATH_ESCRITOR, '', tabforn);
  tabfinan := DevolveQuery
    ('select * from BANCOS where id = null order by contab',
    dmadofinan.PATH_ESCRITOR, '', tabfinan);

  tabaprop := DevolveQuery
    ('select * from LINKCON where id = null order by numconta',
    dmadofinan.PATH_ESCRITOR, '', tabaprop);

  with oAnalitica do
  begin
    oTable := tabanalitica; // placon
    oTable.Name := 'TABANALITICA';
    DsAnalitica.DataSet := oTable;
    oTable.BeforePost := tblAnaliticaBeforePost;
    oTable.BeforeDelete := tblAnaliticaBeforeDelete;
    oTable.OnNewRecord := tblAnaliticasOnNewRecord;
  end;

  with oFornecedor do
  begin
    oTable := tabforn;
    oTable.Name := 'TABFORN';

    dsFornecedor.DataSet := oTable; // forn_cli
    oTable.BeforePost := tblAnaliticaBeforePost;
    oTable.BeforeDelete := tblAnaliticaBeforeDelete;
    oTable.OnNewRecord := tblDivsOnNewRecord;
  end;

  with oFinanceiro do
  begin
    oTable := tabfinan; // bancos
    oTable.Name := 'TABFINAN';

    DsFinanceiro.DataSet := oTable;
    oTable.BeforePost := tblAnaliticaBeforePost;
    oTable.BeforeDelete := tblAnaliticaBeforeDelete;
    oTable.OnNewRecord := tblDivsOnNewRecord;
  end;

  with aPropriacao do
  begin
    oTable := tabaprop; // linkcon
    oTable.Name := 'TABAPROP';

    DsApropriacao.DataSet := oTable;
    oTable.BeforePost := tblAnaliticaBeforePost;
    oTable.BeforeDelete := tblAnaliticaBeforeDelete;
    oTable.OnNewRecord := tblDivsOnNewRecord;
  end;
  oAnalitica.oTable.FieldByName('NumConta').OnGetText :=
    tblPlanoNumContaGetText;
  // tabanaliticanumconta.OnGetText := tblPlanoNumcontaGetText;
  MonteGrids;

  // dsApropriacao.dataset.active := true;

  with DBcbModelo do
  begin
    // Sorted := true;
    DataSource := DsApropriacao;
    DataField := 'NUM_MOD';
    CharCase := ecuppercase;
    Field.onSetText := tblModeloCodSetText;
    Field.OnGetText := tblModeloCodGetText;
    Field.DisplayWidth := 20;
    onChange := DBcbModeloChange;
  end;
  // preenche modelo
  dmadofinan.AtualQuery('MODELO');
  with dmadofinan.QrModelo do
  begin
    // if active = false then active := true;
    First;
    DBcbModelo.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDoc.Create;
      objGuarde.tdoc := FieldByName('NUM').asString;
      DBcbModelo.Items.AddObject(FieldByName('Descricao').asString, objGuarde);
      next;
    end;
  end;

  with DBCbServicos do
  begin
    // Sorted := true;
    DataSource := DsApropriacao;
    DataField := 'CODSER';
    CharCase := ecuppercase;
    Field.onSetText := tblServicoCodSerSetText;
    Field.OnGetText := tblServicoCodSerGetText;
    Field.DisplayWidth := 25;
    // Field.Size := 25;
    onEnter := DBCbServicosEnter;
    // verifica necessidade de recarregar ITems pela alteraçOes no modelo
  end;

  with DBCBSetores do
  begin
    // Sorted := true;
    DataSource := DsApropriacao;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onSetText := tblSetorSetText;
    onChange := DBCBSetoresChange;
  end;
  PreenchaServer_CbSetores(TCustomCOmboBox(DBCBSetores)); // funcoes_prev

  with DBCBCentros do
  begin
    // Sorted := true;
    DataSource := DsApropriacao;
    DataField := 'Centro';
    CharCase := ecuppercase;
    Field.onSetText := tblCentroSetText;
    onEnter := DBCBCentrosEnter;

  end;

  with DBCBTipo do
  begin
    // Sorted := true;
    DataSource := DsApropriacao;
    DataField := 'ICODSER';
    CharCase := ecuppercase;
    Field.onSetText := tblServicoTpMovSetText;
    Field.OnGetText := tblServicoTpMovGetText;
    Field.DisplayWidth := 12;

  end;

  DBCBTipo.Items.Clear;
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '1';
  DBCBTipo.Items.AddObject('M.O. CLT', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '2';
  DBCBTipo.Items.AddObject('M.O. COOP.SERV.', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '3';
  DBCBTipo.Items.AddObject('M.O. COOP.PARC.', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '4';
  DBCBTipo.Items.AddObject('APROP. SERVICOS', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '5';
  DBCBTipo.Items.AddObject('INSUMOS/MAT', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '6';
  DBCBTipo.Items.AddObject('OUTROS', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '7';
  DBCBTipo.Items.AddObject('TODOS', objGuarde);
  objGuarde := TObjDoc.Create;
  objGuarde.tdoc := '8';
  DBCBTipo.Items.AddObject('RECEITAS', objGuarde);

  DBcbModelo.Field.onValidate := Valide_Modelo;
  DBCbServicos.Field.onValidate := Valide_Servico;
  DBCBSetores.Field.onValidate := Valide_Setor;
  DBCBCentros.Field.onValidate := Valide_Gleba;

  oAnalitica.DbGrid := DBGAnalitica;
  // dsAnalitica.DataSet.Active := true;
  oAnalitica.ConfigureDBGrid;
  // dsAnalitica.DataSet.Active := false;

  EditeAna := TArmeEdicao.Create(self, DBGAnalitica);

  EditeFornecedor := TArmeEdicao.Create(self, DBGGeral);
  EditeFinanceiro := TArmeEdicao.Create(self, DBGGeral);
  EditeApropriacao := TArmeEdicao.Create(self, DBGGeral);

  adoplano := DevolveQuery('SELECT * FROM PLACON WHERE SUBS(NUMCONTA,6,3) = ' +
    QuotedStr('000') + ' ORDER BY NUMCONTA', dmadofinan.PATH_ESCRITOR, '',
    adoplano);

  with oSinteticas do
  begin
    oTable := adoplano;
    DbGrid := DBGSintetica;
    dsPlano.DataSet := oTable;
    DbGrid.DataSource := dsPlano;
  end;
  oSinteticas.ConfigureDBGrid;
  oSinteticas.oTable.FieldByName('NumConta').OnGetText := TGetSet.Balancete4GrauNumcontasemDescricaoGetText;

  tsDados.TabVisible := false;
  pgDetalhe.Visible := false;
  DBGGeral.Visible := false;

  DBGAnalitica.Visible := false;

  tvProgramas.onEnter := nil;
  MonteArvore;
  oSinteticas.oTable.First;


  tvProgramas.onEnter := tvProgramasEnter;

  // oAnalitica.oTable := DevolveQuery
  // oFinanceiro.oTable.Active := true;

  mONTEeDITS;

  with EditeAna do
  begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
  end;

  with EditeFornecedor do
  begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
  end;

  with EditeFinanceiro do
  begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
  end;

  with EditeApropriacao do
  begin
    EPanel.Parent := PnEditar.Parent;
    Top := PnEditar.Top + 5;
    Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
  end;

  with DBGAnalitica do
  begin
    if DBGAnalitica.Parent.width < width then
    begin
      width := DBGAnalitica.Parent.width;
      Left := 0;
    end
    else
      Left := ((DBGAnalitica.Parent.width - DBGAnalitica.width) div 2) - 1;
  end;

  // dsFornecedor.DataSet.Active := true;
  // dsFinanceiro.DataSet.Active := true;
  // dsApropriacao.DataSet.Active := true;

   oAnalitica.oTable :=
    DevolveQuery('SELECT PLACON.*,SUBSTR(NUMCONTA,1,5) as CONTA4 FROM PLACON WHERE '
    + ' substr(NUMCONTA,6,3) <> ''000'' ORDER BY NUMCONTA ',
    dmadofinan.PATH_ESCRITOR, '', oAnalitica.oTable);



  oAnalitica.oTable.AfterScroll := FiltrocomDBGrid;

end;

procedure TfrmArvorePlacon.FormDestroy(Sender: TObject);
var
  i: Integer;
begin
  tabanalitica.Destroy;
  adoplano.Destroy;
  tabforn.Destroy;
  tabfinan.Destroy;
  tabaprop.Destroy;

  adofiltroservico.Destroy;
  EditeAna.Destroy;
  EditeFornecedor.Destroy;
  EditeFinanceiro.Destroy;
  EditeApropriacao.Destroy;

  oAnalitica.Destroy;
  oFornecedor.Destroy;
  oFinanceiro.Destroy;
  aPropriacao.Destroy;
  oSinteticas.Destroy;
end;

procedure TfrmArvorePlacon.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if not(DsAnalitica.DataSet.state in [dsBrowse]) or
    not(dsPlano.DataSet.state in [dsBrowse]) or
    not(dsFornecedor.DataSet.state in [dsBrowse]) or
    not(DsFinanceiro.DataSet.state in [dsBrowse]) or
    not(DsApropriacao.DataSet.state in [dsBrowse]) then
    abort;
  Action := CAFree;
end;

procedure TfrmArvorePlacon.MonteArvore;
var
  nivel: array of TTreeNode;
  objMudou: TObjMudou;
  ind: Integer;
  sint_enabled: Boolean;
begin

  sint_enabled := oSinteticas.oTable.ControlsDisabled;
  oSinteticas.oTable.DisableControls;
  oSinteticas.oTable.AfterScroll := nil;
  tvProgramas.onChange := nil;
  tvProgramas.Items.Clear;
  SetLength(nivel, 5);

  with oSinteticas.oTable do
  begin

    nivel[0] := tvProgramas.Items.Add(nil, 'Plano de Contas');
    First;
    ind := 0;
    while not(eof = true) do
    begin
      if (trim(FieldByName('NUMCONTA').asString) = '') or
        (trim(FieldByName('DESCRICAO').asString) = '') then
      begin
        next;
        continue;
      end;
      if copy(FieldByName('NUMCONTA').asString, 1, 8) = '00000000' then
      begin
        nivel[0] := tvProgramas.Items.Add(nil, FieldByName('DESCRICAO')
          .asString);
        next;
        continue;
      end;
      if copy(FieldByName('NUMCONTA').asString, 2, 7) = '0000000' then
      begin
        nivel[0].ImageIndex := -1;

        objMudou := TObjMudou.Create;
        objMudou.bMark := adoplano.GetBookmark;
        objMudou.numconta := FieldByName('NUMCONTA').asString;
        nivel[1] := tvProgramas.Items.AddChildObject(nivel[0],
          FormateNumConta(FieldByName('NUMCONTA').asString) + ' - ' +
          FieldByName('DESCRICAO').asString, objMudou);
        nivel[1].ImageIndex := -1;
        next;
        continue;
      end;
      if copy(FieldByName('NUMCONTA').asString, 3, 6) = '000000' then
      begin

        objMudou := TObjMudou.Create;
        objMudou.bMark := adoplano.GetBookmark;
        objMudou.numconta := FieldByName('NUMCONTA').asString;

        nivel[1].ImageIndex := -1;
        nivel[2] := tvProgramas.Items.AddChildObject(nivel[1],
          FormateNumConta(FieldByName('NUMCONTA').asString) + ' - ' +
          FieldByName('DESCRICAO').asString, objMudou);
        nivel[2].ImageIndex := -1;
        next;
        continue;
      end;
      if copy(FieldByName('NUMCONTA').asString, 4, 5) = '00000' then
      begin
        objMudou := TObjMudou.Create;
        objMudou.bMark := adoplano.GetBookmark;
          objMudou.numconta := FieldByName('NUMCONTA').asString;
        nivel[2].ImageIndex := -1;
        nivel[3] := tvProgramas.Items.AddChildObject(nivel[2],
          FormateNumConta(FieldByName('NUMCONTA').asString) + ' - ' +
          FieldByName('DESCRICAO').asString, objMudou);
        nivel[3].ImageIndex := -1;
        next;
        continue;
      end;

      if copy(FieldByName('NUMCONTA').asString, 6, 3) = '000' then
      begin
        objMudou := TObjMudou.Create;
        objMudou.bMark := adoplano.GetBookmark;
          objMudou.numconta := FieldByName('NUMCONTA').asString;
        nivel[3].ImageIndex := -1;
        nivel[4] := tvProgramas.Items.AddChildObject(nivel[3],
          FormateNumConta(FieldByName('NUMCONTA').asString) + ' - ' +
          FieldByName('DESCRICAO').asString, objMudou);
        nivel[4].ImageIndex := -1;
        next;
        continue;
      end;
      next;
    end;
  end;
  if sint_enabled = false then
    oSinteticas.oTable.EnableControls;
  oSinteticas.oTable.AfterScroll := FiltroAnaliticas;
  tvProgramas.onChange := tvProgramasChange;
end;

procedure TfrmArvorePlacon.PosicioneNo(DataSet: TdataSet);
var
  ind1, ind2, ind3, ind4, ind5: Integer;
  BookBusca: TBytes;
  nivel: array of TTreeNode;
  numconta: string;
  node : TTreeNode;
begin
  BookBusca := DataSet.GetBookmark;

  if (tvProgramas.Selected <> nil) then
  begin
    Node := tvProgramas.Selected;
    if Node.Data = nil then exit;
    if DataSet.CompareBookmarks(TObjMudou(Node.Data).bMark,BookBusca) = 0 then
        exit;
  end;

  numconta := DataSet.FieldByName('NUMCONTA').asString;

  SetLength(nivel, 5);

  with DataSet do
  begin
    if (trim(FieldByName('NUMCONTA').asString) = '') or
      (trim(FieldByName('DESCRICAO').asString) = '') then
    begin
      exit;
    end;
    if copy(FieldByName('NUMCONTA').asString, 1, 8) = '00000000' then
    begin
     // tvProgramas.Items[0].Selected := true;
      exit;
    end
    else
    begin
      ind1 := 0;
      nivel[ind1] := tvProgramas.Items[ind1].getNextSibling;
      nivel[ind1] := nivel[ind1].GetNext;
      while nivel[ind1] <> nil do
      begin
         if copy(TObjMudou(nivel[ind1].Data).numconta, 1, 1)
          <> copy(numconta, 1, 1) then
        begin
          nivel[ind1] := nivel[ind1].getNextSibling;
          continue;
        end;
        break;
      end;
      if  TObjMudou(nivel[ind1].Data).numconta = numconta then
      begin
        nivel[ind1].Selected := true;
        exit;
      end;

      // encontrou 1 nivel testa os filhos
      if nivel[ind1].HasChildren then
      begin
        nivel[ind1+1] := nivel[ind1].getFirstChild;
        INC(ind1,1);
        while nivel[ind1] <> nil do
        begin
          //DataSet.GotoBookmark(TObjMudou(nivel[2].Data).bMark);
          if copy( TObjMudou(nivel[ind1].Data).numconta, 1, 2)
            <> copy(numconta, 1, 2) then
          begin
            nivel[ind1] := nivel[ind1].getNextSibling;
            continue;
          end;
         // nivel[3] := nivel[2];

          break;
        end;
        if  TObjMudou(nivel[ind1].Data).numconta = numconta then
        begin
         // DataSet.GotoBookmark(BookBusca);
          nivel[ind1].Selected := true;
          exit;
        end;
      end;
      if nivel[ind1].HasChildren then
      begin
        nivel[ind1+1] := nivel[ind1].getFirstChild;
        INC(ind1,1);
        while nivel[ind1] <> nil do // formato ex: 1.1.1
        begin
        //  DataSet.GotoBookmark(TObjMudou(nivel[4].Data).bMark);
          if copy( TObjMudou(nivel[ind1].Data).numconta, 1, 3)
            <> copy(numconta, 1, 3) then
          begin
            nivel[ind1] := nivel[ind1].getNextSibling;
            continue;
          end;
         // nivel[5] := nivel[4];
          break;
        end;
        if  TObjMudou(nivel[ind1].Data).numconta = numconta then
        begin
         // DataSet.GotoBookmark(BookBusca);
          nivel[ind1].Selected := true;
          exit;
        end;

      end;
      if nivel[ind1].HasChildren then
      begin
        nivel[ind1+1] := nivel[ind1].getFirstChild; // formato ex: 1.1.1.01
        INC(ind1,1);
        while nivel[ind1] <> nil do
        begin
          //DataSet.GotoBookmark(TObjMudou(nivel[5].Data).bMark);
          if copy( TObjMudou(nivel[ind1].Data).numconta, 1, 5)
            <> copy(numconta, 1, 5) then
          begin

            nivel[ind1] := nivel[ind1].GetNext;
            continue;
          end;
       //   nivel[6] := nivel[5];
          break;
        end;
        if TObjMudou(nivel[ind1].Data).numconta = numconta then
        begin
          //DataSet.GotoBookmark(BookBusca);
          nivel[ind1].Selected := true;
        end;

      end;

    end;
  end;
end;

// end;

procedure TfrmArvorePlacon.MonteGrids;
var
  campo: TField;
begin

  with oSinteticas do
  begin
    //campo := oTable.FindField('NUMCAMPO');
    Campos.Clear;
    Campos.AddvALORES('NUMCONTA', 'Num.Cta', 8, false, 0);
    // Campos.AddvALORES('DESC2', 'Apelido', 25, false, 0);
    Campos.AddvALORES('DESCRICAO', 'Descricao Conta', 45, false, 0);
    Campos.AddvALORES('DATA', ' Data ', 10, false, 0);

  end;

  with oAnalitica do
  begin
    Campos.Clear;
    Campos.AddvALORES('NUMCONTA', 'Num.Cta', 4, false, 0);
    Campos.AddvALORES('DESC2', 'Apelido', 25, false, 0);
    Campos.AddvALORES('DESCRICAO', 'Descricao Conta', 45, false, 0);
  end;

  with oFinanceiro do
  begin
    Campos.Clear;
    Campos.AddvALORES('NBANCO', 'Num.', 0, false, 0);
    Campos.AddvALORES('NOME_BANCO', 'Descricao', 25, false, 0);
  end;

  with oFornecedor do
  begin
    Campos.Clear;
    Campos.AddvALORES('END', 'Endereco', 50, false, 0);
    Campos.AddvALORES('CIDADE', 'Cidade', 25, false, 0);
    Campos.AddvALORES('UF', 'UF', 5, false, 0);
    Campos.AddvALORES('CEP', 'CEP', 8, false, 0);
    Campos.AddvALORES('FONE', 'Telefone', 12, false, 0);
    Campos.AddvALORES('CGC', 'C.G.C', 15, false, 0);
    Campos.AddvALORES('INSCEST', 'Insc.Estadual', 15, false, 0);
  end;

  with aPropriacao do
  begin
    Campos.Clear;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';

    Campos.Add('CENTRO');
    Campos.Cabecalho[Campos.Count - 1] := 'Centro';

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('ICODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Origem Lançamento';
    Campos.Tamanho[Campos.Count - 1] := 15;
  end;

end;

procedure TfrmArvorePlacon.mONTEeDITS;
begin
  with EditeAna do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGAnalitica.Columns[NUM_ana].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGAnalitica.Columns[NUM_ana]);

    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      // onExit := EditNumcontaExit;
      Field.onValidate := Valide_NumConta;
      Field.onSetText := tblNUMCONTASetText;
      Field.OnGetText := tblPlanoNumContaGetText;
    end;

    Cabecalho[Count - 1, 1] := DBGAnalitica.Columns[DESC2_ana].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGAnalitica.Columns[DESC2_ana]);
    with OEdite[Count - 1, 1] as TDBEdit do
      Field.onValidate := Valide_Desc2;

    Add('');
    Cabecalho[Count - 1, 0] := DBGAnalitica.Columns[DESCRICAO_ana]
      .Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGAnalitica.Columns[DESCRICAO_ana]);

  end;

  EditeAna.ArmeEdicao;

  DBGGeral.DataSource := dsFornecedor;
  oFornecedor.DbGrid := DBGGeral;
  // dsFornecedor.DataSet.Active := true;
  oFornecedor.ConfigureDBGrid;
  // dsFornecedor.DataSet.Active := false;

  // if dsFornecedor.DataSet.Active = true then
  // dsFornecedor.DataSet.Active := false;
  with EditeFornecedor do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[END_forn].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGGeral.Columns[END_forn]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[CIDADE_forn].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGGeral.Columns[CIDADE_forn]);

    Cabecalho[Count - 1, 1] := DBGGeral.Columns[UF_forn].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGGeral.Columns[UF_forn]);

    Cabecalho[Count - 1, 2] := DBGGeral.Columns[CEP_forn].Title.caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGGeral.Columns[CEP_forn]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[TELE_forn].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGGeral.Columns[TELE_forn]);

    Cabecalho[Count - 1, 1] := DBGGeral.Columns[CGC_forn].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGGeral.Columns[CGC_forn]);

    Cabecalho[Count - 1, 2] := DBGGeral.Columns[INSCEST_forn].Title.caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGGeral.Columns[INSCEST_forn]);


    // Add('');

  end;

  EditeFornecedor.ArmeEdicao;
  // dsFornecedor.DataSet.Active := false;

  DBGGeral.DataSource := DsFinanceiro;
  oFinanceiro.DbGrid := DBGGeral;
  // dsFinanceiro.DataSet.Active := true;
  oFinanceiro.ConfigureDBGrid;
  // dsFinanceiro.DataSet.Active := TRUE

  with EditeFinanceiro do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[NBANCO_fin].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGGeral.Columns[NBANCO_fin]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_NBanco;
      with Field as TNumericField do
      begin
        EditFormat := '##';
      end;
    end;

    Cabecalho[Count - 1, 1] := DBGGeral.Columns[NOME_fin].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGGeral.Columns[NOME_fin]);

  end;

  // dsFinanceiro.DataSet.Active := false;

  EditeFinanceiro.ArmeEdicao;

  DBGGeral.DataSource := DsApropriacao;
  aPropriacao.DbGrid := DBGGeral;
  // dsApropriacao.DataSet.Active := true;
  aPropriacao.ConfigureDBGrid;

  with EditeApropriacao do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[SETOR_aprop].Title.caption;
    OEdite[Count - 1, 0] := DBCBSetores;

    Cabecalho[Count - 1, 1] := DBGGeral.Columns[CENTRO_aprop].Title.caption;
    OEdite[Count - 1, 1] := DBCBCentros;

    Add('');

    Cabecalho[Count - 1, 0] := DBGGeral.Columns[NUMMOD_aprop].Title.caption;
    OEdite[Count - 1, 0] := DBcbModelo;

    Cabecalho[Count - 1, 1] := DBGGeral.Columns[CODSER_aprop].Title.caption;
    OEdite[Count - 1, 1] := DBCbServicos;

    Add('');
    Cabecalho[Count - 1, 0] := DBGGeral.Columns[ICODSER_aprop].Title.caption;
    OEdite[Count - 1, 0] := DBCBTipo;

  end;


  // dsaPROPRIACAO.DataSet.Active := false;

  EditeApropriacao.ArmeEdicao;




  // dsFornecedor.DataSet.Active := true;

end;

procedure TfrmArvorePlacon.tblPlanoNumContaGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: Integer;
begin
  Text := copy((Sender as TStringField).value, 6, 3)

end;

procedure TfrmArvorePlacon.tblNUMCONTASetText(Sender: TField;
  const Text: String);
var
  contasub: string;
begin
  TStringField(Sender).value := ContaSintetica + Text;
end;

procedure TfrmArvorePlacon.Valide_NumConta(Sender: TField);
  function EmissorExiste(tcampo: string): Boolean;
  var
    arrayjson: TJsonArray;
  begin

    arrayjson := GenericoPesquisaCampo
      ('SELECT NUMCONTA FROM PLACON WHERE NUMCONTA = ''' + tcampo + '''',
      dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin
  with Sender as TStringField do
  begin
    if (trim(copy(value, 6, 3)) = '') then
      raise EInvalidOp.CreateFmt('Preencha!!!', []);
    if (Length(trim(copy(value, 6, 3))) <> 3) then
      raise EInvalidOp.CreateFmt('Preencha com 3 numeros!!!', []);
    if (ENumerico(trim(copy(value, 6, 3))) = false) then
      raise EInvalidOp.CreateFmt
        ('Necessariamente Numeros!! Preencha com zeros à Esquerda!!', []);
    if (trim(copy(value, 6, 3)) = '000') then
      raise EInvalidOp.CreateFmt('Reservado para 4.Grau!!', []);

    if (DataSet.state in [dsInsert, dsEdit]) and EmissorExiste(value) then
    begin
      raise EInvalidOp.CreateFmt('Numero já Existe', []);
    end;
  end;

end;

procedure TfrmArvorePlacon.Valide_Desc2(Sender: TField);
  function Desc2Existe(tcampo: string): Boolean;

  var
    arrayjson: TJsonArray;
  begin

    arrayjson := GenericoPesquisaCampo
      ('SELECT DESC2 FROM PLACON WHERE DESC2 = ''' + tcampo + '''',
      dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;

  end;

begin
  with Sender as TStringField do
  begin
    if (trim(value) <> '') and (Length(trim(value)) < 3) and
      (ENumerico(trim(value)) = true) then
      raise EInvalidOp.CreateFmt
        ('Evite Numeros!! Reservado a contas financeiros em BANCOS', []);

    if (DataSet.state in [dsInsert, dsEdit]) and (Desc2Existe(value) = true)
    then
    begin
      raise EInvalidOp.CreateFmt('Apelido já Existe', []);
    end;
  end;

end;

procedure TfrmArvorePlacon.Valide_NBanco(Sender: TField);
  function EmissorExiste(tcampo: Integer): Boolean;
  var
    arrayjson: TJsonArray;
  begin

    arrayjson := GenericoPesquisaCampo
      ('SELECT NBANCO FROM BANCOS WHERE NBANCO = ' + inttostr(tcampo),
      dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;

  end;

begin
  with Sender as TIntegerField do
  begin
    if (DataSet.state in [dsInsert, dsEdit]) and (EmissorExiste(value) = true)
    then
    begin
      raise EInvalidOp.CreateFmt('Numero já Existe', []);
    end;
  end;

end;

procedure TfrmArvorePlacon.tblServicoTpMovGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: Integer;
begin
  For i := 0 to DBCBTipo.Items.Count - 1 do
    if TObjDoc(DBCBTipo.Items.Objects[i]).tdoc = (Sender as TField).asString
    then
    begin
      Text := DBCBTipo.Items[i];
      exit;
    end;
  Text := '';
  { if (Sender as TIntegerField).value = 1 then text := 'M.O. CLT';
    if (Sender as TIntegerField).value = 2 then text := 'M.O. COOP.SERV.';
    if (Sender as TIntegerField).value = 3 then text := 'M.O. COOP.PARC.';
    if (Sender as TIntegerField).value = 4 then text := 'SERV. TERCEIROS';
    if (Sender as TIntegerField).value = 5 then text := 'INSUMOS/MAT.';
    if (Sender as TIntegerField).value = 6 then text := 'OUTROS';
    if (Sender as TIntegerField).value = 7 then text := 'TODOS';
    if (Sender as TIntegerField).value = 8 then text := 'RECEITAS'; }

end;

procedure TfrmArvorePlacon.tblServicoTpMovSetText(Sender: TField;
  const Text: String);
var
  i: Integer;
begin
  i := DBCBTipo.Items.IndexOf(trim(Text));
  if i <> -1 then
    (Sender as TBCDField).value :=
      strtoint(TObjDoc(DBCBTipo.Items.Objects[i]).tdoc)
  else
    (Sender as TBCDField).value := 0;
  { if trim(text) = 'M.O. CLT' then
    if trim(text) = 'M.O. COOP.SERV.' then (Sender as TIntegerField).value := 2;
    if trim(text) = 'M.O. COOP.PARC.' then (Sender as TIntegerField).value := 3;
    if trim(text) = 'SERV. TERCEIROS' then (Sender as TIntegerField).value := 4;
    if trim(text) = 'INSUMOS/MAT.' then (Sender as TIntegerField).value := 5;
    if trim(text) = 'OUTROS' then (Sender as TIntegerField).value := 6;
    if trim(text) = 'TODOS'   then (Sender as TIntegerField).value := 7;
    if trim(text) = 'RECEITAS'   then (Sender as TIntegerField).value := 8; }

end;

procedure TfrmArvorePlacon.tblServicoCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: Integer;
begin

  Text := ServicoDesc((Sender as TStringField).value)
end;

procedure TfrmArvorePlacon.tblModeloCodGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: Integer;
begin
  Text := ModeloDesc((Sender as TStringField).value)
end;

procedure TfrmArvorePlacon.tblServicoCodSerSetText(Sender: TField;
  const Text: String);
begin
  if DBCbServicos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbServicos.Items.Objects[DBCbServicos.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;
end;

procedure TfrmArvorePlacon.tblModeloCodSetText(Sender: TField;
  const Text: String);
begin
  if DBcbModelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBcbModelo.Items.Objects[DBcbModelo.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TfrmArvorePlacon.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TfrmArvorePlacon.tblCentroSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_CENTRO)
  else
    TStringField(Sender).value := '';
end;

procedure TfrmArvorePlacon.DBcbModeloChange(Sender: TObject);
begin
  DBCbServicos.Items.Clear;
  DBCbServicos.Text := '';
end;

procedure TfrmArvorePlacon.DBCbServicosEnter(Sender: TObject);
var
  objGuarde: TObjDoc;
begin
  dmadofinan.AtualQuery('SERVICOMODELO');
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  with Sender as TDBComboBox do
  begin
    adofiltroservico.Recordset :=
      RetornaFiltroAdo('NUM = ''' + aPropriacao.oTable.FieldByName('NUM_MOD')
      .asString + '''', dmadofinan.QrServicoModelo);
    with adofiltroservico do
    begin
      First;
      while not eof do
      begin
        objGuarde := TObjDoc.Create;
        objGuarde.tdoc := FieldByName('CodServ').asString;
        Items.AddObject(FieldByName('DescServ').asString, objGuarde);
        next;
      end;
      // active := false;
    end;

  end;

end;

procedure TfrmArvorePlacon.DBCBSetoresChange(Sender: TObject);
begin
  DBCBCentros.Clear;
  DBCBCentros.Text := '';

end;

procedure TfrmArvorePlacon.DBCBCentrosEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBSetores, copy(DBCBSetores.Text, 1, TAM_SETOR)) = -1 then
    exit;
  Preencha_CbCentro(TCustomCOmboBox(Sender),
    TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;

procedure TfrmArvorePlacon.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBcbModelo.Text = '') then
      exit;
    if DBcbModelo.Items.IndexOf(DBcbModelo.Text) = -1 then
      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;

end;

procedure TfrmArvorePlacon.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCbServicos.Text = '') then
      exit;
    if DBCbServicos.Items.IndexOf(DBCbServicos.Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;
end;

procedure TfrmArvorePlacon.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBSetores.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc)
    then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBSetores), Text) = -1 then
      raise ERangeError.CreateFmt('Setor Invalido', []);
  end;
end;

procedure TfrmArvorePlacon.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBCentros.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBCentros.Items.Objects[DBCBCentros.ItemIndex]).tdoc)
    then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBCentros), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TfrmArvorePlacon.DBGAnaliticaEnter(Sender: TObject);
begin
  if (tvProgramas.Selected = nil) then
    exit;
  if (tvProgramas.Selected.Data = nil) then
    abort;
  try
    // TobjMudou(Data).bMark
    adoplano.GotoBookmark(TObjMudou(tvProgramas.Selected.Data).bMark);
  except

  end;
  ContaSintetica := copy(adoplano.FieldByName('NUMCONTA').asString, 1, 5);

end;


// NavegaçaÒ e  Edicao na Arvore

procedure TfrmArvorePlacon.tvProgramasMouseDown(Sender: TObject;
  Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  ClientPoint, ScreenPoint: TPoint;
begin
  if Button = mbRight then
  begin
    if tvProgramas.Selected.Data <> nil then
    begin
      PopupMenu1.Items[0].Enabled := true;
      PopupMenu1.Items[1].Enabled := true;
      PopupMenu1.Items[2].Enabled := true;
    end;
    ClientPoint.X := X;
    ClientPoint.Y := Y;
    ScreenPoint := ClientToScreen(ClientPoint);
    PopupMenu1.Popup(ScreenPoint.X, ScreenPoint.Y);
  end;

end;

procedure TfrmArvorePlacon.tvProgramasEndDrag(Sender, Target: TObject;
  X, Y: Integer);
// var
// node : TTreeNode;
begin
  // with Target as TTreeNode do
  // node := tvProgramas.GetNodeAt(x,y);
  // node.Delete;
end;

procedure TfrmArvorePlacon.Delete1Click(Sender: TObject);
var
  ant: TTreeNode;
begin
  if (tvProgramas.Selected.Data <> nil) then
  // and (PMeuReg(tvProgramas.Selected.Data)^.Arq = 23) then
  begin
    try
      adoplano.GotoBookmark(TObjMudou(tvProgramas.Selected.Data).bMark);
    except
    end;
    if tvProgramas.Selected.HasChildren then
    begin
      ShowMessage('Deletar Sub_Items Antes');
      exit;
      // tvProgramas.Selected.DeleteChildren;
    end
    else
    begin
      if (Length(CorteosZeros(copy(adoplano.FieldByName('NUMCONTA').asString, 1,
        5))) = 5) then
      begin
        // FiltroAnaliticas(copy(adoplano.FieldByName('NUMCONTA').asString, 1, 5));
        if (oAnalitica.oTable.RecordCOunt > 0) then
        begin
          ShowMessage('Deletar as Analíticas Antes');
          exit;
        end;
      end;
    end;
    DeleteRegistro(adoplano, dmadofinan.PATH_ESCRITOR, 'PLACON');
    adoplano.Delete;

    ant := tvProgramas.Selected.GetPrev;
    if ant = nil then
      ant := tvProgramas.Selected.GetNext;
    tvProgramas.Selected.Delete;
    if ant <> nil then
      ant.Selected := true;
  end;
end;

{ procedure TfrmArvorePlacon.EditNumcontaExit(Sender: TObject);
  begin
  // if trim((Sender as TDBEdit).Field.AsString)= ''  then
  // begin
  //   Showmessage('Este Campo não pode ser nulo');
  //raise ERangeError.CreateFmt('Esse campo Não pode estar vazio',[]);
  //(Sender as TDBEdit).SetFocus;
  //end;
  end;
}
procedure TfrmArvorePlacon.Novo1Click(Sender: TObject);

  function SugereConta(pre, pos: string): string;
  var
    i, dif: Integer;

  begin
    pre := CorteosZeros(pre);
    pos := CorteosZeros(pos);
    if (pre = '') and (pos = '') then
    begin
      result := '';
      exit;
    end;

    if (Length(pre) > 0) and (pos = '') then
    begin
      result := inttostr(strtoint(pre) + 1);
      result := CorteosZeros(result);
      if Length(pre) <> Length(result) then
        result := '';
      exit;
    end;

    if (Length(pre) = Length(pos)) then
    begin
      if (strtoint(pre) + 1) >= (strtoint(pos)) then
        result := ''
      else
      begin
        result := inttostr(strtoint(pre) + 1);
        result := CorteosZeros(result);
        if Length(pre) <> Length(result) then
          result := '';
      end;
      exit;
    end;

  end;

var
  Node, Node2: TTreeNode;
  pre_numconta, pos_numconta, Nova_numConta: string;
  // BMark : TBookMark;
  objMudou: TObjMudou;
  tsubnum: string;
begin
  pre_numconta := '00000';
  pos_numconta := '';
  Node2 := nil;
  if tvProgramas.Selected = nil then
    exit;
  // inicialNode := tvProgramas.Selected;
  with tvProgramas.Selected do
  begin
    if (Data <> nil) then
    begin
      adoplano.GotoBookmark(TObjMudou(Data).bMark);
      pre_numconta := copy(adoplano.FieldByName('NumConta').asString, 1, 5);
      Node2 := tvProgramas.Selected.getNextSibling;
      if (Node2 <> nil) and (Node2.Data <> nil) then
      begin
        adoplano.GotoBookmark(TObjMudou(Node2.Data).bMark);
        pos_numconta := copy(adoplano.FieldByName('NumConta').asString, 1, 5);
      end;
    end;
    adoplano.GotoBookmark(TObjMudou(Data).bMark);
  end;
  Nova_numConta := SugereConta(pre_numconta, pos_numconta);
  if Nova_numConta = '' then
    exit;
  while Length(Nova_numConta) < 8 do
    Nova_numConta := Nova_numConta + '0';
  tsubnum := FormateNumConta(Nova_numConta);

  adoplano.Insert;
  adoplano.FieldByName('NumConta').asString := Nova_numConta;
  adoplano.FieldByName('Descricao').asString := 'NOVA CONTA';
  GraveRegistro(adoplano, dmadofinan.PATH_ESCRITOR, 'PLACON');
  adoplano.Post;
  objMudou := TObjMudou.Create;
  objMudou.bMark := adoplano.GetBookmark;
  if (Node2 <> nil) then
  begin
    if (Nova_numConta < pos_numconta) then
      Node := tvProgramas.Items.InsertObject(Node2,
        tsubnum + ' - ' + adoplano.FieldByName('DESCRicao').asString, objMudou)
    else
      Node := tvProgramas.Items.AddObject(Node2,
        tsubnum + ' - ' + adoplano.FieldByName('DESCRicao').asString, objMudou);
  end
  else
  begin
    Node := tvProgramas.Items.AddObject(tvProgramas.Selected,
      tsubnum + ' - ' + adoplano.FieldByName('DESCRicao').asString, objMudou);
  end;
  // node.ImageIndex := 13;

end;


procedure TfrmArvorePlacon.tvProgramasChange(Sender: TObject; Node: TTreeNode);
begin
  with Sender as TTreeView do
  begin
    if tvProgramas.Selected.HasChildren then
    begin
      DBGAnalitica.Visible := false;
      Nivelinferior1.Enabled := false;
    end
    else
      Nivelinferior1.Enabled := true;
    if (Node.Data <> nil) then
      try
        adoplano.GotoBookmark(TObjMudou(Node.Data).bMark);
      except
      end
    else
    begin
      DBGAnalitica.Visible := false;
      exit;
    end;

    try
      if (Length(CorteosZeros(copy(adoplano.FieldByName('NUMCONTA').asString, 1,
        5))) = 5) then
      begin
        Nivelinferior1.Enabled := false;
        // FiltroAnaliticas(copy(adoplano.FieldByName('NUMCONTA').asString, 1, 5));
        DBGAnalitica.Visible := true;
        DBGAnalitica.Refresh;
      end
      else
      begin
        DBGAnalitica.Visible := false;
      end;
    except
      raise;
    end

  end;

end;

procedure TfrmArvorePlacon.tvProgramasEdited(Sender: TObject; Node: TTreeNode;
  var S: String);
begin
  if Node.Data <> nil then
  begin
    try
      with adoplano do
      begin
        GotoBookmark(TObjMudou(Node.Data).bMark);
        Edit;
        // FormateNumConta(adoplano.FieldbyName('NUMCONTA').asString)+ ' - '+
        FieldByName('DESCricao').asString := S;
        GraveRegistro(adoplano, dmadofinan.PATH_ESCRITOR, 'PLACON');
        Post;
        // Node.EndEdit;

        S := FormateNumConta(adoplano.FieldByName('NUMCONTA').asString) + ' - '
          + adoplano.FieldByName('DESCricao').asString;

      end;
    except
      ShowMessage('Erro ao Tentar Alterar');
    end;
  end;
end;

procedure TfrmArvorePlacon.tvProgramasCancelEdit(Sender: TObject;
  Node: TTreeNode);
begin

  if Node.Data <> nil then
  begin
      dsPLano.DataSet.GotoBookmark(TObjMudou(Node.Data).bMark);
      Node.Text := FormateNumConta(adoplano.FieldByName('NUMCONTA').asString) + ' - '
          + adoplano.FieldByName('DESCricao').asString;

  end;
end;


procedure TfrmArvorePlacon.tvProgramasEditing(Sender: TObject; Node: TTreeNode;
  var AllowEdit: Boolean);
begin
  if Node.Data <> nil then
    AllowEdit := true;

end;

procedure TfrmArvorePlacon.Renomear1Click(Sender: TObject);
begin
  if (tvProgramas.Selected.Data <> nil) then
  begin
    try
      adoplano.GotoBookmark(TObjMudou(tvProgramas.Selected.Data).bMark);
    except

    end;
  end
  else
    exit;

  tvProgramas.Selected.Text := adoplano.FieldByName('DESCricao').asString;
  tvProgramas.Selected.EditText;

end;

procedure TfrmArvorePlacon.Nivelinferior1Click(Sender: TObject);
  function SugereContaNovoNivel(pre: string): string;
  var
    i, dif: Integer;
  begin
    pre := CorteosZeros(pre);

    if Length(pre) < 3 then
      result := pre + '1'
    else
      result := pre + '01';
  end;

var
  Node, Node2: TTreeNode;
  pre_numconta, pos_numconta, Nova_numConta: string;
  // BMark : TBookMark;
  objMudou: TObjMudou;
  tsubnum: string;
begin
  pre_numconta := '00000';
  Node2 := nil;
  if tvProgramas.Selected = nil then
    exit;
  if tvProgramas.Selected.HasChildren then
    exit;
  // if tvProgramas.Selected.Data = nil then

  with tvProgramas.Selected do
  begin
    if (Data <> nil) then
    begin
      adoplano.GotoBookmark(TObjMudou(Data).bMark);
      pre_numconta := copy(adoplano.FieldByName('NumConta').asString, 1, 5);
      if Length(CorteosZeros(pre_numconta)) = 5 then
        exit;
    end;
  end;
  Nova_numConta := SugereContaNovoNivel(pre_numconta);
  if Nova_numConta = '' then
    exit;
  while Length(Nova_numConta) < 8 do
    Nova_numConta := Nova_numConta + '0';
  tsubnum := FormateNumConta(Nova_numConta);

  adoplano.Insert;
  adoplano.FieldByName('NumConta').asString := Nova_numConta;
  adoplano.FieldByName('Descricao').asString := 'NOVA CONTA';
  GraveRegistro(adoplano, dmadofinan.PATH_ESCRITOR, 'PLACON');
  adoplano.Post;
  objMudou := TObjMudou.Create;
  objMudou.bMark := adoplano.GetBookmark;
  tvProgramas.Items.AddChildObjectFirst(tvProgramas.Selected,
    tsubnum + ' - ' + adoplano.FieldByName('DESCRicao').asString, objMudou);

end;

// Funcoes Gerais

function CorteosZeros(pre: string): String;
begin
  if copy(pre, 4, 2) = '00' then
  begin
    pre := copy(pre, 1, 3);
    if copy(pre, 3, 1) = '0' then
    begin
      pre := copy(pre, 1, 2);
      if copy(pre, 2, 1) = '0' then
      begin
        pre := copy(pre, 1, 1);
        if copy(pre, 1, 1) = '0' then
          pre := '';
      end;
    end;
  end;
  result := pre;
end;

Function FormateNumConta(Nova_numConta: String): string;
var
  tsubnum: string;
begin
  tsubnum := '';
  if copy(Nova_numConta, 4, 2) <> '00' then
    tsubnum := '   ' + copy(Nova_numConta, 4, 2)
  else if copy(Nova_numConta, 3, 1) <> '0' then
    tsubnum := copy(Nova_numConta, 1, 1) + '.' + copy(Nova_numConta, 2, 1) + '.'
      + copy(Nova_numConta, 3, 1)
  else if copy(Nova_numConta, 2, 1) <> '0' then
    tsubnum := copy(Nova_numConta, 1, 1) + '.' + copy(Nova_numConta, 2, 1)
  else if copy(Nova_numConta, 1, 1) <> '0' then
    tsubnum := copy(Nova_numConta, 1, 1);

  result := tsubnum;
end;






// Rotinas de Controle da Gravação e Filtro

{ procedure TfrmArvorePlacon.FiltroAnaliticas(tconta: string);
  var

  i, j: Integer;

  bMark: TBookMark;
  begin


  with oAnalitica do
  begin
  oTable.DisableControls;
  end;

  if (tconta = null) then
  exit;
  oAnalitica.oTable.AfterScroll := nil;
  oAnalitica.oTable :=
  DevolveQuery('SELECT * FROM PLACON WHERE substr(NUMCONTA,1,5) = ''' + tconta
  + ''' AND ' + ' substr(NUMCONTA,6,3) <> ''000'' ORDER BY NUMCONTA ',
  dmadofinan.PATH_ESCRITOR, '', oAnalitica.oTable);
  // oAnalitica.oTable.FieldByName('NumConta').OnGetText := tblPlanoNumcontaGetText;
  oAnalitica.oTable.EnableControls;
  oAnalitica.oTable.AfterScroll := FiltrocomDBGrid;
  oAnalitica.oTable.First;

  end;
}
procedure TfrmArvorePlacon.FiltroAnaliticas(DataSet: TdataSet);
var
  i, j: Integer;
  bMark: TBookMark;
  tconta: string;
begin
  if (Length(CorteosZeros(copy(DataSet.FieldByName('NUMCONTA').asString, 1, 5))
    ) = 5) then
  begin
    tconta := copy(DataSet.FieldByName('NUMCONTA').asString, 1, 5);

  end
  else
    exit;

  with oAnalitica do
  begin
    oTable.DisableControls;
  end;

  if (tconta = null) then
    exit;
  oAnalitica.oTable.AfterScroll := nil;
  oAnalitica.oTable.Filter := 'CONTA4 = '+QuotedStr(tconta);
  oAnalitica.oTable.Filtered := true;
 { oAnalitica.oTable :=
    DevolveQuery('SELECT * FROM PLACON WHERE substr(NUMCONTA,1,5) = ''' + tconta
    + ''' AND ' + ' substr(NUMCONTA,6,3) <> ''000'' ORDER BY NUMCONTA ',
    dmadofinan.PATH_ESCRITOR, '', oAnalitica.oTable); }
  oAnalitica.oTable.EnableControls;
  oAnalitica.oTable.AfterScroll := FiltrocomDBGrid;
  oAnalitica.oTable.First;

end;

procedure TfrmArvorePlacon.FiltrocomDBGrid(DataSet: TdataSet);
begin
  FiltroFornecedor(DataSet);

  if DBGAnalitica.Focused then
  begin
    tsDados.caption := '';
    if ((oFornecedor.oTable.RecordCOunt > 0) or
      (oFinanceiro.oTable.RecordCOunt > 0) or
      (aPropriacao.oTable.RecordCOunt > 0)) then
    begin
      pgDetalhe.Visible := true;
      tsDados.TabVisible := true;

      ToolBar2.Visible := false;
      if (aPropriacao.oTable.RecordCOunt > 0) then
      begin
        tsDados.caption := '&Dados Aprop.';
        DBGGeral.DataSource := DsApropriacao;
        aPropriacao.ConfigureDBGrid;
      end;
      if (oFornecedor.oTable.RecordCOunt > 0) then
      begin
        tsDados.caption := '&Dados Forn/Clientes';
        DBGGeral.DataSource := dsFornecedor;
        oFornecedor.ConfigureDBGrid;
        // dsFornecedor.DataSet.First;
      end;
      if (oFinanceiro.oTable.RecordCOunt > 0) then
      begin
        tsDados.caption := '&Dados Financ.';
        DBGGeral.DataSource := DsFinanceiro;
        oFinanceiro.ConfigureDBGrid;
      end;
      with DBGGeral do
      begin
        if DBGGeral.Parent.width < width then
        begin
          width := DBGGeral.Parent.width;
          Left := 0;
        end
        else
          Left := ((DBGGeral.Parent.width - DBGGeral.width) div 2) - 1;
      end;
      DBGGeral.Visible := true;
      DBGGeral.Refresh;
    end
    else
    begin
      pgDetalhe.Visible := false;
      tsDados.TabVisible := false;
      ToolBar2.Visible := true;
    end;
  end;
end;

procedure TfrmArvorePlacon.FiltroFornecedor(DataSet: TdataSet);
var
  tmestre: string;
begin

  with DataSet do
    tmestre := FieldByName('NUMCONTA').asString;

  { oFornecedor.otable.Filter :=  'NUMCONTA = '+QuotedStr(tmestre);
    oFornecedor.otable.Filtered := true;

    oFinanceiro.otable.Filter :=  'CONTAB = '+QuotedStr(tmestre);
    oFinanceiro.otable.Filtered := true;

    aPropriacao.oTable.Filter :=  'NUMCONTA = '+QuotedStr(tmestre);
    aPropriacao.oTable.filtered := true; }

  oFornecedor.oTable :=
    DevolveQuery('Select * from FORN_CLI WHERE NUMCONTA = ''' + tmestre +
    ''' ORDER BY NUMCONTA', dmadofinan.PATH_ESCRITOR, '', oFornecedor.oTable);

  if (oFornecedor.oTable.RecordCOunt = 0) then
  begin
    oFinanceiro.oTable := DevolveQuery('Select * from BANCOS WHERE CONTAB = '''
      + tmestre + ''' ORDER BY CONTAB', dmadofinan.PATH_ESCRITOR, '',
      oFinanceiro.oTable);

  end;

  if (oFornecedor.oTable.RecordCOunt = 0) and
    (oFinanceiro.oTable.RecordCOunt = 0) then
  begin
    aPropriacao.oTable :=
      DevolveQuery('Select * from LINKCON WHERE NUMCONTA = ''' + tmestre +
      ''' ORDER BY NUMCONTA', dmadofinan.PATH_ESCRITOR, '', aPropriacao.oTable);

  end;

  with oFornecedor do
  begin
    if oTable.RecordCOunt > 0 then
    begin
      oTable.First;
    end;
  end;

  with oFinanceiro do
  begin
    if oTable.RecordCOunt > 0 then
    begin
      oTable.First;
    end;
  end;

  with aPropriacao do
  begin
    if oTable.RecordCOunt > 0 then
    begin
      oTable.First;
    end;
  end;

end;

procedure TfrmArvorePlacon.tblAnaliticaBeforePost(DataSet: TdataSet);
var
  tablename: string;
  str: string;
  arrayjson: TJsonArray;
  tid: Integer;
  oExclua : TStrings;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;
  if UpperCase(DataSet.Name) = 'TABANALITICA' then
  begin
    tablename := 'PLACON';
    if (trim(copy(DataSet.FieldByName('NUMCONTA').asString, 6, 3)) = '') or
      (trim(DataSet.FieldByName('DESC2').asString) = '') then
    begin
      ShowMessage('Campos Preenchimento obrigatorio!');
      DataSet.Cancel;
      abort;
    end;
  end
  else if UpperCase(DataSet.Name) = 'TABFORN' then
    tablename := 'FORN_CLI'
  else if UpperCase(DataSet.Name) = 'TABFINAN' then
    tablename := 'BANCOS'
  else if UpperCase(DataSet.Name) = 'TABAPROP' then
    tablename := 'LINKCON';
  str := '';
  if tablename = 'PLACON' then
  begin
     oExclua := TStringList.Create;
     oExclua.Add('CONTA4');
     Dataset.FieldbyName('CONTA4').asString :=
         copy(DataSet.FieldByName('NUMCONTA').asString, 1, 5);
     GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, tablename,oExclua);
     oExclua.Destroy;
  end
  else
     GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, tablename);
end;

procedure TfrmArvorePlacon.tblAnaliticasOnNewRecord(DataSet: TdataSet);
begin
  Dataset.FieldbyName('CONTA4').asString :=
         copy(dsPLano.DataSet.FieldByName('NUMCONTA').asString, 1, 5);
end;

procedure TfrmArvorePlacon.tblAnaliticaBeforeDelete(DataSet: TdataSet);
var
  str, tablename: string;
begin
  if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;
  if (UpperCase(DataSet.Name) = 'TABANALITICA') and
    ((not oFornecedor.oTable.eof) or (not oFinanceiro.oTable.eof) or
    (not aPropriacao.oTable.eof)) then
  begin
    ShowMessage('Existe Link ! (delete-o antes) ');
    DataSet.Cancel;
    abort;
  end;
  if UpperCase(DataSet.Name) = 'TABANALITICA' then
    tablename := 'PLACON'
  else if UpperCase(DataSet.Name) = 'TABFORN' then
    tablename := 'FORN_CLI'
  else if UpperCase(DataSet.Name) = 'TABFINAN' then
    tablename := 'BANCOS'
  else if UpperCase(DataSet.Name) = 'TABAPROP' then
    tablename := 'LINKCON';
  str := '';

  DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, tablename);

end;

procedure TfrmArvorePlacon.tblDivsOnNewRecord(DataSet: TdataSet);
begin
  with DataSet do
  begin
    if UpperCase(Name) = 'TABFINAN' then
      FieldByName('CONTAB').asString := oAnalitica.oTable.FieldByName
        ('NUMCONTA').asString
    else
      FieldByName('NUMCONTA').asString := oAnalitica.oTable.FieldByName
        ('NUMCONTA').asString;

  end;
end;

procedure TfrmArvorePlacon.DataSetInsert1Execute(Sender: TObject);
begin
  if EditeGeral <> nil then
  begin
    ToolBar2.Visible := false;
    EditeGeral.Inserte;
    DsGeral.DataSet.Insert;
  end;

end;

procedure TfrmArvorePlacon.DataSetInsert1Update(Sender: TObject);
begin
  if (DsGeral <> nil) and (DsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := DsGeral.DataSet.Active and
      DsGeral.DataSet.CanModify
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmArvorePlacon.DataSetEdit1Execute(Sender: TObject);
begin
  if EditeGeral <> nil then
  begin
    ToolBar2.Visible := false;
    EditeGeral.Edite;
    DsGeral.DataSet.Edit;
  end;

end;

procedure TfrmArvorePlacon.DataSetDelete1Execute(Sender: TObject);
begin
  ToolBar2.Visible := false;
  DsGeral.DataSet.Delete;
end;

procedure TfrmArvorePlacon.DataSetDelete1Update(Sender: TObject);
begin
  if (DsGeral <> nil) and (DsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := DsGeral.DataSet.Active and
      DsGeral.DataSet.CanModify and
      not(DsGeral.DataSet.Bof and DsGeral.DataSet.eof)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvorePlacon.DataSetPost1Execute(Sender: TObject);
begin

  if DsGeral.DataSet.state in [dsInsert, dsEdit] then
    try
      DsGeral.DataSet.Post;
    except
      DsGeral.DataSet.Cancel;
    end
  else
    DsGeral.DataSet.Cancel;

end;

procedure TfrmArvorePlacon.DataSetPost1Update(Sender: TObject);
begin
  if (EditeGeral <> nil) and (DsGeral <> nil) and (DsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := DsGeral.DataSet.Active and
      DsGeral.DataSet.CanModify and (DsGeral.DataSet.state in dsEditModes)
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmArvorePlacon.DataSetCancel1Execute(Sender: TObject);
begin
  DsGeral.DataSet.Cancel;
end;

procedure TfrmArvorePlacon.DataSetCancel1Update(Sender: TObject);
begin
  if (DsGeral <> nil) and (EditeGeral <> nil) and (DsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := DsGeral.DataSet.Active and
      DsGeral.DataSet.CanModify and (DsGeral.DataSet.state in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvorePlacon.acDeleteSinteticaUpdate(Sender: TObject);
begin
  //
end;

procedure TfrmArvorePlacon.ConsultaUpdate(Sender: TObject);
begin
  (Sender as TAction).Enabled := false;
end;

procedure TfrmArvorePlacon.SairExecute(Sender: TObject);
begin
  Close;
end;

function TfrmArvorePlacon.NovoCrieDbEdit(oField: TField): TDBEdit;
begin
  result := nil;
  if oField = nil then
    exit;
  result := TDBEdit.Create(EditeFornecedor);
  with result as TDBEdit do
  begin
    Visible := false;
    DataSource := dsFornecedor;
    DataField := oField.FieldName;
    width := (oField.Size * 6);
    if oField.DataType = ftstring then
      CharCase := ecuppercase;
    if oField.DataType = ftDate then
    begin
      oField.EditMask := '99/99/9999;1; ';
      width := width + (2 * 6);
    end;
  end;

end;

procedure TfrmArvorePlacon.PageControl1Enter(Sender: TObject);
begin

  if ((oFornecedor.oTable.RecordCOunt > 0) or
    ((oFinanceiro.oTable.RecordCOunt > 0)) or
    (aPropriacao.oTable.RecordCOunt > 0)) then
  begin
    if (oFornecedor.oTable.RecordCOunt > 0) then
      tsDados.caption := '&Dados Forn/Cliente';
    if (oFinanceiro.oTable.RecordCOunt > 0) then
      tsDados.caption := '&Dados Financ.';
    if (aPropriacao.oTable.RecordCOunt > 0) then
      tsDados.caption := '&Dados Aprop.';
    pgDetalhe.Visible := true;
    tsDados.TabVisible := true;
    ToolBar2.Visible := false;
  end
  else
  begin
    pgDetalhe.Visible := false;
    tsDados.TabVisible := false;
    ToolBar2.Visible := true;
    DsGeral := DsAnalitica;
    EditeGeral := EditeAna;

  end;
end;

procedure TfrmArvorePlacon.PageControl1Exit(Sender: TObject);
begin
  // tsdados.TabVisible := false;

end;

procedure TfrmArvorePlacon.pgDetalheEnter(Sender: TObject);
begin
  with Sender as TPageControl do
  begin

    if (ActivePage.Name = 'tsDados') then
    begin
      if DBGGeral.Visible then
        DBGGeral.SetFocus;

      if (oFornecedor.oTable.RecordCOunt > 0) then
      begin
        DsGeral := dsFornecedor;
        EditeGeral := EditeFornecedor;

      end
      else if (oFinanceiro.oTable.RecordCOunt > 0) then
      begin
        DsGeral := DsFinanceiro;
        EditeGeral := EditeFinanceiro;

      end
      else if (aPropriacao.oTable.RecordCOunt > 0) then
      begin
        DsGeral := DsApropriacao;
        EditeGeral := EditeApropriacao;
      end;

    end;

  end;

end;

procedure TfrmArvorePlacon.PageControl1Change(Sender: TObject);
begin
  { with Sender as TPageControl do
    begin
    if (ActivePage.Name = 'tsDados') then
    begin
    if (not oFornecedor.oTable.eof) then
    begin
    // if DsFornecedor.Dataset.Active = true then  DsFornecedor.Dataset.Active := false;
    DBGGeral.Visible := true;
    DBGGeral.Show;
    DBGGeral.DataSource := dsFornecedor;
    oFornecedor.ConfigureDBGrid;
    with DBGGeral do
    begin
    if DBGGeral.Parent.width < width then
    begin
    width := DBGGeral.Parent.width;
    Left := 0;
    end
    else
    Left := ((DBGGeral.Parent.width - DBGGeral.width) div 2) - 1;
    end;

    DBGGeral.Refresh;
    // DsFornecedor.Dataset.Active := true;
    dsFornecedor.DataSet.First;

    DsGeral := dsFornecedor;
    EditeGeral := EditeFornecedor;
    // ToolEdite.Click;

    end
    else if (not oFinanceiro.oTable.eof) then
    begin
    tsDados.TabVisible := true;
    DBGGeral.Visible := true;
    DBGGeral.DataSource := DsFinanceiro;
    DBGGeral.Show;
    oFinanceiro.ConfigureDBGrid;
    DBGGeral.Refresh;
    // DsFinanceiro.Dataset.Active := true;
    DsGeral := DsFinanceiro;
    EditeGeral := EditeFinanceiro;

    end
    else if (aPropriacao.oTable.eof) then
    begin
    tsDados.TabVisible := true;
    DBGGeral.Visible := true;
    DBGGeral.DataSource := DsApropriacao;
    DBGGeral.Show;
    aPropriacao.ConfigureDBGrid;
    DBGGeral.Refresh;
    // DsApropriacao.Dataset.Active := true;
    DsGeral := DsApropriacao;
    EditeGeral := EditeApropriacao;
    end;

    end
    else
    begin
    DsGeral := DsAnalitica;
    EditeGeral := EditeAna;
    end;

    end;
  }
end;

procedure TfrmArvorePlacon.DBGAnaliticaKeyPress(Sender: TObject; var Key: Char);
begin
  if (Key in [#32 .. #255]) then
  begin
    ToolEdite.Click;
  end;

end;

procedure TfrmArvorePlacon.DBGGeralKeyPress(Sender: TObject; var Key: Char);
begin
  if (Key in [#32 .. #255]) then
  begin
    ToolEdite.Click;
  end;

end;

procedure TfrmArvorePlacon.tsAnaliticaEnter(Sender: TObject);
begin
  DsGeral := DsAnalitica;
  EditeGeral := EditeAna;
end;

procedure TfrmArvorePlacon.tvProgramasEnter(Sender: TObject);
begin
  DsGeral := nil;
  EditeGeral := nil;
  ToolBar2.Visible := false;
  tsDados.Visible := false;
  tsDados.TabVisible := false;
  pgDetalhe.Visible := false;
  PosicioneNo(oSinteticas.oTable);

end;

procedure TfrmArvorePlacon.ToolDadosCliUpdate(Sender: TObject);
begin
  if (not(oAnalitica.oTable.eof) and (oFornecedor.oTable.eof) and
    (oFinanceiro.oTable.eof) and (aPropriacao.oTable.eof)) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvorePlacon.ToolDadosCliExecute(Sender: TObject);
begin
  tsDados.caption := '&Dados Forn/Cliente';
  pgDetalhe.Visible := true;
  tsDados.TabVisible := true;
  DBGGeral.Visible := true;
  DBGGeral.Show;
  DBGGeral.DataSource := dsFornecedor;
  oFornecedor.ConfigureDBGrid;
  with DBGGeral do
  begin
    if DBGGeral.Parent.width < width then
    begin
      width := DBGGeral.Parent.width;
      Left := 0;
    end
    else
      Left := ((DBGGeral.Parent.width - DBGGeral.width) div 2) - 1;
  end;

  DBGGeral.Refresh;
  dsFornecedor.DataSet.First;
  DsGeral := dsFornecedor;
  EditeGeral := EditeFornecedor;
  ToolInserte.Click;
end;

procedure TfrmArvorePlacon.ToolFinExecute(Sender: TObject);
begin

  tsDados.caption := '&Dados Financ.';
  pgDetalhe.Visible := true;
  tsDados.TabVisible := true;
  DBGGeral.Visible := true;
  DBGGeral.DataSource := DsFinanceiro;
  DBGGeral.Show;
  oFinanceiro.ConfigureDBGrid;
  DBGGeral.Refresh;
  DsGeral := DsFinanceiro;
  EditeGeral := EditeFinanceiro;
  ToolInserte.Click;
  // FiltroFornecedor(oAnalitica.oTable);
end;

procedure TfrmArvorePlacon.ToolApropExecute(Sender: TObject);
begin
  // if DsApropriacao.Dataset.Active = true then  DsApropriacao.Dataset.Active := false;
  tsDados.caption := '&Dados Aprop.';
  pgDetalhe.Visible := true;
  tsDados.TabVisible := true;
  DBGGeral.Visible := true;
  DBGGeral.DataSource := DsApropriacao;
  DBGGeral.Show;
  aPropriacao.ConfigureDBGrid;
  DBGGeral.Refresh;
  DsGeral := DsApropriacao;
  EditeGeral := EditeApropriacao;
  ToolInserte.Click;
  // FiltroFornecedor(oAnalitica.oTable);
end;

end.
