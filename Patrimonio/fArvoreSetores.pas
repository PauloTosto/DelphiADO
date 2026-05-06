unit fArvoreSetores;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, ExtCtrls, Menus, StdCtrls, DBCtrls, Db, Mask,
  Grids, ImgList, // dbfuncoes,
  Funcoes_Edite, ToolWin, funcoes_check, // BDe.DBTables,
  funcoes_prev, DBGrids, DBActns, ActnList, StdActns, ClipBrd, fPadraoOk,
  variants, ntableAdo, funcoes_imprime,System.JSON,
  ADODB, criteriaclass, funcoes_server, MetodoExposto, DBXJSON, funcoes_uti,
  funcoes_conversao, funcoes_parceria, IdIOHandler, IdIOHandlerSocket,
  IdIOHandlerStack, IdSSL, IdSSLOpenSSL, IdBaseComponent, IdComponent,
  IdTCPConnection, IdTCPClient,
  //IdHTTP
   Vcl.OleServer, ExcelXP, Vcl.Samples.Spin,
  NumEdit, System.Actions, class_acessoAPI, System.ImageList; // funcoes;
// ,funcoes

type

  TObjNivel = class(TObject)
    otable: TAdoDataSet;
    ttitulonovo: string;
    tdesc: string;
    tcod: string;
    tantcod: string;
    tTipo: string;
    tpai: string;
    wcDesc: TWincontrol;
    wcCod: TWincontrol;
    wcTipo: TWincontrol;
    wcPai: TWincontrol;
    DataSource: TDataSource;
    level: cardinal;
  end;

  TObjEdite = class(TObject)
    pfield: TField;
    pwinControl: TWincontrol;
    tam: integer;
    DataSource: TDataSource;
  end;

  TObjHist = class(TObject)
    Inicio, Fim: TdateTime;
    DadoPai, DadoCod: string;
  end;

  TobjPlantio = class(TObject)
    Quant: double;
    Novos: double;
    Maduros: double;
    NomeVariedade: string;
  end;

  TObjArea = class(TObject)
    Ha: double;
    Air: double;
    Cent: double;
  end;

  TobjPlano = class(TObject)
    Descricao: string;
    Unid: string;
  end;

  TfrmArvoreSetores = class(TForm)
    h: TPageControl;
    dsGeral: TDataSource;
    PopupMenu1: TPopupMenu;
    Novo1: TMenuItem;
    MesmoNivel1: TMenuItem;
    Nivelinferior1: TMenuItem;
    Delete1: TMenuItem;
    ImageList1: TImageList;
    tsQuadras: TTabSheet;
    dsQuadras: TDataSource;
    dsPlantas: TDataSource;
    DBGQuadras: TDBGrid;
    PnEditar: TPanel;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    Sair: TDataSetInsert;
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
    ToolSair: TToolButton;
    ToolButton1: TToolButton;
    ImageList2: TImageList;
    tvEdita: TTreeView;
    DBEdit1: TDBEdit;
    DsEdite: TDataSource;
    DBEdit2: TDBEdit;
    DsNegocio: TDataSource;
    DsSetores: TDataSource;
    DsCentros: TDataSource;
    DsResponsavel: TDataSource;
    Action1: TAction;
    EditCopy1: TEditCopy;
    EditCut1: TEditCut;
    EditDelete1: TEditDelete;
    EditPaste1: TEditPaste;
    EditSelectAll1: TEditSelectAll;
    EditUndo1: TEditUndo;
    tvArvore: TTreeView;
    DBCBClass_Neg: TDBComboBox;
    DBCBPai_Setor: TDBComboBox;
    Imprime: TDataSetInsert;
    ToolHist: TToolButton;
    DataSetHist: TDataSetInsert;
    DBEdit3: TDBEdit;
    DBCBPai_Centro: TDBComboBox;
    DBCBPai_Quadra: TDBComboBox;
    PopupMenu2: TPopupMenu;
    ExcluiItem1: TMenuItem;
    PnMenu: TPanel;
    dtData1: TDateTimePicker;
    Label1: TLabel;
    Consulta: TDataSetInsert;
    ToolButton3: TToolButton;
    ToolButton5: TToolButton;
    CkHist: TCheckBox;
    CkProd: TCheckBox;
    CkArea: TCheckBox;
    CkPlano: TCheckBox;
    ckParceria: TCheckBox;
    Ckdados: TCheckBox;
    ToolButton7: TToolButton;
    NEGOCIO: TAdoDataSet;
    SETORES: TAdoDataSet;
    GLEBAS: TAdoDataSet;
    QUADRAS: TAdoDataSet;
    SaveDialog1: TSaveDialog;
    ToolButton9: TToolButton;
    Label2: TLabel;
    Edit_Spin: TEditNum;
    SpinButton1: TSpinButton;

    procedure FormActivate(Sender: TObject);
    procedure tvArvoreChange(Sender: TObject; Node: TTreeNode);

    procedure Delete1Click(Sender: TObject);
    procedure dbeDescChange(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure tvArvoreMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: integer);
    procedure MesmoNivel1Click(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    // procedure Alterar1Click(Sender: TObject);
    procedure tvArvoreEndDrag(Sender, Target: TObject; X, Y: integer);
    procedure tvArvoreDragDrop(Sender, Source: TObject; X, Y: integer);
    procedure tvArvoreDragOver(Sender, Source: TObject; X, Y: integer;
      State: TDragState; var Accept: Boolean);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure tbaplicarUpdate(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure tvArvoreEnter(Sender: TObject);
    procedure tsQuadrasEnter(Sender: TObject);
    procedure Valide_Cod(Sender: TField);
    procedure Valide_CodGeral(Sender: TField);
    procedure Nivelinferior1Click(Sender: TObject);
    procedure tblGeralCODSetText(Sender: TField; const Text: String);
    procedure tblQuaAfterScroll(DataSet: TDataSet);
    procedure DBGQuadrasEnter(Sender: TObject);
    procedure DataSetHistExecute(Sender: TObject);
    procedure NEGOCIOOCIOSetText(Sender: TField; const Text: String);
    procedure SETORESorSetText(Sender: TField; const Text: String);
    procedure GLEBASbaSetText(Sender: TField; const Text: String);
    procedure DataSetHistUpdate(Sender: TObject);
    procedure tvEditaMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: integer);
    procedure tvEditaChange(Sender: TObject; Node: TTreeNode);
    procedure tvEditaEnter(Sender: TObject);
    procedure ExcluiItem1Click(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure PnMenuExit(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure SpinButton1DownClick(Sender: TObject);
    procedure SpinButton1UpClick(Sender: TObject);

    // procedure tblMudancaPertinenciaBeforePost(DataSet: TDataSet);

    private
      oQuadras: TAdoFiltroEspecial;
      EditeQuadras, EditePlantas, EditeGeral, workEdite, EditeHist: TArmeEdicao;
      Aplicar: Boolean;
      ListTable: TList;
      PlantioExpandido: Boolean;
      adoPlantio, GerPlano, Areas, adoNovoPlantio: TAdoDataSet;
      PesqNeg, PesqSet, PesqGle, PesqQua: TStrings;

      procedure PreenchaFiltrosArvore(oPesquisa: TPesquisa);
      procedure tblQuadraBeforePost(DataSet: TDataSet);
      procedure tblQuadraBeforeDelete(DataSet: TDataSet);
      procedure tblGeralNewRecord(DataSet: TDataSet);
      procedure FiltroQuadras(tconta: string);
      procedure Montegrids;
      procedure AtualizeArvoreMestre;
      procedure AtualizeArvore;
      procedure ProcurePaieAtualizeArvoreMestre;
      function Mudanca_de_Pertinencia(Arvore: TTreeView;
        Destino: TTreeNode): Boolean;
      function PegListaHist(oNivel: TObjNivel): TStringList;
      procedure AtualizeTvEdita(oNivel: TObjNivel);

      function AtualizeTvEdita_Excel(oNivel: TObjNivel): TJSonArray;

      procedure AltereHistQuadras;

      function PegPLantio(tsetor, tgleba, tqua: string): TStrings;
      function NovoPegPLantio(tsetor, tgleba, tqua: string): TStrings;
      // para as tabelas NovoPLantio

      function PegPLano(tsetor, tgleba: string): TStrings;
      function PegArea(tsetor, tgleba, tqua: string): TObjArea;
      // function Pegparceria(tgleba:string;tdata:TDateTime):TStrings;

      //
      procedure NEGOCIOocioClassSetText(Sender: TField; const Text: String);
      procedure NEGOCIOocioClassGetText(Sender: TField; var Text: String;
        DisplayText: Boolean);

      // function TreeStrings:TList;
      function TreeStrings_Novo: TJSonArray;
      { procedure SETORESoresClassSetText(Sender: TField; const Text: String);
        procedure SETORESoresClassGetText(Sender: TField; var Text: String;
        DisplayText: Boolean); }

      function TrataJsonStream(JsonStream: TStringStream): Boolean;

      { Private declarations }
    public
      recomece: Boolean;
        ExcelApplication1: TExcelApplication;
      { Public declarations }

  end;

  TObjMudou = class(TObject)
    bMark: TBytes;
    mudou: Boolean;
    velhopai: string;
    velhadata: TdateTime;
  end;

function ProximoParaEssa(Pre_Numconta: string; DataSet: TDataSet): integer;

const
  QUA_Q = 0;
  DESC_Q = 1;
  TAM_NEGOCIO = 2;
  TAM_SETOR = 2;
  TAM_GLEBA = 4;

var
  frmArvoreSetores: TfrmArvoreSetores;

implementation

uses u_dmadofinan, FrmNovoModelo, ffiltroArvSetores; // Ordene,

{$R *.DFM}

procedure TfrmArvoreSetores.FormCreate(Sender: TObject);
var
  objNivel: TObjNivel;
  objGuarde: TObjDoc;
  Campo: TField;
  str: string;
  lsttabela : TList;
  lstqueries : TStrings;
  acessoApi:AcessoAPiLista;
begin
 ExcelApplication1:= TExcelApplication.Create(self);
  { with QrPlantio do
    begin
    Params.Clear;

    end; }

{$IFNDEF MLSA}
  CkPlano.visible := false;
{$ENDIF}
{$IFDEF RENATO}
  CkPlano.visible := false;
  // ckparceria.visible := false;
  // ckparceria.Checked := FALSE;
  CkPlano.Checked := false;
{$ENDIF}

  lsttabela := TList.Create;
  lstqueries := TStringList.Create;

  if (dmadofinan.UD_APIMODO) then
  begin
     acessoApi := AcessoAPiLista.create;
  end
  else
  begin
      acessoApi := AcessoAPiLista.create;
  end;

  adoPlantio := TAdoDataSet.Create(self);
  adoNovoPlantio := TAdoDataSet.Create(self);
  GerPlano := TAdoDataSet.Create(self);
  Areas := TAdoDataSet.Create(self);
  str := 'SELECT plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov, glebas.setor, quadras.gleba, SUM(plantio.quant) AS quant '
    + ' FROM  plantio, quadras, glebas ' +
    ' WHERE   plantio.qua = quadras.qua AND quadras.gleba = glebas.cod AND (alltrim(dtos(quadras.fim)) = '''') AND (alltrim(dtos(glebas.fim)) = '''') '
    + ' GROUP BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov '
    + ' ORDER BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov';
  if (dmadofinan.UD_APIMODO) then
  begin
     acessoApi.Add(str,adoPlantio);
    // lsttabela.Add();
  end
  else
  begin
      //adoPlantio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoPlantio);
      acessoApi.Add(str,adoPlantio);
  end;


  str := 'SELECT        plantio.qua, plantio.cultura,plantio.cavalo, plantio.variedade,  plantio.tipomov, glebas.setor, quadras.gleba, SUM(plantio.quant) AS quant '
    + ' FROM         novoplantio as plantio, quadras, glebas ' +
    ' WHERE        plantio.qua = quadras.qua AND quadras.gleba = glebas.cod AND (alltrim(dtos(quadras.fim)) = '''') AND (alltrim(dtos(glebas.fim)) = '''') '
    + ' GROUP BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura,plantio.cavalo, plantio.variedade, plantio.tipomov '
    + ' ORDER BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura,plantio.cavalo, plantio.variedade, plantio.tipomov';

  if (dmadofinan.UD_APIMODO) then
  begin
     //lstqueries.Add(str);
     //lsttabela.Add(adoNovoPlantio);
      acessoApi.Add(str,adoNovoPlantio);
  end
  else
  begin
     acessoApi.Add(str,adoNovoPlantio);
     //adoNovoPlantio := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
       // adoNovoPlantio);
  end;
  str := ' SELECT areas.qua, glebas.setor, quadras.gleba, areas.ha, areas.air, areas.cent '
    + ' FROM areas, quadras, glebas ' +
    ' WHERE  areas.qua = quadras.qua AND quadras.gleba = glebas.cod AND (alltrim(dtos(quadras.fim)) = '''') AND (alltrim(dtos(glebas.fim)) = '''') '
    + ' ORDER BY glebas.setor, quadras.gleba, areas.qua ';

  if (dmadofinan.UD_APIMODO) then
  begin
     acessoApi.Add('SELECT * FROM GERPLANO',
         GerPlano);

     acessoApi.Add(str,Areas);

     acessoApi.Add('SELECT * FROM QUADRAS  ORDER BY QUA'
         ,QUADRAS);

     acessoApi.Add('SELECT * FROM NEGOCIO ORDER BY COD',
       NEGOCIO);

     acessoApi.Add('SELECT * FROM SETORES WHERE (alltrim(dtos(fim)) = '''')' +
          ' ORDER BY COD',
            SETORES);

     acessoApi.Add('SELECT * FROM  GLEBAS ' + ' ORDER BY COD',
        GLEBAS);
     acessoApi.Execute;
  end
  else
  begin
    acessoApi.Add('SELECT * FROM GERPLANO',
         GerPlano);

     acessoApi.Add(str,Areas);

     acessoApi.Add('SELECT  QUA, DESC DESCRI,INICIO,FIM,GLEBA,GLEBAANT,GLEBAPOS, SETOR FROM QUADRAS  ORDER BY QUA'
         ,QUADRAS);

     acessoApi.Add('SELECT * FROM NEGOCIO ORDER BY COD',
       NEGOCIO);

     acessoApi.Add('SELECT COD, DESC DESCRI, NEGOCIO,INICIO,FIM,CLASS FROM SETORES  WHERE (alltrim(dtos(fim)) = '''')' +
          ' ORDER BY COD',
            SETORES);

     acessoApi.Add('SELECT COD, DESC DESCRI, INICIO,FIM, SETOR,SETORANT,SETORPOS,CLASS FROM  GLEBAS ' + ' ORDER BY COD',
        GLEBAS);
     acessoApi.Execute;

  {  GerPlano := DevolveQuery('SELECT * FROM GERPLANO', dmadofinan.PATH_TRABALHO,
    '', GerPlano);

     Areas := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', Areas);

     QUADRAS := DevolveQuery('SELECT QUA, DESC DESCRI,INICIO,FIM,GLEBA,GLEBAANT,GLEBAPOS, SETOR FROM QUADRAS ORDER BY QUA',
    dmadofinan.PATH_TRABALHO, '', QUADRAS);

   NEGOCIO := DevolveQuery('SELECT * FROM NEGOCIO ORDER BY COD',
    dmadofinan.PATH_TRABALHO, '', NEGOCIO);

   SETORES := DevolveQuery('SELECT  COD, DESC DESCRI, NEGOCIO,INICIO,FIM,CLASS FROM SETORES WHERE (alltrim(dtos(fim)) = '''')' +
          ' ORDER BY COD',
    dmadofinan.PATH_TRABALHO, '', SETORES);
   GLEBAS := DevolveQuery('SELECT * FROM  GLEBAS ' + ' ORDER BY COD',
    dmadofinan.PATH_TRABALHO, '', GLEBAS);
   }
  end;
  {if (dmadofinan.UD_APIMODO) then
  begin

     lsttabela := Devolve_QUERY_MULTI(lstqueries,lsttabela);
     adoPlantio := TAdoDataSet(lsttabela[0]);
     adoNovoPlantio := TAdoDataSet(lsttabela[1]);
     GerPlano := TAdoDataSet(lsttabela[2]);
     Areas := TAdoDataSet(lsttabela[3]);
     QUADRAS :=TAdoDataSet(lsttabela[4]);
     NEGOCIO := TAdoDataSet(lsttabela[5]);
     SETORES := TAdoDataSet(lsttabela[6]);
     GLEBAS := TAdoDataSet(lsttabela[7]);
  end; }



  PesqNeg := TStringList.Create;
  PesqSet := TStringList.Create;
  PesqGle := TStringList.Create;
  PesqQua := TStringList.Create;

  EditeGeral := nil;
  dsGeral := nil;
  dtData1.DateTime := date;

  oQuadras := TAdoFiltroEspecial.Create(self);
  PlantioExpandido := false;

  workEdite := TArmeEdicao.Create(self, nil);
  EditeQuadras := TArmeEdicao.Create(self, DBGQuadras);

  ListTable := TList.Create;
  // with dmtrab do
  // begin
  with NEGOCIO do
    begin
      BeforePost := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord := tblGeralNewRecord;
    end;
  with SETORES do
    begin
      BeforePost := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord := tblGeralNewRecord;
    end;
  with GLEBAS do
    begin
      BeforePost := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord := tblGeralNewRecord;
    end;

  // end;
  with oQuadras do
    begin
      otable := QUADRAS; // .Name := 'TabQuadra';
      dsQuadras.DataSet := otable;
      dsQuadras.DataSet := otable;
      otable.BeforePost := tblQuadraBeforePost;
      otable.BeforeDelete := tblQuadraBeforeDelete;
      // oTable.onNewRecord  := tblGeralNewRecord;
    end;












  // OS Objetos de Edicao

  with NEGOCIO do
    begin
      Campo := FindField('COD');
      if Campo <> nil then
        begin
          Campo.onValidate := Valide_CodGeral;
          { with campo as TIntegerField do
            begin

            end; }
          Campo.DisplayWidth := 2;
        end;

      Campo := FindField('CLASS');
      if Campo <> nil then
        begin
          Campo.OnSetText := NEGOCIOocioClassSetText;
          Campo.onGetText := NEGOCIOocioClassGetText;
          Campo.DisplayWidth := 12;
        end;

    end;
  with SETORES do
    begin
      Campo := FindField('COD');
      if Campo <> nil then
        begin
          Campo.onValidate := Valide_CodGeral;
          with Campo as TStringField do
            begin
              EditMask := '99';
              OnSetText := tblGeralCODSetText;
            end;
          Campo.DisplayWidth := 2;
        end;

      Campo := FindField('CLASS');
      if Campo <> nil then
        begin
          Campo.OnSetText := NEGOCIOocioClassSetText;
          Campo.onGetText := NEGOCIOocioClassGetText;
        end;

      if Campo <> nil then
        Campo.DisplayWidth := 12;
    end;
  with GLEBAS do
    begin

      Campo := FindField('COD');
      if Campo <> nil then
        begin
          Campo.onValidate := Valide_CodGeral;
          with Campo as TStringField do
            begin
              EditMask := '9999';
              OnSetText := tblGeralCODSetText;
            end;
          Campo.DisplayWidth := 4;
        end;

      Campo := FindField('CLASS');
      if Campo <> nil then
        begin
          Campo.OnSetText := NEGOCIOocioClassSetText;
          Campo.onGetText := NEGOCIOocioClassGetText;
        end;

      if Campo <> nil then
        Campo.DisplayWidth := 12;
    end;

  with SETORES do
    begin
      // Active := true;
      Campo := FindField('CLASS');
      if Campo <> nil then
        begin
          Campo.OnSetText := NEGOCIOocioClassSetText;
          Campo.onGetText := NEGOCIOocioClassGetText;
        end;
      // Active := false;
      if Campo <> nil then
        Campo.DisplayWidth := 12;
    end;

  with GLEBAS do
    begin
      // Active := true;
      Campo := FindField('CLASS');
      if Campo <> nil then
        begin
          Campo.OnSetText := NEGOCIOocioClassSetText;
          Campo.onGetText := NEGOCIOocioClassGetText;
        end;
      // Active := false;
      if Campo <> nil then
        Campo.DisplayWidth := 12;
    end;

  DsSetores.DataSet := SETORES;
  DsCentros.DataSet := GLEBAS;
  DsNegocio.DataSet := NEGOCIO;

  with DBCBClass_Neg do
    begin
      Sorted := true;
      DataSource := DsNegocio;
      DataField := 'CLASS';
      CharCase := ecuppercase;

      Items.Clear;
      objGuarde := TObjDoc.Create;
      objGuarde.tdoc := inttoStr(0);
      Items.AddObject('            ', objGuarde);
      objGuarde := TObjDoc.Create;
      objGuarde.tdoc := inttoStr(Items.Count);
      Items.AddObject('LINHA       ', objGuarde);
      objGuarde := TObjDoc.Create;
      objGuarde.tdoc := inttoStr(Items.Count);
      Items.AddObject('APOIO       ', objGuarde);
    end;

//  NEGOCIO := DevolveQuery('SELECT * FROM NEGOCIO ORDER BY COD',
 //   dmadofinan.PATH_CAMPO, '', NEGOCIO);

  ListTable.Add(nil);

  objNivel := TObjNivel.Create;
  with objNivel do
    begin
      otable := NEGOCIO;
      ttitulonovo := 'NOVO NEGOCIO';
      tdesc := 'DESCRICAO';
      tcod := 'COD';
      tpai := '';
      tTipo := 'CLASS';
      wcDesc := DBEdit1;
      wcCod := DBEdit2;
      wcTipo := DBCBClass_Neg;
      wcPai := nil;
      DataSource := DsNegocio;
      level := 1;
    end;

  ListTable.Add(objNivel);

  objNivel := TObjNivel.Create;
  with objNivel do
    begin
      otable := SETORES;
      ttitulonovo := 'NOVA PEQ.EMPRESA';
      tdesc := 'DESCRI';
      tcod := 'COD';
      tpai := 'NEGOCIO';
      tTipo := 'CLASS';
      DataSource := DsSetores;
      wcDesc := DBEdit1;
      wcCod := DBEdit2;
      wcPai := DBCBPai_Setor;
      wcTipo := DBCBClass_Neg;
      level := 2;
    end;
  ListTable.Add(objNivel);

  objNivel := TObjNivel.Create;
  with objNivel do
    begin
      otable := GLEBAS;
      ttitulonovo := 'NOVO CENTRO DE RESULTADO';
      tdesc := 'DESCRI';
      tcod := 'COD';
      tpai := 'SETOR';
      DataSource := DsCentros;
      wcDesc := DBEdit1;
      wcCod := DBEdit2;
      tTipo := 'CLASS';
      wcTipo := DBCBClass_Neg;
      wcPai := DBCBPai_Centro;
      level := 3;
    end;
  ListTable.Add(objNivel);

  objNivel := TObjNivel.Create;
  with objNivel do
    begin
      otable := oQuadras.otable;
      ttitulonovo := 'NOVA QUADRA';
      tdesc := 'DESCRI';
      tcod := 'QUA';
      tpai := 'GLEBA';
      DataSource := dsQuadras;
      wcDesc := DBEdit1;
      wcCod := DBEdit2;
      tTipo := '';
      level := 4;
      wcPai := DBCBPai_Quadra;
      // wcTipo := DBCBClass_Neg;
    end;
  ListTable.Add(objNivel);

  dsGeral := nil;
  EditeGeral := nil;

  Montegrids;

  oQuadras.DbGrid := DBGQuadras;
  // dsQuadras.DataSet.Active := true;
  oQuadras.ConfigureDBGrid;
  // dsQuadras.DataSet.Active := true;
  with EditeQuadras do
    begin
      Clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGQuadras.Columns[QUA_Q].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGQuadras.Columns[QUA_Q]);
      with OEdite[Count - 1, 0] as TDBEdit do
        begin
          Field.onValidate := Valide_Cod;
          with Field as TStringField do
            begin
              EditMask := '999';
            end;
        end;

      Cabecalho[Count - 1, 1] := DBGQuadras.Columns[DESC_Q].Title.caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGQuadras.Columns[DESC_Q]);
      ArmeEdicao;
      EPanel.Parent := PnEditar.Parent;
      Top := PnEditar.Top + PnEditar.Height;
      Left := PnEditar.Left + 12;
    end;
  with NEGOCIO do
    begin
      // active := true;
      if RecordCount = 0 then
        begin
          append;
          FieldbyName('COD').asInteger := 1;
          FieldbyName('DESCRICAO').asString := 'GERAL';
          if not Assigned(NEGOCIO.BeforePost) then
            GraveRegistro(NEGOCIO, dmadofinan.PATH_CAMPO, NEGOCIO.Name);

          post;
        end;
      // active := false;
    end;

  with DBCBPai_Setor do
    begin
      Sorted := true;
      DataSource := DsSetores;
      DataField := 'NEGOCIO';
      CharCase := ecuppercase;
      Field.OnSetText := NEGOCIOOCIOSetText;
    end;
  Preencha_CbNegocio(TCustomCOmboBox(DBCBPai_Setor)); // funcoes_prev

  with DBCBPai_Centro do
    begin
      Sorted := true;
      DataSource := DsCentros;
      DataField := 'SETOR';
      CharCase := ecuppercase;
      Field.OnSetText := SETORESorSetText;
    end;
  Preencha_CbSetores(TCustomCOmboBox(DBCBPai_Centro)); // funcoes_prev

  with DBCBPai_Quadra do
    begin
      Sorted := true;
      DataSource := dsQuadras;
      DataField := 'GLEBA';
      CharCase := ecuppercase;
      Field.OnSetText := GLEBASbaSetText;
    end;
  Preencha_CbCentro(TCustomCOmboBox(DBCBPai_Quadra), ''); // funcoes_prev

  recomece := true;
end;

procedure TfrmArvoreSetores.FormDestroy(Sender: TObject);
begin
 ExcelApplication1.Destroy;
  ListTable.Free;
  workEdite.Destroy;
  oQuadras.Destroy;
  // oPlantas.Destroy;
  EditeQuadras.Destroy;
  adoPlantio.Destroy;
  GerPlano.Destroy;
  Areas.Destroy;
  PesqNeg.Free;
  PesqSet.Free;
  PesqGle.Free;
  PesqQua.Free;

  // EditeHist.Destroy;

end;

procedure TfrmArvoreSetores.FormActivate(Sender: TObject);
var
  tcod, tcodgleba: string;
  i: integer;
  nivel0, nivel1, nivel2, nivel3: TTreeNode;
  velhoCursor: TCursor;
  objMudou: TObjMudou;
  tret: Boolean;
begin

  if recomece <> true then
    exit;

  Ckdados.TabStop := false;
  CkProd.TabStop := false;
  ckParceria.TabStop := false;
  CkPlano.TabStop := false;
  CkHist.TabStop := false;
  CkArea.TabStop := false;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  tvArvore.visible := false;
  tvEdita.Items.Clear;
  tvArvore.Items.Clear;
 { try

    with NEGOCIO do
      begin
      end;

    with SETORES do
      begin
        SETORES := DevolveQuery
          ('SELECT * FROM SETORES WHERE (alltrim(dtos(fim)) = '''')' +
          ' ORDER BY COD', dmadofinan.PATH_CAMPO, '', SETORES);
    end;
    with GLEBAS do
      begin
        GLEBAS := DevolveQuery('SELECT * FROM  GLEBAS ' + ' ORDER BY COD',
          dmadofinan.PATH_CAMPO, '', GLEBAS);

      end;
  except
    ShowMessage('Erro Carregamenteo  Tabelas Estrutura');
    Screen.Cursor := velhoCursor;
    raise;

  end;

  oQuadras.otable := DevolveQuery('SELECT * FROM QUADRAS ' +
    ' ORDER BY QUA ',
    dmadofinan.PATH_CAMPO, '', oQuadras.otable);}

  nivel0 := tvArvore.Items.Add(nil, 'Estrutura Organizacional da Empresa');
  PesqNeg.Clear;
  PesqSet.Clear;
  PesqGle.Clear;
  PesqQua.Clear;
  tret := false;
  with frmFiltroArvSetores do
    begin
      if oPesquisa.Pagina['Geral'] <> nil then
        with oPesquisa.Pagina['Geral'] do
          begin
            for i := 0 to NumLinhas - 1 do
              if Checked[i] and (variavel[i, 0] <> '') then
                tret := true;
          end;
      if tret then
        PreenchaFiltrosArvore(oPesquisa);
    end;

  with NEGOCIO do
    begin
      First;

      while not(Eof = true) do
        begin
          if PesqNeg.Count > 0 then
            begin
              if PesqNeg.IndexOf
                (complete(inttoStr(NEGOCIO.FieldbyName('COD').asInteger), 2)
                ) = -1 then
                begin
                  Next;
                  continue;
                end;
            end;
          objMudou := TObjMudou.Create;
          objMudou.bMark := GetBookmark;
          objMudou.mudou := false;
          nivel1 := tvArvore.Items.AddChildObject(nivel0,
            FieldbyName('DESCRICAO').Value, objMudou);
          SETORES.Filter := 'NEGOCIO = ' + NEGOCIO.FieldbyName('COD').asString;
          SETORES.Filtered := true;
          // DevolveQuery('SELECT * FROM SETORES WHERE (alltrim(dtos(fim)) = '''') AND NEGOCIO = '+NEGOCIO.FieldByName('COD').asString +
          // ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',SETORES);
          with SETORES do
            begin

              while not(Eof = true) and
                (FieldbyName('NEGOCIO').asInteger = NEGOCIO.FieldbyName('COD')
                .asInteger) do
                begin
                  if PesqSet.Count > 0 then
                    begin
                      if PesqSet.IndexOf(SETORES.FieldbyName('COD')
                        .asString) = -1 then
                        begin
                          Next;
                          continue;
                        end;
                    end;
                  // if not (FieldbyName('FIM').isNull) then
                  // begin
                  // next;
                  // continue;
                  // end;
                  tcod := FieldbyName('COD').Value;
                  objMudou := TObjMudou.Create;
                  objMudou.bMark := GetBookmark;
                  objMudou.mudou := false;
                  objMudou.velhopai :=
                    inttoStr(FieldbyName('NEGOCIO').asInteger);
                  objMudou.velhadata := FieldbyName('INICIO').asDAteTIme;
                  nivel2 := tvArvore.Items.AddChildObject(nivel1,
                    FieldbyName('DESCRI').Value, objMudou);
                  // GLEBAS := DevolveQuery('SELECT * FROM  GLEBAS WHERE SETOR = '''+tcod +''''+
                  // ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',GLEBAS);
                  GLEBAS.Filter := 'SETOR = ''' + tcod + '''';
                  GLEBAS.Filtered := true;

                  while not(GLEBAS.Eof) and
                    (GLEBAS.FieldbyName('SETOR').asString = tcod) do
                    begin
                      if PesqGle.Count > 0 then
                        begin
                          if PesqGle.IndexOf(GLEBAS.FieldbyName('COD')
                            .asString) = -1 then
                            begin
                              GLEBAS.Next;
                              continue;
                            end;
                        end;
                      if (GLEBAS.FieldbyName('FIM').asDAteTIme <
                        strtodate('01/01/1900')) then
                        begin
                          objMudou := TObjMudou.Create;
                          objMudou.bMark := GLEBAS.GetBookmark;
                          objMudou.mudou := false;
                          objMudou.velhopai := tcod;
                          objMudou.velhadata := GLEBAS.FieldbyName('INICIO')
                            .asDAteTIme;
                          nivel3 := tvArvore.Items.AddChildObject(nivel2,
                            GLEBAS.FieldbyName('DESCRI').asString, objMudou);
                          nivel3.ImageIndex := -1;
                          nivel3.SelectedIndex := -1;
                        end;
                      GLEBAS.Next;
                    end;
                  GLEBAS.Filtered := false;
                  SETORES.Next;
                end;
            end;
          Next;
        end;
      SETORES.Filtered := false;

    end;

  tvArvore.visible := true;
  // beDesc.Visible := true;
  Screen.Cursor := velhoCursor;
  recomece := false;

end;

procedure TfrmArvoreSetores.PreenchaFiltrosArvore(oPesquisa: TPesquisa);
  function CamposSeparados(tsubvalor: string): TStrings;
  var
    ind, i: integer;
  begin
    result := TStringList.Create;
    ind := pos('/', tsubvalor);
    while (ind <> 0) do
      begin
        result.Add(copy(tsubvalor, 1, (ind - 1)));
        delete(tsubvalor, 1, ind);
        ind := pos('/', tsubvalor);
      end;
    if tsubvalor <> '' then
      result.Add(tsubvalor);

  end;

var
  i, j: integer;
  Campos: TStrings;
  tcampo: string;
begin
  with oPesquisa.Pagina['Geral'] do
    begin
      for i := 0 to NumLinhas - 1 do
        if Checked[i] and (variavel[i, 0] <> '') then
          begin
            if Campo[i] = 'NEGOCIO' then
              begin
                Campos := CamposSeparados(variavel[i, 0]);
                PesqNeg.Clear;
                for j := 0 to Campos.Count - 1 do
                  begin
                    PesqNeg.Add(Campos[j]);
                  end;
              end;
            if Campo[i] = 'SETOR' then
              begin
                Campos := CamposSeparados(variavel[i, 0]);
                PesqSet.Clear;
                for j := 0 to Campos.Count - 1 do
                  begin
                    PesqSet.Add(Campos[j]);
                    tcampo := complete(inttoStr(NegocioAtual(Campos[j])), 2);
                    if PesqNeg.IndexOf(tcampo) = -1 then
                      begin
                        PesqNeg.Add(tcampo);
                      end;
                  end;
              end;
            if Campo[i] = 'CENTRO' then
              begin
                Campos := CamposSeparados(variavel[i, 0]);
                PesqGle.Clear;
                for j := 0 to Campos.Count - 1 do
                  begin
                    PesqGle.Add(Campos[j]);
                    tcampo := SetorAtual(Campos[j]);
                    if PesqSet.IndexOf(tcampo) = -1 then
                      begin
                        PesqSet.Add(tcampo);
                        tcampo := complete(inttoStr(NegocioAtual(tcampo)), 2);
                        if PesqNeg.IndexOf(tcampo) = -1 then
                          begin
                            PesqNeg.Add(tcampo);
                          end;
                      end;
                  end;
              end;
            if Campo[i] = 'QUADRA' then
              begin
                Campos := CamposSeparados(variavel[i, 0]);
                PesqQua.Clear;
                for j := 0 to Campos.Count - 1 do
                  begin
                    PesqQua.Add(Campos[j]);
                    tcampo := funcoes_server.Gleba_pela_Data(Campos[j],
                      dtData1.date);
                    // GlebaAtual(dmTRab,Campos[j],dtData1.Date);
                    if PesqGle.IndexOf(tcampo) = -1 then
                      begin
                        PesqGle.Add(tcampo);
                        tcampo := SetorAtual(tcampo);
                        if PesqSet.IndexOf(tcampo) = -1 then
                          begin
                            PesqSet.Add(tcampo);
                            tcampo := complete
                              (inttoStr(NegocioAtual(tcampo)), 2);
                            if PesqNeg.IndexOf(tcampo) = -1 then
                              begin
                                PesqNeg.Add(tcampo);
                              end;
                          end;
                      end;
                  end;
              end;

          end;
    end;

end;

procedure TfrmArvoreSetores.dbeDescChange(Sender: TObject);
begin
  { if tvArvore.Selected <> nil then
    if tvArvore.Selected.Text <> TDBEdit(Sender).text then
    tvArvore.Selected.Text := TDBEdit(Sender).text; }

end;

procedure TfrmArvoreSetores.Montegrids;
begin
  with oQuadras do
    begin
      Campos.AddvALORES('QUA', 'Quadra', 4, false, 0);
      Campos.AddvALORES('DESCRI', 'Descrição', 25, false, 0);
    end;

end;

procedure TfrmArvoreSetores.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin

  Action := CaFree;
end;

procedure TfrmArvoreSetores.tvArvoreMouseDown(Sender: TObject;
  Button: TMouseButton; Shift: TShiftState; X, Y: integer);

var
  ClientPoint, ScreenPoint: TPoint;
begin
  with Sender as TTreeView do
    begin
      if Button = mbRight then
        begin
          if Selected.Data <> nil then
            begin
              PopupMenu1.Items[0].Enabled := true;
              PopupMenu1.Items[1].Enabled := true;
              if Selected.level > 2 then
                Nivelinferior1.Enabled := false
              else
                Nivelinferior1.Enabled := true;
            end
          else
            begin
              PopupMenu1.Items[0].Enabled := true;
              PopupMenu1.Items[1].Enabled := true;
            end;
          ClientPoint.X := X;
          ClientPoint.Y := Y;
          ScreenPoint := ClientToScreen(ClientPoint);
          PopupMenu1.Popup(ScreenPoint.X, ScreenPoint.Y);
        end;
    end;
end;

procedure TfrmArvoreSetores.Delete1Click(Sender: TObject);
var
  ant: TTreeNode;
  oNivel: TObjNivel;
begin
  if (tvArvore.Selected.Data <> nil) then
    // and (PMeuReg(tvProgramas.Selected.Data)^.Arq = 23) then
    with tvArvore.Selected do
      begin
        oNivel := ListTable[level];
        oNivel.otable.GotoBookMark(TObjMudou(Data).bMark);
        if HasChildren then
          begin
            ShowMessage('Deletar Sub_Items Antes');
            exit;
            // tvProgramas.Selected.DeleteChildren;
          end
        else
          begin
            if level = 3 then
              begin
                oQuadras.otable.AfterScroll := nil;

                FiltroQuadras(oNivel.otable.FieldbyName(oNivel.tcod).asString);
                if oQuadras.otable.RecordCount > 0 then
                  begin
                    ShowMessage('Deletar as Quadras Antes');
                    exit;
                  end;
              end;
          end;
        ant := GetPrev;
        oNivel.otable.delete;
        if ant = nil then
          ant := GetNext;
        delete;
        if ant <> nil then
          ant.Selected := true;
      end;
end;

procedure TfrmArvoreSetores.tvArvoreChange(Sender: TObject; Node: TTreeNode);
var
  oNivel: TObjNivel;
  nivel0, nivel1, nivel2: TTreeNode;
  objEdite: TObjEdite;
  ListaHist: TStrings;
  i: integer;
begin
  with Sender as TTreeView do
    begin
      if tvArvore.Selected.HasChildren then
        begin
          DBGQuadras.visible := false;

        end;
      if (Node.Data <> nil) then
        with tvArvore.Selected do
          begin
            if level = 0 then
              exit;
            oNivel := ListTable[level];
            oNivel.otable.Filtered := false;
            oNivel.otable.GotoBookMark(TObjMudou(Data).bMark);
          end
      else
        begin
          dsGeral := nil;
          EditeGeral := nil;
          exit;
        end;

      try

        with workEdite do
          Clear;
        // with EditeHist do  Clear;

        AtualizeTvEdita(oNivel);

        with workEdite do
          begin
            Add('');
            OEdite[Count - 1, 0] := oNivel.wcCod; // objEdite.PwinControl;

            with OEdite[Count - 1, 0] as TDBEdit do
              begin
                DataSource := nil;
                DataField := oNivel.otable.FindField(oNivel.tcod).FieldName;
                // objEdite.pfield.FieldName;
                DataSource := oNivel.DataSource;
                width := 6 * (Field.DataSize + 2); // objEdite.tam;
                Cabecalho[Count - 1, 0] := Field.FieldName;
                // objEdite.pfield.FieldName;
                CharCase := ecuppercase;
              end;
          end;

        with workEdite do
          begin
            Add('');
            OEdite[Count - 1, 0] := oNivel.wcDesc; // objEdite.PwinControl;

            with OEdite[Count - 1, 0] as TDBEdit do
              begin
                DataSource := nil;
                DataField := oNivel.otable.FindField(oNivel.tdesc).FieldName;
                // objEdite.pfield.FieldName;
                DataSource := oNivel.DataSource;
                width := 6 * (Field.DataSize + 2);
                Cabecalho[Count - 1, 0] := Field.FieldName;
                // objEdite.pfield.FieldName;
                CharCase := ecuppercase;
              end;
          end;

        with workEdite do
          begin
            Add('');
            OEdite[Count - 1, 0] := oNivel.wcTipo; // objEdite.PwinControl;

            with OEdite[Count - 1, 0] as TDBComboBox do
              begin
                DataSource := nil;
                DataField := oNivel.otable.FindField(oNivel.tTipo).FieldName;
                // objEdite.pfield.FieldName;
                DataSource := oNivel.DataSource;
                Cabecalho[Count - 1, 0] := Field.FieldName;
                // objEdite.pfield.FieldName;
                CharCase := ecuppercase;
              end;
          end;

        workEdite.ArmeEdicao;
        workEdite.Top := PnEditar.Top + PnEditar.Height;
        workEdite.Left := PnEditar.Left + 12;
        workEdite.EPanel.Ds := oNivel.DataSource;

        EditeGeral := workEdite;
        dsGeral := oNivel.DataSource;

        with tvArvore.Selected do
          begin
            if level = (ListTable.Count - 2) then
              begin
                oQuadras.otable.AfterScroll := nil;

                FiltroQuadras(oNivel.otable.FieldbyName(oNivel.tcod).asString);
                DBGQuadras.visible := true;
                DBGQuadras.Refresh;
              end;
          end;

      except
        raise;
      end

    end;

end;

procedure TfrmArvoreSetores.tblQuadraBeforePost(DataSet: TDataSet);
var
  oNivel: TObjNivel;
  objMudou: TObjMudou;
  pai_atual, tavo: string;
  tliteral: string;
begin
  if (tvArvore.Selected = nil) or (tvArvore.Selected.Data = nil) then
    begin
      DataSet.cancel;
      exit;
    end;

  with tvArvore.Selected do
    begin
      oNivel := TObjNivel(ListTable[level]);
      objMudou := TObjMudou(Data);
      with oNivel do
        begin
          // oTable.GotoBookmark(objMudou.bMark);
          pai_atual := otable.FieldbyName(tcod).asString;
        end;
      tavo := TObjMudou(Data).velhopai;
    end;

  if DataSet.State in [dsEdit] then
    tliteral := 'Confirma Edição?'
  else
    tliteral := 'Confirma Inclusão?';

  if not(MessageDlg(tliteral, mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
    begin
      DataSet.cancel;
      Abort;
    end;

  if (DataSet.State in [dsEdit]) and
    ((uppercase((DataSet as TAdoDataSet).Name) = 'NEGOCIO') or
    (uppercase((DataSet as TAdoDataSet).Name) = 'SETORES') or
    (uppercase((DataSet as TAdoDataSet).Name) = 'GLEBAS')) then
    begin
      AtualizeArvoreMestre;
      AtualizeArvore;
    end
  else if (uppercase((DataSet as TAdoDataSet).Name) = 'QUADRAS') then
    begin
      if (DataSet.State in [dsinsert]) then
        begin
          // BeforePostGereMax_Id(DataSet);
          with DataSet as TAdoDataSet do
            begin
              FieldbyName('INICIO').asDAteTIme := dtData1.date;
              FieldbyName('GLEBA').asString := pai_atual;
              FieldbyName('SETOR').asString :=
                Setor_Pela_Data(FieldbyName('GLEBA').asString,
                FieldbyName('INICIO').asDAteTIme);
              // SetorAtualData(fieldbyName('GLEBA').asString,
              // fieldbyName('INICIO').asDAteTime);
            end;
        end;
    end;

  GraveRegistro(DataSet, dmadofinan.PATH_CAMPO, (DataSet as TAdoDataSet).Name);

end;

procedure TfrmArvoreSetores.tblQuadraBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    begin
      DataSet.cancel;
      Abort;
    end;
  if (uppercase(DataSet.Name) = 'QUADRAS') then
    begin
      if DataSet.FieldbyName('FIM').asDAteTIme < strtodate('01/01/1990') then
        begin
          adoPlantio.Filter := 'QUA = ''' + DataSet.FieldbyName('QUA')
            .asString + '''';
          adoPlantio.Filtered := true;
          if adoPlantio.RecordCount > 0 then
            begin
              ShowMessage('Existe Link com PLantas! (delete-os antes) ');
              DataSet.cancel;
              Abort;
              exit;
            end;
        end;
    end;
  DeleteRegistro(DataSet, dmadofinan.PATH_CAMPO, (DataSet as TAdoDataSet).Name);
end;

procedure TfrmArvoreSetores.FiltroQuadras(tconta: string);
var

  i, j: integer;

  bMark: TBookMark;
begin

  with oQuadras do
    begin

      otable.DisableControls;
    end;

  if (tconta = null) then
    exit;

  // oQuadras.oTable := DevolveQuery('SELECT * FROM QUADRAS WHERE (GLEBA = '''+tconta+''') '+
  // ' ORDER BY QUA ', // AND ALLTRIM(DTOS(FIM)) = ''''
  // dmadofinan.PATH_CAMPO,'',oQuadras.oTable);
  oQuadras.otable.Sort := 'QUA';
  oQuadras.otable.Filter := '(GLEBA = ''' + tconta +
    ''') AND (FIM  < #01/01/1900#)';
  oQuadras.otable.Filtered := true;

  with oQuadras do
    begin
      otable.EnableControls;
    end;

end;

// function TfrmArvoreSetores.Pegparceria(tgleba:string;tdata:TDateTime):TStrings;

// end;

function TfrmArvoreSetores.PegPLantio(tsetor, tgleba, tqua: string): TStrings;
var
  ind, indvar: integer;
  objPlantio: TobjPlantio;
  oList: TStrings;
  strfiltro: string;
begin
  // retomar .... junho 2013

  result := TStringList.Create;
  if tsetor = '' then
    if tgleba = '' then
      tgleba := Gleba_pela_Data(tqua, dtData1.DateTime);
  strfiltro := '';
  if (tqua <> '') then
    strfiltro := 'QUA = ''' + tqua + ''''
  else if (tgleba <> '') then
    strfiltro := 'GLEBA = ''' + tgleba + ''''
  else if (tsetor <> '') then
    strfiltro := 'SETOR = ''' + tsetor + '''';

  if (strfiltro <> '') then
    begin
      adoPlantio.Filter := strfiltro;
      adoPlantio.Filtered := true;
      adoPlantio.First;
    end
  else
    adoPlantio.Filtered := false;

  adoPlantio.Sort := 'QUANT DESC';
  with adoPlantio do
    begin
      while not(Eof = true) // and
      // (fieldbyname('QUA').asString = dmTrab.tblQuadras.fieldbyName('QUA').asString)
        do
        begin
          if FieldbyName('CULTURA').isNull then
            begin
              Next;
              continue;
            end;
          ind := result.IndexOf(FieldbyName('CULTURA').asString);
          if ind = -1 then
            begin
              result.AddObject(FieldbyName('CULTURA').asString,
                TStringList.Create);
              ind := result.Count - 1;
            end;
          oList := TStringList((result as TStringList).Objects[ind]);
          indvar := oList.IndexOf(FieldbyName('VARIEDADE').asString);
          if indvar = -1 then
            begin
              objPlantio := TobjPlantio.Create;
              with objPlantio do
                begin
                  Quant := 0;
                  Novos := 0;
                  Maduros := 0;
                  NomeVariedade := VariedadeCulturaDesc(FieldbyName('VARIEDADE')
                    .asString, FieldbyName('CULTURA').asString);
                end;
              oList.AddObject(FieldbyName('VARIEDADE').asString, objPlantio);
              indvar := oList.IndexOf(FieldbyName('VARIEDADE').asString);
            end;
          with oList.Objects[indvar] as TobjPlantio do
            begin
              if FieldbyName('TipoMov').asString = 'E' then
                Quant := Quant + FieldbyName('QUANT').asFloat
              else if FieldbyName('TipoMov').asString = 'S' then
                Quant := Quant - FieldbyName('QUANT').asFloat;
            end;
          result.Objects[ind] := oList;
          Next;
        end;
      First;
    end;
end;

function TfrmArvoreSetores.NovoPegPLantio(tsetor, tgleba, tqua: string)
  : TStrings;
var
  ind, indvar: integer;
  objPlantio: TobjPlantio;
  oList: TStrings;
  strfiltro: string;
  variedade: integer;
begin
  // retomar .... junho 2013

  result := TStringList.Create;
  if tsetor = '' then
  begin
    if tgleba = '' then
       tgleba := Gleba_pela_Data(tqua, dtData1.DateTime);
    tsetor := SetorAtual(tgleba);
  end;

  if (tsetor = ' 9') then
  begin
    result :=  PegPLantio(tsetor,tgleba,tqua);
    exit;
  end;

  strfiltro := '';
  if (tqua <> '') then
    strfiltro := 'QUA = ''' + tqua + ''''
  else if (tgleba <> '') then
    strfiltro := 'GLEBA = ''' + tgleba + ''''
  else if (tsetor <> '') then
    strfiltro := 'SETOR = ''' + tsetor + '''';

  if (strfiltro <> '') then
    begin
      adoNovoPlantio.Filter := strfiltro;
      adoNovoPlantio.Filtered := true;
      adoNovoPlantio.First;
    end
  else
    adoNovoPlantio.Filtered := false;

  adoNovoPlantio.Sort := 'QUANT DESC';

  with adoNovoPlantio do
    begin
      while not(Eof = true) // and
      // (fieldbyname('QUA').asString = dmTrab.tblQuadras.fieldbyName('QUA').asString)
        do
        begin
          if FieldbyName('CULTURA').isNull then
            begin
              Next;
              continue;
            end;
          ind := result.IndexOf(FieldbyName('CULTURA').asString);
          if ind = -1 then
            begin
              result.AddObject(FieldbyName('CULTURA').asString,
                TStringList.Create);
              ind := result.Count - 1;
            end;
          oList := TStringList((result as TStringList).Objects[ind]);

          variedade := FieldbyName('VARIEDADE').asInteger;
          if (variedade = 0) then
            variedade := FieldbyName('CAVALO').asInteger;

          indvar := oList.IndexOf(inttoStr(variedade));
          if indvar = -1 then
            begin
              objPlantio := TobjPlantio.Create;
              with objPlantio do
                begin
                  Quant := 0;
                  Novos := 0;
                  Maduros := 0;
                  NomeVariedade := VariedadeCulturaDescNovo(inttoStr(variedade),
                    FieldbyName('CULTURA').asString);
                end;
              oList.AddObject(inttoStr(variedade), objPlantio);
              indvar := oList.IndexOf(inttoStr(variedade));
            end;
          with oList.Objects[indvar] as TobjPlantio do
            begin
              if FieldbyName('TipoMov').asString = 'E' then
                Quant := Quant + FieldbyName('QUANT').asFloat
              else if FieldbyName('TipoMov').asString = 'S' then
                Quant := Quant - FieldbyName('QUANT').asFloat;
            end;
          result.Objects[ind] := oList;
          Next;
        end;
      First;
    end;
end;

function TfrmArvoreSetores.PegPLano(tsetor, tgleba: string): TStrings;
var
  ind, indvar: integer;
  objplano: TobjPlano;
  oList: TStrings;
  strfiltro: string;
begin
  // retomar .... junho 2013
  result := TStringList.Create;
  if tsetor = '' then
    tsetor := SetorAtual(tgleba);
  strfiltro := '';
  if (tgleba <> '') then
    strfiltro := 'CENTRO = ''' + tgleba + ''''
  else if tsetor <> '' then
    strfiltro := 'SETOR = ''' + tsetor + '''';
  if (strfiltro <> '') then
    begin
      GerPlano.Filter := strfiltro;
      GerPlano.Filtered := true;
    end
  else
    GerPlano.Filtered := false;

  with GerPlano do
    begin
      // if not active then active := true;
      if Eof and bof then
        exit;
      if tgleba <> '' then
        begin
          while not(Eof = true) and (FieldbyName('CENTRO').asString = tgleba) do
            begin
              if FieldbyName('NUMMOD').isNull then
                begin
                  Next;
                  continue;
                end;
              ind := result.IndexOf(FieldbyName('NUMMOD').asString);
              if ind = -1 then
                begin
                  result.AddObject(FieldbyName('NUMMOD').asString,
                    TStringList.Create);
                  ind := result.Count - 1;
                end;
              oList := TStringList((result as TStringList).Objects[ind]);
              indvar := oList.IndexOf(FieldbyName('CODSER').asString);
              if indvar = -1 then
                begin
                  objplano := TobjPlano.Create;
                  with objplano do
                    begin
                      Descricao := ServicoDesc(FieldbyName('CODSER').asString);
                      Unid := ServicoUnid(FieldbyName('CODSER').asString);
                    end;
                  oList.AddObject(FieldbyName('CODSER').asString, objplano);
                  result.Objects[ind] := oList;
                end;
              Next;
            end;
        end
      else
        begin
          while not(Eof = true) do
            begin
              if FieldbyName('NUMMOD').isNull then
                begin
                  Next;
                  continue;
                end;
              ind := result.IndexOf(FieldbyName('NUMMOD').asString);
              if ind = -1 then
                begin
                  result.AddObject(FieldbyName('NUMMOD').asString,
                    TStringList.Create);
                  ind := result.Count - 1;
                end;
              oList := TStringList((result as TStringList).Objects[ind]);
              indvar := oList.IndexOf(FieldbyName('CENTRO').asString);
              if indvar = -1 then
                begin
                  objplano := TobjPlano.Create;
                  with objplano do
                    begin
                      Descricao := FieldbyName('CENTRO').asString;
                      Unid := '';
                    end;
                  oList.AddObject(FieldbyName('CENTRO').asString, objplano);
                  result.Objects[ind] := oList;
                end;
              Next;
            end;
        end;
      First;
    end;
end;

function TfrmArvoreSetores.PegArea(tsetor, tgleba, tqua: string): TObjArea;
var
  ind, indvar: integer;
  strfiltro: string;
begin
  // retomar .... junho 2013
  result := TObjArea.Create;
  with result do
    begin
      Ha := 0;
      Air := 0;
      Cent := 0;
    end;
  if tsetor = '' then
    if tgleba = '' then
      tgleba := Gleba_pela_Data(tqua, dtData1.DateTime);

  if tsetor = '' then
    if tgleba = '' then
      tgleba := Gleba_pela_Data(tqua, dtData1.DateTime);
  strfiltro := '';
  if (tqua <> '') then
    strfiltro := 'QUA = ''' + tqua + ''''
  else if (tgleba <> '') then
    strfiltro := 'GLEBA = ''' + tgleba + ''''
  else if (tsetor <> '') then
    strfiltro := 'SETOR = ''' + tsetor + '''';

  if (strfiltro <> '') then
    begin
      Areas.Filter := strfiltro;
      Areas.Filtered := true;
    end
  else
    Areas.Filtered := false;

  with Areas do
    begin
      while not Eof do
        begin
          with result do
            begin
              Ha := Ha + FieldbyName('HA').asFloat;
              Air := Air + FieldbyName('AIR').asFloat;
              Cent := Cent + FieldbyName('CENT').asFloat;
              if Cent > 99 then
                begin
                  Air := Air + int(Cent / 100);
                  Cent := (trunc(Cent) mod 100);
                end;
              if Air > 99 then
                begin
                  Ha := Ha + int(Air / 100);
                  Air := (trunc(Air) mod 100);
                end;
            end;
          Next;
        end;
      First;
    end;
end;

procedure TfrmArvoreSetores.AtualizeArvore;
var
  node0, node1: TTreeNode;
  i: integer;
  objEdite: TObjEdite;
  DSource: TDataSource;
begin
  if tvEdita.Selected = nil then
    exit;
  node0 := tvEdita.Selected;
  while node0.Parent <> nil do
    begin
      node0 := node0.Parent;
    end;
  if (node0 <> nil) and (node0.Data <> nil) and
    (TObject(node0.Data).ClassName = 'TDataSource') then
    begin
      DSource := TDataSource(node0.Data);
      if DSource.Name = 'DsQuadras' then
        exit;
      node1 := node0.getFirstChild;
      while node1 <> nil do
        begin
          if (node1.Data <> nil) then

            if TObjEdite(node1.Data).pfield.FieldName <> 'CLASS' then
              node1.Text := TObjEdite(node1.Data).pfield.FieldName + ':' +
                TObjEdite(node1.Data).pfield.Text
            else
              node1.Text := TObjEdite(node1.Data).pfield.Text;
          node1 := node1.GetNextSibling;
        end;

    end;

end;

procedure TfrmArvoreSetores.AtualizeArvoreMestre;
var
  oNivel: TObjNivel;
  node0: TTreeNode;
begin
  if tvArvore.Selected = nil then
    exit;
  node0 := tvArvore.Selected;
  if (node0 <> nil) and (node0.Data <> nil) then
    begin
      oNivel := TObjNivel(ListTable[node0.level]);
      node0.Text := oNivel.otable.FieldbyName(oNivel.tdesc).asString;
    end;
end;

procedure TfrmArvoreSetores.tvArvoreEndDrag(Sender, Target: TObject;
  X, Y: integer);
var
  Destino: TTreeNode;
  HT: THitTests;

begin
  if Target = nil then
    exit;

end;

// Drag -> Para Valer o dragmode tem que estar em [dmAutomatic]
// O dragover tem que aceitar o drag
procedure TfrmArvoreSetores.tvArvoreDragDrop(Sender, Source: TObject;
  X, Y: integer);
var
  AnItem: TTreeNode;
  AttachMode: TNodeAttachMode;
  HT: THitTests;
begin
  if tvArvore.Selected = nil then
    exit;
  HT := tvArvore.GetHitTestInfoAt(X, Y);
  AnItem := tvArvore.GetNodeAt(X, Y);
  if (Mudanca_de_Pertinencia(tvArvore, AnItem) = false) then
    begin
      exit;
    end;

  if (HT - [htOnItem, htonIcon] <> HT) then
    begin
      if (htOnItem in HT) or (htonIcon in HT) then
        AttachMode := naAddChild;
      tvArvore.Selected.MoveTo(AnItem, AttachMode);
    end;

end;

procedure TfrmArvoreSetores.tvArvoreDragOver(Sender, Source: TObject;
  X, Y: integer; State: TDragState; var Accept: Boolean);
var
  HT: THitTests;
  Destino: TTreeNode;
  oNivel: TObjNivel;
  objMudou: TObjMudou;
  tnovopai: string;

begin

  Accept := false;
  HT := tvArvore.GetHitTestInfoAt(X, Y);
  if (HT - [htOnItem, htonIcon] <> HT) then
    begin
      if ((htOnItem in HT) or (htonIcon in HT)) then
        Destino := tvArvore.GetNodeAt(X, Y);
      if (Destino <> nil) then
        begin

          if (Destino.level + 1) = tvArvore.Selected.level then
            begin
              oNivel := TObjNivel(ListTable[Destino.level]);
              oNivel.otable.GotoBookMark(TObjMudou(Destino.Data).bMark);
              tnovopai := oNivel.otable.FieldbyName(oNivel.tcod).asString;
              oNivel := TObjNivel(ListTable[tvArvore.Selected.level]);
              with oNivel do
                begin
                  objMudou := TObjMudou(tvArvore.Selected.Data);
                  if objMudou.velhopai = tnovopai then
                    begin
                      Accept := false;
                    end
                  else
                    Accept := true;
                end
            end
          else
            Accept := false;
        end
      else
        Accept := false;
    end;
end;

function TfrmArvoreSetores.Mudanca_de_Pertinencia(Arvore: TTreeView;
  Destino: TTreeNode): Boolean;
var
  i: integer;
  tnode: TTreeNode;
  oNivel: TObjNivel;
  objMudou: TObjMudou;
  tnovopai, Descricao, codigo: string;
  tbeforepost: TDataSetNotifyEvent;
begin
  result := false;

  try

    if (Destino.level + 1) <> tvArvore.Selected.level then
      exit;

    oNivel := TObjNivel(ListTable[Destino.level]);
    oNivel.otable.GotoBookMark(TObjMudou(Destino.Data).bMark);
    tnovopai := oNivel.otable.FieldbyName(oNivel.tcod).asString;

    oNivel := TObjNivel(ListTable[tvArvore.Selected.level]);

    with oNivel do
      begin
        objMudou := TObjMudou(tvArvore.Selected.Data);
        if objMudou.velhopai = tnovopai then
          begin
            result := false;
            exit;
          end;
        if formatdatetime('yyyymm', objMudou.velhadata) >=
          formatdatetime('yyyymm', dtData1.date) then
          begin
            result := false;
            exit;
          end;

        if not(MessageDlg('Confirma ?', mtConfirmation, [mbYes, mbNo], 0)
          = mrYes) then
          exit;

        otable.GotoBookMark(objMudou.bMark);
        tbeforepost := otable.BeforePost;
        otable.BeforePost := nil;

        if formatdatetime('yyyymm', objMudou.velhadata)
          = formatdatetime('yyyymm', dtData1.date) then
          begin
            // s'o muda o pai -> permanece a mesma data
            otable.edit;
            otable.FieldbyName(tpai).asString := tnovopai;
            if not Assigned(otable.BeforePost) then
              begin
                GraveRegistro(otable, dmadofinan.PATH_CAMPO, otable.Name);

              end;
            otable.post;
          end
        else
          begin
            with otable do
              begin
                edit;
                FieldbyName('FIM').asDAteTIme := (dtData1.date - 1);
                Descricao := FieldbyName(tdesc).asString;
                codigo := FieldbyName(tcod).asString;
                if not Assigned(otable.BeforePost) then
                  begin
                    GraveRegistro(otable, dmadofinan.PATH_CAMPO, otable.Name);

                  end;
                post;
                append;
                FieldbyName(tcod).asString := codigo;
                FieldbyName(tdesc).asString := Descricao;
                FieldbyName('INICIO').asDAteTIme := dtData1.date;
                FieldbyName(tpai).asString := tnovopai;
                if not Assigned(otable.BeforePost) then
                  begin
                    GraveRegistro(otable, dmadofinan.PATH_CAMPO, otable.Name);

                  end;
                post;
              end;
          end;
        objMudou.bMark := otable.GetBookmark;
        objMudou.velhopai := tnovopai;
        objMudou.velhadata := dtData1.date;
        tvArvore.Selected.Data := objMudou;
        otable.BeforePost := tbeforepost;
      end;
    result := true;
  except
    result := false;
  end;
end;

procedure TfrmArvoreSetores.NEGOCIOocioClassSetText(Sender: TField;
  const Text: String);
begin
  if DBCBClass_Neg.Items.IndexOf(Text) <> -1 then
    (Sender as TFMTBCDField).Value :=
      strtoint(TObjDoc(DBCBClass_Neg.Items.Objects
      [DBCBClass_Neg.Items.IndexOf(Text)]).tdoc)
  else
    (Sender as TFMTBCDField).Value := 0;

end;

procedure TfrmArvoreSetores.NEGOCIOocioClassGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: integer;
begin
  Text := '';
  for i := 0 to DBCBClass_Neg.Items.Count - 1 do
    begin
      if (Sender as TBCDField).Value = strtofloat
        (TObjDoc(DBCBClass_Neg.Items.Objects[i]).tdoc) then
        begin
          Text := DBCBClass_Neg.Items[i];
          break;
        end;
    end;
end;

procedure TfrmArvoreSetores.DataSetInsert1Execute(Sender: TObject);
begin
  if EditeGeral <> nil then
    begin
      EditeGeral.Inserte;
      dsGeral.DataSet.Insert;
    end;

end;

procedure TfrmArvoreSetores.DataSetInsert1Update(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) and
    (uppercase((dsGeral.DataSet as TAdoDataSet).Name) = 'QUADRAS') then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and
      dsGeral.DataSet.CanModify
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmArvoreSetores.DataSetEdit1Execute(Sender: TObject);
begin
  if EditeGeral <> nil then
    begin
      EditeGeral.Edite;
      dsGeral.DataSet.edit;
    end;

end;

procedure TfrmArvoreSetores.DataSetDelete1Execute(Sender: TObject);
begin
  dsGeral.DataSet.delete;
end;

procedure TfrmArvoreSetores.DataSetDelete1Update(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) and
    (uppercase((dsGeral.DataSet as TAdoDataSet).Name) = 'QUADRAS') then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and
      dsGeral.DataSet.CanModify and
      not(dsGeral.DataSet.bof and dsGeral.DataSet.Eof)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvoreSetores.DataSetPost1Execute(Sender: TObject);
begin

  if dsGeral.DataSet.State in [dsinsert, dsEdit] then
    try
      if not Assigned(dsGeral.DataSet.BeforePost) then
        begin
          GraveRegistro(dsGeral.DataSet, dmadofinan.PATH_TRABALHO,
            dsGeral.DataSet.Name);

        end;
      dsGeral.DataSet.post;
    except
      dsGeral.DataSet.cancel;
    end
  else
    dsGeral.DataSet.cancel;

end;

procedure TfrmArvoreSetores.DataSetPost1Update(Sender: TObject);
begin
  if (EditeGeral <> nil) and (dsGeral <> nil) and (dsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and
      dsGeral.DataSet.CanModify and (dsGeral.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmArvoreSetores.DataSetCancel1Execute(Sender: TObject);
begin
  dsGeral.DataSet.cancel;
end;

procedure TfrmArvoreSetores.DataSetCancel1Update(Sender: TObject);
begin
  if (dsGeral <> nil) and (EditeGeral <> nil) and (dsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and
      dsGeral.DataSet.CanModify and (dsGeral.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvoreSetores.tbaplicarUpdate(Sender: TObject);
begin
  (Sender as TAction).Enabled := false;
end;

procedure TfrmArvoreSetores.DataSetEdit1Update(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and
      dsGeral.DataSet.CanModify
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmArvoreSetores.SairUpdate(Sender: TObject);
begin
  if (dsGeral = nil) then
    (Sender as TAction).Enabled := true
  else
    begin
      if (((dsGeral.DataSet) <> nil) and
        (not(dsGeral.DataSet.State in [dsBrowse]))) then
        (Sender as TAction).Enabled := false
      else
        (Sender as TAction).Enabled := true;
    end;

end;

procedure TfrmArvoreSetores.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmArvoreSetores.tvArvoreEnter(Sender: TObject);
var
  oNivel: TObjNivel;
begin

  with Sender as TTreeView do
    begin

      if tvArvore.Selected = nil then
        begin
          tvEdita.Items.Clear;
          dsGeral := nil;
          EditeGeral := nil;
          exit;

        end
      else
        begin

          with tvArvore.Selected do
            begin

              if level = 0 then
                exit;
              oNivel := ListTable[level];
              oNivel.otable.GotoBookMark(TObjMudou(Data).bMark);
              AtualizeTvEdita(oNivel);
            end;

          EditeGeral := workEdite;
          dsGeral := oNivel.DataSource;
        end;

    end;
end;

procedure TfrmArvoreSetores.tsQuadrasEnter(Sender: TObject);
begin
  dsGeral := dsQuadras;
  EditeGeral := EditeQuadras;
  //
  oQuadras.otable.AfterScroll := tblQuaAfterScroll;
end;

// function AtualizeTvEdita_Excel(oNivel: TObjNivel):TJSonArray;
procedure TfrmArvoreSetores.AtualizeTvEdita(oNivel: TObjNivel);
var
  // oNivel : TObjNivel;
  nivel0, nivel1, nivel1Plano, nivel2, nivel3, NivelHist, NivelHist2, NivelCult,
    NivelPlano, nivelcampo: TTreeNode;
  objEdite: TObjEdite;
  ListaHist, ListaVar: TStrings;
  i, j: integer;
  tlinha, tcampo,tnumero: string;
  tot: double;
  lbtexto: TLabel;
  objArea: TObjArea;

begin
  if (oNivel.level = 0) then
    exit;
  lbtexto := TLabel.Create(self);

  lbtexto.visible := false;

  lbtexto.AutoSize := true;

  tvEdita.Items.Clear;
  nivel0 := tvEdita.Items.AddObject(nil, 'Display', oNivel.DataSource);
  nivel0.Expand(false);

  if Ckdados.Checked then
    begin
      nivelcampo := tvEdita.Items.AddChild(nivel0, 'Campos');
      // ObjEdite.pfield.text,nil);
      nivel1 := tvEdita.Items.AddChildObject(nivelcampo,
        oNivel.tcod + ':' + oNivel.otable.FieldbyName(oNivel.tcod)
        .asString, nil);
      nivel1 := tvEdita.Items.AddChildObject(nivelcampo,
        oNivel.tdesc + ':' + oNivel.otable.FieldbyName(oNivel.tdesc)
        .asString, nil);
      if (oNivel.level <> 4) then
        nivel1 := tvEdita.Items.AddChildObject(nivelcampo,
          oNivel.otable.FindField(oNivel.tTipo).Text, nil);
      // ObjEdite.pfield.text,nil);
    end;
  if ((oNivel.level = 2) or (oNivel.level = 3) or (oNivel.level = 4)) and
    CkHist.Checked then
    begin
      NivelHist := tvEdita.Items.AddChild(nivel0, 'Historico Mudanças');
      // ObjEdite.pfield.text,nil);
      ListaHist := PegListaHist(oNivel);
      for i := 0 to ListaHist.Count - 1 do
        begin
          NivelHist2 := tvEdita.Items.AddChildObject(NivelHist,
            ListaHist.Strings[i], ListaHist.Objects[i]);
          // ObjEdite.pfield.text,nil);
        end;
      NivelHist.Collapse(false);

      ListaHist.Free;
    end;
  if (oNivel.level = 3) and ckParceria.Checked then
    begin
      ListaHist := DadosParceiro(oNivel.otable.FieldbyName(oNivel.tcod)
        .asString, '', dtData1.date);
      if ListaHist.Count > 0 then
        begin
          tlinha := '';
          for i := 0 to ListaHist.Count - 1 do
            begin
              tlinha := tlinha + ListaHist.Strings[i] + '  ';
            end;
          nivel1 := tvEdita.Items.AddChild(nivel0, 'Parceiro Agrícola:' +
            tlinha); // ObjEdite.pfield.text,nil);
          { tlinha := '';
            for i := 0 to ListaHist.Count - 1 do
            begin
            tlinha := tlinha + ListaHist.Strings[i] + '  ';
            end;
            Nivel2 := tvEdita.Items.AddChildObject(Nivel1,
            tlinha,nil); }
        end;

      ListaHist.Free;

    end;
  if ((oNivel.level = 2) or (oNivel.level = 3) or (oNivel.level = 4)) then
    begin
      objArea := nil;
      ListaHist := nil;
      if oNivel.level = 3 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio('', oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '');
          if CkArea.Checked then
            objArea := PegArea('', oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '');
        end
      else if oNivel.level = 2 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio(oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '', '');
          if CkArea.Checked then
            objArea := PegArea(oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '', '');
        end
      else if oNivel.level = 4 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio('', '',
              oNivel.otable.FieldbyName(oNivel.tcod).asString);
          if CkArea.Checked then
            objArea := PegArea('', '', oNivel.otable.FieldbyName(oNivel.tcod)
              .asString);
        end;
      if CkArea.Checked and (objArea <> nil) and
        ((objArea.Ha <> 0) or (objArea.Air <> 0) or (objArea.Cent <> 0)) then
        nivel1 := tvEdita.Items.AddChild(nivel0,
          'Area(ha):' + complete(floattostrf(objArea.Ha, ffnumber, 6, 0), 6) +
          ':' + ConvertaStrZero(floattostrf(objArea.Air, ffnumber, 2, 0), 2) +
          ':' + ConvertaStrZero(floattostrf(objArea.Cent, ffnumber, 2, 0), 2));

      if CkProd.Checked and (ListaHist.Count > 0) then
        begin
          nivel1 := tvEdita.Items.AddChild(nivel0, 'Plantio');
          // ObjEdite.pfield.text,nil);
          for i := 0 to ListaHist.Count - 1 do
            begin
              tot := 0;
              NivelCult := tvEdita.Items.AddChildObject(nivel1,
                CulturaDesc(ListaHist.Strings[i]), nil);
              // ObjEdite.pfield.text,nil);
              ListaVar := TStringList(ListaHist.Objects[i]);
              for j := 0 to ListaVar.Count - 1 do
                begin
                  if TobjPlantio(ListaVar.Objects[j]).Quant <> 0 then
                    begin

                      lbtexto.Alignment := taLeftJustify;
                      lbtexto.caption :=
                        trim(TobjPlantio(ListaVar.Objects[j]).NomeVariedade);

                      while lbtexto.width < 120 do
                        lbtexto.caption := lbtexto.caption + ' ';

                      tlinha := lbtexto.caption;

                      lbtexto.Alignment := taRightJustify;
                      lbtexto.caption :=
                        complete(floattostrf(TobjPlantio(ListaVar.Objects[j])
                        .Quant, ffnumber, 7, 0), 8);
                      while lbtexto.width < 42 do
                         lbtexto.caption := ' ' + lbtexto.caption;



                      tlinha := tlinha + lbtexto.caption;

                      nivel3 := tvEdita.Items.AddChildObject(NivelCult,
                        tlinha, nil);
                      tot := tot + TobjPlantio(ListaVar.Objects[j]).Quant;
                    end;

                end;
              if tot <> 0 then
                begin
                  lbtexto.Alignment := taLeftJustify;
                  lbtexto.caption := trim(NivelCult.Text);
                  while lbtexto.width < 120 do
                    lbtexto.caption := lbtexto.caption + ' ';

                  tlinha := lbtexto.caption;
                  lbtexto.caption :=
                    complete(trim(floattostrf(tot, ffnumber, 7, 0)), 7);
                  while lbtexto.width < 42 do
                    lbtexto.caption := ' ' + lbtexto.caption;
                  lbtexto.Alignment := taRightJustify;
                  tlinha := tlinha + lbtexto.caption;
                  NivelCult.Text := tlinha;
                end;

            end;
          for i := 0 to ListaHist.Count - 1 do
            begin
              ListaVar := TStringList(ListaHist.Objects[i]);
              for j := 0 to ListaVar.Count - 1 do
                if ListaVar.Objects[j] <> nil then
                  TobjPlantio(ListaVar.Objects[j]).Free;
              ListaVar.Free;
            end;
          ListaHist.Free;
          nivel1.Collapse(true);//true
        end;
    end;
  if CkPlano.visible and ((oNivel.level = 2) or (oNivel.level = 3)) and CkPlano.Checked
  then
    begin
      if oNivel.level = 2 then
        ListaHist := PegPLano(oNivel.otable.FieldbyName(oNivel.tcod)
          .asString, '')
      else
        ListaHist := PegPLano('', oNivel.otable.FieldbyName(oNivel.tcod)
          .asString);
      if ListaHist.Count > 0 then
        begin
          nivel1Plano := tvEdita.Items.AddChild(nivel0, 'Plano Gerencial');
          // ObjEdite.pfield.text,nil);

          for i := 0 to ListaHist.Count - 1 do
            begin
              tlinha := trim(CulturaDesc(ModeloCultura(ListaHist.Strings[i])));
              tcampo := trim(ModeloNatureza(ListaHist.Strings[i]));
              if (tcampo <> '') and (tlinha <> '') then
                tcampo := tcampo + ':' + tlinha
              else if (tlinha <> '') then
                tcampo := tlinha;
              tlinha := trim(ModeloDesc(ListaHist.Strings[i]));
              tlinha := tlinha + ' (' + tcampo + ')';
              NivelPlano := tvEdita.Items.AddChildObject(nivel1Plano,
                tlinha, nil);
              if (oNivel.level = 2) then
                NivelPlano.Expand(false);
              ListaVar := TStringList(ListaHist.Objects[i]);
              for j := 0 to ListaVar.Count - 1 do
                begin
                  lbtexto.Alignment := taLeftJustify;
                  lbtexto.caption :=
                    trim(TobjPlano(ListaVar.Objects[j]).Descricao);
                  while lbtexto.width < 220 do
                    lbtexto.caption := lbtexto.caption + ' ';
                  tlinha := lbtexto.caption;
                  lbtexto.caption := TobjPlano(ListaVar.Objects[j]).Unid;
                  tlinha := tlinha + lbtexto.caption;
                  nivel3 := tvEdita.Items.AddChildObject(NivelPlano,
                    tlinha, nil);
                end;
              if (oNivel.level = 2) then
                NivelPlano.Expanded := false
              else
                NivelPlano.Expanded := true;
            end;
          nivel1Plano.Expanded := true;
        end;
      for i := 0 to ListaHist.Count - 1 do
        begin
          ListaVar := TStringList(ListaHist.Objects[i]);
          for j := 0 to ListaVar.Count - 1 do
            if ListaVar.Objects[j] <> nil then
              TobjPlano(ListaVar.Objects[j]).Free;
          ListaVar.Free;
        end;
      ListaHist.Free;
      { if Nivel1 <> nil then
        Nivel1.Expand(true); }
    end;

  nivel0.Expanded := true;
  if NivelHist <> nil then
    NivelHist.Collapse(true);

  { if (NivelPlano <> nil) and (oNivel.Level = 2) then
    Nivelplano.Collapse(true); }
  if NivelCult <> nil then
  begin
    nivel1.Expanded := true;
    //NivelCult.Collapse();
    NivelCult.Expanded := true;

  end;
  lbtexto.Free;
  tvedita.Select(nivel0);  // posiciona no display
end;

procedure TfrmArvoreSetores.Valide_Cod(Sender: TField);
  function EmissorExiste(tcampo: string): Boolean;
  var
    { BMark : TBookMark;
      tindexName : string;
      tativo : boolean; }
    arrayjson: TJSonArray;

  begin
    result := false;

    arrayjson := GenericoPesquisaCampo('Select QUA FROM QUADRAS WHERE QUA = '''
      + tcampo + '''', dmadofinan.PATH_TRABALHO);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin
  with Sender as TStringField do
    begin
      if Value = '' then
        begin
          // raise;;// EInvalidOp.CreateFmt('Codigo é necessário',[]);
          exit;
        end;

      if (DataSet.State in [dsinsert, dsEdit]) and (EmissorExiste(Value) = true)
      then
        begin
          raise EInvalidOp.CreateFmt('Codigo já Existe', []);
        end;
    end;

end;

procedure TfrmArvoreSetores.Valide_CodGeral(Sender: TField);
  function EmissorExiste(tcampo: string; otable: TAdoDataSet): Boolean;
  var
    arrayjson: TJSonArray;
  begin

    if copy(uppercase(otable.Name), 1, 4) = 'NEGO' then
      begin
        arrayjson := GenericoPesquisaCampo
          ('Select COD FROM NEGOCIO WHERE COD = ' + tcampo,
          dmadofinan.PATH_TRABALHO);
        if (arrayjson.Size = 0) then
          result := false
        else
          result := true;
      end
    else if copy(uppercase(otable.Name), 1, 4) = 'SETO' then
      begin
        arrayjson := GenericoPesquisaCampo
          ('Select COD FROM SETORES WHERE COD = ''' + tcampo + '''',
          dmadofinan.PATH_TRABALHO);
        if (arrayjson.Size = 0) then
          result := false
        else
          result := true;
      end
    else if copy(uppercase(otable.Name), 1, 4) = 'GLEB' then
      begin
        arrayjson := GenericoPesquisaCampo
          ('Select COD FROM GLEBAS WHERE COD = ''' + tcampo + '''',
          dmadofinan.PATH_TRABALHO);
        if (arrayjson.Size = 0) then
          result := false
        else
          result := true;

      end
    else
      begin
        result := false;
      end;
  end;

begin

  with Sender as TField do
    begin
      if copy(uppercase((DataSet as TAdoDataSet).Name), 1, 4) = 'NEGO' then
        begin
          with Sender as TFMTBCDField do
            if (DataSet.State in [dsEdit]) and
              (EmissorExiste(inttoStr(integer(Value)), (DataSet as TAdoDataSet))
              = true) then
              begin
                raise EInvalidOp.CreateFmt('Codigo  já Existe', []);
              end;
        end
      else
        begin
          with Sender as TStringField do
            if (DataSet.State in [dsEdit]) and
              (EmissorExiste(Value, (DataSet as TAdoDataSet)) = true) then
              begin
                raise EInvalidOp.CreateFmt('Codigo  já Existe', []);
              end;
        end;

    end;
end;

procedure TfrmArvoreSetores.tblGeralNewRecord(DataSet: TDataSet);
  function PrimeiroaVagar(DataSet: TDataSet): integer;
  var
    pesqTable: TAdoDataSet;
    indexpesq: string;
    tant: integer;
    tarquivo: string;
  begin
    result := 0;
    with DataSet as TAdoDataSet do
      begin
        pesqTable := TAdoDataSet.Create(self);
        tarquivo := uppercase(Name);
        try
          pesqTable := DevolveQuery('SELECT COD FROM ' + tarquivo +
            ' ORDER BY COD', dmadofinan.PATH_CAMPO, '', pesqTable);
          with pesqTable do
            begin
              First;
              if (Eof AND bof) then
                result := 1
              else
                begin
                  result := 0;
                  tant := FieldbyName('COD').asInteger;
                  while not Eof and (result = 0) do
                    begin
                      if (tant + 1) < FieldbyName('COD').asInteger then
                        begin
                          result := tant + 1;
                          break;
                        end;
                      tant := FieldbyName('COD').asInteger;
                      Next;
                    end;
                end;
            end;
        finally
          pesqTable.Destroy;
        end;
      end;
  end;

  function Ultimo(DataSet: TDataSet): integer;
  var
    pesqTable: TAdoDataSet;
    indexpesq: string;
    limite: integer;
    tarquivo: string;
  begin
    result := 0;
    with DataSet as TAdoDataSet do
      begin
        pesqTable := TAdoDataSet.Create(self);
        tarquivo := uppercase(Name);
        if copy(uppercase(Name), 1, 4) = 'NEGO' then
          begin
            limite := 99999;
          end
        else if copy(uppercase(Name), 1, 4) = 'SETO' then
          begin
            limite := 99;
          end
        else if copy(uppercase(Name), 1, 4) = 'GLEB' then
          begin
            limite := 9999;
          end
        else
          exit;
      end;

    try

      with pesqTable do
        begin
          pesqTable := DevolveQuery('SELECT MAX(COD) as cod FROM ' + tarquivo,
            dmadofinan.PATH_CAMPO, '', pesqTable);
          if (Eof AND bof) then
            result := 1
          else
            begin
              try
                result := checkstrtoint(FieldbyName('COD').asString) + 1;
              except
                result := 0;
              end;
            end;
        end;
    finally
      pesqTable.Destroy;
    end;
    if result > limite then
      result := PrimeiroaVagar(DataSet);
  end;

var
  numero: integer;
begin
  numero := Ultimo(DataSet);
  if copy(uppercase((DataSet as TAdoDataSet).Name), 1, 4) = 'NEGO' then
    begin
      DataSet.FieldbyName('COD').asFloat := numero;
    end
  else if copy(uppercase((DataSet as TAdoDataSet).Name), 1, 4) = 'SETO' then
    begin
      DataSet.FieldbyName('COD').asString :=
        complete(trim(inttoStr(numero)), 2);
    end
  else if copy(uppercase((DataSet as TAdoDataSet).Name), 1, 4) = 'GLEB' then
    begin
      DataSet.FieldbyName('COD').asString :=
        complete(trim(inttoStr(numero)), 4);
    end;

end;

function TfrmArvoreSetores.PegListaHist(oNivel: TObjNivel): TStringList;
var
  pesqTable: TAdoDataSet;
  // pesqQuery : TQuery;
  indexpesq: string;
  tant: integer;
  oHist: TObjHist;
  tfim: string;
  titulo: string;
begin

  // revisitar junho 2013
  result := TStringList.Create;

  if copy(uppercase(oNivel.otable.Name), 1, 4) = 'GLEB' then
    begin
      titulo := 'P.Empresa:';
    end
  else if copy(uppercase(oNivel.otable.Name), 1, 4) = 'SETO' then
    begin
      titulo := 'Negócio:';
    end
  else if copy(uppercase(oNivel.otable.Name), 1, 4) = 'QUAD' then
    begin
      titulo := 'C.R.:';
    end;
  with oNivel.otable do
    begin
      pesqTable := TAdoDataSet.Create(self);
      pesqTable := DevolveQuery('Select * FROM ' + oNivel.otable.Name +
        ' WHERE (' + oNivel.tcod + ' = ''' + FieldbyName(oNivel.tcod).asString
        + ''') ' +
        // ' and (alltrim(dtos(fim)) <> '''')    '+
        ' order by inicio', dmadofinan.PATH_CAMPO, '', pesqTable);
      with pesqTable do
        begin
          while not Eof and
            (FieldbyName(oNivel.tcod).asString = oNivel.otable.FieldbyName
            (oNivel.tcod).asString) do
            begin
              if (FieldbyName('FIM').asDAteTIme = strtodate('30/12/1899')) then
                begin
                  tfim := ''
                end
              else
                begin
                  tfim := ' Fim:' + formatdatetime('dd/mm/yyyy',
                    FieldbyName('FIM').asDAteTIme);
                  // oHist.Fim := FieldbyName('FIM').asDateTime;
                end;
              oHist := TObjHist.Create;
              oHist.Fim := FieldbyName('FIM').asDAteTIme;
              oHist.Inicio := FieldbyName('INICIO').asDAteTIme;
              oHist.DadoPai := FieldbyName(oNivel.tpai).asString;
              oHist.DadoCod := FieldbyName(oNivel.tcod).asString;
              result.AddObject(titulo + FieldbyName(oNivel.tpai).asString +
                ' Inicio:' + formatdatetime('dd/mm/yyyy',
                FieldbyName('INICIO').asDAteTIme) + tfim, oHist);

              Next;
            end;
        end;

      pesqTable.Destroy;
    end;

end;

function ProximoParaEssa(Pre_Numconta: string; DataSet: TDataSet): integer;
var
  pesqTable: TAdoDataSet;
  tant: integer;
  tcod: string;
  tarquivo: string;
begin
  result := 0;
  tant := 0;
  with DataSet as TAdoDataSet do
    begin
      pesqTable := TAdoDataSet.Create(DataSet.Owner);
      // tarquivo :=uppercase(Name);
      if copy(uppercase(Name), 1, 4) = 'SETO' then
        begin
          pesqTable := DevolveQuery('Select * from SETORES NEGOCIO = ''' +
            Pre_Numconta + ''' ORDER BY COD', dmadofinan.PATH_CAMPO, '',
            pesqTable);
        end
      else if copy(uppercase(Name), 1, 4) = 'GLEB' then
        begin
          pesqTable := DevolveQuery('Select * from GLEBAS SETOR = ''' +
            Pre_Numconta + ''' ORDER BY COD', dmadofinan.PATH_CAMPO, '',
            pesqTable);

        end
      else
        exit;

    end;

  try

    with pesqTable do
      begin
        if copy(uppercase(Name), 1, 4) = 'SETO' then
          begin
            if Eof then
              begin
                result := 1;
                exit;
              end;
            result := 0;
            tant := FieldbyName('COD').asInteger;
            while not Eof and (result = 0) do
              begin
                if (tant + 1) < FieldbyName('COD').asInteger then
                  begin

                    result := (tant + 1);
                    break;
                  end;
                tant := FieldbyName('COD').asInteger;
                Next;
              end;
          end
        else if copy(uppercase(Name), 1, 4) = 'GLEB' then
          begin
            if Eof then
              begin
                result := 1;
                exit;
              end;
            result := 0;
            tant := FieldbyName('COD').asInteger;
            while not Eof and (result = 0) do
              begin
                if (tant + 1) < FieldbyName('COD').asInteger then
                  begin
                    result := (tant + 1);
                    break;
                  end;
                tant := FieldbyName('COD').asInteger;
                Next;
              end;
          end;
        if (result = 0) and (tant <> 0) then
          begin
            if copy(uppercase(Name), 1, 4) = 'SETO' then
              begin
                tcod := complete(trim(inttoStr((tant + 1))), 2);
              end
            else if copy(uppercase(Name), 1, 4) = 'GLEB' then
              begin
                tcod := complete(trim(inttoStr((tant + 1))), 4);
              end;
            { IndexDefs.Update;
              setkey;
              fieldbyName('COD').asString := tcod;
              if not gotokey then
              result := tant + 1; }
          end;

      end;

  finally
    pesqTable.Destroy;
  end;
end;

procedure TfrmArvoreSetores.MesmoNivel1Click(Sender: TObject);

var
  Node, Node2: TTreeNode;
  Pre_Numconta, pos_numconta, nova_numconta, Nova_pai: string;
  bMark: TBookMark;
  tsubnum: string;
  oNivel: TObjNivel;
  objMudou: TObjMudou;
  oValide: TFieldNotifyEvent;
  intConta, i: integer;
begin
  if tvArvore.Selected = nil then
    exit;
  if tvArvore.Selected.Data = nil then
    exit;
  // inicialNode := tvArvore.Selected;

  Node2 := nil;
  with tvArvore.Selected do
    begin
      oNivel := TObjNivel(ListTable[level]);
      with oNivel do
        begin
          otable.GotoBookMark(TObjMudou(Data).bMark);
          Pre_Numconta := otable.FieldbyName(tcod).asString;
          if tpai <> '' then
            Nova_pai := otable.FieldbyName(tpai).asString;

          try
            // intConta := 0;
            // if tpai <> '' then
            // intConta := ProximoParaEssa(nova_pai,oTable);

            // if intconta <> 0 then
            // oTable.OnNewRecord := nil;

            otable.append;
            if intConta <> 0 then
              begin
                if copy(uppercase(otable.Name), 1, 4) = 'SETO' then
                  begin
                    otable.FieldbyName('COD').asString :=
                      complete(trim(inttoStr(intConta)), 2);
                  end
                else if copy(uppercase(otable.Name), 1, 4) = 'GLEB' then
                  begin
                    otable.FieldbyName('COD').asString :=
                      complete(trim(inttoStr(intConta)), 4);
                  end;
              end;

            otable.FieldbyName(tdesc).asString := ttitulonovo;

            if tpai <> '' then
              begin
                otable.FieldbyName(tpai).asString := Nova_pai;
                otable.FieldbyName('INICIO').asDAteTIme := dtData1.DateTime;
                // optar por uma data
              end;
            if not Assigned(otable.BeforePost) then
              begin
                GraveRegistro(otable, dmadofinan.PATH_TRABALHO, otable.Name);

              end;

            otable.post;
            tsubnum := otable.FieldbyName('COD').asString;
            // oTable.OnNewRecord := tblGeralNewRecord;

            objMudou := TObjMudou.Create;
            objMudou.bMark := otable.GetBookmark;
            objMudou.mudou := false;
            if tpai <> '' then
              begin
                objMudou.velhopai := otable.FieldbyName(tpai).asString;
                objMudou.velhadata := otable.FieldbyName('INICIO').asDAteTIme;
              end;
            if tpai = '' then
              Node := tvArvore.Items.AddObject(tvArvore.Selected,
                tsubnum + ' - ' + otable.FieldbyName(tdesc).asString, objMudou)
            else
              begin
                Node := tvArvore.Items.AddObject(tvArvore.Selected,
                  tsubnum + ' - ' + otable.FieldbyName(tdesc).asString,
                  objMudou);
              end;

            Node.Selected := true;
          except
            ShowMessage('Falha na Inclusão');
          end;
        end;
    end;
end;

procedure TfrmArvoreSetores.Nivelinferior1Click(Sender: TObject);
var
  Node, Node2: TTreeNode;
  Pre_Numconta, pos_numconta, nova_numconta, Nova_pai: string;
  bMark: TBookMark;
  tsubnum: string;
  oNivel: TObjNivel;
  intConta: integer;
  objMudou: TObjMudou;
  objNivel: TObjNivel;
  // oNotify : TFieldNotifyEvent;
begin
  if tvArvore.Selected = nil then
    exit;

  if tvArvore.Selected.Data = nil then
    begin

      objNivel := ListTable[1];
      try
        objNivel.otable.append;
        objNivel.otable.FieldbyName(objNivel.tdesc).asString :=
          objNivel.ttitulonovo;
        if not Assigned(objNivel.otable.BeforePost) then
          begin
            GraveRegistro(objNivel.otable, dmadofinan.PATH_TRABALHO,
              objNivel.otable.Name);

          end;

        objNivel.otable.post;

        objMudou := TObjMudou.Create;
        objMudou.bMark := objNivel.otable.GetBookmark;
        objMudou.mudou := false;
        Node := tvArvore.Items.AddChildObject(tvArvore.Selected,
          objNivel.ttitulonovo, objMudou);

        Node.Selected := true;

      except
        raise;
      end;

      exit;
    end;

  // node2 := nil;
  with tvArvore.Selected do
    begin
      if level = 3 then
        exit;
      oNivel := TObjNivel(ListTable[level]);
      with oNivel do
        begin
          otable.GotoBookMark(TObjMudou(Data).bMark);
          Pre_Numconta := otable.FieldbyName(tcod).asString;
        end;
      // node2 := tvArvore.Selected.GetNextChild;
      oNivel := TObjNivel(ListTable[level + 1]);
      try
        with oNivel do
          begin
            otable.append;
            otable.FieldbyName(tdesc).asString := ttitulonovo;
            if intConta <> 0 then
              begin
                if copy(uppercase(otable.Name), 1, 4) = 'SETO' then
                  begin
                    otable.FieldbyName('COD').asString :=
                      complete(trim(inttoStr(intConta)), 2);
                  end
                else if copy(uppercase(otable.Name), 1, 4) = 'GLEB' then
                  begin
                    otable.FieldbyName('COD').asString :=
                      complete(trim(inttoStr(intConta)), 4);
                  end;
              end;
            if Pre_Numconta <> '' then
              otable.FieldbyName(tpai).asString := Pre_Numconta;
            otable.FieldbyName('INICIO').asDAteTIme := dtData1.date;
            if not Assigned(otable.BeforePost) then
              begin
                GraveRegistro(otable, dmadofinan.PATH_TRABALHO, otable.Name);

              end;
            otable.post;
            objMudou := TObjMudou.Create;
            objMudou.bMark := otable.GetBookmark;
            objMudou.mudou := false;
            objMudou.velhopai := otable.FieldbyName(tpai).asString;
            objMudou.velhadata := otable.FieldbyName('INICIO').asDAteTIme;
            Node := tvArvore.Items.AddChildObjectFirst(tvArvore.Selected,
              otable.FieldbyName(tcod).asString + ' - ' +
              otable.FieldbyName(tdesc).asString, objMudou)
          end;
        Node.Selected := true;
      finally
      end;
    end;

end;

procedure TfrmArvoreSetores.tblGeralCODSetText(Sender: TField;
  const Text: String);
begin
  try
    (Sender as TStringField).Value :=
      ConvertaStr(Text, (Sender as TStringField).DisplayWidth);
  except
    raise;
  end;

end;

procedure TfrmArvoreSetores.tblQuaAfterScroll(DataSet: TDataSet);
begin
 if not(DataSet.State in [dsInsert,dsEdit]) then
    AtualizeTvEdita(TObjNivel(ListTable[4]));
end;

procedure TfrmArvoreSetores.DBGQuadrasEnter(Sender: TObject);
begin
  AtualizeTvEdita(TObjNivel(ListTable[4]));
end;

procedure TfrmArvoreSetores.DataSetHistExecute(Sender: TObject);
var
  Form: TForm;
  oNivel: TObjNivel;
  Inicio: TPoint;
  objMudou: TObjMudou;
  pai_atual, tavo, tnovopai: string;
  codigo, Descricao: string;
begin

  if tvArvore.Selected = nil then
    exit;
  if (copy(uppercase((dsGeral.DataSet as TAdoDataSet).Name), 1, 4) = 'QUAD')
  then
    begin
      AltereHistQuadras;
      exit;
    end;

{  if (copy(uppercase((dsGeral.DataSet as TAdoDataSet).Name), 1, 4) = 'SETO')
  then
    begin
      AltereHistQuadras;
      exit;
    end;
 }


  with tvArvore.Selected do
    begin
      if (level = 0) and (level = 1) then
        exit;
      oNivel := ListTable[level];
      objMudou := TObjMudou(Data);
      with oNivel do
        begin
          pai_atual := otable.FieldbyName(tpai).asString;
        end;
      tavo := TObjMudou(Data).velhopai;
    end;

  if oNivel.tpai = '' then
    exit;
  Inicio := (self as TWincontrol).ClientOrigin; //

  dsGeral.DataSet.BeforePost := nil;
  Application.CreateForm(TFrmPadraoOk, Form);
  with Form do
    begin
      Align := alnone;
      ClientWidth := 250;
      ClientHeight := 320;
      Left := Inicio.X + 350;
      Top := Inicio.Y + 100;
      KeyPreview := false;
      caption := 'Alteração de Pertinencia';
    end;
  WITH oNivel.wcPai as TDBComboBox do
    begin
      DataSource := NIL;
      DataField := oNivel.otable.FindField(oNivel.tpai).FieldName;
      // objEdite.pfield.FieldName;
      DataSource := oNivel.DataSource;
      CharCase := ecuppercase;
      Parent := Form;
      Top := 20;
      Left := 20;
      visible := true;
      TabStop := true;
      Taborder := 0;
    end;
  dsGeral.DataSet.edit;
  if Form.ShowModal = mrCancel then
    begin
      WITH oNivel.wcPai as TDBComboBox do
        begin
          Parent := self;
          visible := false;
          TabStop := false;
        end;

      Form.Destroy;
      dsGeral.DataSet.cancel;
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      (self as TCustomForm).Refresh;
      exit;
    end;
  (self as TCustomForm).Refresh;
  WITH oNivel.wcPai as TDBComboBox do
    begin
      Parent := self;
      visible := false;
      TabStop := false;
    end;
  Form.Destroy;
  tnovopai := dsGeral.DataSet.FieldbyName(oNivel.tpai).asString;
  if pai_atual = tnovopai then
    begin
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      dsGeral.DataSet.cancel;
      exit;
    end;
  if formatdatetime('yyyymm', objMudou.velhadata) >= formatdatetime('yyyymm',
    dtData1.date) then
    begin
      dsGeral.DataSet.cancel;
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      exit;
    end
  else
    with dsGeral.DataSet as TAdoDataSet do
      begin
        edit;
        FieldbyName('FIM').asDAteTIme := (dtData1.date - 1);
        // já que foi editado previamente
        FieldbyName(oNivel.tpai).asString := pai_atual;
        Descricao := FieldbyName(oNivel.tdesc).asString;
        codigo := FieldbyName(oNivel.tcod).asString;
        if not Assigned(dsGeral.DataSet.BeforePost) then
          GraveRegistro(dsGeral.DataSet, dmadofinan.PATH_CAMPO,
            dsGeral.DataSet.Name);
        post;
        append;
        FieldbyName(oNivel.tcod).asString := codigo;
        FieldbyName(oNivel.tdesc).asString := Descricao;
        FieldbyName('INICIO').asDAteTIme := dtData1.date;
        FieldbyName(oNivel.tpai).asString := tnovopai;
        if not Assigned(dsGeral.DataSet.BeforePost) then
          GraveRegistro(dsGeral.DataSet, dmadofinan.PATH_CAMPO,
            dsGeral.DataSet.Name);
        post;
      end;
  objMudou.bMark := dsGeral.DataSet.GetBookmark;
  objMudou.velhopai := tnovopai;
  objMudou.velhadata := dtData1.date;
  tvArvore.Selected.Data := objMudou;

  ProcurePaieAtualizeArvoreMestre;
  AtualizeArvoreMestre;
  AtualizeArvore;

  dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
end;

procedure TfrmArvoreSetores.ProcurePaieAtualizeArvoreMestre;
var
  oNivel: TObjNivel;
  node0, NodePai, novonode: TTreeNode;
  tcodpai: string;
  objMudou: TObjMudou;
begin
  if tvArvore.Selected = nil then
    exit;
  node0 := tvArvore.Selected;
  if (node0.Data <> nil) then
    begin
      oNivel := TObjNivel(ListTable[node0.level]);
      objMudou := TObjMudou(node0.Data);
      tcodpai := oNivel.otable.FieldbyName(oNivel.tpai).asString;
      if node0.Parent <> nil then
        begin
          NodePai := node0.Parent;
          oNivel := TObjNivel(ListTable[NodePai.level]);
          while NodePai <> nil do
            begin
              NodePai := NodePai.getPrevSibling;
              if (NodePai <> nil) and (NodePai.Data <> Nil) then
                begin
                  oNivel.otable.GotoBookMark(TObjMudou(NodePai.Data).bMark);
                  if (oNivel.otable.FieldbyName(oNivel.tcod).asString = tcodpai)
                  then
                    break;
                end;
            end;
          if (NodePai = nil) then
            begin
              NodePai := node0.Parent;
              while NodePai <> nil do
                begin
                  NodePai := NodePai.GetNextSibling;
                  if (NodePai <> nil) and (NodePai.Data <> Nil) then
                    begin
                      oNivel.otable.GotoBookMark(TObjMudou(NodePai.Data).bMark);
                      if (oNivel.otable.FieldbyName(oNivel.tcod)
                        .asString = tcodpai) then
                        break;
                    end;
                end;
            end;
          oNivel := TObjNivel(ListTable[node0.level]);
          if NodePai <> nil then
            begin
              oNivel.otable.GotoBookMark(TObjMudou(node0.Data).bMark);
              novonode := tvArvore.Items.AddChildObject(NodePai,
                oNivel.otable.FieldbyName(oNivel.tdesc).Value, objMudou);
              novonode.ImageIndex := 1;
              novonode.SelectedIndex := 1;
              NodePai.Selected := true;
              node0.Data := nil;
              tvArvore.Items.delete(node0);
              tvArvore.Refresh;
            end
          else
            begin
              oNivel.otable.GotoBookMark(TObjMudou(node0.Data).bMark);
              // Node0.Text := oNivel.oTable.FieldByName(oNivel.tpai).asString;
            end;
        end;

    end;
end;

procedure TfrmArvoreSetores.AltereHistQuadras;
var
  Form: TForm;
  oNivel: TObjNivel;
  Inicio: TPoint;
  objMudou: TObjMudou;
  pai_atual, tavo, tnovopai: string;
  codigo, Descricao: string;
begin

  oNivel := ListTable[4];

  with oNivel do
    begin
      pai_atual := otable.FieldbyName(tpai).asString;
    end;

  Inicio := (self as TWincontrol).ClientOrigin; //

  dsGeral.DataSet.BeforePost := nil;
  Application.CreateForm(TFrmPadraoOk, Form);
  with Form do
    begin
      Align := alnone;
      ClientWidth := 250;
      ClientHeight := 320;
      Left := Inicio.X + 350;
      Top := Inicio.Y + 100;
      KeyPreview := false;
      caption := 'Alteração de Pertinencia';
    end;
  WITH oNivel.wcPai as TDBComboBox do
    begin
      DataSource := NIL;
      DataField := oNivel.otable.FindField(oNivel.tpai).FieldName;
      // objEdite.pfield.FieldName;
      DataSource := oNivel.DataSource;
      CharCase := ecuppercase;
      Parent := Form;
      Top := 20;
      Left := 20;
      visible := true;
      TabStop := true;
      Taborder := 0;
    end;
  dsGeral.DataSet.edit;
  if Form.ShowModal = mrCancel then
    begin
      WITH oNivel.wcPai as TDBComboBox do
        begin
          Parent := self;
          visible := false;
          TabStop := false;
        end;

      Form.Destroy;
      dsGeral.DataSet.cancel;
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      (self as TCustomForm).Refresh;
      exit;
    end;
  (self as TCustomForm).Refresh;
  WITH oNivel.wcPai as TDBComboBox do
    begin
      Parent := self;
      visible := false;
      TabStop := false;
    end;
  Form.Destroy;
  tnovopai := dsGeral.DataSet.FieldbyName(oNivel.tpai).asString;
  if pai_atual = tnovopai then
    begin
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      dsGeral.DataSet.cancel;
      exit;
    end;
  if formatdatetime('yyyymm', dsGeral.DataSet.FieldbyName('INICIO').asDAteTIme)
    >= formatdatetime('yyyymm', dtData1.date) then
    begin
      dsGeral.DataSet.cancel;
      dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
      exit;
    end;

  with dsGeral.DataSet as TAdoDataSet do
    begin
      cancel;
      edit;
      FieldbyName(oNivel.tpai).asString := pai_atual;
      FieldbyName('FIM').asDAteTIme := (dtData1.date - 1);
      // já que foi editado previamente
      Descricao := FieldbyName(oNivel.tdesc).asString;
      codigo := FieldbyName(oNivel.tcod).asString;
      if not Assigned(dsGeral.DataSet.BeforePost) then
        GraveRegistro(dsGeral.DataSet, dmadofinan.PATH_CAMPO,
          dsGeral.DataSet.Name);
      post;

      FindField(oNivel.tcod).onValidate := nil; // Valide_Cod;

      append;
      FieldbyName(oNivel.tcod).asString := codigo;
      FieldbyName(oNivel.tdesc).asString := Descricao;
      FieldbyName('INICIO').asDAteTIme := dtData1.date;
      FieldbyName(oNivel.tpai).asString := tnovopai;
      FieldbyName('SETOR').asString :=
        Setor_Pela_Data(FieldbyName('GLEBA').asString,
        FieldbyName('INICIO').asDAteTIme);
      // FieldbyName('FIM').asDateTime := strtodate('12/30/1899');
      if not Assigned(dsGeral.DataSet.BeforePost) then
        GraveRegistro(dsGeral.DataSet, dmadofinan.PATH_CAMPO,
          dsGeral.DataSet.Name);
      post;

      FindField(oNivel.tcod).onValidate := Valide_Cod;
    end;
  dsGeral.DataSet.BeforePost := tblQuadraBeforePost;
  FiltroQuadras(pai_atual);
  // dsGeral.Dataset.Refresh;
  DBGQuadras.Refresh;
end;

procedure TfrmArvoreSetores.SETORESorSetText(Sender: TField;
  const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).Value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).Value := '';
end;

procedure TfrmArvoreSetores.SpinButton1DownClick(Sender: TObject);
begin
 if edit_spin.NumVal > 0 then
    edit_spin.NumVal := edit_spin.NumVal - 0.5;

end;

procedure TfrmArvoreSetores.SpinButton1UpClick(Sender: TObject);
begin
 if edit_spin.NumVal < 10 then
    edit_spin.NumVal := edit_spin.NumVal + 0.5;

end;

procedure TfrmArvoreSetores.GLEBASbaSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).Value := copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).Value := '';
end;

procedure TfrmArvoreSetores.NEGOCIOOCIOSetText(Sender: TField;
  const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).Value := copy(Text, 1, TAM_NEGOCIO)
  else
    TStringField(Sender).Value := '';
end;

procedure TfrmArvoreSetores.DataSetHistUpdate(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) then
    if (copy(uppercase((dsGeral.DataSet as TAdoDataSet).Name), 1, 4) = 'NEGO')
    then
      (Sender as TAction).Enabled := false
    else
      (Sender as TAction).Enabled := dsGeral.DataSet.Active and
        dsGeral.DataSet.CanModify
    else
      (Sender as TAction).Enabled := false;

end;

procedure TfrmArvoreSetores.tvEditaMouseDown(Sender: TObject;
  Button: TMouseButton; Shift: TShiftState; X, Y: integer);
var
  ClientPoint, ScreenPoint: TPoint;
  nodeant: TTreeNode;
begin
  with Sender as TTreeView do
    begin
      if Selected = nil then
        exit;
      if Selected.level < 2 then
        begin
          exit;
        end;
      if Selected.Data = nil then
        exit;
      if Button = mbRight then
        begin
          if Selected.Data <> nil then
            begin
              if TObjHist(Selected.Data).Fim <> 0 then
                begin
                  exit;
                end;
              nodeant := Selected.getPrevSibling;
              if nodeant = nil then
                begin
                  exit;
                end;
              PopupMenu2.Items[0].caption := 'Exclui Item histórico?';
              PopupMenu2.Items[0].Enabled := true;
            end;
          ClientPoint.X := X;
          ClientPoint.Y := Y;
          ScreenPoint := ClientToScreen(ClientPoint);
          PopupMenu2.Popup(ScreenPoint.X, ScreenPoint.Y);
        end;
    end;
end;

procedure TfrmArvoreSetores.tvEditaChange(Sender: TObject; Node: TTreeNode);
var
  nodeant: TTreeNode;
begin
  tvEdita.PopupMenu := nil;
  with Sender as TTreeView do
    begin
      if Selected.level < 2 then
        exit;
      if Selected.Data = nil then
        exit;
      if TObjHist(Selected.Data).Fim <> 0 then
        exit;
      nodeant := Selected.getPrevSibling;
      if nodeant = nil then
        exit;
      tvEdita.PopupMenu := PopupMenu2;
      PopupMenu2.Items[0].caption := 'Exclui Item histórico?';
      PopupMenu2.Items[0].Enabled := true;
    end;
end;

procedure TfrmArvoreSetores.tvEditaEnter(Sender: TObject);
var
  nodeant: TTreeNode;
begin
  tvEdita.PopupMenu := nil;
  with Sender as TTreeView do
    begin
      if Selected = nil then
        exit;
      if Selected.level < 2 then
        exit;
      if Selected.Data = nil then
        exit;
      if TObjHist(Selected.Data).Fim <> 0 then
        exit;
      nodeant := Selected.getPrevSibling;
      if nodeant = nil then
        exit;
      tvEdita.PopupMenu := PopupMenu2;
      PopupMenu2.Items[0].caption := 'Exclui Item histórico?';
      PopupMenu2.Items[0].Enabled := true;
    end;
end;

procedure TfrmArvoreSetores.ExcluiItem1Click(Sender: TObject);
  function PegBookMark(oNivel: TObjNivel; oHist, oHistAnt: TObjHist): TBookMark;
  var
    bMark: TBookMark;
  begin
    result := nil;
    if copy(uppercase(oNivel.otable.Name), 1, 4) = 'QUAD' then
      begin
        oNivel.otable.Filter := '(' + oNivel.tpai + ' = ''' + oHistAnt.DadoPai +
          ''') AND ' + '(' + oNivel.tcod + ' = ''' + oHistAnt.DadoCod + ''')';
        oNivel.otable.Filtered := true;
        with oNivel.otable do
          begin
            while not Eof do
              begin
                if (FieldbyName('FIM').asDAteTIme = oHistAnt.Fim) and
                  (FieldbyName('INICIO').asDAteTIme = oHistAnt.Inicio) then
                  begin
                    result := GetBookmark;
                    break;
                  end;
                Next;
              end;
            Filtered := false;
          end;
        { with dmTrab.tblQuadras do
          begin
          if active = false then active := true;
          indexname := 'IQUA2';  // pela data
          IndexDefs.Update;
          SetKey;
          FieldbyName(oNivel.tpai).asString := oHistAnt.DadoPai;
          FieldbyName(oNivel.tcod).asString := oHistAnt.DadoCod;
          gotonearest;
          while not eof and (FieldbyName(oNivel.tpai).asString = oHistAnt.DadoPai) and
          (FieldbyName(oNivel.tcod).asString = oHistAnt.DadoCod) do
          begin
          if (FieldByName('FIM').asDateTime = oHistAnt.Fim) and
          (FieldByName('INICIO').asDateTime = oHistAnt.Inicio)then
          begin
          result := GetBookMark;
          break;
          end;
          next;
          end;
          end }
      end
    else
      with oNivel.otable do
        begin
          // rever... junho 2013
          // setkey;
          Filter := '(' + oNivel.tpai + ' = ''' + oHistAnt.DadoPai + ''') AND '
            + '(' + oNivel.tcod + ' = ''' + oHistAnt.DadoCod + ''')';
          Filtered := true;
          FieldbyName(oNivel.tpai).asString := oHistAnt.DadoPai;
          FieldbyName(oNivel.tcod).asString := oHistAnt.DadoCod;
          // gotonearest;
          while not Eof and
            (FieldbyName(oNivel.tpai).asString = oHistAnt.DadoPai) and
            (FieldbyName(oNivel.tcod).asString = oHistAnt.DadoCod) do
            begin
              if (FieldbyName('FIM').asDAteTIme = oHistAnt.Fim) and
                (FieldbyName('INICIO').asDAteTIme = oHistAnt.Inicio) then
                begin
                  result := GetBookmark;
                  break;
                end;
              Next;
            end;
          Filtered := false;
        end;
  end;

  Function DeleteRegistroInterno(var objMudou: TObjMudou; oNivel: TObjNivel;
    oHist, oHistAnt: TObjHist): Boolean;
  var
    BNovo: TBookMark;
    tbeforepost, tbeforedelete: TDataSetNotifyEvent;
    tfilter: string;
  begin
    result := false;
    with oNivel.otable do
      begin
        tfilter := oNivel.otable.Filter;
        oNivel.otable.Filtered := false;
        GotoBookMark(objMudou.bMark);
        if ((oNivel.otable.FieldbyName(oNivel.tcod).asString = oHist.DadoCod)
          AND (oNivel.otable.FieldbyName(oNivel.tpai).asString = oHist.DadoPai)
          AND (trunc(oNivel.otable.FieldbyName('INICIO').asDAteTIme)
          = trunc(oHist.Inicio))) then

          begin
            BNovo := PegBookMark(oNivel, oHist, oHistAnt);
            GotoBookMark(objMudou.bMark);
            if BNovo = nil then
              begin
                oNivel.otable.Filter := tfilter;
                oNivel.otable.Filtered := true;
                exit;
              end;
            tbeforedelete := BeforeDelete;
            BeforeDelete := nil;
            DeleteRegistro(oNivel.otable, dmadofinan.PATH_CAMPO,
              oNivel.otable.Name);
            delete;
            FreeBookMark(objMudou.bMark);
            BeforeDelete := tbeforedelete;
          end
        else
          begin
            oNivel.otable.Filter := tfilter;
            oNivel.otable.Filtered := true;
            exit;
          end;
        if copy(uppercase(oNivel.otable.Name), 1, 4) <> 'QUAD' then
          with oNivel.otable do
            begin
              BeforePost := nil;
              tbeforepost := BeforePost;
              GotoBookMark(BNovo);
              objMudou.bMark := BNovo;
              objMudou.mudou := false;
              objMudou.velhopai := inttoStr(FieldbyName(oNivel.tpai).asInteger);
              objMudou.velhadata := FieldbyName('INICIO').asDAteTIme;
              edit;
              FieldbyName('FIM').Value := 0;
              if not Assigned(oNivel.otable.BeforePost) then
                GraveRegistro(oNivel.otable, dmadofinan.PATH_CAMPO,
                  oNivel.otable.Name);
              post;
              BeforePost := tbeforepost;

              result := true;
            end
        else
          begin
            with QUADRAS do
              begin
                BeforePost := nil;
                tbeforepost := BeforePost;
                GotoBookMark(BNovo);
                edit;
                FieldbyName('FIM').Value := 0;
                if not Assigned(oNivel.otable.BeforePost) then
                  GraveRegistro(oNivel.otable, dmadofinan.PATH_CAMPO,
                    oNivel.otable.Name);
                post;
                BeforePost := tbeforepost;
                result := true;
              end;
          end;
        oNivel.otable.Filter := tfilter;
        oNivel.otable.Filtered := true;
      end;

  end;

var
  nodeant: TTreeNode;
  oNivel: TObjNivel;
  objMudou: TObjMudou;

begin
  nodeant := tvEdita.Selected.getPrevSibling;
  if nodeant = nil then
    exit;
  with tvArvore.Selected do
    begin
      if (level = 0) or (level = 1) then
        exit;
      if (level = 3) and (copy(uppercase((dsGeral.DataSet as TAdoDataSet).Name),
        1, 4) = 'QUAD') then
        begin
          oNivel := ListTable[4];
          objMudou := TObjMudou.Create;
          objMudou.bMark := dsGeral.DataSet.GetBookmark;
          objMudou.velhopai := dsGeral.DataSet.FieldbyName(oNivel.tpai)
            .asString;
          objMudou.velhadata := dsGeral.DataSet.FieldbyName('INICIO')
            .asDAteTIme;
          if DeleteRegistroInterno(objMudou, oNivel,
            TObjHist(tvEdita.Selected.Data), TObjHist(nodeant.Data)) then
            begin
              FiltroQuadras(objMudou.velhopai);
              DBGQuadras.Refresh;
            end;
        end
      else
        begin
          oNivel := ListTable[level];
          objMudou := TObjMudou(tvArvore.Selected.Data);
          if DeleteRegistroInterno(objMudou, oNivel,
            TObjHist(tvEdita.Selected.Data), TObjHist(nodeant.Data)) then
            tvArvore.Selected.Data := objMudou
          else
            exit;
          ProcurePaieAtualizeArvoreMestre;
          AtualizeArvoreMestre;
          AtualizeArvore;
        end;
    end;

end;

procedure TfrmArvoreSetores.ConsultaExecute(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) and
    not(dsGeral.DataSet.State in [dsBrowse]) then
    exit;
  if (EditeGeral <> nil) and EditeGeral.Focused then
    EditeGeral.Close;
  frmFiltroArvSetores.Show;

end;

procedure TfrmArvoreSetores.ConsultaUpdate(Sender: TObject);
begin
  if (EditeGeral <> nil) and (EditeGeral.Focused) then
    begin
      (Sender as TAction).Enabled := false
    end
  else
    (Sender as TAction).Enabled := true;

end;

procedure TfrmArvoreSetores.PnMenuExit(Sender: TObject);
begin
  Ckdados.TabStop := false;
  CkProd.TabStop := false;
  ckParceria.TabStop := false;
  CkPlano.TabStop := false;
  CkHist.TabStop := false;
  CkArea.TabStop := false;

end;

procedure TfrmArvoreSetores.ImprimeUpdate(Sender: TObject);
begin
  if ((EditeGeral <> nil) and (EditeGeral.Focused)) or (tvArvore.Selected = nil)
  then
    begin
      (Sender as TAction).Enabled := false
    end
  else
    (Sender as TAction).Enabled := true;

end;

{
  function TfrmArvoreSetores.TreeStrings_Novo:TList;

  function tvArvoreMudou( Node: TTreeNode):boolean;
  var
  oNivel : TObjNivel;
  nivel0,nivel1, nivel2 : TTreeNode;
  ListaHist : TStrings;
  i : integer;
  begin
  result := true;
  if (Node.Data <> nil) then
  with Node do
  begin
  if level = 0 then exit;
  ONivel := ListTable[Level];
  oNivel.oTable.GotoBookmark(TobjMudou(Data).bMark);
  end
  else
  begin

  exit;
  end;

  AtualizeTvEdita(oNivel);

  end;


  var
  objLinha ,objLinha2, objLinha3, objLinha4, objLinha5: TObjLinha;
  nodeOrigem,node0, node1, node2,nodeServ0, nodeServ1,nodeServ2,NodeServ3 : TTreeNode;
  nodetvServ: TTreeNode;
  pos : integer;
  begin
  with tvArvore do
  begin
  Node0 := Selected;
  nodeOrigem := node0;
  result := TList.Create;
  while (Node0 <> nil) do
  begin
  objLinha := TobjLinha.Create;
  objLinha.pos := Node0.Level;
  objLinha.campo := Node0.Text;


  objLinha.oList := nil;
  result.Add(objLinha);

  node1 := Node0.getFirstChild;
  while node1 <> nil do
  begin
  objLinha := TobjLinha.Create;
  objLinha.pos := Node1.Level;
  objLinha.campo := Node1.Text;
  objLinha.oList := nil;
  result.Add(objLinha);

  node2 := Node1.getFirstChild;
  {if Level = 3  then
  begin
  oQuadras.oTable.AfterScroll := nil;

  FiltroQuadras(oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
  if oQuadras.oTable.RecordCount > 0 then
  begin
  ShowMessage('Deletar as Quadras Antes');
  exit;
  end;
  end;
  while node2 <> nil do
  begin
  objLinha := TobjLinha.Create;
  objLinha.pos := (Node2.Level  * 6);

  objLinha.campo := Node2.Text;
  objLinha.oList := nil;
  tvArvoreMudou( Node2);

  with tvEdita do begin
  if Items.Count > 0 then
  objLinha.oList := Tlist.Create;
  end;
  with tvEdita do begin
  if Items.Count > 0 then
  begin
  nodeServ0 := Items.GetFirstNode;
  if NodeServ0 <> nil then
  begin
  nodeServ1 := NodeServ0.getFirstChild;
  while (nodeServ1 <> nil) do
  begin
  objLinha2 := TobjLinha.Create;
  objLinha2.pos := objLinha.pos + length(objLinha.campo) + (nodeServ1.Level  * 6);
  objLinha2.campo := NodeServ1.Text;
  objLinha2.oList := nil;
  objLinha.oList.Add(objLinha2);
  nodeServ2 := NodeServ1.getFirstChild;
  while (nodeServ2 <> nil) do
  begin
  objLinha3 := TobjLinha.Create;
  objLinha3.pos := objLinha2.pos +  (nodeServ2.Level  * 6);
  objLinha3.campo := NodeServ2.Text;
  objLinha3.oList := nil;
  objLinha.oList.Add(objLinha3);
  nodeServ3 := NodeServ2.getFirstChild;
  while (nodeServ3 <> nil) do
  begin
  objLinha4 := TobjLinha.Create;
  objLinha4.pos := objLinha3.pos  + (nodeServ3.Level  * 6);
  objLinha4.campo := NodeServ3.Text;
  objLinha4.oList := nil;
  objLinha.oList.Add(objLinha4);
  nodeServ3 := NodeServ3.GetNextSibling;
  end;
  nodeServ2 := NodeServ2.GetNextSibling;
  end;
  nodeServ1 := NodeServ1.GetNextSibling;
  end;
  end;
  end;
  end;
  result.Add(objLinha);
  Node2.Collapse(true);
  Node2 := Node2.GetNextSibling;
  end;
  Node1.Collapse(true);
  Node1 := Node1.GetNextSibling;
  end;
  // Node0 := Node0.getNextSibling;
  end;
  Selected := NodeOrigem;
  end;

  end; }

function TfrmArvoreSetores.TreeStrings_Novo: TJSonArray;

  function tvArvoreMudou(Node: TTreeNode): TJSonArray;
  var
    oNivel: TObjNivel;
    nivel0, nivel1, nivel2: TTreeNode;
    ListaHist: TStrings;
    i: integer;
  begin
    result := TJSonArray.Create;
    if (Node.Data <> nil) then
      with Node do
        begin
          if level = 0 then
            exit;
          oNivel := ListTable[level];
          oNivel.otable.GotoBookMark(TObjMudou(Data).bMark);
        end
    else
      begin

        exit;
      end;

    result := AtualizeTvEdita_Excel(oNivel);

  end;

  function ConstruaArrayDef(arraycampos, par_array: TJSonArray): TJSonArray;
  var
    tcampo: string;
    tvalor: string;
    tipo: string;
    z: integer;
  begin
    result := TJSonArray.Create;
    tcampo := trim(uppercase(par_array.Get(0).Value));
    for z := 0 to arraycampos.Size - 1 do
      begin
        if (uppercase(TJSonArray(arraycampos.Get(z)).Get(0).Value)
          = uppercase(tcampo)) then
          begin
            tcampo := '';
            break;
          end;

      end;
    if tcampo = '' then
      exit;

    if (par_array.Get(1) is TJSONNumber) then
      begin
        tvalor := par_array.Get(1).Value;
        tipo := 'ftinteger';
        if (pos(',', tvalor) > 0) or (pos('.', tvalor) > 0) then
          tipo := 'ftfloat';
      end
    else
      tipo := 'ftstring';

    result.Add(tcampo);
    if tipo = 'ftfloat' then
      begin
        result.Add('ftfloat');
        result.Add('0');
        result.Add('4');
      end
    else if tipo = 'ftinteger' then
      begin
        result.Add('ftinteger');
        result.Add('0');
        result.Add('0');

      end
    else
      begin
        result.Add('ftstring');
        result.Add('20');
        result.Add('0');
      end;

    // arraycampos.AddElement(result);

  end;

  function addnovodefcampo(var arraydadosmult, arraycampos: TJSonArray)
    : TJSonArray;
  var
    arraydefcampos: TJSonArray;
    i, j, z: integer;
    par_array, par_array_cult, par_array_varied: TJSonArray;
    array_: TJSonArray;
    tcampo: string;
    tvalor: string;
    tipo: string;
  begin
    result := TJSonArray.Create;
    if (arraydadosmult.Size = 0) or (not(arraydadosmult.Get(0) is TJSonArray))
    then
      exit;
    // arraydadosmult := arraydadosmult.Get(0) as TJSonArray;
    for i := 0 to arraydadosmult.Size - 1 do
      begin

        tcampo := '';
        tipo := '';
        if not(arraydadosmult.Get(i) is TJSonArray) then
          continue;
        if (arraydadosmult.Get(i) is TJsonNull) then
          continue;
        if (arraydadosmult.Get(i) = nil) then
          continue;
        // o primeiro elemento ou é uma string ou um array
        // se for um array o primeiro é uma string,valor, array(variedades)
        par_array := arraydadosmult.Get(i) as TJSonArray;

        if (not(par_array.Get(0) is TJSonArray)) and
          (par_array.Get(0) is TJsonString) then
          begin
            // tcampo := trim(uppercase(par_array.Get(0).Value));
            arraydefcampos := ConstruaArrayDef(arraycampos, par_array);
            if arraydefcampos.Size = 0 then
              continue;
            arraycampos.AddElement(arraydefcampos);
            result.AddElement(arraydefcampos);
            continue;
          end
        else
          begin
            par_array_cult := par_array.Get(0) as TJSonArray;
            if (not(par_array_cult.Get(0) is TJSonArray)) and
              (par_array_cult.Get(0) is TJsonString) then
              begin
                arraydefcampos := ConstruaArrayDef(arraycampos, par_array_cult);
                if arraydefcampos.Size > 0 then
                  begin
                    arraycampos.AddElement(arraydefcampos);
                    result.AddElement(arraydefcampos);
                  end;
                if (par_array.Size < 2) then
                  continue; // não tem variedades descriminadas

                par_array_varied := par_array.Get(1) as TJSonArray;
                for z := 0 to (par_array_varied.Size - 1) do
                  begin
                    par_array_cult := par_array_varied.Get(z) as TJSonArray;
                    if (not(par_array_cult.Get(0) is TJSonArray)) and
                      (par_array_cult.Get(0) is TJsonString) then
                      begin
                        arraydefcampos := ConstruaArrayDef(arraycampos,
                          par_array_cult);
                        if arraydefcampos.Size > 0 then
                          begin
                            arraycampos.AddElement(arraydefcampos);
                            result.AddElement(arraydefcampos);
                          end;
                      end;
                  end;

              end;
          end;
        // if tcampo = '' then
        // continue;

        { for z := 0 to arraycampos.Size - 1 do
          begin
          if (uppercase(TJSonArray(arraycampos.Get(z)).Get(0).Value)
          = uppercase(tcampo)) then
          begin
          tcampo := '';
          break;
          end;

          end;
          if tcampo = '' then
          continue; }
        // arraydefcampos := ConstruaArrayDef(par_array);
        // if arraydefcampos.Size = 0 then
        // continue;
        // arraycampos.AddElement(arraydefcampos);

        { if (par_array.Get(1) is TJSONNumber) then
          begin
          tvalor := par_array.Get(1).Value;
          tipo := 'ftinteger';
          if (Pos(',', tvalor) > 0) or (pos('.', tvalor) > 0) then
          tipo := 'ftfloat';
          end
          else
          tipo := 'ftstring';

          arraydefcampos := TJSonArray.Create;
          arraydefcampos.Add(tcampo);
          if tipo = 'ftfloat' then
          begin
          arraydefcampos.Add('ftfloat');
          arraydefcampos.Add('0');
          arraydefcampos.Add('4');
          end
          else if tipo = 'ftinteger' then
          begin
          arraydefcampos.Add('ftinteger');
          arraydefcampos.Add('0');
          arraydefcampos.Add('0');

          end
          else
          begin
          arraydefcampos.Add('ftstring');
          arraydefcampos.Add('20');
          arraydefcampos.Add('0');
          end;

        }

      end;

  end;

var
  objLinha, objLinha2, objLinha3, objLinha4, objLinha5: TObjLinha;
  nodeOrigem, node0, node1, Nodeanterior: TTreeNode;
  nodetvServ: TTreeNode;
  pos, i: integer;
  arraydefcampos, arraycampos, arrayregistros, arraydados, dadosmultiplos,
    arrayDadosMultiplos, arraycamposDM: TJSonArray;

  oNivel: TObjNivel;
  j, numcampos, z: integer;
  tcampo: string;
begin

  if tvArvore.Selected.level = 0 then
    exit;
  result := TJSonArray.Create;

  //
  // para cada campo ( nome, tipodado, size, decimais)

  arraycampos := TJSonArray.Create;
  arrayregistros := TJSonArray.Create;
  arrayDadosMultiplos := TJSonArray.Create;
  arraycamposDM := TJSonArray.Create;

  with tvArvore do
    begin
      node0 := Selected;
      nodeOrigem := node0;

      while (node0 <> nil) do
        begin
          if node0.level = 1 then
            begin
              arraydefcampos := TJSonArray.Create;
              arraydefcampos.Add('GERAL');
              arraydefcampos.Add('ftstring');
              arraydefcampos.Add('20');
              arraydefcampos.Add('0');
              arraycampos.AddElement(arraydefcampos);
            end
          else if node0.level = 2 then
            begin
              arraydefcampos := TJSonArray.Create;
              arraydefcampos.Add('FAZENDA');
              arraydefcampos.Add('ftstring');
              arraydefcampos.Add('30');
              arraydefcampos.Add('0');
              arraycampos.AddElement(arraydefcampos);
            end
          else if node0.level = 3 then
            begin
              arraydefcampos := TJSonArray.Create;
              arraydefcampos.Add('GLEBA');
              arraydefcampos.Add('ftstring');
              arraydefcampos.Add('30');
              arraydefcampos.Add('0');
              arraycampos.AddElement(arraydefcampos);

              arraydefcampos := TJSonArray.Create;
              arraydefcampos.Add('QUADRA');
              arraydefcampos.Add('ftstring');
              arraydefcampos.Add('30');
              arraydefcampos.Add('0');
              arraycampos.AddElement(arraydefcampos);
            end;
          node0 := node0.getFirstChild;
        end;
      { if CkProd.Checked then
        begin
        arraydefcampos := TJSonArray.Create;
        arraydefcampos.Add('PLANTIO');
        arraydefcampos.Add('ftInteger');
        arraydefcampos.Add('0');
        arraydefcampos.Add('0');
        arraycampos.AddElement(arraydefcampos);

        end;
        if CkArea.Checked then
        begin
        arraydefcampos := TJSonArray.Create;
        arraydefcampos.Add('AREA');
        arraydefcampos.Add('ftfloat');
        arraydefcampos.Add('0');
        arraydefcampos.Add('4');
        arraycampos.AddElement(arraydefcampos);

        end; }
      if arraycampos.Size > 0 then
        begin
          arraydefcampos := TJSonArray.Create;
          arraydefcampos.Add('NIVEL');
          arraydefcampos.Add('ftstring');
          arraydefcampos.Add('1');
          arraydefcampos.Add('0');
          arraycampos.AddElement(arraydefcampos);

        end;

      // começa aqui
      node0 := Selected;
      nodeOrigem := node0;
      Nodeanterior := node0;
      while (node0 <> nil) do
        begin

          if node0.level = 1 then
            begin
              arraydados := TJSonArray.Create;
              arraydados.Add(node0.Text);
              arraydados.Add(''); // fazenda
              arraydados.Add(''); // gleba
              arraydados.Add(''); // quadra
              arraydados.Add(inttoStr(node0.level)); // area
              dadosmultiplos := TJSonArray.Create;
              arrayDadosMultiplos.AddElement(dadosmultiplos);
              arrayregistros.AddElement(arraydados);
              node0 := node0.getFirstChild;
              Nodeanterior := node0;

              // node1 := node0.getFirstChild;
            end
          else if node0.level = 2 then
            begin
              arraydados := TJSonArray.Create;
              if nodeOrigem.level = 1 then
                arraydados.Add(''); // geral
              arraydados.Add(node0.Text); // faz
              arraydados.Add(''); // gleba
              arraydados.Add(''); // quadra
              arraydados.Add(inttoStr(node0.level)); // area

              dadosmultiplos := tvArvoreMudou(node0);
              arraydefcampos := addnovodefcampo(dadosmultiplos, arraycamposDM);
              //

              arrayDadosMultiplos.AddElement(dadosmultiplos);

              arrayregistros.AddElement(arraydados);
               node0 := node0.getFirstChild;
               Nodeanterior := node0;

            end;

          while (node0 <> nil) and (node0.level = 3) do
            begin
              // arraydados.Add('');//geral
              arraydados := TJSonArray.Create;
              if nodeOrigem.level = 1 then
                arraydados.Add(''); // geral
              if nodeOrigem.level <> 3  then
                 arraydados.Add(''); // faz
              arraydados.Add(node0.Text); // gleba

              arraydados.Add(''); // quadra
              // arraydados.Add('0'); // plantio
              // arraydados.Add('0'); // area
              arraydados.Add(inttoStr(node0.level)); // area

              dadosmultiplos := tvArvoreMudou(node0);
              arraydefcampos := addnovodefcampo(dadosmultiplos, arraycamposDM);

              arrayDadosMultiplos.AddElement(dadosmultiplos);

              arrayregistros.AddElement(arraydados);
              // dadosmultiplos := tvArvoreMudou(node1);

              oNivel := ListTable[node0.level];
              // oNivel.otable.GotoBookMark(TObjMudou(node0.Data).bMark);

              // result := AtualizeTvEdita_Excel(oNivel);

              oQuadras.otable.AfterScroll := nil;

              FiltroQuadras(oNivel.otable.FieldbyName(oNivel.tcod).asString);
              if (oQuadras.otable.RecordCount > 0) then
                begin
                  oQuadras.otable.First;
                  while not oQuadras.otable.Eof do
                    begin
                      arraydados := TJSonArray.Create;
                      if nodeOrigem.level = 1 then
                        arraydados.Add(''); // geral
                      if nodeOrigem.level <> 3 then
                      arraydados.Add(''); // faz
                      arraydados.Add(''); // gleba
                      arraydados.Add(oQuadras.otable.FieldbyName('DESCRI')
                        .asString); // quadra
                      // arraydados.Add('0'); // plantio
                      // arraydados.Add('0'); // area
                      arraydados.Add(inttoStr(4)); // area
                      oNivel := ListTable[4];
                      dadosmultiplos := AtualizeTvEdita_Excel(oNivel);
                      arraydefcampos := addnovodefcampo(dadosmultiplos,
                        arraycamposDM);
                      arrayDadosMultiplos.AddElement(dadosmultiplos);
                      arrayregistros.AddElement(arraydados);
                      oQuadras.otable.Next;
                    end;
                  oQuadras.otable.First;
                end;
              if (nodeOrigem.Level <> 3) then
                 node0 := node0.GetNextSibling
              else
                 node0 := nil;

            end;

          node0 := Nodeanterior.getFirstChild;
        end;
      Selected := nodeOrigem;
    end;

  with tvArvore do
    begin
      Selected := nodeOrigem;
      if (Selected.Data <> nil) then
        with Selected do
          begin
            if level = 0 then
              exit;
            oNivel := ListTable[level];
            oNivel.otable.GotoBookMark(TObjMudou(Data).bMark);
          end
      else
        begin
          exit;
        end;
      AtualizeTvEdita(oNivel);
    end;

  /// ///////////////////////////////////////

  result.AddElement(arraycampos);
  result.AddElement(arrayregistros);
  result.AddElement(arraycamposDM);
  result.AddElement(arrayDadosMultiplos);

end;

function TfrmArvoreSetores.AtualizeTvEdita_Excel(oNivel: TObjNivel): TJSonArray;
var
  // oNivel : TObjNivel;
  nivel0, nivel1, nivel1Plano, nivel2, nivel3, NivelHist, NivelHist2, NivelCult,
    NivelPlano, nivelcampo: TTreeNode;
  objEdite: TObjEdite;
  ListaHist, ListaVar: TStrings;
  i, j: integer;
  tlinha, tcampo: string;
  tot: double;
  lbtexto: TLabel;
  objArea: TObjArea;
  dados, historico, plantio, cultivos, variedade: TJSonArray;
  areareal: double;
  objpar, objparsub: TJSonArray;
  obj: TJSonObject;
  objvalue: TJsonValue;
begin

  result := TJSonArray.Create;

  if (oNivel.level = 0) then
    exit;

  if ((oNivel.level = 2) or (oNivel.level = 3) or (oNivel.level = 4)) and
    CkHist.Checked then
    begin

      NivelHist := tvEdita.Items.AddChild(nivel0, 'Historico Mudanças');
      ListaHist := PegListaHist(oNivel);
      historico := TJSonArray.Create;
      for i := 0 to ListaHist.Count - 1 do
        begin
          historico.Add(ListaHist.Strings[i]);
        end;
      objpar := TJSonArray.Create;
      objpar.Add('HISTORICO');
      objpar.AddElement(historico);
      result.AddElement(objpar);

      // objpar.JsonValue := historico;
      // dados.AddElement(historico);
      ListaHist.Free;
    end;
  if (oNivel.level = 3) and ckParceria.Checked then
    begin
      ListaHist := DadosParceiro(oNivel.otable.FieldbyName(oNivel.tcod)
        .asString, '', dtData1.date);
      if ListaHist.Count > 0 then
        begin

          tlinha := '';
          for i := 0 to ListaHist.Count - 1 do
            begin
              tlinha := tlinha + ListaHist.Strings[i] + '  ';
            end;
          result.AddElement(TJSonArray.Create('PARCERIA', tlinha));

        end;

      ListaHist.Free;

    end;
  if ((oNivel.level = 2) or (oNivel.level = 3) or (oNivel.level = 4)) then
    begin
      objArea := nil;
      ListaHist := nil;
      if oNivel.level = 3 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio('',
              oNivel.otable.FieldbyName(oNivel.tcod).asString, '');
          if CkArea.Checked then
            objArea := PegArea('', oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '');
        end
      else if oNivel.level = 2 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio(oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '', '');
          if CkArea.Checked then
            objArea := PegArea(oNivel.otable.FieldbyName(oNivel.tcod)
              .asString, '', '');
        end
      else if oNivel.level = 4 then
        begin
          if CkProd.Checked then
            ListaHist := NovoPegPLantio('', '',
              oNivel.otable.FieldbyName(oNivel.tcod).asString);
          if CkArea.Checked then
            objArea := PegArea('', '', oNivel.otable.FieldbyName(oNivel.tcod)
              .asString);
        end;
      if CkArea.Checked and (objArea <> nil) and
        ((objArea.Ha <> 0) or (objArea.Air <> 0) or (objArea.Cent <> 0)) then
        begin
          // Campos.Add('AREA');

          areareal := ((objArea.Ha * 10000) + (objArea.Air * 100) +
            objArea.Cent) / 10000;
          // tlinha := floattostrf(areareal,ffnumber,8,4);
          // complete(floattostrf(objArea.Ha, ffnumber, 6, 0), 6) + ':' +
          // ConvertaStrZero(floattostrf(objArea.Air, ffnumber, 2, 0), 2) + ':' +
          // ConvertaStrZero(floattostrf(objArea.Cent, ffnumber, 2, 0), 2);
          objpar := TJSonArray.Create;
          objpar.Add('AREA');
          objpar.Add(areareal);
          result.AddElement(objpar);
        end;

      if CkProd.Checked and (ListaHist.Count > 0) then
        begin
          historico := TJSonArray.Create;
          for i := 0 to ListaHist.Count - 1 do
            begin
              tot := 0;
              objpar := TJSonArray.Create; // colocar

              objpar.Add(trim(CulturaDesc(ListaHist.Strings[i])));

              // Campos.AddElement(TJsonValue(TJsonPair.Create(TJsonString.Create('AREA'),TJsonNumber.Create(areareal))));
              ListaVar := TStringList(ListaHist.Objects[i]);
              variedade := TJSonArray.Create;
              for j := 0 to ListaVar.Count - 1 do
                begin
                  if TobjPlantio(ListaVar.Objects[j]).Quant <> 0 then
                    begin
                      objparsub := TJSonArray.Create;
                      objparsub.Add
                        (trim(TobjPlantio(ListaVar.Objects[j]).NomeVariedade));
                      objparsub.Add
                        (abs(TobjPlantio(ListaVar.Objects[j]).Quant));
                      variedade.AddElement(objparsub);
                      tot := tot + TobjPlantio(ListaVar.Objects[j]).Quant;
                    end;
                end;

              if tot <> 0 then
                begin
                  objpar.Add(abs(tot));
                  if variedade.Size <> 0 then
                    begin
                      historico := TJSonArray.Create;
                      historico.AddElement(objpar);
                      // primeiro par da cultua:valor
                      historico.AddElement(variedade);
                      // array com par das variedades...
                      result.AddElement(historico);
                    end
                  else
                    begin
                      result.AddElement(objpar);
                    end;

                end;
            end;

          for i := 0 to ListaHist.Count - 1 do
            begin
              ListaVar := TStringList(ListaHist.Objects[i]);
              for j := 0 to ListaVar.Count - 1 do
                if ListaVar.Objects[j] <> nil then
                  TobjPlantio(ListaVar.Objects[j]).Free;
              ListaVar.Free;
            end;
          ListaHist.Free;

        end;
    end;
  { if CkPlano.visible and ((oNivel.level = 2) or (oNivel.level = 3)) and CkPlano.Checked
    then
    begin
    if oNivel.level = 2 then
    ListaHist := PegPLano(oNivel.otable.FieldbyName(oNivel.tcod)
    .asString, '')
    else
    ListaHist := PegPLano('', oNivel.otable.FieldbyName(oNivel.tcod)
    .asString);
    if ListaHist.Count > 0 then
    begin
    nivel1Plano := tvEdita.Items.AddChild(nivel0, 'Plano Gerencial');
    // ObjEdite.pfield.text,nil);

    for i := 0 to ListaHist.Count - 1 do
    begin
    tlinha := trim(CulturaDesc(ModeloCultura(ListaHist.Strings[i])));
    tcampo := trim(ModeloNatureza(ListaHist.Strings[i]));
    if (tcampo <> '') and (tlinha <> '') then
    tcampo := tcampo + ':' + tlinha
    else if (tlinha <> '') then
    tcampo := tlinha;
    tlinha := trim(ModeloDesc(ListaHist.Strings[i]));
    tlinha := tlinha + ' (' + tcampo + ')';
    NivelPlano := tvEdita.Items.AddChildObject(nivel1Plano,
    tlinha, nil);
    if (oNivel.level = 2) then
    NivelPlano.Expand(false);
    ListaVar := TStringList(ListaHist.Objects[i]);
    for j := 0 to ListaVar.Count - 1 do
    begin
    lbtexto.Alignment := taLeftJustify;
    lbtexto.caption :=
    trim(TobjPlano(ListaVar.Objects[j]).Descricao);
    while lbtexto.width < 220 do
    lbtexto.caption := lbtexto.caption + ' ';
    tlinha := lbtexto.caption;
    lbtexto.caption := TobjPlano(ListaVar.Objects[j]).Unid;
    tlinha := tlinha + lbtexto.caption;
    nivel3 := tvEdita.Items.AddChildObject(NivelPlano,
    tlinha, nil);
    end;
    if (oNivel.level = 2) then
    NivelPlano.Expanded := false
    else
    NivelPlano.Expanded := true;
    end;
    nivel1Plano.Expanded := true;
    end;
    for i := 0 to ListaHist.Count - 1 do
    begin
    ListaVar := TStringList(ListaHist.Objects[i]);
    for j := 0 to ListaVar.Count - 1 do
    if ListaVar.Objects[j] <> nil then
    TobjPlano(ListaVar.Objects[j]).Free;
    ListaVar.Free;
    end;
    ListaHist.Free;
    end;

    nivel0.Expanded := true;
    if NivelHist <> nil then
    NivelHist.Collapse(true);

    if NivelCult <> nil then
    NivelCult.Collapse(false);
    lbtexto.Free; }
end;

procedure TfrmArvoreSetores.ImprimeExecute(Sender: TObject);

var
  objImp: TObjExcel;
  velhoCursor: TCursor;

  obj: TJSonObject;
  par: TJsonPair;

  jso: TJSonObject;
  jsop: TJsonPair;
  JsonStream: TStringStream;
begin

  { try
    // JsonStream conterá os dados JSON requisitados
    JsonStream := TStringStream.Create('');
    IdHTTP1.HandleRedirects := true;
    IdHTTP1.Get
    ('https://raw.github.com/nosql/data-refine/master/data/json/countries.json',
    JsonStream);
    TrataJsonStream(JsonStream);
    finally
    JsonStream.Free();
    end;
    //
    exit;

  }

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  objImp := TObjExcel.Create(SaveDialog1, ExcelApplication1);
  objImp.TipoRelatorio := 'T';
  objImp.Cabecalho := 'Estrutura da Empresa ';
  // TreeStrings_Novo;
  objImp.objTree := TreeStrings_Novo;
  Screen.Cursor := velhoCursor;
  objImp.taxa_variedade := edit_spin.NumVal;
  objImp.Excel;

end;

function TfrmArvoreSetores.TrataJsonStream(JsonStream: TStringStream): Boolean;
var
  jso: TJSonObject;
  jsop: TJsonPair;
  id: integer;
  ISO3, pais: string;
  i: int64;
begin


  i := 0;
  repeat
    jso := TJSonObject.Create;
    // jso.
    i := abs(jso.Parse(JsonStream.Bytes, i));

    for jsop in jso do
      begin
        if jsop.JsonString.Value = '_id' then
          id := ((jsop.JsonValue) As TJSONNumber).AsInt
        else if jsop.JsonString.Value = 'iso3' then
          ISO3 := jsop.JsonValue.Value
        else if jsop.JsonString.Value = 'country' then
          pais := jsop.JsonValue.Value;
      end;
    jso.Free;
  until (i >= JsonStream.Size);

end;

end.
