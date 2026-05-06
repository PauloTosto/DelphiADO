unit fArvoreSetores_Antigo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, ExtCtrls, Menus, StdCtrls, DBCtrls, Db, Mask,
   Grids, ImgList,//dbfuncoes,
  Funcoes_Edite, ToolWin, funcoes_check,// BDe.DBTables,
 funcoes_prev, DBGrids, DBActns, ActnList, StdActns, ClipBrd, fPadraoOk,
  variants,ntableAdo,   funcoes_imprime,
  ADODB, criteriaclass, funcoes_server,MetodoExposto, DBXJSON,funcoes_uti,funcoes_conversao,funcoes_parceria;//funcoes;
  //,funcoes

type




TObjNivel = class(TObject)
 otable : TAdoDataSet;
 ttitulonovo : string;
 tdesc : string;
 tcod : string;
 tantcod : string;
 tTipo : string;
 tpai  : string;
 wcDesc : TWincontrol;
 wcCod  : TWincontrol;
 wcTipo : TWincontrol;
 wcPai : TWincontrol;
 DataSource : TDataSource;
 level : cardinal;
end;

TObjEdite = class(TObject)
 pfield : TField;
 pwinControl : TWincontrol;
 tam : integer;
 DataSource : TDataSource;
end;

TObjHist = class(TObject)
 Inicio,Fim : TdateTime;
 DadoPai,DadoCod : string;
end;

TobjPlantio = class(TObject)
  Quant : double;
  Novos : double;
  Maduros : Double;
  NomeVariedade  : string;
end;
TObjArea = class(TObject)
  Ha : double;
  Air : double;
  Cent : Double;
end;
TobjPlano = class(TObject)
  Descricao : string;
  Unid : string;
end;




  TfrmArvoreSetores_Antigo = class(TForm)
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
    ToolButton9: TToolButton;
    NEGOCIO: TADODataSet;
    SETORES: TADODataSet;
    GLEBAS: TADODataSet;
    QUADRAS: TADODataSet;
    QUADRASid: TIntegerField;
    QUADRASqua: TStringField;
    QUADRASdesc: TStringField;
    QUADRASinicio: TDateField;
    QUADRASfim: TDateField;
    QUADRASgleba: TStringField;
    QUADRASglebaant: TStringField;
    QUADRASglebapos: TStringField;
    QUADRASsetor: TStringField;
    SETORESid: TIntegerField;
    SETOREScod: TStringField;
    SETORESdesc: TStringField;
    SETORESnegocio: TFMTBCDField;
    SETORESinicio: TDateField;
    SETORESfim: TDateField;
    SETORESclass: TFMTBCDField;
    GLEBASid: TIntegerField;
    GLEBAScod: TStringField;
    GLEBASdesc: TStringField;
    GLEBASinicio: TDateField;
    GLEBASfim: TDateField;
    GLEBASsetor: TStringField;
    GLEBASsetorant: TStringField;
    GLEBASsetorpos: TStringField;
    GLEBASclass: TFMTBCDField;
    NEGOCIOid: TIntegerField;
    NEGOCIOcod: TFMTBCDField;
    NEGOCIOdescricao: TStringField;
    NEGOCIOclass: TFMTBCDField;

    procedure FormActivate(Sender: TObject);
    procedure tvArvoreChange(Sender: TObject; Node: TTreeNode);


    procedure Delete1Click(Sender: TObject);
    procedure dbeDescChange(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure tvArvoreMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure MesmoNivel1Click(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
//    procedure Alterar1Click(Sender: TObject);
    procedure tvArvoreEndDrag(Sender, Target: TObject; X, Y: Integer);
    procedure tvArvoreDragDrop(Sender, Source: TObject; X, Y: Integer);
    procedure tvArvoreDragOver(Sender, Source: TObject; X, Y: Integer;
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
    procedure tblGeralCODSetText(Sender: TField;
          const Text: String);
    procedure tblQuaAfterScroll(DataSet: TDataSet);
    procedure DBGQuadrasEnter(Sender: TObject);
    procedure DataSetHistExecute(Sender: TObject);
    procedure NEGOCIOOCIOSetText(Sender: TField; const Text: String);
    procedure SETORESorSetText(Sender: TField; const Text: String);
    procedure GLEBASbaSetText(Sender: TField; const Text: String);
    procedure DataSetHistUpdate(Sender: TObject);
    procedure tvEditaMouseDown(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure tvEditaChange(Sender: TObject; Node: TTreeNode);
    procedure tvEditaEnter(Sender: TObject);
    procedure ExcluiItem1Click(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure PnMenuExit(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);

//    procedure tblMudancaPertinenciaBeforePost(DataSet: TDataSet);


  private
    oQuadras : TAdoFiltroEspecial;
    EditeQuadras, EditePlantas, EditeGeral, workEdite, EditeHist : TArmeEdicao;
    Aplicar : Boolean;
    ListTable : TList;
    PlantioExpandido : Boolean;
    adoPlantio,GerPlano,Areas : TadoDataSet;
    PesqNeg, PesqSet, PesqGle,PesqQua : TStrings;


   procedure PreenchaFiltrosArvore(oPesquisa:TPesquisa);
    procedure tblQuadraBeforePost(DataSet: TDataSet);
    procedure tblQuadraBeforeDelete(DataSet: TDataSet);
    procedure tblGeralNewRecord(DataSet: TDataSet);
   procedure FiltroQuadras(tconta : string);
   procedure Montegrids;
   procedure AtualizeArvoreMestre;
   procedure AtualizeArvore;
   procedure ProcurePaieAtualizeArvoreMestre;
   function Mudanca_de_Pertinencia(Arvore:TTreeView;Destino:TTreeNode):boolean;
   function PegListaHist(oNivel:TObjNivel):TStringList;
   procedure AtualizeTvEdita(oNivel:TObjNivel);
   procedure AltereHistQuadras;
   function PegPLantio(tsetor,tgleba,tqua:string):TStrings;
   function PegPLano(tsetor,tgleba:string):TStrings;
   function PegArea(tsetor,tgleba,tqua:string):tobjArea;
  // function Pegparceria(tgleba:string;tdata:TDateTime):TStrings;

 //
 procedure NEGOCIOocioClassSetText(Sender: TField; const Text: String);
 procedure NEGOCIOocioClassGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

 function TreeStrings:TList;
{ procedure SETORESoresClassSetText(Sender: TField; const Text: String);
 procedure SETORESoresClassGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);}


    { Private declarations }
  public
     recomece : boolean;
    { Public declarations }

  end;

TObjMudou = class(TObject)
  bMark : TBytes;
  mudou : boolean;
  velhopai : string;
  velhadata: TDateTime;
end;


function ProximoParaEssa(Pre_Numconta:string;DataSet:TDataSet):integer;

const
QUA_Q = 0;
DESC_Q = 1;
TAM_NEGOCIO = 2;
TAM_SETOR = 2;
TAM_GLEBA = 4;


var
  frmArvoreSetores_Antigo: TfrmArvoreSetores_Antigo;

implementation

uses  u_dmadofinan,  FrmNovoModelo,ffiltroArvSetores; //Ordene,


{$R *.DFM}


procedure TfrmArvoreSetores_Antigo.FormCreate(Sender: TObject);
var
objNivel : TObjNivel;
objGuarde : TObjDoc;
Campo : TField;
str : string;
begin


{with QrPlantio do
begin
  Params.Clear;

end;}

{$ifndef MLSA}
   ckplano.visible := false;
{$endif}

{$ifdef RENATO}
   ckplano.visible := false;
  // ckparceria.visible := false;
  // ckparceria.Checked := FALSE;
   CKpLANO.Checked := FALSE;
{$endif}
 adoPlantio := TadoDataSet.Create(self);
 GerPlano := TadoDataSet.Create(self);
 areas := TadoDataSet.Create(self);
str :=
'SELECT        plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov, glebas.setor, quadras.gleba, SUM(plantio.quant) AS quant '+
' FROM            plantio, quadras, glebas '+
' WHERE        plantio.qua = quadras.qua AND quadras.gleba = glebas.cod AND (alltrim(dtos(quadras.fim)) = '''') AND (alltrim(dtos(glebas.fim)) = '''') '+
' GROUP BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov '+
' ORDER BY glebas.setor, quadras.gleba, plantio.qua, plantio.cultura, plantio.variedade, plantio.tipomov';

adoPlantio := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',adoPlantio);

GerPLano := DevolveQuery('SELECT * FROM GERPLANO',dmadofinan.PATH_TRABALHO,'',GerPLano);
str :=
' SELECT        areas.qua, glebas.setor, quadras.gleba, areas.ha, areas.air, areas.cent '+
' FROM            areas, quadras, glebas '+
' WHERE        areas.qua = quadras.qua AND quadras.gleba = glebas.cod AND (alltrim(dtos(quadras.fim)) = '''') AND (alltrim(dtos(glebas.fim)) = '''') '+
' ORDER BY glebas.setor, quadras.gleba, areas.qua ';

areas := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',areas);

 PesqNeg := TStringList.Create;
 PesqSet := TStringList.Create;
 PesqGle := TStringList.Create;
 PesqQua := TStringList.Create;

 EditeGeral := nil;
 dsGEral := nil;
 dtData1.DateTime := date;

 oQuadras := TAdoFiltroEspecial.Create(self);
// oPlantas := TAdoFiltroEspecial.Create(self);
 //dsQuadras.DataSet :=  dmTrab.tblQuadras;
 //dsPlantas.DataSet :=  dmTrab.tblPlantio;
 PlantioExpandido := false;


 workEdite := TArmeEdicao.Create(self,nil);
 EditeQuadras := TArmeEdicao.Create(self,dbgQuadras);

 ListTable := Tlist.Create;
// with dmtrab do
// begin

 { NEGOCIO.Name  := 'NEGOCIO';
  SETORES.Name  := 'SETORES';
  GLEBAS.Name := 'GLEBAS';
  tblQua.Name  := 'QUADRAS';
  }
   with NEGOCIO do
   begin
      BeforePost   := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord  := tblGeralNewRecord;
   end;
   with SETORES do
   begin
      //DataBaseName := SETORESores.DataBaseName;
      //TableName := SETORESores.TableName;
     // FieldDefs.Update;
     // FieldDefs.Assign(SETORESores.FieldDefs);
     // IndexDefs.Update;
     // IndexDefs.Assign(SETORESores.IndexDefs);
     // IndexFiles.Clear;
     // IndexFiles.Assign(SETORESores.IndexFiles);
      BeforePost := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord  := tblGeralNewRecord;
   end;
   with GLEBAS do
   begin
     // DataBaseName := GLEBASbas.DataBaseName;
     // TableName := GLEBASbas.TableName;

      //FieldDefs.Update;
     // FieldDefs.Assign(dmTRab.GLEBASbas.FieldDefs);
     // IndexDefs.Update;
     // IndexDefs.Assign(dmTRab.GLEBASbas.IndexDefs);
     // IndexFiles.Clear;
     // IndexFiles.Assign(GLEBASbas.IndexFiles);
      BeforePost := tblQuadraBeforePost;
      BeforeDelete := tblQuadraBeforeDelete;
      onNewRecord  := tblGeralNewRecord;
   end;

 //end;
 with oQuadras do
 begin
  oTable := QUADRAS;//.Name := 'TabQuadra';
  dsQuadras.DataSet :=oTable;
  dsQuadras.DataSet := oTable;
  oTable.BeforePost := tblQuadraBeforePost;
  oTable.BeforeDelete := tblQuadraBeforeDelete;
  //oTable.onNewRecord  := tblGeralNewRecord;
 end;

{ with oPLantas do
 begin
   oTable := QrPLantio;
  oTable.Name :=  'TabPLantas';
  dsPlantas.DataSet := oTable;
 end;
 }

 // OS Objetos de Edicao



 with NEGOCIO do
 begin
    campo := FindField('COD');
    if campo <> nil then
    begin
      campo.onValidate := Valide_CodGeral;
     { with campo as TIntegerField do
      begin

      end;}
      campo.DisplayWidth := 2;
    end;

   campo := FindField('CLASS');
   if campo <> nil then
   begin
     campo.OnSetText := NEGOCIOocioClassSetText;
     campo.onGetText := NEGOCIOocioClassGetText;
     campo.DisplayWidth := 12;
   end;

 end;

 with SETORES do
 begin
   campo := FindField('COD');
    if campo <> nil then
    begin
      campo.onValidate := Valide_CodGeral;
      with campo as TStringField do
      begin
         EditMask := '99';
         onSetTExt := tblGeralCODSetText;
      end;
      campo.DisplayWidth := 2;
    end;

   campo := FindField('CLASS');
   if campo <> nil then
   begin
     campo.OnSetText := NEGOCIOocioClassSetText;
     campo.onGetText := NEGOCIOocioClassGetText;
   end;

   if campo <> nil then campo.DisplayWidth := 12;
 end;

 with GLEBAS do
 begin

    campo := FindField('COD');
    if campo <> nil then
    begin
      campo.onValidate := Valide_CodGeral;
      with campo as TStringField do
      begin
         EditMask := '9999';
         onSetTExt := tblGeralCODSetText;
      end;
      campo.DisplayWidth := 4;
    end;

   campo := FindField('CLASS');
   if campo <> nil then
   begin
     campo.OnSetText := NEGOCIOocioClassSetText;
     campo.onGetText := NEGOCIOocioClassGetText;
   end;

   if campo <> nil then campo.DisplayWidth := 12;
 end;


 with SETORES do
 begin
  // Active := true;
   campo := FindField('CLASS');
   if campo <> nil then
   begin
     campo.OnSetText := NEGOCIOocioClassSetText;
     campo.onGetText := NEGOCIOocioClassGetText;
   end;
  // Active := false;
    if campo <> nil then campo.DisplayWidth := 12;
 end;

 with GLEBAS do
 begin
  // Active := true;
   campo := FindField('CLASS');
   if campo <> nil then
   begin
     campo.OnSetText := NEGOCIOocioClassSetText;
     campo.onGetText := NEGOCIOocioClassGetText;
   end;
  // Active := false;
    if campo <> nil then campo.DisplayWidth := 12;
 end;

 dsSetores.DataSet := SETORES;
 dsCentros.DataSet := GLEBAS;
 dsNegocio.Dataset := NEGOCIO;


 with DBCBCLass_Neg do
 begin
   Sorted := true;
   DataSource := dsNegocio;
   DataField := 'CLASS';
   CharCase := ecuppercase;

   Items.Clear;
   objGuarde := TObjDoc.Create;
   objGuarde.tdoc := inttoStr(0);
   Items.AddObject('            ',OBJguarde);
   objGuarde := TObjDoc.Create;
   objGuarde.tdoc := inttoStr(Items.Count);
   Items.AddObject('LINHA       ',OBJguarde);
   objGuarde := TObjDoc.Create;
   objGuarde.tdoc := inttoStr(Items.Count);
   Items.AddObject('APOIO       ',OBJguarde);
 end;


 NEGOCIO := DevolveQuery('SELECT * FROM NEGOCIO ORDER BY COD',dmadofinan.PATH_CAMPO,'',NEGOCIO);

 ListTable.Add(nil);

 objNivel := TObjNivel.Create;
 with objNivel do
 begin
    oTable  := NEGOCIO;
    ttitulonovo := 'NOVO NEGOCIO';
    tdesc := 'DESCRICAO';
    tcod := 'COD';
    tpai := '';
    ttipo := 'CLASS';
    wcDesc := DBEdit1;
    wcCod := DBEdit2;
    wctIPO := DBCBClass_Neg;
    wcPai := nil;
    DataSource := dsNegocio;
    level := 1;
 end;

 ListTable.Add(objNivel);

 objNivel := TObjNivel.Create;
 with objNivel do
 begin
    oTable  := SETORES;
    ttitulonovo := 'NOVA PEQ.EMPRESA';
    tdesc := 'DESC';
    tcod := 'COD';
    tpai := 'NEGOCIO';
    ttipo := 'CLASS';
    DataSource := dsSetores;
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
    oTable  := GLEBAS;
    ttitulonovo := 'NOVO CENTRO DE RESULTADO';
    tdesc := 'DESC';
    tcod := 'COD';
    tpai := 'SETOR';
    DataSource := DsCentros;
    wcDesc := DBEdit1;
    wcCod := DBEdit2;
    ttipo := 'CLASS';
    wcTipo := DBCBClass_Neg;
    wcPai := DBCBPai_Centro;
    level := 3;
 end;
 ListTable.Add(objNivel);

 objNivel := TObjNivel.Create;
 with objNivel do
 begin
    oTable  := oquadras.oTable;
    ttitulonovo := 'NOVA QUADRA';
    tdesc := 'DESC';
    tcod := 'QUA';
    tpai := 'GLEBA';
    DataSource := DsQuadras;
    wcDesc := DBEdit1;
    wcCod := DBEdit2;
    ttipo := '';
    level := 4;
    wcPai := DBCBPai_Quadra;
   // wcTipo := DBCBClass_Neg;
 end;
 ListTable.Add(objNivel);

 dsGeral := nil;
 EditeGeral := nil;









  MonteGrids;

  oQuadras.DbGrid := DBGQuadras;
  dsQuadras.DataSet.Active := true;
  oQuadras.ConfigureDBGrid;
  dsQuadras.DataSet.Active := true;
  with editeQuadras do
  begin
    Clear;
    Add('');
    Cabecalho[Count-1,0] := DBGQuadras.Columns[QUA_Q].Title.caption ;
    OEdite[Count-1,0] := CrieDBEDit(DBGQuadras.Columns[QUA_Q]);
    with OEdite[Count-1,0] as TDBEdit do
    begin
      Field.onValidate := Valide_Cod;
      with Field as TStringField do
      begin
         EditMask := '999';
      end;
    end;

    Cabecalho[Count-1,1] := DBGQuadras.Columns[DESC_Q].Title.caption ;
    OEdite[Count-1,1] := CrieDBEDit(DBGQuadras.Columns[DESC_Q]);
    ArmeEdicao;
    EPanel.Parent := PnEditar.Parent;
    Top := pnEditar.Top + pnEditar.Height;
    Left := pnEditar.Left + 12;
  end;
with NEGOCIO do
begin
//  active := true;
  if RecordCount = 0 then
  begin
     append;
     FieldbyName('COD').asInteger := 1;
     FieldbyName('DESCRICAO').asString := 'GERAL';
     if not Assigned(NEGOCIO.BeforePost) then
     GraveRegistro(NEGOCIO,dmadoFinan.PATH_CAMPO,NEGOCIO.Name);

     post;
  end;
//  active := false;
end;
dsSetores.DataSet.Active := true;
dsCentros.DataSet.Active := true;
dsQuadras.DataSet.Active := true;

with dbCbPAi_Setor do
begin
 Sorted := true;
 DataSource := dsSetores;
 DataField := 'NEGOCIO';
 CharCase := ecuppercase;
 Field.onSetText := NEGOCIOocioSetText;
end;
Preencha_CbNegocio(TCustomCOmboBox(dbcbPai_Setor)); // funcoes_prev

with dbCbPAi_Centro do
begin
 Sorted := true;
 DataSource := dsCentros;
 DataField := 'SETOR';
 CharCase := ecuppercase;
 Field.onSetText := SETORESorSetText;
end;
Preencha_CbSetores(TCustomCOmboBox(dbcbPai_Centro)); // funcoes_prev

with dbCbPAi_Quadra do
begin
 Sorted := true;
 DataSource := dsQuadras;
 DataField := 'GLEBA';
 CharCase := ecuppercase;
 Field.onSetText := GLEBASbaSetText;
end;
Preencha_CbCentro(TCustomCOmboBox(dbcbPai_Quadra),''); // funcoes_prev

Recomece := true;
end;

procedure TfrmArvoreSetores_Antigo.FormDestroy(Sender: TObject);
begin
 ListTable.Free;
 workEdite.Destroy;
 oQuadras.Destroy;
 //oPlantas.Destroy;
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



procedure TfrmArvoreSetores_Antigo.FormActivate(Sender: TObject);
var
 tcod, tcodgleba  : string;
 i : integer;
 nivel0,nivel1,nivel2, nivel3 : TTreeNode;
 velhoCursor : TCursor;
 objMudou : TobjMudou;
 tret : Boolean;
begin


 if recomece <> true then exit;

 ckDados.TabStop := false;
ckProd.TabStop := false;
ckParceria.TabStop := false;
ckPlano.TabStop := false;
ckHist.TabStop := false;
ckArea.TabStop := false;

 velhoCursor := Screen.Cursor;
 Screen.Cursor := crHourGlass;
 tvArvore.Visible := false;
 tvEdita.Items.clear;
 tvArvore.Items.Clear;
 try

 with NEGOCIO do
 begin
  // if Active = false then
   //   Active := true;
//   IndexDefs.Update;
 //  IndexName := 'INEG1';
 end;

 with SETORES do
 begin
   SETORES := DevolveQuery('SELECT * FROM SETORES WHERE (alltrim(dtos(fim)) = '''')' +
        ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',SETORES);

  // if Active = false then
   //   Active := true;
 //  IndexDefs.Update;
 //  IndexName := 'ISET3';
 end;
 with GLEBAS do
 begin
 ///  if Active = false then
   //   Active := true;
   //IndexDefs.Update;
   //IndexName := 'IGLE2';  // setor+cod
   GLEBAS := DevolveQuery('SELECT * FROM  GLEBAS '+
        ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',GLEBAS);

 end;
 except
   ShowMessage('Erro Carregamenteo  Tabelas Estrutura');
   Screen.Cursor := velhoCursor;
   raise;

 end;

  oQuadras.oTable := DevolveQuery('SELECT * FROM QUADRAS ' +// WHERE (GLEBA = '''+tconta+''') '+
   ' ORDER BY QUA ', // AND ALLTRIM(DTOS(FIM)) = ''''
        dmadofinan.PATH_CAMPO,'',oQuadras.oTable);




 Nivel0 := tvArvore.Items.Add(nil,'Estrutura Organizacional da Empresa');
 PesqNeg.Clear;
 PesqSet.Clear;
 PesqGle.Clear;
 PesqQua.Clear;
 tret := false;
 with frmFiltroArvSetores do
 begin
   if oPesquisa.Pagina['Geral'] <> nil then
   with oPesquisa.Pagina['Geral']   do
   begin
     for i := 0 to NumLinhas - 1 do
     if checked[i] and (variavel[i,0] <> '') then  tret := true;
   end;
   if tret then PreenchaFiltrosArvore(oPesquisa);
 end;


with NEGOCIO do
begin
 First;

 while not(Eof = true)  do
 begin
  if PesqNeg.Count > 0 then
  begin
     if PesqNeg.IndexOf(complete(inttoStr(NEGOCIO.FieldByName('COD').asInteger),2)) = -1 then
     begin
        Next;
        continue;
     end;
  end;
  objMudou := TObjMudou.Create;
  objMudou.bMark := GetBookmark;
  objMudou.mudou := false;
  Nivel1 := tvArvore.Items.AddChildObject(Nivel0,FieldbyName('DESCRICAO').Value,
            objMudou);
   SETORES.Filter  := 'NEGOCIO = '+ NEGOCIO.FieldByName('COD').asString;
   SETORES.Filtered := true;
   //DevolveQuery('SELECT * FROM SETORES WHERE (alltrim(dtos(fim)) = '''') AND NEGOCIO = '+NEGOCIO.FieldByName('COD').asString +
    //    ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',SETORES);
   with SETORES do
   begin

     while not(Eof = true) and (FieldbyName('NEGOCIO').AsInteger = NEGOCIO.FieldByName('COD').asInteger) do
     begin
       if PesqSet.Count > 0 then
       begin
         if PesqSet.IndexOf(SETORES.FieldByName('COD').asString) = -1 then
         begin
            Next;
            continue;
         end;
       end;
     //  if not (FieldbyName('FIM').isNull) then
      // begin
      //   next;
      //   continue;
      // end;
       tcod := FieldByName('COD').Value;
       objMudou := TObjMudou.Create;
       objMudou.bMark := GetBookmark;
       objMudou.mudou := false;
       objMudou.velhopai := inttostr(FieldbyName('NEGOCIO').AsInteger);
       objMudou.velhadata := FieldByName('INICIO').asDAteTIme;
       Nivel2 := tvArvore.Items.AddChildObject(Nivel1,FieldbyName('DESC').Value,
            objMudou);
//      GLEBAS := DevolveQuery('SELECT * FROM  GLEBAS WHERE SETOR = '''+tcod +''''+
  //      ' ORDER BY COD',dmadofinan.PATH_CAMPO,'',GLEBAS);
      GLEBAS.Filter  := 'SETOR = '''+ tcod + '''';
      Glebas.Filtered := true;

       while not(GLEBAS.Eof) and (GLEBAS.FieldbyName('SETOR').AsString = tcod) do
       begin
         if PesqGle.Count > 0 then
         begin
            if PesqGle.IndexOf(GLEBAS.FieldByName('COD').asString) = -1 then
            begin
               GLEBAS.Next;
               continue;
            end;
         end;
         if (GLEBAS.FieldbyName('FIM').AsDateTime < strtodate('01/01/1900') ) then
         begin
            objMudou := TObjMudou.Create;
            objMudou.bMark := GLEBAS.GetBookmark;
            objMudou.mudou := false;
            objMudou.velhopai := tcod;
            objMudou.velhadata := GLEBAS.FieldByName('INICIO').asDAteTIme;
            Nivel3 := tvArvore.Items.AddChildObject(Nivel2,
                  GLEBAS.FieldbyName('DESC').AsString,
                  objMudou);
            Nivel3.ImageIndex := -1;
            Nivel3.SelectedIndex := -1;
         end;
         GLEBAS.Next;
       end;
       Glebas.Filtered := false;
       SETORES.next;
     end;
  end;
  next;
 end;
 SETORES.Filtered := false;

end;

 tvArvore.Visible := true;
 //beDesc.Visible := true;
 Screen.Cursor := velhoCursor;
 recomece := false;

end;

procedure TfrmArvoreSetores_Antigo.PreenchaFiltrosArvore(oPesquisa:TPesquisa);
function CamposSeparados(tsubvalor:string):TStrings;
var
 ind ,i: integer;
begin
 result  := TStringList.Create;
 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    Result.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    Result.add(tsubvalor);

end;

var
i, j : integer;
Campos : TStrings;
tcampo : string;
begin
with oPesquisa.Pagina['Geral']   do
begin
  for i := 0 to NumLinhas - 1 do
  if checked[i] and (variavel[i,0] <> '') then
  begin
    if Campo[i] = 'NEGOCIO' then
    begin
       Campos := CamposSeparados(variavel[i,0]);
       PesqNeg.Clear;
       for j := 0 to Campos.Count - 1 do
       begin
         PesqNeg.Add(Campos[j]);
       end;
    end;
    if Campo[i] = 'SETOR' then
    begin
       Campos := CamposSeparados(variavel[i,0]);
       PesqSet.Clear;
       for j := 0 to Campos.Count - 1 do
       begin
         PesqSet.Add(Campos[j]);
         tcampo := complete(inttostr(NegocioAtual(Campos[j])),2);
         if PesqNeg.IndexOf(tcampo) = - 1 then
         begin
            PesqNeg.Add(tcampo);
         end;
       end;
    end;
    if Campo[i] = 'CENTRO' then
    begin
       Campos := CamposSeparados(variavel[i,0]);
       PesqGle.Clear;
       for j := 0 to Campos.Count - 1 do
       begin
         PesqGle.Add(Campos[j]);
         tcampo := SetorAtual(Campos[j]);
         if PesqSet.IndexOf(tcampo) = - 1 then
         begin
            PesqSet.Add(tcampo);
            tcampo := complete(inttostr(NegocioAtual(tcampo)),2);
            if PesqNeg.IndexOf(tcampo) = - 1 then
            begin
               PesqNeg.Add(tcampo);
            end;
         end;
       end;
    end;
    if Campo[i] = 'QUADRA' then
    begin
       Campos := CamposSeparados(variavel[i,0]);
       PesqQua.Clear;
       for j := 0 to Campos.Count - 1 do
       begin
         PesqQua.Add(Campos[j]);
         tcampo := funcoes_server.Gleba_pela_Data(Campos[j],dtData1.Date);//GlebaAtual(dmTRab,Campos[j],dtData1.Date);
         if PesqGle.IndexOf(tcampo) = - 1 then
         begin
            PesqGle.Add(tcampo);
            tcampo := SetorAtual(tcampo);
            if PesqSet.IndexOf(tcampo) = - 1 then
            begin
               PesqSet.Add(tcampo);
               tcampo := complete(inttostr(NegocioAtual(tcampo)),2);
               if PesqNeg.IndexOf(tcampo) = - 1 then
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

procedure TfrmArvoreSetores_Antigo.dbeDescChange(Sender: TObject);
begin
{ if tvArvore.Selected <> nil then
    if tvArvore.Selected.Text <> TDBEdit(Sender).text then
       tvArvore.Selected.Text := TDBEdit(Sender).text;}

end;


procedure TfrmArvoreSetores_Antigo.MOnteGrids;
begin
 with oQuadras do
 begin
    Campos.AddvALORES('QUA','Quadra',4,FALSE,0);
    Campos.AddValores('DESC','Descrição',25,false,0);
 end;

end;





procedure TfrmArvoreSetores_Antigo.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin


Action := CaFree;
end;

procedure TfrmArvoreSetores_Antigo.tvArvoreMouseDown(Sender: TObject;
  Button: TMouseButton; Shift: TShiftState; X, Y: Integer);

var
ClientPoint, ScreenPoint : TPoint;
begin
  with Sender as TTreeView do
  begin
  if Button = mbRight then
  begin
     if Selected.Data <> nil then
     begin
       popUpMenu1.Items[0].Enabled := true;
       popUpMenu1.Items[1].Enabled := true;
       if  Selected.Level > 2 then
           NivelInferior1.Enabled := false
       else
           NivelInferior1.Enabled := true;
     end
     else
     begin
       popUpMenu1.Items[0].Enabled := true;
       popUpMenu1.Items[1].Enabled := true;
     end;
     ClientPoint.x := x;
     ClientPoint.y := y;
     ScreenPoint := ClientToScreen(ClientPoint);
     PopUpMenu1.Popup(ScreenPoint.x,ScreenPoint.y);
  end;
  end;
end;

procedure TfrmArvoreSetores_Antigo.Delete1Click(Sender: TObject);
var
ant : TTreeNode;
oNivel : TObjNivel;
begin
  if (tvArvore.Selected.Data <> nil)  then //and (PMeuReg(tvProgramas.Selected.Data)^.Arq = 23) then
  with tvArvore.Selected do
  begin
     oNivel := ListTable[Level];
     oNivel.oTable.GotoBookMark(TobjMudou(Data).bMark);
     if HasChildren then
     begin
       ShowMessage('Deletar Sub_Items Antes');
       exit;
        //tvProgramas.Selected.DeleteChildren;
     end
     else
     begin
         if Level = 3  then
         begin
            oQuadras.oTable.AfterScroll := nil;

            FiltroQuadras(oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
            if oQuadras.oTable.RecordCount > 0 then
            begin
               ShowMessage('Deletar as Quadras Antes');
               exit;
            end;
         end;
     end;
     ant := GetPrev;
     oNivel.oTable.Delete;
     if ant = nil then
        ant := GetNext;
     Delete;
     if ant <> nil then
        ant.Selected := true;
  end;
end;










procedure TfrmArvoreSetores_Antigo.tvArvoreChange(Sender: TObject; Node: TTreeNode);
var
oNivel : TObjNivel;
nivel0,nivel1, nivel2 : TTreeNode;
objEdite : TObjEdite;
ListaHist : TStrings;
i : integer;
begin
with Sender as TTreeView do
begin
if tvArvore.Selected.HasChildren then
begin
  dbgQuadras.Visible := false;

end;
if (Node.Data <> nil) then
with tvArvore.Selected do
begin
   if level = 0 then exit;
   ONivel := ListTable[Level];
   oNivel.oTable.Filtered := false;
   oNivel.oTable.GotoBookmark(TobjMudou(Data).bMark);
end
else
begin

  dsGeral := nil;
  EditeGeral := nil;
  exit;
end;

 try

  with workEdite do  Clear;
 // with EditeHist do  Clear;

  AtualizeTvEdita(oNivel);


  with workEdite do
  begin
    Add('');
    OEdite[Count-1,0] := oNivel.wcCod; //objEdite.PwinControl;

    with OEdite[Count-1,0] as TDBEdit do
    begin
        DataSource := nil;
        DataField := oNivel.oTable.FindField(oNivel.tcod).FieldName; //objEdite.pfield.FieldName;
        DataSource := oNivel.DataSource;
        width  :=  6 * (Field.DataSize+2); //objEdite.tam;
        Cabecalho[Count-1,0] := Field.FieldName; //objEdite.pfield.FieldName;
        CharCase := ecuppercase;
     end;
  end;

  with workEdite do
  begin
    Add('');
    OEdite[Count-1,0] := oNivel.wcDesc; //objEdite.PwinControl;

    with OEdite[Count-1,0] as TDBEdit do
    begin
        DataSource := nil;
        DataField :=  oNivel.oTable.FindField(oNivel.tdesc).FieldName;//objEdite.pfield.FieldName;
        DataSource := oNivel.DataSource;
        width  :=  6 * (Field.DataSize+2);
        Cabecalho[Count-1,0] := Field.FieldName; //objEdite.pfield.FieldName;
        CharCase := ecuppercase;
     end;
  end;

  with workEdite do
  begin
    Add('');
    OEdite[Count-1,0] := oNivel.wcTipo; //objEdite.PwinControl;

    with OEdite[Count-1,0] as TDBComboBox do
    begin
        DataSource := nil;
        DataField := oNivel.oTable.FindField(oNivel.ttipo).FieldName; //objEdite.pfield.FieldName;
        DataSource := oNivel.DataSource;
        Cabecalho[Count-1,0] := Field.FieldName; //objEdite.pfield.FieldName;
        CharCase := ecuppercase;
     end;
  end;


  workEdite.ArmeEdicao;
  workEdite.Top := pnEditar.Top + pnEditar.Height;
  workEdite.Left := pnEditar.Left + 12;
  workEdite.EPanel.Ds := oNivel.DataSource;

  EditeGeral := workEdite;
  dsGEral := oNivel.DataSource;

  with tvArvore.Selected do
   begin
      if Level = (ListTable.Count-2) then
      begin
         oQuadras.oTable.AfterScroll := nil;

         FiltroQuadras(oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
         DBGQuadras.Visible := true;
         DBGQuadras.Refresh;
       end;
    end;

 except
    raise;
 end

end;


end;




procedure TfrmArvoreSetores_Antigo.tblQuadraBeforePost(DataSet: TDataSet);
var
oNivel :TObjNivel;
objMudou : TObjMudou;
pai_atual, tavo : string;
tliteral : string;
begin
 if (tvArvore.Selected = nil) or (tvArvore.Selected.Data = nil) then
 begin
    dataset.cancel;
    exit;
 end;

 with tvArvore.Selected do
 begin
   oNivel := TObjNivel(ListTable[Level]);
   objMudou :=  TobjMudou(Data);
   with oNivel do
   begin
     //oTable.GotoBookmark(objMudou.bMark);
     pai_atual := otable.FieldbyName(tcod).asString;
   end;
   tavo := TobjMudou(Data).velhopai;
 end;


 if Dataset.State in [dsEdit] then
    tliteral := 'Confirma Edição?'
 else
    tliteral := 'Confirma Inclusão?';


 if not (MessageDlg(tliteral,mtConfirmation,[mbYes,mbNo],0) = mrYes) then
 begin
     DataSet.Cancel;
     Abort;
 end;

 if (DataSet.State in [dsEdit]) and ( ( uppercase((DataSet as TadoDataSet).Name) = 'NEGOCIO') or
    ( uppercase((DataSet as TadoDataSet).Name) = 'SETORES') or (uppercase((DataSet as TadoDataSet).Name ) = 'GLEBAS')  )  then
 begin
     AtualizeArvoreMestre;
     AtualizeArvore;
 end
 else
    if ( UPPERCASE((DataSet as TadoDataSet).Name) = 'QUADRAS')  then
    begin
      if (DataSet.State in [dsinsert]) then
      begin
        // BeforePostGereMax_Id(DataSet);
         with DataSet as TadoDataSet do
         begin
            fieldbyName('INICIO').asDAteTime := dtData1.Date;
            fieldbyName('GLEBA').asString := pai_Atual;
            fieldbyName('SETOR').asString := Setor_Pela_Data(fieldbyName('GLEBA').asString,
                                   fieldbyName('INICIO').asDAteTime);//SetorAtualData(fieldbyName('GLEBA').asString,
                                   //fieldbyName('INICIO').asDAteTime);
         end;
    end;
 end;

 GraveRegistro(DataSet,dmadoFinan.PATH_CAMPO,(DataSet as TadoDataSet).Name);


end;





procedure TfrmArvoreSetores_Antigo.tblQuadraBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusão?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then
  begin
     DataSet.Cancel;
     Abort;
  end;
  if (uppercase(DataSet.Name) = 'QUADRAS')  then
  begin
     if DataSet.FieldByName('FIM').AsDateTime < strtodate('01/01/1990') then
     begin
       adoPlantio.Filter := 'QUA = '''+DataSet.FieldByName('QUA').AsString+'''';
       adoPlantio.Filtered := true;
       if adoPlantio.RecordCount > 0  then
       begin
          ShowMessage('Existe Link com PLantas! (delete-os antes) ');
          DataSet.Cancel;
          Abort;
          exit;
       end;
     end;
  end;
  DeleteRegistro(DataSet,dmadoFinan.PATH_CAMPO,(DataSet as TadoDataSet).Name);
end;

procedure TfrmArvoreSetores_Antigo.FiltroQuadras(tconta:string);
var

i,j : integer;

bMark :TBookMark;
begin

 with oQuadras do
 begin

     otable.DisableControls;
  end;

 if (tconta = null ) then exit;

// oQuadras.oTable := DevolveQuery('SELECT * FROM QUADRAS WHERE (GLEBA = '''+tconta+''') '+
 //  ' ORDER BY QUA ', // AND ALLTRIM(DTOS(FIM)) = ''''
  //      dmadofinan.PATH_CAMPO,'',oQuadras.oTable);
 oQuadras.oTable.Sort := 'QUA';
 oQuadras.oTable.Filter := '(GLEBA = '''+tconta+''') AND (FIM  < #01/01/1990#)';
 oQuadras.oTable.Filtered := true;

 with oQuadras do
 begin
   oTable.EnableControls;
 end;

end;

//function TfrmArvoreSetores.Pegparceria(tgleba:string;tdata:TDateTime):TStrings;

//end;

function TfrmArvoreSetores_Antigo.PegPLantio(tsetor,tgleba,tqua:string):TStrings;
var
ind, indvar : integer;
objPlantio : TobjPlantio;
oList : TStrings;
strfiltro : string;
begin
//retomar .... junho 2013

 result := TStringList.Create;
 if tsetor = '' then
    if tgleba = '' then tgleba := Gleba_Pela_Data(tqua,dtData1.DateTime);
strfiltro := '';
if (tqua <> '')  then
   strfiltro := 'QUA = '''+tqua+''''
else if (tgleba <> '') then
   strfiltro := 'GLEBA = '''+tgleba+''''
else if (tsetor <> '') then
   strfiltro := 'SETOR = '''+tsetor+'''';

if (strfiltro <> '') then
begin
   adoPlantio.Filter := strfiltro;
   adoPlantio.Filtered := true;
end
else
  adoPlantio.Filtered := false;

with adoPlantio do
  while not(Eof = true) // and
          //  (fieldbyname('QUA').asString = dmTrab.tblQuadras.fieldbyName('QUA').asString)
  do begin
     if fieldbyname('CULTURA').isNull  then
     begin
        next;
        continue;
     end;
     ind := result.IndexOf(fieldbyname('CULTURA').asString);
     if ind = -1 then
     begin
        result.AddObject(fieldbyname('CULTURA').asString,TStringList.Create);
        ind := result.Count - 1;
     end;
     oList := TStringList((result as TStringList).Objects[ind]);
     indvar := oList.IndexOf(FieldByName('VARIEDADE').asString);
     if indVar = -1 then
     begin
        objPLantio := TobjPLantio.Create;
        with objPlantio do begin
           Quant := 0;
           Novos := 0;
           Maduros := 0;
           NomeVariedade  :=  VariedadeCulturaDesc(FieldByName('VARIEDADE').asString,FieldByName('CULTURA').asString);
        end;
        oList.AddObject(FieldByName('VARIEDADE').asString,objPLantio);
        indVar := oList.IndexOf(FieldByName('VARIEDADE').asString);
     end;
     with oList.objects[indvar] as TobjPLantio do
     begin
        if fieldByName('TipoMov').asString = 'E' then
            QUANT := QUANT + FieldbyName('QUANT').asFloat
        else
           if fieldByName('TipoMov').asString = 'S' then
              QUANT := QUANT - FieldbyName('QUANT').asFloat;
      end;
      result.Objects[ind] := oList;
      next;
  end;

end;


function TfrmArvoreSetores_Antigo.PegPLano(tsetor,tgleba:string):TStrings;
var
ind, indvar : integer;
objplano : TobjPlano;
oList : TStrings;
strfiltro : string;
begin
//retomar .... junho 2013
 result := TStringList.Create;
 if tsetor = '' then
    tsetor := SetorAtual(tgleba);
 strfiltro := '';
 if (tgleba <> '') then
    strfiltro := 'CENTRO = '''+tgleba+''''
 else if tsetor <> '' then
    strfiltro := 'SETOR = '''+tsetor+'''';
if (strfiltro <> '') then
begin
   Gerplano.Filter := strfiltro;
   Gerplano.Filtered := true;
end
else
   Gerplano.Filtered := false;


 with Gerplano do
 begin
  // if not active then active := true;
   if eof and bof then exit;
   if tgleba <> '' then
   begin
     while not(Eof = true) and
         (fieldbyname('CENTRO').asString  = tGleba) do
     begin
         if fieldbyname('NUMMOD').isNull then
         begin
           next;
           continue;
         end;
         ind := result.IndexOf(fieldbyname('NUMMOD').asString);
         if ind = -1 then
         begin
            result.AddObject(fieldbyname('NUMMOD').asString,TStringList.Create);
            ind := result.Count - 1;
         end;
         oList := TStringList((result as TStringList).Objects[ind]);
         indvar := oList.IndexOf(FieldByName('CODSER').asString);
         if indVar = -1 then
         begin
            objPLano := TobjPlano.Create;
            with objPlano do begin
              Descricao  :=  ServicoDesc(FieldByName('CODSER').asString);
              Unid       :=  ServicoUnid(FieldByName('CODSER').asString);
           end;
           oList.AddObject(FieldByName('CODSER').asString,objPLano);
           result.Objects[ind] := oList;
         end;
         next;
     end;
   end
   else
   begin
     while not(Eof = true)  do
     begin
         if fieldbyname('NUMMOD').isNull then
         begin
           next;
           continue;
         end;
         ind := result.IndexOf(fieldbyname('NUMMOD').asString);
         if ind = -1 then
         begin
            result.AddObject(fieldbyname('NUMMOD').asString,TStringList.Create);
            ind := result.Count - 1;
         end;
         oList := TStringList((result as TStringList).Objects[ind]);
         indvar := oList.IndexOf(FieldByName('CENTRO').asString);
         if indVar = -1 then
         begin
            objPLano := TobjPlano.Create;
            with objPlano do begin
              Descricao  :=  FieldByName('CENTRO').asString;
              Unid       :=  '';
           end;
           oList.AddObject(FieldByName('CENTRO').asString,objPLano);
           result.Objects[ind] := oList;
         end;
         next;
     end;
   end;

 end;
end;



function TfrmArvoreSetores_Antigo.PegArea(tsetor,tgleba,tqua:string):tobjArea;
var
ind, indvar : integer;
strfiltro : string;
begin
 //retomar .... junho 2013
 result := TObjArea.Create;
 with result do
 begin
   HA := 0;
   AIR := 0;
   CENT := 0;
 end;
 if tsetor = '' then
    if tgleba = '' then tgleba := Gleba_Pela_Data(tqua,dtData1.DateTime);

 if tsetor = '' then
    if tgleba = '' then tgleba := Gleba_Pela_Data(tqua,dtData1.DateTime);
strfiltro := '';
if (tqua <> '')  then
   strfiltro := 'QUA = '''+tqua+''''
else if (tgleba <> '') then
   strfiltro := 'GLEBA = '''+tgleba+''''
else if (tsetor <> '') then
   strfiltro := 'SETOR = '''+tsetor+'''';

if (strfiltro <> '') then
begin
   areas.Filter := strfiltro;
   areas.Filtered := true;
end
else
  areas.Filtered := false;

 with areas do
 begin
     while not eof do
     begin
      with result do
      begin
        HA := HA + FieldbyName('HA').asFloat;
        AIR := AIR + FieldbyName('AIR').asFloat;
        CENT := CENT + FieldbyName('CENT').asFloat;
        if CENT > 99 then
        begin
           AIR  := AIR + int(CENT / 100);
           CENT := (trunc(CENT) mod 100);
        end;
        if AIR > 99 then
        begin
           HA  := HA + int(AIR / 100);
           AIR := (trunc(AIR) mod 100);
        end;
      end;
      next;
     end;
 end;
end;





procedure TfrmArvoreSetores_Antigo.AtualizeArvore;
var
node0,node1 : TTreeNode;
i : integer;
ObjEdite : TObjEdite;
DSource : TDataSource;
begin
  if tvEdita.Selected = nil then exit;
  Node0 := tvEdita.Selected;
  while Node0.Parent <> nil do
  begin
      node0 := Node0.Parent;
  end;
  if (Node0 <> nil) and (node0.Data <> nil) and (TObject(Node0.Data).ClassName = 'TDataSource')  then
  begin
     DSource := TDataSource(node0.Data);
     if DSource.Name = 'DsQuadras' then exit;
     node1 := Node0.getFirstChild;
     while node1 <> nil do
     begin
        if (node1.Data <> nil)  then

           if TObjEdite(node1.Data).pfield.FieldName <> 'CLASS' then
               Node1.Text := TObjEdite(node1.Data).pfield.FieldName +':'+TObjEdite(node1.Data).pfield.Text
           else
              Node1.Text := TObjEdite(node1.Data).pfield.Text;
         Node1 := Node1.GetNextSibling;
    end;

  end;

end;

procedure TfrmArvoreSetores_Antigo.AtualizeArvoreMestre;
var
oNivel : TObjNivel;
node0 : TTreeNode;
begin
  if tvArvore.Selected = nil then exit;
  Node0 := tvArvore.Selected;
  if (Node0 <> nil) and (node0.Data <> nil) then
  begin
      oNivel := TObjNivel(ListTable[Node0.Level]);
      Node0.Text := oNivel.oTable.FieldByName(oNivel.tdesc).asString;
  end;
end;

procedure TfrmArvoreSetores_Antigo.tvArvoreEndDrag(Sender, Target: TObject; X,
  Y: Integer);
var
 Destino: TTreeNode;
 HT: THitTests;

begin
  if target = nil then exit;

end;


// Drag -> Para Valer o dragmode tem que estar em [dmAutomatic]
// O dragover tem que aceitar o drag
procedure TfrmArvoreSetores_Antigo.tvArvoreDragDrop(Sender, Source: TObject; X,
  Y: Integer);
var
  AnItem: TTreeNode;
  AttachMode: TNodeAttachMode;
  HT: THitTests;
begin
  if TvArvore.Selected = nil then Exit;
  HT := TvArvore.GetHitTestInfoAt(X, Y);
  AnItem := TvArvore.GetNodeAt(X, Y);
  if (Mudanca_de_Pertinencia(tvArvore,AnItem) = false) then
  begin
     exit;
  end;

  if (HT - [htOnItem,htonIcon] <> HT) then
  begin
    if (htOnItem in HT) or (htOnIcon in HT) then AttachMode := naAddChild;
    tvArvore.Selected.MoveTo(AnItem, AttachMode);
  end;


end;

procedure TfrmArvoreSetores_Antigo.tvArvoreDragOver(Sender, Source: TObject; X,
  Y: Integer; State: TDragState; var Accept: Boolean);
var
  HT: THitTests;
  Destino: TTreeNode;
  oNivel :TObjNivel;
  objMudou : TObjMudou;
  tnovopai : string;

begin

 accept := false;
 HT := TvArvore.GetHitTestInfoAt(X, Y);
 if (HT - [htOnItem,htonIcon] <> HT) then
 begin
    if ((htOnItem in HT) or (htOnIcon in HT) )  then Destino  := TvArvore.GetNodeAt(X, Y);
    if (Destino <> nil)  then
    begin

        if (Destino.Level + 1)  = tvArvore.Selected.Level then
        begin
            oNivel := TObjNivel(ListTable[Destino.Level]);
            oNivel.otable.GotoBookmark(TobjMudou(Destino.Data).bMark);
            tnovopai := oNivel.otable.FieldbyName(onivel.tcod).asString;
            oNivel := TObjNivel(ListTable[tvArvore.selected.Level]);
            with oNivel do
            begin
               objMudou := TobjMudou(tvArvore.selected.Data);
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


function TfrmArvoreSetores_Antigo.Mudanca_de_Pertinencia(Arvore:TTreeView;Destino:TTreeNode):boolean;
var
i : integer;
tnode : TTreeNode;
oNivel :TObjNivel;
objMudou : TObjMudou;
tnovopai, descricao, codigo : string;
tbeforepost : TDataSetNotifyEvent;
begin
 result := false;




 try

 if (Destino.Level + 1) <>  tvArvore.selected.Level then
    exit;

 oNivel := TObjNivel(ListTable[Destino.Level]);
 oNivel.otable.GotoBookmark(TobjMudou(Destino.Data).bMark);
 tnovopai := oNivel.otable.FieldbyName(onivel.tcod).asString;

 oNivel := TObjNivel(ListTable[tvArvore.selected.Level]);

 with oNivel do
 begin
     objMudou := TobjMudou(tvArvore.selected.Data);
     if objMudou.velhopai = tnovopai then
     begin
        result := false;
                exit;
     end;
     if formatdatetime('yyyymm',objMudou.velhadata) >=
        formatdatetime('yyyymm',dtData1.Date) then
     begin
         result := false;
         exit;
     end;

     if not(MessageDlg('Confirma ?',mtConfirmation,[mbYes,mbNo],0) = mrYes) then exit;

     oTable.GotoBookmark(objMudou.bMark);
     tbeforepost := oTable.beforePost;
     oTable.beforePost := nil;

     if formatdatetime('yyyymm',objMudou.velhadata) =
        formatdatetime('yyyymm',dtData1.Date) then
     begin
        // s'o muda o pai -> permanece a mesma data
        oTable.edit;
        oTable.FieldbyName(tpai).asString := tnovoPai;
        if not Assigned(otable.BeforePost) then
        begin
           GraveRegistro(otable,dmadoFinan.PATH_CAMPO,otable.Name);

        end;
        oTable.post;
     end
     else
     begin
        with otable do
        begin
          edit;
          FieldbyName('FIM').asDateTime := (dtdata1.Date - 1);
          descricao := FieldByName(tdesc).asString;
          codigo := FieldByName(tcod).asString;
          if not Assigned(otable.BeforePost) then
          begin
             GraveRegistro(otable,dmadoFinan.PATH_CAMPO,otable.Name);

          end;
          post;
          Append;
          FieldbyName(tcod).asString := codigo;
          FieldbyName(tdesc).asString := descricao;
          FieldbyName('INICIO').asDateTime := dtdata1.Date;
          FieldbyName(tpai).asString := tnovopai;
          if not Assigned(otable.BeforePost) then
          begin
            GraveRegistro(otable,dmadoFinan.PATH_CAMPO,otable.Name);

          end;
          post;
        end;
     end;
     objMudou.bMark := oTable.GetBookMark;
     objMudou.velhoPai  := tnovopai;
     objMudou.velhadata := dtdata1.Date;
     tvArvore.selected.Data := objmudou;
     oTable.beforePost := tbeforepost ;
 end;
 result := true;
 except
   result := false;
 end;
end;


procedure TfrmArvoreSetores_Antigo.NEGOCIOocioClassSetText(Sender: TField; const Text: String);
begin
  if DBCBClass_Neg.Items.IndexOf(Text) <> -1 then
     (Sender as TFMTBCDField).value := strtoint(TObjDoc(DBCBClass_Neg.Items.Objects[DBCBClass_Neg.Items.IndexOf(Text)]).tdoc)
  else
     (Sender as TFMTBCDField).value := 0;

end;

procedure TfrmArvoreSetores_Antigo.NEGOCIOocioClassGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
var
i : integer;
begin
    Text := '';
    for i := 0 to DBCBClass_Neg.Items.Count - 1 do
    begin
        if (Sender as TBCDField).value  = strtofloat(TObjDoc(DBCBClass_Neg.Items.Objects[i]).tdoc)
        then
        begin
           text :=  DBCBClass_Neg.Items[i];
           break;
        end;
    end;
end;



procedure TfrmArvoreSetores_Antigo.DataSetInsert1Execute(Sender: TObject);
begin
 if EditeGeral <> nil then
 begin
    EditeGeral.Inserte;
    dsGeral.Dataset.Insert;
 end;

end;




procedure TfrmArvoreSetores_Antigo.DataSetInsert1Update(Sender: TObject);
begin
if (dsGeral <> nil) and (dsGeral.Dataset <> nil) and
    ( uppercase((dsGeral.Dataset as TadoDataSet).Name) = 'QUADRAS') then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
else
   (Sender as TAction).enabled := false;
end;







procedure TfrmArvoreSetores_Antigo.DataSetEdit1Execute(Sender: TObject);
begin
 if EditeGeral <> nil then
 begin
    EditeGeral.Edite;
    dsGeral.Dataset.Edit;
 end;

end;



procedure TfrmArvoreSetores_Antigo.DataSetDelete1Execute(Sender: TObject);
begin
  dsGeral.Dataset.delete;
end;

procedure TfrmArvoreSetores_Antigo.DataSetDelete1Update(Sender: TObject);
begin
 if (dsGeral <> nil) and (dsGeral.Dataset <> nil) and
    ( uppercase((dsGeral.Dataset as TadoDataSet).Name) = 'QUADRAS') then
    (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
            and not (dsGeral.DataSet.Bof and dsGeral.DataSet.Eof)
 else
    (Sender as TAction).enabled := false;


end;

procedure TfrmArvoreSetores_Antigo.DataSetPost1Execute(Sender: TObject);
begin

 if dsGeral.Dataset.State in [ dsInsert,dsEdit ] then
   try
     if not Assigned(dsGeral.Dataset.BeforePost) then
     begin
        GraveRegistro(dsGeral.Dataset,dmadofinan.PATH_TRABALHO,dsGeral.Dataset.Name);

     end;
     dsGeral.Dataset.Post;
   except
     dsGeral.DataSet.Cancel;
    end
    else
       dsGeral.Dataset.Cancel;

end;

procedure TfrmArvoreSetores_Antigo.DataSetPost1Update(Sender: TObject);
begin
   if (EditeGeral <> nil) and (dsGeral <> nil) and (dsGeral.Dataset <> nil)  then
     (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
        and  (dsGeral.DataSet.State in dsEditModes)
   else
     (Sender as TAction).enabled := false;
end;

procedure TfrmArvoreSetores_Antigo.DataSetCancel1Execute(Sender: TObject);
begin
  dsGeral.Dataset.Cancel;
end;


procedure TfrmArvoreSetores_Antigo.DataSetCancel1Update(Sender: TObject);
begin
 if (dsGeral <> nil) and (EditeGeral <> nil) and (dsGeral.Dataset <> nil) then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
        and  (dsGeral.DataSet.State in dsEditModes)
else
   (Sender as TAction).enabled := false;


end;

procedure TfrmArvoreSetores_Antigo.tbaplicarUpdate(Sender: TObject);
begin
    (Sender as TAction).enabled := false;
end;




procedure TfrmArvoreSetores_Antigo.DataSetEdit1Update(Sender: TObject);
begin
if (dsGeral <> nil) and (dsGeral.Dataset <> nil)
then
   (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
else
   (Sender as TAction).enabled := false;

end;

procedure TfrmArvoreSetores_Antigo.SairUpdate(Sender: TObject);
begin
if (dsGeral = nil) then
  (Sender as TAction).enabled := true
else
begin
   if (((DsGeral.DataSet) <> nil) and (not (dsGeral.DataSet.state in [dsBrowse])))
       then
      (Sender as TAction).enabled := false
   else
      (Sender as TAction).enabled := true;
end;

end;

procedure TfrmArvoreSetores_Antigo.SairExecute(Sender: TObject);
begin
Close;
end;

procedure TfrmArvoreSetores_Antigo.tvArvoreEnter(Sender: TObject);
var
oNivel : TObjNivel;
begin

with Sender as TTreeView do
begin

if tvarvore.Selected = nil then
begin
   TvEdita.Items.Clear;
   dsGeral := nil;
   editeGeral := nil;
   exit;

end
else
begin

 with tvArvore.Selected do
 begin

   if Level = 0 then exit;
   ONivel := ListTable[Level];
   oNivel.oTable.GotoBookmark(TobjMudou(Data).bMark);
   AtualizeTvEdita(oNivel);
 end;

 EditeGeral := workEdite;
 dsGEral := oNivel.DataSource;
end;


end;
end;


procedure TfrmArvoreSetores_Antigo.tsQuadrasEnter(Sender: TObject);
begin
  dsGeral := dsQuadras;
  EditeGeral := EditeQuadras;
 //
 oQuadras.oTable.AfterScroll := tblQuaAfterScroll;
end;

procedure TfrmArvoreSetores_Antigo.AtualizeTvEdita(oNivel:TobjNivel);
var
//oNivel : TObjNivel;
nivel0,nivel1,nivel1Plano, nivel2,nivel3, NivelHist,NivelHist2, NivelCult, NivelPlano, nivelcampo : TTreeNode;
objEdite : TObjEdite;
ListaHist, ListaVar : TStrings;
i,j : integer;
tlinha, tcampo : string;
tot : double;
lbtexto: TLabel;
objArea : TobjArea;
begin
  if (oNivel.Level = 0) then exit;
  lbTexto := TLabel.Create(self);

  lbTexto.Visible := false;

  lbTexto.AutoSize := true;

  TvEdita.Items.Clear;
  Nivel0 := tvEdita.Items.AddObject(nil,'Display',oNivel.DataSource);
  Nivel0.Expand(true);

  if ckDados.checked then
  begin
     NivelCampo := tvEdita.Items.AddChild(Nivel0,'Campos'); //ObjEdite.pfield.text,nil);
     Nivel1 := tvEdita.Items.AddChildObject(NivelCampo,oNivel.tcod+':'+oNivel.oTable.Fieldbyname(oNivel.tcod).asString,nil);
     Nivel1 := tvEdita.Items.AddChildObject(NivelCampo,oNivel.tdesc+':'+ oNivel.oTable.Fieldbyname(oNivel.tdesc).asString,nil);
     if (oNivel.Level <> 4) then
        Nivel1 := tvEdita.Items.AddChildObject(NivelCampo,oNivel.oTable.FindField(oNivel.ttipo).text,nil); //ObjEdite.pfield.text,nil);
  end;
  if ((oNivel.Level = 2) or (oNivel.Level = 3) or (oNivel.Level = 4)) and
     ckHist.checked then
  begin
    NivelHist := tvEdita.Items.AddChild(Nivel0,'Historico Mudanças'); //ObjEdite.pfield.text,nil);
    ListaHist := PegListaHist(oNivel);
    for i := 0 to ListaHist.Count - 1 do
    begin
      NivelHist2 := tvEdita.Items.AddChildObject(NivelHist,
           ListaHist.Strings[i],ListaHist.Objects[i]); //ObjEdite.pfield.text,nil);
    end;
    NivelHist.Collapse(true);

    ListaHist.Free;
  end;
  if (oNivel.Level = 3) and ckParceria.checked then
  begin
    ListaHist := DadosParceiro(oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'',dtData1.Date);
    if ListaHist.Count  > 0 then
    begin
      tlinha := '';
      for i := 0 to ListaHist.Count - 1 do
      begin
         tlinha := tlinha + ListaHist.Strings[i] + '  ';
      end;
      Nivel1 := tvEdita.Items.AddChild(Nivel0,'Parceiro Agrícola:'+tlinha); //ObjEdite.pfield.text,nil);
      {tlinha := '';
      for i := 0 to ListaHist.Count - 1 do
      begin
         tlinha := tlinha + ListaHist.Strings[i] + '  ';
      end;
      Nivel2 := tvEdita.Items.AddChildObject(Nivel1,
           tlinha,nil);}
    end;

    ListaHist.Free;

  end;
  if  ((oNivel.Level = 2) or (oNivel.Level = 3) or (oNivel.Level = 4))
     then
  begin
    objArea := nil;
    ListaHist := nil;
    if oNivel.level = 3 then
    begin
       if ckProd.checked then
          ListaHist := PegPLantio('',oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'');
       if ckArea.checked then
          objArea :=   PegArea('',oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'');
    end
    else
    if oNivel.level = 2 then
    begin
       if ckProd.checked then
          ListaHist := PegPLantio(oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'','');
       if ckArea.checked then
          objArea   := PegArea(oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'','');
    end
    else
      if oNivel.level = 4 then
      begin
         if ckProd.checked then
            ListaHist := PegPLantio('','',oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
          if ckArea.checked then
            objArea   := PegArea('','',oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
      end;
    if ckArea.checked and (objArea <> nil) and ( (objArea.Ha <> 0) or (objArea.Air <> 0) or (objArea.Cent <> 0)) then
       Nivel1 := tvEdita.Items.AddChild(Nivel0,
        'Area(ha):'+ complete(floattostrf(objArea.Ha,ffnumber,6,0),6) +
           ':'+ ConvertaStrZero(floattostrf(objArea.Air,ffnumber,2,0),2) +
           ':'+ ConvertaStrZero(floattostrf(objArea.Cent,ffnumber,2,0),2)) ;

    if ckProd.checked and (ListaHist.Count > 0)  then
    begin
      Nivel1 := tvEdita.Items.AddChild(Nivel0,'Plantio'); //ObjEdite.pfield.text,nil);
      for i := 0 to ListaHist.Count - 1 do
      begin
        tot := 0;
        NivelCult := tvEdita.Items.AddChildObject(Nivel1,
             CulturaDesc(ListaHist.Strings[i]) , nil); //ObjEdite.pfield.text,nil);
        ListaVar := TStringList(ListaHist.Objects[i]);
        for j := 0 to ListaVar.Count - 1 do
        begin
           if TObjPLantio(ListaVar.Objects[j]).Quant <> 0 then
           begin
             lbtexto.Alignment := taLeftJustify;
             lbTexto.caption := trim(TObjPLantio(ListaVar.Objects[j]).NomeVariedade);
             while lbTexto.Width < 120 do
                 lbTexto.caption := lbTexto.caption + ' ';
             tlinha := lbTexto.caption;
             lbtexto.Caption := complete(floattostrf(TobjPlantio(ListaVar.Objects[j]).Quant,ffnumber,7,0),7);
             while lbTexto.Width < 42 do
                 lbTexto.caption := ' '+lbTexto.caption;
             lbtexto.Alignment := taRightJustify;
             tlinha := tlinha + lbTexto.caption;
             Nivel3 := tvEdita.Items.AddChildObject(NivelCult,
                 tlinha , nil);
             tot := tot + TObjPLantio(ListaVar.Objects[j]).Quant;
           end;

        end;
        if tot <> 0 then
        begin
          lbtexto.Alignment := taLeftJustify;
          lbTexto.caption := trim(NivelCult.Text);
          while lbTexto.Width < 120 do
                 lbTexto.caption := lbTexto.caption + ' ';

          tlinha := lbTexto.caption;
          lbtexto.Caption := complete(trim(floattostrf(tot,ffnumber,7,0)),7);
          while lbTexto.Width < 42 do
               lbTexto.caption := ' '+lbTexto.caption;
          lbtexto.Alignment := taRightJustify;
          tlinha := tlinha + lbTexto.caption;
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
      Nivel1.Collapse(true);
    end;
  end;
  if ckPlano.Visible and ( (oNivel.Level = 2) or (oNivel.Level = 3)) and ckPlano.Checked then
  begin
    if oNivel.level = 2 then
       ListaHist := PegPLano(oNivel.oTable.Fieldbyname(oNivel.tcod).asString,'')
    else
       ListaHist := PegPLano('',oNivel.oTable.Fieldbyname(oNivel.tcod).asString);
    if ListaHist.Count > 0 then
    begin
      Nivel1Plano := tvEdita.Items.AddChild(Nivel0,'Plano Gerencial'); //ObjEdite.pfield.text,nil);

      for i := 0 to ListaHist.Count - 1 do
      begin
         tlinha := trim(CulturaDesc(ModeloCultura(ListaHist.Strings[i])));
         tcampo := trim(ModeloNatureza(ListaHist.Strings[i]));
         if (tcampo <> '') and (tlinha <> '') then
            tcampo := tcampo + ':'+ tlinha
         else if (tlinha <> '') then
            tcampo :=  tlinha;
         tlinha := trim(ModeloDesc(ListaHist.Strings[i]));
         tlinha := tlinha + ' ('+tcampo+')';
         NivelPlano := tvEdita.Items.AddChildObject(Nivel1Plano,
            tlinha , nil);
         if (oNivel.Level = 2) then NivelPlano.Expand(false);
         ListaVar := TStringList(ListaHist.Objects[i]);
         for j := 0 to ListaVar.Count - 1 do
         begin
           lbtexto.Alignment := taLeftJustify;
           lbTexto.caption := trim(TObjPlano(ListaVar.Objects[j]).Descricao);
           while lbTexto.Width < 220 do
                 lbTexto.caption := lbTexto.caption + ' ';
           tlinha := lbTexto.caption;
           lbtexto.Caption := TobjPlano(ListaVar.Objects[j]).Unid;
           tlinha := tlinha + lbTexto.caption;
           Nivel3 := tvEdita.Items.AddChildObject(NivelPlano,
                 tlinha , nil);
         end;
         if (oNivel.Level = 2) then  Nivelplano.Expanded := false
         else
           Nivelplano.Expanded := true;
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
    {if Nivel1 <> nil then
       Nivel1.Expand(true);}
  end;

  Nivel0.Expanded := true;
  if NivelHist <> nil then
     NivelHist.Collapse(true);

  {if (NivelPlano <> nil) and (oNivel.Level = 2) then
     Nivelplano.Collapse(true);}
  if NivelCult <> nil then
     NivelCult.Collapse(true);
  lbTexto.Free;
end;


procedure TfrmArvoreSetores_Antigo.Valide_Cod(Sender: TField);
function EmissorExiste(tcampo:string):Boolean;
var
{BMark : TBookMark;
tindexName : string;
tativo : boolean;}
  arrayjson : TJSonArray;

begin
result := false;

   arrayjson := GenericoPesquisaCampo('Select QUA FROM QUADRAS WHERE QUA = '''+tcampo+'''',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
end;


begin
  with Sender as TStringField do
  begin
     if value = '' then begin
        //raise;;// EInvalidOp.CreateFmt('Codigo é necessário',[]);
        exit;
     end;

     if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value) = true ) then
     begin
        raise EInvalidOp.CreateFmt('Codigo já Existe',[]);
     end;
  end;

end;



procedure TfrmArvoreSetores_Antigo.Valide_CodGeral(Sender: TField);
function EmissorExiste(tcampo:string; oTable : TAdoDataSet):Boolean;
var
  arrayjson : TJSonArray;
begin

if copy(uppercase(oTable.Name),1,4) = 'NEGO' then
begin
   arrayjson := GenericoPesquisaCampo('Select COD FROM NEGOCIO WHERE COD = '+tcampo,
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
end else
if copy(uppercase(oTable.Name),1,4) = 'SETO' then
begin
   arrayjson := GenericoPesquisaCampo('Select COD FROM SETORES WHERE COD = '''+tcampo+'''',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;
end else
if copy(uppercase(oTable.Name),1,4) = 'GLEB' then
begin
   arrayjson := GenericoPesquisaCampo('Select COD FROM GLEBAS WHERE COD = '''+tcampo+'''',
             DmAdofinan.PATH_TRABALHO);
   if (arrayjson.Size = 0) then
       result := false
   else
       result := true;

end else
begin
 result := false;
end;
end;


begin

  with Sender as TField do
  begin
     if copy(uppercase((DataSet as TadoDataSet).Name),1,4) = 'NEGO' then
     begin
         with Sender as TFMTBCDField do
          if (DataSet.State in [dsEdit]) and (EmissorExiste(inttostr(integer(value)),(DataSet as TadoDataSet)) = true ) then
             begin
               raise EInvalidOp.CreateFmt('Codigo  já Existe',[]);
          end;
     end
     else
     begin
          with Sender as TStringField do
          if (DataSet.State in [dsEdit]) and (EmissorExiste(value,(DataSet as TadoDataSet)) = true ) then
             begin
               raise EInvalidOp.CreateFmt('Codigo  já Existe',[]);
          end;
     end;

  end;
end;


procedure TfrmArvoreSetores_Antigo.tblGeralNewRecord(DataSet: TDataSet);
function PrimeiroaVagar(DataSet: TDataSet):integer;
var
pesqTable : TAdoDataSet;
indexpesq : string;
tant : integer;
tarquivo : string;
begin
 result := 0;
 with DAtaSet as TAdoDataSet do
 begin
   pesqTable := TAdoDAtaSet.Create(self);
   tarquivo := uppercase(Name);
  try
  PesqTable := DevolveQuery('SELECT COD FROM '+tarquivo+' ORDER BY COD',dmadofinan.PATH_CAMPO,'',PesqTable);
  with PesqTable do
  begin
    first;
    if (eof AND bof) then
       result := 1
    else
    begin
     result := 0;
     tant := FieldbyName('COD').asInteger;
     while not eof and (result = 0) do
     begin
       if (tant + 1) < FieldbyName('COD').asInteger then
       begin
          result := tant + 1;
          break;
       end;
       tant := FieldbyName('COD').asInteger;
       next;
     end;
    end;
  end;
  finally
    PesqTable.Destroy;
  end;
end;
end;

function Ultimo(DataSet: TDataSet):integer;
var
pesqTable : TADODataSet;
indexpesq : string;
limite : integer;
tarquivo : string;
begin
 result := 0;
 with DAtaSet as TAdoDataSet do
 begin
   pesqTable := TAdoDataSet.Create(self);
   tarquivo := uppercase(Name);
   if copy(uppercase(Name),1,4) = 'NEGO' then
   begin
     limite := 99999;
   end else
   if copy(uppercase(Name),1,4) = 'SETO' then
   begin
     limite := 99;
   end else
   if copy(uppercase(Name),1,4) = 'GLEB' then
   begin
     limite := 9999;
   end
   else
     exit;
   end;

  try

  with PesqTable do
  begin
    PesqTable := DevolveQuery('SELECT MAX(COD) as cod FROM '+tarquivo,dmadofinan.PATH_CAMPO,'',PesqTable);
    if (eof AND bof) then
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
    PesqTable.Destroy;
  end;
  if result > limite then
     result := PrimeiroaVagar(DataSet);
end;
var
 numero : integer;
begin
  numero := Ultimo(DataSet);
  if copy(uppercase((DataSet as TadoDataSet).Name),1,4) = 'NEGO' then
  begin
    DataSet.Fieldbyname('COD').AsFloat := numero;
  end else
  if copy(uppercase((DataSet as TadoDataSet).Name),1,4) = 'SETO' then
  begin
     DataSet.Fieldbyname('COD').asstring := Complete(trim(inttostr(numero)),2);
  end else
  if copy(uppercase((DataSet as TadoDataSet).Name),1,4) = 'GLEB' then
  begin
     DataSet.Fieldbyname('COD').asstring := Complete(trim(inttostr(numero)),4);
  end;

end;


function TfrmArvoreSetores_Antigo.PegListaHist(oNivel:TObjNivel):TStringList;
var
pesqTable : TAdoDataSet;
//pesqQuery : TQuery;
indexpesq : string;
tant : integer;
oHist : TObjHist;
tfim : string;
titulo : string;
begin

 //revisitar junho 2013
 result := TStringList.create;

 if copy(uppercase(oNivel.otable.Name),1,4) = 'GLEB' then
 begin
    titulo := 'P.Empresa:';
 end
 else
 if copy(uppercase(oNivel.otable.Name),1,4) = 'SETO' then
 begin
    titulo := 'Negócio:';
 end
 else
 if copy(uppercase(oNivel.otable.Name),1,4) = 'QUAD' then
 begin
    titulo := 'C.R.:';
 end;
    with oNivel.otable do
    begin
      pesqTable := TAdoDataSet.Create(self);
      pesqTable := DevolveQuery('Select * FROM '+oNivel.otable.Name +' WHERE ('+
             oNivel.tcod + ' = '''+ FieldbyName(oNivel.tcod).asString +''') '+
            // ' and (alltrim(dtos(fim)) <> '''')    '+
             ' order by inicio',DMADOFINAN.PATH_CAMPO,'',pesqTable);
      with PesqTable do
      begin
       while not eof and (FieldbyName(oNivel.tcod).asString = oNivel.otable.FieldbyName(oNivel.tcod).asString) do
       begin
          if (FieldbyName('FIM').AsDateTime = strtodate('30/12/1899')) then
          begin
            tfim := ''
          end
          else
          begin
             tfim := ' Fim:'+ formatDateTime('dd/mm/yyyy',FieldbyName('FIM').asDateTime);
//              oHist.Fim := FieldbyName('FIM').asDateTime;
          end;
          oHist := TObjHist.Create;
          oHist.Fim := FieldbyName('FIM').asDateTime;
          oHist.Inicio := FieldbyName('INICIO').asDateTime;
          oHist.DadoPai := FieldbyName(oNivel.tpai).asString;
          oHist.DadoCod := FieldbyName(oNivel.tcod).asString;
          result.AddObject(titulo+FieldbyName(oNivel.tpai).asString+
            ' Inicio:'+  formatDateTime('dd/mm/yyyy',FieldbyName('INICIO').asDateTime)+ tfim,oHist);

          next;
       end;
     end;

     PesqTable.Destroy;
    end;


end;



function ProximoParaEssa(Pre_Numconta:string;DataSet:TDataSet):integer;
var
pesqTable : TAdoDataSet;
tant : integer;
tcod : string;
tarquivo : string;
begin
 result := 0;
 tant := 0;
 with DAtaSet as TAdoDataSet do
 begin
   pesqTable := TAdoDataSet.Create(DataSet.Owner);
   //tarquivo :=uppercase(Name);
   if copy(uppercase(Name),1,4) = 'SETO' then
   begin
     pesqTable := DevolveQuery('Select * from SETORES NEGOCIO = '''+pre_numconta+''' ORDER BY COD',
              dmadofinan.PATH_CAMPO,'',pesqTable);
   end
   else
   if copy(uppercase(Name),1,4) = 'GLEB' then
   begin
     pesqTable := DevolveQuery('Select * from GLEBAS SETOR = '''+pre_numconta+''' ORDER BY COD',
              dmadofinan.PATH_CAMPO,'',pesqTable);

   end
   else
     exit;


 end;

  try

  with PesqTable do
  begin
    if copy(uppercase(Name),1,4) = 'SETO' then
    begin
       if eof then
       begin
          result := 1;
          exit;
       end;
       result := 0;
       tant := FieldbyName('COD').AsInteger;
       while not eof  and (result = 0) do
       begin
          if (tant + 1) <  FieldbyName('COD').AsInteger then
          begin

             result := (tant + 1);
             break;
          end;
          tant := FieldbyName('COD').AsInteger;
          next;
       end;
    end else
    if copy(uppercase(Name),1,4) = 'GLEB' then
    begin
       if eof then
       begin
          result := 1;
          exit;
       end;
       result := 0;
       tant := FieldbyName('COD').AsInteger;
       while not eof  and (result = 0) do
       begin
          if (tant + 1) <  FieldbyName('COD').AsInteger then
          begin
             result := (tant + 1);
             break;
          end;
          tant := FieldbyName('COD').AsInteger;
          next;
       end;
    end;
    if (result = 0) and (tant <> 0 ) then
    begin
       if copy(uppercase(Name),1,4) = 'SETO' then
       begin
         tcod := complete(trim(inttostr((tant+1))),2);
       end else
       if copy(uppercase(Name),1,4) = 'GLEB' then
       begin
         tcod := complete(trim(inttostr((tant+1))),4);
       end;
     {  IndexDefs.Update;
       setkey;
       fieldbyName('COD').asString := tcod;
       if not gotokey then
          result := tant + 1;}
    end;


  end;

  finally
    PesqTable.Destroy;
  end;
end;








procedure TfrmArvoreSetores_Antigo.MesmoNivel1Click(Sender: TObject);

var
Node,Node2: TTreeNode;
pre_numconta, pos_numconta , nova_numconta, Nova_pai : string;
BMark : TBookMark;
tsubnum : string;
oNivel :TObjNivel;
objMudou : TObjMudou;
oValide : TFieldNotifyEvent;
intConta, i : integer;
begin
 if tvArvore.Selected = nil then exit;
 if tvArvore.Selected.Data = nil then exit;
// inicialNode := tvArvore.Selected;

 node2 := nil;
 with tvArvore.Selected do
 begin
   oNivel := TObjNivel(ListTable[Level]);
   with oNivel do
   begin
     oTable.GotoBookmark(TobjMudou(Data).bMark);
     pre_numconta := oTable.FieldByName(tcod).asString;
     if tpai <> '' then
        nova_pai :=  oTable.FieldByName(tpai).asString;

     try
     // intConta := 0;
     // if tpai <> '' then
      //   intConta := ProximoParaEssa(nova_pai,oTable);

      // if intconta <> 0 then
       //  oTable.OnNewRecord := nil;

      oTable.append;
      if intCOnta <> 0 then
      begin
         if copy(uppercase(otable.Name),1,4) = 'SETO' then
        begin
            oTable.Fieldbyname('COD').asstring := Complete(trim(inttostr(intConta)),2);
        end else
        if copy(uppercase(otable.Name),1,4) = 'GLEB' then
        begin
          oTable.Fieldbyname('COD').asstring := Complete(trim(inttostr(intConta)),4);
        end;
      end;


      oTable.FieldByName(tdesc).asString := ttitulonovo;

      if tpai <> '' then
      begin
         oTable.FieldByName(tpai).asString := Nova_pai;
         oTable.FieldByName('INICIO').asDateTime := DtData1.DateTime;   // optar por uma data
      end;
      if not Assigned(otable.BeforePost) then
      begin
        GraveRegistro(otable,dmadofinan.PATH_TRABALHO,otable.Name);

      end;

      oTable.Post;
      tsubNum := oTable.Fieldbyname('COD').asstring;
    //  oTable.OnNewRecord := tblGeralNewRecord;

      objMudou := TObjMudou.Create;
      objMudou.bMark := oTable.GetBookmark;
      objMudou.mudou := false;
      if tpai <> '' then
      begin
        objMudou.velhopai := oTable.FieldByName(tpai).asString;
        objMudou.velhadata := oTable.FieldByName('INICIO').asDateTime;
      end;
      if tpai = '' then
         node := tvArvore.Items.AddObject(TvArvore.Selected,
            tsubNum+' - '+oTable.FieldbyName(tdesc).AsString,objMudou)
      else
      begin
         node := tvArvore.Items.AddObject(TvArvore.Selected,
            tsubNum+' - '+oTable.FieldbyName(tdesc).AsString,objMudou);
      end;


      node.Selected := true;
    except
      ShowMessage('Falha na Inclusão');
    end;
   end;
 end;
end;


procedure TfrmArvoreSetores_Antigo.Nivelinferior1Click(Sender: TObject);
var
Node,Node2: TTreeNode;
pre_numconta, pos_numconta , nova_numconta, Nova_pai : string;
BMark : TBookMark;
tsubnum : string;
oNivel :TObjNivel;
intconta : integer;
objMudou : TObjMudou;
objNivel : TObjNivel;
//oNotify : TFieldNotifyEvent;
begin
 if tvArvore.Selected = nil then exit;

 if tvArvore.Selected.Data = nil then
 begin

 objNivel := ListTable[1];
 try
   objnivel.otable.append;
   objnivel.otable.FieldByName(objnivel.tdesc).asstring := objnivel.ttitulonovo;
   if not Assigned(objnivel.otable.BeforePost) then
   begin
        GraveRegistro(objnivel.otable,dmadofinan.PATH_TRABALHO,objnivel.otable.Name);

   end;

   objnivel.otable.post;

   objMudou := TObjMudou.Create;
   objMudou.bMark := objnivel.otable.GetBookmark;
   objMudou.mudou := false;
   Node := tvArvore.Items.AddChildObject(tvArvore.Selected,objnivel.ttitulonovo,
            objMudou);

   node.Selected := true;

 except
   raise;
 end;


   exit;
 end;


 //node2 := nil;
 with tvArvore.Selected do
 begin
   if level = 3 then exit;
   oNivel := TObjNivel(ListTable[Level]);
   with oNivel do
   begin
     oTable.GotoBookmark(TobjMudou(Data).bMark);
     pre_numconta := oTable.FieldByName(tcod).asString;
   end;
   //node2 := tvArvore.Selected.GetNextChild;
   oNivel := TObjNivel(ListTable[Level+1]);
   try
   with oNivel do
   begin
     oTable.append;
     oTable.FieldByName(tdesc).asString := ttitulonovo;
     if intCOnta <> 0 then
     begin
         if copy(uppercase(otable.Name),1,4) = 'SETO' then
        begin
            oTable.Fieldbyname('COD').asstring := Complete(trim(inttostr(intConta)),2);
        end else
        if copy(uppercase(otable.Name),1,4) = 'GLEB' then
        begin
          oTable.Fieldbyname('COD').asstring := Complete(trim(inttostr(intConta)),4);
        end;
     end;
     if pre_numconta <> '' then
        oTable.FieldByName(tpai).asString := pre_numconta;
     oTable.FieldByName('INICIO').asDateTime := dtdata1.Date;
     if not Assigned(otable.BeforePost) then
     begin
        GraveRegistro(otable,dmadofinan.PATH_TRABALHO,otable.Name);

     end;
     oTable.post;
     objMudou := TObjMudou.Create;
     objMudou.bMark := oTable.GetBookmark;
     objMudou.mudou := false;
     objMudou.velhopai := oTable.FieldByName(tpai).asString;
     objMudou.velhadata := oTable.FieldByName('INICIO').asDateTime;
     node := tvArvore.Items.AddChildObjectFirst(tvArvore.Selected,
       oTable.FieldbyName(tCOD).AsString+ ' - '+oTable.FieldbyName(tdesc).AsString,
              objMudou)
   end;
   node.Selected := true;
   finally
   end;
 end;

end;

procedure TfrmArvoreSetores_Antigo.tblGeralCODSetText(Sender: TField;
  const Text: String);
begin
try
  (Sender as TStringField).value := ConvertaStr(Text,(Sender as TStringField).displaywidth);
except
   raise;
end;

end;
procedure TfrmArvoreSetores_Antigo.tblQuaAfterScroll(DataSet: TDataSet);
begin
  AtualizeTvEdita(TObjNivel(ListTable[4]));
end;

procedure TfrmArvoreSetores_Antigo.DBGQuadrasEnter(Sender: TObject);
begin
  AtualizeTvEdita(TObjNivel(ListTable[4]));
end;

procedure TfrmArvoreSetores_Antigo.DataSetHistExecute(Sender: TObject);
var
Form : TForm;
oNivel : TObjNivel;
inicio : TPOint;
objMudou : TObjMudou;
pai_atual, tavo , tnovopai: string;
codigo, descricao : string;
begin


if tvArvore.Selected = nil then exit;
if (copy(uppercase((dsGeral.Dataset as TAdoDataSet).Name),1,4) = 'QUAD') then
begin
  AltereHistQuadras;
  exit;
end;

with tvArvore.Selected do
begin
   if (level = 0) and (level = 1) then exit;
   ONivel := ListTable[Level];
   objMudou :=  TobjMudou(Data);
   with oNivel do
   begin
     pai_atual := otable.FieldbyName(tpai).asString;
   end;
   tavo := TobjMudou(Data).velhopai;
end;

if oNivel.tpai = '' then exit;
  inicio := (self as TwinControl).ClientOrigin; //

  dsGeral.Dataset.BeforePost := nil;
  Application.CreateForm(TFrmPadraoOk,Form);
  with Form do
  begin
    Align := alnone;
    ClientWidth := 250;
    ClientHeight := 320;
    Left := inicio.x + 350;
    Top  := inicio.y+ 100;
    KeyPreview := FALSE;
    Caption :=  'Alteração de Pertinencia';
  end;
  WITH oNivel.wcPAi as TDBComboBox do
  begin
      daTAsOURCE := NIL;
      DataField := oNivel.oTable.FindField(oNivel.tpai).FieldName; //objEdite.pfield.FieldName;
      DataSource := oNivel.DataSource;
      CharCase := ecuppercase;
      Parent := Form;
      Top := 20;
      Left := 20;
      visible := true;
      tabstop := true;
      Taborder := 0;
  end;
  dsGeral.Dataset.Edit;
  if Form.ShowModal = mrCancel then
  begin
     WITH oNivel.wcPAi as TDBComboBox do
     begin
       parent := self;
       visible := false;
       tabstop := false;
     end;


     Form.Destroy;
     dsGeral.Dataset.Cancel;
     dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
     (self as TCustomForm).refresh;
     exit;
  end;
 (self as TCustomForm).refresh;
  WITH oNivel.wcPAi as TDBComboBox do
  begin
     parent := self;
     visible := false;
     tabstop := false;
  end;
  Form.Destroy;
  tnovopai  := dsGeral.Dataset.FieldbyName(oNivel.tpai).asString;
  if pai_atual = tnovopai then
  begin
    dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
    dsGeral.Dataset.Cancel;
    exit;
  end;
  if formatdatetime('yyyymm',objMudou.velhadata) >=
     formatdatetime('yyyymm',dtData1.Date) then
  begin
     dsGeral.Dataset.Cancel;
     dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
     exit;
  end
  else
  with dsGeral.Dataset as TAdoDataSet do
  begin
     Edit;
     FieldbyName('FIM').asDateTime := (dtdata1.Date - 1);
     // já que foi editado previamente
     FieldbyName(oNivel.tpai).asString := Pai_atual;
     descricao := FieldByName(oNivel.tdesc).asString;
     codigo := FieldByName(oNivel.tcod).asString;
     if not Assigned(dsGeral.DataSet.BeforePost) then
     GraveRegistro(dsGeral.DataSet,dmadoFinan.PATH_CAMPO,dsGeral.DataSet.Name);
     Post;
     Append;
     FieldbyName(oNivel.tcod).asString := codigo;
     FieldbyName(oNivel.tdesc).asString := descricao;
     FieldbyName('INICIO').asDateTime := dtdata1.Date;
     FieldbyName(oNivel.tpai).asString := tnovopai;
     if not Assigned(dsGeral.DataSet.BeforePost) then
     GraveRegistro(dsGeral.DataSet,dmadoFinan.PATH_CAMPO,dsGeral.DataSet.Name);
     post;
  end;
  objMudou.bMark := dsGeral.Dataset.GetBookMark;
  objMudou.velhoPai  := tnovopai;
  objMudou.velhadata := dtdata1.Date;
  tvArvore.selected.Data := objmudou;

  ProcurePaieAtualizeArvoreMestre;
  AtualizeArvoreMestre;
  AtualizeArvore;

  dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
end;

procedure TfrmArvoreSetores_Antigo.ProcurePaieAtualizeArvoreMestre;
var
oNivel : TObjNivel;
node0, NodePai, novonode : TTreeNode;
tcodpai : string;
objMudou : TObjMudou;
begin
  if tvArvore.Selected = nil then exit;
  Node0 := tvArvore.Selected;
  if (node0.Data <> nil) then
  begin
      oNivel := TObjNivel(ListTable[Node0.Level]);
      objMudou :=  TobjMudou(node0.Data);
      tcodpai := oNivel.oTable.FieldByName(oNivel.tpai).asString;
      if node0.Parent <> nil then
      begin
        NodePai := node0.Parent;
        oNivel := TObjNivel(ListTable[NodePai.Level]);
        while NodePai <> nil do
        begin
           NodePai := NodePai.getPrevSibling;
           if (NodePai <> nil) and (NodePai.Data <> Nil) then
           begin
              oNivel.oTable.GotoBookMark(TobjMudou(NodePai.Data).bMark);
              if (oNivel.oTable.FieldByName(oNivel.tcod).asString = tcodpai) then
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
              oNivel.oTable.GotoBookMark(TobjMudou(NodePai.Data).bMark);
              if (oNivel.oTable.FieldByName(oNivel.tcod).asString = tcodpai) then
                 break;
            end;
          end;
        end;
        oNivel := TObjNivel(ListTable[Node0.Level]);
        if NodePai <> nil then
        begin
           oNivel.oTable.GotoBookMark(TobjMudou(Node0.Data).bMark);
           novoNode := tvArvore.Items.AddChildObject(NodePai,oNivel.oTable.FieldByName(oNivel.tdesc).value,
              objMudou);
           novoNode.ImageIndex := 1;
           novoNode.SelectedIndex := 1;
           NodePai.Selected := true;
           Node0.Data := nil;
           tvArvore.Items.Delete(Node0);
           tvArvore.refresh;
        end
        else
        begin
           oNivel.oTable.GotoBookMark(TobjMudou(Node0.Data).bMark);
          // Node0.Text := oNivel.oTable.FieldByName(oNivel.tpai).asString;
        end;
      end;

  end;
end;

procedure TfrmArvoreSetores_Antigo.AltereHistQuadras;
var
Form : TForm;
oNivel : TObjNivel;
inicio : TPOint;
objMudou : TObjMudou;
pai_atual, tavo , tnovopai: string;
codigo, descricao : string;
begin


ONivel := ListTable[4];

with oNivel do
begin
  pai_atual := otable.FieldbyName(tpai).asString;
end;

  inicio := (self as TwinControl).ClientOrigin; //

  dsGeral.Dataset.BeforePost := nil;
  Application.CreateForm(TFrmPadraoOk,Form);
  with Form do
  begin
    Align := alnone;
    ClientWidth := 250;
    ClientHeight := 320;
    Left := inicio.x + 350;
    Top  := inicio.y+ 100;
    KeyPreview := FALSE;
    Caption :=  'Alteração de Pertinencia';
  end;
  WITH oNivel.wcPAi as TDBComboBox do
  begin
      daTAsOURCE := NIL;
      DataField := oNivel.oTable.FindField(oNivel.tpai).FieldName; //objEdite.pfield.FieldName;
      DataSource := oNivel.DataSource;
      CharCase := ecuppercase;
      Parent := Form;
      Top := 20;
      Left := 20;
      visible := true;
      tabstop := true;
      Taborder := 0;
  end;
  dsGeral.Dataset.Edit;
  if Form.ShowModal = mrCancel then
  begin
     WITH oNivel.wcPAi as TDBComboBox do
     begin
       parent := self;
       visible := false;
       tabstop := false;
     end;


     Form.Destroy;
     dsGeral.Dataset.Cancel;
     dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
     (self as TCustomForm).refresh;
     exit;
  end;
 (self as TCustomForm).refresh;
  WITH oNivel.wcPAi as TDBComboBox do
  begin
     parent := self;
     visible := false;
     tabstop := false;
  end;
  Form.Destroy;
  tnovopai  := dsGeral.Dataset.FieldbyName(oNivel.tpai).asString;
  if pai_atual = tnovopai then
  begin
    dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
    dsGeral.Dataset.Cancel;
    exit;
  end;
  if formatdatetime('yyyymm',dsGeral.Dataset.FieldbyName('INICIO').asDateTime) >=
     formatdatetime('yyyymm',dtData1.Date) then
  begin
     dsGeral.Dataset.Cancel;
     dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
     exit;
  end;

  with dsGeral.Dataset as TAdoDataSet do
  begin
     Cancel;
     Edit;
     FieldbyName(oNivel.tpai).asString := Pai_atual;
     FieldbyName('FIM').asDateTime := (dtdata1.Date - 1);
     // já que foi editado previamente
     descricao := FieldByName(oNivel.tdesc).asString;
     codigo := FieldByName(oNivel.tcod).asString;
     if not Assigned(dsGeral.DataSet.BeforePost) then
     GraveRegistro(dsGeral.DataSet,dmadoFinan.PATH_CAMPO,dsGeral.DataSet.Name);
     Post;

     FindField(oNivel.tcod).onValidate := nil; //Valide_Cod;

     Append;
     FieldbyName(oNivel.tcod).asString := codigo;
     FieldbyName(oNivel.tdesc).asString := descricao;
     FieldbyName('INICIO').asDateTime := dtdata1.Date;
     FieldbyName(oNivel.tpai).asString := tnovopai;
     fieldbyName('SETOR').asString := Setor_Pela_Data(fieldbyName('GLEBA').asString,
                                   fieldbyName('INICIO').asDAteTime);
     //FieldbyName('FIM').asDateTime := strtodate('12/30/1899');
     if not Assigned(dsGeral.DataSet.BeforePost) then
        GraveRegistro(dsGeral.DataSet,dmadoFinan.PATH_CAMPO,dsGeral.DataSet.Name);
     post;

     FindField(oNivel.tcod).onValidate  := Valide_Cod;
  end;
  dsGeral.Dataset.BeforePost := tblQuadraBeforePost;
  FiltroQuadras(pai_atual);
  //dsGeral.Dataset.Refresh;
  DBGQuadras.Refresh;
end;





procedure TfrmArvoreSetores_Antigo.SETORESorSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_SETOR)
  else
     TStringField(Sender).value  := '';
end;


procedure TfrmArvoreSetores_Antigo.GLEBASBASetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_GLEBA)
  else
     TStringField(Sender).value  := '';
end;

procedure TfrmArvoreSetores_Antigo.NEGOCIOOCIOSetText(Sender: TField;
  const Text: String);
begin
  if text <> '' then
     TStringField(Sender).value := copy(text,1,TAM_NEGOCIO)
  else
     TStringField(Sender).value  := '';
end;


procedure TfrmArvoreSetores_Antigo.DataSetHistUpdate(Sender: TObject);
begin
if (dsGeral <> nil) and (dsGeral.Dataset <> nil)
then
   if (copy(uppercase((dsGeral.DataSet as TAdoDAtaSet).Name),1,4) = 'NEGO') then
      (Sender as TAction).Enabled := false
   else
     (Sender as TAction).Enabled := dsGeral.DataSet.Active and dsGeral.DataSet.CanModify
else
   (Sender as TAction).enabled := false;

end;

procedure TfrmArvoreSetores_Antigo.tvEditaMouseDown(Sender: TObject;
  Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
ClientPoint, ScreenPoint : TPoint;
nodeant : TTreeNode;
begin
  with Sender as TTreeView do
  begin
    if selected = nil then exit;
    if Selected.Level < 2 then
    begin
      exit;
    end;
    if Selected.Data = nil then exit;
    if Button = mbRight then
    begin
       if Selected.Data <> nil then
       begin
         if TObjHist(Selected.Data).Fim <> 0 then
         begin
           exit;
         end;
         NodeAnt := selected.getPrevSibling;
         if NodeAnt = nil then
         begin
                exit;
         end;
         popUpMenu2.Items[0].Caption := 'Exclui Item histórico?';
         popUpMenu2.Items[0].Enabled := true;
       end;
       ClientPoint.x := x;
       ClientPoint.y := y;
       ScreenPoint := ClientToScreen(ClientPoint);
       PopUpMenu2.Popup(ScreenPoint.x,ScreenPoint.y);
    end;
  end;
end;

procedure TfrmArvoreSetores_Antigo.tvEditaChange(Sender: TObject;
  Node: TTreeNode);
var
nodeant : TTreeNode;
begin
  tvEdita.PopupMenu := nil;
  with Sender as TTreeView do
  begin
    if Selected.Level < 2 then  exit;
    if Selected.Data = nil then exit;
    if TObjHist(Selected.Data).Fim <> 0 then  exit;
    NodeAnt := selected.getPrevSibling;
   if NodeAnt = nil then exit;
   tvEdita.PopupMenu := PopUpmenu2;
   popUpMenu2.Items[0].Caption := 'Exclui Item histórico?';
   popUpMenu2.Items[0].Enabled := true;
  end;
end;
procedure TfrmArvoreSetores_Antigo.tvEditaEnter(Sender: TObject);
var
nodeant : TTreeNode;
begin
  tvEdita.PopupMenu := nil;
  with Sender as TTreeView do
  begin
    if Selected = nil then exit;
    if Selected.Level < 2 then  exit;
    if Selected.Data = nil then exit;
    if TObjHist(Selected.Data).Fim <> 0 then  exit;
    NodeAnt := selected.getPrevSibling;
    if NodeAnt = nil then exit;
    tvEdita.PopupMenu := Popupmenu2;
    popUpMenu2.Items[0].Caption := 'Exclui Item histórico?';
    popUpMenu2.Items[0].Enabled := true;
  end;
end;


procedure TfrmArvoreSetores_Antigo.ExcluiItem1Click(Sender: TObject);
function PegBookMark(oNivel:TObjNivel;oHist,oHistAnt:TObjHist):TBookMark;
var
bMark : TBookMark;
begin
 result := nil;
 if copy(uppercase(oNivel.otable.Name),1,4) = 'QUAD' then
 begin
  oNivel.otable.Filter := '('+oNivel.tpai+' = '''+oHistAnt.DadoPai+''') AND '+
                    '('+oNivel.tcod+' = '''+oHistAnt.DadoCod+''')';
   oNivel.otable.Filtered := true;
  with oNivel.otable do
  begin
    while not eof  do
    begin
       if (FieldByName('FIM').asDateTime = oHistAnt.Fim) and
           (FieldByName('INICIO').asDateTime = oHistAnt.Inicio)then
       begin
         result := GetBookMark;
         break;
       end;
       next;
    end;
    filtered := false;
  end;
  {with dmTrab.tblQuadras do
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
  end}
 end
 else
 with oNivel.otable do
 begin
 //  rever... junho 2013
   // setkey;
    Filter := '('+oNivel.tpai+' = '''+oHistAnt.DadoPai+''') AND '+
                    '('+oNivel.tcod+' = '''+oHistAnt.DadoCod+''')';
    Filtered := true;
    FieldbyName(oNivel.tpai).asString := oHistAnt.DadoPai;
    FieldbyName(oNivel.tcod).asString := oHistAnt.DadoCod;
   // gotonearest;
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
    Filtered := false;
 end;
end;


Function DeleteRegistroInterno(var ObjMudou:TobjMudou;oNivel:TObjNivel;oHist,oHistAnt : TObjHist):Boolean;
var
BNovo : TBookMark;
tbeforepost,tbeforedelete : TDataSetNotifyEvent;
tfilter : string;
begin
 result := false;
 with oNivel.otable do
 begin
    tfilter := ONivel.otable.Filter;
    ONivel.otable.Filtered := false;
    gotoBookmark(oBjMudou.bmark);
    if ((oNivel.otable.FieldbyName(oNivel.tcod).asString = oHist.Dadocod) AND
       (oNivel.otable.FieldbyName(oNivel.tpai).asString = oHist.DadoPai) AND
       (TRUNC(oNivel.otable.FieldbyName('INICIO').asDateTime) = TRUNC(oHist.inicio)) ) then

    begin
     bNovo := PegBookMark(oNivel,oHist,oHistAnt);
     GoToBookMark(objMudou.bMark);
     if bNovo = nil then
     begin
       ONivel.otable.Filter := tfilter;
       ONivel.otable.Filtered := true;
       exit;
     end;
     tbeforeDelete := BeforeDelete;
     BeforeDelete := nil;
     DeleteRegistro(oNivel.otable,dmadoFinan.PATH_CAMPO,oNivel.otable.Name);
     Delete;
     FreeBookMark(objMudou.bMark);
      BeforeDelete := tBeforeDelete;
    end
    else
    begin
      ONivel.otable.Filter := tfilter;
      ONivel.otable.Filtered := true;
      exit;
    end;
    if copy(uppercase(oNivel.otable.Name),1,4) <> 'QUAD' then
    with oNivel.otable do
    begin
      BeforePost := nil;
      tbeforePost := BeforePost;
      GoToBookMark(bNovo);
      objMudou.bMark := bNovo;
      objMudou.mudou := false;
      objMudou.velhopai := inttostr(FieldbyName(oNivel.tpai).AsInteger);
      objMudou.velhadata := FieldByName('INICIO').asDAteTIme;
      edit;
      FieldbyName('FIM').Value := 0;
      if not Assigned(oNivel.otable.BeforePost) then
      GraveRegistro(oNivel.otable,dmadoFinan.PATH_CAMPO,oNivel.otable.Name);
      post;
      BeforePost := tBeforePost;

      result := true;
    end
    else
    begin
      with Quadras do
      begin
        BeforePost := nil;
        tbeforePost := BeforePost;
        GoToBookMark(bNovo);
        edit;
        FieldbyName('FIM').Value := 0;
        if not Assigned(oNivel.otable.BeforePost) then
        GraveRegistro(oNivel.otable,dmadoFinan.PATH_CAMPO,oNivel.otable.Name);
        post;
        BeforePost := tBeforePost;
        result := true;
      end;
    end;
    ONivel.otable.Filter := tfilter;
    ONivel.otable.Filtered := true;
 end;

end;
var
nodeant : TTreeNode;
oNivel : TObjNivel;
objMudou : TObjMudou;

begin
nodeant := tvedita.Selected.getPrevSibling;
if nodeant = nil then exit;
with tvArvore.Selected do
begin
   if (level = 0) or (level = 1) then exit;
   if (level = 3) and ( copy(uppercase( (dsGeral.DataSet as TAdoDataSet).Name),1,4) = 'QUAD') then
   begin
      ONivel := ListTable[4];
      objMudou := TobjMudou.create;
      objMudou.bMark := dsGeral.Dataset.GetBookMark;
      objMudou.velhoPai  := dsGeral.Dataset.Fieldbyname(onivel.tpai).asString;
      objMudou.velhadata := dsGeral.Dataset.Fieldbyname('INICIO').asDateTime;
      if DeleteRegistroInterno(objMudou,oNivel,TobjHist(tvedita.Selected.Data),TobjHist(NodeAnt.Data)) then
      begin
         FiltroQuadras(objMudou.velhopai);
         DBGQuadras.Refresh;
      end;
   end
   else
   begin
     ONivel := ListTable[Level];
     objMudou := TObjMudou(tvArvore.Selected.Data);
     if DeleteRegistroInterno(objMudou,oNivel,TobjHist(tvedita.Selected.Data),TobjHist(NodeAnt.Data)) then
        tvArvore.Selected.Data := objmudou
     else
        exit;
     ProcurePaieAtualizeArvoreMestre;
     AtualizeArvoreMestre;
     AtualizeArvore;
   end;
end;



end;








procedure TfrmArvoreSetores_Antigo.ConsultaExecute(Sender: TObject);
begin
  if (dsGeral <> nil) and (dsGeral.DataSet <> nil) and
     not (dsGeral.DataSet.state in [dsBrowse]) then    exit;
  if (EditeGeral <> nil) and EditeGeral.Focused then EditeGeral.Close;
       frmfiltroArvSetores.Show;

end;





procedure TfrmArvoreSetores_Antigo.ConsultaUpdate(Sender: TObject);
begin
 if (EditeGeral <> nil) and (EditeGeral.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;

procedure TfrmArvoreSetores_Antigo.PnMenuExit(Sender: TObject);
begin
ckDados.TabStop := false;
ckProd.TabStop := false;
ckParceria.TabStop := false;
ckPlano.TabStop := false;
ckHist.TabStop := false;
ckArea.TabStop := false;


end;

procedure TfrmArvoreSetores_Antigo.ImprimeUpdate(Sender: TObject);
begin
 if ((EditeGeral <> nil) and (EditeGeral.Focused)) or
    (tvArvore.Selected = nil) then
  begin
    (Sender as TAction).enabled := false
  end
  else
   (Sender as TAction).enabled := true;


end;



function TfrmArvoreSetores_Antigo.TreeStrings:TList;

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
     objLinha.pos := (Node0.Level  * 6);
     objLinha.campo := Node0.Text;
     objLinha.oList := nil;
     result.Add(objLinha);

     node1 := Node0.getFirstChild;
     while node1 <> nil do
     begin
         objLinha := TobjLinha.Create;
         objLinha.pos := (Node1.Level  * 6);
         objLinha.campo := Node1.Text;
         objLinha.oList := nil;
         result.Add(objLinha);

         node2 := Node1.getFirstChild;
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
     Node0 := Node0.getNextSibling;
  end;
  Selected := NodeOrigem;
end;

end;

procedure TfrmArvoreSetores_Antigo.ImprimeExecute(Sender: TObject);

var
objImp : TObjImprime;
 velhoCursor : TCursor;
begin
velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;

objImp := TObjImprime.Create;
objimp.TipoRelatorio := 'T';
objimp.cabecalho := 'Estrutura da Empresa ';
objImp.objTree.oString := TreeStrings;
Screen.Cursor := velhoCursor;
objImp.Imprime;

end;




end.

