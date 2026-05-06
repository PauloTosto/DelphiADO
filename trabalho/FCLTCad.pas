unit FCLTCad;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  UformPad2, Menus, ImgList, DBActns, ActnList, ComCtrls, ToolWin,
  NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Grids, DBGrids, funcoes_obj,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, // funcoes,
  fPadraoOk, funcoes_trab_cliente, funcoes_conversao,
  Funcoes_Edite, DBCtrls, funcoes_prev, funcoes_imprime, // funcoes_aux,
  OleServer, WordXP, ADODB, ntableado, funcoes_server, funcoes_uti, DBXJSON,
  MetodoExposto, System.JSON,
  Data.DB, System.Actions, System.ImageList; // dbfuncoes,

type
  TfrmCLTCAD = class(TfrmPadrao2)
    PnGrid: TPanel;
    dsCad: TDataSource;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEditar: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirma: TToolButton;
    ToolButton8: TToolButton;
    ToolCancela: TToolButton;
    ToolButton10: TToolButton;
    ToolConsulta: TToolButton;
    ToolButton12: TToolButton;
    ToolSair: TToolButton;
    RgOrdem: TRadioGroup;
    RGDemitidos: TRadioGroup;
    tbfamilia: TDataSetInsert;
    ToolButton1: TToolButton;
    ToolFamilia: TToolButton;
    Imprime: TDataSetInsert;
    MaskEdit4: TMaskEdit;
    periodo1: TDateTimePicker;
    Periodo2: TDateTimePicker;
    tbReajuste: TDataSetInsert;
    ToolReajuste: TToolButton;
    MaskEdit5: TMaskEdit;
    DBCBTipoRescisao: TDBComboBox;
    DBCBCor: TDBComboBox;
    DBCBSexo: TDBComboBox;
    DBCBEStCivil: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    PageControl1: TPageControl;
    tabMestre: TTabSheet;
    DBGMestre: TDBGrid;
    DBCBSetores: TDBComboBox;
    TabDetalhe: TTabSheet;
    DBGDetalhe: TDBGrid;
    ToolIR: TToolButton;
    tbIR: TDataSetInsert;
    ToolSefip: TToolButton;
    tbSEFIP: TDataSetInsert;
    ToolButton3: TToolButton;
    ToolFicha: TToolButton;
    tbFicha: TDataSetInsert;
    MainMenu1: TMainMenu;
    TSCCorrente: TTabSheet;
    DBCCorrente: TDBGrid;
    ADOdsCLTCAD: TADODataSet;
    { ADOdsCLTCADid: TIntegerField;
      ADOdsCLTCADcodcad: TStringField;
      ADOdsCLTCADnomecad: TStringField;
      ADOdsCLTCADglecad: TStringField;
      ADOdsCLTCADsetor: TStringField;
      ADOdsCLTCADsexo: TStringField;
      ADOdsCLTCADnasc: TDateField;
      ADOdsCLTCADcod_admi: TStringField;
      ADOdsCLTCADcarttrab: TStringField;
      ADOdsCLTCADserie: TStringField;
      ADOdsCLTCADcartident: TStringField;
      ADOdsCLTCADadmi: TDateField;
      ADOdsCLTCADdemi: TDateField;
      ADOdsCLTCADprazo: TDateField;
      ADOdsCLTCADsalbase: TBCDField;
      ADOdsCLTCADopcao: TDateField;
      ADOdsCLTCADavulso: TStringField;
      ADOdsCLTCADdepend: TBCDField;
      ADOdsCLTCADinscpis: TStringField;
      ADOdsCLTCADcta_fgts: TStringField;
      ADOdsCLTCADult_atual: TDateField;
      ADOdsCLTCADcbo: TBCDField;
      ADOdsCLTCADcategoria: TStringField;
      ADOdsCLTCADvlrfgts: TBCDField;
      ADOdsCLTCADdtafgts: TDateField;
      ADOdsCLTCADmensalista: TStringField;
      ADOdsCLTCADtipodemi: TStringField;
      ADOdsCLTCADaviso: TStringField;
      ADOdsCLTCADsalresc: TBCDField;
      ADOdsCLTCADbanco1: TStringField;
      ADOdsCLTCADconta1: TStringField;
      ADOdsCLTCADagencia1: TStringField;
      ADOdsCLTCADbcoagcc: TStringField;
      ADOdsCLTCADbanco_ok: TStringField;
      ADOdsCLTCADcpf: TStringField;
      ADOdsCLTCADnumero: TBCDField;
      ADOdsCLTCADmae: TStringField;
      ADOdsCLTCADpai: TStringField;
      ADOdsCLTCADconjuge: TStringField;
      ADOdsCLTCADemicid: TDateField;
      ADOdsCLTCADemictrab: TDateField;
      ADOdsCLTCADemipis: TDateField;
      ADOdsCLTCADestcivil: TStringField;
      ADOdsCLTCADcor: TStringField;
      ADOdsCLTCADncidade: TStringField;
      ADOdsCLTCADnuf: TStringField;
      ADOdsCLTCADtiteleitor: TStringField;
      ADOdsCLTCADreserv: TStringField;
      ADOdsCLTCADreserv_cat: TStringField;
      ADOdsCLTCADtpsangue: TStringField;
      ADOdsCLTCADend_rua: TStringField;
      ADOdsCLTCADend_cid: TStringField;
      ADOdsCLTCADend_uf: TStringField;
      ADOdsCLTCADend_cep: TStringField;
      ADOdsCLTCADdefic: TStringField;
      ADOdsCLTCADtpdefic: TStringField;
      ADOdsCLTCADaprendiz: TStringField;
      ADOdsCLTCADtpmov: TStringField;
      ADOdsCLTCADirdepend: TBCDField;
      ADOdsCLTCADdtaaviso: TDateField; }
    // ADOdsCLTCADdependcalc: TBCDField;
    // ADOdsCLTCADirdependcalc: TBCDField;
    StatusBar1: TStatusBar;
    toolsalarios: TToolButton;
    Salarios: TAction;
    DBCBGrauIns: TDBComboBox;
    tsSalarios: TTabSheet;
    DBGSalarios: TDBGrid;
    dsSalarios: TDataSource;
    ToolButton5: TToolButton;
    ToolButton7: TToolButton;
    ToolButton9: TToolButton;
    ToolButton11: TToolButton;
    ToolButton13: TToolButton;
    ToolReajusteNovo: TToolButton;
    reajusteNovo: TAction;
    DBCBCategoria: TDBComboBox;
    Categoria: TDataSetInsert;
    ToolButton14: TToolButton;
    ToolButton15: TToolButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);
    procedure tbfamiliaUpdate(Sender: TObject);
    procedure tbfamiliaExecute(Sender: TObject);
    procedure tblCLTCadastCalcFields(DataSet: TDataSet);
    procedure tblCLTCadastBeforeDelete(DataSet: TDataSet);
    procedure tblCLTCadastBeforePost(DataSet: TDataSet);
    procedure ImprimeUpdate(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure tblCLTCadastCODCADSetText(Sender: TField; const Text: String);
    procedure Periodo2Change(Sender: TObject);
    procedure tbReajusteUpdate(Sender: TObject);
    procedure tbReajusteExecute(Sender: TObject);
    procedure tabMestreEnter(Sender: TObject);
    procedure tabMestreExit(Sender: TObject);
    procedure TabDetalheEnter(Sender: TObject);
    procedure TabDetalheExit(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure tbIRExecute(Sender: TObject);
    procedure tbIRUpdate(Sender: TObject);
    procedure tbSEFIPExecute(Sender: TObject);
    procedure tbSEFIPUpdate(Sender: TObject);
    procedure tbFichaExecute(Sender: TObject);
    procedure tbFichaUpdate(Sender: TObject);
    procedure ToolFichaClick(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure SalariosExecute(Sender: TObject);
    procedure SalariosUpdate(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure RgOrdemClick(Sender: TObject);
    procedure RGDemitidosClick(Sender: TObject);
    procedure reajusteNovoExecute(Sender: TObject);
    procedure CategoriaUpdate(Sender: TObject);
    procedure CategoriaExecute(Sender: TObject);

  private

    dataString: string;
    procedure tblSetorSetText(Sender: TField; const Text: String);
    procedure tblGlebaSetText(Sender: TField; const Text: String);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);
    procedure Valide_CodCad(Sender: TField);
    procedure AceitaDataVazia(Sender: TField; const Text: String);
    procedure tblTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblTpMovSetText(Sender: TField; const Text: String);

    procedure tblCorGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblCorSetText(Sender: TField; const Text: String);

    procedure tblGrauInstGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblGrauInstSetText(Sender: TField; const Text: String);

    procedure tblSexoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblSexoSetText(Sender: TField; const Text: String);

    procedure tblEstadoCivilGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblEstadoCivilSetText(Sender: TField; const Text: String);

    procedure TPMOVEnter(Sender: TObject);
    procedure Valide_Mensalista(Sender: TField);
    procedure ImprimeFicha;

    procedure SaidoFiltro(Sender: TObject);

    { Private declarations }
  public
    oPesquisa: TPesquisa;
    Recalcula: Boolean;
    EditeMestre, EditeDetalhe, EditeCCorrente: TArmeEdicao;
    recomece: Boolean;
    oMestre, oDetalhe, oCorrente: TAdoFiltroEspecial;
    oSalarios: TAdoFiltroEspecial;
    oImprime: TObjImprime;
    adoCLtFilhosMenores: TADODataSet;
    adocltDependIR: TADODataSet;
    oAtualFolha: TAtualizaFolha_Cliente;
    adosalariostrab, adosalarios, adosalmin,adocategoria: TADODataSet;

    // limitedata : TDateTime;  // para calcular filhos menores de 14 anos...
    strfilhosmenores: string;
    strfilhosdependIr: string;
    velhoReajuste: Boolean;

    procedure MonteGrids;
    procedure MonteEdits;
    procedure FiltroMestre;
    { Public declarations }
  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): Boolean;
function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;

const
  TAM_SETOR = 2;
  TAM_GLEBA = 4;

  NUMERO_A = 0;
  CODCAD_A = 1;
  NOMECAD_A = 2;

  SETOR_A = 3;
  GLECAD_A = 4;
  NASC_A = 5;
  ADMI_A = 6;
  COD_ADMI = 7;
  DEPEND_A = 8;
  SALBASE_A = 9;

  CARTTRAB_A = 10;
  Serie_A = 11;
  EMICTRAB_A = 12;

  CARTIDENT_A = 13;
  EMIID_A = 14;

  CTA_FGTS_A = 15;
  OPCAO_A = 16;

  INSCPIS_A = 17;
  EMIPIS_A = 18;

  CBO_A = 19;
  CATEGORIA_A = 20;
  CPF_A = 21;

  MENSALISTA_A = 25 - 3;

  DTAFGTS_A = 26 - 3;
  VLRFGTS_A = 27 - 3;

  PRAZO_A = 28 - 3;
  DEMI_A = 29 - 3;
  TIPODEMI_A = 30 - 3;
  AVISO_A = 31 - 3;
  SALRESC_A = 32 - 3;

var
  frmCLTCAD: TfrmCLTCAD;

implementation

uses u_dmadofinan, fCLTFamilia, fCLTReaj, fCLTDependIR, fCLTSEFIP, fpesqfolha,fcltcategoria;

{$R *.DFM}

procedure TfrmCLTCAD.FormCreate(Sender: TObject);
var
  str: string;
begin

  // Application.CreateForm(TFrmCLTSEFIP,FrmCLTSEFIP);



  oImprime := TObjImprime.Create;
  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := pnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;

  oMestre := TAdoFiltroEspecial.Create(self);
  oDetalhe := TAdoFiltroEspecial.Create(self);
  oCorrente := TAdoFiltroEspecial.Create(self);

  ADOdsCLTCAD := DevolveQuery('SELECT * from cltcad where id = null',
    dmadofinan.Path_trabalho, '', ADOdsCLTCAD);

  with oMestre do
  begin
    oTable := ADOdsCLTCAD;
    oTable.Name := 'TABCLTCAD';
    oTable.BeforePost := tblCLTCadastBeforePost;
    oTable.BeforeDelete := tblCLTCadastBeforeDelete;
    // otable.OnCalcFields := tblCLTCadastCalcFields;
    dsCad.DataSet := oTable;
  end;

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  DBGMestre.Visible := false;
  oMestre.DbGrid := DBGMestre;
  // dsCad.Dataset.active := true;

  with oDetalhe do
  begin
    oTable := ADOdsCLTCAD;
    // oTable.Name := 'TABCLTCAD';
    // otable.BeforePost := tblCLTCadastBeforePost;
    // otable.BeforeDelete := tblCLTCadastBeforeDelete;
    // otable.OnCalcFields := tblCLTCadastCalcFields;
    // dsCad.DataSet := oTable;
  end;
  oDetalhe.DbGrid := DBGDetalhe;

  DBGDetalhe.DataSource := dsCad;
  EditeDetalhe := TArmeEdicao.Create(self, DBGDetalhe);
  EditeDetalhe.DbGrid := DBGDetalhe;
  DBGDetalhe.Visible := true;
  DBGDetalhe.Enabled := false;

  with oCorrente do
  begin
    oTable := ADOdsCLTCAD;
  end;
  oCorrente.DbGrid := DBCCorrente;

  DBCCorrente.DataSource := dsCad;
  EditeCCorrente := TArmeEdicao.Create(self, DBCCorrente);
  EditeCCorrente.DbGrid := DBCCorrente;
  DBCCorrente.Visible := true;
  DBCCorrente.Enabled := false;

  // salarios

  oAtualFolha := TAtualizaFolha_Cliente.Create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  // oAtualFolha.Enche_TabCodigo;

  adosalarios := TADODataSet.Create(self);
  adosalmin := TADODataSet.Create(self);
  adosalmin := DevolveQuery('SELECT * FROM TABSAL ORDER BY DATA',
    dmadofinan.Path_trabalho, '', adosalmin);

  oSalarios := TAdoFiltroEspecial.Create(self);
  adosalarios := TADODataSet.Create(self);
  try
    str := 'SELECT  CLTREAJ.*, cltcad.ult_atual, cltcad.salbase ' +
      ' FROM         REAJUSTE as CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' ((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) '
    // + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatDateTime('yyyymm',
      + ' and ' + ' (CLTREAJ.data <=  CTOD(''' + formatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) ' + ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adosalarios := DevolveQuery(str, dmadofinan.Path_trabalho, '',
      adosalarios);;

  except

    str := 'SELECT  CLTREAJ.TRAB,CLTREAJ.DATA,CLTREAJ.REAJ as REAJ_CALC,0 as MIN_CALC,0 as RESIDUO,0 AS PERCCONF, cltcad.ult_atual, cltcad.salbase '
      + ' FROM         CLTREAJ, cltcad ' +
      ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
      + ' ((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) '
      + ' and ' + ' (CLTREAJ.data <=  CTOD(''' + formatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) ' + ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adosalarios := DevolveQuery(str, dmadofinan.Path_trabalho, '', adosalarios);

  end;
  // adosalarios := DevolveQuery('SELECT * FROM REAJUSTE ORDER BY TRAB,DATA',
  // dmadofinan.Path_trabalho, '', adosalarios);

  adosalariostrab := TADODataSet.Create(self);
  adosalariostrab.Clone(adosalarios);
  adosalariostrab.Recordset := nil;
  adosalariostrab.Fields.Clear;
  // adoremunera.FieldDefs.Delete(0);

  { with adosalariostrab.FieldDefs.AddFieldDef do
    begin
    Name := 'VlrsalMin';
    DataType := ftBCD;
    end; }
  adosalariostrab.CreateDataSet;

  with oSalarios do
  begin
    oTable := adosalariostrab;
    dsSalarios.DataSet := oTable;
  end;

  oSalarios.Campos.Clear;
  oSalarios.Campos.AddValores('DATA', 'Data', 10, false, 0);
  oSalarios.Campos.AddValores('VLRSALBASE', 'Salario Base', 12, false, 0);
  oSalarios.Campos.AddValores('REAJ', 'Indice Reaj(%)', 12, false, 0);
  oSalarios.Campos.AddValores('VLRSALMIN', 'Salario Minimo', 12, false, 0);

  DBGSalarios.Visible := false;
  oSalarios.DbGrid := DBGSalarios;

  oSalarios.DbGrid.DataSource := dsSalarios;
  oSalarios.ConfigureDBGrid;
  if (oSalarios.oTable.Fields.FindField('REAJ') <> nil) then
    with oSalarios.oTable.Fields.FindField('REAJ') as TBCDField do
      DisplayFormat := '##,##0.00000';

  // DBGSalarios.Visible := true;

  with DBCBSetores do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onSetText := tblSetorSetText;
    onchange := DBCBSetoresChange;
  end;
  Preencha_CbSetores(TCustomCOmboBox(DBCBSetores)); // funcoes_prev

  with DBCBGlebas do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'Glecad';
    CharCase := ecuppercase;
    Field.onSetText := tblGlebaSetText;
    onEnter := DBCBGlebasEnter;
    // onChange := DBCBGLebasChange;
  end;

  with DBCBTipoRescisao do
  begin
    // Sorted := true;
    DataSource := dsCad;
    DataField := 'TIPODEMI';
    CharCase := ecuppercase;
    // Field.onSetText := tblAvulsoSetText;
    onEnter := TPMOVEnter;
    // onChange := DBCBGLebasChange;
  end;

  //categoria
  adocategoria := TadoDataSet.Create(self);

  adocategoria := DevolveQuery('SELECT * FROM CATEGORIA ORDER BY DESCRICAO',dmadofinan.PATH_TRABALHO,
  '',adocategoria);

  with DBCBCategoria do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'CATEGORIA';
    CharCase := ecuppercase;
  end;
  DBCBCategoria.Items.Clear;
  adocategoria.First;
  while not adocategoria.Eof  do
  begin
    DBCBCategoria.Items.Add(adocategoria.FieldbyName('DESCRICAO').AsString);
    adocategoria.Next;
  end;

  adocategoria.Destroy;


  DBCBTipoRescisao.Items.Clear;
  DBCBTipoRescisao.Items.Add('RESCISÃO S/JUSTA CAUSA,INICIATIVA EMPREGADOR');
  // S
  DBCBTipoRescisao.Items.Add('RESCISÃO POR CULPA RECÍPROCA OU FORÇA MAIOR ');
  // S
  DBCBTipoRescisao.Items.Add('RESCISÃO POR TERMINO DE CONTRATO A TERMO    ');
  // S
  DBCBTipoRescisao.Items.Add('RESCISÃO POR INICIATIVA DO EMPREGADO        ');
  // N
  DBCBTipoRescisao.Items.Add('OUTROS MOTIVOS                              ');

  DBCBTipoRescisao.Items.Add('FALECIMENTO                                 ');
  DBCBTipoRescisao.Items.Add('FALECIMENTO POR ACIDENTE DE TRABALHO        ');

  // ??
  DBCBTipoRescisao.Items.Add('                                            ');
  // ??

  with DBCBCor do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'COR';
    CharCase := ecuppercase;
  end;

  DBCBCor.Items.Clear;
  DBCBCor.Items.Add('INDIGENA     ');
  DBCBCor.Items.Add('BRANCA       ');
  DBCBCor.Items.Add('PRETA        ');
  DBCBCor.Items.Add('AMARELA      ');
  DBCBCor.Items.Add('PARDA        ');
  DBCBCor.Items.Add('NAO INFORMADO');

  with DBCBGrauIns do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'GRAUINST';
    CharCase := ecuppercase;
  end;

  DBCBGrauIns.Items.Clear;
  DBCBGrauIns.Items.Add('GRAU 01      ');
  DBCBGrauIns.Items.Add('GRAU 02      ');
  DBCBGrauIns.Items.Add('GRAU 03      ');
  DBCBGrauIns.Items.Add('GRAU 04      ');
  DBCBGrauIns.Items.Add('GRAU 05      ');
  DBCBGrauIns.Items.Add('GRAU 06      ');
  DBCBGrauIns.Items.Add('GRAU 07      ');
  DBCBGrauIns.Items.Add('GRAU 08      ');
  DBCBGrauIns.Items.Add('GRAU 09      ');
  DBCBGrauIns.Items.Add('GRAU 10      ');
  DBCBGrauIns.Items.Add('GRAU 11      ');
  DBCBGrauIns.Items.Add('NAO INFORMADO');

  with DBCBEStCivil do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'ESTCIVIL';
    CharCase := ecuppercase;
  end;

  DBCBEStCivil.Items.Clear;
  DBCBEStCivil.Items.Add('CASADO       ');
  DBCBEStCivil.Items.Add('DIVORCIADO   ');
  DBCBEStCivil.Items.Add('SOLTEIRO     ');
  DBCBEStCivil.Items.Add('UNIAO ESTAVEL');
  DBCBEStCivil.Items.Add('VIUVO        ');

  with DBCBSexo do
  begin
    Sorted := true;
    DataSource := dsCad;
    DataField := 'SEXO';
    CharCase := ecuppercase;
  end;

  DBCBSexo.Items.Clear;
  DBCBSexo.Items.Add('MASCULINO');
  DBCBSexo.Items.Add('FEMININO ');
  // DbCbSexo.Items.Add('         ');

  {
    ;
  }

  DBCBSetores.Field.onValidate := Valide_Setor;
  DBCBGlebas.Field.onValidate := Valide_Gleba;

  // dsCad.Dataset.active := false;

  MonteGrids;

  adoCLtFilhosMenores := TADODataSet.Create(self);
  adocltDependIR := TADODataSet.Create(self);
  strfilhosmenores := '';

  {
  }

end;

procedure TfrmCLTCAD.FormDestroy(Sender: TObject);
begin
  // frmCLTSEFIP.Destroy;
  oImprime.Destroy;
  EditeMestre.Destroy;
  oPesquisa.Destroy;
  oMestre.Destroy;
  EditeDetalhe.Destroy;
  EditeCCorrente.Destroy;
  adoCLtFilhosMenores.Destroy;
  adocltDependIR.Destroy;

  // oAtualFOlha.Destroy;
  inherited;
end;

procedure TfrmCLTCAD.spMontaClick(Sender: TObject);

var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;
  ano, mes, dia: word;
begin

  if oPesquisa.Pagina['Cadastro'] <> nil then
    exit;
  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('CODCAD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Codigo Trab.:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  oPesquisa.linhas.Add('NOMECAD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Nome Trab.:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;
  // oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @TesteCondicao;

  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('GLECAD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('ADMI/DEMI');
  decodeDAte(dtData1.DateTime, ano, mes, dia);
  periodo1.DateTime := EncodeDate(ano, mes, 01);
  Periodo2.DateTime := UltimodiaMes(dtData1.Date);
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Situação:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := cbTransferencia;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @ComparePeriodoDemi;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 1] := periodo1;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 2] := Periodo2;

  oPesquisa.linhas.Add('CATEGORIA');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Categoria:';
  // oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @TesteCondicao;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;

  oPesquisa.NovaPagina('Cadastro');
  oPesquisa.Pagina['Cadastro'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;

  oPesquisa.OnExit := SaidoFiltro;

end;


procedure TfrmCLTCAD.FiltroMestre;

var
  tmestre: integer;

  i, j, ind: integer;
  tvalor: double;
  torder, tdemi, tadmi, str: string;

  ano, mes, dia, anoH, mesH, DiaH: word;
  limitedata: Tdate;
begin


  // Pegue os Dados Do Filtro e Classifique para a PEsquisa
  // CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);

  with oMestre do
  begin

    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  torder := '';
  tdemi := '';
  tadmi := '';
  torder := '';
 
  if (RGDemitidos.ItemIndex = 0) then
    tdemi := ' ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 8) > '''
      + formatDateTime('yyyymmdd', dtData1.Date) + ''')) AND ' +
      ' ( (substr(dtos(CLTCAD.prazo), 1, 6) = '''') or (substr(dtos(CLTCAD.prazo), 1, 8) > '''
      + formatDateTime('yyyymmdd', dtData1.Date) + '''))   '
  else
    tdemi := ' ( (substr(dtos(CLTCAD.demi), 1, 6) <> '''') and (substr(dtos(CLTCAD.demi), 1, 8) <= '''
      + formatDateTime('yyyymmdd', dtData1.Date) + '''))  ';

  tadmi := ' ( (substr(dtos(CLTCAD.admi), 1, 6) <> '''') and (substr(dtos(CLTCAD.admi), 1, 8) < '''
    + formatDateTime('yyyymmdd', dtData1.Date) + '''))  ';

  { datastringdetalhe := dmadotrab.oPesquisa.Criterio['Geral'].dump;
    if (datastringdetalhe <> '') then
    datastringdetalhe := ' AND '+ datastringdetalhe;
  }

  dataString := oPesquisa.Criterio['Cadastro'].dump;
  if (dataString <> '') then
    dataString := dataString + ' AND ';

  str := dataString + tdemi + ' AND ' + tadmi;

  // oMestre.oTable.OnCalcFields := nil;
  // oMestre.oTable.Active := false;

  // Prepara Query para ndependentes
  decodeDAte(dtData1.Date, anoH, mesH, DiaH);

  try
   limitedata := EncodeDate(anoH - 14, mesH, DiaH);
  except
  if (mesH = 2) then
     limitedata := EncodeDate(anoH - 14, mesH, DiaH-1)
   else
     limitedata := EncodeDate(anoH - 14, mesH, DiaH);

  end;

  strfilhosmenores := 'SElect *   from cltfilho where SUBS(DTOS(NASC),1,6) >='''
    + formatDateTime('yyyymm', limitedata) + '''';
  adoCLtFilhosMenores := DevolveQuery(strfilhosmenores,
    dmadofinan.Path_trabalho, '', adoCLtFilhosMenores);

  strfilhosdependIr :=
    'SELECT * FROM IRDEPEND WHERE  ( (substr(dtos(DATA), 1, 6) <> '''') and (substr(dtos(DATA), 1, 8) < '''
    + formatDateTime('yyyymmdd', dtData1.Date + 6) + ''')) ORDER BY DATA ';
  adocltDependIR := DevolveQuery(strfilhosdependIr, dmadofinan.Path_trabalho,
    '', adocltDependIR);

  oMestre.oTable := DevolveQuery('SElect *   from cltcad where ' + str + torder,
    dmadofinan.Path_trabalho, '', oMestre.oTable);

  with oMestre.oTable do
  begin
    while not eof do
    begin
      tblCLTCadastCalcFields(oMestre.oTable);
      oMestre.oTable.Next;
    end;
  end;

  if RgOrdem.ItemIndex = 0 then
    oMestre.oTable.Sort := 'NOMECAD'
  else if RgOrdem.ItemIndex = 1 then
    oMestre.oTable.Sort := 'CODCAD'
  else
    oMestre.oTable.Sort := 'NUMERO';

  oMestre.oTable.Filtered := false;
  StatusBar1.Panels.Clear;
  StatusBar1.Panels.Add;
  StatusBar1.Panels[0].Text := 'Total Empregados:' +
    IntToStr(oMestre.oTable.RecordCount);
  StatusBar1.Panels[0].Width := 200;
  StatusBar1.Panels.Add;
  oMestre.oTable.Filter := 'MENSALISTA = ''X''';
  oMestre.oTable.Filtered := true;
  StatusBar1.Panels[1].Width := 200;
  StatusBar1.Panels[1].Text := 'Mensalistas:' +
    IntToStr(oMestre.oTable.RecordCount);
  StatusBar1.Panels.Add;
  oMestre.oTable.Filter := 'MENSALISTA = null ';
  oMestre.oTable.Filtered := true;
  StatusBar1.Panels[2].Width := 200;
  StatusBar1.Panels[2].Text := 'Trab.Rural:' +
    IntToStr(oMestre.oTable.RecordCount);

  oMestre.oTable.Filtered := false;
  oMestre.oTable.Filter := '';
  // oMestre.oTable.AutoCalcFields := true;
  // oMestre.oTable.OnCalcFields := tblCLTCadastCalcFields;

  with oMestre do
  begin

    oTable.EnableControls;

    if oTable.active = false then
      oTable.active := true;

    oTable.First;
  end;
end;

procedure TfrmCLTCAD.MonteGrids;
var
  campo: TField;
  i: integer;
begin
  with oMestre do
  begin
    campo := oTable.FindField('TIPODEMI');
    if campo <> nil then
    begin

      campo.onSetText := tblTpMovSetText;
      campo.OnGetText := tblTpMovGetText;
    end;
    campo := oTable.FindField('SEXO');
    if campo <> nil then
    begin

      campo.onSetText := tblSexoSetText;
      campo.OnGetText := tblSexoGetText;
    end;

    campo := oTable.FindField('ESTCIVIL');
    if campo <> nil then
    begin

      campo.onSetText := tblEstadoCivilSetText;
      campo.OnGetText := tblEstadoCivilGetText;
    end;

    campo := oTable.FindField('COR');
    if campo <> nil then
    begin

      campo.onSetText := tblCorSetText;
      campo.OnGetText := tblCorGetText;
    end;

    campo := oTable.FindField('GRAUINST');
    if campo <> nil then
    begin

      campo.onSetText := tblGrauInstSetText;
      campo.OnGetText := tblGrauInstGetText;
    end;

    Campos.Clear;
    Campos.AddValores('NUMERO', 'Numero', 6, false, 0);
    Campos.AddValores('CODCAD', 'Codigo', 6, false, 0);
    Campos.AddValores('NOMECAD', 'Nome Trabalhador', 55, false, 0);
    Campos.AddValores('SETOR', 'Peq.Emp.', 6, false, 0);
    Campos.AddValores('GLECAD', 'C.R.', 6, false, 0);
    Campos.AddValores('NASC', 'Nasc.', 10, false, 0);
    Campos.AddValores('ADMI', 'Admissao', 10, false, 0);
    Campos.AddValores('COD_ADMI', 'Cod.Adm.', 0, false, 0);
    // Campos.AddValores('DEPENDCalc','Deps.' ,4,false,0);
    Campos.AddValores('DEPEND', 'Deps.', 4, false, 0);
    Campos.AddValores('SALBASE', 'Sal.Base', 0, false, 0);
    Campos.AddValores('CARTTRAB', 'Cart.Trab.', 10, false, 0);
    Campos.AddValores('Serie', 'Serie', 11, false, 0);
    Campos.AddValores('EMICTRAB', 'Emissao CT', 10, false, 0);
    Campos.AddValores('CARTIDENT', 'Cart.Ident.', 18, false, 0);
    Campos.AddValores('EMICID', 'Emissao RG', 10, false, 0);
    Campos.AddValores('CTA_FGTS', 'Cta.FGTS', 10, false, 0);
    Campos.AddValores('OPCAO', 'Opcao FGTS', 10, false, 0);
    Campos.AddValores('INSCPIS', 'Insc.PIS', 14, false, 0);
    Campos.AddValores('EMIPIS', 'Emissao PIS', 10, false, 0);
    Campos.AddValores('CBO', 'CBO', 8, false, 0);
    Campos.AddValores('CATEGORIA', 'Categoria Funcional', 32, false, 0);
    Campos.AddValores('CPF', 'CPF', 11, false, 0);

    Campos.AddValores('MENSALISTA', 'Mensalista', 1, false, 0);
    Campos.AddValores('DTAFGTS', 'Dta Caixa', 0, false, 0);
    Campos.AddValores('VLRFGTS', 'Sdo FGTS', 12, true, 0);
    Campos.AddValores('PRAZO', 'Prazo Contrato', 10, false, 0);
    Campos.AddValores('DEMI', 'Demissao', 10, false, 0);
    Campos.AddValores('TIPODEMI', 'Tp Demissão', 20, false, 0);
    Campos.AddValores('AVISO', 'Aviso', 1, false, 0);
    Campos.AddValores('SALRESC', 'Sal.Rescisão', 12, false, 0);
    // Campos.AddValores('IRDEPENDCalc','I.R.Deps.' ,4,false,0);
    Campos.AddValores('IRDEPEND', 'I.R.Deps.', 4, false, 0);

  end;

  with oDetalhe do
  begin
    Campos.Clear;
    // Campos.AddValores('SEXO','Genero' ,10,false,0);
    // Campos.AddValores('ESTCIVIL','Est.Civil' ,10,false,0);
    // Campos.AddValores('COR','Cor ' ,10,false,0);

    Campos.AddValores('NOMECAD', 'Nome Trabalhador', 35, false, 0);

    Campos.AddValores('SEXO', 'Genero', 10, false, 0);

    Campos.AddValores('ESTCIVIL', 'Est.Civil', 10, false, 0);

    Campos.Add('');

    Campos.campo[Campos.Count - 1] := 'COR';
    Campos.Cabecalho[Campos.Count - 1] := 'Cor';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('');

    Campos.campo[Campos.Count - 1] := 'GRAUINST';
    Campos.Cabecalho[Campos.Count - 1] := 'Grau Inst.';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'MAE';
    Campos.Cabecalho[Campos.Count - 1] := 'Nome da Mãe';
    Campos.Tamanho[Campos.Count - 1] := 30;
    // se for string
    // Columns[Columns.Count-1].Width := 40 * 6 ;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'PAI';
    Campos.Cabecalho[Campos.Count - 1] := 'Nome do Pai';
    Campos.Tamanho[Campos.Count - 1] := 30;
    // se for string
    // Columns[Columns.Count-1].Width := 40 * 6 ;
    // Campos.Tamanho[Campos.Count-1] := 35;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'CONJUGE';
    Campos.Cabecalho[Campos.Count - 1] := 'Nome do Conjuge';
    Campos.Tamanho[Campos.Count - 1] := 30;
    // se for string
    // Campos.Tamanho[Campos.Count-1] := 35;
    // Columns[Columns.Count-1].Width := 40 * 6 ;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'NCIDADE';
    Campos.Cabecalho[Campos.Count - 1] := 'LOCAL de NASCIMENTO';
    Campos.Tamanho[Campos.Count - 1] := 20;
    // se for string
    // Campos.Tamanho[Campos.Count-1] := 20;
    // Columns[Columns.Count-1].Width := 20 * 6 ;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'NUF';
    Campos.Cabecalho[Campos.Count - 1] := 'UF';
    // se for string
    // Campos.Tamanho[Campos.Count-1] := 2;
    // Columns[Columns.Count-1].Width := 3 * 6 ;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'TITELEITOR';
    Campos.Cabecalho[Campos.Count - 1] := 'Tit.Eleitor';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'RESERV';
    Campos.Cabecalho[Campos.Count - 1] := 'Reservista';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'RESERV_CAT';
    Campos.Cabecalho[Campos.Count - 1] := 'Catg';
    Campos.Tamanho[Campos.Count - 1] := 2;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'TPSANGUE';
    Campos.Cabecalho[Campos.Count - 1] := 'Tp Sangue';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'END_RUA';
    Campos.Cabecalho[Campos.Count - 1] := 'Rua/N./Bairro';
    Campos.Tamanho[Campos.Count - 1] := 30;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'END_CID';
    Campos.Cabecalho[Campos.Count - 1] := 'Cidade';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'END_UF';
    Campos.Cabecalho[Campos.Count - 1] := 'UF';
    Campos.Tamanho[Campos.Count - 1] := 2;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'END_CEP';
    Campos.Cabecalho[Campos.Count - 1] := 'CEP';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'DEFIC';
    Campos.Cabecalho[Campos.Count - 1] := 'Deficiente?';
    Campos.Tamanho[Campos.Count - 1] := 1;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'TPDEFIC';
    Campos.Cabecalho[Campos.Count - 1] := 'Tp Deficiencia';
    Campos.Tamanho[Campos.Count - 1] := 1;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'APRENDIZ';
    Campos.Cabecalho[Campos.Count - 1] := 'Aprendiz';
    Campos.Tamanho[Campos.Count - 1] := 1;
  end;

  with oCorrente do
  begin
    Campos.Clear;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'NOMECAD';
    Campos.Cabecalho[Campos.Count - 1] := 'Nome Trabalhador';
    // se for string
    Campos.Tamanho[Campos.Count - 1] := 35;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'BANCO1';
    Campos.Cabecalho[Campos.Count - 1] := 'BCO';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'AGENCIA1';
    Campos.Cabecalho[Campos.Count - 1] := 'AGENCIA';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'CONTA1';
    Campos.Cabecalho[Campos.Count - 1] := 'C/C.';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('');
    Campos.campo[Campos.Count - 1] := 'BCOAGCC';
    Campos.Cabecalho[Campos.Count - 1] := 'OBS.';
    Campos.Tamanho[Campos.Count - 1] := 16;

  end;

  /// MONTE NA RAÇA o DBGDETALHE
  { with DBGDetalhe do
    begin
    Columns.Clear;

    //    Campos.AddValores('SEXO','Genero' ,10,false,0);
    //   Campos.AddValores('ESTCIVIL','Est.Civil' ,10,false,0);
    //   Campos.AddValores('COR','Cor ' ,10,false,0);

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'NOMECAD';
    Columns[Columns.Count-1].Title.Caption := 'Nome Trabalhador';
    // se for string
    Columns[Columns.Count-1].Field.DisplayWidth := 25;


    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'SEXO';
    Columns[Columns.Count-1].Title.Caption := 'Genero';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'ESTCIVIL';
    Columns[Columns.Count-1].Title.Caption := 'Est.Civil';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'COR';
    Columns[Columns.Count-1].Title.Caption := 'Cor';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;


    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'MAE';
    Columns[Columns.Count-1].Title.Caption := 'Nome da Mãe';
    Columns[Columns.Count-1].Field.DisplayWidth := 30;
    // se for string
    // Columns[Columns.Count-1].Width := 40 * 6 ;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'PAI';
    Columns[Columns.Count-1].Title.Caption := 'Nome do Pai';
    Columns[Columns.Count-1].Field.DisplayWidth := 30;
    // se for string
    // Columns[Columns.Count-1].Width := 40 * 6 ;
    //   Columns[Columns.Count-1].Field.DisplayWidth := 35;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'CONJUGE';
    Columns[Columns.Count-1].Title.Caption := 'Nome do Conjuge';
    Columns[Columns.Count-1].Field.DisplayWidth := 30;
    // se for string
    //  Columns[Columns.Count-1].Field.DisplayWidth := 35;
    // Columns[Columns.Count-1].Width := 40 * 6 ;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'NCIDADE';
    Columns[Columns.Count-1].Title.Caption := 'LOCAL de NASCIMENTO';
    Columns[Columns.Count-1].Field.DisplayWidth := 20;
    // se for string
    // Columns[Columns.Count-1].Field.DisplayWidth := 20;
    // Columns[Columns.Count-1].Width := 20 * 6 ;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'NUF';
    Columns[Columns.Count-1].Title.Caption := 'UF';
    // se for string
    // Columns[Columns.Count-1].Field.DisplayWidth := 2;
    // Columns[Columns.Count-1].Width := 3 * 6 ;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'TITELEITOR';
    Columns[Columns.Count-1].Title.Caption := 'Tit.Eleitor';
    Columns[Columns.Count-1].Field.DisplayWidth := 12;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'RESERV';
    Columns[Columns.Count-1].Title.Caption := 'Reservista';
    Columns[Columns.Count-1].Field.DisplayWidth := 8;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'RESERV_CAT';
    Columns[Columns.Count-1].Title.Caption := 'Catg';
    Columns[Columns.Count-1].Field.DisplayWidth := 2;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'TPSANGUE';
    Columns[Columns.Count-1].Title.Caption := 'Tp Sangue';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'END_RUA';
    Columns[Columns.Count-1].Title.Caption := 'Rua/N./Bairro';
    Columns[Columns.Count-1].Field.DisplayWidth := 30;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'END_CID';
    Columns[Columns.Count-1].Title.Caption := 'Cidade';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'END_UF';
    Columns[Columns.Count-1].Title.Caption := 'UF';
    Columns[Columns.Count-1].Field.DisplayWidth := 2;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'END_CEP';
    Columns[Columns.Count-1].Title.Caption := 'CEP';
    Columns[Columns.Count-1].Field.DisplayWidth := 10;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'DEFIC';
    Columns[Columns.Count-1].Title.Caption := 'Deficiente?';
    Columns[Columns.Count-1].Field.DisplayWidth := 1;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'TPDEFIC';
    Columns[Columns.Count-1].Title.Caption := 'Tp Deficiencia';
    Columns[Columns.Count-1].Field.DisplayWidth := 1;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'APRENDIZ';
    Columns[Columns.Count-1].Title.Caption := 'Aprendiz';
    Columns[Columns.Count-1].Field.DisplayWidth := 1;
    end;

    with DBCCorrente do
    begin
    Columns.Clear;


    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'NOMECAD';
    Columns[Columns.Count-1].Title.Caption := 'Nome Trabalhador';
    // se for string
    Columns[Columns.Count-1].Field.DisplayWidth := 25;


    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'BANCO1';
    Columns[Columns.Count-1].Title.Caption := 'BCO';
    Columns[Columns.Count-1].Field.DisplayWidth := 3;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'AGENCIA1';
    Columns[Columns.Count-1].Title.Caption := 'AGENCIA';
    Columns[Columns.Count-1].Field.DisplayWidth := 6;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'CONTA1';
    Columns[Columns.Count-1].Title.Caption := 'C/C.';
    Columns[Columns.Count-1].Field.DisplayWidth := 8;

    Columns.Add;
    Columns[Columns.Count-1].FieldName := 'BCOAGCC';
    Columns[Columns.Count-1].Title.Caption := 'OBS.';
    Columns[Columns.Count-1].Field.DisplayWidth := 15;



    end;
  }

end;

{
}

procedure TfrmCLTCAD.sbConsultaClick(Sender: TObject);
begin
  oMestre.oTable.DisableControls;

  // if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;




  // dmFinan.dsTrabCad.DataSet.active := true;
  // dmFinan.dsTrabMov.DataSet.active := true;

  // oMestre.Otable.Active := true;

  FiltroMestre;

  oMestre.oTable.EnableControls;
  dsCad.DataSet.EnableControls;

  DBGMestre.Visible := false;
  oMestre.DbGrid.DataSource := dsCad;

  DBGMestre.DataSource := dsCad;
  dsDados := dsCad;

  oMestre.ConfigureDBGrid;

  with oMestre.oTable.Fields.FieldByName('NUMERO') as TBCDField do
  begin
    EditFormat := '##,##0';
    DisplayFormat := '##,##0';
  end;

  { with  oMestre.oTable.Fields.FieldByName('DEPENDCALC') as TBCDField do
    begin
    DisplayFormat :=  '##,##0';
    end; }
  with oMestre.oTable.Fields.FieldByName('DEPEND') as TBCDField do
  begin
    DisplayFormat := '##,##0';
  end;

  with DBGMestre do
  begin
    if Width > DBGMestre.Parent.Width then
      Width := DBGMestre.Parent.Width - 12;
    Left := ((DBGMestre.Parent.Width - Width) div 2) - 1;
  end;

  oDetalhe.ConfigureDBGrid;
  oCorrente.ConfigureDBGrid;

  oMestre.oTable.First;
  oMestre.DbGrid.Refresh;
  // oMestre.ColocaTotal;

  MonteEdits;

  with EditeMestre do
  begin
    EPanel.Parent := PnGrid.Parent;
    Top := PnGrid.Top + -60;
    Left := PnGrid.Left; // + ((PnGrid.width - Epanel.width) div 2) - 1;
  end;

  with EditeDetalhe do
  begin
    EPanel.Parent := PnGrid.Parent;
    Top := PnGrid.Top + -30;
    Left := PnGrid.Left; // + ((PnGrid.width - Epanel.width) div 2) - 1;
  end;

  with EditeCCorrente do
  begin
    EPanel.Parent := PnGrid.Parent;
    Top := PnGrid.Top + -30;
    Left := PnGrid.Left; // + ((PnGrid.width - Epanel.width) div 2) - 1;
  end;

  recomece := false;

  EditeDados := EditeMestre;
  DBGMestre.Visible := true;
  oMestre.DbGrid.SetFocus;

end;

procedure TfrmCLTCAD.MonteEdits;
begin

  with EditeMestre do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[CODCAD_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[CODCAD_A]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_CodCad;
      Field.onSetText := tblCLTCadastCODCADSetText;
      with Field as TStringField do
      begin
        EditMask := '9999';
      end;
    end;

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[NOMECAD_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[NOMECAD_A]);
    OEdite[Count - 1, 1].Width := DBGMestre.Columns[NOMECAD_A].Field.Size * 12;

    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[SETOR_A].Title.Caption;
    OEdite[Count - 1, 0] := DBCBSetores;

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[GLECAD_A].Title.Caption;
    OEdite[Count - 1, 1] := DBCBGlebas;

    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[NASC_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[NASC_A]);

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[ADMI_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[ADMI_A]);

    Cabecalho[Count - 1, 2] := DBGMestre.Columns[COD_ADMI].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGMestre.Columns[COD_ADMI]);

    { Cabecalho[Count-1,3] := DBGMestre.Columns[].Title.caption;
      OEdite[Count-1,3] := CrieDBEDit(DBGMestre.Columns[]); }

    Cabecalho[Count - 1, 3] := DBGMestre.Columns[SALBASE_A].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGMestre.Columns[SALBASE_A]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      with Field as TBCDField do
      begin
        EditFormat := '###0.000000';
        DisplayFormat := '###0.000000';
      end;
    end;

    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[CARTTRAB_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[CARTTRAB_A]);

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[Serie_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[Serie_A]);

    Cabecalho[Count - 1, 2] := DBGMestre.Columns[EMICTRAB_A].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGMestre.Columns[EMICTRAB_A]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        onSetText := AceitaDataVazia;
      end;
    end;

    Cabecalho[Count - 1, 3] := DBGMestre.Columns[CARTIDENT_A].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGMestre.Columns[CARTIDENT_A]);

    Cabecalho[Count - 1, 4] := DBGMestre.Columns[EMIID_A].Title.Caption;
    OEdite[Count - 1, 4] := CrieDBEDit(DBGMestre.Columns[EMIID_A]);
    with OEdite[Count - 1, 4] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        onSetText := AceitaDataVazia;
      end;
    end;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[CTA_FGTS_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[CTA_FGTS_A]);

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[OPCAO_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[OPCAO_A]);

    Cabecalho[Count - 1, 2] := DBGMestre.Columns[INSCPIS_A].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGMestre.Columns[INSCPIS_A]);

    Cabecalho[Count - 1, 3] := DBGMestre.Columns[EMIPIS_A].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGMestre.Columns[EMIPIS_A]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        onSetText := AceitaDataVazia;
      end;
    end;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[CBO_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[CBO_A]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      with Field as TBCDField do
      begin
        EditFormat := '#####';
        DisplayFormat := '#####';
      end;
    end;

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[CATEGORIA_A].Title.Caption;
    OEdite[Count - 1, 1] :=  DBCBCAtegoria;//

    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[CPF_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[CPF_A]);

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[MENSALISTA_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[MENSALISTA_A]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      with Field as TStringField do
      begin
        onValidate := Valide_Mensalista;
      end;
    end;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[DTAFGTS_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[DTAFGTS_A]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        onSetText := AceitaDataVazia;
      end;
    end;

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[VLRFGTS_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[VLRFGTS_A]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      with Field as TBCDField do
      begin
        EditFormat := '####.###,##';
        DisplayFormat := '####.###,##';
      end;
    end;

    Add('');
    Cabecalho[Count - 1, 1] := DBGMestre.Columns[DEMI_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[DEMI_A]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        onSetText := AceitaDataVazia;
      end;
    end;

    Cabecalho[Count - 1, 2] := DBGMestre.Columns[TIPODEMI_A].Title.Caption;
    OEdite[Count - 1, 2] := DBCBTipoRescisao;

    Cabecalho[Count - 1, 3] := DBGMestre.Columns[AVISO_A].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGMestre.Columns[AVISO_A]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      onEnter := TPMOVEnter;
      with Field as TStringField do
      begin
        onValidate := Valide_Mensalista;
      end;

      Cabecalho[Count - 1, 4] := DBGMestre.Columns[SALRESC_A].Title.Caption;
      OEdite[Count - 1, 4] := CrieDBEDit(DBGMestre.Columns[SALRESC_A]);
      with OEdite[Count - 1, 4] as TDBEdit do
      begin
        onEnter := TPMOVEnter;
        with Field as TBCDField do
        begin
          EditFormat := '####.###,##';
          DisplayFormat := '####.###,##';
        end;
      end;

    end;

  end;
  EditeMestre.ArmeEdicao;

  with EditeDetalhe do
  begin
    Clear;

    Add('');

    Cabecalho[Count - 1, 0] := DBGDetalhe.Columns[1].Title.Caption;
    OEdite[Count - 1, 0] := DBCBSexo;

    Cabecalho[Count - 1, 1] := DBGDetalhe.Columns[2].Title.Caption;
    OEdite[Count - 1, 1] := DBCBEStCivil;

    Cabecalho[Count - 1, 2] := DBGDetalhe.Columns[3].Title.Caption;
    OEdite[Count - 1, 2] := DBCBCor;

    Cabecalho[Count - 1, 3] := DBGDetalhe.Columns[4].Title.Caption;
    OEdite[Count - 1, 3] := DBCBGrauIns;

    Add('');
    // mae,pai,conjuge
    Cabecalho[Count - 1, 0] := DBGDetalhe.Columns[5].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGDetalhe.Columns[5]);
    OEdite[Count - 1, 0].Width := OEdite[Count - 1, 0].Width + (15 * 6);

    Cabecalho[Count - 1, 1] := DBGDetalhe.Columns[6].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGDetalhe.Columns[6]);
    OEdite[Count - 1, 1].Width := OEdite[Count - 1, 1].Width + (15 * 6);

    Add('');
    Cabecalho[Count - 1, 0] := DBGDetalhe.Columns[7].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGDetalhe.Columns[7]);
    OEdite[Count - 1, 0].Width := OEdite[Count - 1, 0].Width + (15 * 6);

    // cidade
    Cabecalho[Count - 1, 1] := DBGDetalhe.Columns[8].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGDetalhe.Columns[8]);
    OEdite[Count - 1, 1].Width := OEdite[Count - 1, 1].Width + (8 * 6);

    // estado
    Cabecalho[Count - 1, 2] := DBGDetalhe.Columns[9].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGDetalhe.Columns[9]);
    OEdite[Count - 1, 2].Width := OEdite[Count - 1, 2].Width + (4 * 6);

    Add('');
    Cabecalho[Count - 1, 0] := DBGDetalhe.Columns[10].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGDetalhe.Columns[10]);

    Cabecalho[Count - 1, 1] := DBGDetalhe.Columns[11].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGDetalhe.Columns[11]);

    Cabecalho[Count - 1, 2] := DBGDetalhe.Columns[12].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGDetalhe.Columns[12]);

    Cabecalho[Count - 1, 3] := DBGDetalhe.Columns[13].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGDetalhe.Columns[13]);
    OEdite[Count - 1, 3].Width := OEdite[Count - 1, 3].Width + (8 * 6);

    Add('');
    Cabecalho[Count - 1, 0] := DBGDetalhe.Columns[14].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGDetalhe.Columns[14]);
    OEdite[Count - 1, 0].Width := OEdite[Count - 1, 0].Width + (25 * 6);

    Cabecalho[Count - 1, 1] := DBGDetalhe.Columns[15].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGDetalhe.Columns[15]);
    OEdite[Count - 1, 1].Width := OEdite[Count - 1, 1].Width + (20 * 6);

    Cabecalho[Count - 1, 2] := DBGDetalhe.Columns[16].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGDetalhe.Columns[16]);
    OEdite[Count - 1, 2].Width := OEdite[Count - 1, 2].Width + (4 * 6);

    Cabecalho[Count - 1, 3] := DBGDetalhe.Columns[17].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGDetalhe.Columns[17]);
    OEdite[Count - 1, 3].Width := OEdite[Count - 1, 3].Width + (6 * 6);


    ArmeEdicao;
  end;

  with EditeCCorrente do
  begin
    Clear;

    Add('');

    Cabecalho[Count - 1, 0] := DBCCorrente.Columns[1].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBCCorrente.Columns[1]);

    Cabecalho[Count - 1, 1] := DBCCorrente.Columns[2].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBCCorrente.Columns[2]);

    Cabecalho[Count - 1, 2] := DBCCorrente.Columns[3].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBCCorrente.Columns[3]);

    Add('');

    Cabecalho[Count - 1, 0] := DBCCorrente.Columns[4].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBCCorrente.Columns[4]);

    ArmeEdicao;

  end;

end;

procedure TfrmCLTCAD.FormClose(Sender: TObject; var Action: TCloseAction);
begin

  If ExisteForm(TFrmCLTFamilia, FrmCLTFamilia) then
  begin
    FrmCLTFamilia.Close;
    // abort;
  end;
  // else
  // begin
  // if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;
  // end;

  Action := CAFREE;
  inherited;
end;

procedure TfrmCLTCAD.DBCBSetoresChange(Sender: TObject);
begin
  DBCBGlebas.Clear;
  DBCBGlebas.Text := '';
end;

procedure TfrmCLTCAD.dtData1Change(Sender: TObject);
begin
  inherited;
  DBGMestre.Visible := false;
end;

procedure TfrmCLTCAD.DBCBGlebasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBSetores, Copy(DBCBSetores.Text, 1, TAM_SETOR)) = -1 then
    exit;
  Preencha_CbCentro(TCustomCOmboBox(Sender),
    TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;

procedure TfrmCLTCAD.Valide_Setor(Sender: TField);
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

procedure TfrmCLTCAD.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebas.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tdoc) then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBGlebas), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TfrmCLTCAD.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := Copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TfrmCLTCAD.AceitaDataVazia(Sender: TField; const Text: String);
begin
  if (Text = '  /  /    ') or (Text = '  /  /  ') or (Text = '') then
    TDateField(Sender).asstring := ''
  else
    try
      TDateField(Sender).value := strtodate(Text)
    except
      showmessage('Data Invalida');
      abort;
    end;

end;

procedure TfrmCLTCAD.tblGlebaSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := Copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

procedure TfrmCLTCAD.Valide_CodCad(Sender: TField);
  function EmissorExiste(tcampo: string): Boolean;
  var
    arrayjson: TJSonArray;
  begin
    arrayjson := GenericoPesquisaCampo
      ('Select CODCAD FROM CLTCAD WHERE CODCAD = ''' + tcampo + '''',
      dmadofinan.Path_trabalho);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin
  with Sender as TStringField do
  begin
    if value = '' then
    begin
      raise EInvalidOp.CreateFmt('Codigo é necessário', []);
      exit;
    end;

    if (DataSet.State in [dsInsert, dsEdit]) and EmissorExiste(value) then
    begin
      raise EInvalidOp.CreateFmt('Codigo  já Existe', []);
    end;
  end;

end;

{ function EmissorExiste(tcampo:string;regAnt:LongInt):Boolean;
  var
  BMark : TBookMark;
  tindexName : string;
  tativo : boolean;
  begin
  result := false;
  try
  with dmtrab.tblCLTCAD do
  begin
  tativo := Active;
  if Active = false then Active := true;
  BMark := GetBookmark;
  tindexname := IndexName;
  IndexName := 'ICLTC1';
  IndexDefs.Update;
  setkey;
  fieldbyName('CODCAD').asString := tcampo;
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
  raise EInvalidOp.CreateFmt('Codigo  já Existe',[]);
  end;
  end;

  end;
}

procedure TfrmCLTCAD.tbfamiliaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else

    if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmCLTCAD.tbfamiliaExecute(Sender: TObject);
begin
  _OpenWindow(TFrmCLTFamilia, FrmCLTFamilia);

end;

function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

end;

procedure TfrmCLTCAD.tblCLTCadastCalcFields(DataSet: TDataSet);
var
  obeforepost: TDataSetNotifyEvent;
  oafterpost: TDataSetNotifyEvent;

begin
  try
    with DataSet do
    begin
      obeforepost := BeforePost;
      oafterpost := AfterPost;
      BeforePost := nil;
      AfterPost := nil;
      adoCLtFilhosMenores.Filter := 'CODCAD = ''' + FieldByName('CODCAD')
        .asstring + '''';
      adoCLtFilhosMenores.Filtered := true;
      Edit;
      // FieldByName('DependCalc').asInteger :=adoCLtFilhosMenores.RecordCount;
      FieldByName('Depend').asInteger := adoCLtFilhosMenores.RecordCount;
      Post;
      adoCLtFilhosMenores.Filtered := false;

      adocltDependIR.Filter := 'CODCAD = ''' + FieldByName('CODCAD')
        .asstring + '''';
      adocltDependIR.Filtered := true;
      if adocltDependIR.RecordCount > 0 then
      begin
        adocltDependIR.Last;
        Edit;
        // FieldByName('IRDEPENDCalc').asInteger :=adocltDependIR.FieldByName('NDEPEND').AsInteger;
        FieldByName('IRDEPEND').asInteger := adocltDependIR.FieldByName
          ('NDEPEND').asInteger;
        Post;
      end
      else
      begin
        Edit;
        // FieldByName('IRDEPENDCalc').asInteger :=0;
        FieldByName('IRDEPEND').asInteger := 0;
        Post;
      end;
      adocltDependIR.Filtered := false;
    end;
  finally
    with DataSet do
    begin
      BeforePost := obeforepost;
      AfterPost := oafterpost;
    end;
  end;

end;

procedure TfrmCLTCAD.tblCLTCadastBeforeDelete(DataSet: TDataSet);
var
  str: string;
begin
  if not(MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;

  // delete todos os filhos do cltfilho associado a este registro

  str := 'DELETE FROM cltfilho WHERE cltfilho.codcad = ''' +
    DataSet.FieldByName('CODCAD').asstring + '''';
  if not GenericoAdoEdite(str, dmadofinan.Path_trabalho) then
    showmessage('Problemas na Exclusao dos Filhos Relacionados ao Trabalhador');

  DeleteRegistro(DataSet, dmadofinan.Path_trabalho, 'CLTCAD');
end;

procedure TfrmCLTCAD.tblCLTCadastBeforePost(DataSet: TDataSet);
var
  oexclui: TStrings;
  tnumero: integer;
  arrayjson: TJSonArray;
  arrayjson2: TJSonArray;
  str: string;

begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;
  if DataSet.State in [dsInsert] then
  begin
    tnumero := 1;
    str := 'Select MAX(NUMERO) from CLTCAD';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.Path_trabalho);
    if (arrayjson.Size > 0) then
    begin
       try

          tnumero := strtoint((arrayjson.Get(0).value)) + 1;
      except
          tnumero := trunc(strtofloat((arrayjson.Get(0).value))) + 1;

       end;
    end;
    DataSet.FieldByName('NUMERO').asInteger := tnumero;
  end;

  oexclui := TStringList.Create;

  oexclui.Add('DEPENDCALC');
  oexclui.Add('IRDEPENDCALC');
  GraveRegistro(DataSet, dmadofinan.Path_trabalho, 'CLTCAD', oexclui);
end;

procedure TfrmCLTCAD.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Cadastro'] = nil then
    exit;

  with oPesquisa.Pagina['Cadastro'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).Parent := self;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;
end;

procedure TfrmCLTCAD.ImprimeUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else

    if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmCLTCAD.ImprimeExecute(Sender: TObject);
begin

  oImprime.tipoRelatorio := 'S';
  oImprime.DbGrid := DBGMestre;

  oImprime.empresa := dmadofinan.UD_NOMEFIRMA;//'M.Libanio S.A.';
{$IFNDEF MLSA}
  oImprime.empresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}
  oImprime.Cabecalho := 'LISTAGEM DE TRABALHADORES EM REGIME DE CLT';
  oImprime.Imprime;

end;

procedure TfrmCLTCAD.tblCLTCadastCODCADSetText(Sender: TField;
  const Text: String);
begin
  try
    (Sender as TStringField).value := ConvertaStr(Text, 4);
  except
    raise;
  end;

end;

procedure TfrmCLTCAD.Periodo2Change(Sender: TObject);
begin
  with Sender as TDateTimePicker do
    if periodo1.Date < Date then
      abort;

end;

procedure TfrmCLTCAD.RGDemitidosClick(Sender: TObject);
begin
  inherited;
  DBGMestre.Visible := false;
end;

procedure TfrmCLTCAD.RgOrdemClick(Sender: TObject);
begin
  inherited;
  if not DBGMestre.Visible then
    exit;

  if (Sender as TRadioGroup).ItemIndex = 0 then
    oMestre.oTable.Sort := 'NOMECAD'
  else if (Sender as TRadioGroup).ItemIndex = 1 then
    oMestre.oTable.Sort := 'CODCAD'
  else if (Sender as TRadioGroup).ItemIndex = 2 then
    oMestre.oTable.Sort := 'NUMERO';

end;

procedure TfrmCLTCAD.SaidoFiltro(Sender: TObject);
var
  ostring: string;
  tfiltro: string;
begin
  if not oMestre.DbGrid.Visible then
    exit;

  oPesquisa.Linguagem := 'F';
  dataString := oPesquisa.Criterio['CADASTRO'].dumpAdoFilter;
  oPesquisa.Linguagem := '';
  // if datastring <> '' then
  // begin
  // if  (trim(oMestre.oTable.Filter) <> '') and (trim(datastring) <> '') then
  // oMestre.oTable.Filter :=  oPesquisa.Criterio['CADASTRO'].Rever_Or(oMestre.oTable.Filter,datastring)
  // else
  oMestre.oTable.Filter := dataString;
  oMestre.oTable.DisableControls;
  tfiltro := oMestre.oTable.Filter;
  StatusBar1.Panels.Clear;
  StatusBar1.Panels.Add;
  if Trim(tfiltro) <> '' then
    oMestre.oTable.Filtered := true
  else
    oMestre.oTable.Filtered := false;

  StatusBar1.Panels[0].Text := 'Total Empregados:' +
    IntToStr(oMestre.oTable.RecordCount);
  StatusBar1.Panels[0].Width := 200;
  StatusBar1.Panels.Add;
  if Trim(tfiltro) <> '' then
    oMestre.oTable.Filter := oPesquisa.Criterio['CADASTRO']
      .Rever_Or(oMestre.oTable.Filter, '(MENSALISTA = ''X'')')
  else
    oMestre.oTable.Filter := '(MENSALISTA = ''X'')';
  oMestre.oTable.Filtered := true;
  StatusBar1.Panels[1].Width := 200;
  StatusBar1.Panels[1].Text := 'Mensalistas:' +
    IntToStr(oMestre.oTable.RecordCount);
  StatusBar1.Panels.Add;
  if Trim(tfiltro) <> '' then
    oMestre.oTable.Filter := oPesquisa.Criterio['CADASTRO']
      .Rever_Or(oMestre.oTable.Filter, '(MENSALISTA = null)')

  else
    oMestre.oTable.Filter := '(MENSALISTA = null)';

  oMestre.oTable.Filtered := true;
  StatusBar1.Panels[2].Width := 200;
  StatusBar1.Panels[2].Text := 'Trab.Rural:' +
    IntToStr(oMestre.oTable.RecordCount);

  oMestre.oTable.Filter := tfiltro;
  if Trim(tfiltro) <> '' then
    oMestre.oTable.Filtered := true
  else
    oMestre.oTable.Filtered := false;

  oMestre.oTable.EnableControls;

  // end;

end;

procedure TfrmCLTCAD.SalariosExecute(Sender: TObject);

var
  aa, mm, dd: word;
begin

  Application.CreateForm(TfrmPesqFolha, frmPesqFolha);
  frmPesqFolha.tcod := oMestre.oTable.FieldByName('CODCAD').asstring;
  decodeDAte(dtData1.Date, aa, mm, dd);
  frmPesqFolha.inicio.Date := EncodeDate(aa, 01, 01);
  frmPesqFolha.fim.Date := dtData1.Date;
  frmPesqFolha.Label1.Caption := oMestre.oTable.FieldByName('CODCAD').asstring +
    ' ' + oMestre.oTable.FieldByName('NOMECAD').asstring;

  // frmPesqFolha.Button1.Click;

  frmPesqFolha.Show();

  inherited;

end;

procedure TfrmCLTCAD.SalariosUpdate(Sender: TObject);
begin

{$IFDEF NCOMPACT}
  (Sender as TAction).Enabled := false
{$ELSE}


  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else

    if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;
{$ENDIF}
end;

procedure TfrmCLTCAD.tbReajusteUpdate(Sender: TObject);
begin
{$IFDEF NCOMPACT}
  (Sender as TAction).Enabled := false
{$ELSE}

  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else

    if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;
{$ENDIF}
end;

procedure TfrmCLTCAD.CategoriaExecute(Sender: TObject);
begin

  _OpenWindow(TFrmCLTCategoria, FrmCLTCategoria);
end;

procedure TfrmCLTCAD.CategoriaUpdate(Sender: TObject);
begin
    if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else

    if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;


end;



procedure TfrmCLTCAD.tbReajusteExecute(Sender: TObject);
begin
  velhoReajuste := true;
  _OpenWindow(TFrmCLTReaj, FrmCLTreaj);

end;

procedure TfrmCLTCAD.reajusteNovoExecute(Sender: TObject);
begin
  velhoReajuste := false;
  _OpenWindow(TFrmCLTReaj, FrmCLTreaj);

end;

{
  alterar passado
  A = I1
  C = I3
  J = J
  L = L
  H
}

procedure TfrmCLTCAD.tblTpMovSetText(Sender: TField; const Text: String);
begin

  if Text = 'RESCISÃO C/JUSTA CAUSA,INICIATIVA EMPREGADOR' then
    (Sender as TStringField).value := 'H ';
  if Text = 'RESCISÃO S/JUSTA CAUSA,INICIATIVA EMPREGADOR' then
    (Sender as TStringField).value := 'I1';
  if Text = 'RESCISÃO POR CULPA RECÍPROCA OU FORÇA MAIOR ' then
    (Sender as TStringField).value := 'B ';
  if Text = 'RESCISÃO POR TERMINO DE CONTRATO A TERMO    ' then
    (Sender as TStringField).value := 'I3';
  if Text = 'RESCISÃO POR INICIATIVA DO EMPREGADO        ' then
    (Sender as TStringField).value := 'J ';
  if Text = 'OUTROS MOTIVOS                              ' then
    (Sender as TStringField).value := 'L ';
  if Text = 'FALECIMENTO                                 ' then
    (Sender as TStringField).value := 'S2';

  if Text = 'FALECIMENTO POR ACIDENTE DE TRABALHO        ' then
    (Sender as TStringField).value := 'S3';

  if Trim(Text) = '' then
    (Sender as TStringField).value := '';

end;

procedure TfrmCLTCAD.tblTpMovGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin

  if (Sender as TStringField).value = 'H ' then
    Text := 'RESCISÃO C/JUSTA CAUSA,INICIATIVA EMPREGADOR';
  if (Sender as TStringField).value = 'I1' then
    Text := 'RESCISÃO S/JUSTA CAUSA,INICIATIVA EMPREGADOR';
  if (Sender as TStringField).value = 'B ' then
    Text := 'RESCISÃO POR CULPA RECÍPROCA OU FORÇA MAIOR ';
  if (Sender as TStringField).value = 'I3' then
    Text := 'RESCISÃO POR TERMINO DE CONTRATO A TERMO    ';
  if (Sender as TStringField).value = 'J ' then
    Text := 'RESCISÃO POR INICIATIVA DO EMPREGADO        ';
  if (Sender as TStringField).value = 'L ' then
    Text := 'OUTROS MOTIVOS                              ';
  if (Sender as TStringField).value = 'S2' then
    Text := 'FALECIMENTO                                 ';

  if (Sender as TStringField).value = 'S3' then
    Text := 'FALECIMENTO POR ACIDENTE DE TRABALHO        ';

  if Trim((Sender as TStringField).value) = '' then
    Text := '                                            ';

end;

procedure TfrmCLTCAD.TPMOVEnter(Sender: TObject);
begin
  if (dsCad.DataSet.State in [dsInsert, dsEdit]) and
    dsCad.DataSet.FieldByName('DEMI').isnull then
    SelectNext(Sender as TWinControl, true, true);
end;

procedure TfrmCLTCAD.Valide_Mensalista(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text <> 'X') and (Text <> '') and (Text <> ' ') then
      raise ERangeError.CreateFmt('X ou Vazio', []);
  end;
end;

procedure TfrmCLTCAD.tblCorGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TStringField).value = '1' then
    Text := 'INDIGENA     ';
  if (Sender as TStringField).value = '2' then
    Text := 'BRANCA       ';
  if (Sender as TStringField).value = '4' then
    Text := 'PRETA        ';
  if (Sender as TStringField).value = '6' then
    Text := 'AMARELA      ';
  if (Sender as TStringField).value = '8' then
    Text := 'PARDA        ';
  if (Sender as TStringField).value = '9' then
    Text := 'NÃO INFORMADO';
  if Trim((Sender as TStringField).value) = '' then
    Text := '             ';

end;

procedure TfrmCLTCAD.tblCorSetText(Sender: TField; const Text: String);
begin
  //
  if Text = 'INDIGENA     ' then
    (Sender as TStringField).value := '1';
  if Text = 'BRANCA       ' then
    (Sender as TStringField).value := '2';
  if Text = 'PRETA        ' then
    (Sender as TStringField).value := '4';
  if Text = 'AMARELA      ' then
    (Sender as TStringField).value := '6';
  if Text = 'PARDA        ' then
    (Sender as TStringField).value := '8';
  if Text = 'NÃO INFORMADO' then
    (Sender as TStringField).value := '9';

  if Trim(Text) = '' then
    (Sender as TStringField).value := '';

end;

procedure TfrmCLTCAD.tblGrauInstGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  //
  if (Sender as TStringField).value = '01' then
    Text := 'GRAU 01      ';
  if (Sender as TStringField).value = '02' then
    Text := 'GRAU 02      ';
  if (Sender as TStringField).value = '03' then
    Text := 'GRAU 03      ';
  if (Sender as TStringField).value = '04' then
    Text := 'GRAU 04      ';
  if (Sender as TStringField).value = '05' then
    Text := 'GRAU 05      ';
  if (Sender as TStringField).value = '06' then
    Text := 'GRAU 06      ';
  if (Sender as TStringField).value = '07' then
    Text := 'GRAU 07      ';
  if (Sender as TStringField).value = '08' then
    Text := 'GRAU 08      ';
  if (Sender as TStringField).value = '09' then
    Text := 'GRAU 09      ';
  if (Sender as TStringField).value = '10' then
    Text := 'GRAU 10      ';
  if (Sender as TStringField).value = '11' then
    Text := 'GRAU 11      ';

  if (Sender as TStringField).value = '  ' then
    Text := 'NÃO INFORMADO';
  if Trim((Sender as TStringField).value) = '' then
    Text := '             ';

end;

procedure TfrmCLTCAD.tblGrauInstSetText(Sender: TField; const Text: String);
begin
  //
  if Text = 'GRAU 01      ' then
    (Sender as TStringField).value := '01';
  if Text = 'GRAU 02      ' then
    (Sender as TStringField).value := '02';
  if Text = 'GRAU 03      ' then
    (Sender as TStringField).value := '03';
  if Text = 'GRAU 04      ' then
    (Sender as TStringField).value := '04';
  if Text = 'GRAU 05      ' then
    (Sender as TStringField).value := '05';
  if Text = 'GRAU 06      ' then
    (Sender as TStringField).value := '06';
  if Text = 'GRAU 07      ' then
    (Sender as TStringField).value := '07';
  if Text = 'GRAU 08      ' then
    (Sender as TStringField).value := '08';
  if Text = 'GRAU 09      ' then
    (Sender as TStringField).value := '09';
  if Text = 'GRAU 10      ' then
    (Sender as TStringField).value := '10';
  if Text = 'GRAU 11      ' then
    (Sender as TStringField).value := '11';
  if Text = 'NÃO INFORMADO' then
    (Sender as TStringField).value := '';

  if Trim(Text) = '' then
    (Sender as TStringField).value := '';

end;

procedure TfrmCLTCAD.tblEstadoCivilGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TStringField).value = '1' then
    Text := 'CASADO       ';
  if (Sender as TStringField).value = '2' then
    Text := 'DIVORCIADO   ';
  if (Sender as TStringField).value = '3' then
    Text := 'SOLTEIRO     ';
  if (Sender as TStringField).value = '4' then
    Text := 'UNIAO ESTAVEL';
  if (Sender as TStringField).value = '5' then
    Text := 'VIUVO        ';
  if Trim((Sender as TStringField).value) = '' then
    Text := '             ';

end;

procedure TfrmCLTCAD.tblEstadoCivilSetText(Sender: TField; const Text: String);
begin
  if Text = 'CASADO       ' then
    (Sender as TStringField).value := '1';
  if Text = 'DIVORCIADO   ' then
    (Sender as TStringField).value := '2';
  if Text = 'SOLTEIRO     ' then
    (Sender as TStringField).value := '3';
  if Text = 'UNIAO ESTAVEL' then
    (Sender as TStringField).value := '4';
  if Text = 'VIUVO        ' then
    (Sender as TStringField).value := '5';
  if Trim(Text) = '' then
    (Sender as TStringField).value := '';

end;

procedure TfrmCLTCAD.tblSexoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TStringField).value = 'M' then
    Text := 'MASCULINO';
  if (Sender as TStringField).value = 'F' then
    Text := 'FEMININO ';
  if Trim((Sender as TStringField).value) = '' then
    Text := '         ';

end;

procedure TfrmCLTCAD.tblSexoSetText(Sender: TField; const Text: String);
begin
  if Text = 'MASCULINO' then
    (Sender as TStringField).value := 'M';
  if Text = 'FEMININO ' then
    (Sender as TStringField).value := 'F';
  if Trim(Text) = '' then
    (Sender as TStringField).value := '';

end;

procedure TfrmCLTCAD.tabMestreEnter(Sender: TObject);
begin
  // inherited;

  // dsDados := dmFinan.DsEst;

  // EditeDados.SetFocus;
  (Sender as TTabSheet).HighLighted := true;
end;

procedure TfrmCLTCAD.tabMestreExit(Sender: TObject);
begin

  (Sender as TTabSheet).HighLighted := false;
end;

procedure TfrmCLTCAD.TabDetalheEnter(Sender: TObject);
begin

  // if (dsDados.DataSet.State in [dsEdit,dsInsert]) then abort;

  // EditeDados.SetFocus;
  (Sender as TTabSheet).HighLighted := true;

end;

procedure TfrmCLTCAD.TabDetalheExit(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := false;
end;

procedure TfrmCLTCAD.PageControl1Change(Sender: TObject);
var
  i: integer;
  // inicioano,fimano : Tdate;
  // aa,mm,dd : word;
  tsalbaseant: double;
  tadmi, tfim: Tdate;
  tsalbase, tsal: double;
  salmin_calc, residuo, tperc_confianca,tperc_reaj, fator, sal_Min, ultimofator,
    ultimoresiduo: double;
  basecalc_salariomin,houvealgumreajuste : Boolean;
begin
  if (Sender as TPageControl).ActivePageIndex = 0 then
  begin
    EditeDados := EditeMestre;
    DBGDetalhe.Enabled := false;
    ToolInserte.Enabled := true;
    ToolDelete.Enabled := true;

    DBGMestre.Enabled := true;
  end
  else if (Sender as TPageControl).ActivePageIndex = 1 then
  begin
    DBGMestre.Enabled := false;
    ToolInserte.Enabled := false;
    ToolDelete.Enabled := false;
    EditeDetalhe.DbGrid := DBGDetalhe;
    EditeDados := EditeDetalhe;
    DBGDetalhe.Enabled := true;
  end
  else if (Sender as TPageControl).ActivePageIndex = 2 then
  begin
    DBGMestre.Enabled := false;
    DBGDetalhe.Enabled := false;
    ToolInserte.Enabled := false;
    ToolDelete.Enabled := false;
    EditeDetalhe.DbGrid := DBCCorrente;
    EditeDados := EditeCCorrente;
    DBCCorrente.Enabled := true;
  end
  else if (Sender as TPageControl).ActivePageIndex = 3 then
  begin
    DBGMestre.Enabled := false;
    DBGDetalhe.Enabled := false;
    ToolInserte.Enabled := false;
    ToolDelete.Enabled := false;
    DBGSalarios.Enabled := true;


    adosalarios.Filtered := false;
    adosalarios.Filter := 'TRAB = ''' + oMestre.oTable.FieldByName('CODCAD')
      .asstring + '''';
    adosalarios.Filtered := true;
    adosalarios.First;
    fator := oMestre.oTable.FieldByName('SALBASE').AsFloat;
    tsalbase := oMestre.oTable.FieldByName('SALBASE').AsFloat;
    adosalariostrab.Destroy;
    adosalariostrab := TADODataSet.Create(self);
    adosalariostrab.Clone(adosalarios);
    adosalariostrab.Recordset := nil;
    adosalariostrab.Fields.Clear;
    adosalariostrab.CreateDataSet;

    if (adosalariostrab.Fields.FindField('REAJ') <> nil) then
      with adosalariostrab.Fields.FindField('REAJ') as TBCDField do
        DisplayFormat := '##,##0.00000';
    if (adosalariostrab.Fields.FindField('VLRSALBASE') <> nil) then
      with adosalariostrab.Fields.FindField('VLRSALBASE') as TBCDField do
        DisplayFormat := '###,##0.00';
    if (adosalariostrab.Fields.FindField('VLRSALMIN') <> nil) then
      with adosalariostrab.Fields.FindField('VLRSALMIN') as TBCDField do
        DisplayFormat := '###,##0.00';

    // adoremunera.FieldDefs.Delete(0);

    // nova rotina que vale...
    tadmi := oMestre.oTable.FieldByName('ADMI').asDateTime;
    tfim := dtData1.Date;
    if (oMestre.oTable.FieldByName('DEMI').asDateTime > strtodate('01/01/1900'))
      and (oMestre.oTable.FieldByName('DEMI').asDateTime < tfim) then
      tfim := oMestre.oTable.FieldByName('DEMI').asDateTime;

    adosalmin.Filter := '(DATA >= #' + formatDateTime('dd/mm/yyyy',
      PrimeiroDiaMes(tadmi)) + '#) AND ' + '(DATA <= #' +
      formatDateTime('dd/mm/yyyy', UltimodiaMes(tfim)) + '#) ';

    adosalmin.Filtered := true;
    tsal := 0;

    if fator = 0 then
      fator := 1;
    tperc_confianca := 0;
    salmin_calc := 0;
    residuo := 0;
    basecalc_salariomin := false;
    ultimofator := 0;
    ultimoresiduo := 0;
    while not adosalarios.eof do
    begin

       tperc_confianca := adosalarios.FieldbyName('PERCCONF').asFloat;
          if tperc_confianca < 0 then
             tperc_confianca := tperc_confianca * -1;

          tperc_reaj := adosalarios.FieldbyName('REAJ_CALC')
            .asFloat;
          tperc_reaj := tperc_reaj + tperc_confianca;
          fator := ptRound(fator * (1 + (tperc_reaj / 100)), 4);

       fator := ptRound(fator * (1 + (adosalarios.FieldByName('REAJ_CALC')
        .AsFloat / 100)), 4);

      if (adosalarios.FieldByName('MIN_CALC').AsFloat <> 0) then
        salmin_calc := adosalarios.FieldByName('MIN_CALC').AsFloat;

      if (adosalarios.FieldByName('MIN_CALC').AsFloat = 0) and
        (adosalarios.FieldByName('REAJ_CALC').AsFloat = 0) then
      begin
        salmin_calc := 0;
        residuo := 0;
      end;
      if (adosalarios.FieldByName('RESIDUO').AsFloat <> 0) then
        residuo := adosalarios.FieldByName('RESIDUO').AsFloat;

      adosalariostrab.Insert;
      for i := 0 to adosalarios.FieldCount - 1 do
      begin
        if (adosalariostrab.FieldDefs.IndexOf(adosalarios.Fields[i]
          .DisplayName) < 0) then
          continue;
        if (adosalarios.FieldDefs[i].DataType = ftBCD) then
        begin
          adosalariostrab.FieldByName(adosalarios.Fields[i].DisplayName).AsFloat
            := adosalarios.Fields[i].AsFloat;
        end
        else
          adosalariostrab.FieldByName(adosalarios.Fields[i].DisplayName).value
            := adosalarios.Fields[i].value;
      end;

      if (adosalariostrab.FieldByName('REAJ_CALC').AsFloat <> 0) then
        adosalariostrab.FieldByName('REAJ').AsFloat :=
          adosalariostrab.FieldByName('REAJ_CALC').AsFloat;

      if (salmin_calc <> 0) then
      begin
        tsal := ptRound(fator * salmin_calc, 2);
        basecalc_salariomin := false;
      end
      else
      begin
        sal_Min := oAtualFolha.Valor_SalMin(adosalariostrab.FieldByName('DATA')
          .asDateTime);
        tsal := ptRound(fator * sal_Min, 2);
        basecalc_salariomin := true;
      end;
      // para o calculo dos que são reajustados pelo salário min
      ultimofator := fator;
      ultimoresiduo := residuo;

      tsal := tsal + residuo;

      adosalariostrab.FieldByName('VLRSALBASE').AsFloat := tsal;

      adosalariostrab.FieldByName('VLRSALMIN').AsFloat := sal_Min;

      adosalariostrab.Post;

      adosalarios.Next;
    end;

    //

    // if (adosalariostrab.RecordCount < 1 )then
    // begin
    adosalmin.Last;
    tfim := adosalmin.FieldByName('DATA').asDateTime;

    adosalmin.First;
    houvealgumreajuste := false;
    if (adosalariostrab.RecordCount > 0) then
       HouveAlgumReajuste := true;
    while not adosalmin.eof do
    begin
      if (HouveAlgumReajuste) then
      begin
        if (basecalc_salariomin) and
          (formatDateTime('yyyymm', adosalmin.FieldByName('DATA').asDateTime)
          = formatDateTime('yyyymm', tfim)) then
        begin

          adosalariostrab.Filter := '(DATA >= #' + formatDateTime('dd/mm/yyyy',
            PrimeiroDiaMes(adosalmin.FieldByName('DATA').asDateTime)) +
            '#) AND ' + '(DATA <= #' + formatDateTime('dd/mm/yyyy',
            UltimodiaMes(adosalmin.FieldByName('DATA').asDateTime)) + '#) ';

          adosalariostrab.Filtered := true;
          if (adosalariostrab.RecordCount < 1) then //
          begin
            adosalariostrab.Insert;
            adosalariostrab.FieldByName('TRAB').asstring :=
              oMestre.oTable.FieldByName('CODCAD').asstring;
            adosalariostrab.FieldByName('DATA').asDateTime :=
              adosalmin.FieldByName('DATA').asDateTime;
            adosalariostrab.FieldByName('VLRSALMIN').AsFloat :=
              adosalmin.FieldByName('VALOR').AsFloat;
            adosalariostrab.FieldByName('VLRSALBASE').AsFloat :=
              ptRound(adosalmin.FieldByName('VALOR').AsFloat * ultimofator, 2) +
              ultimoresiduo;
            adosalariostrab.Post;
          end
        end
        else
        begin
          adosalariostrab.Edit;
          adosalariostrab.FieldByName('VLRSALMIN').AsFloat :=
            adosalmin.FieldByName('VALOR').AsFloat;
          adosalariostrab.Post;
        end;
        adosalariostrab.Filtered := false;

      end
      else
      begin
        adosalariostrab.Insert;
        adosalariostrab.FieldByName('TRAB').asstring :=
          oMestre.oTable.FieldByName('CODCAD').asstring;
        adosalariostrab.FieldByName('DATA').asDateTime :=
          adosalmin.FieldByName('DATA').asDateTime;
        adosalariostrab.FieldByName('VLRSALMIN').AsFloat :=
          adosalmin.FieldByName('VALOR').AsFloat;
        adosalariostrab.FieldByName('VLRSALBASE').AsFloat :=
          ptRound(adosalmin.FieldByName('VALOR').AsFloat * fator, 2);
        adosalariostrab.Post;
      end;

      adosalmin.Next;
    end;

    { end
      else
      begin
      adosalariostrab.Sort := 'DATA';
      adosalariostrab.Last;
      adosalmin.Last;
      if (adosalmin.FieldByName('DATA').AsDateTime > adosalariostrab.FieldByName('DATA').AsDateTime)  and
      (adosalmin.FieldByName('VALOR').AsFloat >=
      adosalariostrab.FieldByName('DATA').AsDateTime) then
      then
      end; }
    // calcula nas datas dos novos salarios minimos os reajustes de salarios....
    adosalariostrab.Sort := 'DATA';
    adosalariostrab.First;

    dsSalarios.DataSet := adosalariostrab;
    DBGSalarios.Visible := true;
  end;
end;

procedure TfrmCLTCAD.tbIRExecute(Sender: TObject);
begin
  inherited;
  _OpenWindow(TFrmCLTDEPENDIR, FrmCLTDEPENDIR);

end;

procedure TfrmCLTCAD.tbIRUpdate(Sender: TObject);
begin

  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmCLTCAD.tbSEFIPExecute(Sender: TObject);
begin

  Application.CreateForm(TFrmCLTSEFIP, FrmCLTSEFIP);
  if FrmCLTSEFIP.ShowModal = mrok then
    DBGMestre.Refresh;

  FrmCLTSEFIP.Destroy;
end;

procedure TfrmCLTCAD.tbSEFIPUpdate(Sender: TObject);
begin

  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmCLTCAD.tbFichaExecute(Sender: TObject);
begin
  ImprimeFicha;

end;

procedure TfrmCLTCAD.tbFichaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else if (frmCLTCAD.oMestre <> nil) and (not frmCLTCAD.oMestre.oTable.eof) and
    (frmCLTCAD.DBGMestre.Focused) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmCLTCAD.ImprimeFicha;
var

  pFileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Name_, type_: OleVAriant;
  RePlace: OleVAriant;
  DiretorioAtual, tdoc: string;
  i, j, col, nLinhas: integer;
  velhoCursor: TCursor;
  BMark: TBookMark;
  tliteral, tdesc: string;
  modelo2por1: Boolean;
  tdepend: integer;
  totbruto: double;
  tdescfaz, tdescnome: string;

  tret: Boolean;
  z, ind: integer;
  diretorioNovo: string;
  Dedu, bruto: double;

begin

  {
    velhoCursor: TCursor;
    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;




    DiretorioAtual := ExtractFilePAth(ParamStr(0));


    DiretorioNovo := PegDiretorio('InfoFile.txt','FICHA');

    if diretorioNovo = '' then
    diretorioNovo := dmtrab.DbTrabalho.Directory;


    with WordApplication1 do
    begin
    connect;
    ConfirmConversions := false;
    ReadOnly:=false;
    AddToRecentFiles:=False;
    PasswordDocument:='';
    PasswordTemplate:='';
    Revert:=False;
    WritePasswordDocument:='';
    WritePasswordTemplate:='';
    Format:= wdOpenFormatAuto;

    try


    oMestre.oTable.GotoAtual;
    with oMestre.oTable do
    begin
    //oMestre.oTable.FieldbyName('NOMECAD').asString;
    tdoc := DiretorioNovo+'FichaRegistro'+' '+trim(FieldbyName('NOMECAD').asString)+' '+ formatDateTime('mmmm_yyyy',FieldbyName('ADMI').asDateTime)+'.DOC';
    try
    CopiaArquivos(DiretorioAtual +'FICHAREGISTROEMPREGADOS.DOC',tdoc);
    except
    Screen.cursor := VelhoCursor;
    ShowMessage('Feche o Documento no Word Primeiro');
    exit;
    end;

    //visible := false;
    pFileName := tdoc;

    Documents.OpenOld(pFileName,
    ConfirmConversions,
    ReadOnly,
    AddToRecentFiles,
    PasswordDocument, PasswordTemplate,
    Revert,WritePasswordDocument,
    WritePasswordTemplate, Format);



    Replace :=wdReplaceOne;

    Selection.Find.ClearFormatting;
    Selection.Find.Replacement.ClearFormatting;
    With Selection.Find do
    begin
    Text := '[NOME]';
    Replacement.Text :=trim(FieldbyName('NOMECAD').asString);
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;

    With Selection.Find do
    begin
    Text := '[PAI]';
    Replacement.Text := trim(FieldbyName('PAI').asString);
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[MAE]';
    Replacement.Text := trim(FieldbyName('MAE').asString);
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[NASC]';
    Replacement.Text := formatDateTime(FieldbyName('NASC').asDateTime,'dd/mm/yyyy');
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    { With Selection.Find do
    begin
    Text := 'I';
    Replacement.Text :=    FieldbyName('NASC').asDateTime );
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    end;
    With Selection.Find do
    begin
    Text := '[CTPS/SERIE]';
    Replacement.Text := trim(objResc.CTPS)+ ' / '+trim(objResc.SERIE);
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[CPF]';
    Replacement.Text := objResc.CPF;
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[NASC]';
    Replacement.Text := FormatDateTime('dd/mm/yyyy',objresc.NASC);
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[MAE]';
    Replacement.Text := objResc.MAE;
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[SAL_MED]';
    Replacement.Text :=trim(checkfloattostr(objresc.SALMED));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[ADMI]';
    Replacement.Text := FormatDateTime('dd/mm/yyyy',objresc.Admi);
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[AVISO]';
    Replacement.Text := FormatDateTime('dd/mm/yyyy',objresc.Aviso);
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[DEMI]';
    Replacement.Text := FormatDateTime('dd/mm/yyyy',objresc.Demi);
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[TP_DEMI]';
    Replacement.Text := objResc.TipoDemi;
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[AFAST]';
    Replacement.Text := objResc.AFAST;
    Forward := true;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);
    end;
    With Selection.Find do
    begin
    Text := '[AVISOINDZ]';
    Replacement.Text :=trim(checkfloattostr(objresc.AVISOINDZ));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[INSS]';
    Replacement.Text :=trim(checkfloattostr(objresc.INSS));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;

    With Selection.Find do
    begin
    Text := '[DIAS]';
    Replacement.Text :=trim(inttostr(trunc(objresc.DIAS/8)));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[SALARIO]';
    Replacement.Text :=trim(checkfloattostr(objresc.SALARIO));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[INSS_DEC]';
    Replacement.Text :=trim(checkfloattostr(objresc.INSS_DEC));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[QDEC]';   // periodos do décimo normal
    Replacement.Text :=trim(inttostr(trunc(objresc.NPERDEC)));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[VL_DEC]';
    Replacement.Text :=trim(checkfloattostr(objresc.DECIMO+OBJRESC.ADIANTDEC));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[HORAS]';
    Replacement.Text :=trim(inttostr(TRUNC(objresc.HORAS)));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[VL_HORAS]';
    Replacement.Text :=trim(checkfloattostr(objresc.VLRHORAS));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[ADIANT]';
    Replacement.Text :=trim(checkfloattostr(objresc.ADIANT));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;
    With Selection.Find do
    begin
    Text := '[QDECI]';
    if  objresc.AVISODEC > 0 then
    Replacement.Text :=trim(inttostr(1))
    else
    Replacement.Text :=trim(inttostr(0));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;

    With Selection.Find do
    begin
    Text := '[FEPR]';
    Replacement.Text :=trim(inttostr(objresc.MMFERIASPROP));
    Forward := True;
    Wrap := wdFindContinue; //Continue;
    Format := False;
    MatchCase := False;
    MatchWholeWord := False;
    MatchWildcards := False;
    MatchSoundsLike := False;
    MatchAllWordForms := False;
    ExecuteOld(emptyParam,
    EmptyParam,
    EmptyParam,
    EmptyParam,EmptyParam,
    EmptyParam,EmptyParam,EmptyParam,EmptyParam,
    EmptyParam,Replace);

    end;





    SaveChanges := true;
    ActiveDocument.Close(SaveChanges,EmptyPAram,EmptyPAram);

    end;

    Quit;

    finally;
    Disconnect;
    Screen.cursor := VelhoCursor;

    end;
    end;

  }
  //
end;

procedure TfrmCLTCAD.ToolFichaClick(Sender: TObject);
begin
  // inherited;
  ImprimeFicha();
end;

procedure TfrmCLTCAD.DataSetInsert1Update(Sender: TObject);
begin
  // inherited;
  if (PageControl1.ActivePageIndex <> 0) then
  begin
    (Sender as TAction).Enabled := false
  end;

end;


procedure TfrmCLTCAD.DataSetDelete1Update(Sender: TObject);
begin
  if (PageControl1.ActivePageIndex <> 0) then
  begin
    (Sender as TAction).Enabled := false
  end;

end;


end.
