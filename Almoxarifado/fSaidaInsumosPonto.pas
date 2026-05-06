unit fSaidaInsumosPonto;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ComCtrls,
  Vcl.ExtCtrls, AdoDb, Db, funcoes_conversao,
  funcoes_trab_cliente, funcoes_prev, funcoes_server, Vcl.Buttons, nTableAdo,
  funcoes_novoselecao, funcoes_edite, funcoes_uti,
  System.Actions, Vcl.ActnList, Vcl.Grids, Vcl.DBGrids, Vcl.DBActns,
  Vcl.ImgList, Vcl.ToolWin, Vcl.DBCtrls, Vcl.Menus, json,
  class_configura_adotable, Vcl.CheckLst, Vcl.Samples.Spin, ufuncoes,
  frelDeposito,funcoes_estoque,funcoes_uti_API, System.ImageList;

type
  TFrmSaidaInsumosPonto = class(TForm)
    pnFiltro: TPanel;
    UpDown1: TUpDown;
    dtData1: TDateTimePicker;
    Label1: TLabel;
    CBSetores: TComboBox;
    Label9: TLabel;
    sbConsulta: TSpeedButton;
    dsMestre: TDataSource;
    dsDetalhe: TDataSource;
    pnGeral: TPanel;
    pnMestre: TPanel;
    dsdados: TDataSource;
    ImageList1: TImageList;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    pnDetalhe: TPanel;
    DBDetalhe: TDBGrid;
    DBCBItemsMat: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    ToolBar2: TToolBar;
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
    ToolButton1: TToolButton;
    pnEditar: TPanel;
    PopupMenu1: TPopupMenu;
    DBCBQuadras: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    edsaldoMaterial: TEdit;
    pnConfig: TPanel;
    rgEscolhaBrowse: TRadioGroup;
    ToolButton14: TToolButton;
    DataSetDup: TDataSetInsert;
    cbSetorExclusive: TCheckBox;
    dsMaterialAI: TDataSource;
    acRelatorio: TAction;
    seAnos: TSpinEdit;
    lbPeriodo: TLabel;
    pnSugere: TPanel;
    Label3: TLabel;
    dtLimite: TDateTimePicker;
    CheckAI: TCheckBox;
    pnDefault: TPanel;
    Label2: TLabel;
    edDeposito: TEdit;
    ckSdoQuant: TCheckBox;
    pnSugere2: TPanel;
    sbGraveSugesta: TSpeedButton;
    pnMestre2: TPanel;
    dbMestre: TDBGrid;
    acRelatorioSaida: TDataSetInsert;
    ToolButton15: TToolButton;
    ToolButton16: TToolButton;
    CheckListSugere: TCheckListBox;
    procedure UpDown1Click(Sender: TObject; Button: TUDBtnType);
    procedure FormCreate(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);

    procedure tblLocalMovEstCODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure COD_SERVICOGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure MODELOGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure NUM_MODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure tblLocalMovEstUNID_CODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure pnDetalheEnter(Sender: TObject);
    procedure pnMestreEnter(Sender: TObject);
    procedure pnFiltroEnter(Sender: TObject);
    procedure DBCBItemsMatEnter(Sender: TObject);

    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure PopupMenu1Popup(Sender: TObject);
    procedure DBCBGlebasChange(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);

    procedure DBCBDepositoChange(Sender: TObject);

    procedure DBCBItemsMatChange(Sender: TObject);
    procedure sbConfigClick(Sender: TObject);
    procedure CBSetoresChange(Sender: TObject);
    procedure DBNavigator1Click(Sender: TObject; Button: TNavigateBtn);
    procedure DataSetDupUpdate(Sender: TObject);
    procedure DataSetDupExecute(Sender: TObject);
    procedure cbSetorExclusiveClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure edDepositoExit(Sender: TObject);
    procedure controlaConfiguracaoUpdate(Sender: TObject);
    procedure CheckListSugereClickCheck(Sender: TObject);
    procedure CheckListSugereDrawItem(Control: TWinControl; Index: Integer;
      Rect: TRect; State: TOwnerDrawState);
    procedure sbGraveSugestaClick(Sender: TObject);
    procedure seAnosChange(Sender: TObject);
    procedure acRelatorioExecute(Sender: TObject);
    procedure acRelatorioSaidaUpdate(Sender: TObject);
    procedure acRelatorioSaidaExecute(Sender: TObject);

    procedure RelatorioControleSaida();
    procedure dtLimiteChange(Sender: TObject);

  private
    { Private declarations }
    EditeDados: TArmeEdicao;
    EditeDetalhe: TArmeEdicao;
    dataref: Tdate;
    AdoSaldoDeposito, adoRelSaida: TAdoDataSet;

    dtafiltro: Tdate;
    // adoModServGleQua: TAdoDataSet;

    oMestre, oDetalhe: TADOFiltroEspecial;

    adoMestreVirtual, adoDetalheVirtual: TAdoDataSet;

    adoValide: TAdoDataSet;
    adoDetalheAnterior: TAdoDataSet;

    adoGeralCodNumMovest: TAdoDataSet;

    adoGeralDepositoIncluso: TAdoDataSet;
    AdoMaterialAi: TAdoDataSet;

    adoCustoMedio : TAdoDataSet;

    // dados de configuração....
    RG_SOITENS: Integer;
    CK_SETOREXCLUSIVE: Boolean;
    CK_SDONEGATIVO: Boolean;
    STR_DEPOSITO: string;
    CK_SUGERE: Boolean;

    INI_DTAPESQUISA: Tdate;

    UltimoPonto: Tdate;

    ANOS: Integer;
    oPointCheck: TPoint;
    // quant_ant: double;
    ofrmRelDeposito: TFrmRelDeposito;

    procedure FalsoINC_GetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    // , adoMovest
    procedure IncluaNovosModeloServ;
    function inclusaonoBrowse(adoConsulta: TAdoDataSet): TAdoDataSet;
    procedure MonteGrids;
    procedure MonteEdite;
    procedure FiltroDetalhe(DataSet: TDataSet);
    procedure Filtro_dados(DataSet: TDataSet);

    procedure tblMovEstCodSetText(Sender: TField; const Text: String);
    procedure tblMovEstDepositoSetText(Sender: TField; const Text: String);

    procedure tblEstMOvBeforeDelete(DataSet: TDataSet);

    procedure tblEstMOvBeforePost(DataSet: TDataSet);

    procedure tblEstMOvAfterPost(DataSet: TDataSet);

    procedure tblEstOnNewRecord(DataSet: TDataSet);

    procedure BeforeEdit(DataSet: TDataSet);
    procedure BeforeInsert(DataSet: TDataSet);
    procedure AfterCancel(DataSet: TDataSet);

    procedure Preencha_DBCBMAteriais(deposito: string);
    procedure Valide_Periodo(Sender: TField);

    procedure DisplaySaldoItem(DataSet: TDataSet; tcod: string);

    procedure Valide_Valor(Sender: TField);

    function ValideQuant(Sender: TField): Boolean;

    procedure GetValoresConfig();
    procedure SetValoresConfig();

    function Carregue_Deposito(depositos: string): Boolean;

    function AIInsumos(Mestre: TDataSet): Boolean;
    procedure CrieTabelaAI();

  public
    { Public declarations }
    inicio: Tdate;
    setor: string;
    Lista: TStrings;
  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
  end;

  TSugere = class(TObject)
    cod, deposito, unid, desc: string;
    ocorrencia: Integer;
    ultdata: Tdate;
    sdo: double;
  end;

  TobjBookMark = class(TObject)
    bmark: TBytes;
  end;

function IndexMateriais(const dbcbMateriais: TDBComboBox;
  codigo: String): Integer;




var
  FrmSaidaInsumosPonto: TFrmSaidaInsumosPonto;

implementation

uses u_dmadofinan, fformRelatorio_Excel;
{$R *.dfm}

procedure TFrmSaidaInsumosPonto.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  // if (ofrmRelDeposito <> nil) then
  // ofrmRelDeposito.Close;

  Action := caFree;
end;

procedure TFrmSaidaInsumosPonto.FormCreate(Sender: TObject);

var
  objguarde: TObjDoc;
  str: string;
  i: Integer;

begin

  AdoMaterialAi := TAdoDataSet.Create(self);
  CrieTabelaAI();

  ANOS := 4;
  CK_SUGERE := true;

  INI_DTAPESQUISA := AnoaMenos(date, ANOS);

  CK_SDONEGATIVO := false;
  CK_SETOREXCLUSIVE := false;
  STR_DEPOSITO := '';
  RG_SOITENS := 0;

  Lista := TStringList.Create;

  if FileExists(ExtractFilePath(paramstr(0)) + 'ConfigGerais.txt') then
    Lista := dmadofinan.LeiaLista(ExtractFilePath(paramstr(0)) +
      'ConfigGerais.txt', 0)
  else
  begin
    Lista.Add('INS_RG_SOITENS=' + InttoStr(RG_SOITENS) + CHR(13) + CHR(10));
    Lista.Add('INS_CK_SETOREXCLUSIVE=' + BooltoStr(CK_SETOREXCLUSIVE) + CHR(13)
      + CHR(10));
    Lista.Add('INS_CK_SDONEGATIVO=' + BooltoStr(CK_SDONEGATIVO) + CHR(13)
      + CHR(10));
    Lista.Add('INS_STR_DEPOSITO=' + STR_DEPOSITO + CHR(13) + CHR(10));
    Lista.Add('INS_CK_SUGERE=' + BooltoStr(CK_SUGERE) + CHR(13) + CHR(10));
    Lista.Add('INS_INI_DTAPESQUISA=' + DateToStr(INI_DTAPESQUISA) + CHR(13)
      + CHR(10));

    dmadofinan.WriteLista(Lista, ExtractFilePath(paramstr(0)) +
      'ConfigGerais.txt');
  end;

  for i := 0 to Lista.Count - 1 do
  begin
    if Pos('INS_RG_SOITENS=', Lista[i]) <> 0 then
      RG_SOITENS := StrtoInt(Copy(Lista[i], Pos('=', Lista[i]) + 1, 1))
    else if Pos('INS_CK_SETOREXCLUSIVE=', Lista[i]) <> 0 then
      CK_SETOREXCLUSIVE :=
        StrtoBool(trim(Copy(Lista[i], Pos('=', Lista[i]) + 1, 2)))
    else if Pos('INS_CK_SDONEGATIVO=', Lista[i]) <> 0 then
      CK_SDONEGATIVO :=
        StrtoBool(trim(Copy(Lista[i], Pos('=', Lista[i]) + 1, 2)))
    else if Pos('INS_STR_DEPOSITO=', Lista[i]) <> 0 then
      STR_DEPOSITO := Copy(Lista[i], Pos('=', Lista[i]) + 1)
    else if Pos('INS_CK_SUGERE=', Lista[i]) <> 0 then
      CK_SUGERE := StrtoBool(trim(Copy(Lista[i], Pos('=', Lista[i]) + 1, 2)))
    else if Pos('INS_INI_DTAPESQUISA=', Lista[i]) <> 0 then
      INI_DTAPESQUISA :=
        StrtoDate(trim(Copy(Lista[i], Pos('=', Lista[i]) + 1)));

  end;

  SetValoresConfig;

  oPointCheck := GetAveCharSize(CheckListSugere.Canvas);
  // CheckListSugere.Columns := 1;
  // CheckListSugere.TabWidth := 190;

  sbGraveSugesta.Visible := false;
  sbConsulta.Enabled := true;
  dataref := StrtoDate('01/01/2000'); //

  inicio := DiaDoPonto(date, _DIADASEMANA);

  dtData1.date := inicio;
  seAnos.Value := 1;
  UltimoPonto := dtData1.date + (seAnos.Value * 7) - 1;

  lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);

  Preencha_CbSetores(TCustomComboBox(CBSetores));

  // adoModServGleQua := TAdoDataSet.Create(self);
  AdoSaldoDeposito := TAdoDataSet.Create(self);
  adoCustoMedio := TAdoDataSet.Create(self);

  adoValide := TAdoDataSet.Create(self);

  EditeDetalhe := TArmeEdicao.Create(self, DBDetalhe);

  adoGeralCodNumMovest := TAdoDataSet.Create(self);

  adoGeralDepositoIncluso := TAdoDataSet.Create(self);

  adoMestreVirtual := TAdoDataSet.Create(self);
  adoDetalheVirtual := TAdoDataSet.Create(self);


  if (dmAdoFinan.ApiDBF = 1) then
     str := 'SELECT  distinct SETOR,  num_mod, modelo.DESC as model , codser ,servic.DESC as serv  '
    + ' FROM    movest, modelo, servic  ' +
    ' WHERE    (modelo.num = num_mod) and (modelo.DESC <> '''') and ' +
    ' (servic.Cod = codser) ' + ' and (movest.tipo = ''S'') ' +
    ' and    (movest.id = null) ' +
    ' order by num_mod,codser'
  else
     str := 'SELECT     distinct SETOR,  num_mod, modelo.DESCRI as model , codser ,servic.DESCRI as serv  '
    + ' FROM            movest, modelo, servic  ' +
    ' WHERE    (modelo.num = num_mod) and (modelo.DESCRI <> '''') and ' +
    ' (servic.Cod = codser) ' + ' and (movest.tipo = ''S'') ' +
    ' and    (movest.id = null) ' +
  // QuotedStr('  6') + ') and (codser <> ' + QuotedStr('773') +
    ' order by num_mod,codser';



  adoMestreVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoMestreVirtual);

  str := 'SELECT  *,' + QuotedStr('            ') +
    ' as UNID_COD, 1 as FALSOINC ' + ' FROM            movest ' + ' WHERE     '
    + '  (id = null) ' +
  // ' and ((codser <> ' + QuotedStr('  6') +
  // ') and (codser <> ' + QuotedStr('773') + ') ) '+
    ' order by num_mod,codser';

  adoDetalheVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoDetalheVirtual);

  oMestre := TADOFiltroEspecial.Create(self);
  with oMestre do
  begin
    oTable := adoMestreVirtual;
    oTable.Name := 'TABMESTRE';
    dsMestre.DataSet := oTable;
    // DbGrid := dbMestre;
  end;

  oDetalhe := TADOFiltroEspecial.Create(self);

  with oDetalhe do
  begin
    oTable := adoDetalheVirtual;
    oTable.Name := 'MOVEST';
    dsDetalhe.DataSet := oTable;
    // DbGrid := DBDetalhe;
    oTable.OnNewRecord := tblEstOnNewRecord;
    oTable.AfterPost := tblEstMOvAfterPost;
    oTable.BeforePost := tblEstMOvBeforePost;
    oTable.BeforeDelete := tblEstMOvBeforeDelete;

    // oTable.BeforeEdit := BeforeEdit;
    oTable.BeforeEdit := BeforeEdit;
    // oTable.BeforeInsert := BeforeInsert;
    oTable.AfterCancel := AfterCancel;
  end;

end;

procedure TFrmSaidaInsumosPonto.FormDestroy(Sender: TObject);
var
  i: Integer;
begin

  GetValoresConfig();
  for i := 0 to Lista.Count - 1 do
  begin
    if Pos('INS_RG_SOITENS=', Lista[i]) <> 0 then
      Lista[i] := 'INS_RG_SOITENS=' + InttoStr(RG_SOITENS) + CHR(13) + CHR(10)
    else if Pos('INS_CK_SETOREXCLUSIVE=', Lista[i]) <> 0 then
      Lista[i] := 'INS_CK_SETOREXCLUSIVE=' + BooltoStr(CK_SETOREXCLUSIVE) +
        CHR(13) + CHR(10)
    else if Pos('INS_CK_SDONEGATIVO=', Lista[i]) <> 0 then
      Lista[i] := 'INS_CK_SDONEGATIVO=' + BooltoStr(CK_SDONEGATIVO) +
        CHR(13) + CHR(10)
    else if Pos('INS_STR_DEPOSITO=', Lista[i]) <> 0 then
      Lista[i] := 'INS_STR_DEPOSITO=' + STR_DEPOSITO + CHR(13) + CHR(10)
    else if Pos('INS_CK_SUGERE=', Lista[i]) <> 0 then
      Lista[i] := 'INS_CK_SUGERE=' + BooltoStr(CK_SUGERE) + CHR(13) + CHR(10)
    else if Pos('INS_INI_DTAPESQUISA=', Lista[i]) <> 0 then
      Lista[i] := 'INS_INI_DTAPESQUISA=' + DateToStr(INI_DTAPESQUISA) + CHR(13)
        + CHR(10);

  end;
  dmadofinan.WriteLista(Lista, ExtractFilePath(paramstr(0)) +
    'ConfigGerais.txt');

  adoMestreVirtual.Destroy;
  adoDetalheVirtual.Destroy;
  oMestre.Destroy;
  oDetalhe.Destroy;

  adoGeralCodNumMovest.Destroy;
  // adoModServGleQua.Destroy;
  adoGeralDepositoIncluso.Destroy;
  AdoSaldoDeposito.Destroy;
  adoCustoMedio.Destroy;
  adoValide.Destroy;
  AdoMaterialAi.Destroy;
  EditeDetalhe.Destroy;
  // if (ofrmRelDeposito <> nil) then
  // ofrmRelDeposito.Destroy;
end;

procedure TFrmSaidaInsumosPonto.GetValoresConfig();
begin
  RG_SOITENS := rgEscolhaBrowse.ItemIndex;
  CK_SETOREXCLUSIVE := cbSetorExclusive.Checked;
  CK_SDONEGATIVO := ckSdoQuant.Checked;
  STR_DEPOSITO := edDeposito.Text;
  CK_SUGERE := CheckAI.Checked;
  INI_DTAPESQUISA := dtLimite.date;
end;

procedure TFrmSaidaInsumosPonto.SetValoresConfig();
begin
  cbSetorExclusive.OnClick := nil;
  try
    rgEscolhaBrowse.ItemIndex := RG_SOITENS;
    cbSetorExclusive.Checked := CK_SETOREXCLUSIVE;
    ckSdoQuant.Checked := CK_SDONEGATIVO;
    edDeposito.Text := STR_DEPOSITO;
    CheckAI.Checked := CK_SUGERE;
    dtLimite.date := INI_DTAPESQUISA;
  finally
    cbSetorExclusive.OnClick := cbSetorExclusiveClick;
  end;

end;

procedure TFrmSaidaInsumosPonto.sbConfigClick(Sender: TObject);
begin
  if pnConfig.Visible then
    pnConfig.Visible := false
  else
    pnConfig.Visible := true;

end;

procedure TFrmSaidaInsumosPonto.sbConsultaClick(Sender: TObject);
var
  str: string;
  objguarde: TObjDoc;
begin
  // dbNavigator1.DataSource := nil;
  CrieTabelaAI();
  sbGraveSugesta.Visible := false;
  sbGraveSugesta.Enabled := false;
  // dtLimite.date := AnoaMenos(dtData1.date, ANOS);

 str :=  'SELECT cod, data, punit '+
                   '  FROM  movest '+
                    ' WHERE (tipo2 = '''') AND (tipo = ''E'') ';

 AdoCustoMedio := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',AdoCustoMedio);


  setor := '';
  if (trim(CBSetores.Text) <> '') then
  begin
    if CBSetores.ItemIndex <> -1 then
      setor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc
    else if (trim(CBSetores.Text) <> '') then
      setor := Copy(CBSetores.Text, 1, 2);
  end;
  if setor = '' then
  begin
    ShowMessage('Ponha Setor');
    exit;
  end;

  if (dmAdoFinan.ApiDBF <> 1) then
  begin

    if cbSetorExclusive.Checked and (trim(setor) <> '') then
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' + ' (data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    else
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + '(data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';


    adoGeralCodNumMovest := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoGeralCodNumMovest);

    UltimoPonto := dtData1.date + (seAnos.Value * 7) - 1;
    lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);
    str := 'SELECT movest.deposito, movest.cod ,alltrim(cadest.DESCRI) as descricao, cadest.unid,'
      + ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
      ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
      ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) +
      ') ' + ' AND movest.DATA <= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', UltimoPonto)) + ') ' +
      '  GROUP BY deposito, movest.cod,cadest.DESCRI,cadest.unid  ORDER BY deposito, movest.cod ';

    AdoSaldoDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      AdoSaldoDeposito);

    oMestre.oTable.AfterScroll := nil;
    oDetalhe.oTable.AfterScroll := nil;


    str := 'SELECT     distinct SETOR,  codser ,servic.DESCRI as serv , ' +
      'CTOD('''') as INICIO, CTOD('''') as FIM, CTOD('''') as DATAOK      ' +
      ' FROM            movest, modelo, servic  ' + ' WHERE     ' +
      ' (servic.Cod = codser) ' + ' and (movest.tipo = ''S'') ' +
      ' and (movest.tipo2 <> ''T'') ' + ' and       (data BETWEEN ctod(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') and ctod(''' +
      FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' + ' and setor = ' +
      QuotedStr(setor) + ' order by codser';

    adoMestreVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoMestreVirtual);

    str := 'SELECT  *,' + QuotedStr('            ') +
      ' as UNID_COD , 1 as FALSOINC ' + ' FROM            movest ' + ' WHERE     '
      + ' (data BETWEEN ctod(''' + FormatDateTime('mm/dd/yyyy', dtData1.date) +
      ''') and ctod(''' + FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' +
      ' and (movest.tipo = ''S'') ' + ' and (movest.tipo2 <> ''T'') ' +
      ' and setor = ' + QuotedStr(setor) + ' order by num_mod,codser';

    adoDetalheVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoDetalheVirtual);
 end
 else
 begin
    if cbSetorExclusive.Checked and (trim(setor) <> '') then
    begin
      str := 'SELECT     distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' + ' (data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    end
    else
      str := 'SELECT  distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + '(data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';
     adoGeralCodNumMovest := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoGeralCodNumMovest);

    UltimoPonto := dtData1.date + (seAnos.Value * 7) - 1;
    lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);
    str := 'SELECT movest.deposito, movest.cod ,alltrim(cadest.DESC) as descricao, cadest.unid,'
      + ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
      ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
      ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) +
      ') ' + ' AND movest.DATA <= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', UltimoPonto)) + ') ' +
      '  GROUP BY deposito, movest.cod,cadest.DESC,cadest.unid  ORDER BY deposito, movest.cod ';

    AdoSaldoDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      AdoSaldoDeposito);

    oMestre.oTable.AfterScroll := nil;
    oDetalhe.oTable.AfterScroll := nil;


    str := 'SELECT     distinct SETOR,  codser ,servic.DESC as serv , ' +
      'CTOD('''') as INICIO, CTOD('''') as FIM, CTOD('''') as DATAOK      ' +
      ' FROM            movest, modelo, servic  ' + ' WHERE     ' +
      ' (servic.Cod = codser) ' + ' and (movest.tipo = ''S'') ' +
      ' and (movest.tipo2 <> ''T'') ' + ' and       (data BETWEEN ctod(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') and ctod(''' +
      FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' + ' and setor = ' +
      QuotedStr(setor) + ' order by codser';

    adoMestreVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoMestreVirtual);

    str := 'SELECT  *,' + QuotedStr('            ') +
      ' as UNID_COD , 1 as FALSOINC ' + ' FROM            movest ' + ' WHERE     '
      + ' (data BETWEEN ctod(''' + FormatDateTime('mm/dd/yyyy', dtData1.date) +
      ''') and ctod(''' + FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' +
      ' and (movest.tipo = ''S'') ' + ' and (movest.tipo2 <> ''T'') ' +
      ' and setor = ' + QuotedStr(setor) + ' order by num_mod,codser';

    adoDetalheVirtual := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoDetalheVirtual);

 end;

  // Coloque no browse só as que possuem num_mod e codser unicos

  adoDetalheAnterior := TAdoDataSet.Create(self);
  adoDetalheAnterior.Clone(adoDetalheVirtual);
  adoDetalheAnterior.Recordset := nil;
  adoDetalheAnterior.Fields.Clear;
  adoDetalheAnterior.CreateDataSet;

  MonteGrids;

  oMestre.DBGrid := dbMestre;
  oMestre.DBGrid.DataSource := dsMestre;
  dbMestre.DataSource := dsMestre;

  oDetalhe.DBGrid := DBDetalhe;
  oDetalhe.DBGrid.DataSource := dsDetalhe;
  DBDetalhe.DataSource := dsDetalhe;

  oMestre.ConfigureDBGrid;
  oDetalhe.ConfigureDBGrid;

  with DBCBDeposito do
  begin
    Sorted := true;
    DataSource := dsDetalhe;
    DataField := 'DEPOSITO';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstDepositoSetText;
  end;

  with DBCBItemsMat do
  begin
    Sorted := true;
    DataSource := dsDetalhe;
    DataField := 'COD';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstCodSetText;
    Field.onGetText := tblLocalMovEstCODGetText;
    onEnter := DBCBItemsMatEnter;
  end;
  if not Carregue_Deposito(edDeposito.Text) then
  begin
    dmadofinan.AtualQuery('ARMAZEM');
    with dmadofinan.QrDeposito do
    begin
      // if active = false then active := true;
      First;
      DBCBDeposito.Items.Clear;
      while not eof do
      begin
        objguarde := TObjDoc.Create;
        objguarde.tDoc := FieldByName('COD').AsString;
        DBCBDeposito.Items.AddObject(FieldByName('COD').AsString, objguarde);
        Next;
      end;
    end;
  end;
  // colocar os do movimento que não são do filtro do edDeposito....
   MonteEdite;
  with EditeDetalhe do
  begin
    EPanel.parent := pnEditar.parent;
    Top := pnEditar.Top + 5;
    Left := pnEditar.Left + ((pnEditar.width - EPanel.width) div 2) - 1;
  end;
  // para tornar os campo enable é preciso definir o tabstop como false
  EditeDetalhe.OEdite[4, 0].Enabled := false; // sdo estoque
  EditeDetalhe.OEdite[4, 0].TabStop := false;

  EditeDetalhe.OEdite[0, 0].Enabled := false; // num_mod
  EditeDetalhe.OEdite[1, 0].Enabled := false; // gleba
  EditeDetalhe.OEdite[1, 1].Enabled := false; // data
  EditeDetalhe.OEdite[1, 0].TabStop := false;
  EditeDetalhe.OEdite[1, 1].TabStop := false;
  EditeDetalhe.OEdite[0, 0].TabStop := false;

  EditeDetalhe.IncluiAutomatico := false;

  oMestre.oTable.AfterScroll := FiltroDetalhe;
  oMestre.oTable.First;
  oDetalhe.oTable.AfterScroll := Filtro_dados;

  oMestre.oTable.First;

  with oDetalhe do
  begin
    oTable.First;
    DBGrid.Refresh;
    // ColocaTotal;
  end;
  with oDetalhe.oTable do
  begin
    with FieldByName('QUANT') as TBCDField do // TFloatField do
    begin
      EditFormat := '####,##0.0000';
      DisplayFormat := '####,##0.0000';
      onvalidate := Valide_Valor;
      // onSetText := MovEstQuantSetText;
    end;
    // with fieldbyName('QUADRA') as TStringField do
    // EditMask := '999;1; ';
  end;

  dbMestre.SetFocus;
  // dbNavigator1.DataSource := DsMestre;
  sbConsulta.Enabled := false;

  sbGraveSugesta.Visible := true;
  CheckListSugere.Visible := true;

end;

procedure TFrmSaidaInsumosPonto.FalsoINC_GetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  if (Sender as TField).Value = 0 then
    Text := ' '
  else
    Text := 'G';
end;

procedure TFrmSaidaInsumosPonto.FiltroDetalhe(DataSet: TDataSet);
var
  osugere: TSugere;
  PixelsX: Integer;
  // tab: char;
begin
  // tab := ^i;
  if DataSet.RecordCount > 0 then
  begin
    oDetalhe.oTable.Filter := // '(NUM_MOD = ' +
    // QuotedStr(DataSet.FieldByName('NUM_MOD').AsString) + ') AND ' +
      '(CODSER = ' + QuotedStr(DataSet.FieldByName('CODSER').AsString) +
      ') AND ' + '(SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR')
      .AsString) + ')';
    // end;
    oDetalhe.oTable.Filtered := true;
  end
  else
  begin
    oDetalhe.oTable.Filter := 'ID = 0';
    oDetalhe.oTable.Filtered := true;
  end;
  sbGraveSugesta.Enabled := false;
  if CheckAI.Checked then
  begin
    sbGraveSugesta.Enabled := false;
    CheckListSugere.Clear;
    if (DataSet.RecordCount > 0) then
    begin
      // DBListSugere.Items.Clear;
      AdoMaterialAi.DisableControls;

      CheckListSugere.CheckAll(cbUnchecked, true, false);
      AdoMaterialAi.Filtered := false;
      if (AdoMaterialAi.RecordCount = 0) then
        AIInsumos(DataSet);

      if (AdoMaterialAi.RecordCount > 0) then
      begin
        AdoMaterialAi.Filter := '(CODSER = ' +
          QuotedStr(DataSet.FieldByName('CODSER').AsString) + ') AND ' +
          '(SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').AsString) + ')';
        AdoMaterialAi.Filtered := true;
        if (AdoMaterialAi.RecordCount > 0) then
        begin
          while not AdoMaterialAi.eof do
          begin
            osugere := TSugere.Create;
            osugere.cod := AdoMaterialAi.FieldByName('COD').AsString;
            osugere.deposito := AdoMaterialAi.FieldByName('DEPOSITO').AsString;
            osugere.unid := AdoMaterialAi.FieldByName('UNID').AsString;
            osugere.sdo := AdoMaterialAi.FieldByName('TOTQUANT').AsFloat;
            osugere.desc := AdoMaterialAi.FieldByName('DESCRICAO').AsString;
            CheckListSugere.Items.AddObject('1', osugere);
            AdoMaterialAi.Next;
          end;
          AdoMaterialAi.First;
        end
        else
        begin
          AIInsumos(DataSet);
          AdoMaterialAi.Filter := '(CODSER = ' +
            QuotedStr(DataSet.FieldByName('CODSER').AsString) + ') AND ' +
            '(SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR')
            .AsString) + ')';
          AdoMaterialAi.Filtered := true;
          if (AdoMaterialAi.RecordCount > 0) then // tente
          begin
            while not AdoMaterialAi.eof do
            begin
              osugere := TSugere.Create;
              osugere.cod := AdoMaterialAi.FieldByName('COD').AsString;
              osugere.deposito := AdoMaterialAi.FieldByName('DEPOSITO')
                .AsString;
              osugere.unid := AdoMaterialAi.FieldByName('UNID').AsString;
              osugere.sdo := AdoMaterialAi.FieldByName('TOTQUANT').AsFloat;
              osugere.desc := AdoMaterialAi.FieldByName('DESCRICAO').AsString;
              CheckListSugere.Items.AddObject('1', osugere);
              AdoMaterialAi.Next;
            end;
            AdoMaterialAi.First;
          end
        end;

      end;
      AdoMaterialAi.EnableControls;
    end
    else
    begin
      CheckListSugere.Items.Clear;
      AdoMaterialAi.Filter := 'ID = 0';
      AdoMaterialAi.Filtered := true;
    end;

  end;

end;

Procedure TFrmSaidaInsumosPonto.CrieTabelaAI();
begin
  if (AdoMaterialAi <> nil) then
    AdoMaterialAi.Destroy;

  AdoMaterialAi := TAdoDataSet.Create(self);
  with AdoMaterialAi do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD'; // cod material
      DataType := ftString;
      size := 2;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER'; // cod material
      DataType := ftString;
      size := 3;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'COD'; // cod material
      DataType := ftString;
      size := 4;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR'; // cod material
      DataType := ftString;
      size := 2;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DEPOSITO'; // cod material
      DataType := ftString;
      size := 2;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftString;
      size := 7;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'TOTQUANT';
      DataType := ftFloat;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftString;
      size := 25;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'ULTDATA';
      DataType := ftDate;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'OCORRENCIAS';
      DataType := ftInteger;
    end;

  end;
  AdoMaterialAi.CreateDataSet;

end;

procedure TFrmSaidaInsumosPonto.sbGraveSugestaClick(Sender: TObject);
var
  odetalheconf: Tconfigura_adoTable;
  bmark: TBytes;
  i, icheck: Integer;
  tfilter, tglebaquadra: String;
  ListaIndex: TStrings;
  osugere: TSugere;
  ListaBMark: Tlist;
  obook: TobjBookMark;
  tnum_mod: string;
begin
  if oDetalhe.oTable.RecordCount < 1 then
    exit;
  odetalheconf := Tconfigura_adoTable.Create;
  odetalheconf.PegTable(oDetalhe.oTable, 'MOVEST');

  oDetalhe.oTable.OnNewRecord := tblEstOnNewRecord;
  try
    // itemschegued := 0;
    ListaIndex := TStringList.Create;
    for i := 0 to CheckListSugere.Items.Count - 1 do
    begin
      if CheckListSugere.Checked[i] then
      begin
        ListaIndex.Add(InttoStr(i));
        // INC(itemschegued, 1);
      end;

    end;

    // CheckListSugere.
    if (ListaIndex.Count <> 0) then
    begin
      ListaBMark := Tlist.Create;
      try
        tfilter := oDetalhe.oTable.Filter;

        oDetalhe.oTable.Filter := tfilter + ' AND ' +
          ' (FALSOINC <> 1) AND (QUANT = 0)';
        oDetalhe.oTable.Filtered := true;
        oDetalhe.oTable.Sort := 'GLEBA,QUADRA';

        oDetalhe.oTable.First;
        while not oDetalhe.oTable.eof do
        begin
          if ListaIndex.Count < 2 then
          begin
            osugere := TSugere(CheckListSugere.Items.Objects
              [StrtoInt(ListaIndex[0])]);
            oDetalhe.oTable.Edit;
            oDetalhe.oTable.FieldByName('DEPOSITO').AsString :=
              osugere.deposito;
            oDetalhe.oTable.FieldByName('COD').AsString := osugere.cod;
            oDetalhe.oTable.POst;
            oDetalhe.oTable.Next;
            continue;
          end;
          ListaBMark.Clear;
          tglebaquadra := oDetalhe.oTable.FieldByName('GLEBA').AsString +
            oDetalhe.oTable.FieldByName('QUADRA').AsString;
          tnum_mod := oDetalhe.oTable.FieldByName('NUM_MOD').AsString;
          while (not oDetalhe.oTable.eof) and
            (tglebaquadra = oDetalhe.oTable.FieldByName('GLEBA').AsString +
            oDetalhe.oTable.FieldByName('QUADRA').AsString) and
            (tnum_mod = oDetalhe.oTable.FieldByName('NUM_MOD').AsString) do
          begin
            obook := TobjBookMark.Create;
            obook.bmark := oDetalhe.oTable.GetBookMark;
            ListaBMark.Add(obook);
            oDetalhe.oTable.Next;
          end;

          for icheck := 0 to ListaIndex.Count - 1 do
          begin
            osugere := TSugere(CheckListSugere.Items.Objects
              [StrtoInt(ListaIndex[icheck])]);
            if icheck < ListaBMark.Count then
            begin
              obook := TobjBookMark(ListaBMark[icheck]);
              oDetalhe.oTable.GotoBookmark(obook.bmark);
              oDetalhe.oTable.Edit;
              oDetalhe.oTable.FieldByName('DEPOSITO').AsString :=
                osugere.deposito;
              oDetalhe.oTable.FieldByName('COD').AsString := osugere.cod;
              oDetalhe.oTable.POst;
            end
            else
            begin
              oDetalhe.oTable.Insert;
              oDetalhe.oTable.FieldByName('GLEBA').AsString :=
                Copy(tglebaquadra, 1, 4);
              oDetalhe.oTable.FieldByName('QUADRA').AsString :=
                Copy(tglebaquadra, 5, 3);
              oDetalhe.oTable.FieldByName('DEPOSITO').AsString :=
                osugere.deposito;
              oDetalhe.oTable.FieldByName('NUM_MOD').AsString := tnum_mod;

              oDetalhe.oTable.FieldByName('COD').AsString := osugere.cod;
              oDetalhe.oTable.POst;
            end;
          end;
          obook := TobjBookMark(ListaBMark[ListaBMark.Count - 1]);

          oDetalhe.oTable.GotoBookmark(obook.bmark);
          while (not oDetalhe.oTable.eof) and
            (tglebaquadra = oDetalhe.oTable.FieldByName('GLEBA').AsString +
            oDetalhe.oTable.FieldByName('QUADRA').AsString) and
            (tnum_mod = oDetalhe.oTable.FieldByName('NUM_MOD').AsString) do
          begin
            oDetalhe.oTable.Next;
          end;
          for i := 0 to ListaBMark.Count - 1 do
            oDetalhe.oTable.FreeBookmark(TobjBookMark(ListaBMark[i]).bmark);
          ListaBMark.Clear;
        end;

      finally
        ListaBMark.Free;
        oDetalhe.oTable.Filter := tfilter;
        oDetalhe.oTable.Filtered := true;
      end;
    end;
  finally
    ListaIndex.Destroy;
    odetalheconf.DevolveTable(oDetalhe.oTable, 'MOVEST');

  end;
end;

function TFrmSaidaInsumosPonto.AIInsumos(Mestre: TDataSet): Boolean;

  function PegSaldoEstoque(tcod, tdep: string): double;
  var
    filtro: string;
  begin
    result := 0;

  end;

var
  str, filtro: string;
  adoLocal: TAdoDataSet;
  quant: double;
  unid: string;
begin
  // AdoMaterialAi
  adoLocal := TAdoDataSet.Create(nil);
  try
    if (dmAdoFinan.apiDBF = 1) then
        str := 'SELECT movest.deposito,movest.cod,movest.Setor,' +
      ' cadest.DESC as Descricao, MAX(movest.data) AS UltData,' +
      'COUNT(movest.cod) AS Ocorrencias ' + ' FROM  MOVEST, CADEST ' +
      ' WHERE        movest.cod = cadest.cod ' + ' AND (movest.codser = ' +
      QuotedStr(Mestre.FieldByName('CODSER').AsString) + ') ' +
      'AND (movest.setor = ' + QuotedStr(setor) + ') AND ' +
      ' (movest.data > ctod(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      dtLimite.date)) + '))' +
      ' GROUP BY movest.deposito,movest.cod,  cadest.DESC ,movest.Setor ' +
      ' ORDER BY ultdata DESC, ocorrencias DESC'
    else

      str := 'SELECT movest.deposito,movest.cod,movest.Setor,' +
      ' cadest.DESCRI as Descricao, MAX(movest.data) AS UltData,' +
      'COUNT(movest.cod) AS Ocorrencias ' + ' FROM  MOVEST, CADEST ' +
      ' WHERE        movest.cod = cadest.cod ' + ' AND (movest.codser = ' +
      QuotedStr(Mestre.FieldByName('CODSER').AsString) + ') ' +
      'AND (movest.setor = ' + QuotedStr(setor) + ') AND ' +
      ' (movest.data > ctod(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      dtLimite.date)) + '))' +
      ' GROUP BY movest.deposito,movest.cod,  cadest.DESCRI ,movest.Setor ' +
      ' ORDER BY ultdata DESC, ocorrencias DESC';

    adoLocal := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoLocal);
    if adoLocal.RecordCount > 0 then
    begin
      while not adoLocal.eof do
      begin
        AdoMaterialAi.Insert;
        AdoMaterialAi.FieldByName('ID').AsInteger := AdoMaterialAi.RecordCount;

        AdoMaterialAi.FieldByName('COD').AsString :=
          adoLocal.FieldByName('COD').AsString;
        AdoMaterialAi.FieldByName('DESCRICAO').AsString :=
          adoLocal.FieldByName('DESCRICAO').AsString;
        AdoMaterialAi.FieldByName('SETOR').AsString :=
          adoLocal.FieldByName('SETOR').AsString;

        AdoMaterialAi.FieldByName('DEPOSITO').AsString :=
          adoLocal.FieldByName('DEPOSITO').AsString;
        AdoMaterialAi.FieldByName('UNID').AsString := unid;

        AdoMaterialAi.FieldByName('TOTQUANT').AsFloat := quant;

        AdoMaterialAi.FieldByName('OCORRENCIAS').AsInteger :=
          adoLocal.FieldByName('OCORRENCIAS').AsInteger;
        AdoMaterialAi.FieldByName('ULTDATA').AsDateTime :=
          adoLocal.FieldByName('ULTDATA').AsDateTime;
        AdoMaterialAi.FieldByName('CODSER').AsString :=
          Mestre.FieldByName('CODSER').AsString;

        AdoMaterialAi.POst;
        adoLocal.Next;
      end;

    end;
  finally
    adoLocal.Destroy;
  end;

end;

procedure TFrmSaidaInsumosPonto.IncluaNovosModeloServ;
var
  adoConsulta: TAdoDataSet;
  bmark: TBytes;
  oafterscroll: TDataSetNotifyEvent;
  ofilter, oSort, str: string;
  ofiltered: Boolean;
  adoresultconsulta: TAdoDataSet;
  // adoConcluido: TAdoDataSet;
  odetalheconf: Tconfigura_adoTable;
  horasefetivas, minData, MaxData, OkData: string;
  oJson : TJsonArray;

begin

  minData :=
    'MIN(iif(dia1 <> '''',data,iif(dia2 <> '''',data+1,iif(dia3 <> '''',data+2,'
    + 'iif((dia4 <> '''' and dia4 <> ''R'') ,data+3,' +
    'iif(dia5 <> '''',data+4,iif(dia6 <> '''',data+5,iif(dia7 <> '''',data+6,DATA)))))))) as INICIO ,';

  MaxData :=
    'MAX(iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,iif(dia5 <> '''',data+4,'
    + 'iif((dia4 <> '''' and dia4 <> ''R''),data+3,' +
    'iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data))))))) as FIM , ';

  OkData := 'MAX(iif(ok=''X'',iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,'+
         'iif(dia5 <> '''',data+4,iif((dia4 <> '''' and dia4 <> ''R''),'
    + 'data+3,iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data))))) ),CTOD('''')  )) '+
    'as DATAOK,';

  horasefetivas :=
    ' SUM (iif(dia1<>'''', (Select HORAS from cltcodig where (dia1 = indcod)),0.0 ) + '
    + '     iif(dia2<>'''', (Select HORAS from cltcodig where (dia2 = indcod)),0.0 ) + '
    + '    iif(dia3<>'''',(Select HORAS from cltcodig where (dia3 = indcod)),0.0    ) + '
    + ' iif(dia4<>'''',(Select HORAS from cltcodig where (dia4 = indcod)),0.0    ) + '
    + '   iif(dia5<>'''',(Select HORAS from cltcodig where (dia5 = indcod)),0.0    ) +  '
    + '   iif(dia6<>'''',(Select HORAS from cltcodig where (dia6 = indcod)),0.0    ) + '
    + '   iif(dia7<>'''',(Select HORAS from cltcodig where (dia7 = indcod)),0.0    )) as horas_efetivas ';

  bmark := adoMestreVirtual.GetBookMark;
  oafterscroll := adoMestreVirtual.AfterScroll;
  adoMestreVirtual.AfterScroll := nil;
  ofilter := adoMestreVirtual.Filter;
  ofiltered := adoMestreVirtual.Filtered;
  adoMestreVirtual.DisableControls;

  odetalheconf := Tconfigura_adoTable.Create;
  odetalheconf.PegTable(oDetalhe.oTable, 'MOVEST');

  with oDetalhe do
  begin
    oTable.OnNewRecord := tblEstOnNewRecord;
    oTable.Filtered := false;
  end;

  try
    adoConsulta := TAdoDataSet.Create(self);

    if not(dmadofinan.UD_APIMODO) and (dmadoFinan.apiDBF = 1) then
    BEGIN

    if (seAnos.Value = 1) then

      str := 'SELECT distinct num_mod, modelo.DESC as model , codser ,servic.DESC as serv, '
        + ' SETOR, FAZMOV as GLEBA, BL as QUADRA , 0 as FICA, '' '' as MUDOU,' +
        minData + MaxData + OkData + ' MAX(OK) as OK, ' + horasefetivas +
        ' FROM            cltponto, modelo, servic ' +
        ' WHERE    (modelo.num = num_mod) and (modelo.DESC <> '''') and ' +
        ' (servic.Cod = codser) ' + ' and       (data BETWEEN ctod(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') and ctod(''' +
        FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' + ' and setor = ' +
        QuotedStr(setor) +

        ' GROUP BY NUM_MOD,modelo.DESC,codser ,servic.DESC,SETOR, gleba,quadra,FICA,mudou  '
        + ' order by num_mod,codser'
    else
      str := 'SELECT     distinct DATA, num_mod, modelo.DESC as model , codser ,servic.DESC as serv, '
        + ' SETOR, FAZMOV as GLEBA, BL as QUADRA , 0 as FICA, '' '' as MUDOU,' +
        minData + MaxData + OkData + ' MAX(OK) as OK , ' + horasefetivas +
        ' FROM            cltponto, modelo, servic ' +
        ' WHERE    (modelo.num = num_mod) and (modelo.DESCRI <> '''') and ' +
        ' (servic.Cod = codser) ' + ' and       (data BETWEEN ctod(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') and ctod(''' +
        FormatDateTime('mm/dd/yyyy', UltimoPonto) + ''') ) ' + ' and setor = ' +
        QuotedStr(setor) +
        ' GROUP BY DATA,NUM_MOD,modelo.DESC,codser ,servic.DESC,SETOR, gleba,quadra,FICA,mudou  '
        + ' order by num_mod,codser';

       adoConsulta := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoConsulta);

    END
    ELSE
    BEGIN
       oJson := TJsonArray.Create;
       oJson.Add('inicio=' + formatDateTime('yyyy-mm-dd', dtData1.Date));
       oJson.Add('fim=' + formatDateTime('yyyy-mm-dd', UltimoPonto));
       oJson.Add('setor='+setor );
       oJson.Add('sp_numero=214'); // recarregue
       adoConsulta := Devolve_SP_Simples(oJson, adoConsulta);

    END;
    adoConsulta.Filter := '(horas_efetivas = 0)';
    adoConsulta.Filtered := true;
    if adoConsulta.RecordCount > 0 then
    begin
      while not adoConsulta.eof do
      begin
        adoConsulta.Delete;
      end;
    end;
    adoConsulta.Filter := '';
    adoConsulta.Filtered := false;

    oDetalhe.oTable.First;
    while not oDetalhe.oTable.eof do
    begin
      if trim(oDetalhe.oTable.FieldByName('QUADRA').AsString) <> '' then
      begin
        adoConsulta.Filter := '(NUM_MOD = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('NUM_MOD').AsString) + ' ) AND '
          + '(CODSER = ' + QuotedStr(oDetalhe.oTable.FieldByName('CODSER')
          .AsString) + ' ) AND ' + '(GLEBA = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('GLEBA').AsString) + ' ) AND ' +
          '(QUADRA = ' + QuotedStr(oDetalhe.oTable.FieldByName('QUADRA')
          .AsString) + ' ) '
      end
      else
      begin
        adoConsulta.Filter := '((NUM_MOD = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('NUM_MOD').AsString) + ' ) AND '
          + '(CODSER = ' + QuotedStr(oDetalhe.oTable.FieldByName('CODSER')
          .AsString) + ' ) AND ' + '(GLEBA = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('GLEBA').AsString) + ' ) AND ' +
          '(QUADRA = NULL) ) or ' + '((NUM_MOD = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('NUM_MOD').AsString) + ' ) AND '
          + '(CODSER = ' + QuotedStr(oDetalhe.oTable.FieldByName('CODSER')
          .AsString) + ' ) AND ' + '(GLEBA = ' +
          QuotedStr(oDetalhe.oTable.FieldByName('GLEBA').AsString) + ' ) AND ' +
          '(QUADRA = '''') ) ';
      end;

      adoConsulta.Filtered := true;
      if adoConsulta.RecordCount > 0 then
      begin
        adoConsulta.Delete;
      end;
      oDetalhe.oTable.Next;
      adoConsulta.Filtered := false;
    end;
    // adoConsulta.First;

    if (rgEscolhaBrowse.ItemIndex = 0) or (rgEscolhaBrowse.ItemIndex = 1) then
    // só os usuais
    begin
      adoGeralCodNumMovest.First;
      while not adoGeralCodNumMovest.eof do
      begin
        adoConsulta.Filter := '(CODSER = ' +
          QuotedStr(adoGeralCodNumMovest.FieldByName('CODSER')
          .AsString) + ' ) ';
        adoConsulta.Filtered := true;
        if adoConsulta.RecordCount > 0 then
        begin
          adoConsulta.First;
          while not adoConsulta.eof do
          begin
            adoConsulta.Edit;
            adoConsulta.FieldByName('FICA').AsInteger := 1;
            adoConsulta.POst;
            adoConsulta.Next;
          end;
        end;
        adoGeralCodNumMovest.Next;
        adoConsulta.Filtered := false;
      end;
      if (rgEscolhaBrowse.ItemIndex = 0) then
      begin
        adoConsulta.Filter := '(FICA = 0)';
        adoConsulta.Filtered := true;
        adoConsulta.First;
        while not adoConsulta.eof do
        begin
          adoConsulta.Delete;
        end;
      end
      else
      begin
        adoConsulta.Filter := '(FICA = 1)';
        adoConsulta.Filtered := true;
        adoConsulta.First;
        while not adoConsulta.eof do
        begin
          adoConsulta.Delete;
        end;
      end;

    end;

    adoConsulta.Filtered := false;
    adoConsulta.First;

    adoresultconsulta := inclusaonoBrowse(adoConsulta);

    adoConsulta.Name := '';
    adoConsulta.Destroy;

    if (adoresultconsulta <> nil) and (adoresultconsulta.RecordCount > 0) then
    begin
      if seAnos.Value = 1 then
      begin
        adoresultconsulta.First;
        adoMestreVirtual.Filtered := false;

        AdoMaterialAi.DisableControls;

        while not adoresultconsulta.eof do
        begin
          adoMestreVirtual.Filter := '(SETOR = ' +
            QuotedStr(adoresultconsulta.FieldByName('SETOR').AsString) +
          // ') and (NUM_MOD = ' +
          // QuotedStr(adoresultconsulta.FieldByName('NUM_MOD').AsString) +
            ') AND ' + '(CODSER = ' +
            QuotedStr(adoresultconsulta.FieldByName('CODSER').AsString) + ')';
          adoMestreVirtual.Filtered := true;
          if adoMestreVirtual.RecordCount = 0 then
          begin
            adoMestreVirtual.Insert;
            adoMestreVirtual.FieldByName('SETOR').AsString :=
              adoresultconsulta.FieldByName('SETOR').AsString;

            // adoMestreVirtual.FieldByName('NUM_MOD').AsString :=
            // adoresultconsulta.FieldByName('NUM_MOD').AsString;
            adoMestreVirtual.FieldByName('CODSER').AsString :=
              adoresultconsulta.FieldByName('CODSER').AsString;
            adoMestreVirtual.FieldByName('MODEL').AsString :=
              adoresultconsulta.FieldByName('MODEL').AsString;
            adoMestreVirtual.FieldByName('SERV').AsString :=
              adoresultconsulta.FieldByName('SERV').AsString;

            adoMestreVirtual.FieldByName('INICIO').AsDateTime :=
              adoresultconsulta.FieldByName('INICIO').AsDateTime;
            adoMestreVirtual.FieldByName('FIM').AsDateTime :=
              adoresultconsulta.FieldByName('FIM').AsDateTime;
            adoMestreVirtual.FieldByName('DATAOK').AsDateTime :=
              adoresultconsulta.FieldByName('DATAOK').AsDateTime;

            adoMestreVirtual.POst;
          end;
          while ((adoresultconsulta.FieldByName('CODSER')
            .AsString = adoMestreVirtual.FieldByName('CODSER').AsString) and
            (not adoresultconsulta.eof)) do
          begin

            oDetalhe.oTable.Insert;
            oDetalhe.oTable.FieldByName('SETOR').AsString :=
              adoresultconsulta.FieldByName('SETOR').AsString;
            oDetalhe.oTable.FieldByName('NUM_MOD').AsString :=
              adoresultconsulta.FieldByName('NUM_MOD').AsString;

            oDetalhe.oTable.FieldByName('GLEBA').AsString :=
              adoresultconsulta.FieldByName('GLEBA').AsString;
            oDetalhe.oTable.FieldByName('QUADRA').AsString :=
              adoresultconsulta.FieldByName('QUADRA').AsString;
            oDetalhe.oTable.FieldByName('FALSOINC').AsInteger := 0;
            oDetalhe.oTable.POst;

            adoresultconsulta.Next;
          end;

        end;
        adoMestreVirtual.EnableControls;

      end;
    end;

  finally

    odetalheconf.DevolveTable(oDetalhe.oTable, 'MOVEST');

    adoMestreVirtual.EnableControls;
    adoMestreVirtual.Filter := ofilter;
    adoMestreVirtual.AfterScroll := oafterscroll;
    adoMestreVirtual.Filtered := ofiltered;
    adoMestreVirtual.GotoBookmark(bmark);
    if (bmark = nil) and (adoMestreVirtual.RecordCount > 0) then
      adoMestreVirtual.First;

  end;

end;

function TFrmSaidaInsumosPonto.inclusaonoBrowse(adoConsulta: TAdoDataSet)
  : TAdoDataSet;
var

  // Bmark: TBookMark;

  i: Integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  oFiltroConsulta: TADOFiltroEspecial;
begin
  // result := TAdoDataSet.Create(self);
  result := nil;
  oFiltroConsulta := TADOFiltroEspecial.Create(self);

  with oFiltroConsulta do
  begin
    oTable := adoConsulta;
    oTable.Name := 'TABINSU';
  end;

  try
    if not adoConsulta.eof then
    begin
      onovoDados := TListaNovos.Create(self);
      onovoDados.cabecalhos.Add('Atividades/Insumos ');
      if seAnos.Value > 1 then
        onovoDados.cabecalhos.Add('Semana');

      onovoDados.cabecalhos.Add('Num.');
      onovoDados.cabecalhos.Add('MODELO');

      onovoDados.cabecalhos.Add('Codigo');
      onovoDados.cabecalhos.Add('SERVIÇO');

      onovoDados.cabecalhos.Add('Gleba');
      onovoDados.cabecalhos.Add('Quadra');

      onovoDados.cabecalhos.Add('OK');
      onovoDados.cabecalhos.Add('DATA OK');
      onovoDados.cabecalhos.Add('INICIO');
      onovoDados.cabecalhos.Add('FIM');
      onovoDados.cabecalhos.Add('Horas');

      if seAnos.Value > 1 then
        onovoDados.Campos.Add('DATA');

      onovoDados.Campos.Add('NUM_MOD');
      onovoDados.Campos.Add('MODEL');

      onovoDados.Campos.Add('Codser');
      onovoDados.Campos.Add('SERV');

      onovoDados.Campos.Add('GLEBA');
      onovoDados.Campos.Add('QUADRA');

      onovoDados.Campos.Add('OK');
      onovoDados.Campos.Add('DATAOK');
      onovoDados.Campos.Add('INICIO');
      onovoDados.Campos.Add('FIM');
      onovoDados.Campos.Add('HORAS_EFETIVAS');


      oFiltroConsulta.Campos.Clear;
      if seAnos.Value > 1 then
      begin
        oFiltroConsulta.Campos.AddValores('DATA', 'Semana', 10, false, 0);
      end
      else
      begin
        oFiltroConsulta.Campos.AddValores('MUDOU', ' X ', 3, false, 0);
      end;
      oFiltroConsulta.Campos.AddValores('NUM_MOD', 'Num.', 4, false, 0);
      oFiltroConsulta.Campos.AddValores('MODEL', 'Modelo', 20, false, 0);
      oFiltroConsulta.Campos.AddValores('CODSER', 'Codigo', 5, false, 0);
      oFiltroConsulta.Campos.AddValores('SERV', 'Serviço', 35, false, 0);
      oFiltroConsulta.Campos.AddValores('GLEBA', 'Gleba', 6, false, 0);
      oFiltroConsulta.Campos.AddValores('QUADRA', 'Quadra', 6, false, 0);
      oFiltroConsulta.Campos.AddValores('OK', 'OK', 4, false, 0);
      oFiltroConsulta.Campos.AddValores('DATAOK', 'Data OK', 0, false, 0);
      oFiltroConsulta.Campos.AddValores('INICIO', 'Inicio', 0, false, 0);
      oFiltroConsulta.Campos.AddValores('FIM', 'Fim', 0, false, 0);
      oFiltroConsulta.Campos.AddValores('HORAS_EFETIVAS', 'Horas', 0, false, 0);
      if seAnos.Value > 1 then
        result := onovoDados.AdoDBPegItensInsumoPonto(oFiltroConsulta, false)
      else
        result := onovoDados.AdoDBPegItensInsumoPonto(oFiltroConsulta);

      onovoDados.Destroy;
    end
    else
      ShowMessage('Inexistem novos Serviços para inclusao');

  finally
    oFiltroConsulta.oTable := nil;
    oFiltroConsulta.Destroy;

  end;
  //
end;

const

  // order do montegrids
  _FALSOINC = 0; // nao entra
  _DATA = 1;
  _NUM_MOD = 2;
  _GLEBA = 3;
  _QUADRA = 4;

  _DEPOSITO = 3 + 1 + 1;
  _COD = 4 + 1 + 1; // insumo
  _UNID_COD = 5 + 1 + 1; //
  _QUANT = 6 + 1 + 1;

procedure TFrmSaidaInsumosPonto.MonteEdite;
begin
  // DBCBSetores.Field.onvalidate := Valide_Setor;
  // DBCBGlebas.Field.onvalidate := Valide_Gleba;
  // DBCBQuadras.Field.onvalidate := Valide_Quadra;

  {
    Add('');
    Cabecalho[Count - 1, 0] := DBDetalhe.Columns[_GLEBA].Title.caption;
    OEdite[Count - 1, 0] := DBCBGlebas;
    // OEdite[Count - 1, 0] := CrieDBEDit(DBDetalhe.Columns[_GLEBA]);

    Cabecalho[Count - 1, 1] := DBDetalhe.Columns[_QUADRA].Title.caption;
    // OEdite[Count - 1, 1] := CrieDBEDit(DBDetalhe.Columns[_QUADRA]);
    OEdite[Count - 1, 1] := DBCBQuadras;

  }

  with EditeDetalhe do
  begin
    Clear;

    Add('');
    Cabecalho[Count - 1, 0] := DBDetalhe.Columns[_NUM_MOD].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBDetalhe.Columns[_NUM_MOD]);

    Add('');
    Cabecalho[Count - 1, 0] := DBDetalhe.Columns[_GLEBA].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBDetalhe.Columns[_GLEBA]);

    Cabecalho[Count - 1, 1] := DBDetalhe.Columns[_QUADRA].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBDetalhe.Columns[_QUADRA]);
    OEdite[Count - 1, 1].Enabled := false;

    Add('');
    Cabecalho[Count - 1, 0] := DBDetalhe.Columns[_DATA].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBDetalhe.Columns[_DATA]);
    (OEdite[Count - 1, 0] as TDbEdit).Field.onvalidate := Valide_Periodo;

    Add('');
    Cabecalho[Count - 1, 0] := DBDetalhe.Columns[_DEPOSITO].Title.Caption;
    OEdite[Count - 1, 0] := DBCBDeposito;

    Cabecalho[Count - 1, 1] := DBDetalhe.Columns[_COD].Title.Caption;
    OEdite[Count - 1, 1] := DBCBItemsMat;

    Add('');

    Cabecalho[Count - 1, 0] := '';
    OEdite[Count - 1, 0] := edsaldoMaterial;

    Add('');

    Cabecalho[Count - 1, 1] := DBDetalhe.Columns[_QUANT].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBDetalhe.Columns[_QUANT]);

    with OEdite[Count - 1, 1] as TDbEdit do
    begin
      width := width + (2 * 6);
    end;

  end;
  EditeDetalhe.ArmeEdicao;

end;

procedure TFrmSaidaInsumosPonto.MonteGrids;
var
  campo: TField;
begin
  { with oCadEst do
    begin
    //    oTable.Active := true;

    Campos.Clear;
    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count-1] := 'Setor';
    Campos.Tamanho[Campos.Count-1] := 12;


    Campos.Add('DEPOSITO');
    Campos.Cabecalho[Campos.Count-1] := 'Deposito';
    Campos.Tamanho[Campos.Count-1] := 12;

    end; }

  with oMestre do
  begin

    Campos.Clear;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 6;

    { campos.Add('MODEL');
      campos.Cabecalho[campos.Count - 1] := 'Modelo';
      campos.Tamanho[campos.Count - 1] := 17;
    }
    Campos.Add('SERV');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    // Campos.Cabecalho[Campos.Count-1] := 'Serviço ';
    Campos.Tamanho[Campos.Count - 1] := 30;

  end;

  with oDetalhe do
  begin

    { campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin
      campo.ongettext :=  tblModeloCodGetText;
      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin
      campo.ongettext := tblServicoCodSerGetText;
      end;
    }

    campo := oTable.FindField('QUADRA');
    if campo <> nil then
    begin

      campo.onSetText := nil;
    end;

    campo := oTable.FindField('FALSOINC');
    if campo <> nil then
    begin

      campo.onGetText := FalsoINC_GetText;
    end;

    { campo := oTable.FindField('COD');
      if campo <> nil then
      begin

      campo.onGetText := tblLocalMovEstCODGetText;
      end;
    }

    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin

      campo.onGetText := MODELOGetText;
    end;

    Campos.Clear;
    Campos.Add('FALSOINC');
    Campos.Cabecalho[Campos.Count - 1] := '*';
    Campos.Tamanho[Campos.Count - 1] := 1;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Data';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('GLEBA');
    Campos.Cabecalho[Campos.Count - 1] := 'Gleba';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('QUADRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';
    Campos.Tamanho[Campos.Count - 1] := 8;



    // Campos.Add('NUM_MOD');
    // Campos.Cabecalho[Campos.Count-1] := 'Modelo';
    // Campos.Tamanho[Campos.Count-1] := 17;

    // Campos.Add('CODSER');
    // Campos.Cabecalho[Campos.Count-1] := 'Serviço';
    // Campos.Tamanho[Campos.Count-1] := 30;

    Campos.Add('DEPOSITO');
    Campos.Cabecalho[Campos.Count - 1] := 'Deposito';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('COD');
    Campos.Cabecalho[Campos.Count - 1] := 'Insumo';
    Campos.Tamanho[Campos.Count - 1] := 30;

    Campos.Add('UNID_COD'); // campo lookup
    Campos.Cabecalho[Campos.Count - 1] := 'Unidade';
    Campos.Tamanho[Campos.Count - 1] := 8;

    campo := oTable.FindField('UNID_COD');
    if campo <> nil then
    begin

      campo.onGetText := tblLocalMovEstUNID_CODGetText;
    end;

    Campos.AddValores('QUANT', 'Quant.', 12, false, 0);
    // campos.AddValores('PUNIT', 'Custo/Un', 12, false, 0);
    // campos.AddValores('VALOR', 'Valor R$', 12, false, 0);
  end;
end;

procedure TFrmSaidaInsumosPonto.NUM_MODGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if ((Sender as TField).IsNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := trim(ModeloDesc((Sender as TField).Value));
end;

procedure TFrmSaidaInsumosPonto.pnDetalheEnter(Sender: TObject);
begin
  dsdados := dsDetalhe;
  EditeDados := EditeDetalhe;
  // dbNavigator1.DataSource := dsMestre;
end;

procedure TFrmSaidaInsumosPonto.pnFiltroEnter(Sender: TObject);
begin
  dsdados := nil;
  EditeDados := nil;
  // dbNavigator1.DataSource := nil;
end;

procedure TFrmSaidaInsumosPonto.dtData1Change(Sender: TObject);
begin
  with Sender as TDateTimePicker do
  begin
    date := DiaDoPonto(date, _DIADASEMANA);
    UltimoPonto := date + (seAnos.Value * 7) - 1;
  end;
  sbConsulta.Enabled := true;
  lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);
end;

procedure TFrmSaidaInsumosPonto.dtLimiteChange(Sender: TObject);
var
  str: string;
begin
  CrieTabelaAI;
  if (dmadoFinan.ApiDBF = 1) then
  begin
     if cbSetorExclusive.Checked and (trim(setor) <> '') then
      str := 'SELECT     distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' + ' (data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    else
      str := 'SELECT     distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + '(data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';

  end
  else
  begin
    if cbSetorExclusive.Checked and (trim(setor) <> '') then
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' + ' (data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    else
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + '(data >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', dtLimite.date)) + ')) and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';
  end;
  adoGeralCodNumMovest := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoGeralCodNumMovest);

  if oMestre.oTable.RecordCount > 0 then
    FiltroDetalhe(oMestre.oTable);
  // sbConsulta.Enabled := true;
end;

procedure TFrmSaidaInsumosPonto.seAnosChange(Sender: TObject);
begin
  UltimoPonto := dtData1.date + ((Sender as TSpinEdit).Value * 7) - 1;
  sbConsulta.Enabled := true;
  lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);
end;

function TFrmSaidaInsumosPonto.Carregue_Deposito(depositos: string): Boolean;
var
  i: Integer;
  objguarde: TObjDoc;
  listadeposito: TStrings;
  str: string;
begin
  result := false;
  if trim(depositos) = '' then
  begin
    dmadofinan.AtualQuery('ARMAZEM');
    with dmadofinan.QrDeposito do
    begin
      First;
      DBCBDeposito.Items.Clear;
      while not eof do
      begin
        objguarde := TObjDoc.Create;
        objguarde.tDoc := FieldByName('COD').AsString;
        DBCBDeposito.Items.AddObject(FieldByName('COD').AsString, objguarde);
        Next;
      end;
    end;
    result := true;
    exit;
  end;

  listadeposito := Descomprime(depositos);
  // verfifica se todos os depositos referidos existem
  result := true;
  dmadofinan.AtualQuery('ARMAZEM');
  for i := 0 to listadeposito.Count - 1 do
  begin
    with dmadofinan.QrDeposito do
    begin

      Filter := 'COD = ' + QuotedStr(listadeposito[i]);
      Filtered := true;
      if RecordCount = 0 then
      begin
        Filtered := false;
        result := false;
        break;
      end;
    end;
  end;
  if result = false then
    exit;

  if (setor <> '') and (oDetalhe.oTable.RecordCount > 0) then
  begin
    str := 'SELECT  DISTINCT DEPOSITO ' + ' FROM            movest ' +
      ' WHERE     ' + ' (data BETWEEN ctod(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.date) + ''') and ctod(''' + FormatDateTime('mm/dd/yyyy',
      UltimoPonto) + ''') ) ' + ' and setor = ' + QuotedStr(setor) +
      ' order by DEPOSITO';

    adoGeralDepositoIncluso := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoGeralDepositoIncluso);
    while not adoGeralDepositoIncluso.eof do
    begin
      if listadeposito.IndexOf(adoGeralDepositoIncluso.FieldByName('DEPOSITO')
        .AsString) < 0 then
        listadeposito.Add(adoGeralDepositoIncluso.FieldByName('DEPOSITO')
          .AsString);
      adoGeralDepositoIncluso.Next;
    end;
    adoGeralDepositoIncluso.First;
  end;

  DBCBDeposito.Items.Clear;
  for i := 0 to listadeposito.Count - 1 do
  begin
    with dmadofinan.QrDeposito do
    begin

      Filter := 'COD = ' + QuotedStr(listadeposito[i]);
      Filtered := true;
      if RecordCount > 0 then
      begin
        objguarde := TObjDoc.Create;
        objguarde.tDoc := FieldByName('COD').AsString;
        DBCBDeposito.Items.AddObject(FieldByName('COD').AsString, objguarde);
      end;
    end;
  end;
  dmadofinan.QrDeposito.Filtered := false;
  result := true;

end;

procedure TFrmSaidaInsumosPonto.edDepositoExit(Sender: TObject);
var
  i: Integer;
  teste: string;
  objguarde: TObjDoc;
  listadeposito: TStrings;
begin
  teste := (Sender as TEdit).Text;
  if Carregue_Deposito(teste) = false then
    raise Exception.Create('Deposito Inexistente:');

end;

procedure TFrmSaidaInsumosPonto.pnMestreEnter(Sender: TObject);
begin
  dsdados := dsMestre;
  EditeDados := nil;
  // dbNavigator1.DataSource := dsMestre;
end;

procedure TFrmSaidaInsumosPonto.tblEstMOvAfterPost(DataSet: TDataSet);
var
  filtro, str: string;
  adoEsteSaldo: TAdoDataSet;
begin
  filtro := '(DEPOSITO = ' + QuotedStr((DataSet as TCustomADODataSet)
    .FieldByName('DEPOSITO').AsString) + ') AND ' + '(COD = ' +
    QuotedStr((DataSet as TCustomADODataSet).FieldByName('COD')
    .AsString) + ') ';

  adoEsteSaldo := TAdoDataSet.Create(self);
  str := 'SELECT movest.deposito, movest.cod ,' +
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
    ' FROM movest where ' + filtro + ' AND ' + ' movest.DATA >= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ') ' +
    ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
    UltimoPonto)) + ') ' + '  GROUP BY deposito, movest.cod  ';

  adoEsteSaldo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoEsteSaldo);
  if adoEsteSaldo.RecordCount = 0 then
  begin
    DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString);
    exit;
  end;

  filtro := '(DEPOSITO = ' + QuotedStr((DataSet as TCustomADODataSet)
    .FieldByName('DEPOSITO').AsString) + ') ' + 'AND (COD = ' +
    QuotedStr((DataSet as TCustomADODataSet).FieldByName('COD')
    .AsString) + ') ';
  AdoSaldoDeposito.Filter := filtro;
  AdoSaldoDeposito.Filtered := true;
  if AdoSaldoDeposito.RecordCount > 0 then
  begin
    AdoSaldoDeposito.Edit;
    AdoSaldoDeposito.FieldByName('TOTQUANT').AsFloat :=
      adoEsteSaldo.FieldByName('TOTQUANT').AsFloat;
    AdoSaldoDeposito.POst;
  end;
  AdoSaldoDeposito.Filtered := false;

  /// para o caso em que houve uma mudança no deposito ou material..

  if (adoDetalheAnterior <> nil) and (adoDetalheAnterior.RecordCount > 0) and
    ((DataSet.FieldByName('COD').AsString <> adoDetalheAnterior.FieldByName
    ('COD').AsString) or (DataSet.FieldByName('DEPOSITO').AsString <>
    adoDetalheAnterior.FieldByName('DEPOSITO').AsString)) then
  begin
    filtro := '(DEPOSITO = ' +
      QuotedStr(adoDetalheAnterior.FieldByName('DEPOSITO').AsString) + ') AND '
      + '(COD = ' + QuotedStr(adoDetalheAnterior.FieldByName('COD')
      .AsString) + ') ';

    adoEsteSaldo := TAdoDataSet.Create(self);
    str := 'SELECT movest.deposito, movest.cod ,' +
      ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
      ' FROM movest where ' + filtro + ' AND ' + ' movest.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ') ' +
      ' AND movest.DATA <= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', UltimoPonto)) + ') ' +
      '  GROUP BY deposito, movest.cod  ';

    adoEsteSaldo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoEsteSaldo);
    if adoEsteSaldo.RecordCount = 0 then
    begin
      DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString);
      exit;
    end;

    AdoSaldoDeposito.Filter := filtro;
    AdoSaldoDeposito.Filtered := true;
    if AdoSaldoDeposito.RecordCount > 0 then
    begin
      AdoSaldoDeposito.Edit;
      AdoSaldoDeposito.FieldByName('TOTQUANT').AsFloat :=
        adoEsteSaldo.FieldByName('TOTQUANT').AsFloat;
      AdoSaldoDeposito.POst;
    end;
    AdoSaldoDeposito.Filtered := false;

  end;

  if adoDetalheAnterior.RecordCount > 0 then
    adoDetalheAnterior.Delete;

  DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString);

end;

procedure TFrmSaidaInsumosPonto.tblEstMOvBeforeDelete(DataSet: TDataSet);
var
  i: Integer;
  // objdeposito : TDepositoSdo;
  // serverclass : TServerMethods1Client;
  str: string;
  filtro: string;
begin
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if (DataSet.State in [dsEdit]) and
    (DataSet.FieldByName('FalsoInc').AsInteger = 0) then
  begin
    exit;
  end;
  filtro := '(DEPOSITO = ' + QuotedStr((DataSet as TCustomADODataSet)
    .FieldByName('DEPOSITO').AsString) + ') AND ' + '(COD = ' +
    QuotedStr((DataSet as TCustomADODataSet).FieldByName('COD')
    .AsString) + ') ';
  AdoSaldoDeposito.Filter := filtro;
  AdoSaldoDeposito.Filtered := true;
  if AdoSaldoDeposito.RecordCount > 0 then
  begin
    AdoSaldoDeposito.Edit;
    AdoSaldoDeposito.FieldByName('TOTQUANT').AsFloat :=
      AdoSaldoDeposito.FieldByName('TOTQUANT').AsFloat +
      DataSet.FieldByName('QUANT').AsFloat;
    AdoSaldoDeposito.POst;
  end;
  AdoSaldoDeposito.Filtered := false;

  if (VarToStr((DataSet as TCustomADODataSet).FieldByName('ID').Value) = '')
  then // .State in [dsInsert] then
  begin
    DataSet.Cancel;
    exit;
  end
  else
  begin
    DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'MOVEST');
  end;

end;

procedure TFrmSaidaInsumosPonto.tblEstMOvBeforePost(DataSet: TDataSet);

var
  // AdoCommand : TAdoCommand;
  // serverclass : TServerMethods1Client;
  str, nometabela: string;
  tid, tnumero: Integer;
  // arrayjson:TJSONARRAY;
  oExclua: TStrings;

  arrayjson: TJSonArray;
  falsoinc: Integer;
  literaledita: string;
begin
  if ((DataSet as TCustomADODataSet).FieldByName('NUM_MOD').AsString = '') or
    ((DataSet as TCustomADODataSet).FieldByName('GLEBA').AsString = '') or
    ((DataSet as TCustomADODataSet).FieldByName('CODSER').AsString = '') or
    ((DataSet as TCustomADODataSet).FieldByName('COD').AsString = '') then
  begin
    ShowMessage('Dados Incompletos');
    Abort;
  end;

  literaledita := 'Confirma Edição?';

  if ((DataSet as TCustomADODataSet).FieldByName('QUANT').AsFloat = 0) then
  begin
    if not(MessageDlg('Quant = Zero???. ' + 'Confirma ?', mtConfirmation,
      [mbYes, mbNo], 0) <> mrYes) then
      Abort;
  end;

  if (DataSet.State in [dsEdit]) then
  // é uma inclusão duplicaçao que se tornou dsEdit
  // if (DataSet.FieldByName('FalsoInc').AsInteger = 1) and
  // (adoDetalheAnterior.RecordCount > 0) then
  begin
    // if ((DataSet.FieldByName('COD').AsString <> adoDetalheAnterior.FieldByName
    // ('COD').AsString) or (DataSet.FieldByName('DEPOSITO').AsString <>
    // adoDetalheAnterior.FieldByName('DEPOSITO').AsString)) or
    // (DataSet.FieldByName('QUANT').AsFloat <> adoDetalheAnterior.FieldByName
    // ('QUANT').AsFloat) then
    // teste a quantidade...
    try
      if (ValideQuant(DataSet.FieldByName('QUANT')) = false) then
      begin
        literaledita := 'Confirma Edição mesmo com Sdo Insumo Negativo?';
      end;
    except
      DataSet.Cancel;
      Abort;
    end;

  end;
  if ((DataSet as TCustomADODataSet).FieldByName('DATA').AsDateTime <
    StrtoDate('01/01/2000')) then
  begin
    ShowMessage('Data ???');
    Abort;
  end;
  if ((DataSet as TCustomADODataSet).FieldByName('DATA').AsDateTime >
    (date + 100)) then
  begin
    ShowMessage('Data ???');
    Abort;
  end;
  if ((DataSet as TCustomADODataSet).FieldByName('DATA')
    .AsDateTime = DAtaVAzia()) then
  begin
    ShowMessage('Data ???');
    Abort;
  end;

  // Dataset.FieldByName('Quant').OnSetText := nil;
  // quant_ant := 0;

  if not(MessageDlg(literaledita, mtConfirmation, [mbYes, mbNo], 0) = mrYes)
  then
  begin
    DataSet.Cancel;
    // Dataset.FieldByName('Quant').OnSetText := MovestQuantSetText;
    Abort;
  end;

  (DataSet as TCustomADODataSet).FieldByName('TIPO').AsString := 'S';
  if (DataSet as TCustomADODataSet).FieldByName('SETOR').AsString = '' then
    (DataSet as TCustomADODataSet).FieldByName('SETOR').AsString :=
      SetorAtual((DataSet as TCustomADODataSet).FieldByName('GLEBA').AsString);

  // rotina na inclusão de quaisquer movest em fev/2008
  // rotinas atraves de commando (inclusao e alteração)
  DataSet.FieldByName('PUNIT').AsFloat :=PegCustoMedio(adoCustoMedio,DataSet.FieldByName('COD').asString,
      DataSet.FieldByName('DATA').asDAteTime);
  if  (DataSet.FieldByName('QUANT').AsFloat <= 0) then
      DataSet.FieldByName('VALOR').AsFloat := 0
  else
      DataSet.FieldByName('VALOR').AsFloat :=
         ptRoundup(DataSet.FieldByName('QUANT').AsFloat *
        DataSet.FieldByName('PUNIT').AsFloat, 2);
  DataSet.FieldByName('QUANT_FR').AsFloat :=
    DataSet.FieldByName('QUANT').AsFloat;

  str := '';
  oExclua := TStringList.Create;
  oExclua.Add('UNID_COD');
  oExclua.Add('FALSOINC');
  falsoinc := DataSet.FieldByName('FalsoInc').AsInteger;
  if (DataSet.State in [dsEdit]) and
    (DataSet.FieldByName('FalsoInc').AsInteger = 0) then
  begin
    try // simular   ...copiado do function GraveRegistro
      nometabela := 'MOVEST';
      tid := 1;
      str := 'Select MAX(ID) from ' + nometabela;
      arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
      if (arrayjson.size > 0) then
      begin
        if (arrayjson.Get(0).Value <> '') then
          tid := StrtoInt(arrayjson.Get(0).Value) + 1;
      end;
      if tid <> 0 then
        with DataSet do
          FieldByName('ID').AsInteger := tid;
    except
      DataSet.Cancel;
      Abort;
    end;
    try
      str := '';
      str := ConstruaInclusao((DataSet as TCustomADODataSet),
        nometabela, oExclua);
      GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR);
      Keybd_Event(VK_ESCAPE, 0, 0, 0);
    except
      DataSet.Cancel;
      Abort;
    end;
    DataSet.FieldByName('FalsoInc').AsInteger := 1;
  end
  else
  begin
    GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'MOVEST', oExclua);
    if (DataSet.FieldByName('FalsoInc').AsInteger = 0) then
      DataSet.FieldByName('FalsoInc').AsInteger := 1;
  end;
  // Keybd_Event(VK_ESCAPE,0,0,0);
  // Keybd_Event(VK_ESCAPE,0,KEYEVENTF_KEYUP,0);

  // Dataset.FieldByName('Quant').OnSetText := MovestQuantSetText;
end;

procedure TFrmSaidaInsumosPonto.tblEstOnNewRecord(DataSet: TDataSet);
var
  listadeposito: TStrings;
begin

  with DataSet as TCustomADODataSet do
  begin
    if // (oMestre.oTable.FieldByName('NUM_MOD').AsString = '') or
      (oMestre.oTable.FieldByName('CODSER').AsString = '') then
    begin

      ShowMessage('Dados Mestre Faltando');
      Abort;
      exit;
    end;

    if oMestre.oTable.FieldByName('DATAOK').AsDateTime <> DAtaVAzia() then
      FieldByName('DATA').AsDateTime := oMestre.oTable.FieldByName('DATAOK')
        .AsDateTime
    else if oMestre.oTable.FieldByName('FIM').AsDateTime <> DAtaVAzia() then
      FieldByName('DATA').AsDateTime := oMestre.oTable.FieldByName('FIM')
        .AsDateTime
    else
      FieldByName('DATA').AsDateTime := dtData1.date;

    FieldByName('SETOR').AsString := oMestre.oTable.FieldByName
      ('SETOR').AsString;

    { FieldByName('NUM_MOD').AsString := FieldByName
      ('NUM_MOD').AsString; }

    FieldByName('CODSER').AsString := oMestre.oTable.FieldByName
      ('CODSER').AsString;
    if trim(edDeposito.Text) <> '' then
    begin
      listadeposito := Descomprime(edDeposito.Text);
      if listadeposito.Count > -1 then
        FieldByName('DEPOSITO').AsString := listadeposito[0];
    end;

    FieldByName('TIPO').AsString := 'S';

    FieldByName('QUANT').AsFloat := 0;
    FieldByName('FALSOINC').AsFloat := 0;

    if CheckAI.Checked then
    begin

    end;

  end;

end;

procedure TFrmSaidaInsumosPonto.tblLocalMovEstCODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  // if (Sender as TStringField).DataSet.State in [dsBrowse] then
  Text := trim(EstoqueDesc((Sender as TStringField).Value));
end;

procedure TFrmSaidaInsumosPonto.tblLocalMovEstUNID_CODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  //

  Text := EstoqueUnid(oDetalhe.oTable.FieldByName('COD').AsString);

end;

procedure TFrmSaidaInsumosPonto.UpDown1Click(Sender: TObject;
  Button: TUDBtnType);
begin
  if (Button = btNext) then
    dtData1.date := dtData1.date + 7
  else
    dtData1.date := dtData1.date - 7;
  UltimoPonto := dtData1.date + (seAnos.Value * 7) - 1;
  sbConsulta.Enabled := true;
  lbPeriodo.Caption := DateToStr(dtData1.date) + ' a ' + DateToStr(UltimoPonto);
end;

procedure TFrmSaidaInsumosPonto.Valide_Periodo(Sender: TField);
begin
  begin
    with Sender as TDateTimeField do
    begin
      if (DataSet.State in [dsInsert, dsEdit]) and
        not((Value >= dtData1.date) and (Value <= UltimoPonto)) then
      begin
        raise EInvalidOp.CreateFmt('Data Fora do Periodo Selecionado', []);
      end;
    end;

  end;

end;

procedure TFrmSaidaInsumosPonto.PopupMenu1Popup(Sender: TObject);
var
  tcod: string;
  tdep, filtro: string;
begin
  if (DBCBItemsMat.ItemIndex < 0) then
  begin
    tcod := DBDetalhe.DataSource.DataSet.FieldByName('COD').AsString;
  end
  else
    tcod := TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.ItemIndex]).tDoc;
  tdep := DBDetalhe.DataSource.DataSet.FieldByName('DEPOSITO').AsString;
  filtro := '(DEPOSITO = ' + QuotedStr(tdep) + ') ' + ' AND ' + '(COD = ' +
    QuotedStr(tcod) + ') ';
  AdoSaldoDeposito.Filter := filtro;
  try
    AdoSaldoDeposito.Filtered := true;
    if AdoSaldoDeposito.RecordCount > 0 then
      ShowMessage('Quant: ' +
        trim(floattostrf(AdoSaldoDeposito.FieldByName('TotQuant').AsFloat,
        ffNumber, 12, 4)) + ' ' + LowerCase(AdoSaldoDeposito.FieldByName('Unid')
        .AsString));
  finally
    AdoSaldoDeposito.Filtered := false;
  end;

end;

procedure TFrmSaidaInsumosPonto.Valide_Valor(Sender: TField);
var
  tcod, tdeposito: string;
  i: Integer;
  tvalor, tvalorant: double;
  filtro: string;
  ovar: variant;
  str: string;
  quant_ant: double;

begin
  if ckSdoQuant.Checked then
    exit;

  if not((Sender as TField).DataSet.State in [dsInsert, dsEdit]) then
    exit;

  with Sender as TField do
  begin
    tdeposito := (DataSet as TAdoDataSet).FieldByName('DEPOSITO').AsString;
    tcod := (DataSet as TAdoDataSet).FieldByName('COD').AsString;
    if DataSet.State in [dsEdit] then
    begin
      quant_ant := adoDetalheAnterior.FieldByName('QUANT').AsFloat;
      if (tdeposito <> adoDetalheAnterior.FieldByName('DEPOSITO').AsString) or
        (tcod <> adoDetalheAnterior.FieldByName('COD').AsString) then
        quant_ant := 0;
    end
    else
      quant_ant := 0;

  end;
  str := 'SELECT movest.deposito, movest.cod ,' +
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
    ' FROM movest  where  ' + ' (deposito = ' + QuotedStr(tdeposito) + ') and '
    + ' (Cod = ' + QuotedStr(tcod) + ') and ' + ' movest.DATA >= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ') ' +
    ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
    UltimoPonto)) + ') ' + '  GROUP BY deposito, movest.cod ';

  adoValide := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoValide);

  with Sender as TBCDField do
  begin
    tvalor := Value;
  end;
  if (tvalor = 0) then
  begin
    exit;
  end;

  with Sender as TField do
  begin
    if adoValide.RecordCount > 0 then
    begin
      if (tvalor > (adoValide.FieldByName('TOTQUANT').AsFloat + quant_ant)) then
      begin
        // (Sender as Field).EditText := floattostr(ptround(quant_ant, 4));
        raise EInvalidOp.CreateFmt('Saldo Insuficiente:', []);
        { if not(MessageDlg('Saldo Insuficiente:' +
          floattostr(ptround(adoValide.FieldByName('TOTQUANT').AsFloat, 4)) +
          'Confirma assim mesmo?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes)
          then
          begin

          Abort;

          end; }

        // (Sender as TBCDField).value := quant_ant;
        // end;
      end;
    end
    else
    begin
      Abort;
      raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito', []);
    end;
  end;

end;

function TFrmSaidaInsumosPonto.ValideQuant(Sender: TField): Boolean;

// var
// e :ERangeError;
// begin

// if ValideQuant(Sender) <> true then
// begin
// e:=ERangeError.Create('');
// raise e;
// end;
var
  tcod, tdeposito: string;
  i: Integer;
  tvalor, tvalorant: double;
  filtro: string;
  ovar: variant;
  str: string;
  quant_ant: double;

begin
  result := false;
  with Sender as TField do
  begin
    tdeposito := (DataSet as TAdoDataSet).FieldByName('DEPOSITO').AsString;
    tcod := (DataSet as TAdoDataSet).FieldByName('COD').AsString;
    if (DataSet.State in [dsEdit]) and (adoDetalheAnterior.RecordCount > 0) then
    begin
      quant_ant := adoDetalheAnterior.FieldByName('QUANT').AsFloat;
      if (tdeposito <> adoDetalheAnterior.FieldByName('DEPOSITO').AsString) or
        (tcod <> adoDetalheAnterior.FieldByName('COD').AsString) then
        quant_ant := 0;
    end
    else
      quant_ant := 0;

  end;
  str := 'SELECT movest.deposito, movest.cod ,' +
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
    ' FROM movest  where  ' + ' (deposito = ' + QuotedStr(tdeposito) + ') and '
    + ' (Cod = ' + QuotedStr(tcod) + ') and ' + ' movest.DATA >= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ') ' +
    ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
    UltimoPonto)) + ') ' + '  GROUP BY deposito, movest.cod ';

  adoValide := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoValide);

  with Sender as TBCDField do
  begin
    tvalor := Value;
  end;
  if (tvalor = 0) then
  begin
    exit;
  end;
  with Sender as TField do
  begin
    if adoValide.RecordCount > 0 then
    begin
      if (tvalor > (adoValide.FieldByName('TOTQUANT').AsFloat + quant_ant)) then
      begin
        { if not(MessageDlg('Saldo Insuficiente:' +
          floattostr(ptround(adoValide.FieldByName('TOTQUANT').AsFloat, 3)) +
          'Confirma assim mesmo?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes)
          then
          begin
          result := false; // ERangeError.CreateFmt('Saldo Insuficiente:' +
          end
          else
          result := true; }
        result := false;
      end
      else
        result := true;
    end
    else
    begin
      ShowMessage('Não Existe Saldo neste Deposito');
    end;
    // raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito', []);

  end;

end;

procedure TFrmSaidaInsumosPonto.DataSetCancel1Execute(Sender: TObject);
begin
  //
  dsdados.DataSet.Cancel;
end;

procedure TFrmSaidaInsumosPonto.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin

    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    begin
      (Sender as TAction).Enabled := false

    end
    else
      (Sender as TAction).Enabled := dsdados.DataSet.Active and
        dsdados.DataSet.CanModify and (dsdados.DataSet.State in dsEditModes);

  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.DataSetDelete1Execute(Sender: TObject);
begin
  //
  dsdados.DataSet.Delete;
end;

procedure TFrmSaidaInsumosPonto.DataSetDelete1Update(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin
    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
      (Sender as TAction).Enabled := false
    else
    begin
      (Sender as TAction).Enabled :=
        not(dsdados.DataSet.Bof and dsdados.DataSet.eof) and
        not(dsdados.DataSet.State in [dsEdit, dsInsert]);
    end;
  end

  else

    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.DataSetEdit1Execute(Sender: TObject);
var
  Index: Integer;
begin
  if (EditeDados <> nil) and (dsdados <> nil) and
    (uppercase(dsdados.DataSet.Name) = 'MOVEST') then // pecando por excesso
  begin

    EditeDados.Edite;
    dsdados.Edit;
    Filtro_dados(dsdados.DataSet);
  end;

end;

procedure TFrmSaidaInsumosPonto.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin

    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    begin
      (Sender as TAction).Enabled := false

    end
    else
      (Sender as TAction).Enabled := dsdados.DataSet.Active and
        dsdados.DataSet.CanModify and
        not(dsdados.DataSet.State in [dsEdit, dsInsert])
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.DataSetInsert1Execute(Sender: TObject);
begin
  if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    IncluaNovosModeloServ
  else
  begin
    if EditeDados <> nil then
    begin
      // EditeDetalhe.OEdite[2, 0].TabStop := true;
      // EditeDetalhe.OEdite[2, 1].TabStop := true;
      EditeDados.Inserte;
      dsdados.DataSet.Insert;

    end;

  end;
end;

procedure TFrmSaidaInsumosPonto.DataSetInsert1Update(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin
    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    begin
      // if seAnos.Value = 1 then
      (Sender as TAction).Enabled := true;
      // else
      // (Sender as TAction).Enabled := false;
    end
    else
      (Sender as TAction).Enabled := false;
  end
  else
    (Sender as TAction).Enabled := false;
end;

procedure TFrmSaidaInsumosPonto.DataSetDupExecute(Sender: TObject);
var
  tgleba, tquadra, tnum: string;
  tdata: Tdate;
begin
  //
  if (dsdados.DataSet.RecordCount > 0) then
  begin
    tgleba := dsdados.DataSet.FieldByName('GLEBA').AsString;
    tquadra := dsdados.DataSet.FieldByName('QUADRA').AsString;
    tdata := dsdados.DataSet.FieldByName('DATA').AsDateTime;
    tnum := dsdados.DataSet.FieldByName('NUM_MOD').AsString;

    // EditeDados.Inserte;

    dsdados.DataSet.BeforePost := nil;
    dsdados.DataSet.AfterPost := nil;
    dsdados.DataSet.Insert;

    dsdados.DataSet.FieldByName('GLEBA').AsString := tgleba;
    dsdados.DataSet.FieldByName('QUADRA').AsString := tquadra;
    dsdados.DataSet.FieldByName('DATA').AsDateTime := tdata;
    dsdados.DataSet.FieldByName('NUM_MOD').AsString := tnum;
    dsdados.DataSet.POst;
    dsdados.DataSet.BeforePost := tblEstMOvBeforePost;
    dsdados.DataSet.AfterPost := tblEstMOvAfterPost;

  end;

end;

procedure TFrmSaidaInsumosPonto.DataSetDupUpdate(Sender: TObject);
begin
  if (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin
    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
      (Sender as TAction).Enabled := false
    else
    begin
      (Sender as TAction).Enabled := dsdados.DataSet.Active and
        dsdados.DataSet.CanModify and
        not(dsdados.DataSet.State in [dsEdit, dsInsert]) and
        (dsdados.DataSet.RecordCount > 0);
    end;
  end

  else

    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.controlaConfiguracaoUpdate(Sender: TObject);
begin
  //

  { if (dsdados <> nil) and (dsdados.DataSet <> nil) then
    begin
    if (uppercase(dsdados.DataSet.Name) <> 'TABMESTRE') and
    (dsdados.DataSet.State in [dsEdit, dsInsert]) then
    pnConfig.Enabled := false
    else
    pnConfig.Enabled := true;
    end
    else
    pnConfig.Enabled := true;
  }
end;

procedure TFrmSaidaInsumosPonto.DataSetPost1Execute(Sender: TObject);
begin
  if dsdados.DataSet.State in [dsInsert, dsEdit] then
    try
      dsdados.DataSet.POst;
    except
      dsdados.DataSet.Cancel;
    end
  else
    dsdados.DataSet.Cancel;

end;

procedure TFrmSaidaInsumosPonto.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
  begin

    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    begin
      (Sender as TAction).Enabled := false

    end
    else
      (Sender as TAction).Enabled := dsdados.DataSet.Active and
        dsdados.DataSet.CanModify and (dsdados.DataSet.State in dsEditModes);

  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.acRelatorioSaidaExecute(Sender: TObject);
begin
  //
  RelatorioControleSaida();
end;

procedure TFrmSaidaInsumosPonto.acRelatorioSaidaUpdate(Sender: TObject);
begin
  { if (EditeDados <> nil) and (dsdados <> nil) and (dsdados.DataSet <> nil) then
    begin

    if uppercase(dsdados.DataSet.Name) = 'TABMESTRE' then
    begin
    (Sender as TAction).Enabled := false

    end
    else
    (Sender as TAction).Enabled := dsdados.DataSet.Active and
    dsdados.DataSet.CanModify and (dsdados.DataSet.State in dsEditModes);

    end
    else
    (Sender as TAction).Enabled := false; }
  if (oDetalhe <> nil) and (oDetalhe.oTable <> nil) and
    (oDetalhe.oTable.RecordCount > 0) then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TFrmSaidaInsumosPonto.DBCBGlebasChange(Sender: TObject);
var
  tgleba: string;
begin
  DBCBQuadras.Items.Clear;
  DBCBQuadras.Text := '';
  tgleba := (Sender as TDBComboBox).DataField;
  tgleba := (Sender as TDBComboBox).DataSource.DataSet.FieldByName
    ('GLEBA').AsString;
  { adoModServGleQua.First;
    while (not adoModServGleQua.eof) do
    begin
    if (tgleba = (Sender as TDBComboBox).DataSource.DataSet.FieldByName('GLEBA')
    .AsString) then
    DBCBQuadras.Items.Add(adoModServGleQua.FieldByName('QUADRA').AsString);
    adoModServGleQua.Next;
    end;
    if DBCBQuadras.Items.Count > 0 then
    begin
    DBCBQuadras.ItemIndex := 0;
    end;
  }
end;

const
  TAM_GLEBA = 4;

procedure TFrmSaidaInsumosPonto.DBCBQuadrasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if DBCBGlebas.ItemIndex = -1 then
    exit;

  { adoModServGleQua.First;
    DBCBQuadras.Clear;
    while not adoModServGleQua.eof do
    begin
    if (adoModServGleQua.FieldByName('GLEBA').AsString = DBCBGlebas.Text) then
    DBCBQuadras.Items.Add(adoModServGleQua.FieldByName('QUADRA').AsString);
    adoModServGleQua.Next;
    end;
    if DBCBQuadras.Items.Count > 0 then
    DBCBQuadras.ItemIndex := 0;
  }
end;

procedure TFrmSaidaInsumosPonto.DBNavigator1Click(Sender: TObject;
  Button: TNavigateBtn);
begin
  { if oDetalhe.oTable.State in [dsBrowse] then
    begin
    if Button = TNavigateBtn.nbNext then
    oMestre.oTable.Next
    else if Button = TNavigateBtn.nbPrior then
    oMestre.oTable.Prior;

    end; }
end;

procedure TFrmSaidaInsumosPonto.DisplaySaldoItem(DataSet: TDataSet;
  tcod: string);
var
  filtro: string;
begin
  // EditeDetalhe.OEdite[3, 0].Enabled := false;
  // EditeDetalhe.OEdite[0, 0].Enabled := false;
  // EditeDetalhe.OEdite[0, 1].Enabled := false;

  if (EditeDetalhe = nil) or ((EditeDetalhe.Count < 4)) or
    (EditeDetalhe.OEdite[4, 0] = nil) then
    exit;

  if tcod = '' then
  begin
    (EditeDetalhe.OEdite[4, 0] as TEdit).Text := 'vazio';
    exit;
  end;
  if DataSet = nil then
    exit;

  if DataSet.RecordCount > 0 then
  begin

    filtro := '(DEPOSITO = ' + QuotedStr(DataSet.FieldByName('DEPOSITO')
      .AsString) + ') ' + 'AND (COD = ' + QuotedStr(tcod) + ') ';
    AdoSaldoDeposito.Filter := filtro;
    AdoSaldoDeposito.Filtered := true;
    if AdoSaldoDeposito.RecordCount > 0 then
    begin
      (EditeDetalhe.OEdite[4, 0] as TEdit).Text :=
        trim(floattostrf(AdoSaldoDeposito.FieldByName('TotQuant').AsFloat,
        ffNumber, 12, 4)) + ' ' + LowerCase(AdoSaldoDeposito.FieldByName('Unid')
        .AsString);
      // EditeDetalhe.OEdite[3,0].Enabled := false;
    end
    else
      (EditeDetalhe.OEdite[4, 0] as TEdit).Text := '0.0000';

    AdoSaldoDeposito.Filtered := false;
  end
  else
  begin
    (EditeDetalhe.OEdite[4, 0] as TEdit).Text := '0.0000';

  end;
  // (EditeDetalhe.OEdite[3, 0] as TEdit).enabled := false;
  // (EditeDetalhe.OEdite[3, 0] as TEdit).Refresh;
end;

procedure TFrmSaidaInsumosPonto.Filtro_dados(DataSet: TDataSet);
var
  Index: Integer;
  filtro: string;
  focus: Boolean;
begin
  if EditeDetalhe = nil then
    exit;
  focus := EditeDetalhe.focused;

  { if DataSet.RecordCount > 0 then
    DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString)
    else
    DisplaySaldoItem(DataSet, '');
  }
  if focus then
  begin
    DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString);

    if DataSet.RecordCount > 0 then
    begin

      Preencha_DBCBMAteriais(DataSet.FieldByName('DEPOSITO').AsString);

      index := IndexMateriais(DBCBItemsMat, DataSet.FieldByName('COD')
        .AsString);
      if index <> -1 then
      begin
        DBCBItemsMat.Text := DBCBItemsMat.Items[index];
        DBCBItemsMat.ItemIndex := index;
      end
      else
        DBCBItemsMat.ItemIndex := index;
    end
    else
    begin
      DBCBItemsMat.Clear;
    end;

  end;
end;

// recompoe o dbcombobox que depende do outro dbcombobox

procedure TFrmSaidaInsumosPonto.acRelatorioExecute(Sender: TObject);
// var

var
  i: Integer;
  listadeposito: TStrings;
  // oFrmRelDeposito :TFrmRelDeposito;
begin

 
  try
    LockWindowUpdate(Handle);
    ofrmRelDeposito := TFrmRelDeposito.Create(Application);
    ofrmRelDeposito.FormStyle := fsNormal;
    ofrmRelDeposito.Visible := false;

    ofrmRelDeposito.Position := PoDesigned;
    ofrmRelDeposito.Top := self.Top + (self.Height div 3);
    ofrmRelDeposito.Left := self.Left + (self.width div 4);
    listadeposito := Descomprime(edDeposito.Text);
    ofrmRelDeposito.dtData1.date := dtData1.date;
    ofrmRelDeposito.dtData2.date := UltimoPonto;
    if listadeposito.Count > 0 then
    begin
      i := ofrmRelDeposito.cbDeposito.Items.IndexOf
        (DepositoDesc(listadeposito[0]));
      if i > -1 then
        ofrmRelDeposito.cbDeposito.ItemIndex := i
      else
        ofrmRelDeposito.cbDeposito.Text := trim(DepositoDesc(listadeposito[0]));

    end;
    ofrmRelDeposito.sbBotaoOk.Click;
  finally
    LockWindowUpdate(0);
  end;

  ofrmRelDeposito.ShowModal;

end;

procedure TFrmSaidaInsumosPonto.AfterCancel(DataSet: TDataSet);
var
  Index: Integer;
begin
  if adoDetalheAnterior.RecordCount > 0 then
  begin
    Preencha_DBCBMAteriais(DataSet.FieldByName('DEPOSITO').AsString);

    index := IndexMateriais(DBCBItemsMat, DataSet.FieldByName('COD').AsString);
    if index <> -1 then
    begin
      DBCBItemsMat.Text := DBCBItemsMat.Items[index];
      DBCBItemsMat.ItemIndex := index;
    end;
  end;
  DisplaySaldoItem(DataSet, DataSet.FieldByName('COD').AsString);
end;

procedure TFrmSaidaInsumosPonto.BeforeEdit(DataSet: TDataSet);
var
  tfieldfoco: string;
  Index: Integer;
  i: Integer;
begin

  if adoDetalheAnterior.RecordCount > 0 then
    adoDetalheAnterior.Delete;
  adoDetalheAnterior.Insert;
  for i := 0 to adoDetalheVirtual.FieldCount - 1 do
  begin
    if (adoDetalheAnterior.FieldDefs.IndexOf(adoDetalheVirtual.Fields[i]
      .DisplayName) < 0) then
      continue;
    if (adoDetalheVirtual.FieldDefs[i].DataType = ftBCD) then
    begin
      adoDetalheAnterior.FieldByName(adoDetalheVirtual.Fields[i].DisplayName)
        .AsFloat := adoDetalheVirtual.Fields[i].AsFloat;
    end
    else
      adoDetalheAnterior.FieldByName(adoDetalheVirtual.Fields[i].DisplayName)
        .Value := adoDetalheVirtual.Fields[i].Value;
  end;
  adoDetalheAnterior.POst;
  if (EditeDetalhe = nil) then
    exit;

end;

procedure TFrmSaidaInsumosPonto.BeforeInsert(DataSet: TDataSet);
begin

  if (EditeDetalhe = nil) then
    exit;
  if adoDetalheAnterior.RecordCount > 0 then
    adoDetalheAnterior.Delete;
end;

procedure TFrmSaidaInsumosPonto.CBSetoresChange(Sender: TObject);
begin
  sbConsulta.Enabled := true;
end;

procedure TFrmSaidaInsumosPonto.cbSetorExclusiveClick(Sender: TObject);
var
  str: string;
begin
  if (adoGeralCodNumMovest = nil) then
    exit;
  if (dmadoFinan.ApiDBF = 1) then
  begin
     if cbSetorExclusive.Checked and (trim(setor) <> '') then
      str := 'SELECT     distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    else
      str := 'SELECT     distinct  codser ,servic.DESC as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';
  end
  else
  begin
    if cbSetorExclusive.Checked and (trim(setor) <> '') then
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' + ' (setor = ' +
        QuotedStr(setor) + ') and ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser'

    else
      str := 'SELECT     distinct  codser ,servic.DESCRI as serv ' +
        ' FROM            movest,servic ' + ' WHERE  ' +
        ' (servic.Cod = codser)  and (movest.tipo = ''S'')' +
        ' and (movest.tipo2 <> ''T'')' + ' order by codser';
  end;
  adoGeralCodNumMovest := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adoGeralCodNumMovest);

end;

procedure TFrmSaidaInsumosPonto.CheckListSugereClickCheck(Sender: TObject);
var
  i: Integer;
  checado: Boolean;
begin
  checado := false;
  // CheckListSugere.State
  // if (Sender as TCheckListBox).Items.
  for i := 0 to (Sender as TCheckListBox).Items.Count - 1 do
  begin
    if (Sender as TCheckListBox).State[i] = tCheckBoxState.cbChecked then
    begin
      checado := true;
      break;
    end;

  end;
  sbGraveSugesta.Enabled := checado;

end;

procedure TFrmSaidaInsumosPonto.CheckListSugereDrawItem(Control: TWinControl;
  Index: Integer; Rect: TRect; State: TOwnerDrawState);
var
  tnumero, tunid: string;
  osugere: TSugere;
  pixels: Integer;
  quant: double;
  filtro: string;
begin
  (Control as TCheckListBox).Canvas.FillRect(Rect);
  if Index >= 0 then
  begin
    osugere := TSugere((Control as TCheckListBox).Items.Objects[index]);
    filtro := '(DEPOSITO = ' + QuotedStr(osugere.deposito) + ') ' + ' AND ' +
      '(COD = ' + QuotedStr(osugere.cod) + ') ';
    AdoSaldoDeposito.Filter := filtro;
    try
      AdoSaldoDeposito.Filtered := true;
      if AdoSaldoDeposito.RecordCount > 0 then
        quant := AdoSaldoDeposito.FieldByName('TotQuant').AsFloat;
      tunid := AdoSaldoDeposito.FieldByName('Unid').AsString;
    finally
      AdoSaldoDeposito.Filtered := false;
    end;

    tnumero := trim(floattostrf(quant, ffNumber, 11, 4));

    // pixels := (Control as TCheckListBox).Canvas.TextWidth(tnumero);
    while (Control as TCheckListBox).Canvas.TextWidth(tnumero) <
      (oPointCheck.X * 11) do
    begin
      tnumero := ' ' + tnumero;
    end;

    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 1, Rect.Top + 1,
      osugere.desc);
    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 25 * oPointCheck.X,
      Rect.Top + 1, ' Dep:' + osugere.deposito);
    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 32 * oPointCheck.X,
      Rect.Top + 1, tnumero + ' ' + LowerCase(tunid));

  end;

end;

procedure TFrmSaidaInsumosPonto.COD_SERVICOGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  if ((Sender as TField).IsNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := ServicoDesc((Sender as TField).Value);
end;

procedure TFrmSaidaInsumosPonto.MODELOGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if ((Sender as TField).IsNull) or ((Sender as TField).AsString = '') then
    Text := ''
  else
    Text := ModeloDesc((Sender as TField).Value);
end;

procedure TFrmSaidaInsumosPonto.tblMovEstCodSetText(Sender: TField;
  const Text: String);
var
  tcod: string;
begin
  if DBCBItemsMat.Items.IndexOf(trim(Text)) <> -1 then
    (Sender as TStringField).Value :=
      TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.Items.IndexOf(Text)]).tDoc
  else
  begin
    if (DBCBItemsMat.ItemIndex <> -1) then
    begin
      tcod := TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.ItemIndex]).tDoc;
      (Sender as TStringField).Value := tcod;

    end
    else
      (Sender as TStringField).Value := Text;
  end;
end;

procedure TFrmSaidaInsumosPonto.tblMovEstDepositoSetText(Sender: TField;
  const Text: String);
begin

  if DBCBDeposito.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).Value :=
      TObjDoc(DBCBDeposito.Items.Objects[DBCBDeposito.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).Value := Text;

end;

procedure TFrmSaidaInsumosPonto.DBCBDepositoChange(Sender: TObject);
begin
  DBCBItemsMat.Clear;
  DisplaySaldoItem(oDetalhe.oTable, '');

end;

procedure TFrmSaidaInsumosPonto.DBCBItemsMatEnter(Sender: TObject);
begin

  if (Sender as TDBComboBox).Items.Count > 0 then
    exit;

  if (Sender as TDBComboBox).DataSource = nil then
    exit;
  if trim((Sender as TDBComboBox).DataSource.DataSet.FieldByName('DEPOSITO')
    .AsString) = '' then
    exit;

  Preencha_DBCBMAteriais((Sender as TDBComboBox).DataSource.DataSet.FieldByName
    ('DEPOSITO').AsString);

end;

procedure TFrmSaidaInsumosPonto.Preencha_DBCBMAteriais(deposito: string);
var
  objguarde: TObjDoc;

begin
  //

  with AdoSaldoDeposito do
  begin
    Filtered := false;
    Filter := '(DEPOSITO = ' + QuotedStr(deposito) + ') '; // +
    // ' AND (TOTQUANT <> 0) ';
    Filtered := true;
    Sort := 'DESCRICAO';
    First;
    DBCBItemsMat.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := FieldByName('COD').AsString;
      objguarde.tprod := '[' + trim(floattostrf(FieldByName('TOTQUANT').AsFloat,
        ffNumber, 12, 4)) + ']'; // +'('+fieldbyName('UNID').asString+')';
      DBCBItemsMat.Items.AddObject(trim(FieldByName('DESCRICAO').AsString),
        objguarde);
      Next;
    end;
    Filtered := false;
  end;

end;

function IndexMateriais(const dbcbMateriais: TDBComboBox;
  codigo: String): Integer;
var
  i: Integer;
begin
  result := -1;
  for i := 0 to dbcbMateriais.Items.Count - 1 do
  begin
    if TObjDoc(dbcbMateriais.Items.Objects[i]).tDoc = codigo then
    begin
      result := i;
      break;
    end;
  end;
end;





procedure TFrmSaidaInsumosPonto.DBCBItemsMatChange(Sender: TObject);
var
  tcod: string;
begin
  tcod := '';
  if (DBCBItemsMat.ItemIndex <> -1) then
  begin
    tcod := TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.ItemIndex]).tDoc;
  end;
  DisplaySaldoItem(oDetalhe.oTable, tcod);
end;

procedure TFrmSaidaInsumosPonto.RelatorioControleSaida;
{  function PonhaSdoInsumos(movimento: TAdoDataSet): TAdoDataSet;
  var
    QrSaldo, qrEntradas, qrSaidasForaSetor, QrSaidasPorTRansf: TAdoDataSet;
    str, tcod: string;
    tdeposito: string;
    inicio, fim: TdateTime;
    saldo: double;
    i: Integer;
  begin
    result := TAdoDataSet.Create(self);
    result.Clone(movimento);
    result.Recordset := nil;
    result.CreateDataSet;

    if movimento.RecordCount = 0 then
      exit;
    QrSaldo := TAdoDataSet.Create(nil);
    qrEntradas := TAdoDataSet.Create(nil);
    qrSaidasForaSetor := TAdoDataSet.Create(nil);
    QrSaidasPorTRansf := TAdoDataSet.Create(nil);
    try
      movimento.Sort := 'DATA';
      movimento.First;
      inicio := movimento.FieldByName('DATA').AsDateTime;
      movimento.Last;
      fim := movimento.FieldByName('DATA').AsDateTime;
      // saldo antes do inicio do mavimento
      str := 'SELECT movest.deposito, movest.cod ,alltrim(cadestsc) as descricao, cadest.unid,'
        + ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
        ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
        ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
        dataref)) + ') ' + ' AND movest.DATA < CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
        '  GROUP BY deposito, movest.cod,cadestsc,cadest.unid  ORDER BY deposito, movest.cod ';

      QrSaldo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrSaldo);

      str := 'SELECT SETOR,TIPO2,DATA, movest.deposito, movest.cod ,' +
        ' movest.quant ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
        ' AND movest.DATA <= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', fim)) + ') ' +
        ' and (TIPO = ''E'') ' + ' ORDER BY DATA';

      qrEntradas := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrEntradas);

      str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,DATA, movest.deposito, movest.cod ,'
        + ' movest.quant ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
        ' AND movest.DATA <= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', fim)) + ') ' +
        ' and (TIPO = ''S'') AND (SETOR <> ' + QuotedStr(setor) + ')' +
        ' ORDER BY DATA';

      qrSaidasForaSetor := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        qrSaidasForaSetor);

      str := 'SELECT SETOR,GLEBA,QUADRA,NUM_MOD,CODSER,DATA, movest.deposito, movest.cod ,'
        + ' movest.quant ' + ' FROM movest  where  ' + ' movest.DATA >= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', inicio)) + ') ' +
        ' AND movest.DATA <= CTOD(' +
        QuotedStr(FormatDateTime('mm/dd/yyyy', fim)) + ') ' +
        ' and (TIPO = ''S'') AND (SETOR = ' + QuotedStr(setor) + ')' +
        ' and (TIPO2 = ''T'') ' + ' ORDER BY DATA';

      QrSaidasPorTRansf := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        QrSaidasPorTRansf);

      movimento.Filtered := false;
      movimento.Sort := 'COD,DEPOSITO,DATA';
      movimento.First;
      while not movimento.eof do
      begin
        tcod := movimento.FieldByName('COD').AsString;
        tdeposito := movimento.FieldByName('DEPOSITO').AsString;
        saldo := 0;
        QrSaldo.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
          '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
        QrSaldo.Filtered := true;
        if QrSaldo.RecordCount > 0 then
          saldo := QrSaldo.FieldByName('TOTQUANT').AsFloat;

        qrEntradas.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
          '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
        qrEntradas.Filtered := true;
        qrEntradas.Sort := 'DATA';

        qrSaidasForaSetor.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
          '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
        qrSaidasForaSetor.Filtered := true;
        qrSaidasForaSetor.Sort := 'DATA';

        QrSaidasPorTRansf.Filter := '(COD = ' + QuotedStr(tcod) + ') and ' +
          '(DEPOSITO = ' + QuotedStr(tdeposito) + ')';
        QrSaidasPorTRansf.Filtered := true;
        QrSaidasPorTRansf.Sort := 'DATA';

        while (not movimento.eof) and
          (tcod + tdeposito = movimento.FieldByName('COD').AsString +
          movimento.FieldByName('DEPOSITO').AsString) do
        begin
          if (qrEntradas.RecordCount > 0) then
            if (not qrEntradas.eof) then
              if (qrEntradas.FieldByName('DATA').AsDateTime <=
                movimento.FieldByName('DATA').AsDateTime) then
              begin
                saldo := saldo + qrEntradas.FieldByName('QUANT').AsFloat;
                result.Insert;
                result.FieldByName('DATA').AsDateTime :=
                  qrEntradas.FieldByName('DATA').AsDateTime;
                result.FieldByName('DEPOSITO').AsString := tdeposito;
                result.FieldByName('COD').AsString := tcod;
                result.FieldByName('QUANT').AsFloat :=
                  qrEntradas.FieldByName('QUANT').AsFloat;
                result.FieldByName('SETOR').AsString :=
                  qrEntradas.FieldByName('SETOR').AsString;
                result.FieldByName('FALSOINC').AsInteger := 3;
                result.FieldByName('SDOQUANT').AsFloat := saldo;
                result.FieldByName('DESC_MAT').AsString :=
                  trim(QrSaldo.FieldByName('DESCRICAO').AsString);
                // +'(TRANSF)'

                result.FieldByName('UNID_MAT').AsString :=
                  QrSaldo.FieldByName('UNID').AsString;
                if qrEntradas.FieldByName('TIPO2').AsString = 'T' then
                  result.FieldByName('OBS').AsString := '(E)TRANSF'
                else
                  result.FieldByName('OBS').AsString := 'COMPRA';

                result.POst;
                qrEntradas.Next;
                continue;
              end;

          if (qrSaidasForaSetor.RecordCount > 0) then
            if (not qrSaidasForaSetor.eof) then
              if (qrSaidasForaSetor.FieldByName('DATA').AsDateTime <=
                movimento.FieldByName('DATA').AsDateTime) then
              begin
                saldo := saldo - qrSaidasForaSetor.FieldByName('QUANT').AsFloat;
                result.Insert;
                result.FieldByName('DATA').AsDateTime :=
                  qrSaidasForaSetor.FieldByName('DATA').AsDateTime;
                result.FieldByName('DEPOSITO').AsString := tdeposito;
                result.FieldByName('COD').AsString := tcod;
                result.FieldByName('QUANT').AsFloat :=
                  qrSaidasForaSetor.FieldByName('QUANT').AsFloat;
                result.FieldByName('SETOR').AsString :=
                  qrSaidasForaSetor.FieldByName('SETOR').AsString;
                result.FieldByName('GLEBA').AsString :=
                  qrSaidasForaSetor.FieldByName('GLEBA').AsString;
                result.FieldByName('QUADRA').AsString :=
                  qrSaidasForaSetor.FieldByName('QUADRA').AsString;
                result.FieldByName('NUM_MOD').AsString :=
                  qrSaidasForaSetor.FieldByName('NUM_MOD').AsString;
                result.FieldByName('CODSER').AsString :=
                  qrSaidasForaSetor.FieldByName('CODSER').AsString;
                result.FieldByName('FALSOINC').AsInteger := 2;
                result.FieldByName('SDOQUANT').AsFloat := saldo;
                result.FieldByName('DESC_MAT').AsString :=
                  QrSaldo.FieldByName('DESCRICAO').AsString;
                result.FieldByName('UNID_MAT').AsString :=
                  QrSaldo.FieldByName('UNID').AsString;
                result.POst;
                qrSaidasForaSetor.Next;
                continue;
              end;

          if (QrSaidasPorTRansf.RecordCount > 0) then
            if (not QrSaidasPorTRansf.eof) then
              if (QrSaidasPorTRansf.FieldByName('DATA').AsDateTime <=
                movimento.FieldByName('DATA').AsDateTime) then
              begin
                saldo := saldo - QrSaidasPorTRansf.FieldByName('QUANT').AsFloat;
                result.Insert;
                result.FieldByName('DATA').AsDateTime :=
                  QrSaidasPorTRansf.FieldByName('DATA').AsDateTime;
                result.FieldByName('DEPOSITO').AsString := tdeposito;
                result.FieldByName('COD').AsString := tcod;
                result.FieldByName('QUANT').AsFloat :=
                  QrSaidasPorTRansf.FieldByName('QUANT').AsFloat;
                result.FieldByName('SETOR').AsString :=
                  QrSaidasPorTRansf.FieldByName('SETOR').AsString;
                result.FieldByName('FALSOINC').AsInteger := 5;
                result.FieldByName('SDOQUANT').AsFloat := saldo;
                result.FieldByName('DESC_MAT').AsString :=
                  QrSaldo.FieldByName('DESCRICAO').AsString;
                result.FieldByName('UNID_MAT').AsString :=
                  QrSaldo.FieldByName('UNID').AsString;
                result.FieldByName('OBS').AsString := '(S)TRANSF';
                result.POst;
                QrSaidasPorTRansf.Next;
                continue;
              end;

          saldo := saldo - movimento.FieldByName('QUANT').AsFloat;

          result.Insert;
          for i := 0 to movimento.FieldDefs.Count - 1 do
          begin
            if result.FindField(movimento.FieldDefs[i].Name) <> nil then
              result.FieldByName(movimento.FieldDefs[i].Name).Value :=
                movimento.FieldByName(movimento.FieldDefs[i].Name).Value;
          end;

          result.FieldByName('SDOQUANT').AsFloat := saldo;
          result.FieldByName('DESC_MAT').AsString :=
            QrSaldo.FieldByName('DESCRICAO').AsString;
          result.FieldByName('UNID_MAT').AsString :=
            QrSaldo.FieldByName('UNID').AsString;

          result.POst;

          // movimento.Edit;
          // movimento.POst;
          movimento.Next;
        end;
      end;

    finally
      QrSaldo.Destroy;
      qrEntradas.Destroy;
      qrSaidasForaSetor.Destroy;
    end;
  end;
 }
var
  i: Integer;
  oconfigDetalhe, oConfigMestre: Tconfigura_adoTable;
  oFiltroRel: TADOFiltroEspecial;
  ofrmRelSaidas: TFrmRelatorioGenerico_Excel;
  campo: TField;
  velhocursor : TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  oconfigDetalhe := Tconfigura_adoTable.Create;
  oconfigDetalhe.PegTable(oDetalhe.oTable, 'MOVEST');

  try
    // crie a tabela que servirá ao relatorio
    if (adoRelSaida <> nil) then
      adoRelSaida.Destroy;
    adoRelSaida := TAdoDataSet.Create(self);

    adoRelSaida.Clone(oDetalhe.oTable);
    adoRelSaida.Recordset := nil;
    adoRelSaida.Fields.Clear;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'SDOQUANT';
      DataType := ftBCD;
    end;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANTENT';
      DataType := ftBCD;
    end;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANTSAI';
      DataType := ftBCD;
    end;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'VALENT';
      DataType := ftBCD;
    end;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'VALSAI';
      DataType := ftBCD;
    end;
    {with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'CMEUNIT'; //custo mediounit
      DataType := ftBCD;
    end;
     }
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC_MAT'; // cod material
      DataType := ftString;
      size := 30;
    end;
    with adoRelSaida.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID_MAT'; //
      DataType := ftString;
      size := 7;
    end;

    adoRelSaida.CreateDataSet;

    oDetalhe.oTable.Filtered := false;
    oDetalhe.oTable.First;
    while not oDetalhe.oTable.eof do
    begin
      adoRelSaida.Append;
      for i := 0 to oDetalhe.oTable.FieldDefs.Count - 1 do
      begin
        if adoRelSaida.FindField(oDetalhe.oTable.FieldDefs[i].Name) <> nil then
          adoRelSaida.FieldByName(oDetalhe.oTable.FieldDefs[i].Name).Value :=
            oDetalhe.oTable.FieldByName(oDetalhe.oTable.FieldDefs[i]
            .Name).Value;
      end;
      adoRelSaida.POst;
      oDetalhe.oTable.Next;
    end;
    // defina os saldos de estoque na data

    try

      oFiltroRel := TADOFiltroEspecial.Create(self);
      adoRelSaida.Sort := 'DATA';

      with oFiltroRel do
      begin
        oTable := adoRelSaida;

      end;

     { with adoRelSaida do
      begin
        with FieldByName('QUANT') as TBCDField do
          DisplayFormat := '####,##0.0000';

        with FieldByName('SDOQUANT') as TBCDField do
          DisplayFormat := '####,##0.0000';

      end; }

      try
        LockWindowUpdate(Handle);
        ofrmRelSaidas := TFrmRelatorioGenerico_Excel.Create(Application);
        ofrmRelSaidas.FormStyle := fsNormal;
        ofrmRelSaidas.Visible := false;

        ofrmRelSaidas.Position := PoDesigned;
        ofrmRelSaidas.Top := self.Top + (self.Height div 3);
        ofrmRelSaidas.Left := self.Left + (self.width div 4);

        ofrmRelSaidas.Caption := 'Relatorio Saida de Materiais';
        ofrmRelSaidas.setor := setor;
        ofrmRelSaidas.DataRef := DataRef;
        ofrmRelSaidas.adoCustoMedio := adoCustoMedio;

        oFiltroRel.oTable := ofrmRelSaidas.PonhaSdoInsumos(oFiltroRel.oTable);

        ofrmRelSaidas.dtData1.date := dtData1.date;
        ofrmRelSaidas.dtData2.date := UltimoPonto;
        ofrmRelSaidas.oFiltro := oFiltroRel;
        ofrmRelSaidas.titulo := ofrmRelSaidas.Caption;
        ofrmRelSaidas.oFiltro.DBGrid := ofrmRelSaidas.DBGrid1;
        ofrmRelSaidas.DataSource1.DataSet := ofrmRelSaidas.oFiltro.oTable;
        ofrmRelSaidas.oFiltro.DBGrid.DataSource := ofrmRelSaidas.DataSource1;
        adoRelSaida.First;
        ofrmRelSaidas.oFiltro.oTable.First;
        ofrmRelSaidas.MonteGrid(ofrmRelSaidas.oFiltro);
        ofrmRelSaidas.oFiltro.ConfigureDBGrid;
        if (ofrmRelSaidas.oFiltro.DBGrid.width > ofrmRelSaidas.ClientWidth) then
          ofrmRelSaidas.ClientWidth := ofrmRelSaidas.oFiltro.DBGrid.width + 10;

      finally
        LockWindowUpdate(0);
      end;
      Screen.Cursor := VelhoCursor;
      ofrmRelSaidas.ShowModal;

    finally
    end;

  finally
    oconfigDetalhe.DevolveTable(oDetalhe.oTable, 'MOVEST');
    // oconfigMestre.DevolveTable(oMestre.oTable,'VIRTUAL');

  end;
  Screen.Cursor := VelhoCursor;
end;

end.

{ procedure TFrmSaidaInsumosPonto.DBCBItemsMatDrawItem(Control: TWinControl;
  Index: Integer; Rect: TRect; State: TOwnerDrawState);
  var
  oRect: TRect;
  ocolor: Integer;
  begin
  // set the style to csOwnerDrawFixed"
  oRect := TRect.Create(Rect.Left - 2, Rect.Right + 2, Rect.Top - 2,
  Rect.Bottom + 2);
  // DBCBItemsMat.Canvas.FillRect(Rect);

  ocolor := DBCBItemsMat.Canvas.Font.Color;

  if TObjDoc(DBCBItemsMat.Items.Objects[Index]).tprod = '[0,000]' then
  DBCBItemsMat.Canvas.Font.Color := clRed
  else
  DBCBItemsMat.Canvas.Font.Color := clBlack;
  //
  // DBCBItemsMat.Canvas.TextOut(Rect.Left,Rect.Top,DBCBItemsMat.Items[Index]);
  if Index >= 0 then
  // if odComboBoxEdit in State then
  DBCBItemsMat.Canvas.TextOut(Rect.Left + 1, Rect.Top + 1,
  DBCBItemsMat.Items[Index]);
  // Visual state of the text in the edit control
  // else
  // DBCBItemsMat.Canvas.TextOut(Rect.Left + 2, Rect.Top,
  // DBCBItemsMat.Items[Index]); //

  DBCBItemsMat.Canvas.Font.Color := ocolor;
  {
  FCanvas.FillRect(Rect);
  if Index >= 0 then
  if odComboBoxEdit in State then
  FCanvas.TextOut(Rect.Left + 1, Rect.Top + 1, Items[Index]) //Visual state of the text in the edit control
  else
  FCanvas.TextOut(Rect.Left + 2, Rect.Top, Items[Index]); //Visual state of the text(items) in the deployed list
  end;


  end; }


