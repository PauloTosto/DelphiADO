unit fPlantio;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, ExtCtrls, Grids, DBGrids, Buttons, System.JSON,
  QuickRpt, QRCtrls, QRextra,
  StdCtrls, ComCtrls, ToolWin, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  // dmFinanc,
  ntableAdo, // funcoes,
  ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  System.Actions, class_acessoapi, System.ImageList;

type
  TfrmPlantio = class(TForm)
    DsAreas: TDataSource;
    Panel2: TPanel;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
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
    tbConsulta: TToolButton;
    ToolButton12: TToolButton;
    ToolButton14: TToolButton;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ImageList1: TImageList;
    Consulta: TDataSetInsert;
    Imprime: TDataSetInsert;
    Sair: TDataSetInsert;
    CbCultura: TComboBox;
    Label2: TLabel;
    lbQuadra: TLabel;
    cbQuadra: TComboBox;
    dsBaixas: TDataSource;
    dsDados: TDataSource;
    dsPlantio: TDataSource;
    PageControl1: TPageControl;
    tsPLantas: TTabSheet;
    tsIncluidas: TTabSheet;
    Panel1: TPanel;
    DBCBCavalo: TDBComboBox;
    DBCBVariedade: TDBComboBox;
    DBGPlantas: TDBGrid;
    sbTotPlantas: TStatusBar;
    pnEntrada: TPanel;
    DBGrid1: TDBGrid;
    sbTotArea: TStatusBar;
    PnBaixas: TPanel;
    DBGrid2: TDBGrid;
    sbTotBaixas: TStatusBar;
    DBNavigator1: TDBNavigator;
    PnEdite: TPanel;

    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);

    procedure cbSetoresChange(Sender: TObject);
    procedure cbCentroChange(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormCreate(Sender: TObject);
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
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);

    procedure ImprimeUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure cbQuadraChange(Sender: TObject);
    procedure cbQuadraEnter(Sender: TObject);
    procedure lbQuadraClick(Sender: TObject);
    procedure cbQuadraExit(Sender: TObject);
    procedure DBGrid1Enter(Sender: TObject);
    procedure DBGrid2Enter(Sender: TObject);
    procedure CbCulturaChange(Sender: TObject);
    // procedure tblPlantioEntradaCalcFields(DataSet: TDataSet);
    procedure ToolButton13Click(Sender: TObject);
    procedure DBGrid2Exit(Sender: TObject);
    procedure Label6Click(Sender: TObject);
    procedure Label5Click(Sender: TObject);
    procedure Label2Click(Sender: TObject);

{$IFNDEF QR}
    procedure DetalheAfterPrint(Sender: TQRCustomBand; BandPrinted: Boolean);
    procedure ImprimeExecute(Sender: TObject);
    procedure Panel1Enter(Sender: TObject);
    procedure cbSetoresExit(Sender: TObject);
    procedure DBNavigator1Click(Sender: TObject; Button: TNavigateBtn);
{$ENDIF}
  private
    { Private declarations }
    tblPlantioPesq: TAdoDataSet;
    mudou: Boolean;
    PLantio_Ent, PLantio_sai: TAdoDataSet;

    listaAnos: TStrings;

    bMarkPlantas_inc: TBytes;

    procedure FiltroPlantas();

    // procedure FiltroArea(tqua, tcultura: string);
    procedure FiltroBaixas(DataSet: TDataSet);
    procedure MonteGrids;
    procedure MonteEdits;

    // procedure COlocaTotalDetalhe;

    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Change_AtualTotal(Sender: TField);
    procedure tblAreaAfterCancel(DataSet: TDataSet);
    procedure tblAreaBeforeCancel(DataSet: TDataSet);

    // procedure tblAreaBeforeDelete(DataSet: TDataSet);

    procedure tblVariedadeGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure tblAnosGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure tblVariedadeSetText(Sender: TField; const Text: String);
    procedure PreencheVariedade(tcultura: string);
    procedure tblcavaloGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblcavaloSetText(Sender: TField; const Text: String);
    procedure Preenchecavalo(tcultura: string);
    procedure tblBeforePost(DataSet: TDataSet);
    procedure tblAfterPost(DataSet: TDataSet);
    procedure tblBaixaBeforePost(DataSet: TDataSet);

    function tblBeforeDelete(DataSet: TDataSet): Boolean;
    // procedure tblEntradaCalcField(DataSet: TDataSet);
    procedure Valide_RangeDetalhe(Sender: TField);
    procedure Valide_Datacavalo(Sender: TField);
    procedure PodeMudar(Sender: TObject);
    procedure PodeMudarCavalo(Sender: TObject);
    procedure Valide_DataBaixa(Sender: TField);
    // function PegPLantasLiquido(DataSet: TDataSet): double;
    procedure AtualizePlantio;
    function AtualizeMestrePlantio(DataSet: TDataSet;
      oFiltroDetalhe: TAdoFiltroEspecial): TBytes;

    procedure tblBaixaaFTERPost(DataSet: TDataSet);

  public
    oPlantas, oAreas, oBaixas: TAdoFiltroEspecial;
    // Edite, EClonal: Boolean;
    EditeArea, EditeBaixa, EditeDados: TArmeEdicao;
    oImprime: TObjImprime;
    tsetor, tgleba, tquadra, tcultura: string;
    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
    Clonal: Boolean;
  end;

  TObjAnos = class(TObject)
    literal: string;
    inicio, fim: Tdate;
  end;

procedure FuncaoSomaArea(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
procedure IndFuncaoSomaArea(var Campos: TStringCampos; nome_field: string;
  valor: double; sinal: Boolean; geral: Boolean);

const

  QUA_A = 0;
 // CAVALO_A = 1;
  Variedade_A = 1;
  DATAPLANT_A = 2;
  QUANT_A = 3;

 // CAVALO_P = 2;
  Variedade_P = 2;


  // DATACAVALO_A = 4;

  DATABAIXA_A = 0;
  QUANTB_A = 1;

var
  frmPlantio: TfrmPlantio;

implementation

uses u_dmadofinan; // dmtrabalho;
{$R *.DFM}

procedure TfrmPlantio.FormCreate(Sender: TObject);
var
  guarde: NovoObj;
  QrCultura: TAdoDataSet;
  Campo: TField;
  str: string;
  i: integer;
  vcursor: TCursor;
  oanos: TObjAnos;
  str_anos: string;
  acessoapi : AcessoAPiLista;
begin
  vcursor := Screen.cursor;
  Screen.cursor := CRHourGlass;
  bMarkPlantas_inc := nil;
  PageControl1.TabIndex := 0;
  listaAnos := TStringList.Create;
  listaAnos.Clear;
  oanos := TObjAnos.Create;
  oanos.literal := 'mais de 30 anos   ';
  oanos.inicio := strtoDate('01/01/1900');
  oanos.fim := AnoaMenos(date, 30);
  listaAnos.AddObject(oanos.literal, oanos);
  oanos := TObjAnos.Create;
  oanos.literal := 'entre 15 e 30 anos';
  oanos.inicio := AnoaMenos(date, 30) + 1;
  oanos.fim := AnoaMenos(date, 15);
  listaAnos.AddObject(oanos.literal, oanos);
  oanos := TObjAnos.Create;
  oanos.literal := 'entre 08 e 15 anos';
  oanos.inicio := AnoaMenos(date, 15) + 1;
  oanos.fim := AnoaMenos(date, 8);
  listaAnos.AddObject(oanos.literal, oanos);
  oanos := TObjAnos.Create;
  oanos.literal := 'entre 05 e 08 anos';
  oanos.inicio := AnoaMenos(date, 8) + 1;
  oanos.fim := AnoaMenos(date, 5);
  listaAnos.AddObject(oanos.literal, oanos);
  oanos := TObjAnos.Create;
  oanos.literal := 'menos de 05 anos';
  oanos.inicio := AnoaMenos(date, 5) + 1;
  oanos.fim := date;
  listaAnos.AddObject(oanos.literal, oanos);

  str_anos := '';

  { BETWEEN CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.Date) + ''') ' + ' and CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.Date) + ''') ) '
  }
  for i := 0 to listaAnos.Count - 1 do
  begin
    oanos := TObjAnos(listaAnos.Objects[i]);
    // str_anos := str_anos + ' iif(data_plant between '+
    // 'CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',oanos.inicio))+') AND '+
    // 'CTOD('+QuotedStr(FormatDateTime('mm/dd/yyyy',oanos.fim))+'),'
    // +QuotedStr(oanos.literal)+',';

    str_anos := str_anos + ' iif( ( DTOS(data_plant) > ' + '' +
      QuotedStr(FormatDateTime('yyyymmdd', oanos.inicio)) + ') AND ' +
      ' (DTOS(data_plant) < ' + QuotedStr(FormatDateTime('yyyymmdd', oanos.fim))
      + ') ,' + QuotedStr(inttostr(i)) + ',';

  end;
  str_anos := str_anos + QuotedStr('inttostr(i)');
  for i := 0 to listaAnos.Count - 1 do
  begin
    str_anos := str_anos + ' )'

  end;
  str_anos := str_anos;// + ' as anos ,';

  mudou := false;
  tblPlantioPesq := TAdoDataSet.Create(self);
  PLantio_Ent := TAdoDataSet.Create(self);
  PLantio_sai := TAdoDataSet.Create(self);
  QrCultura := TAdoDataSet.Create(self);

  str := ' SELECT  setor, qua,cultura,variedade,cavalo,' +
  // 'iif (YEAR(DATE())-YEAR(data_plant)>30,''mais de 30  '','+
  // 'iif(YEAR(DATE())-YEAR(data_plant)>15,''15 a 30 anos'', '+
  // 'iif(YEAR(DATE())-YEAR(data_plant)>8,''08 a 15 anos'','+
  // 'iif(YEAR(DATE())-YEAR(data_plant)>5,''05 a 08 anos'',''menor 5 anos'') ) ) ) as anos  ,'+
    str_anos +' as anos, '+ ' SUM(iif(tipomov=' + QuotedStr('E') + ',' +
    'quant,0)) as tot_ent, SUM(iif(tipomov=' + QuotedStr('S') +
    ',quant,0)) as tot_sai, ' + 'SUM(iif(tipomov=' + QuotedStr('E') +
    ',quant,quant*-1))  as tot_liq ' + ' FROM NOVOplantio WHERE SETOR <= '' 9'' ' +
    ' group by  setor, qua,cultura,cavalo,variedade,'+str_anos+
    ' order by  SETOR,QUA,CAVALO,VARIEDADE,ANOS';


 if (dmadofinan.UD_APIMODO) then
  begin
     acessoApi := AcessoAPiLista.create;
     acessoApi.Add(str,
         tblPlantioPesq);


       acessoApi.Add('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, '+
       'setor, fila, quant as quant_ant FROM NOVOPLANTIO WHERE (TIPOMOV = ''E'') ',PLantio_Ent);

     acessoApi.Add('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, '+
        'setor, fila FROM NOVOPLANTIO WHERE (TIPOMOV = ''S'') ',
         PLantio_sai);




     acessoApi.Add('SELECT * FROM CULTURA',
       QRCultura);

     acessoApi.Execute;


  end
  else
  begin

  tblPlantioPesq := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    tblPlantioPesq);

     PLantio_Ent := DevolveQuery
    ('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, setor, fila, quant as quant_ant FROM NOVOPLANTIO WHERE (TIPOMOV = ''E'') ',
    dmadofinan.PATH_TRABALHO, '', PLantio_Ent);
  PLantio_sai := DevolveQuery
    ('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, setor, fila FROM NOVOPLANTIO WHERE (TIPOMOV = ''S'') ',
    dmadofinan.PATH_TRABALHO, '', PLantio_sai);


{  PLantio_Ent := DevolveQuery
    ('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, setor,  quant as quant_ant FROM PLANTIO WHERE (TIPOMOV = ''E'') AND (CULTURA = ''  1'') ',
    dmadofinan.PATH_TRABALHO, '', PLantio_Ent);
  PLantio_sai := DevolveQuery
    ('SELECT  id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, setor FROM PLANTIO WHERE (TIPOMOV = ''S'') AND (CULTURA = ''  1'') ',
    dmadofinan.PATH_TRABALHO, '', PLantio_sai);}

  QrCultura := DevolveQuery('SELECT * FROM CULTURA', dmadofinan.PATH_TRABALHO,
    '', QrCultura);

  end;
  oPlantas := TAdoFiltroEspecial.Create(self);

  with oPlantas do
  begin
    oTable := tblPlantioPesq;
    oTable.Name := 'tblPlantioPesq';
    dsPlantio.DataSet := oTable;
    DBGrid := DBGPlantas;
    sbTotal := sbTotPlantas;
    DBGrid.DataSource := dsPlantio;
  end;


  tquadra := '';
  tsetor := '';
  tcultura := '';
  tgleba := '';
  oImprime := TObjImprime.Create;
  // Edite := false;

  oAreas := TAdoFiltroEspecial.Create(self);
  oBaixas := TAdoFiltroEspecial.Create(self);

  with oAreas do
  begin
    decimal := 0;
    oTable := PLantio_Ent;
    // oTable.Aclone(TTable1(tblPlantioEntrada));
    DsAreas.DataSet := oTable;
    oTable.Name := 'PLANTIO_ENT';
    // ListRecord.Clear;
    // normal := false;
    oTable.BeforePost := tblBeforePost;
    oTable.AfterPost := tblAfterPost;
    // oTable.AfterDelete := tblAfterDelete;
    // oTable.BeforeDelete := tblBeforeDelete;
    // oTable.onCalcFields :=tblPlantioEntradaCalcFields;

    // oTable.BeforeCancel := tblAreaBeforeCancel;
    // oTable.AfterCancel := tblAreaAfterCancel;
  end;

  with oBaixas do
  begin
    decimal := 0;
    oTable := PLantio_sai; // .Name := 'PLANTIO_SAI';
    dsBaixas.DataSet := oTable;
    oTable.Name := 'PLANTIO_SAI';

    oTable.BeforePost := tblBaixaBeforePost;
    // oTable.BeforeDelete := tblBeforeDelete;
    // oTable.AfterDelete := tblAfterDelete;
    oTable.AfterPost := tblBaixaaFTERPost;
    // oTable.BeforeCancel := tblAreaBeforeCancel;
    // oTable.AfterCancel := tblAreaAfterCancel;
  end;

  EditeArea := TArmeEdicao.Create(self, DBGrid1);
  EditeBaixa := TArmeEdicao.Create(self, DBGrid2);

  // dsAreas.Dataset.active := true;
  // dsBaixas.Dataset.active := true;

  CbCultura.Items.Clear;

  with QrCultura do
  begin
    while not eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldbyName('COD').asString;
      CbCultura.Items.AddObject(FieldbyName('DESCRI').asString, guarde);
      Next;
    end;
  end;
  QrCultura.Destroy;

  if CbCultura.Items.Count > 0 then
    CbCultura.ItemIndex := 0;

  with DBCBVariedade do
  begin
    Sorted := true;
    DataSource := DsAreas;
    DataField := 'VARIEDADE';
    CharCase := ecuppercase;
    Field.onSetText := tblVariedadeSetText;
  end;

  with DBCBCavalo do
  begin
    Sorted := true;
    DataSource := DsAreas;
    DataField := 'CAVALO';
    CharCase := ecuppercase;
    Field.onSetText := tblcavaloSetText;
  end;

  with oAreas do
  begin
    DBGrid := DBGrid1;
    sbTotal := sbTotArea;
  end;

  with oBaixas do
  begin
    DBGrid := DBGrid2;
    sbTotal := sbTotBaixas;
  end;

  // EClonal := true;
  MonteGrids;

  oPlantas.ConfigureDBGrid;

  oPlantas.DBGrid.Columns[Variedade_P].Title.Alignment := taLeftJustify;
  oPlantas.DBGrid.Columns[Variedade_P].Width :=
    (oAreas.Campos.tamanho[Variedade_P] * 6);
  oPlantas.DBGrid.Columns[Variedade_P].Alignment := taLeftJustify;

{  oPlantas.DBGrid.Columns[CAVALO_P].Title.Alignment := taLeftJustify;
  oPlantas.DBGrid.Columns[CAVALO_P].Width :=
    (oPlantas.Campos.tamanho[CAVALO_P] * 6);
  oPlantas.DBGrid.Columns[CAVALO_P].Alignment := taLeftJustify;}

  oAreas.ConfigureDBGrid;

  oAreas.DBGrid.Columns[Variedade_A].Title.Alignment := taLeftJustify;
  oAreas.DBGrid.Columns[Variedade_A].Width :=
    (oAreas.Campos.tamanho[Variedade_A] * 6);
  oAreas.DBGrid.Columns[Variedade_A].Alignment := taLeftJustify;

{  oAreas.DBGrid.Columns[CAVALO_A].Title.Alignment := taLeftJustify;
  oAreas.DBGrid.Columns[CAVALO_A].Width :=
    (oAreas.Campos.tamanho[CAVALO_A] * 6);
  oAreas.DBGrid.Columns[CAVALO_A].Alignment := taLeftJustify;}

  oBaixas.ConfigureDBGrid;

  with DBGrid1 do
  begin
    if Width > DBGrid1.parent.Width then
      Width := DBGrid1.parent.Width - 12;
    Left := ((DBGrid1.parent.Width - Width) div 2) - 1;
  end;

  with DBGrid2 do
  begin
    if Width > DBGrid2.parent.Width then
      Width := DBGrid2.parent.Width - 12;
    Left := ((DBGrid2.parent.Width - Width) div 2) - 1;
  end;

  with DBGPlantas do
  begin
    if Width > DBGPlantas.parent.Width then
      Width := DBGPlantas.parent.Width - 12;
    Left := ((DBGPlantas.parent.Width - Width) div 2) - 1;
  end;

  Campo := oPlantas.oTable.FindField('TOT_LIQ');
  if Campo <> nil then
  begin
    with Campo as TBCDField do
      displayFormat := '#####0';
  end;

  Campo := oPlantas.oTable.FindField('TOT_ENT');
  if Campo <> nil then
  begin
    with Campo as TBCDField do
      displayFormat := '#####0';
  end;

  Campo := oPlantas.oTable.FindField('TOT_SAI');
  if Campo <> nil then
  begin
    with Campo as TBCDField do
      displayFormat := '#####0';
  end;

  MonteEdits;

  with EditeArea do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeBaixa do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  // tbconsulta.Click;

  with oPlantas do
  begin

    if oTable.RecordCount > 0 then
    begin
      oTable.First;
      with oTable do
        while not eof do
        begin
          FuncaoSoma(oPlantas.Campos, oTable, false);
          Next;
        end;

    end;
  end;

  { WITH oPlantas do
    begin
    sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
    sbTotal.Left := 14 + DBGrid.Left;
    for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    begin
    if (i < sbTotal.Panels.Count) then
    begin
    sbTotal.Panels[i].Text :=
    trim(floattostrf(Campos.Total[i], ffnumber, 6, 0));
    if sbTotalGeral <> nil then
    sbTotalGeral.Panels[i].Text :=
    trim(floattostrf(Campos.TotalGeral[i], ffnumber, 6, 0));
    end;

    end;
    end; }
  oPlantas.decimal := 0;
  oPlantas.ColocaTotal;
  oPlantas.oTable.AfterScroll := FiltroBaixas;
  oPlantas.oTable.First;
  Screen.cursor := vcursor;

  tcultura := '  1';
  if tcultura <> '' then
    PreencheVariedade(tcultura);
  if tcultura <> '' then
    Preenchecavalo(tcultura);

end;

procedure TfrmPlantio.FormDestroy(Sender: TObject);
begin
  tblPlantioPesq.Destroy;
  oImprime.Destroy;
  EditeArea.Destroy;
  oAreas.Destroy;
  EditeBaixa.Destroy;
  oBaixas.Destroy;

end;

procedure TfrmPlantio.FiltroPlantas();
var
  i: integer;
begin
  // oAreas.oTable.AfterScroll := nil;
  // oBaixas.oTable.AfterScroll := nil;

  with oPlantas do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  // tsetor, tgleba, tquadra, tcultura
  if tsetor = '' then
  begin
    oPlantas.oTable.Filter := '';
  end
  else
  begin

    if tquadra <> '' then
      oPlantas.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' +
        '(CULTURA = ''' + tcultura + ''') AND  (QUA = ' +
        QuotedStr(tquadra) + ')'
    else
      oPlantas.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' +
        '(CULTURA = ''' + tcultura + ''') ';

  end;
  if oPlantas.oTable.Filter <> '' then
    oPlantas.oTable.Filtered := true
  else
    oPlantas.oTable.Filtered := false;

  with oPlantas do
  begin
    if oTable.RecordCount > 0 then
    begin
      oTable.First;
      with oTable do
        while not eof do
        begin
          FuncaoSoma(oPlantas.Campos, oTable, false);
          Next;
        end;
    end;
  end;


  // oAreas.oTable.AfterScroll := FiltroBaixas;
  // oBaixas.oTable.AfterScroll := FiltroBaixas;

  oPlantas.oTable.EnableControls;

  oPlantas.oTable.First;
  if oPLantas.oTable.ControlsDisabled then
     oPlantas.oTable.EnableControls;
  oPlantas.ColocaTotal;

end;

procedure TfrmPlantio.FiltroBaixas(DataSet: TDataSet);
var
  i: integer;
  inicio, fim: Tdate;
  ano: integer;
  filtroBaixa : string;
begin

  if DataSet.FieldbyName('ANOS').asString = '' then
    ano := listaAnos.Count
  else
    ano := strtoint(DataSet.FieldbyName('ANOS').asString);

  if (ano < 0) or (ano = listaAnos.Count) then
  begin
    inicio := date + 1;
    fim := inicio;
  end
  else
  begin
    inicio := TObjAnos(listaAnos.Objects[ano]).inicio;
    fim := TObjAnos(listaAnos.Objects[ano]).fim;
  end;

  if true then

    with oAreas do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

  {
    'iif (YEAR(DATE())-YEAR(data_plant)>30,''mais de 30  '','+
    'iif(YEAR(DATE())-YEAR(data_plant)>15,''15 a 30 anos'', '+
    'iif(YEAR(DATE())-YEAR(data_plant)>8,''08 a 15 anos'','+
    'iif(YEAR(DATE())-YEAR(data_plant)>5,''05 a 08 anos'',''menor 5 anos'') ) ) ) as anos  ,'+


  }

  // if (DataSet.FieldbyName('Anos').asString = '') then
  // begin

  // end

  filtroBaixa := '';
  if (DataSet.FieldbyName('QUA').asString <> '') then
    filtroBaixa := '(QUA = ''' + DataSet.FieldbyName('QUA').asString +
      ''') ';
   if (filtroBaixa <> '') then
   BEGIN
      if (DataSet.FieldbyName('CULTURA').asString <> '')  then
           filtroBaixa := filtroBaixa + ' AND ' + '(CULTURA = ''' + DataSet.FieldbyName('CULTURA').asString +
                 ''')';
       if (DataSet.FieldbyName('VARIEDADE').asString <> '')  then
            filtroBaixa := filtroBaixa + ' AND (VARIEDADE = ' + DataSet.FieldbyName('VARIEDADE').asString +
               ') ';
       if (DataSet.FieldbyName('CAVALO').asString <> '')  then

          filtroBaixa := filtroBaixa + ' AND ' + '(CAVALO = ' + DataSet.FieldbyName('CAVALO').asString +
           ') AND ' + ' (DATA_PLANT > #' + FormatDateTime('dd/mm/yyyyy', inicio - 1)
           + '# ) AND ' + '(DATA_PLANT < #' + FormatDateTime('dd/mm/yyyyy',
           fim + 1) + '# )  ';

      oAreas.oTable.Filter := filtroBaixa;

    END
    ELSE
     begin
       oAreas.oTable.Filter := '(id = 0)';
     end;

  oAreas.oTable.Filtered := true;
  with oAreas do
  begin

    if oTable.RecordCount > 0 then
    begin
      oTable.First;
      with oTable do
        while not eof do
        begin
          FuncaoSoma(oAreas.Campos, oTable, true);
          Next;
        end;
      oTable.First;
    end;
  end;

  oAreas.oTable.EnableControls;

  with oBaixas do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  filtroBaixa := '';
  if (DataSet.FieldbyName('QUA').asString <> '') then
    filtroBaixa := '(QUA = ''' + DataSet.FieldbyName('QUA').asString +
      ''') ';
   if (filtroBaixa <> '') then
   BEGIN
      if (DataSet.FieldbyName('CULTURA').asString <> '')  then
           filtroBaixa := filtroBaixa + ' AND ' + '(CULTURA = ''' + DataSet.FieldbyName('CULTURA').asString +
                 ''')';
       if (DataSet.FieldbyName('VARIEDADE').asString <> '')  then
            filtroBaixa := filtroBaixa + ' AND (VARIEDADE = ' + DataSet.FieldbyName('VARIEDADE').asString +
               ') ';
       if (DataSet.FieldbyName('CAVALO').asString <> '')  then

          filtroBaixa := filtroBaixa + ' AND ' + '(CAVALO = ' + DataSet.FieldbyName('CAVALO').asString +
           ') AND ' + ' (DATA_PLANT > #' + FormatDateTime('dd/mm/yyyyy', inicio - 1)
           + '# ) AND ' + '(DATA_PLANT < #' + FormatDateTime('dd/mm/yyyyy',
           fim + 1) + '# )  ';

      oBaixas.oTable.Filter := filtroBaixa;

    END
    ELSE
     begin
       oBaixas.oTable.Filter := '(id = 0)';
     end;



    // '(DATA_PLANT = #' + formatDateTime('dd/mm/yyyyy',

  oBaixas.oTable.Filtered := true;
  with oBaixas do
  begin

    if oTable.RecordCount > 0 then
    begin
      oTable.First;
      with oTable do
        while not eof do
        begin
          FuncaoSoma(oBaixas.Campos, oTable, true);
          Next;
        end;
      oTable.First;
    end;
    oTable.EnableControls;
    // if not(oTable.ControlsDisabled) then

  end;
  oAreas.ColocaTotal;
end;

procedure TfrmPlantio.ConsultaExecute(Sender: TObject);
var
  Campo: TField;
begin
  PageControl1.TabIndex := 0;
  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  { tgleba := '';
    if (cbCentro.ItemIndex > -1) then
    tgleba := NovoObj(cbCentro.Items.Objects[cbCentro.ItemIndex]).cod;
  }
  tquadra := '';
  if (cbQuadra.ItemIndex > -1) then
    tquadra := NovoObj(cbQuadra.Items.Objects[cbQuadra.ItemIndex]).cod;

  tcultura := '';
  if (CbCultura.ItemIndex > -1) then
    tcultura := NovoObj(CbCultura.Items.Objects[CbCultura.ItemIndex]).cod;
  if tcultura = '' then
    exit;

  if tcultura <> '' then
    PreencheVariedade(tcultura);
  if tcultura <> '' then
    Preenchecavalo(tcultura);

  oPlantas.oTable.DisableControls;
  oAreas.oTable.DisableControls;
  oBaixas.oTable.DisableControls;

  oPlantas.oTable.AfterScroll := nil;
  FiltroPlantas();
  oPlantas.oTable.AfterScroll := FiltroBaixas;

  oPlantas.oTable.EnableControls;

  oBaixas.oTable.EnableControls;
  dsBaixas.DataSet.EnableControls;

  oAreas.oTable.First;

  oAreas.oTable.EnableControls;
  DsAreas.DataSet.EnableControls;

  oPLantas.oTable.Sort := 'SETOR,QUA,CAVALO,VARIEDADE,ANOS';

  oPlantas.oTable.First;


  if PageControl1.ActivePageIndex = 0 then
    oPlantas.DBGrid.SetFocus;

end;

// id, qua, cultura, variedade, cavalo, data_plant, quant, tipomov, setor, fila,
procedure TfrmPlantio.MonteGrids;
var
  Campo: TField;
begin
  with oPlantas do
  begin
    Campo := oTable.FindField('VARIEDADE');
    if Campo <> nil then
    begin
      Campo.OnGetText := tblVariedadeGetText;
      Campo.DisplayWidth := 12;
    end;
    {Campo := oTable.FindField('CAVALO');
    if Campo <> nil then
    begin
      Campo.OnGetText := tblVariedadeGetText;
      Campo.DisplayWidth := 12;
    end;
     }
    Campo := oTable.FindField('ANOS');
    if Campo <> nil then
    begin
      Campo.OnGetText := tblAnosGetText;
      Campo.DisplayWidth := 20;
    end;

    Campos.Clear;
    Campos.AddValores('SETOR', 'Setor', 4, false, 0);

    Campos.AddValores('QUA', 'Quadra', 6, false, 0);

    //Campos.AddValores('CAVALO', 'Cavalo', 12, false, 0);

    Campos.AddValores('VARIEDADE', 'Cavalo', 12, false, 0);
    Campos.AddValores('ANOS', 'Idade Plantio', 20, false, 0);
    // Campos.AddValores('DATA_PLANT', 'Dta Plantio', 12, false, 0);
    Campos.AddValores('TOT_ENT', 'Cadastradas', 10, true, 0);
    Campos.AddValores('TOT_SAI', 'Baixadas', 10, true, 0);
    Campos.AddValores('TOT_LIQ', 'Quant.', 10, true, 0);
  end;

  with oAreas do
  begin
    Campo := oTable.FindField('VARIEDADE');
    if Campo <> nil then
    begin
      Campo.OnGetText := tblVariedadeGetText;
      Campo.DisplayWidth := 15;
    end;

   { Campo := oTable.FindField('CAVALO');
    if Campo <> nil then
    begin
      Campo.OnGetText := tblVariedadeGetText;
      Campo.DisplayWidth := 15;
    end;
    }
    Campos.Clear;

    Campos.AddValores('QUA', 'Quadra', 4, false, 0);

   { Campos.AddValores('CAVALO', 'Cavalo', 15, false, 0);}

    Campos.AddValores('VARIEDADE', 'Cavalo', 15, false, 0);
    Campos.AddValores('DATA_PLANT', 'Dta Plantio', 12, false, 0);
    Campos.AddValores('QUANT', 'Quant.', 10, true, 0);

    // Campos.AddValores('QUANT_LIQ', 'Quant.Liq.', 10, true, 0);
  end;

  with oBaixas do
  begin
    Campos.Clear;
    Campos.AddValores('DATA_PLANT', 'Dta Baixa', 12, false, 0);
    Campos.AddValores('QUANT', 'Quantidade', 10, true, 0);
  end;
end;

procedure TfrmPlantio.MonteEdits;
begin

  with EditeArea do
  begin
    Clear;

    Add('');

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[QUA_A].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[QUA_A]);

    Add('');

    {Cabecalho[Count - 1, 0] := DBGrid1.Columns[CAVALO_A].Title.caption;
    OEdite[Count - 1, 0] := DBCBCavalo;
    with OEdite[Count - 1, 0] as TDBComboBox do
    begin
      onEnter := PodeMudarCavalo;
    end;

    Add('');}

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[Variedade_A].Title.caption;
    OEdite[Count - 1, 0] := DBCBVariedade;
    with OEdite[Count - 1, 0] as TDBComboBox do
    begin
      onEnter := PodeMudar;
    end;

    Cabecalho[Count - 1, 1] := DBGrid1.Columns[DATAPLANT_A].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGrid1.Columns[DATAPLANT_A]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        displayFormat := 'dd/mm/yyyy';
        EditMask := '!99/99/9900;1; ';
      end;
      onEnter := PodeMudar;
    end;

    Cabecalho[Count - 1, 2] := DBGrid1.Columns[QUANT_A].Title.caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGrid1.Columns[QUANT_A]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      with Field as TBCDField do
      begin
        EditFormat := '####0';
        displayFormat := '####0';
      end;
      Field.onSetText := SetEdit_AtualTotal;
      Field.onChange := Change_AtualTotal;
      Field.OnValidate := Valide_RangeDetalhe;
    end;

    DBCBCavalo.Visible := true;
    ArmeEdicao;
  end;

  with EditeBaixa do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGrid2.Columns[DATABAIXA_A].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGrid2.Columns[DATABAIXA_A]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      with Field as TDateField do
      begin
        displayFormat := 'dd/mm/yyyy';
        EditMask := '!99/99/9900;1; ';
      end;
      Field.OnValidate := Valide_DataBaixa;
    end;

    Cabecalho[Count - 1, 1] := DBGrid2.Columns[QUANTB_A].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGrid2.Columns[QUANTB_A]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      with Field as TBCDField do
      begin
        EditFormat := '####0';
        displayFormat := '####0';
      end;
      Field.onSetText := SetEdit_AtualTotal;
      Field.onChange := Change_AtualTotal;
      Field.OnValidate := Valide_RangeDetalhe;
    end;

    ArmeEdicao;
  end;

end;

procedure TfrmPlantio.cbSetoresEnter(Sender: TObject);
var
  guarde: NovoObj;
begin
  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.qrsetores do
    begin
      First;
      while not eof do
      begin
        guarde := NovoObj.Create;
        guarde.cod := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
    end;
  end;
end;

procedure TfrmPlantio.cbSetoresExit(Sender: TObject);
begin
  tbConsulta.Click;
end;

procedure TfrmPlantio.PreencheVariedade(tcultura: string);
var
  qrvariedade: TAdoDataSet;
  guarde: NovoObj;
begin
  DBCBVariedade.Items.Clear;
  DBCBVariedade.Text := '';
  qrvariedade := TAdoDataSet.Create(self);
  if tcultura <> '' then
    with DBCBVariedade do
    begin
      qrvariedade := DevolveQuery('SELECT * FROM VARIED WHERE CULTURA = ''' +
        tcultura + '''', dmadofinan.PATH_TRABALHO, '', qrvariedade);
      with qrvariedade do
      begin
        while not eof and (FieldbyName('CULTURA').asString = tcultura) do
        begin
          if (FieldbyName('DESCR').isnull) then
          begin
            Next;
            continue;
          end;

          guarde := NovoObj.Create;
          guarde.cod := FieldbyName('CODNOVO').asString;
          if FieldbyName('CLONAL').asString = 'C' then
          begin
            // EClonal := true;
            guarde.Clonal := true;
          end
          else
          begin
            guarde.Clonal := false;
          end;
          Items.AddObject(FieldbyName('DESCR').asString, guarde);
          Next;
        end;
      end;
      qrvariedade.Destroy;
    end;

    DBCBVariedade.ItemIndex := 0;
  { with DmTrab.tblVariedade do
    begin
    if active = false then active :=true;
    velhoindex := IndexName;
    IndexDefs.Update;
    IndexName := 'IVAR1';

    bMark := GetBookMark;
    SetKey;
    FieldbyName('CULTURA').AsString := tcultura;
    gotonearest;
    while not eof and (FieldbyName('CULTURA').AsString = tcultura) do
    begin
    //iESC').isnull) then
    begin
    next;
    continue;
    end;

    guarde := NovoObj.Create;
    guarde.Cod := fieldbyName('COD').AsString;
    if FieldbyName('CLONAL').asString = 'C' then
    begin
    eclonal := true;
    guarde.Clonal := true;
    end
    else
    begin
    guarde.Clonal := false;
    end;
    Items.AddObject(fieldbyName(ESC').asString,guarde);
    next;
    end;
    GoToBookMark(BMark);
    FreeBookMark(bMark);
    IndexName := velhoIndex;
    active := false;
    end; }
end;

procedure TfrmPlantio.Preenchecavalo(tcultura: string);
var
  guarde: NovoObj;
  qrcavalo: TAdoDataSet;
begin
  DBCBCavalo.Items.Clear;
  DBCBCavalo.Text := '';

  qrcavalo := TAdoDataSet.Create(self);
  if tcultura <> '' then
  begin

    qrcavalo := DevolveQuery('SELECT * FROM VARIED WHERE (CULTURA = ''' +
      tcultura + ''') AND (CLONAL =' + QuotedStr('S') + ')',
      dmadofinan.PATH_TRABALHO, '', qrcavalo);

    with DBCBCavalo do
      with qrcavalo do
        while not eof do
        begin
          if (FieldbyName('DESCR').asString = '') then
          begin
            Next;
            continue;
          end;
          guarde := NovoObj.Create;
          guarde.cod := FieldbyName('CODNOVO').asString;
          Items.AddObject(FieldbyName('DESCR').asString, guarde);
          Next;
        end;
  end;
  qrcavalo.Destroy;
end;

procedure TfrmPlantio.cbCentroEnter(Sender: TObject);
var
  guarde: NovoObj;
  tsetor: string;
begin
  if cbSetores.ItemIndex = -1 then
  begin
    exit;
  end;
  dmadofinan.AtualQuery('GLEBAS');
  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    guarde := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]);
    tsetor := guarde.cod;
    with dmadofinan.QrGlebas do
    begin
      Filter := 'SETOR = ''' + tsetor + ''''; // := guarde.cod;
      Filtered := true;
      while (not eof) and (FieldbyName('SETOR').asString = tsetor) do
      begin
        if (FieldbyName('FIM').asDateTime > strtoDate('01/01/1900')) then
        begin
          Next;
          continue;
        end;
        guarde := NovoObj.Create;
        guarde.cod := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
      Filtered := false;
    end;
  end;
end;

procedure TfrmPlantio.cbSetoresChange(Sender: TObject);
begin
  cbCentro.Items.Clear;
  cbCentro.Refresh;
  // PnGrid.Visible := false;
  // Edite := false;
  cbQuadra.Items.Clear;
  cbQuadra.Text := '';
  cbQuadra.Refresh;

end;

procedure TfrmPlantio.cbCentroChange(Sender: TObject);
begin
  // PnGrid.Visible := false;
  // Edite := false;
  cbQuadra.Items.Clear;
  cbQuadra.Text := '';
  cbQuadra.Refresh;
end;

procedure TfrmPlantio.cbQuadraChange(Sender: TObject);
begin
  //
  // PnGrid.Visible := false;
  // Edite := false;

end;

procedure TfrmPlantio.cbQuadraEnter(Sender: TObject);
var
  guarde: NovoObj;
  tgleba: string;
begin
  dmadofinan.AtualQuery('QUADRAS');
  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    guarde := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]);
    tgleba := guarde.cod;
    with dmadofinan.QrQuadras do
    begin
      Filter := 'SETOR = ''' + tsetor + '''';
      Filtered := true;
      while (not eof) and (FieldbyName('SETOR').asString = tsetor) do
      begin
        if (FieldbyName('FIM').asDateTime > strtoDate('01/01/1900')) then
        begin
          Next;
          continue;
        end;
        guarde := NovoObj.Create;
        guarde.cod := FieldbyName('QUA').asString;
        Items.AddObject(FieldbyName('QUA').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
      Filtered := false;
    end;
  end;

end;

procedure TfrmPlantio.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

{ procedure TfrmPlantio.Valide_QuaArea(Sender: TField);

  function ExisteQuadra(oTable:TTable;tqua,tsetor,tgleba:string):Boolean;
  begin
  result := false;
  with oTable do
  begin
  setkey;
  FieldbyName('QUA').asString := tqua;
  gotonearest;
  while not eof and (FieldbyName('QUA').asString = tqua) do
  begin
  if FieldbyName('FIM').isNull then
  begin
  result := true;
  break;
  end;
  next;
  end;
  if not result then exit;
  if (tgleba <> '') and (tgleba <> FieldbyName('GLEBA').asString) then
  begin
  result := false;
  exit;
  end;
  if (tsetor <> '') and (tsetor <> SetorAtual(FieldbyName('GLEBA').asString)) then
  begin
  result := false;
  end;
  end;

  end;
  function EmissorExiste(tcampo:string;regAnt:LongInt):Boolean;
  var
  BMark : TBookMark;
  tindexName : string;
  tativo : boolean;
  begin
  result := false;
  try
  with dmtrab.tblAreas do
  begin
  tativo := Active;
  if Active = false then Active := true;
  BMark := GetBookmark;
  tindexname := IndexName;
  IndexName := 'IARE1';
  IndexDefs.Update;
  setkey;
  fieldbyName('QUA').asString := tcampo;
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
  var
  tsetor, tgleba, pesqgleba : string;
  begin
  tsetor := '';
  if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
  tgleba := '';
  if (cbCentro.ItemIndex > - 1)  then
  tgleba := NovoObj(cbCentro.Items.Objects[cbCentro.ItemIndex]).cod;



  with Sender as TStringField do
  begin

  if (DataSet.State in [dsInsert,dsEdit]) and (EmissorExiste(value,(DataSet as TTable1).recno) = true ) then
  begin
  raise EInvalidOp.CreateFmt('Quadra já Lançada',[]);
  end;

  end;

  end; }

procedure TfrmPlantio.tblVariedadeGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  tcultura: string;
  tcodnovo: string;
begin
  tcultura := '';
  if (CbCultura.ItemIndex > -1) then
    tcultura := NovoObj(CbCultura.Items.Objects[CbCultura.ItemIndex]).cod;

  try
    tcodnovo := (Sender as TStringField).value;
     Text := VariedadeCulturaDescNovo(tcodnovo,
    tcultura);
  except
     Text := '    ';
  end;


end;

procedure TfrmPlantio.tblAnosGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  ano: integer;
begin
  ano := strtoint((Sender as TStringField).value);

  if (ano = listaAnos.Count) or (ano < 0) then
    Text := 'INDEFINIDO'
  else
    Text := listaAnos[ano];

end;

procedure TfrmPlantio.tblVariedadeSetText(Sender: TField; const Text: String);
begin
  if DBCBVariedade.Items.IndexOf(Text) <> -1 then
    (Sender as TIntegerField).value :=
      strtoint(NovoObj(DBCBVariedade.Items.Objects
      [DBCBVariedade.Items.IndexOf(Text)]).cod)
  else
    (Sender as TIntegerField).value := strtoint(Text);

end;

procedure TfrmPlantio.tblcavaloGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  tcultura: string;
begin
  tcultura := '';
  if (CbCultura.ItemIndex > -1) then
    tcultura := NovoObj(CbCultura.Items.Objects[CbCultura.ItemIndex]).cod;

  Text := VariedadeCulturaDescNovo(inttostr((Sender as TIntegerField).value),
    tcultura);
  // CavaloCulturaDesc(inttostr((Sender as TIntegerField).value),
  // tcultura);
end;

procedure TfrmPlantio.tblcavaloSetText(Sender: TField; const Text: String);
begin
  if DBCBCavalo.Items.IndexOf(Text) <> -1 then
    (Sender as TIntegerField).value :=
      strtoint(NovoObj(DBCBCavalo.Items.Objects
      [DBCBCavalo.Items.IndexOf(Text)]).cod)
  else
    (Sender as TIntegerField).value := strtoint(Text);

end;

procedure TfrmPlantio.PodeMudar(Sender: TObject);
begin
  if (dsDados.DataSet.state in [dsEdit]) and (oBaixas.oTable.RecordCount > 0)
  then
    SelectNext(Sender as TWinControl, true, true);
end;

procedure TfrmPlantio.PodeMudarCavalo(Sender: TObject);
begin
  if (dsDados.DataSet.state in [dsEdit]) and (oBaixas.oTable.RecordCount > 0)
  then
    SelectNext(Sender as TWinControl, true, true);
  if (DBCBVariedade.ItemIndex > -1) then
    if not NovoObj(DBCBVariedade.Items.Objects[DBCBVariedade.ItemIndex]).Clonal
    then
      SelectNext(Sender as TWinControl, true, true);

end;

procedure TfrmPlantio.DataSetEdit1Execute(Sender: TObject);
var
  i, j: integer;
begin
  if (EditeDados <> nil) and (dsDados <> nil) then // pecando por excesso
  begin
    with EditeDados do
    begin
      OEdite[0, 0].TabStop := false;
      OEdite[1, 0].TabStop := false;
      OEdite[2, 0].TabStop := false;
      OEdite[2, 1].TabStop := false;
    end;

    EditeDados.Edite;
    dsDados.Edit;
  end;
end;

procedure TfrmPlantio.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) <> 'TBLPLANTIOPESQ') then
    (Sender as TAction).Enabled := dsDados.DataSet.active and
      dsDados.DataSet.CanModify and not(dsDados.DataSet.state in [dsEdit])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmPlantio.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeDados <> nil then
  begin
    with EditeDados do
    begin
      OEdite[0, 0].TabStop := true;
      OEdite[1, 0].TabStop := true;
      OEdite[2, 0].TabStop := true;
      OEdite[2, 1].TabStop := true;
    end;

    EditeDados.Inserte;
    dsDados.DataSet.Insert;
    { if (dsDados.DataSet.Fields.FindField('id') <> nil) then
      begin
      try
      dsDados.DataSet.Fields.fieldbyName('ID').asInteger := (GereMax_Id(dsDados.DataSet)+1);
      except end;
      end
      else
      begin
      if (dsDados.DataSet.Fields.Count = 0) then
      begin
      try
      dsDados.DataSet.Fields.fieldbyName('ID').asInteger := (GereMax_Id(dsDados.DataSet)+1);
      except end;
      end;
      end; }
  end;

end;

procedure TfrmPlantio.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) <> 'TBLPLANTIOPESQ')

  // and Edite
  then
    (Sender as TAction).Enabled := dsDados.DataSet.active and
      dsDados.DataSet.CanModify and
      not(dsDados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmPlantio.DataSetDelete1Execute(Sender: TObject);
begin
  if tblBeforeDelete(dsDados.DataSet) then
    dsDados.DataSet.delete;

end;

function TfrmPlantio.tblBeforeDelete(DataSet: TDataSet): Boolean;
var
  obeforepost: TDataSetNotifyEvent;
  oafterpost: TDataSetNotifyEvent;
  obeforedelete: TDataSetNotifyEvent;
  bMark: TBytes;
begin
  result := false;
  if (DataSet.Name = 'PLANTIO_ENT') and (oBaixas.oTable.RecordCount > 0) then
  begin
    ShowMessage('Delete Primeiro as Baixas');
    exit;
  end;
  if not(MessageDlg('Confirma Delete?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    exit;
  end;
  bMark := DataSet.GetBookmark;

  DataSet.GotoBookmark(bMark);
  obeforepost := DataSet.BeforePost;
  oafterpost := DataSet.AfterPost;
  obeforedelete := DataSet.BeforeDelete;
  DataSet.BeforePost := nil;
  DataSet.AfterPost := nil;
  DataSet.BeforeDelete := nil;
  try
    bMark := DataSet.GetBookmark;
    DataSet.Edit;
    DataSet.FieldbyName('QUANT').AsFloat := 0;

    DataSet.Post;

    AtualizePlantio;

    DataSet.GotoBookmark(bMark);

    AtualizeMestrePlantio(DataSet, oAreas);

    DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PLANTIO');
    result := true;

  finally
    DataSet.BeforePost := obeforepost;
    DataSet.AfterPost := oafterpost;
    DataSet.BeforeDelete := obeforedelete;

  end;

  //
end;

procedure TfrmPlantio.DataSetDelete1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) <> 'TBLPLANTIOPESQ') then // and Edite then
    (Sender as TAction).Enabled := dsDados.DataSet.active and
      dsDados.DataSet.CanModify and
      not(dsDados.DataSet.Bof and dsDados.DataSet.eof) and
      not(dsDados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmPlantio.DataSetPost1Execute(Sender: TObject);

begin

  if dsDados.DataSet.state in [dsInsert, dsEdit] then
    try
      dsDados.DataSet.Post;
    except
      dsDados.DataSet.Cancel;
    end
  else
    dsDados.DataSet.Cancel;

end;

procedure TfrmPlantio.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) <> 'TBLPLANTIOPESQ') then
    (Sender as TAction).Enabled := dsDados.DataSet.active and
      dsDados.DataSet.CanModify and (dsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmPlantio.DataSetCancel1Execute(Sender: TObject);
begin
  dsDados.DataSet.Cancel;
end;

procedure TfrmPlantio.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) <> 'TBLPLANTIOPESQ') then
    (Sender as TAction).Enabled := dsDados.DataSet.active and
      dsDados.DataSet.CanModify and (dsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmPlantio.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).Enabled := false
  end
  else
    (Sender as TAction).Enabled := true;
end;

procedure TfrmPlantio.tblBeforePost(DataSet: TDataSet);
var
  oExclua: TStringList;

  function IdentidadeExiste(DataSet: TDataSet): Boolean;
  var
    arrayjson: TJSonArray;
    str: string;
  begin

    str := 'SELECT QUA FROM PLANTIO WHERE (QUA = ''' +
      DataSet.FieldbyName('QUA').asString + ''') ' +
      ' AND (DTOS(DATA_PLANT) = ''' + FormatDateTime('yyyymmdd',
      DataSet.FieldbyName('DATA_PLANT').asDateTime) + ''') ' +
      ' AND (CULTURA = ''' + tcultura + ''') ' + ' AND (VARIEDADE = ' +
      inttostr(DataSet.FieldbyName('VARIEDADE').asInteger) + ') ' +
      ' AND (CAVALO = ' + inttostr(DataSet.FieldbyName('CAVALO').asInteger) +
      ') ' + ' AND (TIPOMOV = ''E'') ';
    result := false;
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_TRABALHO);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin

  if DataSet.FieldbyName('QUANT').AsFloat = 0 then
  begin
    ShowMessage('Preencha Quantidade');
    abort;
    exit;
  end;
  if DataSet.FieldbyName('QUA').asString = '' then
  begin
    ShowMessage('Preencha Quadra');
    abort;
    exit;
  end;
  if DataSet.FieldbyName('CAVALO').asInteger = 0 then
  begin
    ShowMessage('Informe Cavalo');
    abort;
    exit;
  end;
  if (DataSet.state in [dsInsert]) and IdentidadeExiste(DataSet) then
  begin
    ShowMessage
      ('Já Existe Lancamento similar:quadra,cavalo,variedade,dataplantio!!!  Duplicidade não Permitida');
    abort;
    exit;
  end;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;

  if DataSet.state in [dsInsert] then
  begin
    // preencher qua, cultura, data (para o caso das entradas),tipomov,setor
    with DataSet do
    begin
      // FieldbyName('QUA').asString := tquadra;
      // FieldbyName('DATA').asDateTime := date;
      FieldbyName('CULTURA').asString := tcultura;
      FieldbyName('TIPOMOV').asString := 'E';
      FieldbyName('SETOR').asString :=
        QuadraSetor_Pela_Data(FieldbyName('QUA').asString, date);
    end;
  end;
  oExclua := TStringList.Create;
  oExclua.Add('QUANT_ANT');

  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PLANTIO', oExclua);

  bMarkPlantas_inc := AtualizeMestrePlantio(DataSet, oAreas);
  // if DataSet.state in [dsI] then
  // begin
  DataSet.FieldbyName('QUANT_ANT').asInteger := DataSet.FieldbyName('QUANT')
    .asInteger
  // end;

  //
end;

procedure TfrmPlantio.tblAfterPost(DataSet: TDataSet);
begin
  if (bMarkPlantas_inc <> nil) then
  begin
    oPlantas.oTable.GotoBookmark(bMarkPlantas_inc);
    bMarkPlantas_inc := nil;
  end;

  AtualizePlantio;

end;

function TfrmPlantio.AtualizeMestrePlantio(DataSet: TDataSet;
  oFiltroDetalhe: TAdoFiltroEspecial): TBytes;
var
  bMark: TBytes;
  tfiltro: string;
  Filtered: Boolean;
  tdata_pesquise: Tdate;
  i, ano: integer;
  objano: TObjAnos;
  oafterscrool: TDataSetNotifyEvent;
begin
  result := nil;
  ano := -1;
  tdata_pesquise := DataSet.FieldbyName('DATA_PLANT').asDateTime;

  for i := 0 to listaAnos.Count - 1 do
  begin
    objano := TObjAnos(listaAnos.Objects[i]);

    if (tdata_pesquise >= objano.inicio) and (tdata_pesquise <= objano.fim) then
    begin
      ano := i;
      break;
    end;
  end;
  if ano = -1 then
    ano := listaAnos.Count;

  Filtered := oPlantas.oTable.Filtered;
  tfiltro := oPlantas.oTable.Filter;
  oafterscrool := oPlantas.oTable.AfterScroll;
  oPlantas.oTable.AfterScroll := nil;
  bMark := oPlantas.oTable.GetBookmark;

  oPlantas.oTable.DisableControls;

  with oPlantas do
  begin
    oTable.Filter := '(QUA = ''' + DataSet.FieldbyName('QUA').asString +
      ''') AND ' + '(CULTURA = ''' + DataSet.FieldbyName('CULTURA').asString +
      ''') AND ' + '(VARIEDADE = ' + inttostr(DataSet.FieldbyName('VARIEDADE')
      .asInteger) + ') AND ' + '(CAVALO = ' +
      inttostr(oFiltroDetalhe.oTable.FieldbyName('CAVALO').asInteger) + ') AND '
      + '(ANOS = ' + inttostr(ano) + ' )';

    oTable.Filtered := true;

    if (oTable.RecordCount = 0) then
    begin
      // é um novo registro geral....
      // if (oFiltroDetalhe.oTable as TDataSet).state in [dsInsert] then
      // begin

      if Filtered then
      begin
        oTable.Filter := tfiltro;
      end
      else
        oTable.Filter := '';

      oTable.Filtered := Filtered;

      oTable.GotoBookmark(bMark);
      oTable.Insert;
      oTable.FieldbyName('QUA').asString := DataSet.FieldbyName('QUA').asString;
      oTable.FieldbyName('SETOR').asString :=
        DataSet.FieldbyName('SETOR').asString;
      oTable.FieldbyName('CULTURA').asString :=
        DataSet.FieldbyName('CULTURA').asString;
      oTable.FieldbyName('VARIEDADE').asInteger :=
        DataSet.FieldbyName('VARIEDADE').asInteger;
      oTable.FieldbyName('CAVALO').asInteger := DataSet.FieldbyName('CAVALO')
        .asInteger;
      oTable.FieldbyName('ANOS').asString := inttostr(ano);
      oTable.FieldbyName('TOT_LIQ').asInteger := DataSet.FieldbyName('QUANT')
        .asInteger;
      oTable.FieldbyName('TOT_ENT').asInteger := DataSet.FieldbyName('QUANT')
        .asInteger;
      oTable.FieldbyName('TOT_SAI').asInteger := 0;
      oTable.Post;

      // acrescenta soma aos campos gerais
      Campos.Total[Campos.IndexOf('TOT_ENT')] :=
        Campos.Total[Campos.IndexOf('TOT_ENT')] + oTable.FieldbyName('TOT_ENT')
        .asInteger;
      Campos.Total[Campos.IndexOf('TOT_LIQ')] :=
        Campos.Total[Campos.IndexOf('TOT_LIQ')] + oTable.FieldbyName('TOT_ENT')
        .asInteger;
      result := oTable.GetBookmark;
      oTable.GotoBookmark(bMark);
      oTable.Sort := 'SETOR,QUA,CAVALO,VARIEDADE,ANOS';
    end
    else
    begin
      oTable.Edit;
      // retire a quantanterior
      oTable.FieldbyName('TOT_ENT').asInteger := oTable.FieldbyName('TOT_ENT')
        .asInteger - oFiltroDetalhe.oTable.FieldbyName('QUANT_ANT').asInteger;
      oTable.FieldbyName('TOT_LIQ').asInteger := oTable.FieldbyName('TOT_LIQ')
        .asInteger - oFiltroDetalhe.oTable.FieldbyName('QUANT_ANT').asInteger;
      Campos.Total[Campos.IndexOf('TOT_LIQ')] :=
        Campos.Total[Campos.IndexOf('TOT_LIQ')] -
        oFiltroDetalhe.oTable.FieldbyName('QUANT_ANT').asInteger;
      Campos.Total[Campos.IndexOf('TOT_ENT')] :=
        Campos.Total[Campos.IndexOf('TOT_ENT')] -
        oFiltroDetalhe.oTable.FieldbyName('QUANT_ANT').asInteger;
      // reponha a nova quantidade
      oTable.FieldbyName('TOT_ENT').asInteger := oTable.FieldbyName('TOT_ENT')
        .asInteger + oFiltroDetalhe.oTable.FieldbyName('QUANT').asInteger;
      oTable.FieldbyName('TOT_LIQ').asInteger := oTable.FieldbyName('TOT_LIQ')
        .asInteger + oFiltroDetalhe.oTable.FieldbyName('QUANT').asInteger;
      Campos.Total[Campos.IndexOf('TOT_LIQ')] :=
        Campos.Total[Campos.IndexOf('TOT_LIQ')] +
        oFiltroDetalhe.oTable.FieldbyName('QUANT').asInteger;
      Campos.Total[Campos.IndexOf('TOT_ENT')] :=
        Campos.Total[Campos.IndexOf('TOT_ENT')] +
        oFiltroDetalhe.oTable.FieldbyName('QUANT').asInteger;
      oTable.Post;

      if Filtered then
      begin
        oTable.Filter := tfiltro;
      end
      else
        oTable.Filter := '';

      oTable.Filtered := Filtered;
    end;

    oTable.GotoBookmark(bMark);
    oPlantas.oTable.EnableControls;
    oPlantas.oTable.AfterScroll := oafterscrool;
    ColocaTotal;
  end;

end;

procedure TfrmPlantio.AtualizePlantio;
var
  bMark: TBytes;
  i: integer;
  tpointrecord: LongInt;
begin
  mudou := false;
  // AtualizeMestrePlantio(oAreas);

  with oAreas do
  begin
    if oTable.RecordCount = 0 then
      exit;
    bMark := oTable.GetBookmark;
    // oTable.AfterScroll := nil;
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
    oTable.First;
    with oTable do
      while not eof do
      begin
        FuncaoSoma(oAreas.Campos, oTable, true);
        Next;
      end;
    oTable.GotoBookmark(bMark);
    oTable.FreeBookMark(bMark);
    oTable.EnableControls;
  end;

  oAreas.ColocaTotal;
end;

procedure TfrmPlantio.tblBaixaaFTERPost(DataSet: TDataSet);
begin
  mudou := true;

end;

procedure TfrmPlantio.tblBaixaBeforePost(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;
  if DataSet.FieldbyName('QUANT').AsFloat = 0 then
  begin
    ShowMessage('Preencha Quantidade');
    abort;
    exit;
  end;

  if DataSet.state in [dsInsert] then
  begin
    // preencher qua, cultura, data (para o caso das entradas),tipomov,setor
    with DataSet do
    begin
      FieldbyName('QUA').asString := tquadra;
      FieldbyName('VARIEDADE').asString := oAreas.oTable.FieldbyName
        ('VARIEDADE').asString;
      FieldbyName('CAVALO').asString := oAreas.oTable.FieldbyName
        ('CAVALO').asString;
      FieldbyName('DATA_PLANT').asDateTime :=
        oAreas.oTable.FieldbyName('DATA_PLANT').asDateTime;
      // FieldbyName('DCAVALO').asDateTime := oAreas.oTable.FieldbyName('DCAVALO')
      // .asDateTime;
      FieldbyName('CULTURA').asString := tcultura;
      FieldbyName('TIPOMOV').asString := 'S';
      FieldbyName('SETOR').asString := tsetor;
    end;
  end;
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PLANTIO');

end;

{$IFNDEF QR}

procedure TfrmPlantio.ImprimeExecute(Sender: TObject);

var
  aReport: TQuickRep;
  SomeFields: TStringList;

  nIdx, totLeft, acresc, totTop: integer;
  tsetor, tgleba, tempresa: string;
  ttotha, ttotair, ttotcent: integer;
begin

  tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
  { ifndef MLSA }
  // tempresa := 'Fazendas Reunidas Vale do Juliana';
  { endif }
  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := cbSetores.Items.Strings[cbSetores.ItemIndex];
  tgleba := '';
  if (cbCentro.ItemIndex > -1) then
    tgleba := cbCentro.Items.Strings[cbCentro.ItemIndex];

  SomeFields := TStringList.Create;
  oAreas.oTable.First;
  // QrAreas.DisableControls;
  with oAreas.oTable do
  begin
    for nIdx := 0 to FieldCount - 2 do
      SomeFields.Add(Fields[nIdx].FieldName);
  end;

  aReport := nil;
  { Build the report }
  QRCreateList(TCustomQuickRep(aReport), self, oAreas.oTable, '', SomeFields);

  aReport.Bands.HasTitle := false;
  aReport.Bands.HasPageHeader := true;

  // areport.Bands.PageHeaderBand.Height := 40;
  totTop := 0;
  with TQRSysData(aReport.Bands.PageHeaderBand.AddPrintable(TQRSysData)) do
  begin
    Data := qrsReportTitle;
    AlignToBand := true;
    Alignment := taCenter;
    Text := 'Listagem Áreas Quadras';
    font.Style := [fsBold];
    Left := 6;
    Top := 0;
    totTop := Top;
  end;
  with TQRSysData(aReport.Bands.PageHeaderBand.AddPrintable(TQRSysData)) do
  begin
    Data := qrsReportTitle;
    AlignToBand := true;
    Alignment := taLeftJustify;
    Text := tempresa;
    Left := 6;
    Top := totTop + Height;
    totTop := Top;
  end;
  tempresa := '';
  if tsetor <> '' then
    tempresa := tempresa + tsetor;
  if tgleba <> '' then
    tempresa := tempresa + ' - ' + tgleba;
  if tempresa <> '' then
    with TQRSysData(aReport.Bands.PageHeaderBand.AddPrintable(TQRSysData)) do
    begin
      Data := qrsReportTitle;
      AlignToBand := true;
      Alignment := taLeftJustify;
      Left := 6;
      Text := tempresa;
      Top := totTop + Height;
      totTop := Top;
    end;
  with TQRSysData(aReport.Bands.PageHeaderBand.AddPrintable(TQRSysData)) do
  begin
    Data := qrsDateTime;
    AlignToBand := true;
    Alignment := taLeftJustify;
    Left := 6;
    Text := 'Emitido:';
    Top := totTop + Height;
  end;
  aReport.Bands.PageHeaderBand.Height :=
    aReport.Bands.PageHeaderBand.Height + totTop;
  totLeft := 6;
  for nIdx := 0 to aReport.Bands.ColumnHeaderBand.ControlCount - 1 do
    if aReport.Bands.ColumnHeaderBand.Controls[nIdx] is TQRCustomLabel then
    begin
      with aReport.Bands.ColumnHeaderBand.Controls[nIdx] as TQRCustomLabel do
      begin
        if (DBGrid1.Columns.Count > nIdx) then
        begin
          Top := Top + 3;
          caption := DBGrid1.Columns[nIdx].Title.caption;
          Width := DBGrid1.Columns[nIdx].Width;
          Left := totLeft;
          totLeft := totLeft + Width + 6;
          if frame.DrawBottom = true then
            frame.DrawBottom := false;
          if oAreas.oTable.Fields[nIdx].DataType
            in [ftInteger, ftSmallInt, ftFloat] then
            Alignment := tarightjustify;
          if aReport.Bands.ColumnHeaderBand.ControlCount - 1 = nIdx then
            acresc := totLeft + Width + 6;

        end;
      end;
    end;

  totLeft := 6;

  aReport.Bands.DetailBand.AfterPrint := DetalheAfterPrint;
  for nIdx := 0 to aReport.Bands.DetailBand.ControlCount - 1 do
    if aReport.Bands.DetailBand.Controls[nIdx] is TQRExpr then
    begin
      with aReport.Bands.DetailBand.Controls[nIdx] as TQRExpr do
      begin
        if (DBGrid1.Columns.Count > nIdx) then
        begin
          // caption := DbGrid1.Columns[nIDx].Title.Caption;
          Width := DBGrid1.Columns[nIdx].Width;
          Top := Top + 3;
          Left := totLeft;
          totLeft := totLeft + Width + 6;
        end;
      end;
    end;
  // areport.Bands.DetailBand.autosize := false;
  ttotcent := Trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('CENT')]);
  // (QrtotAreas.fieldbyName('totCent').asInteger mod 100);
  ttotair := Trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('AIR')]);
  // QrtotAreas.fieldbyName('totAir').asInteger +
  // (QrtotAreas.fieldbyName('totCent').asInteger div 100);
  ttotha := Trunc(oAreas.Campos.Total[oAreas.Campos.IndexOf('HA')]);
  // QrtotAreas.fieldbyName('totha').asInteger + (ttotair div 100);
  // ttotair := (ttotair mod 100);

  nIdx := 0; // a ordem dos hect
  aReport.Bands.HasSummary := true;
  with TQRLabel(aReport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
  begin
    caption := 'TOTAIS';
    Left := aReport.Bands.DetailBand.Controls[nIdx].Left;
    Top := aReport.Bands.DetailBand.Controls[nIdx].Top;
    Width := aReport.Bands.DetailBand.Controls[nIdx].Width;
    Alignment := taLeftJustify;
  end;

  nIdx := 1; // a ordem dos hect
  with TQRLabel(aReport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
  begin
    caption := inttostr(ttotha);
    Left := aReport.Bands.DetailBand.Controls[nIdx].Left;
    Top := aReport.Bands.DetailBand.Controls[nIdx].Top;
    Width := aReport.Bands.DetailBand.Controls[nIdx].Width;
    Alignment := tarightjustify;
  end;
  nIdx := 2; // a ordem dos hect
  with TQRLabel(aReport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
  begin
    caption := inttostr(ttotair);
    Left := aReport.Bands.DetailBand.Controls[nIdx].Left;
    Top := aReport.Bands.DetailBand.Controls[nIdx].Top;
    Width := aReport.Bands.DetailBand.Controls[nIdx].Width;
    Alignment := tarightjustify;
  end;
  nIdx := 3; // a ordem dos hect
  with TQRLabel(aReport.Bands.SummaryBand.AddPrintable(TQRLabel)) do
  begin
    caption := inttostr(ttotcent);
    Left := aReport.Bands.DetailBand.Controls[nIdx].Left;
    Top := aReport.Bands.DetailBand.Controls[nIdx].Top;
    Width := aReport.Bands.DetailBand.Controls[nIdx].Width;
    Alignment := tarightjustify;
  end;

  with TQRShape(aReport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  // TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  begin
    Left := 1;
    Top := 0;
    Width := totLeft;
    Height := 1;
    shape := qrsHorLine;
    pen.Width := 1;
    pen.Color := clBlack;
    pen.Style := psSolid;
  end;
  with TQRShape(aReport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  // TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  begin
    Left := 1;
    Top := aReport.Bands.ColumnHeaderBand.Height - 3;
    Width := totLeft;
    Height := 1;
    shape := qrsHorLine;
    pen.Width := 1;
    pen.Color := clBlack;
    pen.Style := psSolid;
  end;
  with TQRShape(aReport.Bands.SummaryBand.AddPrintable(TQRShape)) do
  // TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  begin
    Left := 1;
    Top := 0;
    Width := totLeft;
    Height := 1;
    shape := qrsHorLine;
    pen.Width := 1;
    pen.Color := clBlack;
    pen.Style := psSolid;
  end;
  with TQRShape(aReport.Bands.SummaryBand.AddPrintable(TQRShape)) do
  // TQRShape(areport.Bands.ColumnHeaderBand.AddPrintable(TQRShape)) do
  begin
    Left := 1;
    Top := aReport.Bands.SummaryBand.Height - 6;
    Width := totLeft;
    Height := 1;
    shape := qrsHorLine;
    pen.Width := 1;
    pen.Color := clBlack;
    pen.Style := psSolid;
  end;

  aReport.Width := acresc + aReport.Bands.ColumnHeaderBand.Left;
  aReport.Preview;
  aReport.Free;
  SomeFields.Free;

  oAreas.oTable.First;
  DBGrid1.Repaint;
  // QrAreas.EnableControls;

end;

procedure TfrmPlantio.DetalheAfterPrint(Sender: TQRCustomBand;
  BandPrinted: Boolean);
var
  nIdx: integer;
begin
  if BandPrinted = true then
    with Sender as TQRCustomBand do
    begin
      if Color = clwhite then
      begin
        Color := TCOLOR(cl3DLight or $20000000); // cl3DLight;
        for nIdx := 0 to ControlCount - 1 do
          if Controls[nIdx] is TQRExpr then
          begin
            with Controls[nIdx] as TQRExpr do
            begin
              Color := TCOLOR(cl3DLight or $20000000);
              // TCOLOR($7E7E7E);//cl3DLight;
            end;
          end;
      end
      else
      begin
        Color := clwhite;
        for nIdx := 0 to ControlCount - 1 do
          if Controls[nIdx] is TQRExpr then
          begin
            with Controls[nIdx] as TQRExpr do
            begin
              Color := clwhite;
            end;
          end;
      end;
    end;
end;
{$ENDIF}

procedure TfrmPlantio.ImprimeUpdate(Sender: TObject);
begin
  // if not(PnGrid.Visible) then
  // begin
  (Sender as TAction).Enabled := false
  // end
  // else
  // (Sender as TAction).Enabled := true;

end;

procedure TfrmPlantio.Change_AtualTotal(Sender: TField);
begin
  with Sender as TBCDField do
  begin
    if DataSet.Name = 'PLANTIO_ENT' then
    begin
      if (oAreas.Campos.IndexOf(FieldName) <> -1) and oAreas.Campos.Soma
        [oAreas.Campos.IndexOf(FieldName)] then
        oAreas.ColocaTotal;
    end
    else if (oBaixas.Campos.IndexOf(FieldName) <> -1) and oBaixas.Campos.Soma
      [oBaixas.Campos.IndexOf(FieldName)] then
      oAreas.ColocaTotal;

  end;

end;

procedure TfrmPlantio.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
  tvalor: integer;
begin
  try
    tvalor := checkstrtoint(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;
  with Sender as TBCDField do
  begin
    if DataSet.Name = 'PLANTIO_ENT' then
    begin
      IndFuncaoSomaArea(oAreas.Campos, FieldName, value, false, false);
      IndFuncaoSomaArea(oAreas.Campos, FieldName, tvalor, true, true);
      try
        value := tvalor;
      except
        IndFuncaoSomaArea(oAreas.Campos, FieldName, value, true, false);
      end;
    end
    else
    begin
      IndFuncaoSomaArea(oBaixas.Campos, FieldName, value, false, false);
      IndFuncaoSomaArea(oBaixas.Campos, FieldName, tvalor, true, true);
      try
        value := tvalor;
      except
        IndFuncaoSomaArea(oBaixas.Campos, FieldName, value, true, false);
      end;
    end;
  end;
end;

procedure TfrmPlantio.Valide_RangeDetalhe(Sender: TField);
var
  ttotal, tvalor: double;
begin
  with Sender as TBCDField do
  begin
    if DataSet.Name = 'PLANTIO_ENT' then
    begin
      if oBaixas.oTable.RecordCount > 0 then
        if Emaior(oBaixas.Campos.Total[oBaixas.Campos.IndexOf(FieldName)], value)
        then
          raise ERangeError.CreateFmt('Numero de Baixas > Cadastrado?', []);

    end
    else
    begin
      if Emaior(oBaixas.Campos.Total[oBaixas.Campos.IndexOf(FieldName)],
        oAreas.oTable.FieldbyName(FieldName).AsFloat) then
        raise ERangeError.CreateFmt('Numero de Baixas > Cadastrado?', []);
    end;
  end;

end;

procedure TfrmPlantio.Valide_Datacavalo(Sender: TField);
begin
  with Sender as TDateTimeField do
    if value >= oAreas.oTable.FieldbyName('DATA_PLANT').asDateTime then
      raise ERangeError.CreateFmt('Data Cavalo > Data Enxerto?', []);

end;

procedure TfrmPlantio.Valide_DataBaixa(Sender: TField);
begin
  with Sender as TDateTimeField do
    if value < oAreas.oTable.FieldbyName('DATA_PLANT').asDateTime then
      raise ERangeError.CreateFmt('Data Baixa > Data Plantio/Enxerto', []);

end;

procedure FuncaoSomaArea(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
var
  i: integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
    if Campos.Soma[i] then
    begin
      if geral then
        Campos.Total[i] := Campos.Total[i] + oTable.FieldbyName
          (Campos.Strings[i]).AsFloat
      else
        Campos.Total[i] := Campos.Total[i] - oTable.FieldbyName
          (Campos.Strings[i]).AsFloat;
    end;
  end;
end;

{ procedure TfrmPlantio.COlocaTotalDetalhe;
  var
  i: integer;
  begin

  WITH oAreas do
  begin
  sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
  sbTotal.Left := 14 + DBGrid.Left;
  for i := 0 to Campos.Count - 1 do
  if Campos.Soma[i] then
  begin
  if (i < sbTotal.Panels.Count) then
  begin
  sbTotal.Panels[i].Text :=
  trim(floattostrf(Campos.Total[i], ffnumber, 6, 0));
  if sbTotalGeral <> nil then
  sbTotalGeral.Panels[i].Text :=
  trim(floattostrf(Campos.TotalGeral[i], ffnumber, 6, 0));
  end;

  end;
  end;
  WITH oBaixas do
  begin
  sbTotal.Top := DBGrid.Top + DBGrid.Height + 2;
  sbTotal.Left := 14 + DBGrid.Left;
  for i := 0 to Campos.Count - 1 do
  if Campos.Soma[i] then
  begin
  if (i < sbTotal.Panels.Count) then
  begin
  sbTotal.Panels[i].Text :=
  trim(floattostrf(Campos.Total[i], ffnumber, 6, 0));
  if sbTotalGeral <> nil then
  sbTotalGeral.Panels[i].Text :=
  trim(floattostrf(Campos.TotalGeral[i], ffnumber, 6, 0));
  end;

  end;
  end;

  end;
}
procedure IndFuncaoSomaArea(var Campos: TStringCampos; nome_field: string;
  valor: double; sinal: Boolean; geral: Boolean);
var
  i: integer;
begin
  i := Campos.IndexOf(nome_field);
  if (i <> -1) and Campos.Soma[i] then
    if sinal then
    begin
      Campos.Total[i] := Campos.Total[i] + valor;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] + valor;
    end
    else
    begin
      Campos.Total[i] := Campos.Total[i] - valor;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] - valor;
    end;

end;

procedure TfrmPlantio.tblAreaAfterCancel(DataSet: TDataSet);
begin

  if (DataSet.Name = 'PLANTIO_ENT') then
    FuncaoSoma(oAreas.Campos, DataSet, true)
  else
    FuncaoSoma(oBaixas.Campos, DataSet, true);

end;

procedure TfrmPlantio.tblAreaBeforeCancel(DataSet: TDataSet);
begin
  if DataSet.state in [dsInsert] then
    DataSet.AfterCancel := nil
  else
    DataSet.AfterCancel := tblAreaAfterCancel;

  if (DataSet.Name = 'PLANTIO_ENT') then
    FuncaoSub(oAreas.Campos, DataSet, false)
  else
    FuncaoSub(oBaixas.Campos, DataSet, false);
end;

procedure TfrmPlantio.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmPlantio.lbQuadraClick(Sender: TObject);
begin
  cbQuadra.SetFocus;
end;

procedure TfrmPlantio.cbQuadraExit(Sender: TObject);
begin
  with Sender as TComboBox do
  begin
    if (ItemIndex <> -1) then // and not PnGrid.Visible then
      tbConsulta.Click;
  end;
end;

procedure TfrmPlantio.DBGrid1Enter(Sender: TObject);
var
  bMark: TBookMark;
begin
  if (dsDados.DataSet <> nil) and (dsDados.DataSet.state in dsEditModes) and
    (dsDados.Name <> DsAreas.Name) then
    abort;

  EditeDados := EditeArea;
  dsDados := DsAreas;
  { if mudou then
    begin
    bMark := dsDados.DataSet.GetBookMark;
    AtualizePlantio;
    dsDados.DataSet.GotoBookMark(bMark);
    dsDados.DataSet.FreeBookMark(bMark);
    end; }

end;

procedure TfrmPlantio.DBGrid2Enter(Sender: TObject);
begin
  if (oAreas.oTable.RecordCount = 0) then
  begin
    SelectNext(Sender as TWinControl, true, true);
    exit;
  end;

  if (dsDados.DataSet <> nil) and (dsDados.DataSet.state in dsEditModes) and
    (dsDados.Name <> dsBaixas.Name) then
    abort;

  dsDados := dsBaixas;
  EditeDados := EditeBaixa;
end;

procedure TfrmPlantio.CbCulturaChange(Sender: TObject);
begin
  // PnGrid.Visible := false;
  // Edite := false;
end;

{ procedure TfrmPlantio.tblPlantioEntradaCalcFields(DataSet: TDataSet);
  begin
  // if DataSet.State in [dsBrowse] then
  try
  DataSet.FieldbyName('QUANT_LIQ').asFloat := PegPLantasLiquido(DataSet);
  except
  raise;
  end;
  end;
}
procedure TfrmPlantio.Panel1Enter(Sender: TObject);
begin
  dsDados := dsPlantio;
end;

{ function TfrmPlantio.PegPLantasLiquido(DataSet: TDataSet): double;
  var
  str: string;

  begin

  result := 0;
  str := 'SELECT TIPOMOV,SUM(QUANT) totquant FROM NOVOPLANTIO WHERE (QUA = ''' +
  tquadra + ''') ' + ' AND (DTOS(DATA_PLANT) = ''' +
  formatDateTime('yyyymmdd', DataSet.FieldbyName('DATA_PLANT').asDateTime) +
  ''') ' + ' AND (CULTURA = ''' + tcultura + ''') ' + ' AND (VARIEDADE = ''' +
  DataSet.FieldbyName('VARIEDADE').asString + ''') ';
  if DataSet.FieldbyName('DCAVALO').asDateTime > strtodate('01/01/1900') then
  begin
  str := str + ' AND (DTOS(DCAVALO) = ''' + formatDateTime('yyyymmdd',
  DataSet.FieldbyName('DCAVALO').asDateTime) + ''') ' + ' AND (CULTURA = '''
  + tcultura + ''') ' + ' AND (CAVALO = ''' + DataSet.FieldbyName('CAVALO')
  .asString + ''') ';
  end;
  str := str + ' GROUP BY TIPOMOV';
  tblPlantioPesq := TAdoDataSet.Create(self);
  tblPlantioPesq := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
  tblPlantioPesq);

  with tblPlantioPesq do
  begin
  while not(eof = true) do
  begin
  if FieldbyName('TIPOMOV').asString = 'S' then
  result := result - FieldbyName('TOTQUANT').asFloat
  else
  result := result + FieldbyName('TOTQUANT').asFloat;
  Next;

  end;
  end;
  tblPlantioPesq.Destroy;
  end;
}
procedure TfrmPlantio.ToolButton13Click(Sender: TObject);
begin
  // cbQuadra.SetFocus;
end;

procedure TfrmPlantio.DBGrid2Exit(Sender: TObject);
begin
  // DBGrid1.SetFocus;
end;

procedure TfrmPlantio.DBNavigator1Click(Sender: TObject; Button: TNavigateBtn);
begin
  if not(DsAreas.DataSet.state in [dsBrowse]) then
    exit;
  if Button = nbFirst then
    (Sender as TDBNavigator).DataSource.DataSet.First
  else if Button = nbPrior then
    (Sender as TDBNavigator).DataSource.DataSet.Prior
  else if Button = nbNext then
    (Sender as TDBNavigator).DataSource.DataSet.Next
  else if Button = nbLast then
    (Sender as TDBNavigator).DataSource.DataSet.Last;

end;

procedure TfrmPlantio.Label6Click(Sender: TObject);
begin
  cbCentro.SetFocus;
end;

procedure TfrmPlantio.Label5Click(Sender: TObject);
begin
  cbSetores.SetFocus;
end;

procedure TfrmPlantio.Label2Click(Sender: TObject);
begin
  CbCultura.SetFocus;
end;

end.
