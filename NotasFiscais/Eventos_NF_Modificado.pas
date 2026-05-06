unit Eventos_NF_Modificado;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient,
  Data.DBXDataSnap, IndyPeerImpl, Data.DBXCommon, Data.SqlExpr, DBXJSON,
  funcoes_parceria, vcl.Mask, NumEdit, MetodoExposto, AdoParsePt,
  funcoes_server, class_configura_adotable, faltereLoteProduto,
  Eventos_SetGet_text, funcoes_check,IniFiles, ACBrNFE,pcnConversao,AcBrUtil,TypInfo,ACBrDFeUtil;

{
  // Protótipo de uma class
}

type

  TNFiscais_Modificado = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    FdtData1: TDateTimePicker;
    FdtData2: TDateTimePicker;
    FcbPesquiseAvancado: TCheckBox;
    function GetPesquiseChecked(): boolean;
    function GetPeriodo(): String;

  public
    // datasources

    ACBrNFe1:TACBrNFe;

    dsMestre: TDataSource;
    dsItens: TDataSource;

    oPesquisa: TPesquisa;
    oMestre, oItens: TAdoFiltroEspecial;
    adoNFiscal, adoItensFis, adoPesqPlacon: TadoDataSet;

    dbcbTipoProdFiscal, dbcbTipoProdItens: TDbCombobox;

    constructor Create(AOwner: TComponent; oFormPesq, oForm: TForm;
      dtData1, dtData2: TDateTimePicker; cbPesquiseAvancado: TCheckBox);

    destructor Destroy; override;

    procedure MonteGrids;
    procedure tblTpEmissorSetText(Sender: TField; const Text: String);
    procedure tblTpEmissorGetText(Sender: TField; var Text: String;
      DisplayText: boolean);
    procedure tblItensProdGetText(Sender: TField; var Text: String;
      DisplayText: boolean);

    function Pre_Inc_Det1(DataSet: TDataSet): boolean;
    function Pre_Inc_Mestre(DataSet: TDataSet): boolean;

    function Trig_EXC_PgRC(DataSet: TDataSet): boolean;
    procedure tblMovFinBeforeCancel(DataSet: TDataSet);

    procedure tblMovFinBeforePost(DataSet: TDataSet);
    procedure tblMovFinBeforeDelete(DataSet: TDataSet);
    procedure tblMovFinAfterCancel(DataSet: TDataSet);
    procedure FiltroMestre(tdata1, tdata2: TDateTime);
    procedure FiltrosDetalhes(DataSet: TDataSet);
    procedure tblMovFinAfterPost(DataSet: TDataSet);

    function FiltrosDetalhesMandamNoMestre(detal1: string;
      DataSet: TDataSet): boolean;

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    Function IncrementeDocFisc(temissor: string): boolean;

    procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);

    procedure Lerconfiguracao;


    property PesquiseChecked: boolean read GetPesquiseChecked;
    property Periodo: string read GetPeriodo;




  end;

  TobjField = class(TObject)
    tpField: TClass;
    nomeField: string;
    size: integer;
  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
    tipo, certif: integer;
    sdoquant: double;
    sdoValor: double;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

const

  PROD_Iten = 0;
  CONT_Iten = 1;
  QUANT_Iten = 2;
  VALOR_Iten = 3;
  VUNIT_Iten = 4;
  TIPO_Iten = 5;
  SELO_Iten = 6;

implementation

uses u_dmadofinan;
{ TNFiscais_Modificado }

procedure TNfiscais_Modificado.Consulte;
begin

  oMestre.oTable.DisableControls;
  oItens.oTable.DisableControls;

  oMestre.oTable.AfterScroll := nil;

  FiltroMestre(FdtData1.Date, FdtData2.Date);
  oMestre.oTable.AfterScroll := FiltrosDetalhes;

  dsMestre.DataSet := oMestre.oTable;
  dsItens.DataSet := oItens.oTable;

  oMestre.oTable.EnableControls;
  oItens.oTable.EnableControls;

  { if FrmFiscal <> nil then
    begin
    if novocomeco = true then
    FrmFiscal.recomece := true;
    end;

    _OpenWindow(TFrmFiscal, FrmFiscal);
  }
end;

constructor TNfiscais_Modificado.Create(AOwner: TComponent; oFormPesq, oForm: TForm;
  dtData1, dtData2: TDateTimePicker; cbPesquiseAvancado: TCheckBox);
// var
// Ano, Mes, Dia: word;
// objGuarde: TObjDOc;
// tcod: string;
begin
  // novocomeco := true;

  inherited Create(AOwner);

  FFormPesq := oFormPesq;
  FForm := oForm;

  FdtData1 := dtData1;
  FdtData2 := dtData2;
  FcbPesquiseAvancado := cbPesquiseAvancado;

 // se for pegar o tipo
{  dbcbTipoProdFiscal := TDbCombobox.Create(self);
  with dbcbTipoProdFiscal do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 75;
    Width := 250;
    Height := 21;
  end;

  dbcbTipoProdItens := TDbCombobox.Create(self);
  with dbcbTipoProdItens do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 150;
    Width := 250;
    Height := 21;
  end;
  Preencha_ComboTipoProd(nil);}

  FdtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  FdtData2.Date := Date;


  oMestre := TAdoFiltroEspecial.Create(self);
  oItens := TAdoFiltroEspecial.Create(self);

  dsMestre := TDataSource.Create(self);
  dsItens := TDataSource.Create(self);
  // adodataset

  adoNFiscal := TadoDataSet.Create(self);
  adoItensFis := TadoDataSet.Create(self);
  adoPesqPlacon := TadoDataSet.Create(self);

  adoNFiscal := DevolveQuery('Select * From NFiscal where id = null',
    dmadofinan.PATH_ESCRITOR, '', adoNFiscal);
  adoItensFis := DevolveQuery('Select * From ItensFis where id = null',
    dmadofinan.PATH_ESCRITOR, '', adoItensFis);
  with oMestre do
  begin
    oTable := adoNFiscal; // 'TabMestreFis';
    oTable.Name := 'TabMestreFis';
    dsMestre.DataSet := oTable;
    oTable.BeforePost := tblMovFinBeforePost;

    oTable.BeforeDelete := tblMovFinBeforeDelete;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;

  end;

  with oItens do
  begin
    oTable := adoItensFis;
    oTable.Name := 'TabItensFis';
    dsItens.DataSet := oTable;
    oTable.BeforePost := tblMovFinBeforePost;
    oTable.AfterPost := tblMovFinAfterPost;
    oTable.BeforeDelete := tblMovFinBeforeDelete;
    oTable.BeforeCancel := tblMovFinBeforeCancel;
    oTable.AfterCancel := tblMovFinAfterCancel;

  end;

  // adoNFiscal.Close;
  // adoItensFis.Close;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

  MonteGrids;

end;

destructor TNfiscais_Modificado.Destroy;
begin

  inherited;
end;

procedure TNfiscais_Modificado.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
var
  otipo: TobjTipoProd;
begin
  if (cbTipoProd <> nil) then
  begin
    cbTipoProd.Clear;
    otipo := TobjTipoProd.Create;
    otipo.cod := -1;
    cbTipoProd.Items.AddObject('TODOS', otipo);

  end;
  dmadofinan.AtualQuery('TIPOPROD');
  with dmadofinan.QrTipoProd do
  begin
    filtered := false;
    sort := 'cod';
    first;
    while not eof do
    begin
      otipo := TobjTipoProd.Create;
      otipo.cod := FieldByName('COD').asInteger;
      // dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
      then
      begin
        dbcbTipoProdFiscal.Items.AddObject(FieldByName('DESCRICAO')
          .asString, otipo);
        dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO')
          .asString, otipo);
        if (cbTipoProd <> nil) then
            cbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      end;
      next;
    end;
    first;
    // active := false;
  end;
  if (cbTipoProd <> nil) then
     if cbTipoProd.Items.Count > 0 then
          cbTipoProd.ItemIndex := 0;

end;

{ procedure TNfiscais_Modificado.FiltroMestre(tdata1, tdata2: TDateTime);
  begin
  //
  end;

  procedure TNfiscais_Modificado.FiltrosDetalhes(DataSet: TDataSet);
  begin
  //
  end;

  function TNfiscais_Modificado.FiltrosDetalhesMandamNoMestre(detal1: string;
  DataSet: TDataSet): boolean;
  begin
  //
  end;
}

procedure TNfiscais_Modificado.FiltroMestre(tdata1, tdata2: TDateTime);

var
  tmestre: integer;

  i, j: integer;
  tret, tret1: boolean;
  BMark: TBytes;
  // tblLocalMov_PgRc : TTable;

  detal1, datastring, str, sqlstring: string;
  _beforedelete, _afterdelete: TDataSetNotifyEvent;
begin

  // Pegue os Dados Do Filtro e Classifique para a PEsquisa
  // CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);

  // tblLocalMov_PgRc := otblFiscal;
  with oMestre do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  // rotinas para testar filtros detalhes que "mandam " no mestre
  detal1 := oPesquisa.Criterio['Itens1'].dump;
  tret := false;
  if (detal1 <> '') then
    tret := true;
  if tret then
  begin
    if Assigned(oMestre.oTable.BeforeDelete) then
    begin
      _beforedelete := oMestre.oTable.BeforeDelete;
      oMestre.oTable.BeforeDelete := nil;
    end
    else
      _beforedelete := nil;
    if Assigned(oMestre.oTable.AfterDelete) then
    begin
      _afterdelete := oMestre.oTable.AfterDelete;
      oMestre.oTable.AfterDelete := nil;
    end
    else
      _afterdelete := nil;
  end;




  // if (tdata2 = n ) or (tData2 < tData1) then
  // tdata2  := tData1;

  sqlstring := '';
  sqlstring := ' (DATA_EMI >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
    ''') ) AND (DATA_EMI <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2)
    + ''') ) ';

  datastring := oPesquisa.Criterio['Mestre'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;

  str := 'SElect * from NFISCAL where ' + sqlstring + ' order by data';

  oMestre.oTable := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    oMestre.oTable);

  with (oMestre.oTable as TadoDataSet) do
  begin
    // active := true;
    // first;

    while not eof do
    begin
      if tret then
      begin
        if not FiltrosDetalhesMandamNoMestre(detal1, oMestre.oTable) then
        begin
          delete;
          continue;
        end;
      end;
      FuncaoSoma(oMestre.Campos, oMestre.oTable, false);
      next;
    end;
    if tret then
    begin
      if Assigned(_beforedelete) then
        oMestre.oTable.BeforeDelete := _beforedelete;
      if Assigned(_afterdelete) then
        oMestre.oTable.AfterDelete := _afterdelete;
    end;

    EnableControls;
  end;
  oMestre.ColocaTotal;

end;

procedure TNfiscais_Modificado.FiltrosDetalhes(DataSet: TDataSet);
var
  treg: Longint;
  i: integer;
  tret, tret1, tret2: boolean;
  str, detal1, mov_id, sqlstring: string;

begin

  with oItens do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  // rotinas para testar filtros detalhes que "mandam " no mestre
  detal1 := oPesquisa.Criterio['Itens1'].dump;

  oItens.oTable.DisableControls;

  mov_id := DataSet.FieldByName('MOV_ID').asString;
  if (mov_id = '') then
    mov_id := 'null';

  sqlstring := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
  if (detal1 <> '') then
    sqlstring := sqlstring + ' AND ' + detal1;
  str := 'SElect * from ItensFis where ' + sqlstring;

  oItens.oTable := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    oItens.oTable);

  with (oItens.oTable as TadoDataSet) do
  begin

    while not eof do
    begin
      FuncaoSoma(oItens.Campos, oItens.oTable, false);
      next;
    end;

  end;

  with oItens do
  begin

    oTable.first;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oItens.oTable.ControlsDisabled) then
    oItens.ColocaTotal;

end;

function TNfiscais_Modificado.FiltrosDetalhesMandamNoMestre(detal1: string;
  DataSet: TDataSet): boolean;
var
  mov_id, sqlstring, str: string;
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse;
  arrayjson, arrayrecords: TJsonArray;
begin
  result := false;
  mov_id := DataSet.FieldByName('MOV_ID').asString;
  if (mov_id = '') then
    mov_id := 'null';

  if (detal1 <> '') then
  begin
    sqlstring := ' (OUTRO_ID = ' + mov_id + ') '; // + ' AND '+sqlperiodo;
    sqlstring := sqlstring + ' AND ' + detal1;
    str := 'SElect * from ItensFis where ' + sqlstring;
    arrayjson := ClassTeste.AdoQuery(dmadofinan.UD_SERVER +
      dmadofinan.PATH_ESCRITOR, str, '');
    arrayrecords := TJsonArray(arrayjson.Get(1));
    if (arrayrecords.size > 0) then
      result := true;
  end;

end;

function TNfiscais_Modificado.GetPeriodo: String;
begin
  if (FFormPesq <> nil) and (FdtData1 <> nil) and (FdtData2 <> nil) then
  begin
    result := Datetostr(FdtData1.Date) + ' a ' + Datetostr(FdtData2.Date)
  end
  else
    result := '';

end;

function TNfiscais_Modificado.GetPesquiseChecked: boolean;
begin
  if (FFormPesq <> nil) and (FcbPesquiseAvancado <> nil) then
  begin
    result := FcbPesquiseAvancado.Checked;
  end
  else
    result := false;

end;

procedure TNfiscais_Modificado.MonteGrids;
var
  campo: TField;
begin
  // with dmfinan do
  // begin
  with oMestre do
  begin
    // if Active = false then
    // begin
    campo := oTable.FindField('TP_EMISSOR');
    if campo <> nil then
    begin
      campo.OnSetText := tblTpEmissorSetText;
      campo.OnGetText := tblTpEmissorGetText;
    end;

    // begin
    campo := oTable.FindField('PROD_TP');
    if campo <> nil then
    begin
      campo.OnSetText := TGetSet.TpProdSetText;
      campo.OnGetText := TGetSet.TpProdGetText;
    end;

    // end;
    Campos.Clear;
    Campos.AddValores('CODIGOF', 'C.F.', 5, false, 0);
    Campos.AddValores('TP_EMISSOR', 'O/D', 10, false, 0);

    Campos.AddValores('DATA_EMI', 'Emissão', 0, false, 0);
    Campos.AddValores('DATA', 'Saida', 0, false, 0);

    Campos.AddValores('E_ORIG', '  Origem', 8, false, 0);
    Campos.AddValores('FORN_CLI', ' Destino', 8, false, 0);
    Campos.AddValores('DOC', 'N.Fiscal', 6, false, 0); // numerico
    Campos.AddValores('VALOR', ' Vlr.Total', 0, true, 0);
    // numerico 9,999,999.99
   { Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo Produto';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Selo';
    }
    // faltou outras informações
  end;

  with oItens do
  begin

    campo := oTable.FindField('PROD_TP');
    if campo <> nil then
    begin
      campo.OnSetText := TGetSet.TpProdSetText;
      campo.OnGetText := TGetSet.TpProdGetText;
    end;

    campo := oTable.FindField('PROD');
    if campo <> nil then
    begin
      campo.OnGetText := tblItensProdGetText;
      // campo.size := 30;
    end;

    campo := oTable.FindField('CONT');
    if campo <> nil then
    begin
      campo.OnGetText := nil;
    end;

    // end;
    Campos.Clear;

    Campos.AddValores('PROD', 'Produto', 20, false, 0);

    Campos.AddValores('CONT', 'O.Venda', 20, false, 0);

    Campos.Add('QUANT');
    Campos.Cabecalho[Campos.Count - 1] := 'Quantidade';
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('VALOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('VUNIT');
    Campos.Cabecalho[Campos.Count - 1] := 'Vlr Unit.';

    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo Produto';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Selo';

  end;

end;

{ function TNfiscais_Modificado.Pre_Inc_Det1(DataSet: TDataSet): boolean;
  begin
  //
  end;

  function TNfiscais_Modificado.Pre_Inc_Mestre(DataSet: TDataSet): boolean;
  begin
  //
  end;
}
function TNfiscais_Modificado.Trig_EXC_PgRC(DataSet: TDataSet): boolean;
var
  BMark: TBytes;
  tmestre: integer;
  str, sqlstring: string;
  adoPesq: TadoDataSet;
begin
  result := true;
  tmestre := DataSet.FieldByName('MOV_ID').asInteger;
  if tmestre = 0 then
    exit;
  result := true;
  sqlstring := ' (OUTRO_ID = ' + inttostr(tmestre) + ') ';
  // + ' AND '+sqlperiodo;
  str := 'SElect * from ItensFis where ' + sqlstring;
  adoPesq := TadoDataSet.Create(self);
  adoPesq := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoPesq);
  if adoPesq.RecordCount > 0 then
  begin
    result := false;
    showMessage('Não Delete! Esse Registro é Mestre no ItensFis');
  end;
  adoPesq.Destroy;

end;

function TNfiscais_Modificado.Pre_Inc_Mestre(DataSet: TDataSet): boolean;
var
  temissor: string;
  BMark: TBytes;
  tmov_id: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  // pos : Integer;
begin
  result := true;
  if not DataSet.Modified then
    exit;
  if not(DataSet.state in [dsEdit, dsInsert]) then
    exit;
  if DataSet.FieldByName('TP_EMISSOR').asString = 'O' then
    DataSet.FieldByName('EMISSOR').asString :=
      DataSet.FieldByName('E_ORIG').asString
  else
    DataSet.FieldByName('EMISSOR').asString :=
      DataSet.FieldByName('FORN_CLI').asString;
  if (DataSet.state in [dsInsert]) then
  begin

    tmov_id := 1;
    if (not dmadofinan.SqlConnection1.Connected) then
      dmadofinan.SqlConnection1.Connected := true;
    ClassTeste := TServerMethods1Client.Create
      (dmadofinan.SqlConnection1.DBXConnection);
    str := 'Select MAX(MOV_ID)  from NFISCAL';
    arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
      dmadofinan.PATH_ESCRITOR, str, '');
    if (arrayjson.size > 0) then
    begin
      tmov_id := strtoInt(arrayjson.Get(0).Value) + 1;
    end;
    if tmov_id <> 0 then
      with DataSet do
        FieldByName('MOV_ID').asInteger := tmov_id;
    IncrementeDocFisc(DataSet.FieldByName('EMISSOR').asString);
    // está no ffiscal
  end
  else if not(oItens.oTable.eof) then
  begin
    with oItens.oTable do
    begin
      BMark := GetBookmark;
      BeforePost := nil;
      AfterPost := nil;
      DisableControls;
      first;
      while not eof do
      begin
        edit;
        FieldByName('DOC').asString := DataSet.FieldByName('DOC').asString;
        FieldByName('E_ORIG').asString := DataSet.FieldByName('E_ORIG')
          .asString;
        FieldByName('FORN_CLI').asString :=
          DataSet.FieldByName('FORN_CLI').asString;

        FieldByName('CODIGOF').asString :=
          DataSet.FieldByName('CODIGOF').asString;

        FieldByName('DOC_FISC').asString :=
          DataSet.FieldByName('DOC_FISC').asString;
        FieldByName('DATA_EMI').asDateTime := DataSet.FieldByName('DATA_EMI')
          .asDateTime;
        if FieldByName('EMISSOR').asString <> DataSet.FieldByName('EMISSOR').asString
        then
          FieldByName('EMISSOR').asString :=
            Ache_Descricao(DataSet.FieldByName('EMISSOR').asString);
        post;
        next;
      end;
      GotoBookMark(BMark);
      FreeBookMark(BMark);
      EnableControls;
      BeforePost := tblMovFinBeforePost;
      AfterPost := tblMovFinAfterPost;
    end;

  end;

end;

function TNfiscais_Modificado.Pre_Inc_Det1(DataSet: TDataSet): boolean;
var
  tmestre: integer;
begin
  result := true;
  // irá funcionar como no pós
  with DataSet do
  begin
    FieldByName('DOC').asString := oMestre.oTable.FieldByName('DOC').asString;
    FieldByName('DATA_EMI').asDateTime := oMestre.oTable.FieldByName('DATA_EMI')
      .asDateTime;
    FieldByName('DATA').asDateTime := oMestre.oTable.FieldByName('DATA')
      .asDateTime;
    FieldByName('EMISSOR').asString := oMestre.oTable.FieldByName
      ('EMISSOR').asString;
    tmestre := oMestre.oTable.FieldByName('MOV_ID').asInteger;
    FieldByName('OUTRO_ID').asInteger := tmestre;
    FieldByName('CODIGOF').asString := oMestre.oTable.FieldByName
      ('CODIGOF').asString;
    FieldByName('TIPO').asString := oMestre.oTable.FieldByName('TIPO').asString;
    FieldByName('TP_EMISSOR').asString := oMestre.oTable.FieldByName
      ('TP_EMISSOR').asString;
    FieldByName('E_ORIG').asString := oMestre.oTable.FieldByName
      ('E_ORIG').asString;
    FieldByName('FORN_CLI').asString := oMestre.oTable.FieldByName
      ('FORN_CLI').asString;
    if (FieldByName('VALOR').asFloat <> 0) and
      (FieldByName('QUANT').asFloat <> 0) then
      FieldByName('VUNIT').asFloat :=
        ptRound((FieldByName('VALOR').asFloat / FieldByName('QUANT')
        .asFloat), 2)
    else
      FieldByName('VUNIT').asFloat := 0;

  end;

end;

procedure TNfiscais_Modificado.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Mestre'] = nil then
    exit;

  with oPesquisa.Pagina['Mestre'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe1'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe2'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TNfiscais_Modificado.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  // ind, indcontrol, ind2: integer;
  Ano, Mes, Dia: word;
  MaskEdit1, MaskEdit2, MaskEdit3, MaskEdit4, MaskEdit5, MaskEdit6: TMaskEdit;
begin
  // with oEncapsulaProduto do
  // begin

  MaskEdit1 := TMaskEdit.Create(FForm);
  with MaskEdit1 do
  begin
    Left := 98;
    Top := 156;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    MaxLength := 60;
    TabOrder := 1;
    Text := '';
  end;
  MaskEdit2 := TMaskEdit.Create(FForm);
  with MaskEdit2 do
  begin
    Left := 98;
    Top := 183;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 2;
    Text := '';
  end;
  MaskEdit3 := TMaskEdit.Create(FForm);
  with MaskEdit3 do
  begin
    Left := 101;
    Top := 213;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 3;
    Text := '';
  end;
  MaskEdit4 := TMaskEdit.Create(FForm);
  with MaskEdit4 do
  begin
    Left := 101;
    Top := 250;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 7;
    Text := '';
  end;
  MaskEdit5 := TMaskEdit.Create(FForm);
  with MaskEdit5 do
  begin
    Left := 101;
    Top := 279;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;
  MaskEdit6 := TMaskEdit.Create(FForm);
  with MaskEdit6 do
  begin
    Left := 101;
    Top := 301;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;

  if oPesquisa.Pagina['Mestre'] <> nil then
    exit;

  oPesquisa.linhas.Clear;
  oPesquisa.linhas.Add('E_ORIG');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Origem';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('FORN_CLI');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Destino';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('DOC');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Doc.Fiscal';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

  oPesquisa.linhas.Add('CODIGOF');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Codigo Fiscal:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;

  oPesquisa.NovaPagina('Mestre');
  oPesquisa.Pagina['Mestre'].Caption := '&1) Notas Fiscais';

  oPesquisa.linhas.Clear;
  oPesquisa.linhas.Add('CONT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Contrato';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;
  // pesquise(

  oPesquisa.linhas.Add('PROD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Produto:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit6;
  oPesquisa.NovaPagina('Itens1');
  oPesquisa.Pagina['Itens1'].Caption := '&2) Itens';

  oPesquisa.ActivePageIndex := 0;

  //
end;

procedure TNfiscais_Modificado.tblItensProdGetText(Sender: TField; var Text: String;
  DisplayText: boolean);
begin
  Text := ProdutoDesc((Sender as TField).asString)
end;

{
  procedure TNfiscais_Modificado.tblMovFinAfterCancel(DataSet: TDataSet);
  begin
  //
  end;

  procedure TNfiscais_Modificado.tblMovFinAfterPost(DataSet: TDataSet);
  begin
  //
  end;

  procedure TNfiscais_Modificado.tblMovFinBeforeCancel(DataSet: TDataSet);
  begin
  //
  end;

  procedure TNfiscais_Modificado.tblMovFinBeforeDelete(DataSet: TDataSet);
  begin
  //
  end;

  procedure TNfiscais_Modificado.tblMovFinBeforePost(DataSet: TDataSet);
  begin
  //
  end;
}
procedure TNfiscais_Modificado.tblMovFinBeforePost(DataSet: TDataSet);
var
  nometabela: string;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
  end;

  if (DataSet as TadoDataSet).Name = 'TabMestreFis' then
  begin
    nometabela := 'NFISCAL';
    if not Pre_Inc_Mestre(DataSet) then
      abort;
  end;
  if (DataSet as TadoDataSet).Name = 'TabItensFis' then
  begin
    if not Pre_Inc_Det1(DataSet) then
      abort;
    nometabela := 'ITENSFIS';
  end;
  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, nometabela);
  // BeforePostGereMax_Id(DataSet);
end;

procedure TNfiscais_Modificado.tblMovFinAfterPost(DataSet: TDataSet);
var
  oBook: TBytes;
  i: integer;
begin
  if (DataSet as TadoDataSet).Name = 'TabItensFis' then
  begin
    oBook := DataSet.GetBookmark;
    with oItens do
    begin
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;
    DataSet.DisableControls;
    DataSet.first;
    while not DataSet.eof do
    begin
      FuncaoSoma(oItens.Campos, DataSet, false);
      DataSet.next;
    end;
    DataSet.GotoBookMark(oBook);
    DataSet.EnableControls;
    oItens.ColocaTotal;

    // if not(oMestre.oTable.eof) then
    with oMestre.oTable do
    begin
      // bMark := GetBookmark;
      BeforePost := nil;
      AfterPost := nil;
      DisableControls;
      // if not eof then
      // begin
      // FuncaoSub(oMestre.Campos,oMestre.oTable,true);
      edit;
      FieldByName('VALOR').asFloat := oItens.Campos.Total[VALOR_Iten];
      GraveRegistro(oMestre.oTable, dmadofinan.PATH_ESCRITOR, 'NFISCAL');
      post;
      // FuncaoSoma(oMestre.Campos,oMestre.oTable,true);
      // end;
      EnableControls;
      BeforePost := tblMovFinBeforePost;
      // AfterPost := tblMovFinAfterPost;
      oMestre.ColocaTotal
    end;
  end;
end;

procedure TNfiscais_Modificado.tblMovFinBeforeDelete(DataSet: TDataSet);
begin
  // if  (not DesligueConfirma) then
  if MessageDlg('Confirma Exclusão?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    abort;
  end;

  if (DataSet as TadoDataSet).Name = 'TabMestreFis' then
  begin
    if not Trig_EXC_PgRC(DataSet) then
      abort;
    FuncaoSub(oMestre.Campos, DataSet as TadoDataSet, false);
    oMestre.ColocaTotal;
    DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'NFISCAL');
    exit;
  end;
  if (DataSet as TadoDataSet).Name = 'TabItensFis' then
  begin
    FuncaoSub(oItens.Campos, DataSet as TadoDataSet, true);
    oItens.ColocaTotal;
    //
    if oMestre.oTable.RecordCount > 0 then
      with oMestre.oTable do
      begin
        // bMark := GetBookmark;
        BeforePost := nil;
        AfterPost := nil;
        DisableControls;
        FuncaoSub(oMestre.Campos, oMestre.oTable, true);
        edit;
        FieldByName('VALOR').asFloat := oItens.Campos.Total[VALOR_Iten];
        GraveRegistro(oMestre.oTable, dmadofinan.PATH_ESCRITOR, 'NFISCAL');

        post;
        FuncaoSoma(oMestre.Campos, oMestre.oTable, true);

        EnableControls;
        BeforePost := tblMovFinBeforePost;
        // AfterPost := tblMovFinAfterPost;
        oMestre.ColocaTotal
      end;
    DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'ITENSFIS');
    exit;
  end;

  // inherited;
end;

procedure TNfiscais_Modificado.tblMovFinAfterCancel(DataSet: TDataSet);
begin

  if (DataSet as TadoDataSet).Name = 'TabMestreFis' then
  begin
    FuncaoSoma(oMestre.Campos, DataSet as TadoDataSet, false);
    exit;
  end;

  if (DataSet as TadoDataSet).Name = 'TabItensFis' then
  begin
    FuncaoSoma(oItens.Campos, DataSet as TadoDataSet, true);
    exit;
  end;

end;

procedure TNfiscais_Modificado.tblMovFinBeforeCancel(DataSet: TDataSet);
begin
  if DataSet.state in [dsInsert] then
    (DataSet as TadoDataSet).AfterCancel := nil
  else
    (DataSet as TadoDataSet).AfterCancel := tblMovFinAfterCancel;
  if (DataSet as TadoDataSet).Name = 'TabMestreFis' then
    FuncaoSub(oMestre.Campos, DataSet as TadoDataSet, false);
  if (DataSet as TadoDataSet).Name = 'TabItensFis' then
    FuncaoSub(oItens.Campos, DataSet as TadoDataSet, true);

end;

procedure TNfiscais_Modificado.tblTpEmissorGetText(Sender: TField; var Text: String;
  DisplayText: boolean);
begin
  if (Sender as TStringField).Value = 'O' then
    Text := 'ORIGEM ';
  if (Sender as TStringField).Value = 'D' then
    Text := 'DESTINO';
  if (Sender as TStringField).Value = '' then
    Text := '       ';

end;

procedure TNfiscais_Modificado.tblTpEmissorSetText(Sender: TField;
  const Text: String);
begin
  if Text = 'ORIGEM ' then
    (Sender as TStringField).Value := 'O';
  if Text = 'DESTINO' then
    (Sender as TStringField).Value := 'D';
  if Text = '       ' then
    (Sender as TStringField).Value := '';

end;

Function TNfiscais_Modificado.IncrementeDocFisc(temissor: string): boolean;
var
  numero: integer;
begin
  result := false;
  if copy(temissor, 1, 4) <> '    ' then
    exit;
  with dmadofinan.QrLivro do
  begin
    Filter := 'COD = ''' + copy(temissor, 5, 2) + '''';
    filtered := true;
    if RecordCount > 0 then
    begin
      if (trim(FieldByName('ULTDOC').asString) = '') then
        numero := 0
      else
      begin
        try
          numero := strtoInt(trim(FieldByName('ULTDOC').asString));
        except
          showMessage('Numero DocFiscal Tem que ser só Numerico: ' +
            FieldByName('ULTDOC').asString);
          filtered := false;
          exit;
        end;
        INC(numero, 1);
        edit;
        FieldByName('ULTDOC').asString := inttostr(numero);
        GraveRegistro(dmadofinan.QrLivro, dmadofinan.PATH_ESCRITOR, 'LIVRO');
        post;
        result := true;
      end;
    end;
    filtered := false;
  end;
end;


///// Procedimentos relativos à NFE
///
///
procedure TNfiscais_Modificado.LerConfiguracao;
Var IniFile  : String ;
    Ini     : TIniFile ;
    Ok : Boolean;
    StreamMemo : TMemoryStream;

    edtAguardar_Text, edtTentativas_Text, edtIntervalo_Text:string;
    edtProxyHost_Text, edtProxyPorta_Text, edtProxyUser_Text,  edtProxySenha_Text:string;


begin
  IniFile := ChangeFileExt( Application.ExeName, '.ini') ;

  Ini := TIniFile.Create( IniFile );
  try
   //   {$IFDEF ACBrNFeOpenSSL}
 {        Label2.Top     := 56;
         edtSenha.Top   := 72;
         gbCertificado.Height := 144;
         edtCaminho.Text  := Ini.ReadString( 'Certificado','Caminho' ,'') ;
         edtSenha.Text    := Ini.ReadString( 'Certificado','Senha'   ,'') ;
         ACBrNFe1.Configuracoes.Certificados.Certificado  := edtCaminho.Text;
         ACBrNFe1.Configuracoes.Certificados.Senha        := edtSenha.Text;
         edtNumSerie.Visible := False;
         Label25.Visible := False;
         sbtnGetCert.Visible := False;}
    //  {$ELSE}
        { edtNumSerie.Text := Ini.ReadString( 'Certificado','NumSerie','') ;
         edtSenha.Text    := Ini.ReadString( 'Certificado','Senha'   ,'') ;
         ACBrNFe1.Configuracoes.Certificados.NumeroSerie := edtNumSerie.Text;
         edtNumSerie.Text := ACBrNFe1.Configuracoes.Certificados.NumeroSerie;
         Label1.Caption := 'Informe o número de série do certificado'#13+
                           'Disponível no Internet Explorer no menu'#13+
                           'Ferramentas - Opções da Internet - Conteúdo '#13+
                           'Certificados - Exibir - Detalhes - '#13+
                           'Número do certificado';
         Label2.Top     := 136;
         edtSenha.Top   := 152;
         gbCertificado.Height := 184;
         Label2.Visible := True;
         edtSenha.Visible   := True;
         edtCaminho.Visible := False;
         sbtnCaminhoCert.Visible := False;}
     // {$ENDIF}

      //cbxAtualizarXML.Checked    := Ini.ReadBool(   'Geral','AtualizarXML',True) ;
      //cbxExibirErroSchema.Checked    := Ini.ReadBool(   'Geral','ExibirErroSchema',True) ;
      //edtFormatoAlerta.Text    := Ini.ReadString( 'Geral','FormatoAlerta'  ,'TAG:%TAGNIVEL% ID:%ID%/%TAG%(%DESCRICAO%) - %MSG%.') ;
      //cbFormaEmissao.ItemIndex := Ini.ReadInteger( 'Geral','FormaEmissao',0) ;
    //  cbModeloDF.ItemIndex := Ini.ReadInteger( 'Geral','ModeloDF',0) ;
    //  cbVersaoDF.ItemIndex := Ini.ReadInteger( 'Geral','VersaoDF',0) ;
    //  edtIdToken.Text      := Ini.ReadString( 'Geral','IdToken'  ,'') ;
    //  edtToken.Text        := Ini.ReadString( 'Geral','Token'  ,'') ;
     // ckSalvar.Checked     := Ini.ReadBool(   'Geral','Salvar'      ,True) ;
     // cbxRetirarAcentos.Checked := Ini.ReadBool(   'Geral','RetirarAcentos',True) ;
     // edtPathLogs.Text     := Ini.ReadString( 'Geral','PathSalvar'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Logs') ;
     // edtPathSchemas.Text  := Ini.ReadString( 'Geral','PathSchemas'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Schemas\'+GetEnumName(TypeInfo(TpcnVersaoDF), integer(cbVersaoDF.ItemIndex) )) ;

      with ACBrNFe1.Configuracoes.Geral do
       begin
         AtualizarXMLCancelado := Ini.ReadBool(   'Geral','AtualizarXML',True) ;
         ExibirErroSchema      := Ini.ReadBool(   'Geral','ExibirErroSchema',True) ;
         FormatoAlerta         := Ini.ReadString( 'Geral','FormatoAlerta'  ,'TAG:%TAGNIVEL% ID:%ID%/%TAG%(%DESCRICAO%) - %MSG%.') ;//edtFormatoAlerta.Text;
         FormaEmissao          := TpcnTipoEmissao(Ini.ReadInteger( 'Geral','FormaEmissao',0));
         ModeloDF              := TpcnModeloDF(Ini.ReadInteger( 'Geral','ModeloDF',0));
         VersaoDF              := TpcnVersaoDF(Ini.ReadInteger( 'Geral','VersaoDF',0) );
         IdToken      := Ini.ReadString( 'Geral','IdToken'  ,'');//edtIdToken.Text;
         Token        := IdToken;//edtToken.Text;
         Salvar       := Ini.ReadBool(   'Geral','Salvar'      ,True) ;//ckSalvar.Checked;
         PathSalvar   := Ini.ReadString( 'Geral','PathSalvar'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Logs') ;//edtPathLogs.Text;
         PathSchemas  := Ini.ReadString( 'Geral','PathSchemas'  ,PathWithDelim(ExtractFilePath(Application.ExeName))+'Schemas\'+GetEnumName(TypeInfo(TpcnVersaoDF), integer(Ini.ReadInteger( 'Geral','VersaoDF',0)) )) ;//edtPathSchemas.Text;
       end;

   //   cbUF.ItemIndex        := cbUF.Items.IndexOf(Ini.ReadString( 'WebService','UF','BA')) ;
   //   rgTipoAmb.ItemIndex   := Ini.ReadInteger( 'WebService','Ambiente'  ,0) ;
     // cbxVisualizar.Checked  := Ini.ReadBool(    'WebService','Visualizar',False) ;
    //  cbxSalvarSOAP.Checked := Ini.ReadBool(    'WebService','SalvarSOAP',False) ;
   //   cbxAjustarAut.Checked  := Ini.ReadBool(   'WebService','AjustarAut' ,False) ;
      edtAguardar_Text       := Ini.ReadString( 'WebService','Aguardar'  ,'0') ;
      edtTentativas_Text     := Ini.ReadString( 'WebService','Tentativas','5') ;
      edtIntervalo_Text      := Ini.ReadString( 'WebService','Intervalo' ,'0') ;
      edtProxyHost_Text  := Ini.ReadString( 'Proxy','Host'   ,'') ;
      edtProxyPorta_Text := Ini.ReadString( 'Proxy','Porta'  ,'') ;
      edtProxyUser_Text  := Ini.ReadString( 'Proxy','User'   ,'') ;
      edtProxySenha_Text := Ini.ReadString( 'Proxy','Pass'   ,'') ;

      with ACBrNFe1.Configuracoes.WebServices do
       begin
         UF         := Ini.ReadString( 'WebService','UF','BA');//cbUF.Text;
         Ambiente   := StrToTpAmb(Ok,IntToStr(Ini.ReadInteger( 'WebService','Ambiente'  ,0)+1));
         Visualizar := Ini.ReadBool(    'WebService','Visualizar',False) ;;//cbxVisualizar.Checked;
         Salvar     := Ini.ReadBool(    'WebService','SalvarSOAP',False) ;//cbxSalvarSOAP.Checked;
         AjustaAguardaConsultaRet := Ini.ReadBool(   'WebService','AjustarAut' ,False) ;//cbxAjustarAut.Checked;
         if DFeUtil.NaoEstaVazio(edtAguardar_Text)then
            AguardarConsultaRet := DFeUtil.SeSenao(StrToInt(edtAguardar_Text)<1000,StrToInt(edtAguardar_Text)*1000,StrToInt(edtAguardar_Text))
         else
            edtAguardar_Text := IntToStr(AguardarConsultaRet);

         if DFeUtil.NaoEstaVazio(edtTentativas_Text) then
            Tentativas          := StrToInt(edtTentativas_Text)
         else
            edtTentativas_Text := IntToStr(Tentativas);

         if DFeUtil.NaoEstaVazio(edtIntervalo_Text) then
            IntervaloTentativas := DFeUtil.SeSenao(StrToInt(edtIntervalo_Text)<1000,StrToInt(edtIntervalo_Text)*1000,StrToInt(edtIntervalo_Text))
         else
            edtIntervalo_Text := IntToStr(ACBrNFe1.Configuracoes.WebServices.IntervaloTentativas);

         ProxyHost := edtProxyHost_Text;
         ProxyPort := edtProxyPorta_Text;
         ProxyUser := edtProxyUser_Text;
         ProxyPass := edtProxySenha_Text;
       end;

    //  cbxSalvarArqs.Checked      := Ini.ReadBool(   'Arquivos','Salvar'     ,false);
    //  cbxPastaMensal.Checked     := Ini.ReadBool(   'Arquivos','PastaMensal',false);
     // cbxAdicionaLiteral.Checked := Ini.ReadBool(   'Arquivos','AddLiteral' ,false);
     // cbxEmissaoPathNFe.Checked  := Ini.ReadBool(   'Arquivos','EmissaoPathNFe',false);
     // cbxSalvaCCeCancelamentoPathEvento.Checked  := Ini.ReadBool(   'Arquivos','SalvarCCeCanPathEvento',false);
      //cbxSepararPorCNPJ.Checked  := Ini.ReadBool(   'Arquivos','SepararPorCNPJ',false);
      //cbxSepararPorModelo.Checked  := Ini.ReadBool(   'Arquivos','SepararPorModelo',false);
    //  edtPathNFe.Text            := Ini.ReadString( 'Arquivos','PathNFe'    ,'') ;
     // edtPathCan.Text            := Ini.ReadString( 'Arquivos','PathCan'    ,'') ;
     // edtPathInu.Text            := Ini.ReadString( 'Arquivos','PathInu'    ,'') ;
     // edtPathDPEC.Text           := Ini.ReadString( 'Arquivos','PathDPEC'   ,'') ;
     // edtPathCCe.Text            := Ini.ReadString( 'Arquivos','PathCCe'   ,'') ;
//      edtPathEvento.Text         := Ini.ReadString( 'Arquivos','PathEvento','') ;

      with ACBrNFe1.Configuracoes.Arquivos do
       begin
         Salvar           := Ini.ReadBool(   'Arquivos','Salvar'     ,false);//cbxSalvarArqs.Checked;
         PastaMensal      := Ini.ReadBool(   'Arquivos','PastaMensal',false);//cbxPastaMensal.Checked;
         AdicionarLiteral := Ini.ReadBool(   'Arquivos','AddLiteral' ,false);//cbxAdicionaLiteral.Checked;
         EmissaoPathNFe   := Ini.ReadBool(   'Arquivos','EmissaoPathNFe',false);//cbxEmissaoPathNFe.Checked;
         SalvarCCeCanEvento := Ini.ReadBool(   'Arquivos','SalvarCCeCanPathEvento',false);//cbxSalvaCCeCancelamentoPathEvento.Checked;
         SepararPorCNPJ   := Ini.ReadBool(   'Arquivos','SepararPorCNPJ',false);//cbxSepararPorCNPJ.Checked;
         SepararPorModelo := Ini.ReadBool(   'Arquivos','SepararPorModelo',false);//cbxSepararPorModelo.Checked;
         PathNFe  := Ini.ReadString( 'Arquivos','PathNFe'    ,'') ;
         PathCan  := Ini.ReadString( 'Arquivos','PathCan'    ,'') ;//edtPathCan.Text;
         PathCCe  := Ini.ReadString( 'Arquivos','PathCCe'   ,'') ;//edtPathCCe.Text;
         PathInu  := Ini.ReadString( 'Arquivos','PathInu'    ,'') ;//edtPathInu.Text;
         PathDPEC := Ini.ReadString( 'Arquivos','PathDPEC'   ,'') ;//edtPathDPEC.Text;
         PathEvento := Ini.ReadString( 'Arquivos','PathEvento','') ;//edtPathEvento.Text;
       end;

     { edtEmitCNPJ.Text       := Ini.ReadString( 'Emitente','CNPJ'       ,'') ;
      edtEmitIE.Text         := Ini.ReadString( 'Emitente','IE'         ,'') ;
      edtEmitRazao.Text      := Ini.ReadString( 'Emitente','RazaoSocial','') ;
      edtEmitFantasia.Text   := Ini.ReadString( 'Emitente','Fantasia'   ,'') ;
      edtEmitFone.Text       := Ini.ReadString( 'Emitente','Fone'       ,'') ;
      edtEmitCEP.Text        := Ini.ReadString( 'Emitente','CEP'        ,'') ;
      edtEmitLogradouro.Text := Ini.ReadString( 'Emitente','Logradouro' ,'') ;
      edtEmitNumero.Text     := Ini.ReadString( 'Emitente','Numero'     ,'') ;
      edtEmitComp.Text       := Ini.ReadString( 'Emitente','Complemento','') ;
      edtEmitBairro.Text     := Ini.ReadString( 'Emitente','Bairro'     ,'') ;
      edtEmitCodCidade.Text  := Ini.ReadString( 'Emitente','CodCidade'  ,'') ;
      edtEmitCidade.Text     :=Ini.ReadString( 'Emitente','Cidade'     ,'') ;
      edtEmitUF.Text         := Ini.ReadString( 'Emitente','UF'         ,'') ;

      edtSmtpHost.Text      := Ini.ReadString( 'Email','Host'   ,'') ;
      edtSmtpPort.Text      := Ini.ReadString( 'Email','Port'   ,'') ;
      edtSmtpUser.Text      := Ini.ReadString( 'Email','User'   ,'') ;
      edtSmtpPass.Text      := Ini.ReadString( 'Email','Pass'   ,'') ;
      edtEmailAssunto.Text  := Ini.ReadString( 'Email','Assunto','') ;
      cbEmailSSL.Checked    := Ini.ReadBool(   'Email','SSL'    ,False) ;
      StreamMemo := TMemoryStream.Create;
      Ini.ReadBinaryStream( 'Email','Mensagem',StreamMemo) ;
      mmEmailMsg.Lines.LoadFromStream(StreamMemo);
      StreamMemo.Free;
      }
     // rgTipoDanfe.ItemIndex     := Ini.ReadInteger( 'DANFE','Tipo'       ,0) ;
     // edtLogoMarca.Text         := Ini.ReadString( 'DANFE','LogoMarca'   ,'') ;
      if ACBrNFe1.DANFE <> nil then
       begin
         ACBrNFe1.DANFE.TipoDANFE  := StrToTpImp(OK,IntToStr(Ini.ReadInteger( 'DANFE','Tipo'       ,0) +1));
         ACBrNFe1.DANFE.Logo       := Ini.ReadString( 'DANFE','LogoMarca'   ,'') ;//edtLogoMarca.Text;
       end;
  finally
     Ini.Free ;
  end;





end;




end.
