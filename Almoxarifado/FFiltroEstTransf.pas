unit FFiltroEstTransf;

interface

uses

  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ActnList, NumEdit, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls,
  Db, DBctrls, DBGrids, funcoes_obj, NtableAdo, System.JSON,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  System.Variants,
  funcoes_NovoSelecao, funcoes_estoque, ADODB, funcoes_uti, funcoes_server,
  DBXJSON,funcoes_uti_API;
//

type
  TFrmFiltroEstTransf = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbPesqMaterial: TComboBox;
    DsSaidaEntrada: TDataSource;
    cbInconsistencia: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure dtData2Enter(Sender: TObject);
    procedure sbRecalculaClick(Sender: TObject);
    procedure tblLocalSaiCODGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

  private
    Dataref: TDate;

    procedure MonteGrids;

    procedure tblEstMOvBeforePost(DataSet: TDataSet);
    procedure tblEstMOvBeforeDelete(DataSet: TDataSet);
    procedure tblEstMOvAfterPost(DataSet: TDataSet);
    procedure tblNewRecord(DataSet: TDataSet);

    function GraveDoisemUm(DataSet: TDataSet; tablename: string;
      diretorio: string): Boolean;
    function AltereDoisemUm(DataSet: TDataSet; tablename: string;
      diretorio: string): Boolean;
    function DeleteDoisemUm(DataSet: TDataSet; tablename: string;
      diretorio: string): Boolean;
    function PegueDadoCampo(ofield: TField): string;

    { Private declarations }

  public
    { Public declarations }
    oPesquisa: TPesquisa;
    oSaidaEntrada: TAdoFiltroEspecial;
    adoSaidaEntrada: TadoDataSet;

    adoMovestGenerico: TadoDataSet;
    AdoSaldoDeposito: TadoDataSet;
    // ListaDepositoSdo: TStringList;
    procedure FiltrosaidaEntrada(tdata1, tdata2: TDateTime);
  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): Boolean;

var
  FrmFiltroEstTransf: TFrmFiltroEstTransf;

implementation

uses U_dmadoFinan, FTransfEst; // DmTrabalho,

{$R *.DFM}

procedure TFrmFiltroEstTransf.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;
  i: integer;
  objdeposito: TDepositoSdo;
  guarde: TObjDoc;
begin
  Dataref := strtodate('01/01/2000');

  AdoSaldoDeposito := TadoDataSet.Create(self);

  dmadofinan.AtualQuery('CADEST');

  with dmadofinan.qrCadMat do
  begin
    filtered := false;
    dmadofinan.qrCadMat.Sort := 'DESCR';
    First;
    while not eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := FieldbyName('COD').asString;
      cbPesqMaterial.Items.AddObject(FieldbyName('DESCR').asString, guarde);
      Next;
    end;
    dmadofinan.qrCadMat.Sort := '';
    First;
    // active := false;
  end;

  // irá ser util pra listar os campos da tabela movest
  adoMovestGenerico := TadoDataSet.Create(self);
  adoMovestGenerico := DevolveQuery('SELECT * FROM MOVEST WHERE ID = null',
    dmadofinan.PATH_TRABALHO, '', adoMovestGenerico);

  adoSaidaEntrada := TadoDataSet.Create(self);
  with adoSaidaEntrada do
  begin
    // Name := 'TP';

    with FieldDefs do
    begin
      Clear;
      Add('COD', ftString, 4, false);
      Add('DATA', ftDate, 0, false);
      Add('DEPOSITOSAI', ftString, 2, false);
      Add('DEPOSITOENT', ftString, 2, false);
      Add('ID_SAI', ftInteger, 0, false);
      Add('ID_ENT', ftInteger, 0, false);
      Add('QUANT', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao criar Tabela Temporaria');
      Destroy;
      exit;
    end;
  end;

  // adoSaidaEntrada.DataSetField.
  oSaidaEntrada := TAdoFiltroEspecial.Create(self);
  with oSaidaEntrada do
  begin
    // oTable.Name := 'TabSai';
    oTable := adoSaidaEntrada;
    DsSaidaEntrada.DataSet := oTable;
    oTable.BeforePost := tblEstMOvBeforePost;

    oTable.BeforeDelete := tblEstMOvBeforeDelete;
    oTable.AfterPost := tblEstMOvAfterPost;

    oTable.OnNewRecord := tblNewRecord;

  end;

  // DecodeDate(Date,Ano,Mes,Dia);

  // Dia := 1;
  dtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  dtData2.Date := ultimoDiaMes(Date);
  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
  oPesquisa.width := self.width - 2;
  oPesquisa.Height := self.Height - oPesquisa.Top - 2;
  // ListaDepositoSdo := SaldosEstoqueDeposito(self);
  MonteGrids();
end;

procedure TFrmFiltroEstTransf.FormDestroy(Sender: TObject);
begin

  AdoSaldoDeposito.Destroy;
  oPesquisa.Destroy;
  // oCadEst.Destroy;
  oSaidaEntrada.Destroy;
  adoMovestGenerico.Destroy;
  // adoSaidaEntrada.Destroy;
end;

function TFrmFiltroEstTransf.PegueDadoCampo(ofield: TField): string;
var
  dado: string;
  i: integer;
  tipo: TFieldType;
begin

  dado := VarToStr(ofield.Value);
  tipo := ofield.DataType;
  case tipo of
    ftDate, ftDateTime:
      begin
        if (dado = '00:00:00') then
          dado := 'CTOD('''')'
        else
        begin
          dado := copy(dado, 1, 10);
          dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
            strtodate(dado)) + ''')';
        end;
      end;
    ftString, ftWideString, ftMemo:
      dado := QuotedStr(dado);
    ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle, ftcurrency:
      if (Pos(',', dado) <> 0) then
      begin
        dado := SubstituaVirgula(dado);
      end
      else if (trim(dado) = '') then
        dado := '0'
      else
        dado := dado;
    ftBoolean:
      if (dado = 'False') then
        dado := '0'
      else
        dado := '1'
        // ftBlob: Fields[i].newvalue := '';//Result := ftBlob;
  end;
  result := dado;

end;

function TFrmFiltroEstTransf.GraveDoisemUm(DataSet: TDataSet; tablename: string;
  diretorio: string): Boolean;
var
  str, str2, script: string;
  arrayjson: TJSONARRAY;
  tid: integer;
  campos, virgula, dado: string;
  i: integer;
  tipo: TFieldType;
begin
  tid := 1;
  str := 'Select MAX(ID)  from MOVEST';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.Size > 0) then
  begin
    tid := strtoInt(arrayjson.Get(0).Value) + 1;
  end;
  DataSet.FieldbyName('ID_SAI').AsInteger := tid;
  DataSet.FieldbyName('ID_ENT').AsInteger := tid + 1;

  adoMovestGenerico.Insert;
  adoMovestGenerico.FieldbyName('ID').AsInteger := DataSet.FieldbyName('ID_SAI')
    .AsInteger;
  adoMovestGenerico.FieldbyName('DATA').AsDateTime :=
    DataSet.FieldbyName('DATA').AsDateTime;
  adoMovestGenerico.FieldbyName('QUANT').AsFloat :=
    DataSet.FieldbyName('QUANT').AsFloat;
  adoMovestGenerico.FieldbyName('COD').asString :=
    DataSet.FieldbyName('COD').asString;
  adoMovestGenerico.FieldbyName('DEPOSITO').asString :=
    DataSet.FieldbyName('DEPOSITOSAI').asString;
  adoMovestGenerico.FieldbyName('TIPO').asString := 'S';
  adoMovestGenerico.FieldbyName('TIPO2').asString := 'T';

  str := ConstruaInclusao(adoMovestGenerico, 'MOVEST');

  adoMovestGenerico.FieldbyName('ID').AsInteger := DataSet.FieldbyName('ID_ENT')
    .AsInteger;
  adoMovestGenerico.FieldbyName('DEPOSITO').asString :=
    DataSet.FieldbyName('DEPOSITOENT').asString;
  adoMovestGenerico.FieldbyName('TIPO').asString := 'E';
  str2 := ConstruaInclusao(adoMovestGenerico, 'MOVEST');

  adoMovestGenerico.Cancel;

  try
    GenericoAdoEdite(str, diretorio);
  except
    ShowMessage('Erro Inserção registros');
  end;

  try

    GenericoAdoEdite(str2, diretorio);
  except
    ShowMessage('Erro Inserção registros');
  end;

end;

function TFrmFiltroEstTransf.AltereDoisemUm(DataSet: TDataSet;
  tablename: string; diretorio: string): Boolean;
var
  str, str2, script: string;
  arrayjson: TJSONARRAY;
  tid: integer;
  campos, virgula, dado: string;
  i: integer;
  tipo: TFieldType;
  altstr, altstr2: string;
begin
  tid := 0;
  if (DataSet.FieldbyName('ID_ENT').AsInteger = 0) or
    (DataSet.FieldbyName('ID_SAI').AsInteger = 0) then
  begin
    tid := 1;
    str := 'Select MAX(ID)  from MOVEST';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
      tid := strtoInt(arrayjson.Get(0).Value) + 1;

  end;

  altstr := 'UPDATE ' + tablename + ' SET ';
  // ,COD,DEPOSITO,TIPO,TIPO2) VALUES (';

  dado := PegueDadoCampo(DataSet.FieldbyName('DATA'));
  altstr := altstr + 'DATA = ' + dado + ', ';

  dado := PegueDadoCampo(DataSet.FieldbyName('COD'));
  altstr := altstr + 'COD = ' + dado + ', ';
  dado := PegueDadoCampo(DataSet.FieldbyName('QUANT'));
  altstr := altstr + 'QUANT = ' + dado + ', ';

  dado := PegueDadoCampo(DataSet.FieldbyName('DEPOSITOSAI'));
  altstr := altstr + 'DEPOSITO = ' + dado;
  dado := PegueDadoCampo(DataSet.FieldbyName('ID_SAI'));
  altstr := altstr + ' WHERE ID = ' + dado;

  altstr2 := 'UPDATE ' + tablename + ' SET ';
  dado := PegueDadoCampo(DataSet.FieldbyName('DATA'));
  altstr2 := altstr2 + 'DATA = ' + dado + ', ';
  dado := PegueDadoCampo(DataSet.FieldbyName('COD'));
  altstr2 := altstr2 + 'COD = ' + dado + ', ';
  dado := PegueDadoCampo(DataSet.FieldbyName('QUANT'));
  altstr2 := altstr2 + 'QUANT = ' + dado + ', ';
  dado := PegueDadoCampo(DataSet.FieldbyName('DEPOSITOENT'));
  altstr2 := altstr2 + 'DEPOSITO = ' + dado;
  dado := PegueDadoCampo(DataSet.FieldbyName('ID_ENT'));
  altstr2 := altstr2 + ' WHERE ID = ' + dado;

  // caso de excessão falta do lançamento par de entrada ...
  if (DataSet.FieldbyName('ID_ENT').AsInteger = 0) then
  begin
    altstr2 := '';
    DataSet.FieldbyName('ID_ENT').AsInteger := tid;
    adoMovestGenerico.Insert;
    adoMovestGenerico.FieldbyName('DATA').AsDateTime :=
      DataSet.FieldbyName('DATA').AsDateTime;
    adoMovestGenerico.FieldbyName('QUANT').AsFloat :=
      DataSet.FieldbyName('QUANT').AsFloat;
    adoMovestGenerico.FieldbyName('COD').asString :=
      DataSet.FieldbyName('COD').asString;
    adoMovestGenerico.FieldbyName('DEPOSITO').asString :=
      DataSet.FieldbyName('DEPOSITOENT').asString;
    adoMovestGenerico.FieldbyName('TIPO').asString := 'E';
    adoMovestGenerico.FieldbyName('TIPO2').asString := 'T';
    adoMovestGenerico.FieldbyName('ID').AsInteger :=
      DataSet.FieldbyName('ID_ENT').AsInteger;
    str2 := ConstruaInclusao(adoMovestGenerico, 'MOVEST');
    adoMovestGenerico.Cancel;
    try
      GenericoAdoEdite(altstr, diretorio);
    except
      ShowMessage('Erro Alteração registros');
    end;
    try
      GenericoAdoEdite(str2, diretorio);
    except
      ShowMessage('Erro Inclusão Entrada');
    end;
  end
  else if (DataSet.FieldbyName('ID_SAI').AsInteger = 0) then
  begin
    altstr := '';
    DataSet.FieldbyName('ID_SAI').AsInteger := tid;
    adoMovestGenerico.Insert;
    adoMovestGenerico.FieldbyName('DATA').AsDateTime :=
      DataSet.FieldbyName('DATA').AsDateTime;
    adoMovestGenerico.FieldbyName('QUANT').AsFloat :=
      DataSet.FieldbyName('QUANT').AsFloat;
    adoMovestGenerico.FieldbyName('COD').asString :=
      DataSet.FieldbyName('COD').asString;
    adoMovestGenerico.FieldbyName('DEPOSITO').asString :=
      DataSet.FieldbyName('DEPOSITOSAI').asString;
    adoMovestGenerico.FieldbyName('TIPO').asString := 'S';
    adoMovestGenerico.FieldbyName('TIPO2').asString := 'T';
    adoMovestGenerico.FieldbyName('ID').AsInteger :=
      DataSet.FieldbyName('ID_SAI').AsInteger;
    str := ConstruaInclusao(adoMovestGenerico, 'MOVEST');
    adoMovestGenerico.Cancel;
    try
      GenericoAdoEdite(altstr2, diretorio);
    except
      ShowMessage('Erro Alteração registros');
    end;
    try
      GenericoAdoEdite(str, diretorio);
    except
      ShowMessage('Erro Inclusão Entrada');
    end;
  end
  else
  begin
    try
      script :=   altstr +';'+
        altstr2;
      GenericoAdoEdite(script, diretorio);
    except
      ShowMessage('Erro Alteração registros');
    end;
  end;
end;

function TFrmFiltroEstTransf.DeleteDoisemUm(DataSet: TDataSet;
  tablename, diretorio: string): Boolean;
var
  str, str2, script: string;
  dado: string;
begin
  str := 'DELETE FROM ' + tablename;
  dado := PegueDadoCampo(DataSet.FieldbyName('ID_SAI'));

  str := str + ' WHERE ID = ' + dado;

  str2 := 'DELETE FROM ' + tablename;

  if DataSet.FieldbyName('ID_ENT').AsInteger = 0 then
  begin
    try
      script := 'execscript(' + '[' + str + ']+CHR(13)+CHR(10))';
      GenericoAdoEdite(script, diretorio);
    except
      ShowMessage('Erro ao Deletar registros');
    end;
  end
  else
  begin
    dado := PegueDadoCampo(DataSet.FieldbyName('ID_ENT'));
    str2 := str2 + ' WHERE ID = ' + dado;
    try
      script :=   str + ';'+  str2;
      GenericoAdoEdite(script, diretorio);
    except
      ShowMessage('Erro ao Deletar registros');
    end;
  end;
end;

procedure TFrmFiltroEstTransf.tblEstMOvBeforePost(DataSet: TDataSet);
var
  str: string;
  arrayjson: TJSONARRAY;
  tid: integer;
begin
  if (DataSet.FieldbyName('COD').asString = '') or
    (DataSet.FieldbyName('DEPOSITOSAI').asString = '') or
    (DataSet.FieldbyName('DEPOSITOENT').asString = '') then
  begin
    ShowMessage('Dados Incompletos');
    abort;
  end;
  if (DataSet.FieldbyName('DATA').AsDateTime = DataVazia()) or
    (DataSet.FieldbyName('DATA').AsDateTime < strtodate('01/01/2000')) or
    (DataSet.FieldbyName('DATA').AsDateTime > (Date + 100)) then
  begin
    if not(MessageDlg('Data Fora do Padrão.Confirma?', mtConfirmation,
      [mbYes, mbNo], 0) = mrNo) then
    begin
      DataSet.Cancel;
      abort;
      exit;
    end;
  end;
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
    exit;
  end;
  str := '';
  if DataSet.State in [dsInsert] then
  begin
    GraveDoisemUm(DataSet, 'MOVEST', dmadofinan.PATH_ESCRITOR);
  end
  else
    AltereDoisemUm(DataSet, 'MOVEST', dmadofinan.PATH_ESCRITOR);
end;

procedure TFrmFiltroEstTransf.tblEstMOvAfterPost(DataSet: TDataSet);
//

var
  filtro, str: string;
  adoEsteSaldo: TadoDataSet;
begin
//  filtro := '( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOSAI')
 //   .asString) + ') ' + ' OR (DEPOSITO = ' +
  //  QuotedStr(DataSet.FieldbyName('DEPOSITOSAI').asString) + ') ) ' + ' AND ' +
   // '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ';

   filtro := ' ( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOSAI')
    .asString) + ') '  + ' AND ' +
    '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ) '+
   ' OR   ( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOENT')
        .asString) + ') '  + ' AND ' +
       '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ) ';



  adoEsteSaldo := TadoDataSet.Create(self);
  str := 'SELECT movest.deposito, movest.cod ,' +
    ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
    ' FROM movest where ' + filtro + ' AND ' + ' movest.DATA >= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', Dataref)) + ') ' +
    ' AND movest.DATA <= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', Date))
    + ') ' + '  GROUP BY deposito, movest.cod  ';

  adoEsteSaldo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoEsteSaldo);
  if adoEsteSaldo.RecordCount = 0 then
    exit;

  while (not adoEsteSaldo.eof) do
  begin
    filtro := '(DEPOSITO = ' + QuotedStr(adoEsteSaldo.FieldbyName('DEPOSITO')
      .asString) + ') ' + 'AND (COD = ' +
      QuotedStr(adoEsteSaldo.FieldbyName('COD').asString) + ') ';
    AdoSaldoDeposito.Filter := filtro;
    AdoSaldoDeposito.filtered := true;
    if AdoSaldoDeposito.RecordCount > 0 then
    begin
      AdoSaldoDeposito.Edit;
      AdoSaldoDeposito.FieldbyName('TOTQUANT').AsFloat :=
        adoEsteSaldo.FieldbyName('TOTQUANT').AsFloat;
      AdoSaldoDeposito.Post;
    end;
    AdoSaldoDeposito.filtered := false;
    adoEsteSaldo.Next;
  end;
  { ListaDepositoSdo := AtualizeEsteSaldo(self, DataSet.FieldbyName('DEPOSITOSAI')
    .asString, DataSet.FieldbyName('COD').asString, ListaDepositoSdo);
    ListaDepositoSdo := AtualizeEsteSaldo(self, DataSet.FieldbyName('DEPOSITOENT')
    .asString, DataSet.FieldbyName('COD').asString, ListaDepositoSdo);
  }

end;

procedure TFrmFiltroEstTransf.tblEstMOvBeforeDelete(DataSet: TDataSet);
var
  i: integer;
  filtro: string;
  // objdeposito: TDepositoSdo;
  str: string;
begin
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    abort;
    exit;
  end;
 // filtro := '( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOSAI')
  //  .asString) + ') ' + ' OR (DEPOSITO = ' +
   // QuotedStr(DataSet.FieldbyName('DEPOSITOSAI').asString) + ') ) ' + ' AND ' +
   // '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ';


filtro := '( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOSAI')
    .asString) + ') '  + ' AND ' +
    '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ) '+
   ' OR   ( (DEPOSITO = ' + QuotedStr(DataSet.FieldbyName('DEPOSITOENT')
        .asString) + ') '  + ' AND ' +
       '(COD = ' + QuotedStr(DataSet.FieldbyName('COD').asString) + ') ) ';




  AdoSaldoDeposito.Filter := filtro;
  AdoSaldoDeposito.filtered := true;
  if AdoSaldoDeposito.RecordCount > 0 then
  begin
    while (not AdoSaldoDeposito.eof) do
    begin
      AdoSaldoDeposito.Edit;
      if (AdoSaldoDeposito.FieldbyName('DEPOSITO')
        .asString = DataSet.FieldbyName('DEPOSITOSAI').asString) then
      begin
        AdoSaldoDeposito.FieldbyName('TOTQUANT').AsFloat :=
          AdoSaldoDeposito.FieldbyName('TOTQUANT').AsFloat +
          DataSet.FieldbyName('QUANT').AsFloat;
      end
      else if (AdoSaldoDeposito.FieldbyName('DEPOSITO')
        .asString = DataSet.FieldbyName('DEPOSITOENT').asString) then
      begin
        AdoSaldoDeposito.FieldbyName('TOTQUANT').AsFloat :=
          AdoSaldoDeposito.FieldbyName('TOTQUANT').AsFloat -
          DataSet.FieldbyName('QUANT').AsFloat;
      end;
      AdoSaldoDeposito.Post;
      AdoSaldoDeposito.Next;
    end;
  end;
  AdoSaldoDeposito.filtered := false;

  { i := ListaDepositoSdo.IndexOf(DataSet.FieldbyName('DEPOSITOSAI').asString +
    DataSet.FieldbyName('COD').asString);
    if (i <> -1) then
    begin
    objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);
    objdeposito.Saida := objdeposito.Saida - DataSet.FieldbyName
    ('QUANT').AsFloat;
    objdeposito.Saldo := objdeposito.Entrada - objdeposito.Saida;
    ListaDepositoSdo.Objects[i] := objdeposito;
    end;
    i := ListaDepositoSdo.IndexOf(DataSet.FieldbyName('DEPOSITOENT').asString +
    DataSet.FieldbyName('COD').asString);
    if (i <> -1) then
    begin
    objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);
    objdeposito.Entrada := objdeposito.Entrada - DataSet.FieldbyName
    ('QUANT').AsFloat;
    objdeposito.Saldo := objdeposito.Entrada - objdeposito.Saida;
    ListaDepositoSdo.Objects[i] := objdeposito;
    end; }

  DeleteDoisemUm(DataSet, 'MOVEST', dmadofinan.PATH_ESCRITOR);
end;

{ procedure TFrmFiltroEstTransf.FiltrosaidaEntrada(tdata1, tdata2: TDateTime);
  var
  datastring, str: string;
  i, id_repetido: integer;
  adoVerifica: TadoDataSet;
  quantNotify: TFieldNotifyEvent;
  depositoentNotify, depositosaiNotify: TFieldNotifyEvent;
  matNotify: TFieldNotifyEvent;
  begin

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
  datastring := datastring + ' AND ';

  datastring := datastring + ' (m.DATA >= CTOD(''' +
  FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') ) AND  ' +
  '(m.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) +
  ''') ) AND ' + ' (m.TIPO2 = ''T'') AND (m.TIPO = ''S'') AND ' +
  ' (m.COD <> '''') AND (m.DEPOSITO <> '''') ';

  str := 'SELECT  m.cod as COD , m.data as DATA, m.DEPOSITO AS DEPOSITOSAI,' +
  'iif((m1.DEPOSITO <> ''''), m1.DEPOSITO,SPACE(2)) AS DEPOSITOENT,' +
  '  m.id AS ID_SAI, m1.id AS ID_ENT, m.quant as QUANT ' +
  ' FROM   movest m LEFT OUTER JOIN movest m1 ON ((m.COD = m1.COD) ' +
  ' AND (m.QUANT = m1.QUANT) AND ' + ' (m.DATA = m1.DATA)  ' +
  ' AND (m.TIPO2 = m1.TIPO2)  ' + ' AND (m.TIPO <> m1.TIPO) ) ' + 'WHERE ' +
  datastring + ' ORDER BY m.data ';
  adoSaidaEntrada := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  adoSaidaEntrada);

  if cbInconsistencia.Checked then
  begin
  // Verifica se Existe alguma transferencia solta de entrada sem saida!!!
  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
  datastring := datastring + ' AND ';

  datastring := datastring + ' (m.DATA >= CTOD(''' +
  FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') ) AND  ' +
  '(m.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) +
  ''') ) AND ' + ' (m.TIPO2 = ''T'') AND (m.TIPO = ''E'') AND ' +
  ' (m.COD <> '''') AND (m.DEPOSITO <> '''') ';

  str := 'SELECT  m.cod as COD , m.data as DATA, m.DEPOSITO AS DEPOSITOENT,' +
  'iif((m1.DEPOSITO <> ''''), m1.DEPOSITO,SPACE(2)) AS DEPOSITOSAI,' +
  '  m.id AS ID_ENT,m1.id AS ID_SAI, m.quant as QUANT ' +
  ' FROM   movest m LEFT OUTER JOIN movest m1 ON ((m.COD = m1.COD) ' +
  ' AND (m.QUANT = m1.QUANT) AND ' + ' (m.DATA = m1.DATA)  ' +
  ' AND (m.TIPO2 = m1.TIPO2)  ' + ' AND (m.TIPO <> m1.TIPO) ) ' + 'WHERE ' +
  datastring + ' ORDER BY m.data ';

  adoVerifica := TadoDataSet.Create(self);
  adoVerifica := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoVerifica);
  // adoVerifica.Last;

  // caso em que uma saida pega como duas entradas
  // adoVerifica.Sort := 'ID_ENT';
  //id_repetido := 0;
  //adoVerifica.First;





  adoVerifica.Filter := 'ID_SAI = NULL';
  adoVerifica.filtered := true;
  if adoVerifica.RecordCount > 0 then
  begin
  adoSaidaEntrada.BeforePost := nil;
  adoSaidaEntrada.AfterPost := nil;
  adoSaidaEntrada.OnNewRecord := nil;
  quantNotify := nil;
  depositoentNotify := nil;
  depositosaiNotify := nil;
  matNotify := nil;
  if Assigned(adoSaidaEntrada.FieldbyName('QUANT').OnValidate) then
  begin
  quantNotify := adoSaidaEntrada.FieldbyName('QUANT').OnValidate;
  adoSaidaEntrada.FieldbyName('QUANT').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate) then
  begin
  depositoentNotify := adoSaidaEntrada.FieldbyName('DEPOSITOENT')
  .OnValidate;
  adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate) then
  begin
  depositosaiNotify := adoSaidaEntrada.FieldbyName('DEPOSITOSAI')
  .OnValidate;
  adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('COD').OnValidate) then
  begin
  matNotify := adoSaidaEntrada.FieldbyName('COD').OnValidate;
  adoSaidaEntrada.FieldbyName('COD').OnValidate := nil;
  end;

  while not adoVerifica.eof do
  begin
  adoSaidaEntrada.Insert;
  for i := 0 to adoVerifica.FieldCount - 1 do
  begin
  adoSaidaEntrada.FieldbyName(adoVerifica.Fields[i].FieldName).Value :=
  adoVerifica.FieldbyName(adoVerifica.Fields[i].FieldName).Value;
  end;
  adoSaidaEntrada.Post;
  adoVerifica.Next;
  end;
  adoSaidaEntrada.BeforePost := tblEstMOvBeforePost;
  adoSaidaEntrada.AfterPost := tblEstMOvAfterPost;
  adoSaidaEntrada.OnNewRecord := tblNewRecord;
  if Assigned(quantNotify) then
  adoSaidaEntrada.FieldbyName('QUANT').OnValidate := quantNotify;
  if Assigned(matNotify) then
  adoSaidaEntrada.FieldbyName('COD').OnValidate := matNotify;
  if Assigned(depositoentNotify) then
  adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate :=
  depositoentNotify;
  if Assigned(depositosaiNotify) then
  adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate :=
  depositosaiNotify;

  end;
  end;
  adoSaidaEntrada.Sort := 'DATA';
  adoSaidaEntrada.First;

  with oSaidaEntrada do
  begin
  oTable.EnableControls;
  oTable.First;
  end;

  end;
}

procedure TFrmFiltroEstTransf.FiltrosaidaEntrada(tdata1, tdata2: TDateTime);
var
  datastring, str: string;
  i, id_repetido: integer;
  adoVerifica: TadoDataSet;
  quantNotify: TFieldNotifyEvent;
  depositoentNotify, depositosaiNotify: TFieldNotifyEvent;
  matNotify: TFieldNotifyEvent;
begin

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  datastring := datastring + ' (m.DATA >= CTOD(''' +
    FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') ) AND  ' +
    '(m.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) +
    ''') ) AND ' + ' (m.TIPO2 = ''T'') AND (m.TIPO = ''S'') AND ' +
    ' (m.COD <> '''') AND (m.DEPOSITO <> '''') ';

  str := 'SELECT  m.cod as COD , m.data as DATA, m.DEPOSITO AS DEPOSITOSAI,' +
    ' SPACE(2) AS DEPOSITOENT,' +
    '  m.id AS ID_SAI, 0 AS ID_ENT, m.quant as QUANT ' + ' FROM   movest m ' +
    'WHERE ' + datastring + ' ORDER BY m.data ';

  adoSaidaEntrada := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    adoSaidaEntrada);

  // Verifica se Existe alguma transferencia solta de entrada sem saida!!!
  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  datastring := datastring + ' (m.DATA >= CTOD(''' +
    FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') ) AND  ' +
    '(m.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) +
    ''') ) AND ' + ' (m.TIPO2 = ''T'') AND (m.TIPO = ''E'') AND ' +
    ' (m.COD <> '''') AND (m.DEPOSITO <> '''') ';

  str := 'SELECT  m.cod as COD , m.data as DATA, m.DEPOSITO AS DEPOSITOENT,' +
    ' SPACE(2) AS DEPOSITOSAI, ' +
    '  m.id AS ID_ENT,0 AS ID_SAI, m.quant as QUANT ' + ' FROM   movest m ' +
    'WHERE ' + datastring + ' ORDER BY m.data ';

  adoVerifica := TadoDataSet.Create(self);
  adoVerifica := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoVerifica);
  // adoVerifica.Last;

  // caso em que uma saida pega como duas entradas
  // adoVerifica.Sort := 'ID_ENT';
  // id_repetido := 0;
  // adoVerifica.First;

  adoSaidaEntrada.BeforePost := nil;
  adoSaidaEntrada.AfterPost := nil;
  adoSaidaEntrada.OnNewRecord := nil;
  quantNotify := nil;
  depositoentNotify := nil;
  depositosaiNotify := nil;
  matNotify := nil;
  if Assigned(adoSaidaEntrada.FieldbyName('QUANT').OnValidate) then
  begin
    quantNotify := adoSaidaEntrada.FieldbyName('QUANT').OnValidate;
    adoSaidaEntrada.FieldbyName('QUANT').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate) then
  begin
    depositoentNotify := adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate;
    adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate) then
  begin
    depositosaiNotify := adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate;
    adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate := nil;
  end;
  if Assigned(adoSaidaEntrada.FieldbyName('COD').OnValidate) then
  begin
    matNotify := adoSaidaEntrada.FieldbyName('COD').OnValidate;
    adoSaidaEntrada.FieldbyName('COD').OnValidate := nil;
  end;

  adoSaidaEntrada.First;
  while not adoSaidaEntrada.eof do
  begin
    adoVerifica.Filter := '(COD = ' +
      QuotedStr(adoSaidaEntrada.FieldbyName('COD').asString) + ') AND ' +
      '(DEPOSITOENT <> ' + QuotedStr(adoSaidaEntrada.FieldbyName('DEPOSITOSAI')
      .asString) + ') AND ' + '(QUANT = ' +
      SubstituaVirgula(adoSaidaEntrada.FieldbyName('QUANT').asString) + ') AND '
    // + '(ID_SAI = 0) AND '
      + ' (DATA = #' + FormatDateTime('dd/mm/yyyy',
      adoSaidaEntrada.FieldbyName('DATA').AsDateTime) + '#) ';

    if (adoSaidaEntrada.FieldbyName('COD').asString = ' 156') then
      i := 1;
    adoVerifica.filtered := true;
    if adoVerifica.RecordCount > 0 then
    begin
      adoSaidaEntrada.Edit;
      adoSaidaEntrada.FieldbyName('DEPOSITOENT').asString :=
        adoVerifica.FieldbyName('DEPOSITOENT').asString;
      adoSaidaEntrada.FieldbyName('ID_ENT').AsInteger :=
        adoVerifica.FieldbyName('ID_ENT').AsInteger;
      adoSaidaEntrada.Post;
      adoVerifica.Delete;
      { adoVerifica.edit;
        AdoVerifica.FieldByName('ID_SAI').AsInteger := 1;
        adoVerifica.Post;
        adoVerifica.Filtered := false; }
    end;
    adoSaidaEntrada.Next;
  end;

  adoVerifica.filtered := false;
  if adoVerifica.RecordCount > 0 then
  begin
    while not adoVerifica.eof do
    begin
      adoSaidaEntrada.Insert;
      for i := 0 to adoVerifica.FieldCount - 1 do
      begin
        adoSaidaEntrada.FieldbyName(adoVerifica.Fields[i].FieldName).Value :=
          adoVerifica.FieldbyName(adoVerifica.Fields[i].FieldName).Value;
      end;
      adoSaidaEntrada.Post;
      adoVerifica.Next;
    end;

  end;

  adoSaidaEntrada.BeforePost := tblEstMOvBeforePost;
  adoSaidaEntrada.AfterPost := tblEstMOvAfterPost;
  adoSaidaEntrada.OnNewRecord := tblNewRecord;
  if Assigned(quantNotify) then
    adoSaidaEntrada.FieldbyName('QUANT').OnValidate := quantNotify;
  if Assigned(matNotify) then
    adoSaidaEntrada.FieldbyName('COD').OnValidate := matNotify;
  if Assigned(depositoentNotify) then
    adoSaidaEntrada.FieldbyName('DEPOSITOENT').OnValidate := depositoentNotify;
  if Assigned(depositosaiNotify) then
    adoSaidaEntrada.FieldbyName('DEPOSITOSAI').OnValidate := depositosaiNotify;

  adoSaidaEntrada.Sort := 'DATA';
  adoSaidaEntrada.First;

  with oSaidaEntrada do
  begin
    oTable.EnableControls;
    oTable.First;
  end;

end;

procedure TFrmFiltroEstTransf.sbConsultaClick(Sender: TObject);

var
  i, ind, num: integer;

  tret: Boolean;
  tlit: string;
  str: string;
begin

  str := 'SELECT movest.deposito, movest.cod ,cadest.DESCRI as descricao, cadest.unid,'
    + ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
    ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
    ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', Dataref)) +
    ') ' + ' AND movest.DATA <= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', Date)) + ') ' +
    '  GROUP BY deposito, movest.cod,cadest.DESCRI,cadest.unid  ORDER BY deposito, movest.cod ';

  AdoSaldoDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    AdoSaldoDeposito);

  oSaidaEntrada.oTable.DisableControls;
  FiltrosaidaEntrada(dtData1.Date, dtData2.Date);
  oSaidaEntrada.oTable.EnableControls;
  if FrmTransfEst <> nil then
  begin
    FrmTransfEst.recomece := true;
  end;
  _OpenWindow(TFrmTransfEst, FrmTransfEst);
end;

procedure TFrmFiltroEstTransf.MonteGrids;
var
  campo: TField;
begin

  with oSaidaEntrada do
  begin

    campo := oTable.FindField('COD');
    if campo <> nil then
    begin
      campo.OnGetText := tblLocalSaiCODGetText; // tblModeloCodGetText;
    end;

    campos.Clear;
    campos.Add('Data');
    campos.Cabecalho[campos.Count - 1] := 'Data';
    campos.Tamanho[campos.Count - 1] := 14;

    campos.Add('DEPOSITOSAI');
    campos.Cabecalho[campos.Count - 1] := 'Dep. Saida';
    campos.Tamanho[campos.Count - 1] := 20;

    campos.Add('DEPOSITOENT');
    campos.Cabecalho[campos.Count - 1] := 'Dep. Entrada';
    campos.Tamanho[campos.Count - 1] := 20;

    campos.Add('COD');
    campos.Cabecalho[campos.Count - 1] := 'Material';
    campos.Tamanho[campos.Count - 1] := 35;

    campos.Add('QUANT');
    campos.Cabecalho[campos.Count - 1] := 'Quantidade';
    campos.Soma[campos.Count - 1] := true;
  end;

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

procedure TFrmFiltroEstTransf.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Geral'] = nil then
    exit;

  with oPesquisa.Pagina['Geral'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).Parent := self;
          TWinControl(oEdite[i, j]).visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TFrmFiltroEstTransf.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin

  if oPesquisa.Pagina['Geral'] <> nil then
    exit;

  oPesquisa.linhas.Add('m.QUANT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Valor:';
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @AdoCompareValor;
  // está no funcoes_check
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := CBValor;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 1] := EDValor;

  oPesquisa.linhas.Add('m.COD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Material:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('m.DEPOSITO');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Deposito Saida:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('m1.DEPOSITO');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Deposito Entrada:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('m.COD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'NomeMaterial:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbPesqMaterial;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @CompareComboBox;

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Lançamentos';

  oPesquisa.ActivePageIndex := 0;


  // DataSource1.Dataset.Active := true;

end;

procedure TFrmFiltroEstTransf.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmFiltroEstTransf.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
  If ExisteForm(TFrmTransfEst, FrmTransfEst) then
  begin
    FrmTransfEst.show;
    abort;
  end
  else
  begin
    Action := caFree;
  end;

end;

procedure TFrmFiltroEstTransf.dtData2Enter(Sender: TObject);
begin
  with Sender as TDateTimePicker do
  begin
    if FormatDateTime('yyyymm', dtData1.Date) <> FormatDateTime('yyyymm', Date)
    then
    begin
      Date := ultimoDiaMes(dtData1.Date);
    end;
  end;
end;

procedure TFrmFiltroEstTransf.sbRecalculaClick(Sender: TObject);

begin

  sbConsulta.Click;
end;

procedure TFrmFiltroEstTransf.tblLocalSaiCODGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := EstoqueDesc((Sender as TStringField).Value);
end;

procedure TFrmFiltroEstTransf.tblNewRecord(DataSet: TDataSet);
begin
  DataSet.FieldbyName('DATA').AsDateTime := Date;
end;

end.
