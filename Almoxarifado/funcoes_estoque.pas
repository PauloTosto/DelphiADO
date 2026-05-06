unit funcoes_estoque;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB, ExtCtrls, metodoexposto,
  ADODB, DBXJSON, funcoes_server, System.JSON,funcoes_classApi; // funcoes,dbfuncoes,

type

  TObjParcIns = class(TObject)
    Quant_PA: double;
    QUANT_FR: double;
    VLR_PA: double;
    VLR_FR: double;
    tprod: string;
  end;

  TRetornoMovimento = record
    Quant: double;
    Valor: double;
  end;

  TAtualizaEstoque = class(TComponent)
  public
    Codigo: string;
    oedit: TEdit;
    oedit2: TEdit;
    tquant, tvalor: double;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    // procedure AtualizeTodos(tdata1,tdata2 : TDateTime);
    procedure AtualizePeriodo(tdata1, tdata2: TDateTime; index: integer = 0);
    procedure AtualizeItem(tcod: string; tdata1, tdata2: TDateTime;
      index: integer = 0);
  end;

  TDepositoSdo = class(TObject)
    cod: string;
    deposito: string;
    Entrada: double;
    Saida: double;
    Saldo: double;
  end;

  TListaDepositoSdo = class(TObject)
    ListaMateriais: TStringList;
  end;

  TSaldosEstoqueDeposito = class(TComponent)
    ListaSaldo_deposito_cod: TStrings;
    ListaDeposito_ListaCod: TStringList;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    function ArmeLista(): TStringList;

    function PegMateriais_Deposito(tcod: string): TStringList;

  end;

  // mantenho essa funcão por questao de combatibilidade
function SaldosEstoqueDeposito(AOwner: TComponent): TStringList;
function AtualizeEsteSaldo(AOwner: TComponent; tdeposito, tcod: string;
  ListaDepositoSdo: TStringList): TStringList;

function PegCustoMedio(DataSet: TAdoDataSet; cod: string; data: TDate): double;

implementation

uses u_dmadofinan;

constructor TAtualizaEstoque.Create(AOwner: TComponent);

begin
  inherited Create(AOwner);

end;

destructor TAtualizaEstoque.Destroy;
begin
  inherited;
end;

procedure TAtualizaEstoque.AtualizeItem(tcod: string; tdata1, tdata2: TDateTime;
  index: integer);
var
  classserver: TServerMethods1Client;
  arrayjson, arraymensagens: TJSONArray;
  obool: string;
  i: integer;

begin

  if (dmadoFinan.UD_APIMODO) then
  begin
    arrayjson := TJSONArray.Create;
    arrayjson.Add('Inicio=' + formatdatetime('yyyy-mm-dd', tdata1));
    arrayjson.Add('Fim=' + formatdatetime('yyyy-mm-dd', tdata2));
    arrayjson.Add('Cod=' + tcod);
    arrayjson.Add('IndexEscolha=' + InttoStr(index));

    arrayjson.Add('sp_numero=217');
    arrayjson := API_SP_SIMPLES(arrayjson);

  end
  else
  begin

    if (not dmadoFinan.SqlConnection1.Connected) then
      dmadoFinan.SqlConnection1.Connected := true;
    classserver := TServerMethods1Client.Create
      (dmadoFinan.SqlConnection1.DBXConnection);
    arrayjson := classserver.AtualizeEstoqueItem(tcod, tdata1, tdata2,
      dmadoFinan.UD_SERVER + '\' + dmadoFinan.PATH_BASICO, index);
    for i := 0 to arrayjson.Size - 1 do
      if Length((arrayjson.Get(i).Value)) > 1 then
        ShowMessage(arrayjson.Get(i).Value);
  end;
end;

procedure TAtualizaEstoque.AtualizePeriodo(tdata1, tdata2: TDateTime;
  index: integer);
var
  classserver: TServerMethods1Client;
  arrayjson, arraymensagens: TJSONArray;
  obool, cod: string;
  i: integer;
begin

  if (dmadoFinan.UD_APIMODO) then
  begin
    //

    //Alterado para StoreProedure 271 MARÇO 2024
    {
    [dbo].[InsumosAtualize_Novo]
	-- Add the parameters for the stored procedure here
    @DATAATUAL date =  GetDate,
	@cod nchar(4) = '',
	@alteraMOVEST int = 1 }

    arrayjson := TJSONArray.Create;
    cod := '    '; // mesmo zerado tem que ter o mesmo tamanho esperado pelo param nchar(4)
    arrayjson.Add('DATAATUAL=' + formatdatetime('yyyy-mm-dd', tdata1));
    //arrayjson.Add('fim=' + formatdatetime('yyyy-mm-dd', tdata2));
    arrayjson.Add('cod='+cod);
    arrayjson.Add('AlteraMovest=' + InttoStr(1));

    arrayjson.Add('sp_numero=271');   // antes era a sp 217


    try
       arrayjson := API_SP_SIMPLES(arrayjson,false,1500000);

    except
          raise;
    end;

    if (arrayjson.Size > 1) then
    begin
        arraymensagens := TJsonArray(arrayjson.Get(1));
        if arraymensagens.Size > 0 then
        begin
           obool :=  arraymensagens.Get(0).Value;
           if obool <> '' then
             ShowMessage(obool);
        end;
         ShowMessage('Atualização OK');
    end
    else
    begin
        ShowMessage('Falha na Atualização');
    end;

  end
  else
  begin
    if (not dmadoFinan.SqlConnection1.Connected) then
      dmadoFinan.SqlConnection1.Connected := true;
    classserver := TServerMethods1Client.Create
      (dmadoFinan.SqlConnection1.DBXConnection);
    arrayjson := classserver.AtualizeEstoquePeriodo(tdata1, tdata2,
      dmadoFinan.UD_SERVER + '\' + dmadoFinan.PATH_BASICO, index);
    for i := 0 to arrayjson.Size - 1 do
    begin

      if Length((arrayjson.Get(i).Value)) > 1 then
        ShowMessage(arrayjson.Get(i).Value);
    end;

  end;

end;
  { procedure TAtualizaEstoque.AtualizeTodos(tdata1,tdata2:TDateTime);
    var
    classserver : TServerMethods1Client;
    arrayjson,arraymensagens :TJSONArray;
    obool :string;
    i:integer;
    begin
    if (not dmadofinan.SqlConnection1.Connected) then
    dmadofinan.SqlConnection1.Connected:=true;
    classserver := TServerMethods1Client.Create(dmadofinan.SqlConnection1.DBXConnection);
    arrayjson := classserver.AtualizeEstoqueServer(tdata1,tdata2,dmadofinan.UD_SERVER+'\'+dmadofinan.PATH_BASICO);
    for i := 0 to arrayjson.Size - 1 do
    if Length((arrayjson.Get(i).Value)) > 1 then
    ShowMessage(arrayjson.Get(i).Value);


    end;
  }

  { TSaldosEstoqueDeposito }

  constructor TSaldosEstoqueDeposito.Create(AOwner: TComponent);
  begin
    inherited;

  end;

  destructor TSaldosEstoqueDeposito.Destroy;
  begin

    inherited;
  end;

  function TSaldosEstoqueDeposito.ArmeLista(): TStringList;
  var
    // ListaDepositoSdo : TStrings;
    oQuery: TAdoDataSet;
    i, j: integer;
    objdeposito: TDepositoSdo;
    objListaDeposito: TListaDepositoSdo;
  BEGIN

    ListaDeposito_ListaCod := TStringList.Create;
    oQuery := TAdoDataSet.Create(self);
    oQuery := DevolveQuery('SELECT deposito, cod, tipo, SUM(quant) AS totquant '
      + ' FROM movest  GROUP BY deposito, cod, tipo ORDER BY deposito, cod ',
      dmadoFinan.PATH_ESCRITOR, '', oQuery);

    try
      // oQuery.Active := true;
      oQuery.First;
      while (not oQuery.Eof) do
      begin

        with oQuery do
        begin
          if (fieldbyName('TOTQUANT').AsFloat = 0) then
          begin
            next;
            continue;
          end;
          j := ListaDeposito_ListaCod.IndexOf(fieldbyName('DEPOSITO').AsString);
          if (j = -1) then
          begin
            objListaDeposito := TListaDepositoSdo.Create;
            objListaDeposito.ListaMateriais := TStringList.Create;
            ListaDeposito_ListaCod.AddObject(fieldbyName('DEPOSITO').AsString,
              objListaDeposito);
            j := ListaDeposito_ListaCod.Count - 1;
          end
          else
            objListaDeposito :=
              TListaDepositoSdo(ListaDeposito_ListaCod.Objects[j]);

          i := objListaDeposito.ListaMateriais.IndexOf
            (fieldbyName('COD').AsString);
          if (i = -1) then
          begin
            objdeposito := TDepositoSdo.Create;
            objdeposito.cod := fieldbyName('COD').AsString;
            objdeposito.deposito := fieldbyName('Deposito').AsString;
            objdeposito.Entrada := 0;
            objdeposito.Saida := 0;
            objdeposito.Saldo := 0;
            objListaDeposito.ListaMateriais.AddObject
              (fieldbyName('COD').AsString, objdeposito);
            i := objListaDeposito.ListaMateriais.Count - 1;
          end
          else
            objdeposito :=
              TDepositoSdo(objListaDeposito.ListaMateriais.Objects[i]);

          if (trim(fieldbyName('TIPO').AsString) = 'E') then
          begin
            objdeposito.Entrada := fieldbyName('TOTQUANT').AsFloat;
            objdeposito.Saldo := objdeposito.Saldo + objdeposito.Entrada;
          end
          else
          begin
            objdeposito.Saida := fieldbyName('TOTQUANT').AsFloat;
            objdeposito.Saldo := objdeposito.Saldo - objdeposito.Saida;
          End;
          objListaDeposito.ListaMateriais.Objects[i] := objdeposito;

          ListaDeposito_ListaCod.Objects[j] := objListaDeposito;

          next;
        end;
      end;
      oQuery.Close;
    except
      ShowMessage('Erro movest ArmeList');
      exit;
    end;
    result := ListaDeposito_ListaCod;

  end;

  function SaldosEstoqueDeposito(AOwner: TComponent): TStringList;
  var
    ListaDepositoSdo: TStringList;
    oQuery: TAdoDataSet;
    i: integer;
    objdeposito: TDepositoSdo;
  BEGIN

    ListaDepositoSdo := TStringList.Create;
    oQuery := TAdoDataSet.Create(dmadoFinan);
    oQuery := DevolveQuery('SELECT deposito, cod, tipo, SUM(quant) AS totquant '
      + ' FROM movest  GROUP BY deposito, cod,tipo ORDER BY deposito, cod ',
      dmadoFinan.PATH_ESCRITOR, '', oQuery);

    try
      // oQuery.Active := true;
      oQuery.First;
      while (not oQuery.Eof) do
      begin

        with oQuery do
        begin
          if (fieldbyName('TOTQUANT').AsFloat = 0) then
          begin
            next;
            continue;
          end;
          i := ListaDepositoSdo.IndexOf(fieldbyName('DEPOSITO').AsString +
            fieldbyName('COD').AsString);
          if (i = -1) then
          begin
            objdeposito := TDepositoSdo.Create;
            objdeposito.cod := fieldbyName('COD').AsString;
            objdeposito.deposito := fieldbyName('Deposito').AsString;
            objdeposito.Entrada := 0;
            objdeposito.Saida := 0;
            objdeposito.Saldo := 0;
            ListaDepositoSdo.AddObject(fieldbyName('DEPOSITO').AsString +
              fieldbyName('COD').AsString, objdeposito);
            i := ListaDepositoSdo.Count - 1;
          end
          else
            objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);

          // if (fieldbyName('DEPOSITO').AsString+fieldbyName('COD').AsString = '203684') then
          // objdeposito.Entrada := 0;
          if (trim(fieldbyName('TIPO').AsString) = 'E') then
          begin
            objdeposito.Entrada := fieldbyName('TOTQUANT').AsFloat;
            objdeposito.Saldo := objdeposito.Saldo + objdeposito.Entrada;
          end
          else
          begin
            objdeposito.Saida := fieldbyName('TOTQUANT').AsFloat;
            objdeposito.Saldo := objdeposito.Saldo - objdeposito.Saida;
          End;
          ListaDepositoSdo.Objects[i] := objdeposito;
          next;
        end;
      end;
      oQuery.Close;
    except
      oQuery.Destroy;
      ShowMessage('Erro Movest');
      exit;
    end;
    oQuery.Destroy;
    result := ListaDepositoSdo

  end;

  function AtualizeEsteSaldo(AOwner: TComponent; tdeposito, tcod: string;
    ListaDepositoSdo: TStringList): TStringList;
  var
    oQuery: TAdoDataSet;
    i: integer;
    objdeposito: TDepositoSdo;
  begin
    oQuery := TAdoDataSet.Create(dmadoFinan);
    oQuery := DevolveQuery
      ('SELECT deposito, cod, tipo, SUM(quant) AS totquant FROM movest where ' +
      ' (COD = ''' + tcod + ''') AND (DEPOSITO = ''' + tdeposito +
      ''') GROUP BY deposito, cod, tipo ORDER BY deposito, cod ',
      dmadoFinan.PATH_ESCRITOR, '', oQuery);

    try
      // oQuery.Active := true;
      i := ListaDepositoSdo.IndexOf(tdeposito + tcod);
      if (i = -1) then
      begin
        objdeposito := TDepositoSdo.Create;
        objdeposito.cod := tcod; // fieldbyName('COD').AsString;
        objdeposito.deposito := tdeposito; // fieldbyName('Deposito').AsString;
        objdeposito.Entrada := 0;
        objdeposito.Saida := 0;
        objdeposito.Saldo := 0;
        ListaDepositoSdo.AddObject(tdeposito + tcod, objdeposito);
        i := ListaDepositoSdo.Count - 1;
      end
      else
      begin
        objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);
        objdeposito.Saldo := 0;
      end;

      oQuery.First;
      while (not oQuery.Eof) do
      begin

        with oQuery do
        begin
          if (fieldbyName('TOTQUANT').AsFloat = 0) then
          begin
            next;
            continue;
          end;
          i := ListaDepositoSdo.IndexOf(fieldbyName('DEPOSITO').AsString +
            fieldbyName('COD').AsString);
          if (i = -1) then
          begin
            objdeposito := TDepositoSdo.Create;
            objdeposito.cod := fieldbyName('COD').AsString;
            objdeposito.deposito := fieldbyName('Deposito').AsString;
            objdeposito.Entrada := 0;
            objdeposito.Saida := 0;
            objdeposito.Saldo := 0;
            ListaDepositoSdo.AddObject(fieldbyName('DEPOSITO').AsString +
              fieldbyName('COD').AsString, objdeposito);
            i := ListaDepositoSdo.Count - 1;
          end
          else
            objdeposito := TDepositoSdo(ListaDepositoSdo.Objects[i]);
          if (trim(fieldbyName('TIPO').AsString) = 'E') then
          begin
            objdeposito.Entrada := fieldbyName('TOTQUANT').AsFloat;
          end
          else
          begin
            objdeposito.Saida := fieldbyName('TOTQUANT').AsFloat;
          End;

          next;
        end;
      end;
      objdeposito.Saldo := objdeposito.Entrada - objdeposito.Saida;
      ListaDepositoSdo.Objects[i] := objdeposito;
      // oQuery.Close;
    except
      ShowMessage('Erro Movest');
      oQuery.Destroy;
      exit;
    end;
    oQuery.Destroy;
    result := ListaDepositoSdo;

  end;

  function TSaldosEstoqueDeposito.PegMateriais_Deposito(tcod: string)
    : TStringList;
  var
    ostrings: TStringList;
    i: integer;
  begin
    i := ListaDeposito_ListaCod.IndexOf(tcod);
    if (i = -1) then
      result := nil
    else
      result := TListaDepositoSdo(ListaDeposito_ListaCod.Objects[i])
        .ListaMateriais;

  end;

  ///

  function PegCustoMedio(DataSet: TAdoDataSet; cod: string;
    data: TDate): double;
  var
    str: string;
    oQuery: TAdoDataSet;
  begin
    // esse dataset é a pesquisa:
    // str :=  'SELECT cod, data, punit '+
    // '  FROM  movest '+
    // ' WHERE (tipo2 = '''') AND (tipo = ''E'') ';
    // AdoCustoMedio := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',AdoCustoMedio);
    result := 0;
    if DataSet <> nil then
    begin
      DataSet.Filtered := false;
      DataSet.Filter := '(COD = ' + QuotedStr(cod) + ' ) ' + ' AND (DATA <= #' +
        formatdatetime('dd/mm/yyyy', data) + '#) ';
      DataSet.Filtered := true;
      if DataSet.REcordCOunt > 0 then
      begin
        DataSet.sort := 'DATA DESC';
        DataSet.First;
        result := DataSet.fieldbyName('PUNIT').AsFloat;
      end;
      DataSet.Filtered := false;
    end
    else
    begin
      oQuery := TAdoDataSet.Create(nil);
      str := 'SELECT   data,  punit ' + // cod, deposito, setor,
        ' FROM MOVEST WHERE (tipo = ''E'') AND (tipo2 = '''') AND ' + ' (COD = '
        + QuotedStr(cod) + ') AND ' + ' (data <= ctod(' +
        QuotedStr(formatdatetime('mm/dd/yyyy', data)) + ')) ' +
        'AND (data = (SELECT MAX(m.data) AS Expr1 ' +
        ' FROM MOVEST as m WHERE (m.cod = movest.COD) AND ' +
        ' (m.tipo = ''E'') AND (m.tipo2 = '''') AND ' + ' (m.data <= ctod(' +
        QuotedStr(formatdatetime('mm/dd/yyyy', data)) +
        ')) )) order by data Desc';
      oQuery := DevolveQuery(str, dmadoFinan.PATH_TRABALHO, '', oQuery);
      if oQuery.REcordCOunt > 0 then
      begin
        result := oQuery.fieldbyName('PUNIT').AsFloat;
      end;
      oQuery.Destroy;
    end;

  end;

end.


// versão antiga..
{ procedure TAtualizaEstoque.AtualizeTodosSim(tdata1,tdata2:TDateTime);

  var
  tdata_ini, tdata_cus, tdata_pesq : TDateTime;
  tquant, tvalor, tcust_me : double;
  vlr_sai,quant_sai:double;

  tcod : string;
  bMark : TBookMark;
  objins : TObjParcIns;
  NaoProcesse : boolean;

  begin
  try
  with FTabest do
  begin
  //  exclusive := true;
  active := true;
  end;
  with FTabMovest do
  begin
  //   exclusive := true;
  active := true;
  end;
  except
  Showmessage('tabela tem que ser aberta c/exclusividade');
  exit;
  end;


  with FTabMovEst do
  begin
  if active = false then active := true;
  indexName := 'IMES2';  // codigo
  indexdefs.Update;
  end;

  with FTabEst do
  begin
  if active = false then active := true;
  indexName := 'ICES1';  // codigo
  first;
  while not eof do
  begin
  try
  if (trim((FieldbyName('COD').AsString)) = '') then
  begin
  delete;
  continue;
  end;

  edit;
  FieldbyName('VALOR').asFloat := 0;
  FieldbyName('QUANT').asFloat := 0;
  FieldbyName('DATA').asDAteTime := FieldbyName('DATA_CAD').asDAteTime;
  post;
  next;
  except
  ShowMessage('erro ao ZERAR CADASTRO  ');
  exit;

  end;
  end;
  first;

  while not eof do
  begin
  tdata_ini := FieldbyName('DATA_CAD').asDAteTime;
  tquant    :=  0;  //FieldbyName('QUANT').asFloat;
  tvalor    := 0;//FieldbyName('VALOR').asFloat;
  tdata_cus := FieldbyName('DATA_CAD').asDAteTime;
  tcod := FieldbyName('COD').asString;
  if (tvalor <> 0) and (tquant <> 0) then
  tcust_me := ptROUND(tVALOR/tQUANT,4)
  else
  tcust_me := 0;
  tdata_pesq := tdata_ini;
  if (tdata1 < strtodate('01/01/2000')) then
  begin
  if (tdata_pesq > tdata1) then
  tdata_pesq := tdata1;
  end;
  if trim(tcod) = ''  then
  begin
  next;
  continue;
  end;
  try
  //oedit.Text := tcod;
  //oedit.Refresh();
  //if (tcod = ' 156') then
  //begin
  //   oedit.Refresh();
  //end;
  with FTabMovEst do
  begin
  setKey;
  FieldbyName('COD').asString := tcod;
  FieldbyName('DATA').asDAtetime := tdata_pesq;
  GotoNearest;
  NaoProcesse := false;

  //bMark := nil;
  while not eof and (FieldbyName('COD').asString = tcod ) and (tdata2 >= FieldByName('DATA').asDateTime) do
  begin
  //    oedit2.Text := FieldbyName('NUMERO').asString + ' '+fieldbyName('TIPO').asString;
  //    oedit2.Refresh();
  //     if (FieldbyName('NUMERO').AsFloat = 45877) then
  //       oedit2.Refresh();


  if fieldbyName('TIPO2').asString <> 'T' then
  begin
  if fieldbyName('TIPO').asString = 'E' then
  begin
  if FieldbyName('VALOR').asFloat <> 0 then
  begin
  tvalor := tvalor +  FieldbyName('VALOR').asFloat;
  end
  else
  begin // 'e uma devolucao de venda ( não deverá estar acontecendo)
  // showmessage('Devolução de Venda? Compra sem Valor? Codigo:'+tcod);
  tvalor := tvalor +  ptRound((tcust_me * FieldbyName('QUANT').asFloat),2);
  end;
  tquant := tquant + FieldbyName('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me :=  ptRound((tvalor/tquant),4);
  tdata_cus := fieldbyName('DATA').asDateTime;
  end;

  end
  else
  if fieldbyName('TIPO').asString = 'S' then
  begin
  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai   := ptRound((tcust_me * quant_sai),2);

  if (tQUANT < 0) and (not naoprocesse) then
  begin
  ShowMessage('qUANTIDADE EM ESTOQUE Menor que ZERO.COdigo: '+tcod);
  naoprocesse := true;
  end;


  if (fieldbyName('DATA').asdatetime >= tdata1) and
  (fieldbyName('DATA').asdatetime <= tdata2) and (not NaoProcesse)  then
  begin
  try

  objins := ValoresParc(FTabMovEst);
  if objins = nil then   ShowMessage('erro 44 Nos Valores dos parceiros '+tcod);

  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai   := ptRound((tcust_me * quant_sai),2);


  except
  ShowMessage('erro Nos Valores dos parceiros '+tcod);
  exit;
  end;


  try

  edit;

  FieldbyName('PUnit').asFloat := tcust_me;
  FieldbyName('VALOR').asFloat := vlr_sai;
  FieldbyName('DATAC').asDAteTime := tData2;
  FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
  FieldbyName('QUANT_FR').asFloat := objins.Quant_FR;
  FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
  FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
  if objins.tprod <> '' then    FieldbyName('PROD').asString := objins.tprod;
  post;
  except
  ShowMessage('erro ao atualizar '+tcod);
  FTabMovEst.active := false;
  exit;
  end;
  ObjIns.Free;
  end;

  tvalor := tvalor -  vlr_sai;
  tquant := tquant - quant_sai;
  //bMark := GetBookMark;
  end;
  end;
  next;
  end;

  end;
  except
  ShowMessage('erro ao atualizar '+tcod);
  FTabMovEst.active := false;
  exit;
  end;
  try
  edit;
  FieldbyName('QUANT').asFloat := tquant;
  FieldbyName('VALOR').asFloat := tvalor;
  FieldbyName('DATA').asDAteTime := tData_cus;
  post;

  except
  Showmessage('erro ao tentar atualizar '+tcod);
  exit;
  end;
  next;
  end;
  end;
  FTabMovEst.Active := false;
  Ftabest.Active :=false;

  end;
}
{ function TAtualizaEstoque.ValoresParc(const DataSet : TDataSet):TObjParcIns;
  begin
  result := TObjParcIns.Create;
  with DATASET DO begin
  with result do begin
  Quant_PA := 0;
  Quant_FR := 0;
  if FieldbyName('QUANT').asFloat <> 0 then
  Quant_FR := FieldbyName('QUANT').asFloat;
  Vlr_Pa := 0;
  Vlr_FR := 0;
  if FieldbyName('VALOR').asFloat <> 0 then
  Vlr_FR := FieldbyName('VALOR').asFloat;
  tprod := '';

  end;

  if FieldbyName('NUM_MOD').isNull then exit;


  if (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUSTEIO') AND
  (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUST.PARCEIRO')
  AND
  (trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) <> 'CUST.OUTORGAN')
  then exit;
  result.tprod := ModeloProduto(FieldbyName('NUM_MOD').asString);

  if result.tprod = '' then exit;

  if Ver_Parceria(FieldbyName('QUADRA').asString,FieldbyName('GLEBA').asString,
  result.tprod,FIELDBYNAME('DATA').asDateTime) = true then
  begin
  with Result do begin
  if trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUSTEIO' then
  begin
  Quant_FR := ptRound((FieldbyName('QUANT').asFloat/2),2);
  Quant_PA := FieldbyName('QUANT').asFloat - Quant_FR;
  Vlr_FR := ptRound((FieldbyName('VALOR').asFloat/2),2);
  Vlr_Pa := FieldbyName('VALOR').asFloat - Vlr_Fr;
  end
  else
  if trim(ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.OUTORGAN' then
  begin
  Quant_FR := FieldbyName('QUANT').asFloat;
  Quant_PA := 0;
  Vlr_FR := FieldbyName('VALOR').asFloat;
  Vlr_Pa := 0;
  end
  else
  begin
  Quant_FR := 0;
  Quant_PA := FieldbyName('QUANT').asFloat;
  Vlr_FR :=  0;
  Vlr_Pa := FieldbyName('VALOR').asFloat;
  end;
  end;
  end;
  end;
  end;

}
