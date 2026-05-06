unit estoque_atualiza;

interface

uses AdoInt, AdoDb, DB, Classes, SysUtils, DBXJSON, classes_uti, variants,
  funcoes_uti_servidor, System.JSON;
// ,funcoes;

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

  TClassParceria = class(TComponent)
  private
    diretoriobase: string;
    FAdoParceria: TAdoDataSet;
  public

    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;

    function Execute(odir: string): Boolean;
    function Ver_Parceria(quadra, gleba, produto: string;
      data: TDateTime): Boolean;
  end;

  TAtualizaEstoqueServer = class(TComponent)
    oparceria: TClassParceria;
    omodelo: TClassModelo;
  public
    diretoriobase: string;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    // function AtualizeTodosSim(tdata1, tdata2: TDateTime; diretoriobase: string)
    // : TJSONArray;
    // function ValoresParc(const DataSet: TDataSet; tvalor: double): TObjParcIns;

    // function Jato_AtualizeTodosSim(tdata1, tdata2: TDateTime;
    // diretoriobase: string): TJSONArray;

    { function Jato_AtualizeItem(tcodpesq: string; tdata1, tdata2: TDateTime;
      diretoriobase: string): TJSONArray;
    }
    function Jato_AtualizePeriodo(tdata1, tdata2: TDateTime;
      diretoriobase: string; indexEscolha: Integer; codUm: string = '')
      : TJSONArray;

  end;

function RetornaFiltroAdo(tfiltro: string; adodataset: TAdoDataSet): _recordset;
// Filtro para qualquer adodataset...

function CloneRecordset(const data: _recordset): _recordset;

implementation

// uses servermethodsunit1;

constructor TAtualizaEstoqueServer.Create(AOwner: TComponent);
begin
  inherited;
  oparceria := TClassParceria.Create(self);
  omodelo := TClassModelo.Create(self);

end;

destructor TAtualizaEstoqueServer.Destroy;
begin
  oparceria.Destroy;
  omodelo.Destroy;
  inherited;
end;

{ function TAtualizaEstoqueServer.AtualizeTodosSim(tdata1, tdata2: TDateTime;
  diretoriobase: string): TJSONArray;

  var
  adoCadest: TAdoDataSet;
  adomovest: TAdoDataSet;
  adoMovestFiltro, FiltroTeste: TAdoDataSet;
  tfiltro: string;
  ConnStr: WideString;
  AdoCommand: TAdoCommand;
  str: string;
  tdata_ini, tdata_cus, tdata_pesq: TDateTime;
  tquant, tvalor, tcust_me: double;
  vlr_sai, quant_sai: double;
  tcod: string;
  objins: TObjParcIns;
  NaoProcesse: Boolean;
  diretorio, diretoriocampotrabalho: string;
  j: Integer;
  arraycodigos: TJSONArray;
  begin
  result := TJSONArray.Create;

  arraycodigos := TJSONArray.Create;

  adoMovestFiltro := TAdoDataSet.Create(self);
  FiltroTeste := TAdoDataSet.Create(self);
  diretorio := diretoriobase + '\DADOS';
  diretoriocampotrabalho := diretoriobase + '\DADOS';
  oparceria.Execute(diretoriocampotrabalho);
  omodelo.cliente := '';
  omodelo.Execute(diretoriocampotrabalho);

  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := ConnStr;
  str := 'UPDATE CADEST SET VALOR = 0, QUANT = 0, DATA = DATA_CAD ';

  AdoCommand.CommandText := str;

  try
  AdoCommand.Execute;
  except
  result.Add('0');
  result.Add('Erro Na Alteraçao do CADEST');
  AdoCommand.Destroy;
  exit;
  end;

  if (tdata1 < strtodate('01/01/2000')) then
  begin
  if (tdata_pesq > tdata1) then
  tdata_pesq := tdata1;
  end;
  try
  adomovest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adomovest.ConnectionString := ConnStr;

  adomovest.CommandText := 'SELECT * FROM MOVEST ' + ' WHERE ' +
  '(DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', strtodate('01/01/2000'))
  + ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
  ''') ) ' + ' ORDER BY COD,DATA,TIPO';

  adomovest.CursorLocation := clUseClient;
  adomovest.Active := true;

  adoCadest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adoCadest.ConnectionString := ConnStr;
  adoCadest.CommandType := CmdText;
  adoCadest.CommandText := 'SELECT * FROM CADEST ' +
  // + ' WHERE COD <> '''' AND '
  // + '(DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
  // ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +  ''') ) ' +
  ' ORDER BY COD';
  adoCadest.CursorLocation := clUseClient;
  adoCadest.Active := true;
  adoCadest.First;
  while not adoCadest.Eof do
  begin
  tdata_ini := adoCadest.FieldbyName('DATA_CAD').asDAteTime;
  tquant := 0;
  tvalor := 0;
  tdata_cus := adoCadest.FieldbyName('DATA_CAD').asDAteTime;
  tcod := adoCadest.FieldbyName('COD').asString;
  if (tvalor <> 0) and (tquant <> 0) then
  tcust_me := ptRound(tvalor / tquant, 4)
  else
  tcust_me := 0;
  tdata_pesq := tdata_ini;
  if (tdata1 < strtodate('01/01/2000')) then
  begin
  if (tdata_pesq > tdata1) then
  tdata_pesq := tdata1;
  end;

  try
  tfiltro := '(COD = ''' + tcod + ''') AND ' + '(TIPO2 <> ''T'') ';
  // '(DATA >= #' +
  // Formatdatetime('dd/mm/yyyy', tdata1) + '#) ' + ' AND (DATA <= #' +
  // Formatdatetime('dd/mm/yyyy', tdata2) + '#) ';
  adomovest.Filtered := false;
  adomovest.Filter := tfiltro;
  adomovest.Filtered := true;

  if (adomovest.RecordCount < 1) then
  begin
  adoCadest.Next;
  continue;
  end;

  with adomovest do // adoMovestFiltro do
  begin
  NaoProcesse := false;
  while not Eof do
  begin
  if FieldbyName('TIPO').asString = 'E' then
  begin
  if FieldbyName('VALOR').asFloat <> 0 then
  begin
  tvalor := tvalor + FieldbyName('VALOR').asFloat;
  end
  else
  begin // 'e uma devolucao de venda ( não deverá estar acontecendo)
  // showmessage('Devolução de Venda? Compra sem Valor? Codigo:'+tcod);
  tvalor := tvalor +
  ptRound((tcust_me * FieldbyName('QUANT').asFloat), 2);
  end;
  tquant := tquant + FieldbyName('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptRound((tvalor / tquant), 4);
  tdata_cus := FieldbyName('DATA').asDAteTime;
  end;

  try
  Edit;
  FieldbyName('PUnit').asFloat := tcust_me;
  POst;
  except
  result.Add('0');
  result.Add('Erro ao Atualizar Compra MOVEST.Codigo:' + tcod);
  // result.AddElement(arraycodigos);
  raise;
  end;
  end
  else if FieldbyName('TIPO').asString = 'S' then
  begin
  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai := ptRound((tcust_me * quant_sai), 2);

  if (tquant < 0) and (not NaoProcesse) then
  begin
  arraycodigos.Add
  ('Quantidade em Estoque Menos que Zero.Codigo:' + tcod);
  NaoProcesse := true;
  end;
  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai := ptRound((tcust_me * quant_sai), 2);
  if (FieldbyName('PUnit').asFloat = tcust_me) then
  begin
  tvalor := tvalor - vlr_sai;
  tquant := tquant - quant_sai;
  Next;
  continue;
  end;
  if (FieldbyName('DATA').asDAteTime >= tdata1) and
  (FieldbyName('DATA').asDAteTime <= tdata2) and (not NaoProcesse)
  then
  // if (not NaoProcesse) then

  begin
  try
  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai := ptRound((tcust_me * quant_sai), 2);

  // Edit;
  // FieldbyName('VALOR').asFloat := vlr_sai;
  // POst;

  objins := ValoresParc(adomovest, vlr_sai);
  if objins = nil then
  arraycodigos.Add
  ('Erro 44 Nos Valores dos parceiros.Codigo:' + tcod);

  except
  result.AddElement(TJsonFalse.Create);
  arraycodigos.Add
  ('Erro Nos Valores dos Parceiros.Codigo:' + tcod);
  result.AddElement(arraycodigos);
  // ShowMessage('erro Nos Valores dos parceiros '+tcod);
  raise
  end;

  try

  // adomovest.Recordset.Bookmark := Recordset.Bookmark;

  Edit;
  FieldbyName('PUnit').asFloat := tcust_me;
  FieldbyName('VALOR').asFloat := vlr_sai;
  FieldbyName('DATAC').asDAteTime := tdata2;
  FieldbyName('QUANT_PA').asFloat := objins.Quant_PA;
  FieldbyName('QUANT_FR').asFloat := objins.QUANT_FR;
  FieldbyName('VLR_FR').asFloat := objins.VLR_FR;
  FieldbyName('VLR_PA').asFloat := objins.VLR_PA;
  if objins.tprod <> '' then
  FieldbyName('PROD').asString := objins.tprod;
  POst;

  // str := ConstruaAlteracao

  except
  result.Add('0');
  result.Add('Erro ao Atualizar MOVEST.Codigo:' + tcod);
  // result.AddElement(arraycodigos);
  raise;
  end;
  objins.Free;
  end;

  tvalor := tvalor - vlr_sai;
  tquant := tquant - quant_sai;
  end;

  Next;
  end;
  end;
  except
  result.Add('0');
  result.Add('Erro ao Atualizar MOVEST.Codigo:' + tcod);
  // result.Add(arraycodigos);
  raise;
  end;

  try
  adoCadest.Edit;
  adoCadest.FieldbyName('QUANT').asFloat := tquant;
  adoCadest.FieldbyName('VALOR').asFloat := tvalor;
  adoCadest.FieldbyName('DATA').asDAteTime := tdata_cus;
  adoCadest.POst;

  except
  result.Add('0');
  // result.AddElement(TJsonFalse.Create);
  // arraycodigos.Add('Erro ao Atualizar CADEST.Codigo:' + tcod);
  result.Add('Erro ao Atualizar CADEST.Codigo:' + tcod);
  raise;

  end;
  adoCadest.Next;
  end;
  finally
  adoCadest.Destroy;
  adomovest.Destroy;
  adoMovestFiltro.Destroy;
  end;
  result.Add('1');
  result.Add('Sucesso');
  end;
}
{ function TAtualizaEstoqueServer.Jato_AtualizeItem(tcodpesq: string;
  tdata1, tdata2: TDateTime; diretoriobase: string): TJSONArray;
  var
  adoCadest: TAdoDataSet;
  adomovest: TAdoDataSet;
  adoMovestPesquisa, FiltroTeste: TAdoDataSet;
  tfiltro: string;
  ConnStr: WideString;
  AdoCommand: TAdoCommand;
  str: string;
  tdata_ini, tdata_cus, tdata_pesq: TDateTime;
  tquant, tvalor, tcust_me: double;
  vlr_sai, quant_sai: double;
  tcod: string;
  objins: TObjParcIns;
  NaoProcesse: Boolean;
  diretorio, diretoriocampotrabalho: string;
  j: integer;
  arraycodigos: TJSONArray;
  adoAux_atual: TAdoDataSet;
  dataref: Tdate;
  begin
  result := TJSONArray.Create;

  arraycodigos := TJSONArray.Create;

  FiltroTeste := TAdoDataSet.Create(self);
  diretorio := diretoriobase + '\DADOS';
  diretoriocampotrabalho := diretoriobase + '\DADOS';
  // oparceria.Execute(diretoriocampotrabalho);
  // omodelo.cliente := '';
  // omodelo.Execute(diretoriocampotrabalho);

  // não zere cadastro
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := ConnStr;
  dataref := strtodate('01/01/2000');
  try
  adoAux_atual := TAdoDataSet.Create(self);
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'ID_MOVEST';
  DataType := ftInteger;
  end;

  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'COD';
  DataType := ftString;
  Size := 4;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'QUANT';
  DataType := ftBCD;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'VALOR';
  DataType := ftBCD;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'PUNIT';
  DataType := ftBCD;
  end;

  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'INICIO';
  DataType := ftDate;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'FIM';
  DataType := ftDate;
  end;

  adoAux_atual.CreateDataSet;

  adoMovestPesquisa := TAdoDataSet.Create(self);
  adomovest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adomovest.ConnectionString := ConnStr;
  adomovest.CommandText := 'SELECT * FROM MOVEST ' + ' WHERE ' +
  '(DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', dataref) +
  ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
  ''') ) AND (TIPO2 <> ''T'') AND (COD = ' + QuotedStr(tcodpesq) + ') ' +
  ' ORDER BY COD,DATA,TIPO';

  adomovest.CursorLocation := clUseClient;
  adomovest.Active := true;

  adoCadest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adoCadest.ConnectionString := ConnStr;
  adoCadest.CommandType := CmdText;
  adoCadest.CommandText := 'SELECT * FROM CADEST ' + ' WHERE (COD = ' +
  QuotedStr(tcodpesq) + ')  ' + ' ORDER BY COD';
  adoCadest.CursorLocation := clUseClient;
  adoCadest.Active := true;
  adoCadest.First;

  while not adoCadest.Eof do
  begin

  // if adoAux_atual.RecordCount > 100 then break;
  tquant := 0;
  tvalor := 0;

  tcod := adoCadest.FieldbyName('COD').asString;

  tcust_me := 0;
  quant_sai := 0;

  try
  // tfiltro := '(COD = ''' + tcod + ''')';
  // adomovest.Filtered := false;
  // adomovest.Filter := tfiltro;
  // adomovest.Filtered := true;
  adomovest.Sort := 'DATA,TIPO';
  if (adomovest.RecordCount < 1) then
  begin
  adoCadest.Next;
  continue;
  end;

  adomovest.First;
  with adomovest do // adoMovestFiltro do
  begin
  NaoProcesse := false;
  while not Eof do
  begin
  if FieldbyName('TIPO').asString = 'E' then
  begin
  if FieldbyName('VALOR').asFloat <> 0 then
  begin
  tvalor := tvalor + FieldbyName('VALOR').asFloat;
  end
  else
  begin // 'e uma devolucao de venda ( não deverá estar acontecendo)
  // showmessage('Devolução de Venda? Compra sem Valor? Codigo:'+tcod);
  tvalor := tvalor +
  ptRoundUp((tcust_me * FieldbyName('QUANT').asFloat), 2);
  end;

  tquant := tquant + FieldbyName('QUANT').asFloat;

  if (tquant <> 0) and (tvalor <> 0) then
  begin

  tcust_me := ptRoundUp((tvalor / tquant), 4);
  tdata_cus := FieldbyName('DATA').asDAteTime;
  end
  else
  begin
  Next;
  continue;
  end;
  adoAux_atual.Insert;
  adoAux_atual.FieldbyName('COD').asString :=
  FieldbyName('COD').asString;
  adoAux_atual.FieldbyName('INICIO').asDAteTime := tdata_cus;
  adoAux_atual.FieldbyName('FIM').asDAteTime := Date();
  adoAux_atual.FieldbyName('QUANT').asFloat := tquant;
  adoAux_atual.FieldbyName('VALOR').asFloat := tvalor;
  adoAux_atual.FieldbyName('PUNIT').asFloat := tcust_me;
  adoAux_atual.POst;
  end
  else if FieldbyName('TIPO').asString = 'S' then
  begin
  // quant_sai := quant_sai + FieldbyName('QUANT').asFloat;
  vlr_sai :=
  ptRoundUp((tcust_me * FieldbyName('QUANT').asFloat), 2);
  tvalor := tvalor - vlr_sai;
  tquant := tquant - quant_sai;
  end;

  Next;
  end;
  end;
  except
  result.Add('0');
  result.Add('Erro ao Atualizar MOVEST.Codigo:' + tcod);
  // result.Add(arraycodigos);
  raise;
  end;

  adoCadest.Next;
  end;
  adoCadest.First;
  while not adoCadest.Eof do
  begin
  adoAux_atual.Filtered := false;
  adoAux_atual.Filter := 'COD = ' + QuotedStr(adoCadest.FieldbyName('COD')
  .asString);
  adoAux_atual.Filtered := true;
  if adoAux_atual.RecordCount < 1 then
  begin
  adoCadest.Next;
  continue
  end;
  adoAux_atual.Sort := 'INICIO DESC';
  adoAux_atual.First;
  adoCadest.Edit;
  adoCadest.FieldbyName('QUANT').asFloat :=
  adoAux_atual.FieldbyName('QUANT').asFloat;
  adoCadest.FieldbyName('VALOR').asFloat :=
  adoAux_atual.FieldbyName('VALOR').asFloat;
  adoCadest.FieldbyName('DATA').asDAteTime :=
  adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoCadest.POst;

  adoAux_atual.First;
  tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoAux_atual.Next;
  while (not adoAux_atual.Eof) do
  begin
  adoAux_atual.Edit;
  if (tdata1 <> Date()) then
  tdata1 := tdata1 - 1;
  adoAux_atual.FieldbyName('FIM').asDAteTime := tdata1;
  adoAux_atual.POst;
  tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoAux_atual.Next;
  end;

  adoAux_atual.Sort := 'INICIO';
  adoAux_atual.First;

  while not adoAux_atual.Eof do
  begin
  str := 'UPDATE MOVEST SET PUNIT = ' +
  SubstituaVirgula
  (Format('%g', [adoAux_atual.FieldbyName('PUNIT').asFloat])) + ', ' +
  'VALOR = ROUND(QUANT * PUNIT,2) ' + ' WHERE (COD = ' +
  QuotedStr(adoAux_atual.FieldbyName('COD').asString) + ') AND ' +
  // ' (TIPO = ''S'') AND '+
  ' (TIPO2 <> ''T'') AND ' + ' (DATA BETWEEN CTOD(' +
  QuotedStr(Formatdatetime('mm/dd/yyyy',
  adoAux_atual.FieldbyName('INICIO').asDAteTime)) + ') AND ' + ' CTOD('
  + QuotedStr(Formatdatetime('mm/dd/yyyy',
  adoAux_atual.FieldbyName('FIM').asDAteTime)) + ') ) ';

  AdoCommand.CommandText := str;

  try
  AdoCommand.Execute;
  except
  result.Add('0');
  result.Add('Erro Na Alteraçao do Movest:' + adoAux_atual.FieldbyName
  ('COD').asString);
  end;

  adoAux_atual.Next;
  end;
  adoCadest.Next;
  end;

  finally
  adoCadest.Destroy;
  adomovest.Destroy;
  end;

  result.Add('1');
  result.Add('Sucesso');
  end;
}
function TAtualizaEstoqueServer.Jato_AtualizePeriodo(tdata1, tdata2: TDateTime;
  diretoriobase: string; indexEscolha: Integer; codUm: string): TJSONArray;
var
  adoCadest: TAdoDataSet;
  adomovest: TAdoDataSet;
  adoMovestPesquisa: TAdoDataSet;
  tfiltro: string;
  ConnStr: WideString;
  AdoCommand: TAdoCommand;
  str: string;
  tdata_ini, tdata_cus, tdata_pesq: TDateTime;
  tquant, tvalor, tcust_me: double;
  vlr_sai, quant_sai: double;
  tcod: string;
  objins: TObjParcIns;
  NaoProcesse: Boolean;
  diretorio, diretoriocampotrabalho: string;
  j: Integer;
  arraycodigos: TJSONArray;
  adoAux_atual: TAdoDataSet;
  dataref: Tdate;
  adoCadastrovirtual, AdoQuery: TAdoDataSet;
begin
  result := TJSONArray.Create;

  arraycodigos := TJSONArray.Create;

//  FiltroTeste := TAdoDataSet.Create(self);
  diretorio := diretoriobase + '\DADOS';
  diretoriocampotrabalho := diretoriobase + '\DADOS';

  // não zere cadastro
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := ConnStr;
  dataref := strtodate('01/01/2000');

  try
    adoAux_atual := TAdoDataSet.Create(self);

    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftString;
      Size := 4;
    end;
    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
    end;
    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;

    end;
    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'PUNIT';
      DataType := ftBCD;
    end;

    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;

    with adoAux_atual.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_MOV';
      DataType := ftInteger;
    end;

    adoAux_atual.CreateDataSet;

    adoMovestPesquisa := TAdoDataSet.Create(self);
    adomovest := TAdoDataSet.Create(self); // CoRecordSet.Create;
    adomovest.ConnectionString := ConnStr;
    adomovest.CommandText := 'SELECT * FROM MOVEST ' + ' WHERE ' +
      '(DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) AND (TIPO2 <> ''T'') ';
    if codUm <> '' then
      adomovest.CommandText := adomovest.CommandText + ' AND (COD = ' +
        QuotedStr(codUm) + ') ';

    if (indexEscolha = 1) then // só os ainda algum zerado
    begin
      adomovest.CommandText := adomovest.CommandText +
        ' AND EXISTS (SELECT DISTINCT M2.cod FROM MOVEST M2 ' + ' WHERE ' +
        '(m2.DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
        ''') ) AND (m2.DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
        ''') ) ' + 'AND (m2.TIPO2 <> ''T'') ' + ' AND (m2.punit = 0) ' +
        '  AND (m2.cod = movest.cod)) '; // ' AND (m2.tipo = ''S'') '
    end;

    adomovest.CommandText := adomovest.CommandText + ' ORDER BY COD,DATA,TIPO';

    adomovest.CursorLocation := clUseClient;
    adomovest.Active := true;

    str := 'Select movest.Cod , ' +
      ' SUM(iif((tipo=''E''),movest.QUANT,movest.QUANT*-1)) as SDOQUANT, ' +
      ' SUM(iif((tipo=''E'') ,movest.VALOR,movest.VALOR*-1)) as SDOVALOR ' +
      ' FROM  ' + ' Movest where ';
    if codUm <> '' then
      str := str + ' (MOVEST.COD = ' + QuotedStr(codUm) + ') AND ';

    str := str + ' ( MOVEST.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy',
      tdata1) + ''')) ' + 'AND (MOVEST.DATA >= CTOD(' +
      QuotedStr(Formatdatetime('mm/dd/yyyy', dataref)) + ')) ' +
      ' and (TIPO2 <> ''T'') ' +

      ' AND EXISTS (SELECT DISTINCT M2.cod FROM MOVEST M2 ' + ' WHERE ' +
      '(m2.DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1) +
      ''') ) AND (m2.DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
      ''') ) AND (m2.TIPO2 <> ''T'') ';
    if (indexEscolha = 1) then // só os ainda zerados
      str := str + ' AND (m2.punit = 0) ';

    str := str + '  AND (m2.cod = movest.cod)) ' + ' group by movest.cod';

    AdoQuery := TAdoDataSet.Create(self);
    AdoQuery.ConnectionString := ConnStr;
    AdoQuery.CommandType := CmdText;
    AdoQuery.CommandText := str;
    AdoQuery.CursorLocation := clUseClient;
    AdoQuery.Active := true;

    adoCadest := TAdoDataSet.Create(self); // CoRecordSet.Create;
    adoCadest.Clone(AdoQuery);
    adoCadest.REcordSet := nil;
    adoCadest.CreateDataSet;
    if AdoQuery.RecordCount > 0 then
    begin
      while (not AdoQuery.Eof) do
      begin
        adoCadest.INSert;
        adoCadest.FieldbyName('COD').asString :=
          AdoQuery.FieldbyName('COD').asString;
        adoCadest.FieldbyName('SDOQUANT').asFloat :=
          AdoQuery.FieldbyName('SDOQUANT').asFloat;
        adoCadest.FieldbyName('SDOVALOR').asFloat :=
          AdoQuery.FieldbyName('SDOVALOR').asFloat;
        adoCadest.POst;

        AdoQuery.Next;
      end;
    end;
    AdoQuery.Destroy;

    if trim(codUm) = '' then
    begin
      str := 'Select cadest.Cod  ' + ' FROM Cadest  WHERE ';
     // str := str + ' (CADEST.COD = ' + QuotedStr(codUm) + ') AND ';

      str := str + '   EXISTS (SELECT DISTINCT M2.cod FROM MOVEST M2 ' +
        ' WHERE ' + '(m2.DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata1)
        + ''') ) AND (m2.DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2)
        + ''') ) AND (m2.TIPO2 <> ''T'') ';
      if (indexEscolha = 1) then // só os ainda zerados
        str := str + ' AND (m2.punit = 0) ';
      // ' AND (m2.tipo = ''S'') '
      str := str + '  AND (m2.cod = cadest.cod)) ' + ' order by cadest.cod';

      adoCadastrovirtual := TAdoDataSet.Create(nil);

      adoCadastrovirtual.ConnectionString := ConnStr;
      adoCadastrovirtual.CommandType := CmdText;
      adoCadastrovirtual.CommandText := str;
      adoCadastrovirtual.CursorLocation := clUseClient;
      adoCadastrovirtual.Active := true;
      if adoCadastrovirtual.RecordCount > 0 then
      begin
        while (not adoCadastrovirtual.Eof) do
        begin
          adoCadest.Filter := '(COD = ' +
            QuotedStr(adoCadastrovirtual.FieldbyName('COD').asString) + ')';
          adoCadest.Filtered := true;
          if (adoCadest.RecordCount = 0) then
          begin
            adoCadest.INSert;
            adoCadest.FieldbyName('COD').asString :=
              adoCadastrovirtual.FieldbyName('COD').asString;
            adoCadest.FieldbyName('SDOQUANT').asFloat := 0;
            adoCadest.FieldbyName('SDOVALOR').asFloat := 0;
            adoCadest.POst;
          end;
          adoCadest.Filtered := false;
          adoCadastrovirtual.Next;
        end;
      end;
      adoCadastrovirtual.Destroy;
    end;

    adoCadest.Filtered := false;
    adoCadest.SORT := 'COD';
    adoCadest.First;

    while not adoCadest.Eof do
    begin
      tcust_me := 0;
      tquant := adoCadest.FieldbyName('SDOQUANT').asFloat;
      tvalor := adoCadest.FieldbyName('SDOVALOR').asFloat;

      tcod := adoCadest.FieldbyName('COD').asString;

      if (tquant <> 0) and (tvalor <> 0) then
        tcust_me := ptRoundUp(tvalor / tquant, 4);
      try
        tdata_cus := tdata1 - 1;
        tfiltro := '(COD = ''' + tcod + ''')';
        adomovest.Filtered := false;
        adomovest.Filter := tfiltro;
        adomovest.Filtered := true;
        adomovest.SORT := 'DATA,TIPO';
        if (adomovest.RecordCount < 1) then
        begin
          adoCadest.Next;
          continue;
        end;

        adoAux_atual.INSert;
        adoAux_atual.FieldbyName('ID_MOV').asInteger := 0;

        adoAux_atual.FieldbyName('COD').asString := tcod;
        adoAux_atual.FieldbyName('INICIO').asDAteTime := tdata_cus;
        adoAux_atual.FieldbyName('FIM').asDAteTime := Date();
        adoAux_atual.FieldbyName('QUANT').asFloat := tquant;
        adoAux_atual.FieldbyName('VALOR').asFloat := tvalor;
        adoAux_atual.FieldbyName('PUNIT').asFloat := tcust_me;
        adoAux_atual.POst;

        adomovest.First;
        with adomovest do // adoMovestFiltro do
        begin
          NaoProcesse := false;
          while not Eof do
          begin
            if FieldbyName('TIPO').asString = 'E' then
            begin
              if FieldbyName('VALOR').asFloat <> 0 then
              begin
                tvalor := tvalor + FieldbyName('VALOR').asFloat;
              end
              else
              begin // 'e uma devolucao de venda ( não deverá estar acontecendo)
                // showmessage('Devolução de Venda? Compra sem Valor? Codigo:'+tcod);
                tvalor := tvalor +
                  ptRoundUp((tcust_me * FieldbyName('QUANT').asFloat), 2);
              end;

              tquant := tquant + FieldbyName('QUANT').asFloat;
              if (tquant <> 0) and (tvalor <> 0) then
              begin
                tcust_me := ptRoundUp((tvalor / tquant), 4);
                tdata_cus := FieldbyName('DATA').asDAteTime;
              end
              else
              begin
                Next;
                continue;
              end;
              // verifica se esta entrada (compra) é do mesmo dia o que afeta o
              // valor do custo medio das anteriores
              adoAux_atual.Filter := '( COD = ' +
                QuotedStr(FieldbyName('COD').asString) + ' ) ' +
                ' AND (INICIO = #' + Formatdatetime('dd/mm/yyyy',
                tdata_cus) + '#) ';

              adoAux_atual.Filtered := true;
              if adoAux_atual.RecordCount > 0 then
              begin
                while not adoAux_atual.Eof do
                begin
                  adoAux_atual.Edit;
                  adoAux_atual.FieldbyName('PUNIT').asFloat := tcust_me;
                  adoAux_atual.FieldbyName('QUANT').asFloat := tquant;
                  adoAux_atual.FieldbyName('VALOR').asFloat := tvalor;
                  adoAux_atual.POst;
                  adoAux_atual.Next;
                end;
              end;
              adoAux_atual.Filtered := false;

              adoAux_atual.INSert;
              adoAux_atual.FieldbyName('ID_MOV').asInteger := FieldbyName('ID')
                .asInteger;
              adoAux_atual.FieldbyName('COD').asString :=
                FieldbyName('COD').asString;
              adoAux_atual.FieldbyName('INICIO').asDAteTime := tdata_cus;
              adoAux_atual.FieldbyName('FIM').asDAteTime := Date();
              adoAux_atual.FieldbyName('QUANT').asFloat := tquant;
              adoAux_atual.FieldbyName('VALOR').asFloat := tvalor;
              adoAux_atual.FieldbyName('PUNIT').asFloat := tcust_me;
              adoAux_atual.POst;
            end
            else if FieldbyName('TIPO').asString = 'S' then
            begin
              quant_sai := FieldbyName('QUANT').asFloat;
              vlr_sai := ptRoundUp((tcust_me * quant_sai), 2);
              tvalor := tvalor - vlr_sai;
              tquant := tquant - quant_sai;
            end;

            Next;
          end;
        end;
      except
        result.Add('0');
        result.Add('Erro ao Atualizar MOVEST.Codigo:' + tcod);
        // result.Add(arraycodigos);
        raise;
      end;

      adoCadest.Next;
    end;

    adoCadest.First;
    while not adoCadest.Eof do
    begin
      adoAux_atual.Filtered := false;
      adoAux_atual.Filter := 'COD = ' + QuotedStr(adoCadest.FieldbyName('COD')
        .asString);
      adoAux_atual.Filtered := true;
      if adoAux_atual.RecordCount < 1 then
      begin
        adoCadest.Next;
        continue
      end;
      adoAux_atual.SORT := 'INICIO DESC';
      adoAux_atual.First;
      if (indexEscolha <> 2) then
      // não altera quando a opção é só atualizar as compras
      begin
        str := 'UPDATE CADEST SET QUANT = ' +
          SubstituaVirgula
          (Format('%g', [adoAux_atual.FieldbyName('QUANT').asFloat])) + ', ' +
          ' VALOR = ' + SubstituaVirgula
          (Format('%g', [adoAux_atual.FieldbyName('VALOR').asFloat])) + ', ' +
          ' DATA = cTOD(' + QuotedStr(Formatdatetime('mm/dd/yyyy',
          adoAux_atual.FieldbyName('INICIO').asDAteTime)) + ') ' +
          ' WHERE COD = ' + QuotedStr(adoAux_atual.FieldbyName('COD').asString);
        AdoCommand.CommandText := str;

        try
          AdoCommand.Execute;
        except
          result.Add('0');
          result.Add('Erro Na Alteraçao do Cadest:' + adoAux_atual.FieldbyName
            ('COD').asString);
        end;

      end;
      tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
      adoAux_atual.Next;

      while (not adoAux_atual.Eof) do
      begin
        adoAux_atual.Edit;
        if (tdata1 <> Date()) then
          tdata1 := tdata1 - 1;
        adoAux_atual.FieldbyName('FIM').asDAteTime := tdata1;
        adoAux_atual.POst;

        tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
        adoAux_atual.Next;
      end;

      adoAux_atual.SORT := 'INICIO';
      adoAux_atual.First;

      while not adoAux_atual.Eof do
      begin
        if (indexEscolha <> 2) then
        // Evita atualizar as saidas ..necessario para manter compatibilidade com o passado
        begin
          str := 'UPDATE MOVEST SET PUNIT = ' +
            SubstituaVirgula
            (Format('%g', [adoAux_atual.FieldbyName('PUNIT').asFloat])) + ', ' +
            'VALOR = ROUND(QUANT * PUNIT,2) ' + ' WHERE (COD = ' +
            QuotedStr(adoAux_atual.FieldbyName('COD').asString) + ') AND ' +
            ' (TIPO = ''S'') AND ' + ' (TIPO2 <> ''T'') AND ' +
            ' (DATA BETWEEN CTOD(' +
            QuotedStr(Formatdatetime('mm/dd/yyyy',
            adoAux_atual.FieldbyName('INICIO').asDAteTime)) + ') AND ' +
            ' CTOD(' + QuotedStr(Formatdatetime('mm/dd/yyyy',
            adoAux_atual.FieldbyName('FIM').asDAteTime)) + ') ) ';

          AdoCommand.CommandText := str;

          try
            AdoCommand.Execute;
          except
            result.Add('0');
            result.Add('Erro Na Alteraçao do Movest:' + adoAux_atual.FieldbyName
              ('COD').asString);
          end;
        end;
        // no caso da compra a atualização é diferente
        if (adoAux_atual.FieldbyName('Id_MOV').asInteger <> 0) then
        begin
          str := 'UPDATE MOVEST SET PUNIT = ' +
            SubstituaVirgula
            (Format('%g', [adoAux_atual.FieldbyName('PUNIT').asFloat])) +
            ' WHERE (ID = ' + adoAux_atual.FieldbyName('Id_MOV').asString + ')';
          AdoCommand.CommandText := str;

          try
            AdoCommand.Execute;
          except
            result.Add('0');
            result.Add('Erro Na Alteraçao COMPRA do Movest:' +
              adoAux_atual.FieldbyName('COD').asString);
          end;
        end;

        adoAux_atual.Next;
      end;
      adoCadest.Next;
    end;

  finally
    adoCadest.Destroy;
    adomovest.Destroy;
  end;

  result.Add('1');
  result.Add('Sucesso');

end;

{ function TAtualizaEstoqueServer.Jato_AtualizeTodosSim(tdata1, tdata2: TDateTime;
  diretoriobase: string): TJSONArray;

  var
  adoCadest: TAdoDataSet;
  adomovest: TAdoDataSet;
  adoMovestPesquisa, FiltroTeste: TAdoDataSet;
  tfiltro: string;
  ConnStr: WideString;
  AdoCommand: TAdoCommand;
  str: string;
  tdata_ini, tdata_cus, tdata_pesq: TDateTime;
  tquant, tvalor, tcust_me: double;
  vlr_sai, quant_sai: double;
  tcod: string;
  objins: TObjParcIns;
  NaoProcesse: Boolean;
  diretorio, diretoriocampotrabalho: string;
  j: Integer;
  arraycodigos: TJSONArray;
  adoAux_atual: TAdoDataSet;
  begin
  result := TJSONArray.Create;

  arraycodigos := TJSONArray.Create;


  // tcod :=  Format('%g',[1234.5667]);

  FiltroTeste := TAdoDataSet.Create(self);
  diretorio := diretoriobase + '\DADOS';
  diretoriocampotrabalho := diretoriobase + '\DADOS';
  // oparceria.Execute(diretoriocampotrabalho);
  // omodelo.cliente := '';
  // omodelo.Execute(diretoriocampotrabalho);

  // não zere cadastro
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := ConnStr;
  if (tdata1 < strtodate('01/01/2000')) then
  begin
  if (tdata_pesq > tdata1) then
  tdata_pesq := tdata1;
  end;
  try

  adoAux_atual := TAdoDataSet.Create(self);

  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'COD';
  DataType := ftString;
  Size := 4;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'QUANT';
  DataType := ftBCD;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'VALOR';
  DataType := ftBCD;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'PUNIT';
  DataType := ftBCD;
  end;

  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'INICIO';
  DataType := ftDate;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'FIM';
  DataType := ftDate;
  end;
  with adoAux_atual.FieldDefs.AddFieldDef do
  begin
  Name := 'ID_MOV';
  DataType := ftInteger;
  end;

  adoAux_atual.CreateDataSet;

  adoMovestPesquisa := TAdoDataSet.Create(self);
  adomovest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adomovest.ConnectionString := ConnStr;
  adomovest.CommandText := 'SELECT * FROM MOVEST ' + ' WHERE ' +
  '(DATA >= CTOD(''' + Formatdatetime('mm/dd/yyyy', strtodate('01/01/2000'))
  + ''') ) AND (DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy', tdata2) +
  ''') ) AND (TIPO2 <> ''T'') AND (COD <> '''') ' +
  ' ORDER BY COD,DATA,TIPO';

  adomovest.CursorLocation := clUseClient;
  adomovest.Active := true;

  adoCadest := TAdoDataSet.Create(self); // CoRecordSet.Create;
  adoCadest.ConnectionString := ConnStr;
  adoCadest.CommandType := CmdText;
  adoCadest.CommandText := 'SELECT * FROM CADEST ' + ' WHERE COD <> ''''  ' +
  ' ORDER BY COD';
  adoCadest.CursorLocation := clUseClient;
  adoCadest.Active := true;
  adoCadest.First;

  while not adoCadest.Eof do
  begin

  // if adoAux_atual.RecordCount > 100 then break;
  tquant := 0;
  tvalor := 0;

  tcod := adoCadest.FieldbyName('COD').asString;

  tcust_me := 0;

  try
  tfiltro := '(COD = ''' + tcod + ''')';
  adomovest.Filtered := false;
  adomovest.Filter := tfiltro;
  adomovest.Filtered := true;
  adomovest.SORT := 'DATA,TIPO';
  if (adomovest.RecordCount < 1) then
  begin
  adoCadest.Next;
  continue;
  end;

  adomovest.First;
  with adomovest do // adoMovestFiltro do
  begin
  NaoProcesse := false;
  while not Eof do
  begin
  if FieldbyName('TIPO').asString = 'E' then
  begin
  if FieldbyName('VALOR').asFloat <> 0 then
  begin
  tvalor := tvalor + FieldbyName('VALOR').asFloat;
  end
  else
  begin // 'e uma devolucao de venda ( não deverá estar acontecendo)
  // showmessage('Devolução de Venda? Compra sem Valor? Codigo:'+tcod);
  tvalor := tvalor +
  ptRoundUp((tcust_me * FieldbyName('QUANT').asFloat), 2);
  end;

  tquant := tquant + FieldbyName('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptRoundUp((tvalor / tquant), 4);
  tdata_cus := FieldbyName('DATA').asDAteTime;
  end
  else
  begin
  Next;
  continue;
  end;
  adoAux_atual.INSert;
  adoAux_atual.FieldbyName('ID_MOV').asInteger := FieldbyName('ID')
  .asInteger;

  adoAux_atual.FieldbyName('COD').asString :=
  FieldbyName('COD').asString;
  adoAux_atual.FieldbyName('INICIO').asDAteTime := tdata_cus;
  adoAux_atual.FieldbyName('FIM').asDAteTime := Date();
  adoAux_atual.FieldbyName('QUANT').asFloat := tquant;
  adoAux_atual.FieldbyName('VALOR').asFloat := tvalor;
  adoAux_atual.FieldbyName('PUNIT').asFloat := tcust_me;
  adoAux_atual.POst;
  end
  else if FieldbyName('TIPO').asString = 'S' then
  begin
  quant_sai := FieldbyName('QUANT').asFloat;
  vlr_sai := ptRoundUp((tcust_me * quant_sai), 2);

  tvalor := tvalor - vlr_sai;
  tquant := tquant - quant_sai;
  end;

  Next;
  end;
  end;
  except
  result.Add('0');
  result.Add('Erro ao Atualizar MOVEST.Codigo:' + tcod);
  // result.Add(arraycodigos);
  raise;
  end;

  adoCadest.Next;
  end;
  adoCadest.First;
  while not adoCadest.Eof do
  begin
  adoAux_atual.Filtered := false;
  adoAux_atual.Filter := 'COD = ' + QuotedStr(adoCadest.FieldbyName('COD')
  .asString);
  adoAux_atual.Filtered := true;
  if adoAux_atual.RecordCount < 1 then
  begin
  adoCadest.Next;
  continue
  end;
  adoAux_atual.SORT := 'INICIO DESC';
  adoAux_atual.First;
  adoCadest.Edit;
  adoCadest.FieldbyName('QUANT').asFloat :=
  adoAux_atual.FieldbyName('QUANT').asFloat;
  adoCadest.FieldbyName('VALOR').asFloat :=
  adoAux_atual.FieldbyName('VALOR').asFloat;
  adoCadest.FieldbyName('DATA').asDAteTime :=
  adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoCadest.POst;

  adoAux_atual.First;
  tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoAux_atual.Next;
  while (not adoAux_atual.Eof) do
  begin
  adoAux_atual.Edit;
  if (tdata1 <> Date()) then
  tdata1 := tdata1 - 1;
  adoAux_atual.FieldbyName('FIM').asDAteTime := tdata1;
  adoAux_atual.POst;
  tdata1 := adoAux_atual.FieldbyName('INICIO').asDAteTime;
  adoAux_atual.Next;
  end;

  adoAux_atual.SORT := 'INICIO';
  adoAux_atual.First;

  while not adoAux_atual.Eof do
  begin
  str := 'UPDATE MOVEST SET PUNIT = ' +
  SubstituaVirgula
  (Format('%g', [adoAux_atual.FieldbyName('PUNIT').asFloat])) + ', ' +
  'VALOR = ROUND(QUANT * PUNIT,2) ' + ' WHERE (COD = ' +
  QuotedStr(adoAux_atual.FieldbyName('COD').asString) + ') AND ' +
  ' (TIPO = ''S'') AND (TIPO2 <> ''T'') AND ' + ' (DATA BETWEEN CTOD(' +
  QuotedStr(Formatdatetime('mm/dd/yyyy',
  adoAux_atual.FieldbyName('INICIO').asDAteTime)) + ') AND ' + ' CTOD('
  + QuotedStr(Formatdatetime('mm/dd/yyyy',
  adoAux_atual.FieldbyName('FIM').asDAteTime)) + ') ) ';

  AdoCommand.CommandText := str;

  try
  AdoCommand.Execute;
  except
  result.Add('0');
  result.Add('Erro Na Alteraçao do Movest:' + adoAux_atual.FieldbyName
  ('COD').asString);
  end;

  // no caso da compra a atualização é diferente
  if (adoAux_atual.FieldbyName('Id_MOV').asInteger <> 0) then
  begin
  str := 'UPDATE MOVEST SET PUNIT = ' +
  SubstituaVirgula
  (Format('%g', [adoAux_atual.FieldbyName('PUNIT').asFloat])) +
  ' WHERE (ID = ' + adoAux_atual.FieldbyName('ID_MOV').asString + ')';
  AdoCommand.CommandText := str;

  try
  AdoCommand.Execute;
  except
  result.Add('0');
  result.Add('Erro Na Alteraçao COMPRA do Movest:' +
  adoAux_atual.FieldbyName('COD').asString);
  end;

  end;

  adoAux_atual.Next;
  end;
  adoCadest.Next;
  end;

  finally
  adoCadest.Destroy;
  adomovest.Destroy;
  // adoMovestPesquisa.Destroy;
  end;

  result.Add('1');
  result.Add('Sucesso');
  end;
}
{ function TAtualizaEstoqueServer.ValoresParc(const DataSet: TDataSet;
  tvalor: double): TObjParcIns;
  begin
  result := TObjParcIns.Create;
  with DataSet DO
  begin
  with result do
  begin
  Quant_PA := 0;
  QUANT_FR := 0;
  if FieldbyName('QUANT').asFloat <> 0 then
  QUANT_FR := FieldbyName('QUANT').asFloat;
  VLR_PA := 0;
  VLR_FR := 0;
  if tvalor <> 0 then
  VLR_FR := tvalor;
  tprod := '';

  end;

  if (trim(FieldbyName('NUM_MOD').asString) = '') then
  exit;

  if (trim(omodelo.ModeloNatureza(FieldbyName('NUM_MOD').asString)) <>
  'CUSTEIO') AND
  (trim(omodelo.ModeloNatureza(FieldbyName('NUM_MOD').asString)) <>
  'CUST.PARCEIRO') AND
  (trim(omodelo.ModeloNatureza(FieldbyName('NUM_MOD').asString)) <>
  'CUST.OUTORGAN') then
  exit;
  result.tprod := omodelo.ModeloProduto(FieldbyName('NUM_MOD').asString);

  if result.tprod = '' then
  exit;

  if oparceria.Ver_Parceria(FieldbyName('QUADRA').asString,
  FieldbyName('GLEBA').asString, result.tprod,
  FieldbyName('DATA').asDAteTime) = true then
  begin
  with result do
  begin
  if trim(omodelo.ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUSTEIO'
  then
  begin
  QUANT_FR := ptRound((FieldbyName('QUANT').asFloat / 2), 2);
  Quant_PA := FieldbyName('QUANT').asFloat - QUANT_FR;
  VLR_FR := ptRound((tvalor / 2), 2);
  VLR_PA := tvalor - VLR_FR;
  end
  else if trim(omodelo.ModeloNatureza(FieldbyName('NUM_MOD').asString)) = 'CUST.OUTORGAN'
  then
  begin
  QUANT_FR := FieldbyName('QUANT').asFloat;
  Quant_PA := 0;
  VLR_FR := tvalor;
  VLR_PA := 0;
  end
  else
  begin
  QUANT_FR := 0;
  Quant_PA := FieldbyName('QUANT').asFloat;
  VLR_FR := 0;
  VLR_PA := tvalor;
  end;
  end;
  end;
  end;
  end;
}
{ function ptRound(tvalor: double; numero: cardinal): double;
  const
  divisor: array [1 .. 5] of Integer = (10, 100, 1000, 10000, 100000);
  begin
  result := tvalor;
  if numero > 5 then
  begin
  // ShowMessage('Limite de PtRound = 5');
  exit;
  end;

  try
  result := (round(tvalor * divisor[numero]) / divisor[numero]);
  except
  result := tvalor;
  raise;
  end;
  end; }
{
  function Ver_Parceria(tqua,tgleba,tprod:string;tdata:TDate):Boolean;
  var
  tactive : boolean;
  tindex : string;
  bMark : TBookMark;
  begin
  result := false;
  try

  with dmTrab.tblPrgArea do
  begin
  tactive := active;
  tindex := IndexName;
  if active = false then active := true;
  bMArk := GetBookMark;
  IndexName := 'IPRG2';
  IndexDefs.Update;
  SetKey;
  FieldbyName('GLEBA').AsString := tgleba;
  FieldbyName('PROD').AsString := tprod;
  GoToNearest;
  while (not eof) and (FieldbyName('GLEBA').AsString = tgleba)
  and (FieldbyName('PROD').AsString = tprod)   do
  begin
  if (fieldbyName('QUA').isNull) or
  (fieldbyName('QUA').asString = tqua) then
  begin
  if (trunc(tdata) >= trunc(FieldbyName('INICIO').asDateTime)) and
  (trunc(tdata) <= trunc(FieldbyName('FIM').asDateTime)) then
  begin
  result := true;
  break;
  end;
  end;
  next;
  end;
  if tindex <> 'IPRG2' then
  begin
  IndexName := tindex;
  IndexDefs.Update;
  end;
  GotoBookMark(bMark);
  FreeBookMark(bMark);
  active := tactive;
  end;

  except
  ShowMessage('Erro de acesso Tabela:tlbPrgArea');
  raise;

  end;

  end;

  {function ModeloNatureza(tcod:string):string;
  var
  i : integer;
  bMark :TBookMark;
  velhoIndex : string;
  begin
  result := '';
  with DmTrab.tblModelo do
  begin
  if active = false then active :=true;
  IndexDefs.Update;
  velhoindex := IndexName;
  IndexName := 'IMOD3';
  bMark := GetBookMark;
  SetKey;
  FieldbyName('NUM').AsString := tcod;
  FieldbyName('COD').AsString := '';
  IF GotoKey then
  begin
  if trim(FieldbyName('Tipo').asString) = 'I' then
  result := 'INVESTIMENTO '
  else if trim(FieldbyName('Tipo').asString) = 'M' then
  result := 'MANUT.INVEST.'
  else if trim(FieldbyName('Tipo').asString) = 'C' then
  result := 'CUSTEIO      '
  else if trim(FieldbyName('Tipo').asString) = 'R' then
  result := 'RECEITA      '
  else if trim(FieldbyName('Tipo').asString) = 'T' then
  result := 'TRANSFERENCIA'
  else   if trim(FieldbyName('Tipo').asString) = 'P' then
  result := 'CUST.PARCEIRO'
  else   if trim(FieldbyName('Tipo').asString) = 'O' then
  result := 'CUST.OUTORGAN'

  else if trim(FieldbyName('Tipo').asString) = '' then
  result := 'Sem Definição';

  end;
  GoToBookMark(BMark);
  FreeBookMark(bMark);
  IndexName := velhoIndex;
  end;
  end;
  function ModeloProduto(tcod:string):string;
  var
  i : integer;
  bMark :TBookMark;
  velhoIndex : string;
  begin
  result := '';
  with DmTrab.tblModelo do
  begin
  if active = false then active :=true;
  IndexDefs.Update;
  velhoindex := IndexName;
  IndexName := 'IMOD3';
  bMark := GetBookMark;
  SetKey;
  FieldbyName('NUM').AsString := tcod;
  FieldbyName('COD').AsString := '';
  GotoNearest;
  if (not eof) and (FieldbyName('NUM').AsString = tcod) then
  begin
  result := FieldbyName('CULT').AsString;
  end;
  GoToBookMark(BMark);
  FreeBookMark(bMark);
  IndexName := velhoIndex;
  end;
  end;

}

{ TClassParceria }

constructor TClassParceria.Create(AOwner: TComponent);
begin
  inherited;
  FAdoParceria := TAdoDataSet.Create(self);

end;

destructor TClassParceria.Destroy;
begin
  if (FAdoParceria <> nil) then
    FAdoParceria.Destroy;
  inherited;
end;

function TClassParceria.Execute(odir: string): Boolean;
begin
  FAdoParceria.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    odir + ';';
  FAdoParceria.CommandText :=
    'SELECT cod , ncontra, gleba , qua, prod, inicio, fim, parc ' +
    ' FROM PRGAREA WHERE (ALLTRIM(gleba) <> '''') order by gleba,inicio ';

  try
    FAdoParceria.Active := true;
  except

  end;

end;

function TClassParceria.Ver_Parceria(quadra, gleba, produto: string;
  data: TDateTime): Boolean;
var
  adodataset: TAdoDataSet;
  tfiltro: string;
begin
  tfiltro := ' (GLEBA = ''' + gleba + ''') ' + ' AND (PROD =''' + produto +
    ''') ' + ' AND (INICIO <= ''' + Formatdatetime('mm/dd/yyyy', data) + ''') '
    + ' AND (FIM >=  ''' + Formatdatetime('mm/dd/yyyy', data) + ''' ) ';
  result := false;
  adodataset := TAdoDataSet.Create(self);
  adodataset.REcordSet := RetornaFiltroAdo(tfiltro, FAdoParceria);

  with adodataset do
  begin
    while (not Eof) do
    begin
      if (FieldbyName('QUA').asString = '') or
        (FieldbyName('QUA').asString = quadra) then
      begin
        result := true;
        break;
      end;
      Next;
    end;
  end;
  adodataset.Destroy;
end;

function RetornaFiltroAdo(tfiltro: string; adodataset: TAdoDataSet): _recordset;
begin
  adodataset.Filtered := false;
  adodataset.Filter := tfiltro;
  adodataset.Filtered := true;
  result := CloneRecordset(adodataset.REcordSet);
  adodataset.Filter := '';
  adodataset.Filtered := false;
  // result := adodataset.Recordset.Clone(adLockReadOnly);
  // result.Filter := tfiltro;

end;

function CloneRecordset(const data: _recordset): _recordset;
var
  newRec: _recordset;
  stm: Stream;
begin
  newRec := CoRecordset.Create as _recordset;
  stm := CoStream.Create;
  data.Save(stm, adPersistADTG);
  newRec.Open(stm, EmptyParam, CursorTypeEnum(adOpenUnspecified),
    LockTypeEnum(adLockUnspecified), 0);
  result := newRec;
end;

end.
{
  uso do locate...
  // keyvalues:array of variant;
  setlength(keyvalues,2);
  keyvalues[0] := gleba;
  keyvalues[1] := produto;              //loCaseInsensitive loPartialKey

  result := FAdoParceria.Locate('GLEBA;PROD',keyvalues,[loCaseInsensitive,loCaseInsensitive]);
}
