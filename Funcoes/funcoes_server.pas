unit funcoes_server;

interface

uses DBXJSON, MetodoExposto, System.SysUtils, AdoParsePt, ADODB, DB, stdctrls,
  ADOint, Dialogs, Windows, funcoes_uti_API,
  funcoes_uti, variants, Classes, System.Json, funcoes_ClassApi;

type
  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
    tnum: string;
  end;

function ReportFileTimes(const FileName, tipo: string): TDateTime;

// auxiliares de gravar,alterar,excluir no servidor...
function GraveRegistro(DataSet: TDataSet; diretorio, nometabela: string)
  : Boolean; overload;

function DeleteRegistro(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;

// auxiliares de gravar,alterar,excluir no servidor...
function GraveRegistro(DataSet: TDataSet; diretorio, nometabela: string;
  ExcluaCampos: TStrings): Boolean; overload;

function GraveRegistroComID(DataSet: TDataSet; diretorio, nometabela: string;
  tid: integer): Boolean;

function InsereRegistroComID(DataSet: TDataSet; diretorio, nometabela: string;
  tid: integer; ExcluaCampos: TStrings): Boolean;

// genericos pesquisa no server
function DevolveQuery(sqlstring: string; diretorio: string; index: string;
  adodataset: TAdoDataSet): TAdoDataSet;

function Devolve_SP_SIMPLES(oJson: TJsonArray; adodataset: TAdoDataSet)
  : TAdoDataSet;
function Devolve_SP_MULTI(oJson: TJsonArray; AdoDataSets: TList): TList;

function Devolve_QUERY_MULTI(Queries: TStrings; AdoDataSets: TList): TList;

// atividade POnto
function PegAtividadeCLTPONTO(Args: TDBXCallback; inicio, fim: Tdate;
  diretorio: string; IncluiDemitidos: Boolean; Organiza: Boolean): TAdoDataSet;

function GenericoPesquisaCampo(str, path: string): TJsonArray;
function ListaTabelas(path: string): TStrings;

function GenericoAdoEdite(str, path: string): Boolean;
function GenericoAdoEditeDiversos(str: TJsonArray; path: string): Boolean;

function TestePathnoServidor(path: string): Boolean;
function DBFLOCAL_GenericoAdoEditeDiversos(str: TJsonArray; path: string): Boolean;

// específicos pesquisa no server
function Ache_Desc2(tcampo: string): string;
function Ache_Descricao(tcampo: string): string;
function Ache_Emissor(tcampo: string): string;
function NomeDoBanco(tcampo: string): string;

function CLTCadNome(tcod: string): string;
function CLTCadCod(tnome: string): string;

function CLTCadCentro(tcod: string): string;
function CLTCAD_Demi(tcampo: string): Tdate;
function CLTCAD_Nome(tcampo: string): string;

function TipoMovDesc(tcod: integer): string; // tipomov
function TipoMovTPMOV(tcod: String): integer;

function TipoProdTipo(tcod: String): integer;
function TipoProdDesc(tcod: integer): string;

// Certificado
function CertificadoDesc(tcod: integer): string;
function DESC_NCERTIF(tcod: String): integer;
// complemento kg venda
function ComplementoDesc(tcod: integer): string;
function ComplementoDESC_N(tcod: String): integer;

function ServicoDesc(tcod: string): string; // servic
function ServicoCod(tcod: string): string; // servic
function ServicoUnid(tcod: string): string;

function ProdutoDesc(tcod: string): string; // catprod
function ProdutoUnid(tcod: string): string;
function ProdutoDesc_Cod(tcod: string): string;

function ModeloDesc(tcod: string): string; // modelo
function ModeloCod(tdesc: string): string;
function ModeloProduto(tcod: string): string; // modelo
function ModeloNatureza(tcod: string): string;
function ModeloCultura(tcod: string): string; // modelo

function CulturaDesc(tcod: string): string; // modelo
function VariedadeCulturaDesc(tcod, tcult: string): string;
function VariedadeCulturaDescNovo(tcod, tcult: string): string;

function EstoqueDesc(tcod: string): string; // cadest
function NomeFirma(tcod: string): string; // FIRMA
function EstoqueUnid(tcod: string): string; // cadest
function EstoqueDesc_Unid(tcod: string): string;
// classmat
function ESTOQUE_TPMAT(tcod: string): string;
function ICODSER_ClassMat(tcod: string): integer;

function DepositoDesc(tcod: string): string; // Armazem

function GlebaDesc(tcod: string): string;
function Gleba_Pela_Data(tqua: string; tdata: Tdate): string;
function SetorAtual(tgleba: string): string; // da gleba..
function SetorAtual_pelaData(tgleba: string; tdata: Tdate): string;
// da gleba..

function Setor_Pela_Data(tqua: string; tdata: Tdate): string;
function SetorDesc(tcod: string): string;
function DescClassMat(tcod: string): string;
function CodClassMat(tnome: string): string;
function NegocioAtual(tsetor: string): integer;
function CavaloCulturaDesc(tcod, tcult: string): string;
function QuadraSetor_pela_Data(tqua: string; tdata: Tdate): string;

function NomedaEmpresa(tcod: string): string;

procedure PreenchaServer_CbCentro(var CbGleba: TCustomComboBox; tsetor: String);
procedure PreenchaServer_CbQuadra(var CbQuadra: TCustomComboBox;
  tgleba: String);
procedure PreenchaServer_CbSetores(var CbSetor: TCustomComboBox);

function MaxCampo(campo, nometabela, diretorio: string): integer;

function RetornaFiltroAdo(tfiltro: string; adodataset: TAdoDataSet): _recordset;
// Filtro para qualquer adodataset...

function CloneRecordset(const Data: _recordset): _recordset;
function NovoCloneRecordSet(otableOrigem, oTableDestino: TAdoDataSet)
  : TAdoDataSet;

function DevolveMySqlQuery(sqlstring: string; database, user, password: string;
  adodataset: TAdoDataSet): TAdoDataSet;

function PackAdoTabela(nometabela: string): Boolean;

implementation

uses u_dmAdofinan;

function ReportFileTimes(const FileName, tipo: string): TDateTime;

  procedure ReportTime(const Name: string; const FileTime: TFileTime);
  var
    SystemTime, LocalTime: TSystemTime;
  begin
    if not FileTimeToSystemTime(FileTime, SystemTime) then
      RaiseLastOSError;
    if not SystemTimeToTzSpecificLocalTime(nil, SystemTime, LocalTime) then
      RaiseLastOSError;
  end;

var
  fad: TWin32FileAttributeData;
  adata: TFileTime;
begin
  result := 0;
  if not GetFileAttributesEx(PChar(FileName), GetFileExInfoStandard, @fad) then
    RaiseLastOSError;
  if uppercase(tipo) = uppercase('Modified') then
    result := FileTimetoDateTime(fad.ftLastWriteTime)
  else if uppercase(tipo) = uppercase('Acessed') then
    result := FileTimetoDateTime(fad.ftLastAccessTime)

  else if uppercase(tipo) = uppercase('Created') then
    result := FileTimetoDateTime(fad.ftCreationTime);

  // result := FileTimetoDateTime(fad.ftLastWriteTime);
  { Result.AddObject('Created', fad.ftCreationTime);
    Result.AddObject('Modified', fad.ftLastWriteTime);
    Result.AddObject('Accessed', fad.ftLastAccessTime); }
end;

/// /  Rotina MSQL

function DevolveMySqlQuery(sqlstring: string; database, user, password: string;
  adodataset: TAdoDataSet): TAdoDataSet;
var
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
begin
  try
    if (not DmAdoFinan.SqlConnection1.Connected) then
      DmAdoFinan.SqlConnection1.Connected := true;

    ClassTeste := TServerMethods1Client.Create
      (DmAdoFinan.SqlConnection1.DBXConnection);
    jsonclass := ClassAdoParse.Create;
    // arrayjson := AdoMySqlQuery(datasource,sqlstring);
    arrayjson := ClassTeste.AdoMySqlQuery(database, user, password, sqlstring);
    if adodataset.Active then
      adodataset.Active := false;
    result := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);
  except
    ShowMessage('Pesquisa Invalida:' + sqlstring);
    raise;
  end;
end;

function GenericoAdoMySqlEdite(str, database, user, password: string): Boolean;
var
  serverclass: TServerMethods1Client;
begin
  result := true;
  try
    if (not DmAdoFinan.SqlConnection1.Connected) then
      DmAdoFinan.SqlConnection1.Connected := true;
    serverclass := TServerMethods1Client.Create
      (DmAdoFinan.SqlConnection1.DBXConnection);
    // try
    serverclass.AdoMySqlEdite(database, user, password, str);
    // except

    // ShowMessage('Problemas na Edição/Deleção da tabela')
    // end;

  except
    result := false;
    raise;
  end;

end;

function MySqlGraveRegistro(DataSet: TDataSet;
  database, user, password, nometabela: string): Boolean;
var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
begin
  result := false;
  { if DataSet.State in [dsInsert] then
    begin
    try
    tid:=1;
    str := 'Select MAX(ID) from '+nometabela;
    arrayjson :=   GenericoPesquisaCampo(str,diretorio);
    if (arrayjson.Size > 0) then
    begin
    tid := strtoint(arrayjson.Get(0).Value)+1;
    end;
    if tid <> 0 then
    with DataSet do  FieldByName('ID').asInteger := tid;
    except
    DataSet.Cancel;
    Abort;
    end;
    end; }
  if (DataSet is TCustomAdoDataSet) then
  begin
    str := '';
    if DataSet.State in [dsInsert] then
    begin
      str := ConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela);
      GenericoAdoMySqlEdite(str, database, user, password);
    end
    else if DataSet.State in [dsEdit] then
    begin
      str := ConstruaAlteracao((DataSet as TCustomAdoDataSet),
        nometabela, 'ID');
      GenericoAdoMySqlEdite(str, database, user, password);
    end;
  end;
end;

function MySqlDeleteRegistro(DataSet: TDataSet;
  database, user, password, nometabela: string): Boolean;
var
  str: string;
begin
  str := ConstruaDelete((DataSet as TCustomAdoDataSet), nometabela, 'ID');
  if str <> '' then
  begin
    if not GenericoAdoMySqlEdite(str, database, user, password) then
      ShowMessage('Problemas na Exclusao da tabela:' + nometabela);
  end;
end;

/// Fim rot MySQL

function MaxCampo(campo, nometabela, diretorio: string): integer;
var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
begin
  result := 0;
  try
    tid := 1;
    str := 'Select MAX(' + campo + ') from ' + nometabela;
    arrayjson := GenericoPesquisaCampo(str, diretorio);
    if (arrayjson.Size > 0) then
    begin
      if (arrayjson.Get(0).Value <> '') then
        tid := strtoint(arrayjson.Get(0).Value) + 1;
    end;
    if tid <> 0 then
      result := tid;
  except
    raise;
  end;

end;

function GraveRegistro(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;
var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
  retorno: string;
begin
  if (DmAdoFinan.UD_APIMODO) or (DmAdoFinan.ApiDBF = 1) then
  begin
    result := false;
    retorno := APIGraveRegistro(DataSet, nometabela, TStringList.Create);
    if (retorno = '0') then
      exit;

    tid := -1;
    try
      tid := strtoint(retorno)
    except
    end;
    if (tid <= 0) then
      exit;

    result := true;
    if (DataSet.State in [dsInsert]) then
    begin
      if (DataSet.FieldByName('ID').AsInteger = 0) then
        DataSet.FieldByName('ID').AsInteger := tid;
    end;
    if result then
    begin
      tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
      if (tid > -1) then
        TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
          .atualizado := false;
    end;
    exit;
  end;
  result := false;
  if DataSet.State in [dsInsert] then
  begin
    try
      tid := 1;
      str := 'Select MAX(ID) from ' + nometabela;
      arrayjson := GenericoPesquisaCampo(str, diretorio);
      if (arrayjson.Size > 0) then
      begin
        if trim(arrayjson.Get(0).Value) = '' then
          tid := 1
        else
          tid := strtoint(arrayjson.Get(0).Value) + 1;
      end;
      if tid <> 0 then
        with DataSet do
          FieldByName('ID').AsInteger := tid;
    except
      DataSet.Cancel;
      Abort;
    end;
  end;
  if (DataSet is TCustomAdoDataSet) then
  begin
    str := '';
    if DataSet.State in [dsInsert] then
    begin
      str := ConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela);
      GenericoAdoEdite(str, diretorio);
    end
    else if DataSet.State in [dsEdit] then
    begin
      str := ConstruaAlteracao((DataSet as TCustomAdoDataSet),
        nometabela, 'ID');
      GenericoAdoEdite(str, diretorio);
    end;
  end;
  tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
  if (tid > -1) then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
      .atualizado := false;
end;

function GraveRegistroComID(DataSet: TDataSet; diretorio, nometabela: string;
  tid: integer): Boolean;
var
  str: string;
  arrayjson: TJsonArray;
  retorno: string;

begin
  if DmAdoFinan.UD_APIMODO then
  begin
    result := false;
    retorno := APIGraveRegistro(DataSet, nometabela, TStringList.Create);
    if (retorno = '0') then
      exit;

    tid := -1;
    try
      tid := strtoint(retorno)
    except
    end;
    if (tid <= 0) then
      exit;

    result := true;
    if (DataSet.State in [dsInsert]) then
    begin
      if (DataSet.FieldByName('ID').AsInteger = 0) then
        DataSet.FieldByName('ID').AsInteger := tid;
    end;
    if result then
    begin
      tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
      if (tid > -1) then
        TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
          .atualizado := false;
    end;
    exit;
  end;

  result := false;
  if DataSet.State in [dsInsert] then
  begin
    try
      if tid <> 0 then
        with DataSet do
          FieldByName('ID').AsInteger := tid;
    except
      DataSet.Cancel;
      Abort;
    end;
  end;
  if (DataSet is TCustomAdoDataSet) then
  begin
    str := '';
    if DataSet.State in [dsInsert] then
    begin
      str := ConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela);
      GenericoAdoEdite(str, diretorio);
    end
    else if DataSet.State in [dsEdit] then
    begin
      str := ConstruaAlteracao((DataSet as TCustomAdoDataSet),
        nometabela, 'ID');
      GenericoAdoEdite(str, diretorio);
    end;
  end;
end;

function InsereRegistroComID(DataSet: TDataSet; diretorio, nometabela: string;
  tid: integer; ExcluaCampos: TStrings): Boolean;

var
  str: string;
  arrayjson: TJsonArray;
  retorno: string;
begin
  if DmAdoFinan.UD_APIMODO then
  begin
    // result := APIGraveRegistro(DataSet, nometabela, TStringList.Create);
    result := false;
    retorno := APIGraveRegistro(DataSet, nometabela, ExcluaCampos);
    if (retorno = '0') then
      exit;

    tid := -1;
    try
      tid := strtoint(retorno)
    except
    end;
    if (tid <= 0) then
      exit;

    result := true;
    if (DataSet.State in [dsInsert]) then
    begin
      // if (DataSet.FieldByName('ID').AsInteger = 0) then
      DataSet.FieldByName('ID').AsInteger := tid;
    end;

    if result then
    begin
      tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
      if (tid > -1) then
        TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
          .atualizado := false;
    end;
    exit;
  end;

  if (ExcluaCampos = nil) then
    ExcluaCampos := TStringList.Create;
  result := false;
  try
    if tid <> 0 then
      with DataSet do
        FieldByName('ID').AsInteger := tid;
  except
    DataSet.Cancel;
    Abort;
  end;
  if (DataSet is TCustomAdoDataSet) then
  begin
    str := '';
    str := ConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela,
      ExcluaCampos);
    GenericoAdoEdite(str, diretorio);

  end;

end;

function DeleteRegistro(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;
var
  str: string;
  tid: integer;
begin
  if ((DmAdoFinan.UD_APIMODO) or (DmAdoFinan.ApiDBF = 1)) then
  begin
    result := APIDeleteRegistro(DataSet, nometabela, 'ID');
    if result then
    begin
      tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
      if (tid > -1) then
        TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
          .atualizado := false;
    end;
    exit;
  end;

  str := ConstruaDelete((DataSet as TCustomAdoDataSet), nometabela, 'ID');

  if str <> '' then
  begin
    if not GenericoAdoEdite(str, diretorio) then
    begin
      ShowMessage('Problemas na Exclusao da tabela:' + nometabela);
      exit;
    end;
  end;
  tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
  if (tid > -1) then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
      .atualizado := false;
end;

function GraveRegistro(DataSet: TDataSet; diretorio, nometabela: string;
  ExcluaCampos: TStrings): Boolean;
var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
  retorno: string;
begin
  if (DmAdoFinan.UD_APIMODO) or (DmAdoFinan.ApiDBF = 1) then
  begin
    result := false;
    retorno := APIGraveRegistro(DataSet, nometabela, ExcluaCampos);
    if (retorno = '0') then
      exit;
    tid := -1;
    try
      tid := strtoint(retorno)
    except
    end;
    if (tid <= 0) then
      exit;
    result := true;
    if (DataSet.State in [dsInsert]) then
    begin
      // if (DataSet.FieldByName('ID').AsInteger = 0) then
      DataSet.FieldByName('ID').AsInteger := tid;
    end;
    if result then
    begin
      tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
      if (tid > -1) then
        TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
          .atualizado := false;
    end;
    exit;
  end;

  result := false;
  if DataSet.State in [dsInsert] then
  begin
    try
      tid := 1;
      str := 'Select MAX(ID) from ' + nometabela;
      arrayjson := GenericoPesquisaCampo(str, diretorio);
      if (arrayjson.Size > 0) then
      begin
        if (arrayjson.Get(0).Value <> '') then
          tid := strtoint(arrayjson.Get(0).Value) + 1;
      end;
      if tid <> 0 then
        with DataSet do
          FieldByName('ID').AsInteger := tid;
    except
      DataSet.Cancel;
      Abort;
    end;
  end;
  if (DataSet is TCustomAdoDataSet) then
  begin
    str := '';
    if DataSet.State in [dsInsert] then
    begin
      str := ConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela,
        ExcluaCampos);
      GenericoAdoEdite(str, diretorio);
    end
    else if DataSet.State in [dsEdit] then
    begin
      str := ConstruaAlteracao((DataSet as TCustomAdoDataSet), nometabela, 'ID',
        ExcluaCampos);
      GenericoAdoEdite(str, diretorio);
    end;
  end;
  tid := DmAdoFinan.AtualizaQueries.IndexOf(uppercase(nometabela));
  if (tid > -1) then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[tid])
      .atualizado := false;
end;

/// / ROTINAS DE TABELAS VIRTUAIS

// CLTCAD
function CLTCadNome(tcod: string): string;
begin
  result := CLTCAD_Nome(tcod);
end;

function CLTCadCod(tnome: string): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin

  result := '';

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLTCAD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CODCAD = ''' + tnome + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('CODCAD').AsString;
    Filtered := false;
  end;

end;

function CLTCadCentro(tcod: string): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin

  result := '';

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLTCAD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CODCAD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('GLECAD').AsString;
    Filtered := false;
  end;

end;

function CLTCAD_Demi(tcampo: string): Tdate;
var
  i: integer;
begin
  result := 0;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLTCAD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CODCAD = ''' + tcampo + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DEMI').AsDateTime;
    Filtered := false;
  end;

end;

function CLTCAD_Nome(tcampo: string): string;
var
  i: integer;
begin
  result := '';

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLTCAD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CODCAD = ''' + tcampo + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NOMECAD').AsString;
    Filtered := false;
  end;

end;




// PLACON

function Ache_Desc2(tcampo: string): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin
  result := '';

  i := DmAdoFinan.AtualizaQueries.IndexOf('PLACON');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUMCONTA = ''' + tcampo + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESC2').AsString;
    Filtered := false;
  end;
end;

function Ache_Descricao(tcampo: string): string;
var
  i: integer;
begin
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('PLACON');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUMCONTA = ''' + tcampo + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRICAO').AsString;
    Filtered := false;
  end;

end;

function Ache_Emissor(tcampo: string): string;
var
  i: integer;
begin
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('PLACON');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(DESC2 = ''' + tcampo + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NUMCONTA').AsString;
    Filtered := false;
  end;

end;



// BANCOS

function NomeDoBanco(tcampo: string): string;
var
  i: integer;
begin
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('BANCOS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NBANCO = ' + tcampo + ')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NOME_BANCO').AsString;
    Filtered := false;
  end;

end;

function TipoProdDesc(tcod: integer): string;
var
  i: integer;
begin
  result := 'COD = ' + inttostr(tcod);
  i := DmAdoFinan.AtualizaQueries.IndexOf('TIPOPROD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filtered := false;
    Filter := '(COD = ' + inttostr(tcod) + ')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRICAO').AsString
    else
      result := 'COD = ' + inttostr(tcod);
    Filtered := false;
  end;
end;

/// / CERTIFICAÇÂO

function CertificadoDesc(tcod: integer): string;
var
  Lista: TStrings;
begin
  result := inttostr(tcod);
  Lista := TStringList.Create;
  Lista.Add('NAO CERTIFICADO');
  Lista.Add('RAIN FOREST    ');
  Lista.Add('UTZ            ');
  Lista.Add('RAINFOREST/UTZ ');
  Lista.Add('INDIFERENTE    ');
  if tcod < 0 then
    exit;
  if tcod = 99 then
    tcod := (Lista.Count - 1);
  result := Lista[tcod];
end;

function DESC_NCERTIF(tcod: String): integer;
var
  Lista: TStrings;
begin

  Lista := TStringList.Create;
  Lista.Add('NAO CERTIFICADO');
  Lista.Add('RAIN FOREST');
  Lista.Add('UTZ');
  Lista.Add('RAINFOREST/UTZ');
  Lista.Add('INDIFERENTE');
  result := Lista.IndexOf(trim(uppercase(tcod)));
  if result = (Lista.Count - 1) then
    result := 99;

end;

function ComplementoDesc(tcod: integer): string;
var
  Lista: TStrings;
begin
  result := inttostr(tcod);
  Lista := TStringList.Create;
  Lista.Add('VENDA');
  Lista.Add('COMPLEMENTO');
  if tcod < 0 then
    exit;
  result := Lista[tcod];
end;

function ComplementoDESC_N(tcod: String): integer;
var
  Lista: TStrings;
begin

  Lista := TStringList.Create;
  Lista.Add('VENDA');
  Lista.Add('COMPLEMENTO');
  result := Lista.IndexOf(trim(uppercase(tcod)));

end;

// TIPOMOV
function TipoMovDesc(tcod: integer): string;
var
  i: integer;
begin
  result := '                           ';
  if tcod = 0 then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('TIPOMOV');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(TPMOV = ' + inttostr(tcod) + ')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRICAO').AsString;
    Filtered := false;
  end;
end;

function TipoMovTPMOV(tcod: String): integer;
var
  i: integer;
begin
  result := 0;
  if tcod = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('TIPOMOV');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(DESCRICAO = ''' + tcod + ''') ';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('TPMOV').AsInteger;
    Filtered := false;
  end;

end;

function TipoProdTipo(tcod: String): integer;
var
  i: integer;
begin
  result := 0;
  if tcod = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('TIPOPROD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(DESCRICAO = ''' + tcod + ''') ';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('COD').AsInteger;
    Filtered := false;
  end;

end;

// SERVICOS
function ServicoDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('SERVIC');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function ServicoCod(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('SERVIC');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(DESCRI = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('COD').AsString;
    Filtered := false;
  end;

end;

function ServicoUnid(tcod: string): string;
var
  i: integer;
begin
  if trim(tcod) = '' then
    exit;
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('SERVIC');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('UNID').AsString;
    Filtered := false;
  end;
end;

// CATPROD  catalogo de produtos
function ProdutoDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualQuery('CATPROD');
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filtered := false;
    Filter := '(COD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function ProdutoUnid(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CATPROD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('UNID_BENE').AsString;
    Filtered := false;
  end;

end;

function ProdutoDesc_Cod(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CATPROD');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(DESCRI = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('COD').AsString;
    Filtered := false;
  end;

end;

// MODELO
function ModeloDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('MODELO');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUM = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRICAO').AsString;
    Filtered := false;
  end;
end;

function ModeloCod(tdesc: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tdesc) = '' then
    exit;
  i := DmAdoFinan.AtualQuery('MODELO');
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(Descricao LIKE ''' + tdesc + ''')'; // like
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NUM').AsString;
    Filtered := false;
  end;

end;

function ModeloProduto(tcod: string): string; // modelo
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('MODELO');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUM = ''' + tcod + ''') AND (COD = '''' )';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('CULT').AsString;
    Filtered := false;
  end;

end;

function ModeloCultura(tcod: string): string; // modelo
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('MODELO');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUM = ''' + tcod + ''') AND (COD = '''' )';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('PROD').AsString;
    Filtered := false;
  end;

end;

function CavaloCulturaDesc(tcod, tcult: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CAVALO');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''') AND (CULTURA = ''' + tcult + ''' )';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function ModeloNatureza(tcod: string): string;
var
  str, ttipo: string;
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  ttipo := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('MODELO');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NUM = ''' + tcod + ''') AND (COD = '''' )';
    Filtered := true;
    if RecordCount > 0 then
      ttipo := FieldByName('TIPO').AsString;
    Filtered := false;
  end;
  if trim(ttipo) = 'I' then
    result := 'INVESTIMENTO '
  else if trim(ttipo) = 'M' then
    result := 'MANUT.INVEST.'
  else if trim(ttipo) = 'C' then
    result := 'CUSTEIO      '
  else if trim(ttipo) = 'R' then
    result := 'RECEITA      '
  else if trim(ttipo) = 'T' then
    result := 'TRANSFERENCIA'
  else if trim(ttipo) = 'P' then
    result := 'CUST.PARCEIRO'
  else if trim(ttipo) = 'O' then
    result := 'CUST.OUTORGAN'
  else if trim(ttipo) = '' then
    result := 'Sem Definição';
end;

// VARIED
function VariedadeCulturaDesc(tcod, tcult: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('VARIED');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''') AND ' + ' (CULTURA = ''' +
      tcult + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

// VARIED
function VariedadeCulturaDescNovo(tcod, tcult: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('VARIED');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CODNOVO = ' + trim(tcod) + ') AND ' + ' (CULTURA = ''' +
      tcult + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCR').AsString;
    Filtered := false;
  end;
end;

// CULTURA
function CulturaDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CULTURA');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;
end;

// CADEST    (CADASTRO MATERIAIS EM ESTOQUE)
function EstoqueDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CADEST');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCR').AsString;
    Filtered := false;
  end;

end;

function EstoqueUnid(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CADEST');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('UNID').AsString;
    Filtered := false;
  end;

end;

function ESTOQUE_TPMAT(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CADEST');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('TP_MAT').AsString;
    Filtered := false;

  end;

end;

function ICODSER_ClassMat(tcod: string): integer;
var
  i: integer;
begin
  result := 0;
  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('CLASSMAT');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('ICODSER').AsInteger;
    Filtered := false;

  end;

end;

function EstoqueDesc_Unid(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CADEST');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := trim(FieldByName('DESCR').AsString) + ' (' +
        trim(FieldByName('UNID').AsString) + ')';
    Filtered := false;
  end;

end;

// Armqzem
function DepositoDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('ARMAZEM');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NOME_DEP').AsString;
    Filtered := false;
  end;

end;

// SETORES
function SetorDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;
  //tcod := Complete(trim(tcod),2);
  i := DmAdoFinan.AtualizaQueries.IndexOf('SETORES');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function NegocioAtual(tsetor: string): integer;
var
  i: integer;
begin
  result := 0;
  if trim(tsetor) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('SETORES');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tsetor + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('NEGOCIO').AsInteger;
    Filtered := false;
  end;

end;

// GLEBAS
function GlebaDesc(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('GLEBAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := ' (COD = ''' + tcod + ''' )';;
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function SetorAtual(tgleba: string): string;
var
  i: integer;
begin
  if trim(tgleba) = '' then
    exit;
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('GLEBAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(FIM = #30/12/1899#) AND (COD = ''' + tgleba + ''' )';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('SETOR').AsString;
    Filtered := false;
  end;

end;

function SetorAtual_pelaData(tgleba: string; tdata: Tdate): string;
// da gleba..
var
  i: integer;
begin
  if trim(tgleba) = '' then
    exit;
  result := '';
  i := DmAdoFinan.AtualizaQueries.IndexOf('GLEBAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin

    Filter := '(COD = ''' + tgleba + ''')';
    Filtered := true;
    Sort := 'INICIO';
    if RecordCount > 0 then
      while not EOF do
      begin
        if FieldByName('INICIO').AsDateTime <= tdata then
        begin
          if ((FieldByName('FIM').AsDateTime < strtodate('01/01/1900')) or
            (FieldByName('FIM').AsDateTime >= tdata)) then
          begin
            result := FieldByName('SETOR').AsString;
            break;
          end;
        end;
        next;
      end;
    Sort := '';
    Filtered := false;
  end;

end;


// CLASSMAT

function DescClassMat(tcod: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tcod) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLASSMAT');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('nome_mat').AsString;
    Filtered := false;
  end;

end;

function CodClassMat(tnome: string): string;
var
  i: integer;
begin
  result := '';
  if trim(tnome) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('CLASSMAT');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(NOME_MAT = ''' + tnome + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('COD').AsString;
    Filtered := false;
  end;

end;

// FIRMA
function NomeFirma(tcod: string): string;
var
  i: integer;
begin
  result := '';

  if trim(tcod) = '' then
    exit;
  i := DmAdoFinan.AtualizaQueries.IndexOf('FIRMA');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(CONTABIL = ''' + tcod + ''')';
    Filtered := true;
    if RecordCount > 0 then
      result := FieldByName('DESCRI').AsString;
    Filtered := false;
  end;

end;

function NomedaEmpresa(tcod: string): string;
var
  i: integer;
  PesqDataSet: TAdoDataSet;
begin
  result := '';
  PesqDataSet := TAdoDataSet.Create(nil);
  PesqDataSet := DevolveQuery
    ('SELECT DESCRICAO FROM PLACON WHERE NUMCONTA = ''00000000''',
    DmAdoFinan.PATH_ESCRITOR, '', PesqDataSet);
  if PesqDataSet.RecordCount > 0 then
    result := PesqDataSet.FieldByName('DESCRICAO').AsString;
  PesqDataSet.Destroy;
end;

procedure PreenchaServer_CbQuadra(var CbQuadra: TCustomComboBox;
  tgleba: String);
var
  guarde: TObjDoc;
  i: integer;
begin
  i := DmAdoFinan.AtualizaQueries.IndexOf('QUADRAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(FIM = #30/12/1899#) AND (GLEBA = ''' + tgleba + ''')';
    Filtered := true;

  end;
  with CbQuadra do
  begin
    Items.Clear;
    with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
    begin
      while not EOF do
      begin
        guarde := TObjDoc.Create;
        guarde.tDoc := FieldByName('QUA').AsString;
        Items.AddObject(FieldByName('QUA').AsString, guarde);
        next;
      end;
      Filtered := false;
    end;

  end;
  // qrQuadras.Destroy;
end;

procedure PreenchaServer_CbCentro(var CbGleba: TCustomComboBox; tsetor: String);
var
  guarde: TObjDoc;
  i: integer;
begin
  i := DmAdoFinan.AtualizaQueries.IndexOf('GLEBAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(FIM = #30/12/1899#)'; // AND (GLEBA = ''' + tgleba + ''')';
    if (tsetor <> '') then
      Filter := Filter + ' AND (SETOR = ''' + tsetor + ''')';
    Filtered := true;

  end;

  with CbGleba do
  begin
    Items.Clear;
    with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
    begin
      // First;
      while not EOF do
      begin
        guarde := TObjDoc.Create;
        guarde.tDoc := FieldByName('COD').AsString;
        Items.AddObject(FieldByName('COD').AsString + ' ' +
          FieldByName('DESCRI').AsString, guarde);
        next;
      end;
      Filtered := false;
    end;
  end;

end;

procedure PreenchaServer_CbSetores(var CbSetor: TCustomComboBox);
var
  guarde: TObjDoc;
  i: integer;
begin

  i := DmAdoFinan.AtualizaQueries.IndexOf('SETORES');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(FIM = #30/12/1899#)'; // AND (GLEBA = ''' + tgleba + ''')';
    Filtered := true;

  end;

  with CbSetor do
  begin
    Items.Clear;
    with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
    begin
      First;
      while not EOF do
      begin
        guarde := TObjDoc.Create;
        guarde.tDoc := FieldByName('COD').AsString;
        Items.AddObject(FieldByName('COD').AsString + ' ' +
          FieldByName('DESCRI').AsString, guarde);
        next;
      end;
      Filtered := false;
    end;
  end;
  // DmAdoFinan.QrSetores.Filtered := false;
end;

function Gleba_Pela_Data(tqua: string; tdata: Tdate): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin
  result := '';
  if trim(tqua) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('QUADRAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(QUA = ''' + tqua + ''')';
    Filtered := true;
    Sort := 'INICIO';
    if RecordCount > 0 then
      while not EOF do
      begin
        if FieldByName('INICIO').AsDateTime <= date then
        begin
          if ((FieldByName('FIM').AsDateTime < strtodate('01/01/1900')) or
            (FieldByName('FIM').AsDateTime >= date)) then
          begin
            result := FieldByName('GLEBA').AsString;
            break;
          end;
        end;
        next;
      end;
    Sort := '';
    Filtered := false;

  end;

end;

function Setor_Pela_Data(tqua: string; tdata: Tdate): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin
  result := '';
  if trim(tqua) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('GLEBAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(COD = ''' + tqua + ''')';
    Filtered := true;
    Sort := 'INICIO';
    if RecordCount > 0 then
      while not EOF do
      begin
        if FieldByName('INICIO').AsDateTime <= date then
        begin
          if ((FieldByName('FIM').AsDateTime < strtodate('01/01/1900')) or
            (FieldByName('FIM').AsDateTime >= date)) then
          begin
            result := FieldByName('SETOR').AsString;
            break;
          end;
        end;
        next;
      end;
    Sort := '';
    Filtered := false;

  end;

end;

function QuadraSetor_pela_Data(tqua: string; tdata: Tdate): string;
var
  ClassTeste: TServerMethods1Client;
  arrayjson: TJsonArray;
  str: string;
  i: integer;
begin
  result := '';
  if trim(tqua) = '' then
    exit;

  i := DmAdoFinan.AtualizaQueries.IndexOf('QUADRAS');
  if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
  then
    TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
  with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
  begin
    Filter := '(QUA = ''' + tqua + ''')';
    Filtered := true;
    Sort := 'INICIO';
    if RecordCount > 0 then
      while not EOF do
      begin
        if FieldByName('INICIO').AsDateTime <= date then
        begin
          if ((FieldByName('FIM').AsDateTime < strtodate('01/01/1900')) or
            (FieldByName('FIM').AsDateTime >= date)) then
          begin
            result := FieldByName('SETOR').AsString;
            break;
          end;
        end;
        next;
      end;
    Sort := '';
    Filtered := false;

  end;

end;

function DevolveQuery(sqlstring: string; diretorio: string; index: string;
  adodataset: TAdoDataSet): TAdoDataSet;
var
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  i: integer;

  ListFields: TStrings;
  oField: TField;
  ListFieldsNotify, ListFieldsDisplay: TStrings;
  oclassfieldnotify: ClassNotifyField;
  oclassdisplayfield: ClassDisplayField;
  existe: Boolean;
begin
  try
    jsonclass := ClassAdoParse.Create;
    if (DmAdoFinan.UD_APIMODO) or (DmAdoFinan.ApiDBF = 1) then
    begin

      if DmAdoFinan.ApiDBF = 1 then
      begin

         arrayjson := ApiDBFAdoQuery(dmAdoFinan.UD_SERVER+dmAdoFinan.PATH_TRABALHO,sqlstring)
      end
      else
         arrayjson := ApiAdoQuery(sqlstring, 1);

    end
    else
    begin
      if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      ClassTeste := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);

      arrayjson := ClassTeste.AdoQuery(DmAdoFinan.UD_SERVER + diretorio,
        sqlstring, index);
    end;
    ListFields := TStringList.Create;
    ListFieldsNotify := TStringList.Create;
    ListFieldsDisplay := TStringList.Create;
    adodataset.Fields.GetFieldNames(ListFields);

    if ListFields.Count > 0 then
      for i := 0 to ListFields.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFields[i]);
        if (oField = nil) then
          continue;

        if Assigned(oField.onchange) or Assigned(oField.onValidate) or
          Assigned(oField.ongetText) or Assigned(oField.onsetText) then
        begin
          oclassfieldnotify := ClassNotifyField.Create;
          if Assigned(oField.onchange) then
          begin
            oclassfieldnotify.onchange := oField.onchange;
            oField.onchange := nil;
          end;
          if Assigned(oField.onValidate) then
          begin
            oclassfieldnotify.onValidate := oField.onValidate;
            oField.onValidate := nil;
          end;
          if Assigned(oField.onsetText) then
          begin
            oclassfieldnotify.onsetText := oField.onsetText;
            oField.onsetText := nil;
          end;
          if Assigned(oField.ongetText) then
          begin
            oclassfieldnotify.ongetText := oField.ongetText;
            oField.ongetText := nil;
          end;
          ListFieldsNotify.AddObject(ListFields[i], oclassfieldnotify);
        end;

        if ((oField.EditMask <> '') or (oField.DataType = ftBCD) or
          (oField.DataType = ftDate) or (oField.DataType = ftInteger) or (oField.DataType = ftLargeInt)) then
        begin
          existe := false;
          oclassdisplayfield := ClassDisplayField.Create;
          if (oField.EditMask <> '') then
          begin
            oclassdisplayfield.Edit := oField.EditMask;
            existe := true;
          end;
          if (oField.DataType = ftBCD) then
          begin
            oclassdisplayfield.Display := (oField as TBCDField).DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftDate) then
          begin
            oclassdisplayfield.Display := (oField as TDateField).DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftInteger) then
          begin
            oclassdisplayfield.Display := (oField as TIntegerField)
              .DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftLargeInt) then
          begin
            oclassdisplayfield.Display := (oField as TLargeIntField)
              .DisplayFormat;
            existe := true;
          end;
          if existe then
            ListFieldsDisplay.AddObject(ListFields[i], oclassdisplayfield);
        end;
      end;

    if adodataset.Active then
      adodataset.Active := false;

    result := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);

    if ListFieldsNotify.Count > 0 then
      for i := 0 to ListFieldsNotify.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFieldsNotify[i]);
        if (oField = nil) then
          continue;
        begin
          oclassfieldnotify := (ListFieldsNotify.Objects[i])
            as ClassNotifyField;
          if (oclassfieldnotify <> nil) then
          begin
            if Assigned(oclassfieldnotify.onchange) then
              oField.onchange := oclassfieldnotify.onchange;
            if Assigned(oclassfieldnotify.onValidate) then
              oField.onValidate := oclassfieldnotify.onValidate;
            if Assigned(oclassfieldnotify.ongetText) then
              oField.ongetText := oclassfieldnotify.ongetText;
            if Assigned(oclassfieldnotify.onsetText) then
              oField.onsetText := oclassfieldnotify.onsetText;

          end;
        end;
      end;

    if (ListFieldsDisplay.Count > 0) then
    begin
      for i := 0 to ListFieldsDisplay.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFieldsDisplay[i]);

        if (oField <> nil) then
        begin

          oclassdisplayfield := ListFieldsDisplay.Objects[i]
            as ClassDisplayField;
          if (oclassdisplayfield <> nil) then
          begin
            if (oField.DataType = ftBCD) then
              (oField as TBCDField).DisplayFormat := oclassdisplayfield.Display;
            if (oField.DataType = ftDate) then
              (oField as TDateField).DisplayFormat :=
                oclassdisplayfield.Display;
            if (oField.DataType = ftInteger) then
              (oField as TIntegerField).DisplayFormat :=
                oclassdisplayfield.Display;
            if (oField.DataType = ftLargeInt) then
              (oField as TLargeIntField).DisplayFormat :=
                oclassdisplayfield.Display;
            oField.EditMask := oclassdisplayfield.Edit;
          end;
        end;
      end;
    end;

  except
    ShowMessage('Pesquisa Invalida:' + sqlstring);
    raise;
  end;
end;

function Devolve_SP_SIMPLES(oJson: TJsonArray; adodataset: TAdoDataSet)
  : TAdoDataSet;
var
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  i: integer;

  ListFields: TStrings;
  oField: TField;
  ListFieldsNotify, ListFieldsDisplay: TStrings;
  oclassfieldnotify: ClassNotifyField;
  oclassdisplayfield: ClassDisplayField;
  existe: Boolean;
begin
  try
    jsonclass := ClassAdoParse.Create;
    arrayjson := API_SP_SIMPLES(oJson);

    ListFields := TStringList.Create;
    ListFieldsNotify := TStringList.Create;
    ListFieldsDisplay := TStringList.Create;
    adodataset.Fields.GetFieldNames(ListFields);

    if ListFields.Count > 0 then
      for i := 0 to ListFields.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFields[i]);
        if (oField = nil) then
          continue;

        if Assigned(oField.onchange) or Assigned(oField.onValidate) or
          Assigned(oField.ongetText) or Assigned(oField.onsetText) then
        begin
          oclassfieldnotify := ClassNotifyField.Create;
          if Assigned(oField.onchange) then
          begin
            oclassfieldnotify.onchange := oField.onchange;
            oField.onchange := nil;
          end;
          if Assigned(oField.onValidate) then
          begin
            oclassfieldnotify.onValidate := oField.onValidate;
            oField.onValidate := nil;
          end;
          if Assigned(oField.onsetText) then
          begin
            oclassfieldnotify.onsetText := oField.onsetText;
            oField.onsetText := nil;
          end;
          if Assigned(oField.ongetText) then
          begin
            oclassfieldnotify.ongetText := oField.ongetText;
            oField.ongetText := nil;
          end;
          ListFieldsNotify.AddObject(ListFields[i], oclassfieldnotify);
        end;

        if ((oField.EditMask <> '') or (oField.DataType = ftBCD) or
          (oField.DataType = ftDate) or (oField.DataType = ftInteger) or (oField.DataType = ftLargeInt) ) then
        begin
          existe := false;
          oclassdisplayfield := ClassDisplayField.Create;
          if (oField.EditMask <> '') then
          begin
            oclassdisplayfield.Edit := oField.EditMask;
            existe := true;
          end;
          if (oField.DataType = ftBCD) then
          begin
            oclassdisplayfield.Display := (oField as TBCDField).DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftDate) then
          begin
            oclassdisplayfield.Display := (oField as TDateField).DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftInteger) then
          begin
            oclassdisplayfield.Display := (oField as TIntegerField)
              .DisplayFormat;
            existe := true;
          end
          else if (oField.DataType = ftLargeInt) then
          begin
            oclassdisplayfield.Display := (oField as TLargeIntField)
              .DisplayFormat;
            existe := true;
          end;

          if existe then
            ListFieldsDisplay.AddObject(ListFields[i], oclassdisplayfield);
        end;
      end;

    if adodataset.Active then
      adodataset.Active := false;

    adodataset := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);

    if ListFieldsNotify.Count > 0 then
      for i := 0 to ListFieldsNotify.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFieldsNotify[i]);
        if (oField = nil) then
          continue;
        begin
          oclassfieldnotify := (ListFieldsNotify.Objects[i])
            as ClassNotifyField;
          if (oclassfieldnotify <> nil) then
          begin
            if Assigned(oclassfieldnotify.onchange) then
              oField.onchange := oclassfieldnotify.onchange;
            if Assigned(oclassfieldnotify.onValidate) then
              oField.onValidate := oclassfieldnotify.onValidate;
            if Assigned(oclassfieldnotify.ongetText) then
              oField.ongetText := oclassfieldnotify.ongetText;
            if Assigned(oclassfieldnotify.onsetText) then
              oField.onsetText := oclassfieldnotify.onsetText;

          end;
        end;
      end;

    if (ListFieldsDisplay.Count > 0) then
    begin
      for i := 0 to ListFieldsDisplay.Count - 1 do
      begin
        oField := adodataset.Fields.FindField(ListFieldsDisplay[i]);

        if (oField <> nil) then
        begin

          oclassdisplayfield := ListFieldsDisplay.Objects[i]
            as ClassDisplayField;
          if (oclassdisplayfield <> nil) then
          begin
            if (oField.DataType = ftBCD) then
              (oField as TBCDField).DisplayFormat := oclassdisplayfield.Display;
            if (oField.DataType = ftDate) then
              (oField as TDateField).DisplayFormat :=
                oclassdisplayfield.Display;
            if (oField.DataType = ftInteger) then
              (oField as TIntegerField).DisplayFormat :=
                oclassdisplayfield.Display;
            if (oField.DataType = ftLargeInt) then
              (oField as TLargeIntField).DisplayFormat :=
                oclassdisplayfield.Display;
            oField.EditMask := oclassdisplayfield.Edit;
          end;
        end;
      end;
    end;

  except
    ShowMessage('Pesquisa Invalida:');
    raise;
  end;
  result := adodataset;
end;

function Devolve_SP_MULTI(oJson: TJsonArray; AdoDataSets: TList): TList;
var
  // ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  ArrayJsons, arrayjson: TJsonArray;
  i, z: integer;

  ListFields: TStrings;
  oField: TField;
  ListFieldsNotify, ListFieldsDisplay: TStrings;
  oclassfieldnotify: ClassNotifyField;
  oclassdisplayfield: ClassDisplayField;
  existe: Boolean;
  adodataset: TAdoDataSet;
  resultadopesquisa:variant;
  ArrayJsonsList : TList;
begin
  try
    jsonclass := ClassAdoParse.Create;
    //ArrayJsons

    if (dmAdoFinan.ApiDBF = 1) then
        ArrayJsonsList := API_SP_DBF_SIMPLESMulti(oJson, true)
    else
       ArrayJsonsList := API_SP_SIMPLESMulti(oJson, true);


    if (ArrayJsonsList.Count > 0) then
    begin



    for z := 0 to AdoDataSets.Count - 1 do
    begin
      adodataset := TAdoDataSet(AdoDataSets[z]);
      if (ArrayJsonsList.Count <= z) then
          continue;
      //if (ArrayJsons.Size <= z) then
        //continue;

      //ArrayJsons =  (ArrayJsonsList[z]
      arrayjson :=     TJsonArray(ArrayJsonsList[z]);

      ListFields := TStringList.Create;
      ListFieldsNotify := TStringList.Create;
      ListFieldsDisplay := TStringList.Create;
      adodataset.Fields.GetFieldNames(ListFields);

      if ListFields.Count > 0 then
        for i := 0 to ListFields.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFields[i]);
          if (oField = nil) then
            continue;

          if Assigned(oField.onchange) or Assigned(oField.onValidate) or
            Assigned(oField.ongetText) or Assigned(oField.onsetText) then
          begin
            oclassfieldnotify := ClassNotifyField.Create;
            if Assigned(oField.onchange) then
            begin
              oclassfieldnotify.onchange := oField.onchange;
              oField.onchange := nil;
            end;
            if Assigned(oField.onValidate) then
            begin
              oclassfieldnotify.onValidate := oField.onValidate;
              oField.onValidate := nil;
            end;
            if Assigned(oField.onsetText) then
            begin
              oclassfieldnotify.onsetText := oField.onsetText;
              oField.onsetText := nil;
            end;
            if Assigned(oField.ongetText) then
            begin
              oclassfieldnotify.ongetText := oField.ongetText;
              oField.ongetText := nil;
            end;
            ListFieldsNotify.AddObject(ListFields[i], oclassfieldnotify);
          end;

          if ((oField.EditMask <> '') or (oField.DataType = ftBCD) or
            (oField.DataType = ftDate) or (oField.DataType = ftInteger) or (oField.DataType = ftLargeInt) ) then
          begin
            existe := false;
            oclassdisplayfield := ClassDisplayField.Create;
            if (oField.EditMask <> '') then
            begin
              oclassdisplayfield.Edit := oField.EditMask;
              existe := true;
            end;
            if (oField.DataType = ftBCD) then
            begin
              oclassdisplayfield.Display := (oField as TBCDField).DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftDate) then
            begin
              oclassdisplayfield.Display := (oField as TDateField)
                .DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftInteger) then
            begin
              oclassdisplayfield.Display := (oField as TIntegerField)
                .DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftLargeInt) then
            begin
              oclassdisplayfield.Display := (oField as TLargeIntField)
                .DisplayFormat;
              existe := true;
            end;

            if existe then
              ListFieldsDisplay.AddObject(ListFields[i], oclassdisplayfield);
          end;
        end;

      if adodataset.Active then
        adodataset.Active := false;

      adodataset := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);

      if ListFieldsNotify.Count > 0 then
        for i := 0 to ListFieldsNotify.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFieldsNotify[i]);
          if (oField = nil) then
            continue;
          begin
            oclassfieldnotify := (ListFieldsNotify.Objects[i])
              as ClassNotifyField;
            if (oclassfieldnotify <> nil) then
            begin
              if Assigned(oclassfieldnotify.onchange) then
                oField.onchange := oclassfieldnotify.onchange;
              if Assigned(oclassfieldnotify.onValidate) then
                oField.onValidate := oclassfieldnotify.onValidate;
              if Assigned(oclassfieldnotify.ongetText) then
                oField.ongetText := oclassfieldnotify.ongetText;
              if Assigned(oclassfieldnotify.onsetText) then
                oField.onsetText := oclassfieldnotify.onsetText;

            end;
          end;
        end;

      if (ListFieldsDisplay.Count > 0) then
      begin
        for i := 0 to ListFieldsDisplay.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFieldsDisplay[i]);

          if (oField <> nil) then
          begin

            oclassdisplayfield := ListFieldsDisplay.Objects[i]
              as ClassDisplayField;
            if (oclassdisplayfield <> nil) then
            begin
              if (oField.DataType = ftBCD) then
                (oField as TBCDField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftDate) then
                (oField as TDateField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftInteger) then
                (oField as TIntegerField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftLargeInt) then
                (oField as TLargeIntField).DisplayFormat :=
                  oclassdisplayfield.Display;
              oField.EditMask := oclassdisplayfield.Edit;
            end;
          end;
        end;
      end;

    end;
     result := AdoDataSets;
    end
    else
    begin
      result := nil;
    end;
  except
    result := nil;
    ShowMessage('Pesquisa Invalida:');
    raise;
  end;



end;

function Devolve_QUERY_MULTI(Queries: TStrings; AdoDataSets: TList): TList;
var
  // ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  ArrayJsons, arrayjson: TJsonArray;
  i, z: integer;

  ListFields: TStrings;
  oField: TField;
  ListFieldsNotify, ListFieldsDisplay: TStrings;
  oclassfieldnotify: ClassNotifyField;
  oclassdisplayfield: ClassDisplayField;
  existe: Boolean;
  adodataset: TAdoDataSet;
  tam: integer;
  diretorio:string;
begin
  try
    jsonclass := ClassAdoParse.Create;
    if (DmAdoFinan.UD_APIMODO) then
    begin
        ArrayJsons := APIAdoQuery_Multi(Queries, 0);
    end
    else
    begin
         if (DmAdoFinan.UD_MAPCLIENTE.Contains('\DADOS') = false) then
         begin
              diretorio :=  DmAdoFinan.UD_MAPCLIENTE + '\DADOS';
         end
         else
         begin
              diretorio := DmAdoFinan.UD_MAPCLIENTE;
         end;
         ArrayJsons := ApiDBFAdoMulti_Query(diretorio,queries);
    end;



    tam := ArrayJsons.Size;
    // ArrayJsons :=  TJSONArray(ArrayJsons.Get(0));
    // tam := ArrayJsons.Size;

    for z := 0 to AdoDataSets.Count - 1 do
    begin
      adodataset := TAdoDataSet(AdoDataSets[z]);
      if (ArrayJsons.Size <= z) then
        continue;
      arrayjson := TJsonArray(ArrayJsons.Get(z));
      ListFields := TStringList.Create;
      ListFieldsNotify := TStringList.Create;
      ListFieldsDisplay := TStringList.Create;

      if z = 28 then
        tam := 0;

      adodataset.Fields.GetFieldNames(ListFields);

      if ListFields.Count > 0 then
        for i := 0 to ListFields.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFields[i]);
          if (oField = nil) then
            continue;

          if Assigned(oField.onchange) or Assigned(oField.onValidate) or
            Assigned(oField.ongetText) or Assigned(oField.onsetText) then
          begin
            oclassfieldnotify := ClassNotifyField.Create;
            if Assigned(oField.onchange) then
            begin
              oclassfieldnotify.onchange := oField.onchange;
              oField.onchange := nil;
            end;
            if Assigned(oField.onValidate) then
            begin
              oclassfieldnotify.onValidate := oField.onValidate;
              oField.onValidate := nil;
            end;
            if Assigned(oField.onsetText) then
            begin
              oclassfieldnotify.onsetText := oField.onsetText;
              oField.onsetText := nil;
            end;
            if Assigned(oField.ongetText) then
            begin
              oclassfieldnotify.ongetText := oField.ongetText;
              oField.ongetText := nil;
            end;
            ListFieldsNotify.AddObject(ListFields[i], oclassfieldnotify);
          end;

          if ((oField.EditMask <> '') or (oField.DataType = ftBCD) or
            (oField.DataType = ftDate) or (oField.DataType = ftInteger) or (oField.DataType = ftLargeInt) ) then
          begin
            existe := false;
            oclassdisplayfield := ClassDisplayField.Create;
            if (oField.EditMask <> '') then
            begin
              oclassdisplayfield.Edit := oField.EditMask;
              existe := true;
            end;
            if (oField.DataType = ftBCD) then
            begin
              oclassdisplayfield.Display := (oField as TBCDField).DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftDate) then
            begin
              oclassdisplayfield.Display := (oField as TDateField)
                .DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftInteger) then
            begin
              oclassdisplayfield.Display := (oField as TIntegerField)
                .DisplayFormat;
              existe := true;
            end
            else if (oField.DataType = ftLargeInt) then
            begin
              oclassdisplayfield.Display := (oField as TLargeIntField)
                .DisplayFormat;
              existe := true;
            end;

            if existe then
              ListFieldsDisplay.AddObject(ListFields[i], oclassdisplayfield);
          end;
        end;

      if adodataset.Active then
        adodataset.Active := false;

      adodataset := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);

      if ListFieldsNotify.Count > 0 then
        for i := 0 to ListFieldsNotify.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFieldsNotify[i]);
          if (oField = nil) then
            continue;
          begin
            oclassfieldnotify := (ListFieldsNotify.Objects[i])
              as ClassNotifyField;
            if (oclassfieldnotify <> nil) then
            begin
              if Assigned(oclassfieldnotify.onchange) then
                oField.onchange := oclassfieldnotify.onchange;
              if Assigned(oclassfieldnotify.onValidate) then
                oField.onValidate := oclassfieldnotify.onValidate;
              if Assigned(oclassfieldnotify.ongetText) then
                oField.ongetText := oclassfieldnotify.ongetText;
              if Assigned(oclassfieldnotify.onsetText) then
                oField.onsetText := oclassfieldnotify.onsetText;

            end;
          end;
        end;

      if (ListFieldsDisplay.Count > 0) then
      begin
        for i := 0 to ListFieldsDisplay.Count - 1 do
        begin
          oField := adodataset.Fields.FindField(ListFieldsDisplay[i]);

          if (oField <> nil) then
          begin

            oclassdisplayfield := ListFieldsDisplay.Objects[i]
              as ClassDisplayField;
            if (oclassdisplayfield <> nil) then
            begin
              if (oField.DataType = ftBCD) then
                (oField as TBCDField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftDate) then
                (oField as TDateField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftInteger) then
                (oField as TIntegerField).DisplayFormat :=
                  oclassdisplayfield.Display;
              if (oField.DataType = ftLargeInt) then
                (oField as TLargeIntField).DisplayFormat :=
                  oclassdisplayfield.Display;

              oField.EditMask := oclassdisplayfield.Edit;
            end;
          end;
        end;
      end;
      AdoDataSets[z] := adodataset;
    end;
  except
    ShowMessage('Pesquisa Invalida:');
    raise;
  end;

  result := AdoDataSets;

end;

function PegAtividadeCLTPONTO(Args: TDBXCallback; inicio, fim: Tdate;
  diretorio: string; IncluiDemitidos: Boolean; Organiza: Boolean): TAdoDataSet;
var
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJsonArray;
  i: integer;
  arrayfields: TJsonObject;
begin

  // RECOMPOR PARA SQL SERVER
  if DmAdoFinan.UD_APIMODO then
    exit;

  {
    TProgressBarCallback.Create(UpdateProc)
  }

  try
    if (not DmAdoFinan.SqlConnection1.Connected) then
      DmAdoFinan.SqlConnection1.Connected := true;
    ClassTeste := TServerMethods1Client.Create
      (DmAdoFinan.SqlConnection1.DBXConnection);
    jsonclass := ClassAdoParse.Create;
    arrayjson := ClassTeste.AtividadeCLTPONTO(Args, inicio, fim,
      DmAdoFinan.UD_SERVER + diretorio, IncluiDemitidos, Organiza);

    if (arrayjson.Count > 0) and (arrayjson.Get(0).Value = 'Abortado') then
    begin
      result := nil;
      exit;

    end
    else
    begin
      result := TAdoDataSet.Create(nil);

      result := jsonclass.JSontoAdoDataSet(result, arrayjson);
    end;

  except
    ShowMessage('Erro ao Pesquisar Atividade Ponto');
    raise;
  end;
end;

function GenericoPesquisaCampo(str, path: string): TJsonArray;
var
  ClassTeste: TServerMethods1Client;
  retornoJson, arrayfields, fieldvalues, arrayrecords: TJsonArray;
  i, j: integer;
begin
  try
    if DmAdoFinan.UD_APIMODO then
    begin
      result := API_SingleLineValues(str, 1);
    end
    else
    begin
      if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      ClassTeste := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);
      result := ClassTeste.PesquisaNomes(DmAdoFinan.UD_SERVER + path, str, '');
    end;
  except
    raise;
  end;

end;

function ListaTabelas(path: string): TStrings;
var
  ClassTeste: TServerMethods1Client;
  oarray: TJsonArray;
  i: integer;
  str : string;
begin
  result := TStringList.Create;
  if DmAdoFinan.UD_APIMODO then
  begin

    str := 'SELECT TABLE_NAME FROM MLIBANIODADOS.INFORMATION_SCHEMA.TABLES WHERE '+
          ' TABLE_TYPE = ' + '''BASE TABLE''';
    oarray := API_SingleLineValues(str, 1);
    for i := 0 to oarray.Size - 1 do
        result.Add(oarray.Get(i).Value);

  end
  else
  begin

    try

      if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      ClassTeste := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);
      oarray := ClassTeste.ListaTabelasExistentes(DmAdoFinan.UD_SERVER + path);

      for i := 0 to oarray.Size - 1 do
      begin
        result.Add(oarray.Get(i).Value);
      end;

      // //PesquisaNomes(, str, '');
    except
      raise;
    end;

  end;
end;

function GenericoAdoEdite(str, path: string): Boolean;
var
  serverclass: TServerMethods1Client;
  oarray: TJsonArray;
  retorno: string;
begin
  result := true;
  try

    if (DmAdoFinan.UD_APIMODO) then
    begin

      try

        retorno := PostApi(str, 0);
        // retorno := APIAdoQuery(str,0);
        if (retorno = '0') then
        begin
          result := false;
          ShowMessage('GenericoAdoEdite Falhou :' + str);
        end;
      except
        result := false;
        ShowMessage('GenericoAdoEdite Falhou :' + str);
      end;
    end
    else
    begin
      if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      serverclass := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);
      // try
      oarray := serverclass.AdoEdite(DmAdoFinan.UD_SERVER + path, str);
      if oarray.Get(0).Value = '-1' then
      begin
        ShowMessage('Msg Serviço: Problemas na Edição da tabela:' + str);
        result := false;
      end;
    end;

  except
    result := false;
    raise;
  end;

end;


function DBFLOCAL_GenericoAdoEditeDiversos(str: TJsonArray; path: string): Boolean;
var
  serverclass: TServerMethods1Client;
  oarray: TJsonArray;
  i: integer;
  querygeral, pontovirgula: string;
  len: integer;
  retorno: string;
begin
  result := true;
  try
    begin

    {  if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      serverclass := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);}
      // try
      oarray := AdoEditeArray(path, str);
      if oarray.Get(0).Value = '-1' then
      begin
        ShowMessage('Problemas na Diversos Registros :' + str.Get(0).Value);
        result := false;
      end;

    end;
  except
    result := false;
    raise;
  end;

end;




function GenericoAdoEditeDiversos(str: TJsonArray; path: string): Boolean;
var
  serverclass: TServerMethods1Client;
  oarray: TJsonArray;
  i: integer;
  querygeral, pontovirgula: string;
  len: integer;
  retorno: string;
begin
  result := true;
  try
    if (DmAdoFinan.UD_APIMODO) then
    begin
      try
        result := false;
        querygeral := '';
        if (str.Get(0).Value <> '0') then
        begin

          for i := 0 to str.Size - 1 do
          begin
            pontovirgula := str.Get(i).Value;
            pontovirgula := trim(pontovirgula);
            len := pontovirgula.Length;
            if (pontovirgula.Substring(len - 1, 1) <> ';') then
              pontovirgula := pontovirgula + ';';
            querygeral := querygeral + pontovirgula;

          end;
        end;
        result := true;

        if (querygeral <> '') then
          retorno := PostApi(querygeral, 0);
        if (retorno = '0') then
        begin
          result := false;
          ShowMessage('GenericoAdoEditeDiversos Falhou :' + querygeral);
        end;

      except
        result := false;
        ShowMessage('GenericoAdoEditeDiversos Falhou :' + querygeral);
      end;
    end
    else
    begin

      if (not DmAdoFinan.SqlConnection1.Connected) then
        DmAdoFinan.SqlConnection1.Connected := true;
      serverclass := TServerMethods1Client.Create
        (DmAdoFinan.SqlConnection1.DBXConnection);
      // try
      oarray := serverclass.AdoEditeArray(DmAdoFinan.UD_SERVER + path, str);
      if oarray.Get(0).Value = '-1' then
      begin
        ShowMessage('Problemas na Diversos Registros :' + str.Get(0).Value);
        result := false;
      end;

    end;
  except
    result := false;
    raise;
  end;

end;

function TestePathnoServidor(path: string): Boolean;
var
  serverclass: TServerMethods1Client;
  oarray: TJsonArray;
begin
  result := true;
  try
    if (not DmAdoFinan.SqlConnection1.Connected) then
      DmAdoFinan.SqlConnection1.Connected := true;
    serverclass := TServerMethods1Client.Create
      (DmAdoFinan.SqlConnection1.DBXConnection);
    // try
    oarray := serverclass.DiretorioExiste(path);
    if uppercase(oarray.Get(0).Value) = 'FALSE' then
    begin
      // ShowMessage('Diretorio não Encontrado no Servidor:'+path);
      result := false;
    end;

  except
    result := false;
    raise;
  end;
end;

function RetornaFiltroAdo(tfiltro: string; adodataset: TAdoDataSet): _recordset;
begin
  adodataset.Filtered := false;
  adodataset.Filter := tfiltro;
  adodataset.Filtered := true;
  result := CloneRecordset(adodataset.Recordset);
  adodataset.Filter := '';
  adodataset.Filtered := false;

end;

function CloneRecordset(const Data: _recordset): _recordset;
var
  newRec: _recordset;
  stm: Stream;
begin
  newRec := CoRecordset.Create as _recordset;
  stm := CoStream.Create;
  Data.Save(stm, adPersistADTG);
  newRec.Open(stm, EmptyParam, CursorTypeEnum(adOpenUnspecified),
    LockTypeEnum(adLockUnspecified), 0);
  result := newRec;
end;

function NovoCloneRecordSet(otableOrigem, oTableDestino: TAdoDataSet)
  : TAdoDataSet;
var
  i: integer;
  obeforeinsert: TDataSetNotifyEvent;
  oafterinsert: TDataSetNotifyEvent;
  obeforeedit: TDataSetNotifyEvent;
  oafteredit: TDataSetNotifyEvent;
  obeforepost: TDataSetNotifyEvent;
  oafterpost: TDataSetNotifyEvent;
  obeforedelete: TDataSetNotifyEvent;
  oafterdelete: TDataSetNotifyEvent;
  oonnewrecord: TDataSetNotifyEvent;
  obeforescroll: TDataSetNotifyEvent;
  oafterscroll: TDataSetNotifyEvent;
  ooncalcFields: TDataSetNotifyEvent;

  ListFields: TStrings;
  oField: TField;
  ListFieldsNotify, ListFieldsDisplay: TStrings;
  oclassfieldnotify: ClassNotifyField;
  oclassdisplayfield: ClassDisplayField;
  existe: Boolean;

begin

  ListFields := TStringList.Create;
  ListFieldsNotify := TStringList.Create;
  ListFieldsDisplay := TStringList.Create;
  oTableDestino.Fields.GetFieldNames(ListFields);

  if ListFields.Count > 0 then
    for i := 0 to ListFields.Count - 1 do
    begin
      oField := oTableDestino.Fields.FindField(ListFields[i]);
      if (oField = nil) then
        continue;

      if Assigned(oField.onchange) or Assigned(oField.onValidate) or
        Assigned(oField.ongetText) or Assigned(oField.onsetText) then
      begin
        oclassfieldnotify := ClassNotifyField.Create;
        if Assigned(oField.onchange) then
        begin
          oclassfieldnotify.onchange := oField.onchange;
          oField.onchange := nil;
        end;
        if Assigned(oField.onValidate) then
        begin
          oclassfieldnotify.onValidate := oField.onValidate;
          oField.onValidate := nil;
        end;
        if Assigned(oField.onsetText) then
        begin
          oclassfieldnotify.onsetText := oField.onsetText;
          oField.onsetText := nil;
        end;
        if Assigned(oField.ongetText) then
        begin
          oclassfieldnotify.ongetText := oField.ongetText;
          oField.ongetText := nil;
        end;
        ListFieldsNotify.AddObject(ListFields[i], oclassfieldnotify);
      end;

      if ((oField.EditMask <> '') or (oField.DataType = ftBCD) or
        (oField.DataType = ftDate) or (oField.DataType = ftInteger)
        or (oField.DataType = ftLargeInt) ) then
      begin
        existe := false;
        oclassdisplayfield := ClassDisplayField.Create;
        if (oField.EditMask <> '') then
        begin
          oclassdisplayfield.Edit := oField.EditMask;
          existe := true;
        end;
        if (oField.DataType = ftBCD) then
        begin
          oclassdisplayfield.Display := (oField as TBCDField).DisplayFormat;
          existe := true;
        end
        else if (oField.DataType = ftDate) then
        begin
          oclassdisplayfield.Display := (oField as TDateField).DisplayFormat;
          existe := true;
        end
        else if (oField.DataType = ftInteger) then
        begin
          oclassdisplayfield.Display := (oField as TIntegerField).DisplayFormat;
          existe := true;
        end
        else if (oField.DataType = ftLargeInt) then
        begin
          oclassdisplayfield.Display := (oField as TLargeIntField).DisplayFormat;
          existe := true;
        end;
        if existe then
          ListFieldsDisplay.AddObject(ListFields[i], oclassdisplayfield);
      end;
    end;

  with oTableDestino do
  begin
    obeforeinsert := beforeinsert;
    oafterinsert := afterinsert;
    obeforeedit := beforeedit;
    oafteredit := afteredit;
    obeforepost := beforepost;
    oafterpost := afterpost;
    obeforedelete := beforedelete;
    oafterdelete := afterdelete;
    oonnewrecord := onnewrecord;
    obeforescroll := beforescroll;
    oafterscroll := afterscroll;
    ooncalcFields := oncalcFields;
  end;
  with oTableDestino do
  begin
    beforeinsert := nil;
    afterinsert := nil;
    beforeedit := nil;
    afteredit := nil;
    beforepost := nil;
    afterpost := nil;
    beforedelete := nil;
    afterdelete := nil;
    onnewrecord := nil;
    beforescroll := nil;
    afterscroll := nil;
    oncalcFields := nil;
  end;
  oTableDestino.Recordset := nil;
  oTableDestino.FieldDefs.Clear;
  oTableDestino.Fields.Clear;
  for i := 0 to otableOrigem.FieldDefs.Count - 1 do
  begin
    oTableDestino.FieldDefs.Add(otableOrigem.FieldDefs[i].Name,
      otableOrigem.FieldDefs[i].DataType, otableOrigem.FieldDefs[i].Size);
  end;
  oTableDestino.CreateDataSet;
  otableOrigem.First;
  while not otableOrigem.EOF do
  begin
    try
      oTableDestino.Insert;
      for i := 0 to otableOrigem.FieldCount - 1 do
      begin
        if (otableOrigem.Fields[i].FieldKind = fkdata) then
          oTableDestino.FieldByName(otableOrigem.Fields[i].DisplayName).Value :=
            otableOrigem.Fields[i].Value;
      end;
      oTableDestino.Post;
    except
      ShowMessage('Erro Linha 9280 frelcltprod');
    end;
    otableOrigem.next;
  end;
  otableOrigem.First;
  with oTableDestino do
  begin
    beforeinsert := obeforeinsert;
    afterinsert := oafterinsert;
    beforeedit := obeforeedit;
    afteredit := oafteredit;
    beforepost := obeforepost;
    afterpost := oafterpost;
    beforedelete := obeforedelete;
    afterdelete := oafterdelete;
    onnewrecord := oonnewrecord;
    obeforescroll := obeforescroll;
    afterscroll := oafterscroll;
    oncalcFields := ooncalcFields;
  end;

  if ListFieldsNotify.Count > 0 then
    for i := 0 to ListFieldsNotify.Count - 1 do
    begin
      oField := oTableDestino.Fields.FindField(ListFieldsNotify[i]);
      if (oField = nil) then
        continue;
      begin
        oclassfieldnotify := (ListFieldsNotify.Objects[i]) as ClassNotifyField;
        if (oclassfieldnotify <> nil) then
        begin
          if Assigned(oclassfieldnotify.onchange) then
            oField.onchange := oclassfieldnotify.onchange;
          if Assigned(oclassfieldnotify.onValidate) then
            oField.onValidate := oclassfieldnotify.onValidate;
          if Assigned(oclassfieldnotify.ongetText) then
            oField.ongetText := oclassfieldnotify.ongetText;
          if Assigned(oclassfieldnotify.onsetText) then
            oField.onsetText := oclassfieldnotify.onsetText;

        end;
      end;
    end;

  if (ListFieldsDisplay.Count > 0) then
  begin
    for i := 0 to ListFieldsDisplay.Count - 1 do
    begin
      oField := oTableDestino.Fields.FindField(ListFieldsDisplay[i]);

      if (oField <> nil) then
      begin

        oclassdisplayfield := ListFieldsDisplay.Objects[i] as ClassDisplayField;
        if (oclassdisplayfield <> nil) then
        begin
          if (oField.DataType = ftBCD) then
            (oField as TBCDField).DisplayFormat := oclassdisplayfield.Display;
          if (oField.DataType = ftDate) then
            (oField as TDateField).DisplayFormat := oclassdisplayfield.Display;
          if (oField.DataType = ftInteger) then
            (oField as TIntegerField).DisplayFormat :=
              oclassdisplayfield.Display;
           if (oField.DataType = ftLargeInt) then
            (oField as TLargeIntField).DisplayFormat :=
              oclassdisplayfield.Display;

          oField.EditMask := oclassdisplayfield.Edit;
        end;
      end;
    end;
  end;

  oTableDestino.First;
  result := oTableDestino;
end;

function PackAdoTabela(nometabela: string): Boolean;
var
  i: integer;
  str, caminho, diretorio: string;
  AdoCommand: TAdoCommand;
begin
  caminho := DmAdoFinan.UD_MAPCLIENTE + '\' + 'DADOS';
  diretorio := caminho;
  if Copy(uppercase(nometabela), Length(nometabela) - 3) <> '.DBF' then
    nometabela := nometabela + '.DBF';
  if FileExists(diretorio + '\' + nometabela) then
  begin
    ShowMessage('Não existe esta tabela neste diretorio ' + diretorio + '\' +
      nometabela);
    result := false;
    exit;
  end;

  result := true;
  AdoCommand := TAdoCommand.Create(nil);

  if Copy(diretorio, Length(diretorio), 1) <> '\' then
    diretorio := diretorio + '\';

  str := 'execscript([SET EXCLUSIVE ON]+CHR(13)+CHR(10)+' + ' [USE ' +
    nometabela + ']+CHR(13)+CHR(10)+' + ' [PACK ' + nometabela +
    ']+CHR(13)+CHR(10)+' + ' [SET EXCLUSIVE OFF]+CHR(13)+CHR(10)+' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' + caminho +
    ';' + 'Exclusive=Yes;';
  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;

    except
      result := false;
    end;
  finally

    AdoCommand.Destroy;
  end;

end;

end.
