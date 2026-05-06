unit ServerMethodsUnit1;

interface

uses System.SysUtils, System.Classes, Datasnap.DSServer, Datasnap.DSAuth,
  Data.DB, Data.SqlExpr, Data.DBXDataSnap, IndyPeerImpl,Datasnap.DSProviderDataModuleAdapter,
  Data.DBXCommon, Data.Win.ADODB, Winapi.ADOInt, System.JSON,System.IOUtils,fServidor_Ponto_Thread,
  DBXJSON;
// atencao: o pacote Embarcadero.DBexpress DataSnap Native tem que estar necessariamente no IDE
// senão o TserverMethod dá erro (2m junho de 2016
type
  TServerMethods1 = class(TDSServerModule)
    ADOConnection1: TADOConnection;
    ADODataSet1: TADODataSet;
    private
      { Private declarations }
    public
      { Public declarations }
      // metodos genericos
      function AdoQuery(diretorio: String; strselect: string;
        indexname: String = ''): TJSONArray;
      function MaxIds(diretorio: String; strselect: string;
        indexname: String = ''): TJSONArray;
      function PesquisaNomes(diretorio: String; strselect: string;
        indexname: String = ''): TJSONArray;

      function AdoEdite(diretorio: String; strselect: string): TJSONArray;
      function AdoEditeArray(diretorio: String; strselect: TJSONArray)
        : TJSONArray;

      function DiretorioExiste(diretorio: String): TJSONArray;

      function AtualizeEstoquePeriodo(tdata1, tdata2: TDateTime;
        diretorio: string;index:integer = 0): TJSONArray;
      function AtualizeEstoqueItem(tcod:string;tdata1, tdata2: TDateTime;
        diretorio: string;index:integer = 0): TJSONArray;



      function AtualizeFolhaTrabalho(tdata1, tdata2, tdatadigitada: TDateTime;
        diretorio, tipo: string;NaoGrave:Boolean = false): TJSONArray;

      function AtualizeFolhaTrabalhoSelecao(tdata1, tdata2, tdatadigitada: TDateTime;
        diretorio, tipo: string;oArray: TJSONArray;NaoGrave:Boolean = false): TJSONArray;

      function AdoMySqlQuery(database, user, password: String;
        strselect: string): TJSONArray;
      function AdoMySqlEdite(database, user, password: String;
        strselect: string): TJSONArray;

      function DevolveParametros(diretorio: String; strselect: string;
        indexname: String = ''):TJSONArray;

      function ListaTabelasExistentes(diretorio:string):TJSONARRAY;


      function AtividadeCLTPONTO(Args: TDBXCallback;tdata1, tdata2: TDateTime;
        diretorio:string;IncluiDemitidos:Boolean;Organize:Boolean): TJSONArray;




  end;

implementation

{$R *.dfm}

uses System.StrUtils, AdoParsePt, estoque_atualiza, funcoes_trab_servidor,
  funcoes_uti_servidor;

function TServerMethods1.AdoEdite(diretorio, strselect: string): TJSONArray;
var
  AdoCommand: TAdoCommand;
begin
  result := TJSONArray.Create;
  result.Add('0');

  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  AdoCommand.CommandText := strselect;
  try
    try
      AdoCommand.Execute;
    except
      result := TJSONArray.Create;
      result.Add('-1');

    end;
  finally
    AdoCommand.Destroy;
  end;

end;

function TServerMethods1.AdoEditeArray(diretorio: String; strselect: TJSONArray)
  : TJSONArray;
var
  AdoCommand: TAdoCommand;
  I: INTEGER;
  strExecScript: string;
begin

  result := TJSONArray.Create;
  result.Add('0');

  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  if (strselect.Get(0).Value <> '0') then
    begin // normall
      try
        try
          for I := 0 to strselect.Size - 1 do
            Begin
              AdoCommand.CommandText := strselect.Get(I).Value;
              AdoCommand.Execute;
            End;
        except
          // result.Value := '-1';
          result := TJSONArray.Create;
          result.Add('-1');

        end;
      finally
        AdoCommand.Destroy;
      end;
    end
  else
    begin // com execscript
      {
        if (strExecScript = '') then
        strExecScript := strExecScript + '[' + str + ']'
        else
        strExecScript := strExecScript + '+[' + str + ']';
        if not eof then
        strExecScript := strExecScript + '+CHR(13)';
        end;
        strExecScript := 'execscript(' + strExecScript + ')';

      }
      try
        try
          strExecScript := '';
          for I := 1 to strselect.Size - 1 do
            Begin
              if (strExecScript = '') then
                strExecScript := strExecScript + '[' + strselect.Get(I).Value + ']'
              else
                strExecScript := strExecScript + '+[' + strselect.Get(I).Value + ']';
              if I < strselect.Size - 2 then
                strExecScript := strExecScript + '+CHR(13)';
            end;
          strExecScript := 'execscript(' + strExecScript + ')';


        AdoCommand.CommandText := strExecScript;
        AdoCommand.Execute;
      except
        // result.Value := '-1';
        result := TJSONArray.Create;
        result.Add('-1');

      end;
    finally
      AdoCommand.Destroy;
    end;

end;

end;

function TServerMethods1.AdoMySqlEdite(database, user, password,
  strselect: string): TJSONArray;
var
  AdoCommand: TAdoCommand;
  ConnStr: string;
begin
  result := TJSONArray.Create;
  result.Add('0');

  ConnStr := 'Driver={MySQL ODBC 5.2 ANSI Driver};Server=localhost;Database=' +
    database + ';User=' + user + ';Password=' + password + ';Option=3;';
  AdoCommand := TAdoCommand.Create(self);
  AdoCommand.ConnectionString := ConnStr;
  AdoCommand.CommandText := strselect;
  try
    try
      AdoCommand.Execute;
    except
      result := TJSONArray.Create;
      result.Add('0');
    end;
  finally
    AdoCommand.Destroy;
  end;

end;

function TServerMethods1.AdoMySqlQuery(database, user, password,
  strselect: string): TJSONArray;
var
  ADODataSet1: TADODataSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;

begin

  ConnStr := 'Driver={MySQL ODBC 5.2 ANSI Driver};Server=localhost;Database=' +
    database + ';User=' + user + ';Password=' + password + ';Option=3;';
  // ConnStr := 'Provider=MSDASQL.1;Persist Security Info=False;Data Source ='+datasource+';';
  ADODataSet1 := TADODataSet.Create(self); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  ADODataSet1.Active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.Active := false;
  // AdoConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;

function TServerMethods1.AdoQuery(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;
var
  ADODataSet1: TADODataSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;
begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADODataSet1 := TADODataSet.Create(self); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  if (indexname <> '') then
    ADODataSet1.indexname := indexname;
  ADODataSet1.Active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.Active := false;
  ADOConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;

function TServerMethods1.AtividadeCLTPONTO(Args: TDBXCallback;tdata1, tdata2: TDateTime;
  diretorio: string; IncluiDemitidos: Boolean;Organize:Boolean): TJSONArray;
var
oPesqPServer:TPesquisaPonto_Server;
adoOrganizado : TadoDAtaSet;
 ojson: ClassAdoParse;
ClientInstruction :TJSONObject;
begin
   result := TJSonArray.Create;
   result.AddElement(TJSONString.Create('Abortado'));

   oPesqPServer := TPesquisaPonto_Server.Create(nil);
   oPesqPServer.diretorio := diretorio;
   oPesqPServer.IncluiDemitidos := IncluiDemitidos;
   oPesqPServer.DoAbort := false;
   oPesqPServer.FArgs := Args;
   oPesqPServer.FHoraInicio := Now;

   ClientInstruction := Args.Execute(TJSONString.Create(Datetimetostr(Now)+':'+'Iniciei')) as TJSONObject;
   if ClientInstruction.Get(0).JsonString.Value = 'Abort' then
   begin
      if ClientInstruction.Get(0).JsonValue.ToString = 'true' then
      begin
         oPesqPServer.DoAbort := True;
        FreeAndNil(ClientInstruction);
        exit;
      end;
    end
    else FreeAndNil(ClientInstruction);



  if Organize then
  begin
     try
     oPesqPServer.ChameTodosProcedimentos(tdata1, tdata2);
     except
      //ShowMessage('HHHH');
     end;
     adoOrganizado := oPesqPServer.AdoOrganizado;
  end
  else
  begin
     AdoOrganizado := oPesqPServer.SalariosAtividade_TThread(tdata1, tdata2);
  end;

  if (adoOrganizado <> nil) then
  begin
     ojson := ClassAdoParse.Create;
     result := ojson.AdoDataSettoJson(adoOrganizado)
  end
  else
  begin
    result := TJSonArray.Create;
   result.AddElement(TJSONString.Create('Abortado'));

  end;
 // AdoOrganizado.Destroy;
 // oPesqPServer.Destroy;
end;

function TServerMethods1.AtualizeEstoqueItem(tcod: string; tdata1,
  tdata2: TDateTime; diretorio: string;index:integer): TJSONArray;
var
  oestoqueatual: TAtualizaEstoqueServer;
begin
  result := TJSONArray.Create;
  oestoqueatual := TAtualizaEstoqueServer.Create(self);
  try
    result := oestoqueAtual.Jato_AtualizePeriodo(tdata1, tdata2,
      diretorio, index,tcod)
    //oestoqueatual.Jato_AtualizeItem(tcod,tdata1, tdata2, diretorio);
  finally
    oestoqueatual.Destroy;
  end;


end;

function TServerMethods1.AtualizeEstoquePeriodo(tdata1, tdata2: TDateTime;
  diretorio: string;index:integer): TJSONArray;
var
  oestoqueatual: TAtualizaEstoqueServer;
begin
  result := TJSONArray.Create;
  oestoqueatual := TAtualizaEstoqueServer.Create(self);
  try
    result := oestoqueatual.Jato_AtualizePeriodo(tdata1, tdata2, diretorio,index);
  finally
    oestoqueatual.Destroy;
  end;


end;

{function TServerMethods1.AtualizeEstoqueServer(tdata1, tdata2: TDateTime;
  diretorio: string): TJSONArray;
var
  oestoqueatual: TAtualizaEstoqueServer;
begin
  result := TJSONArray.Create;
  oestoqueatual := TAtualizaEstoqueServer.Create(self);
  try
    result := oestoqueatual.Jato_(tdata1, tdata2, diretorio);
  finally
    oestoqueatual.Destroy;
  end;

end;}

function TServerMethods1.AtualizeFolhaTrabalho(tdata1, tdata2,
  tdatadigitada: TDateTime; diretorio, tipo: string;NaoGrave:Boolean): TJSONArray;
var
  ofolhaatual: TAtualizaFolha;
  ListaCodigo: TStrings;
  // arraycodigos : TJsonArray;
  // otimer :TTimer;
  I: INTEGER;
  oPonto: TObjPonto;
  str: string;
  oformat: TFormatSettings;
begin

  // oformat :=TFormatSettings.Create;
  // oformat.
  result := TJSONArray.Create;

  ofolhaatual := TAtualizaFolha.Create(self);
  try
    ofolhaatual.inicio := tdata1;
    ofolhaatual.fim := tdata2;
    ofolhaatual.NaoGrave := NaoGrave;
    ofolhaatual.DataDigitada := tdatadigitada;
    ofolhaatual.tipo := tipo;
    ofolhaatual.diretoriobase := diretorio;
    result := ofolhaatual.Gera_Arquivo(tdata2);
  finally
    ofolhaatual.Destroy;
  end;



end;

function TServerMethods1.AtualizeFolhaTrabalhoSelecao(tdata1, tdata2,
  tdatadigitada: TDateTime; diretorio, tipo: string;
  oArray: TJSONArray;NaoGrave:Boolean): TJSONArray;
var
  ofolhaatual: TAtualizaFolha;
  i : integer;
  ojson : ClassAdoParse;
begin

  result := TJSONArray.Create;

  ofolhaatual := TAtualizaFolha.Create(self);

  for I := 0 to oArray.Size - 1 do
  begin
      ofolhaatual.ListaSelecao.Add(oArray.Get(i).Value);
  end;
  try
    ofolhaatual.inicio := tdata1;
    ofolhaatual.fim := tdata2;
    ofolhaatual.DataDigitada := tdatadigitada;
    ofolhaatual.tipo := tipo;
    ofolhaatual.NaoGrave := NaoGrave;
    ofolhaatual.diretoriobase := diretorio;
    result := ofolhaatual.Gera_Arquivo(tdata2);
    ojson := ClassAdoParse.Create;
    result := ojson.AdoDataSettoJson(ofolhaatual.adocltfolhageral);
  finally
    ofolhaatual.Destroy;
  end;


end;

function TServerMethods1.DevolveParametros(diretorio, strselect,
  indexname: String): TJSONArray;
begin
result := TJSONArray.Create;
result.Add(diretorio);
result.Add(strselect);
result.Add(indexname);

end;

function TServerMethods1.DiretorioExiste(diretorio: String): TJSONArray;
var
  retorno: boolean;
begin

  retorno := DirectoryExists(diretorio);
  if retorno then
    begin
      result := TJSONArray.Create;
      result.Add('True');
    end
  else
    begin
      result := TJSONArray.Create;
      result.Add('False');
    end;
end;

function TServerMethods1.ListaTabelasExistentes(diretorio: string): TJSONARRAY;
var
conn : TAdoConnection;
Lista:TStrings;
i:integer;
begin
    conn := TAdoConnection.Create(self);
     conn.ConnectionString := 'Provider=VFPOLEDB.1;'+
     'Data Source='+diretorio+';Password="";Collating Sequence=MACHINE';
    conn.LoginPrompt := false;
    conn.Connected := true;
    Lista := TStringList.Create;
    Lista.Clear;
    //conn.Open();
    conn.GetTableNames(Lista);
    //conn.Close();
    conn.Connected := false;
    conn.Destroy;
    result := TJSONArray.Create;
    for i := 0 to Lista.Count-1 do
    begin
       result.Add(UPPERCASE(Lista[i]));
    end;

end;

function TServerMethods1.MaxIds(diretorio, strselect, indexname: String)
  : TJSONArray;
var
  ConnStr: WideString;
  AdoQuery: TADOQuery;
  I: INTEGER;
begin
  result := TJSONArray.Create;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  // AdoConnection1.ConnectionString := ConnStr;
  // AdoConnection1.Connected := true;
  AdoQuery := TADOQuery.Create(self); // CoRecordSet.Create;
  AdoQuery.ConnectionString := ConnStr;
  AdoQuery.SQL.Add(strselect);
  AdoQuery.CursorLocation := clUseClient;
  if (indexname <> '') then
    AdoQuery.indexname := indexname;
  AdoQuery.Active := true;
  AdoQuery.First;
  if (not AdoQuery.eof) then
    begin
      for I := 0 to AdoQuery.Fields.Count - 1 do
        result.Add(AdoQuery.Fields[I].AsInteger);
      // adoquery.
    end;
  AdoQuery.Active := false;
  AdoQuery.Destroy;

end;

function TServerMethods1.PesquisaNomes(diretorio, strselect, indexname: String)
  : TJSONArray;
var
  ConnStr: WideString;
  AdoQuery: TADOQuery;
  I: INTEGER;
begin
  result := TJSONArray.Create;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  // AdoConnection1.ConnectionString := ConnStr;
  // AdoConnection1.Connected := true;
  AdoQuery := TADOQuery.Create(self); // CoRecordSet.Create;
  AdoQuery.ConnectionString := ConnStr;
  AdoQuery.SQL.Add(strselect);
  AdoQuery.CursorLocation := clUseClient;
  if (indexname <> '') then
    AdoQuery.indexname := indexname;
  AdoQuery.Active := true;
  AdoQuery.First;
  if (not AdoQuery.eof) then
    begin
      for I := 0 to AdoQuery.Fields.Count - 1 do
        result.Add(AdoQuery.Fields[I].AsString);
      // adoquery.
    end;
  AdoQuery.Active := false;
  AdoQuery.Destroy;

end;



end.
