unit funcoes_ClassApi;

interface

uses Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, IPPeerClient, REST.Client, REST.Types,
  RequestApi, Vcl.StdCtrls, DBXJSON, System.JSON, DB, ADODB, API_ConstruaGrave,IdURI,
  system.JSON.Readers, System.NetEncoding;

type
 DbfChangeProCompact = Class(TObject)
  public
    Caminho : string;
    Query: string;
    constructor create();

End;



function APIAdoQuery(sqlstring: string; ind: integer): TJsonArray;
function ApiDBFAdoQuery(diretorio:string;sqlstring: string): TJsonArray;
function ApiDBFAdoQuery_Simples(diretorio:string;sqlstring: string): TJsonArray;
function ListaTabelasExistentes(diretorio:string): TStrings;


function APIAdoQuery_Multi(sqlstrings: TStrings; ind: integer): TJsonArray;
function APIAdoQuery_Multi_Novo(sqlstrings: TStrings; ind: integer): TJsonArray;

function ApiDBFAdoMulti_Query(diretorio:string;sqlstrings: TStrings):TJsonArray;


function API_SP_Simples(dados: TJsonArray; multi: boolean = false;milisegundos : integer = 600000): TJsonArray;
function API_SP_Simples_Params(dados: TJsonArray; multi: boolean = false): TJsonArray;

function API_SP_SimplesMulti(dados: TJsonArray; multi: boolean): TList;
function API_SP_DBF_SimplesMulti(dados: TJsonArray; multi: boolean): TList;


function PostApi(sqlstring: string; ind: integer): string;
function PostDBFApi(sqlstring: string; ind: integer): string;



function APIGraveRegistro(DataSet: TDataSet; nometabela: string;
  ExcluaCampos: TStrings): string;

function APIDeleteRegistro(DataSet: TDataSet;
  nometabela, campoID: string): boolean;

function API_SingleLineValues(sqlstring: string; ind: integer): TJsonArray;

function replaceSqlDBO(sqlstring: string): string;
// function ANaliseDESC(sqlstring: string): string;
function Escreva(alterou, sele: string): boolean;

function ptEncode(sqlstring: string): string;
function ptEncodeDiretorio(sqlstring: string): string;

//function UrlEncode(const S: string; const InQueryString: Boolean): string;

//function ParamsEncode(const ASrc: string): string;

implementation

uses u_dmadofinan;
{ arrayjson := ClassTeste.AdoQuery(DmAdoFinan.UD_SERVER + diretorio,
  sqlstring, index);

}

function APIAdoQuery(sqlstring: string; ind: integer): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  // j : integer;
begin

  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;
    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 100000;
  sqlstring := replaceSqlDBO(sqlstring);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

  sqlstring :=  ptEncode( sqlstring);

  dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML/1?query=' + sqlstring;
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);

    arrayfields := TJsonArray(result.Get(0));
  except

    result := TJsonArray.Create;

    result.Add('Falha');
  end;

end;


function ApiDBFAdoQuery(diretorio:string;sqlstring: string): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson, oJson2: TJsonValue;
  JsonObj: TJSONObject;
  oJsonArray: TJSONArray;
  JsonStr: string;
  param :Tcollection;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  req :TJsonArray;
  // j : integer;
begin

  //servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5006';
//  sqlstring := replaceSqlDBO(sqlstring);
  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Params.Clear;
  dmadofinan.RequestApi.RESTClient1.Params.Clear;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 1000000;
  //dmadofinan.RequestApi.RESTRequest1.ClearBody;

 // dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://localhost:5006/api/SelectML/1?';

 // dmadofinan.RequestApi.RESTRequest1.Resource := '/api/SelectML/1';
 // dmadofinan.RequestApi.RESTRequest1.AddBody('caminho_query='+'{caminho": '+diretorio+', "query": '+sqlstring+' }', ctAPPLICATION_JSON);


  //ShowMessage(RESTResponse1.Content);

   sqlstring :=  ptEncode( sqlstring);
   oJsonArray := TJsonArray.Create;
   oJsonArray.Add('caminho='+diretorio+';');
   oJsonArray.Add('query='+ sqlstring+';');


    JsonStr := oJsonArray.Items[0].Value+oJsonArray.Items[1].Value;

    // Exibir ou usar o JSON
     // ou atribuir ao corpo de uma requisição, etc.

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML/1?caminho_query='+TNetEncoding.URL.Encode(JsonStr);


  //diretorio := ptEncodeDiretorio(diretorio);
 // http://localhost:5006/api/selectML/1?caminho_query={%27caminho%27:%27C:\\sistemas\\novo\\dados%27,%27query%27:%27SELECT%20*%20FROM%20MOV_APRO%27}
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);

    arrayfields := TJsonArray(result.Get(0));
  except
      result := TJsonArray.Create;
      result.Add('Falha');

  end;

end;

function ApiDBFAdoQuery_Simples(diretorio:string;sqlstring: string): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson, oJson2: TJsonValue;
  JsonObj: TJSONObject;
  oJsonArray: TJSONArray;
  JsonStr: string;
  param :Tcollection;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  req :TJsonArray;
  // j : integer;
begin

  //servidor := 'SRVDC1:5000'; // localhost
    localhost := 'localhost:5006';
//  sqlstring := replaceSqlDBO(sqlstring);
  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Params.Clear;
  dmadofinan.RequestApi.RESTClient1.Params.Clear;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 1000000;
  //dmadofinan.RequestApi.RESTRequest1.ClearBody;

 // dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://localhost:5006/api/SelectML/1?';

 // dmadofinan.RequestApi.RESTRequest1.Resource := '/api/SelectML/1';
 // dmadofinan.RequestApi.RESTRequest1.AddBody('caminho_query='+'{caminho": '+diretorio+', "query": '+sqlstring+' }', ctAPPLICATION_JSON);


  //ShowMessage(RESTResponse1.Content);


   oJsonArray := TJsonArray.Create;
   oJsonArray.Add('caminho='+diretorio+';');
   oJsonArray.Add('query='+ sqlstring+';');


    JsonStr := oJsonArray.Items[0].Value+oJsonArray.Items[1].Value;

    // Exibir ou usar o JSON
     // ou atribuir ao corpo de uma requisição, etc.

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML/Simples?caminho_query='+TNetEncoding.URL.Encode(JsonStr);


  //diretorio := ptEncodeDiretorio(diretorio);
 // http://localhost:5006/api/selectML/1?caminho_query={%27caminho%27:%27C:\\sistemas\\novo\\dados%27,%27query%27:%27SELECT%20*%20FROM%20MOV_APRO%27}
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);

    arrayfields := TJsonArray(result.Get(0));

  except
      result := TJsonArray.Create;
      result.Add('Falha');

  end;


end;

function ApiDBFAdoMulti_Query(diretorio:string;sqlstrings: TStrings): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;

  queryGeral, pontovirgula: string;
  i, len: integer;
  tam: integer;
  oJson, oJson2: TJsonValue;
  JsonObj: TJSONObject;
  oJsonArray: TJSONArray;
  JsonStr: string;
  param :Tcollection;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  req :TJsonArray;
  // j : integer;
begin

  //servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5006';
//  sqlstring := replaceSqlDBO(sqlstring);
  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Params.Clear;
  dmadofinan.RequestApi.RESTClient1.Params.Clear;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 1000000;
  //dmadofinan.RequestApi.RESTRequest1.ClearBody;

 // dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://localhost:5006/api/SelectML/1?';

 // dmadofinan.RequestApi.RESTRequest1.Resource := '/api/SelectML/1';
 // dmadofinan.RequestApi.RESTRequest1.AddBody('caminho_query='+'{caminho": '+diretorio+', "query": '+sqlstring+' }', ctAPPLICATION_JSON);


  //ShowMessage(RESTResponse1.Content);

  queryGeral := '';
  for i := 0 to sqlstrings.Count - 1 do
  begin
    pontovirgula := sqlstrings[i];

    pontovirgula := trim(pontovirgula);
    len := pontovirgula.Length;
    if (pontovirgula.Substring(len - 1, 1) <> ';') then
      pontovirgula := pontovirgula + ';';
    queryGeral := queryGeral + pontovirgula;

  end;

  querygeral :=  ptEncode( querygeral);



   oJsonArray := TJsonArray.Create;
   oJsonArray.Add('caminho='+diretorio+';');
   oJsonArray.Add('query='+ querygeral+';');


    JsonStr := oJsonArray.Items[0].Value+oJsonArray.Items[1].Value;

    // Exibir ou usar o JSON
     // ou atribuir ao corpo de uma requisição, etc.

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML?caminho_query='+TNetEncoding.URL.Encode(JsonStr);


  //diretorio := ptEncodeDiretorio(diretorio);
 // http://localhost:5006/api/selectML/1?caminho_query={%27caminho%27:%27C:\\sistemas\\novo\\dados%27,%27query%27:%27SELECT%20*%20FROM%20MOV_APRO%27}
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);

    arrayfields := TJsonArray(result.Get(0));
  except
      result := TJsonArray.Create;
      result.Add('Falha');

  end;

end;



{
 queryGeral := '';
  for i := 0 to sqlstrings.Count - 1 do
  begin
    pontovirgula := replaceSqlDBO(sqlstrings[i]);

    pontovirgula := trim(pontovirgula);
    len := pontovirgula.Length;
    if (pontovirgula.Substring(len - 1, 1) <> ';') then
      pontovirgula := pontovirgula + ';';
    queryGeral := queryGeral + pontovirgula;

  end;

  querygeral :=  ptEncode( querygeral);
 }

{

procedure TForm1.ChamarAPI;
begin
  RESTClient1.BaseURL := 'http://localhost:5000';
  RESTRequest1.Resource := 'api/Especial/JSON';
  RESTRequest1.Method := rmPOST;

  RESTRequest1.Params.Clear;
  RESTRequest1.AddBody('{ "diretorio": "C:\\Dados", "query": "SELECT * FROM CLIENTES" ', ctAPPLICATION_JSON);

  RESTRequest1.Execute;
  ShowMessage(RESTResponse1.Content);
end;
}

function ListaTabelasExistentes(diretorio:string): TStrings;
var
  SR: TSearchRec;
  Ret: Integer;

  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  servidor, localhost: string;
  lista : TJsonArray;

  // j : integer;
begin
  result := TStringList.Create;

  Ret := FindFirst(Diretorio + '\*.DBF',0,SR); // 0 é para pesquisar em arquivos e subpastas
  if Ret = 0 then
  begin

    Repeat
      result.Add(SR.Name); // Adiciona o nome do arquivo na Listbox
      Ret := FindNext(SR);
    until Ret <> 0; // Continua enquanto houver mais arquivos
  end;
  FindClose(SR);

end;
















function API_SingleLineValues(sqlstring: string; ind: integer): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;

  arrayrecords, arrayjson, arrayfields, fieldvalues: TJsonArray;
  j, i: integer;
begin
  result := TJsonArray.Create();
  arrayjson := APIAdoQuery(sqlstring, 0);
  if arrayjson.Size = 1 then
  begin

    exit;
  end;
  arrayfields := TJsonArray(arrayjson.Get(0));
  arrayrecords := TJsonArray(arrayjson.Get(1));
  for i := 0 to arrayrecords.Size - 1 do
  begin
    fieldvalues := TJsonArray(arrayrecords.Get(i));
    for j := 0 to fieldvalues.Size - 1 do
        result.Add(fieldvalues.Get(j).Value);
  end;

end;

function APIAdoQuery_Multi(sqlstrings: TStrings; ind: integer): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  queryGeral, pontovirgula: string;
  i, len: integer;
  tam: integer;
begin
  //APIAdoQuery_Multi_Novo(sqlstrings, ind);
  //exit;
  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;
  queryGeral := '';
  for i := 0 to sqlstrings.Count - 1 do
  begin
    pontovirgula := replaceSqlDBO(sqlstrings[i]);

    pontovirgula := trim(pontovirgula);
    len := pontovirgula.Length;
    if (pontovirgula.Substring(len - 1, 1) <> ';') then
      pontovirgula := pontovirgula + ';';
    queryGeral := queryGeral + pontovirgula;

  end;

  querygeral :=  ptEncode( querygeral);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

  dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML?query=' + queryGeral;
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);
  tam:= result.EstimatedByteSize;

    arrayfields := TJsonArray(result.Get(0));
    if (arrayfields.Size = 1) then
    begin
      resposta := arrayfields.Get(0).Value;
      if (UpperCase(resposta) = 'ERRO SQL') then
      begin
        result := TJsonArray.Create;
        result.Add('Falha');
      end;
    end;

  except

    result := TJsonArray.Create;

    result.Add('Falha');
  end;

end;


function APIAdoQuery_Multi_Novo(sqlstrings: TStrings; ind: integer): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonObject;
  varios: TJsonValue;
  resposta: string;
  servidor, localhost: string;
  arrayTabelas, arrayfields: TJsonArray;
  queryGeral, pontovirgula: string;
  i, len, j: integer;
  tamanho : system.Cardinal;
  //Elements: TEnumerator;
//  tabela : TTabela;
 // dados : TBancoDados;

begin

  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;
  queryGeral := '';
  for i := 0 to sqlstrings.Count - 1 do
  begin
    pontovirgula := replaceSqlDBO(sqlstrings[i]);

    pontovirgula := trim(pontovirgula);
    len := pontovirgula.Length;
    if (pontovirgula.Substring(len - 1, 1) <> ';') then
      pontovirgula := pontovirgula + ';';
    queryGeral := queryGeral + pontovirgula;

  end;

  querygeral :=  ptEncode( querygeral);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;
  dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
    '/api/SelectML?query=' + queryGeral;
  try
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;

   // tamanho := dmadofinan.RequestApi.RESTResponse1.ContentLength;
    // oJson :=    TJSonObject.ParseJSONValue(dmadofinan.RequestApi.RESTResponse1.Content);

    {try
      dados := TJson.JsonToObject<TBancoDados>(dmadofinan.RequestApi.RESTResponse1.Content);
   except

   end;
     }
    //oJson := (dmadofinan.RequestApi.RESTResponse1.Content as TJsonObject);
//    try
  //   elements := [oJson.AsType<TJsonArray>];
   // finally


   // end;
   // result := (oJson as TJSONArray);
   // result := (dmadofinan.RequestApi.RESTResponse1.Content as TJsonArray);
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);
  // Elements := (dmadofinan.RequestApi.RESTResponse1.JSONValue as TList<TJsonArray>);
   // result := TJSONObject.ParseJSONValue(TEncoding.ASCII.GetBytes(dmadofinan.RequestApi.RESTResponse1.content), 0)
     // as TJSONArray;
//    oJson :=  TJSONObject.ParseJSONValue(
  //      TEncoding.ASCII.GetBytes(dmadofinan.RequestApi.RESTResponse1.content), 0);
   // result := (oJson as TJSONArray);

     //result := (dmadofinan.RequestApi.RESTResponse1.Content as TJsonArray);


    arrayfields := TJsonArray(result.Items[0]);
    if (arrayfields.Count = 1) then
    begin
      resposta := arrayfields.Get(0).Value;
      if (UpperCase(resposta) = 'ERRO SQL') then
      begin
        result := TJsonArray.Create;
        result.Add('Falha');
      end;
    end
    else
    if (arrayfields.Count = 2) then
    begin
         for j := 0 to arrayfields.size - 1 do
         begin
              arrayTabelas := TJSONArray(arrayfields.Get(j));
         end;


    end;


  except

    result := TJsonArray.Create;

    result.Add('Falha');
  end;

end;



// http://192.168.1.2:5000/api/selectML?query=SELECT * FROM CULTURA;SELECT * FROM QUADRAS;

function API_SP_Simples(dados: TJsonArray; multi: boolean;milisegundos : integer): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  urlteste: string;

  servidor, localhost: string;
  arrayfielddef, arrayfields, arrayfieldsfilho, arraydadosfilho: TJsonArray;
  descodificaJson: string;
  j: integer;
  amper: string;
  respostaVariant: variant;
  responseObj: TJSONObject;
  ojsonValue : TJsonValue;

begin
  // decodifique Sp

  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := milisegundos;
  // sqlstring := replaceSqlDBO(sqlstring);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

  descodificaJson := '';
  amper := '';
  for j := 0 to dados.Size - 1 do
  begin
    descodificaJson := descodificaJson + amper + dados.Get(j).Value;
    if (amper = '') then
      amper := '%3B';//   ';';      '%3B';

  end;
  descodificaJson := descodificaJson + amper;
  if multi then
  begin
    //dmadofinan.RequestApi.RESTRequest1.Timeout := 600000;

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial/DelphiMulti?param=' + descodificaJson;

   //  dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
     // '/api/SelectML/SP_SIMPLES?query=' + descodificaJson;


  end
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial/Delphi?param=' + descodificaJson;


   //http://127.0.0.1:5000/api/SelectML/SP?query=Inicio%3d2023-08-01%3bFim%3d2023-11-11%3bTIPO%3dP%3bsp_numero%3d218

  urlteste := dmadofinan.RequestApi.RESTClient1.BaseURL;
  // 'http://'+localhost+'/api/Especial?'+'Inicio=2017-04-01&Fim=2017-08-31&Prod=  1&nvezes=3&sp_numero=0';
  try
    // dmadofinan.RequestApi.

    dmadofinan.RequestApi.RESTRequest1.Timeout := milisegundos;
    //dmadofinan.RequestApi.RESTResponse1.ContentType := 'application\json';



    {for divisionPair in responseObj do
    begin
      divisionObj := divisionPair.JsonValue as TJSONObject;
      if (list.Count > 0) then list.Add('');
      list.Add(divisionObj.Values['division'].Value);
      eventsArr := divisionObj.Values['events'] as TJSONArray;
      for eventItem in eventsArr do
      begin
        eventObj := eventItem as TJSONObject;
        tempStr := '';
        for eventPair in eventObj do
        begin
          if (tempStr <> '') then tempStr := tempStr + ', ';
          tempStr := tempStr + eventPair.JsonString.Value + '=' + eventPair.JsonValue.Value;
        end;
        list.Add(tempStr);
      end;
    end;
  finally
    // use list as needed...
  end;}




    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;

   // resposta :=  dmadofinan.RequestApi.RESTRequest1.

    resposta := dmadofinan.RequestApi.RESTResponse1.Content;

   { try
      ojson := dmadofinan.RequestApi.RESTResponse1.JsonValue;
    except

    end;}
    try
      responseObj := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonObject);
    except

    end;
    result := TJsonArray.Create;

  if multi then
  begin
   try
      // pega o mais geral (multi)
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);

      for j := 0 to arrayfields.Size-1 do
      begin
         ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(0) as TJsonPair).JsonValue;
          //ojsonValue := (arrayfields.Get(j)  as TJsonPair).JsonValue;
         arrayfieldsfilho :=  (ojsonValue as TJsonArray);
         // campos
         arrayfieldsfilho := arrayfieldsfilho.Get(0) as TJSONArray;
         // dados
       //  ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
          ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
         arraydadosfilho :=  (ojsonValue as TJsonArray);
         arraydadosfilho := arraydadosfilho.Get(0) as TJSONArray;
      end;
     // result.AddElement(arrayfields);
     // result.AddElement((((responseObj.Get(1) as TJsonPair).JsonValue  as TJsonArray).Get(0) as TJsonArray));

    except
         result.Add('Falha');

    end;


  end
  else
  begin
    try
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);
      arrayfields :=  arrayfields.Get(0) as TJSONArray;
      result.AddElement(arrayfields);
      result.AddElement((((responseObj.Get(1) as TJsonPair).JsonValue  as TJsonArray).Get(0) as TJsonArray));

    except
         result.Add('Falha');
    end;
  end;

    //ojson :=  (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonValue);

    {arrayfields := TJsonArray(result.Get(0));
    if ((arrayfields = nil) or (arrayfields.Size = 1)) then
    begin
      resposta := 'ERRO ACESSO';
      if (arrayfields <> nil) then
         resposta := arrayfields.Get(0).Value;
      if (UpperCase(resposta) = 'ERRO SQL') or (UpperCase(resposta) = 'ERRO ACESSO')then
      begin
        result := TJsonArray.Create;
        result.Add('Falha');
      end;
    end;}

  except



    result.Add('Falha');
  end;

end;


function API_SP_SimplesMulti(dados: TJsonArray; multi: boolean): TList;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  urlteste: string;

  servidor, localhost: string;
  arrayfielddef, arrayfields, arrayfieldsfilho, arraydadosfilho: TJsonArray;
  descodificaJson: string;
  j: integer;
  amper: string;
  respostaVariant: variant;
  responseObj: TJSONObject;
  ojsonValue : TJsonValue;
  resultList : TJsonArray;

begin
  // decodifique Sp
  result := TList.Create();

  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;
  // sqlstring := replaceSqlDBO(sqlstring);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

  descodificaJson := '';
  amper := '';
  for j := 0 to dados.Size - 1 do
  begin
    descodificaJson := descodificaJson + amper + dados.Get(j).Value;
    if (amper = '') then
      amper := '%3B';//   ';';      '%3B';

  end;
  descodificaJson := descodificaJson + amper;
  if multi then
  begin
    //dmadofinan.RequestApi.RESTRequest1.Timeout := 600000;

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial/DelphiMulti?param=' + descodificaJson;

   //  dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
     // '/api/SelectML/SP_SIMPLES?query=' + descodificaJson;


  end
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial/Delphi?param=' + descodificaJson;


   //http://127.0.0.1:5000/api/SelectML/SP?query=Inicio%3d2023-08-01%3bFim%3d2023-11-11%3bTIPO%3dP%3bsp_numero%3d218

  urlteste := dmadofinan.RequestApi.RESTClient1.BaseURL;
  // 'http://'+localhost+'/api/Especial?'+'Inicio=2017-04-01&Fim=2017-08-31&Prod=  1&nvezes=3&sp_numero=0';
  try
    // dmadofinan.RequestApi.

    dmadofinan.RequestApi.RESTRequest1.Timeout := 600000;
    //dmadofinan.RequestApi.RESTResponse1.ContentType := 'application\json';



    {for divisionPair in responseObj do
    begin
      divisionObj := divisionPair.JsonValue as TJSONObject;
      if (list.Count > 0) then list.Add('');
      list.Add(divisionObj.Values['division'].Value);
      eventsArr := divisionObj.Values['events'] as TJSONArray;
      for eventItem in eventsArr do
      begin
        eventObj := eventItem as TJSONObject;
        tempStr := '';
        for eventPair in eventObj do
        begin
          if (tempStr <> '') then tempStr := tempStr + ', ';
          tempStr := tempStr + eventPair.JsonString.Value + '=' + eventPair.JsonValue.Value;
        end;
        list.Add(tempStr);
      end;
    end;
  finally
    // use list as needed...
  end;}




    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;

   // resposta :=  dmadofinan.RequestApi.RESTRequest1.

    resposta := dmadofinan.RequestApi.RESTResponse1.Content;

   { try
      ojson := dmadofinan.RequestApi.RESTResponse1.JsonValue;
    except

    end;}
    try
      responseObj := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonObject);
    except

    end;
    resultList := TJsonArray.Create;

  if multi then
  begin
   try
      // pega o mais geral (multi)
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);

      for j := 0 to arrayfields.Size-1 do
      begin
         ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(0) as TJsonPair).JsonValue;
          //ojsonValue := (arrayfields.Get(j)  as TJsonPair).JsonValue;
         arrayfieldsfilho :=  (ojsonValue as TJsonArray);
         // campos
         arrayfieldsfilho := arrayfieldsfilho.Get(0) as TJSONArray;
         // dados
       //  ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
          ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
         arraydadosfilho :=  (ojsonValue as TJsonArray);
         arraydadosfilho := arraydadosfilho.Get(0) as TJSONArray;
         resultList := TJsonArray.Create;
         resultList.AddElement(arrayfieldsfilho);
         resultList.AddElement(arraydadosfilho);
         result.Add(resultList);
      end;
     // result.AddElement(arrayfields);
     // result.AddElement((((responseObj.Get(1) as TJsonPair).JsonValue  as TJsonArray).Get(0) as TJsonArray));

    except
         result.Clear();

    end;


  end
  else
  begin
    try
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);
      arrayfields :=  arrayfields.Get(0) as TJSONArray;
      resultList.AddElement(arrayfields);
      resultList.AddElement((((responseObj.Get(1) as TJsonPair).JsonValue  as TJsonArray).Get(0) as TJsonArray));
      result.Add(resultList);
    except
         result.Clear();

    end;
  end;

    //ojson :=  (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonValue);

    {arrayfields := TJsonArray(result.Get(0));
    if ((arrayfields = nil) or (arrayfields.Size = 1)) then
    begin
      resposta := 'ERRO ACESSO';
      if (arrayfields <> nil) then
         resposta := arrayfields.Get(0).Value;
      if (UpperCase(resposta) = 'ERRO SQL') or (UpperCase(resposta) = 'ERRO ACESSO')then
      begin
        result := TJsonArray.Create;
        result.Add('Falha');
      end;
    end;}

  except




  end;

end;

function API_SP_DBF_SimplesMulti(dados: TJsonArray; multi: boolean): TList;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  urlteste: string;

  servidor, localhost: string;
  arrayfielddef, arrayfields, arrayfieldsfilho, arraydadosfilho: TJsonArray;
  descodificaJson: string;
  j: integer;
  amper: string;
  respostaVariant: variant;
  responseObj: TJSONObject;
  ojsonValue : TJsonValue;
  resultList : TJsonArray;

begin
  // decodifique Sp
  result := TList.Create();


  localhost := 'localhost:5006';

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;
  // sqlstring := replaceSqlDBO(sqlstring);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

  descodificaJson := '';
  amper := '';
  for j := 0 to dados.Size - 1 do
  begin
    descodificaJson := descodificaJson + amper + dados.Get(j).Value;
    if (amper = '') then
      amper := '%3B';//   ';';      '%3B';

  end;
  descodificaJson := descodificaJson + amper;
  if multi then
  begin

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/apiServ/ChamaServidor/DelphiMulti?param=' + descodificaJson;

  end
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/apiServ/ChamaServidor/Delphi?param=' + descodificaJson;

  urlteste := dmadofinan.RequestApi.RESTClient1.BaseURL;
  try
    dmadofinan.RequestApi.RESTRequest1.Timeout := 800000;
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;


    resposta := dmadofinan.RequestApi.RESTResponse1.Content;

    try
      responseObj := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonObject);
    except

    end;
    resultList := TJsonArray.Create;

  if multi then
  begin
   try
      // pega o mais geral (multi)
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);

      for j := 0 to arrayfields.Size-1 do
      begin
         ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(0) as TJsonPair).JsonValue;
          //ojsonValue := (arrayfields.Get(j)  as TJsonPair).JsonValue;
         arrayfieldsfilho :=  (ojsonValue as TJsonArray);
         // campos
         arrayfieldsfilho := arrayfieldsfilho.Get(0) as TJSONArray;
         // dados
       //  ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
          ojsonValue := (TJsonObject(arrayfields.Get(j)).Get(1) as TJsonPair).JsonValue;
         arraydadosfilho :=  (ojsonValue as TJsonArray);
         arraydadosfilho := arraydadosfilho.Get(0) as TJSONArray;
         resultList := TJsonArray.Create;
         resultList.AddElement(arrayfieldsfilho);
         resultList.AddElement(arraydadosfilho);
         result.Add(resultList);
      end;

    except
         result.Clear();

    end;


  end
  else
  begin
    try
      ojsonValue := (responseObj.Get(0) as TJsonPair).JsonValue;
      arrayfields := (ojsonValue as TJSONArray);
      arrayfields :=  arrayfields.Get(0) as TJSONArray;
      resultList.AddElement(arrayfields);
      resultList.AddElement((((responseObj.Get(1) as TJsonPair).JsonValue  as TJsonArray).Get(0) as TJsonArray));
      result.Add(resultList);
    except
         result.Clear();

    end;
  end;

  except




  end;

end;




function API_SP_Simples_Params(dados: TJsonArray; multi: boolean): TJsonArray;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  servidor, localhost: string;
  arrayfielddef, arrayfields: TJsonArray;
  descodificaJson: string;
  j, position: integer;
  amper: string;
begin
  // decodifique Sp

  servidor := 'SRVDC1:5000'; // localhost
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;

  // oClassRequestApi := ClassRequestApi.Create;
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmGET;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;
  // sqlstring := replaceSqlDBO(sqlstring);
  dmadofinan.RequestApi.RESTClient1.Params.Clear;

   //dmadofinan.RequestApi.RESTClient1.
  descodificaJson := '';
  amper := '';

  for j := 0 to dados.Size - 1 do
  begin
    dmadofinan.RequestApi.RESTClient1.Params.Add;
//    dados.Get(j).Value;
    descodificaJson :=  dados.Get(j).Value;
    for position := 0 to descodificaJson.Length - 1 do
    begin
        if descodificaJson[position] = '='  then break;

    end;
 //   position := descodificaJson.Substring(1,position);
    dmadofinan.RequestApi.RESTClient1.Params[j].name := descodificaJson.Substring(0,position-1);
     dmadofinan.RequestApi.RESTClient1.Params[j].value := descodificaJson.Substring(position);
     dmadofinan.RequestApi.RESTClient1.Params[j].Kind := TRestRequestParameterKind.pkGETorPOST;
  //  if (amper = '') then
    //  amper := ';';

  end;
{  descodificaJson := '';
  amper := '';
   dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial?param=';
  for j := 0 to dmadofinan.RequestApi.RESTClient1.Params.Count - 1 do
  begin
       dmadofinan.RequestApi.RESTClient1.BaseURL := dmadofinan.RequestApi.RESTClient1.BaseURL +
       dmadofinan.RequestApi.RESTClient1.Params[j].name + '='+dmadofinan.RequestApi.RESTClient1.Params[j].Value
       + ';';
  end;
 }



  if multi then
  begin
    //dmadofinan.RequestApi.RESTRequest1.Timeout := 600000;

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial/1?param=';// + descodificaJson;
  end
  else

    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/Especial?param=';
     for j := 0 to dmadofinan.RequestApi.RESTClient1.Params.Count - 1 do
  begin
       dmadofinan.RequestApi.RESTClient1.BaseURL := dmadofinan.RequestApi.RESTClient1.BaseURL +
       dmadofinan.RequestApi.RESTClient1.Params[j].name + '='+dmadofinan.RequestApi.RESTClient1.Params[j].Value
       + '%3B';//';';
  end;


  try
    // dmadofinan.RequestApi.

    dmadofinan.RequestApi.RESTRequest1.Timeout := 600000;
   //  dmadofinan.RequestApi.RESTRequest1.AutoCreateParams = true;

    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    result := (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonArray);

    arrayfields := TJsonArray(result.Get(0));
    if (arrayfields.Size = 1) then
    begin
      resposta := arrayfields.Get(0).Value;
      if (UpperCase(resposta) = 'ERRO SQL') then
      begin
        result := TJsonArray.Create;
        result.Add('Falha');
      end;
    end;

  except

    result := TJsonArray.Create;

    result.Add('Falha');
  end;

end;






{

  DecompressionStream : TDecompressionStream;
  FileStream : TFileStream;
  dest: TFileStream;
  byteCount: Integer;
  buffer: array [0..65535] of Byte;
  begin
  FileStream := TFileStream.Create('c:\temp\test.gz', fmOpenRead);
  try
  //no need to set FileStream position to 0, it's there already

  DecompressionStream:=TDecompressionStream.Create(FileStream, 15+16);

  //16 is flag that gzip stream used, not zlib.
  //15 is maximum memory usage, to speed-up decompression.
  try
  dest:=TFileStream.Create('c:\temp\test.txt', fmCreate);
  try
  dest.CopyFrom(DecompressionStream,0);
  finally
  dest.free;
  end;
  finally
  DecompressionStream.free;
  end;
  finally
  filestream.free;
  end;
  showmessage('done');
  end;

}

function PostApi(sqlstring: string; ind: integer): string;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  parametro: TRESTRequestParameter;
  servidor, localhost: string;
  retornojson: TJsonValue;

begin

  servidor := 'SRVDC1:5000'; //
  localhost := 'localhost:5001';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5000';
    end;

    localhost := servidor;
  end;
  { ind :
    0 - alterar
    1 - deletar
    9 - inserir
  }
  result := '';
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmPOST;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;

  // sqlstring := replaceSqlDBO(sqlstring);
 // if (ind = 0) then
     sqlstring := replaceSqlDBO(sqlstring);
  // sqlstring := sqlstring  + ';SELECT CAST(scope_identity() AS int);';
     sqlstring :=  ptEncode(sqlstring);
 //  sqlstring :=    ParamsEncode(sqlstring);
   //sqlstring :=   THTPP.ParamsEncode(const ASrc: string): string;(sqlstring);

  if (ind = 9) then // inserir
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/insere?query=' + sqlstring
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/edite?query=' + sqlstring;
  try
    dmadofinan.RequestApi.RESTClient1.ContentType := 'application/json';
    with dmadofinan.RequestApi.RESTClient1 do
    begin
      Accept := 'application/json, text/plain; q=0.9, text/html;q=0.8,';
      AcceptCharset := 'UTF-8, *;q=0.8';
      AcceptEncoding := 'identity';
      parametro := Params.AddItem;
      parametro.ContentType := ctAPPLICATION_JSON;
    end;
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    retornojson :=
      (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonValue);
    resposta := '';
    if (retornojson.Value <> '') then
    begin
      resposta := retornojson.Value;
    end;
    // if resposta.ToUpper = 'OK' then
    result := resposta;
  except
  end;

end;
 //
{function PostDBFApi(sqlstring: string; ind: integer): string;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  parametro: TRESTRequestParameter;
  servidor, localhost: string;
  retornojson: TJsonValue;

begin

  servidor := 'SRVDC1:5000'; //
  localhost := 'localhost:5006';
  if (UpperCase(dmadofinan.SERVIDOR_IP) = 'SRVDC1') then
  begin
    if (dmadofinan.SERVIDOR_IP_NUMERO <> '') then
    begin
       servidor := dmadofinan.SERVIDOR_IP_NUMERO+':5006';
    end;

    localhost := servidor;
  end;
  { ind :
    0 - alterar
    1 - deletar
    9 - inserir

  result := '';
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmPOST;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;

  // sqlstring := replaceSqlDBO(sqlstring);
 // if (ind = 0) then
     sqlstring := replaceSqlDBO(sqlstring);
  // sqlstring := sqlstring  + ';SELECT CAST(scope_identity() AS int);';
     sqlstring :=  ptEncode(sqlstring);
 //  sqlstring :=    ParamsEncode(sqlstring);
   //sqlstring :=   THTPP.ParamsEncode(const ASrc: string): string;(sqlstring);

  if (ind = 9) then // inserir
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/insere?query=' + sqlstring
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/edite?query=' + sqlstring;
  try
    dmadofinan.RequestApi.RESTClient1.ContentType := 'application/json';
    with dmadofinan.RequestApi.RESTClient1 do
    begin
      Accept := 'application/json, text/plain; q=0.9, text/html;q=0.8,';
      AcceptCharset := 'UTF-8, *;q=0.8';
      AcceptEncoding := 'identity';
      parametro := Params.AddItem;
      parametro.ContentType := ctAPPLICATION_JSON;
    end;
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    retornojson :=
      (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonValue);
    resposta := '';
    if (retornojson.Value <> '') then
    begin
      resposta := retornojson.Value;
    end;
    // if resposta.ToUpper = 'OK' then
    result := resposta;
  except
  end;

end;
 }


function PostDBFApi(sqlstring: string; ind: integer): string;
var
  // oClassRequestApi: ClassRequestApi;
  oJson: TJsonValue;
  resposta: string;
  parametro: TRESTRequestParameter;
  servidor, localhost: string;
  retornojson: TJsonValue;
  oJsonArray : TJsonArray;
  JsonStr:string;
  classdbf : DbfChangeProCompact;
begin

  // ind :
//    0 - alterar
  //  1 - deletar
    //9 - inserir

  localhost := 'localhost:5006';

  result := '';
  dmadofinan.RequestApi.RESTRequest1.Method := TRESTRequestMethod.rmPOST;
  dmadofinan.RequestApi.RESTRequest1.Timeout := 50000;

  // sqlstring := replaceSqlDBO(sqlstring);
 // if (ind = 0) then
   //  sqlstring := replaceSqlDBO(sqlstring);
  // sqlstring := sqlstring  + ';SELECT CAST(scope_identity() AS int);';
     sqlstring :=  ptEncode(sqlstring);
 //  sqlstring :=    ParamsEncode(sqlstring);
   //sqlstring :=   THTPP.ParamsEncode(const ASrc: string): string;(sqlstring);

   classdbf := DbfChangeProCompact.create();
   classdbf.Caminho:= dmAdoFinan.UD_SERVER+dmAdoFinan.PATH_TRABALHO;
   classdbf.Query := sqlstring;

    oJsonArray := TJsonArray.Create;
    oJsonArray.Add('Caminho='+dmAdoFinan.UD_SERVER+dmAdoFinan.PATH_TRABALHO+';');
    oJsonArray.Add('Query='+ sqlstring+';');

    JsonStr := oJsonArray.ToString();
    JsonStr := oJsonArray.Items[0].Value+oJsonArray.Items[1].Value;

    // Exibir ou usar o JSON
     // ou atribuir ao corpo de uma requisição, etc.




  if (ind = 9) then // inserir
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/insere?caminho_query='+TNetEncoding.URL.Encode(JsonStr)
  else
    dmadofinan.RequestApi.RESTClient1.BaseURL := 'http://' + localhost +
      '/api/SelectML/edite?caminho_query='+TNetEncoding.URL.Encode(JsonStr);

   try
    dmadofinan.RequestApi.RESTClient1.ContentType := 'application/json';
    with dmadofinan.RequestApi.RESTClient1 do
    begin
      Accept := 'application/json, text/plain; q=0.9, text/html;q=0.8,';
      AcceptCharset := 'UTF-8, *;q=0.8';
      AcceptEncoding := 'identity';
      parametro := Params.AddItem;
      parametro.ContentType := ctAPPLICATION_JSON;

    end;
    dmadofinan.RequestApi.RESTRequest1.Execute;
    resposta := dmadofinan.RequestApi.RESTResponse1.ContentType;
    retornojson :=
      (dmadofinan.RequestApi.RESTResponse1.JsonValue as TJsonValue);
    resposta := '';
    if (retornojson.Value <> '') then
    begin
      resposta := retornojson.Value;
    end;
    // if resposta.ToUpper = 'OK' then
    result := resposta;
  except
  end;
end;









function APIGraveRegistro(DataSet: TDataSet; nometabela: string;
  ExcluaCampos: TStrings): string;

var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
begin
  result := '';

  str := '';
  if DataSet.State in [dsInsert] then
  begin
    str := APIConstruaInclusao((DataSet as TCustomAdoDataSet), nometabela,
      ExcluaCampos);
  end
  else if DataSet.State in [dsEdit] then
  begin
    str := APIConstruaAlteracao((DataSet as TCustomAdoDataSet), nometabela,
      'ID', ExcluaCampos);
  end;
  tid := 0;
  if DataSet.State in [dsInsert] then
    tid := 9;
  if (DmAdoFinan.ApiDBF = 1)  then
      result := PostDBFApi(str, tid)
  else result := PostApi(str, tid);

end;

function APIDeleteRegistro(DataSet: TDataSet;
  nometabela, campoID: string): boolean;

var
  str: string;
  tid: integer;
  arrayjson: TJsonArray;
  retorno: string;
begin
  result := false;

  str := APIConstruaDeleteRegistro((DataSet as TCustomAdoDataSet),
    nometabela, campoID);
  try
    if str <> '' then
      begin
         if (dmAdoFInan.ApiDBF = 1) then
             retorno := PostDBFApi(str, 1)
         else
            retorno := PostApi(str, 1);
      end;
    if (retorno = '1') then
      result := true;
  except

  end;
end;

function Escreva(alterou, sele: string): boolean;
var
  Writer: TStreamWriter; // TFileStream;
  otexto: TFileStream;
  linha: string;
  len1: cardinal;
begin

  if (not FileExists('c:\novo\PParceiro_Select.txt')) then
    otexto := TFileStream.Create('c:\novo\PParceiro_Select.txt', fmCreate)
  else
    otexto := TFileStream.Create('c:\novo\PParceiro_Select.txt',
      fmOpenReadWrite);
  try
    linha := alterou + ' ' + DateTostr(Now()) + ':' + TimeTostr(Now()) +
      '> ' + sele;
    linha := linha + #13#10;;
    len1 := Length(linha);
    otexto.Position := otexto.Size;
    otexto.Write(linha[1], len1 * Sizeof(char));
  finally
    otexto.Free;
  end;
end;

function replaceSqlDBO(sqlstring: string): string;
var
  i: integer;
  funcao, nova: string;

begin

  if (sqlstring.ToUpper().Contains('=>')) then
  begin
    funcao := '=>';
    nova := '>=';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;


  if (sqlstring.ToUpper().Contains('VAL(')) then
  begin
    funcao := 'VAL(';
    nova := 'dbo.VAL(';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('CTOD(')) then
  begin
    funcao := 'CTOD(';
    nova := 'dbo.CTOD(';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('ALLTRIM(')) then
  begin
    if not (sqlstring.ToUpper().Contains('DBO.ALLTRIM(')) then
    begin

       funcao := 'ALLTRIM(';
       nova := 'dbo.ALLTRIM(';
       sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
    end;
  end;

  if (sqlstring.ToUpper().Contains('DTOS(')) then
  begin
    if not (sqlstring.ToUpper().Contains('DBO.DTOS(')) then
    begin
       funcao := 'DTOS(';
       nova := 'dbo.DTOS(';
       sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
    end;
  end;
  if (sqlstring.ToUpper().Contains('.DBF')) then
  begin
    // Escreva('.DBF', sqlstring);
    funcao := '.DBF';
    nova := '';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
    // Escreva('.DBF', sqlstring);
  end;

  if (sqlstring.ToUpper().Contains('SUBS(')) then
  begin
    funcao := 'SUBS(';
    nova := 'SUBSTRING(';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('SUBSTR(')) then
  begin

    funcao := 'SUBSTR(';
    nova := 'SUBSTRING(';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('.T.')) then
  begin
    funcao := '.T.';
    nova := '1';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('.F.')) then
  begin
    funcao := '.F.';
    nova := '0';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  result := sqlstring;
end;


function ptEncode(sqlstring: string): string;
var
  funcao, nova: string;

begin
    //*<> []

{if (sqlstring.ToUpper().Contains('%')) then
  begin
    funcao := '%';
    nova := '%25';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
 }

 { if (sqlstring.ToUpper().Contains('*')) then
  begin
    funcao := '*';
    nova := '%2A';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('<')) then
  begin
    funcao := '<';
    nova := '%3C';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('>')) then
  begin
    funcao := '>';
    nova := '%3E';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
{  if (sqlstring.ToUpper().Contains('[')) then
  begin
    funcao := '[';
    nova := '%5B';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains(']')) then
  begin
    funcao := ']';
    nova := '%5D';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('+')) then
  begin
    funcao := '+';
    nova := '%2B';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('/')) then
  begin
    funcao := '/';
    nova := '%2F';                     47 /
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('=')) then
  begin
    funcao := '=';
    nova := '%3D';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end; }
  if (sqlstring.ToUpper().Contains('#')) then
  begin
    funcao := '#';
    nova := '%23';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('+')) then
  begin
    funcao := '+';
    nova := '%2B';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains(';')) then
  begin
    funcao := ';';
    nova := '%3B';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
  {
  if (sqlstring.ToUpper().Contains('\')) then
  begin
    funcao := '\';
    nova := '%5C';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('.')) then
  begin
    funcao := '.';
    nova := '%2E';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
   }
  result := sqlstring;
end;

function ptEncodeDiretorio(sqlstring: string): string;
var
  funcao, nova: string;

begin
    //*<> []

{if (sqlstring.ToUpper().Contains('%')) then
  begin
    funcao := '%';
    nova := '%25';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
 }

 { if (sqlstring.ToUpper().Contains('*')) then
  begin
    funcao := '*';
    nova := '%2A';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('<')) then
  begin
    funcao := '<';
    nova := '%3C';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('>')) then
  begin
    funcao := '>';
    nova := '%3E';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
{  if (sqlstring.ToUpper().Contains('[')) then
  begin
    funcao := '[';
    nova := '%5B';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains(']')) then
  begin
    funcao := ']';
    nova := '%5D';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('+')) then
  begin
    funcao := '+';
    nova := '%2B';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('/')) then
  begin
    funcao := '/';
    nova := '%2F';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains('=')) then
  begin
    funcao := '=';
    nova := '%3D';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end; }
  if (sqlstring.ToUpper().Contains('/')) then
  begin
    funcao := '/';
    nova := '%2F';
    sqlstring := sqlstring.ToUpper().Replace(funcao, nova);
  end;


  if (sqlstring.ToUpper().Contains('#')) then
  begin
    funcao := '#';
    nova := '%23';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;

  if (sqlstring.ToUpper().Contains('+')) then
  begin
    funcao := '+';
    nova := '%2B';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
  if (sqlstring.ToUpper().Contains(';')) then
  begin
    funcao := ';';
    nova := '%3B';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
 { if (sqlstring.ToUpper().Contains('\')) then
  begin
    funcao := '\';
    nova := '%5C';
    sqlstring := sqlstring.TOUpper().Replace(funcao, nova);
  end;
  }
  result := sqlstring;
end;


{class function TIdURI.ParamsEncode(const ASrc: string): string;
var
  i: Integer;
const
  UnsafeChars = '*#%<> []';  //do not localize
begin
  Result := '';    //Do not Localize
  for i := 1 to Length(ASrc) do
  begin
    if CharIsInSet(ASrc, i, UnsafeChars) or (not CharIsInSet(ASrc, i, CharRange(#33,#128))) then begin //do not localize
      Result := Result + '%' + IntToHex(Ord(ASrc[i]), 2);  //do not localize
    end else begin
      Result := Result + ASrc[i];
    end;
  end;
end;
 }

{function UrlEncode(const S: string; const InQueryString: Boolean): string;
var
  I: Integer;
begin
  Result := EmptyStr;
  for i := 1 to Length(S) do
    case S[i] of
    // The NoConversion set contains characters as specificed in RFC 1738 and
    // should not be modified unless the standard changes.
    'A'..'Z', 'a'..'z', '*', '@', '.', '_', '-', '0'..'9',
    '$', '!', '''', '(', ')':
       Result := Result + S[i];
    '—': Result := Result + '%E2%80%94';
    ' ' :
      if InQueryString then
        Result := Result + '+'
      else
        Result := Result + '%20';
   else
     Result := Result + '%' + System.SysUtils.IntToHex(Ord(S[i]), 2);
   end;
end;
 }



{ DbfChangeProCompact }

constructor DbfChangeProCompact.create;
begin
inherited;
end;

end.

