//
// Created by the DataSnap proxy generator.
// 10/06/2025 15:30:53
//

unit MetodoExposto;

interface

uses System.JSON, Data.DBXCommon, Data.DBXClient, Data.DBXDataSnap, Data.DBXJSON
, Datasnap.DSProxy, System.Classes, System.SysUtils, Data.DB, Data.SqlExpr, Data.DBXDBReaders
, Data.DBXCDSReaders, Data.DBXJSONReflect, funcoes_ClassApi;

type
  TServerMethods1Client = class(TDSAdminClient)
  private
    FAdoQueryCommand: TDBXCommand;
    FMaxIdsCommand: TDBXCommand;
    FPesquisaNomesCommand: TDBXCommand;
    FAdoEditeCommand: TDBXCommand;
    FAdoEditeArrayCommand: TDBXCommand;
    FDiretorioExisteCommand: TDBXCommand;
    FAtualizeEstoquePeriodoCommand: TDBXCommand;
    FAtualizeEstoqueItemCommand: TDBXCommand;
    FAtualizeFolhaTrabalhoCommand: TDBXCommand;
    FAtualizeFolhaTrabalhoSelecaoCommand: TDBXCommand;
    FAdoMySqlQueryCommand: TDBXCommand;
    FAdoMySqlEditeCommand: TDBXCommand;
    FDevolveParametrosCommand: TDBXCommand;
    FListaTabelasExistentesCommand: TDBXCommand;
    FAtividadeCLTPONTOCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function AdoQuery(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function MaxIds(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function PesquisaNomes(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function AdoEdite(diretorio: string; strselect: string): TJSONArray;
    function AdoEditeArray(diretorio: string; strselect: TJSONArray): TJSONArray;
    function DiretorioExiste(diretorio: string): TJSONArray;
    function AtualizeEstoquePeriodo(tdata1: TDateTime; tdata2: TDateTime; diretorio: string; index: Integer): TJSONArray;
    function AtualizeEstoqueItem(tcod: string; tdata1: TDateTime; tdata2: TDateTime; diretorio: string; index: Integer): TJSONArray;
    function AtualizeFolhaTrabalho(tdata1: TDateTime; tdata2: TDateTime; tdatadigitada: TDateTime; diretorio: string; tipo: string; NaoGrave: Boolean): TJSONArray;
    function AtualizeFolhaTrabalhoSelecao(tdata1: TDateTime; tdata2: TDateTime; tdatadigitada: TDateTime; diretorio: string; tipo: string; oArray: TJSONArray; NaoGrave: Boolean): TJSONArray;
    function AdoMySqlQuery(database: string; user: string; password: string; strselect: string): TJSONArray;
    function AdoMySqlEdite(database: string; user: string; password: string; strselect: string): TJSONArray;
    function DevolveParametros(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function ListaTabelasExistentes(diretorio: string): TJSONArray;
    function AtividadeCLTPONTO(Args: TDBXCallback; tdata1: TDateTime; tdata2: TDateTime; diretorio: string; IncluiDemitidos: Boolean; Organize: Boolean): TJSONArray;
  end;

implementation
uses u_dmadofinan;

function TServerMethods1Client.AdoQuery(diretorio: string; strselect: string; indexname: string): TJSONArray;
begin
  if (DmAdoFinan.ApiDBF = 1) then
  begin
     Result := ApiDBFAdoQuery(diretorio,strselect)
  end
  else
  begin


    if FAdoQueryCommand = nil then
    begin
      FAdoQueryCommand := FDBXConnection.CreateCommand;
      FAdoQueryCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FAdoQueryCommand.Text := 'TServerMethods1.AdoQuery';
      FAdoQueryCommand.Prepare;
    end;
    FAdoQueryCommand.Parameters[0].Value.SetWideString(diretorio);
    FAdoQueryCommand.Parameters[1].Value.SetWideString(strselect);
    FAdoQueryCommand.Parameters[2].Value.SetWideString(indexname);
    FAdoQueryCommand.ExecuteUpdate;
    Result := TJSONArray(FAdoQueryCommand.Parameters[3].Value.GetJSONValue(FInstanceOwner));
  end;
end;

function TServerMethods1Client.MaxIds(diretorio: string; strselect: string; indexname: string): TJSONArray;
begin
  if (DmAdoFinan.ApiDBF = 1) then
  begin
      Result := ApiDBFAdoQuery_Simples(diretorio,strselect)
  end
  else
  begin


    if FMaxIdsCommand = nil then
    begin
      FMaxIdsCommand := FDBXConnection.CreateCommand;
      FMaxIdsCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FMaxIdsCommand.Text := 'TServerMethods1.MaxIds';
      FMaxIdsCommand.Prepare;
    end;
    FMaxIdsCommand.Parameters[0].Value.SetWideString(diretorio);
    FMaxIdsCommand.Parameters[1].Value.SetWideString(strselect);
    FMaxIdsCommand.Parameters[2].Value.SetWideString(indexname);
    FMaxIdsCommand.ExecuteUpdate;
    Result := TJSONArray(FMaxIdsCommand.Parameters[3].Value.GetJSONValue(FInstanceOwner));
  end;
end;
function TServerMethods1Client.PesquisaNomes(diretorio: string; strselect: string; indexname: string): TJSONArray;
begin
 if (DmAdoFinan.ApiDBF = 1) then
  begin
     Result := ApiDBFAdoQuery_Simples(diretorio,strselect)
  end
  else
  begin

    if FPesquisaNomesCommand = nil then
    begin
      FPesquisaNomesCommand := FDBXConnection.CreateCommand;
      FPesquisaNomesCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FPesquisaNomesCommand.Text := 'TServerMethods1.PesquisaNomes';
      FPesquisaNomesCommand.Prepare;
    end;
    FPesquisaNomesCommand.Parameters[0].Value.SetWideString(diretorio);
    FPesquisaNomesCommand.Parameters[1].Value.SetWideString(strselect);
    FPesquisaNomesCommand.Parameters[2].Value.SetWideString(indexname);
    FPesquisaNomesCommand.ExecuteUpdate;
    Result := TJSONArray(FPesquisaNomesCommand.Parameters[3].Value.GetJSONValue(FInstanceOwner));
  end;
end;

function TServerMethods1Client.AdoEdite(diretorio: string; strselect: string): TJSONArray;
var
retorno:string;
jsonvalue : TJsonString;
begin
  if (DmAdoFinan.ApiDBF = 1) then
  begin

    Result := TJSonArray.Create;
    retorno := PostDBFApi(strselect,0);
    jsonvalue := TJsonString.create(retorno);


    Result.AddElement(jsonvalue);
     { ind :
    0 - alterar
    1 - deletar
    9 - inserir
  }
  end
  else
  begin
    if FAdoEditeCommand = nil then
    begin
      FAdoEditeCommand := FDBXConnection.CreateCommand;
      FAdoEditeCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FAdoEditeCommand.Text := 'TServerMethods1.AdoEdite';
      FAdoEditeCommand.Prepare;
    end;
    FAdoEditeCommand.Parameters[0].Value.SetWideString(diretorio);
    FAdoEditeCommand.Parameters[1].Value.SetWideString(strselect);
    FAdoEditeCommand.ExecuteUpdate;
    Result := TJSONArray(FAdoEditeCommand.Parameters[2].Value.GetJSONValue(FInstanceOwner));
  end;
end;

function TServerMethods1Client.AdoEditeArray(diretorio: string; strselect: TJSONArray): TJSONArray;
var
  I: Integer;
begin
  if (DmAdoFinan.ApiDBF = 1) then
  begin


    for I := 0 to strselect.Count - 1 do
    begin
         Result.Add(PostDBFApi(strselect.Get(i).Value,0));
    end;
     { ind :
    0 - alterar
    1 - deletar
    9 - inserir
  }
  end
  else
  begin
    if FAdoEditeArrayCommand = nil then
    begin
      FAdoEditeArrayCommand := FDBXConnection.CreateCommand;
      FAdoEditeArrayCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FAdoEditeArrayCommand.Text := 'TServerMethods1.AdoEditeArray';
      FAdoEditeArrayCommand.Prepare;
    end;
    FAdoEditeArrayCommand.Parameters[0].Value.SetWideString(diretorio);
    FAdoEditeArrayCommand.Parameters[1].Value.SetJSONValue(strselect, FInstanceOwner);
    FAdoEditeArrayCommand.ExecuteUpdate;
    Result := TJSONArray(FAdoEditeArrayCommand.Parameters[2].Value.GetJSONValue(FInstanceOwner));
  end;
end;

function TServerMethods1Client.DiretorioExiste(diretorio: string): TJSONArray;
begin
  if FDiretorioExisteCommand = nil then
  begin
    FDiretorioExisteCommand := FDBXConnection.CreateCommand;
    FDiretorioExisteCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDiretorioExisteCommand.Text := 'TServerMethods1.DiretorioExiste';
    FDiretorioExisteCommand.Prepare;
  end;
  FDiretorioExisteCommand.Parameters[0].Value.SetWideString(diretorio);
  FDiretorioExisteCommand.ExecuteUpdate;
  Result := TJSONArray(FDiretorioExisteCommand.Parameters[1].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AtualizeEstoquePeriodo(tdata1: TDateTime; tdata2: TDateTime; diretorio: string; index: Integer): TJSONArray;
begin
  if FAtualizeEstoquePeriodoCommand = nil then
  begin
    FAtualizeEstoquePeriodoCommand := FDBXConnection.CreateCommand;
    FAtualizeEstoquePeriodoCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtualizeEstoquePeriodoCommand.Text := 'TServerMethods1.AtualizeEstoquePeriodo';
    FAtualizeEstoquePeriodoCommand.Prepare;
  end;
  FAtualizeEstoquePeriodoCommand.Parameters[0].Value.AsDateTime := tdata1;
  FAtualizeEstoquePeriodoCommand.Parameters[1].Value.AsDateTime := tdata2;
  FAtualizeEstoquePeriodoCommand.Parameters[2].Value.SetWideString(diretorio);
  FAtualizeEstoquePeriodoCommand.Parameters[3].Value.SetInt32(index);
  FAtualizeEstoquePeriodoCommand.ExecuteUpdate;
  Result := TJSONArray(FAtualizeEstoquePeriodoCommand.Parameters[4].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AtualizeEstoqueItem(tcod: string; tdata1: TDateTime; tdata2: TDateTime; diretorio: string; index: Integer): TJSONArray;
begin
  if FAtualizeEstoqueItemCommand = nil then
  begin
    FAtualizeEstoqueItemCommand := FDBXConnection.CreateCommand;
    FAtualizeEstoqueItemCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtualizeEstoqueItemCommand.Text := 'TServerMethods1.AtualizeEstoqueItem';
    FAtualizeEstoqueItemCommand.Prepare;
  end;
  FAtualizeEstoqueItemCommand.Parameters[0].Value.SetWideString(tcod);
  FAtualizeEstoqueItemCommand.Parameters[1].Value.AsDateTime := tdata1;
  FAtualizeEstoqueItemCommand.Parameters[2].Value.AsDateTime := tdata2;
  FAtualizeEstoqueItemCommand.Parameters[3].Value.SetWideString(diretorio);
  FAtualizeEstoqueItemCommand.Parameters[4].Value.SetInt32(index);
  FAtualizeEstoqueItemCommand.ExecuteUpdate;
  Result := TJSONArray(FAtualizeEstoqueItemCommand.Parameters[5].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AtualizeFolhaTrabalho(tdata1: TDateTime; tdata2: TDateTime; tdatadigitada: TDateTime; diretorio: string; tipo: string; NaoGrave: Boolean): TJSONArray;
begin
  if FAtualizeFolhaTrabalhoCommand = nil then
  begin
    FAtualizeFolhaTrabalhoCommand := FDBXConnection.CreateCommand;
    FAtualizeFolhaTrabalhoCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtualizeFolhaTrabalhoCommand.Text := 'TServerMethods1.AtualizeFolhaTrabalho';
    FAtualizeFolhaTrabalhoCommand.Prepare;
  end;
  FAtualizeFolhaTrabalhoCommand.Parameters[0].Value.AsDateTime := tdata1;
  FAtualizeFolhaTrabalhoCommand.Parameters[1].Value.AsDateTime := tdata2;
  FAtualizeFolhaTrabalhoCommand.Parameters[2].Value.AsDateTime := tdatadigitada;
  FAtualizeFolhaTrabalhoCommand.Parameters[3].Value.SetWideString(diretorio);
  FAtualizeFolhaTrabalhoCommand.Parameters[4].Value.SetWideString(tipo);
  FAtualizeFolhaTrabalhoCommand.Parameters[5].Value.SetBoolean(NaoGrave);
  FAtualizeFolhaTrabalhoCommand.ExecuteUpdate;
  Result := TJSONArray(FAtualizeFolhaTrabalhoCommand.Parameters[6].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AtualizeFolhaTrabalhoSelecao(tdata1: TDateTime; tdata2: TDateTime; tdatadigitada: TDateTime; diretorio: string; tipo: string; oArray: TJSONArray; NaoGrave: Boolean): TJSONArray;
begin
  if FAtualizeFolhaTrabalhoSelecaoCommand = nil then
  begin
    FAtualizeFolhaTrabalhoSelecaoCommand := FDBXConnection.CreateCommand;
    FAtualizeFolhaTrabalhoSelecaoCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtualizeFolhaTrabalhoSelecaoCommand.Text := 'TServerMethods1.AtualizeFolhaTrabalhoSelecao';
    FAtualizeFolhaTrabalhoSelecaoCommand.Prepare;
  end;
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[0].Value.AsDateTime := tdata1;
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[1].Value.AsDateTime := tdata2;
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[2].Value.AsDateTime := tdatadigitada;
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[3].Value.SetWideString(diretorio);
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[4].Value.SetWideString(tipo);
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[5].Value.SetJSONValue(oArray, FInstanceOwner);
  FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[6].Value.SetBoolean(NaoGrave);
  FAtualizeFolhaTrabalhoSelecaoCommand.ExecuteUpdate;
  Result := TJSONArray(FAtualizeFolhaTrabalhoSelecaoCommand.Parameters[7].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AdoMySqlQuery(database: string; user: string; password: string; strselect: string): TJSONArray;
begin
  if FAdoMySqlQueryCommand = nil then
  begin
    FAdoMySqlQueryCommand := FDBXConnection.CreateCommand;
    FAdoMySqlQueryCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAdoMySqlQueryCommand.Text := 'TServerMethods1.AdoMySqlQuery';
    FAdoMySqlQueryCommand.Prepare;
  end;
  FAdoMySqlQueryCommand.Parameters[0].Value.SetWideString(database);
  FAdoMySqlQueryCommand.Parameters[1].Value.SetWideString(user);
  FAdoMySqlQueryCommand.Parameters[2].Value.SetWideString(password);
  FAdoMySqlQueryCommand.Parameters[3].Value.SetWideString(strselect);
  FAdoMySqlQueryCommand.ExecuteUpdate;
  Result := TJSONArray(FAdoMySqlQueryCommand.Parameters[4].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AdoMySqlEdite(database: string; user: string; password: string; strselect: string): TJSONArray;
begin
  if FAdoMySqlEditeCommand = nil then
  begin
    FAdoMySqlEditeCommand := FDBXConnection.CreateCommand;
    FAdoMySqlEditeCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAdoMySqlEditeCommand.Text := 'TServerMethods1.AdoMySqlEdite';
    FAdoMySqlEditeCommand.Prepare;
  end;
  FAdoMySqlEditeCommand.Parameters[0].Value.SetWideString(database);
  FAdoMySqlEditeCommand.Parameters[1].Value.SetWideString(user);
  FAdoMySqlEditeCommand.Parameters[2].Value.SetWideString(password);
  FAdoMySqlEditeCommand.Parameters[3].Value.SetWideString(strselect);
  FAdoMySqlEditeCommand.ExecuteUpdate;
  Result := TJSONArray(FAdoMySqlEditeCommand.Parameters[4].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.DevolveParametros(diretorio: string; strselect: string; indexname: string): TJSONArray;
begin
  if FDevolveParametrosCommand = nil then
  begin
    FDevolveParametrosCommand := FDBXConnection.CreateCommand;
    FDevolveParametrosCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDevolveParametrosCommand.Text := 'TServerMethods1.DevolveParametros';
    FDevolveParametrosCommand.Prepare;
  end;
  FDevolveParametrosCommand.Parameters[0].Value.SetWideString(diretorio);
  FDevolveParametrosCommand.Parameters[1].Value.SetWideString(strselect);
  FDevolveParametrosCommand.Parameters[2].Value.SetWideString(indexname);
  FDevolveParametrosCommand.ExecuteUpdate;
  Result := TJSONArray(FDevolveParametrosCommand.Parameters[3].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.ListaTabelasExistentes(diretorio: string): TJSONArray;
begin
  if (DmAdoFinan.ApiDBF = 1) then
  begin
     result := (ListaTabelasExistentes(diretorio) as  TJSONArray);
  end
  else
  begin
    if FListaTabelasExistentesCommand = nil then
    begin
      FListaTabelasExistentesCommand := FDBXConnection.CreateCommand;
      FListaTabelasExistentesCommand.CommandType := TDBXCommandTypes.DSServerMethod;
      FListaTabelasExistentesCommand.Text := 'TServerMethods1.ListaTabelasExistentes';
      FListaTabelasExistentesCommand.Prepare;
    end;
    FListaTabelasExistentesCommand.Parameters[0].Value.SetWideString(diretorio);
    FListaTabelasExistentesCommand.ExecuteUpdate;
    Result := TJSONArray(FListaTabelasExistentesCommand.Parameters[1].Value.GetJSONValue(FInstanceOwner));
  end;
end;

function TServerMethods1Client.AtividadeCLTPONTO(Args: TDBXCallback; tdata1: TDateTime; tdata2: TDateTime; diretorio: string; IncluiDemitidos: Boolean; Organize: Boolean): TJSONArray;
begin
  if FAtividadeCLTPONTOCommand = nil then
  begin
    FAtividadeCLTPONTOCommand := FDBXConnection.CreateCommand;
    FAtividadeCLTPONTOCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtividadeCLTPONTOCommand.Text := 'TServerMethods1.AtividadeCLTPONTO';
    FAtividadeCLTPONTOCommand.Prepare;
  end;
  FAtividadeCLTPONTOCommand.Parameters[0].Value.SetCallbackValue(Args);
  FAtividadeCLTPONTOCommand.Parameters[1].Value.AsDateTime := tdata1;
  FAtividadeCLTPONTOCommand.Parameters[2].Value.AsDateTime := tdata2;
  FAtividadeCLTPONTOCommand.Parameters[3].Value.SetWideString(diretorio);
  FAtividadeCLTPONTOCommand.Parameters[4].Value.SetBoolean(IncluiDemitidos);
  FAtividadeCLTPONTOCommand.Parameters[5].Value.SetBoolean(Organize);
  FAtividadeCLTPONTOCommand.ExecuteUpdate;
  Result := TJSONArray(FAtividadeCLTPONTOCommand.Parameters[6].Value.GetJSONValue(FInstanceOwner));
end;


constructor TServerMethods1Client.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create(ADBXConnection);
end;


constructor TServerMethods1Client.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create(ADBXConnection, AInstanceOwner);
end;


destructor TServerMethods1Client.Destroy;
begin
  FAdoQueryCommand.DisposeOf;
  FMaxIdsCommand.DisposeOf;
  FPesquisaNomesCommand.DisposeOf;
  FAdoEditeCommand.DisposeOf;
  FAdoEditeArrayCommand.DisposeOf;
  FDiretorioExisteCommand.DisposeOf;
  FAtualizeEstoquePeriodoCommand.DisposeOf;
  FAtualizeEstoqueItemCommand.DisposeOf;
  FAtualizeFolhaTrabalhoCommand.DisposeOf;
  FAtualizeFolhaTrabalhoSelecaoCommand.DisposeOf;
  FAdoMySqlQueryCommand.DisposeOf;
  FAdoMySqlEditeCommand.DisposeOf;
  FDevolveParametrosCommand.DisposeOf;
  FListaTabelasExistentesCommand.DisposeOf;
  FAtividadeCLTPONTOCommand.DisposeOf;
  inherited;
end;

end.

