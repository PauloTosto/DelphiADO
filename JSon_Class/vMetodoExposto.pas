//
// Created by the DataSnap proxy generator.
// 01/12/2012 14:11:25
//

unit vMetodoExposto;

interface

uses Data.DBXCommon, Data.DBXClient, Data.DBXDataSnap, Data.DBXJSON, DSProxy, Classes, System.SysUtils, Data.DB, Data.SqlExpr, Data.DBXDBReaders, Data.DBXJSONReflect;

type
  TServerMethods1Client = class(TDSAdminClient)
  private
    FAdoQueryCommand: TDBXCommand;
    FMaxIdsCommand: TDBXCommand;
    FPesquisaNomesCommand: TDBXCommand;
    FAdoEditeCommand: TDBXCommand;
    FDiretorioExisteCommand: TDBXCommand;
    FAtualizeEstoqueServerCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function AdoQuery(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function MaxIds(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function PesquisaNomes(diretorio: string; strselect: string; indexname: string): TJSONArray;
    function AdoEdite(diretorio: string; strselect: string): TJSONValue;
    function DiretorioExiste(diretorio: string): TJSONValue;
    function AtualizeEstoqueServer(tdata1: TDateTime; tdata2: TDateTime; diretorio: string): TJSONArray;
  end;

implementation

function TServerMethods1Client.AdoQuery(diretorio: string; strselect: string; indexname: string): TJSONArray;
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

function TServerMethods1Client.MaxIds(diretorio: string; strselect: string; indexname: string): TJSONArray;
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

function TServerMethods1Client.PesquisaNomes(diretorio: string; strselect: string; indexname: string): TJSONArray;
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

function TServerMethods1Client.AdoEdite(diretorio: string; strselect: string): TJSONValue;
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
  Result := TJSONValue(FAdoEditeCommand.Parameters[2].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.DiretorioExiste(diretorio: string): TJSONValue;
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
  Result := TJSONValue(FDiretorioExisteCommand.Parameters[1].Value.GetJSONValue(FInstanceOwner));
end;

function TServerMethods1Client.AtualizeEstoqueServer(tdata1: TDateTime; tdata2: TDateTime; diretorio: string): TJSONArray;
begin
  if FAtualizeEstoqueServerCommand = nil then
  begin
    FAtualizeEstoqueServerCommand := FDBXConnection.CreateCommand;
    FAtualizeEstoqueServerCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAtualizeEstoqueServerCommand.Text := 'TServerMethods1.AtualizeEstoqueServer';
    FAtualizeEstoqueServerCommand.Prepare;
  end;
  FAtualizeEstoqueServerCommand.Parameters[0].Value.AsDateTime := tdata1;
  FAtualizeEstoqueServerCommand.Parameters[1].Value.AsDateTime := tdata2;
  FAtualizeEstoqueServerCommand.Parameters[2].Value.SetWideString(diretorio);
  FAtualizeEstoqueServerCommand.ExecuteUpdate;
  Result := TJSONArray(FAtualizeEstoqueServerCommand.Parameters[3].Value.GetJSONValue(FInstanceOwner));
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
  FreeAndNil(FAdoQueryCommand);
  FreeAndNil(FMaxIdsCommand);
  FreeAndNil(FPesquisaNomesCommand);
  FreeAndNil(FAdoEditeCommand);
  FreeAndNil(FDiretorioExisteCommand);
  FreeAndNil(FAtualizeEstoqueServerCommand);
  inherited;
end;

end.

