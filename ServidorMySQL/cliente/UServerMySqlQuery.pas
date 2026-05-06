//
// Created by the DataSnap proxy generator.
// 17/11/2012 05:31:33
//

unit UServerMySqlQuery;

interface

uses Data.DBXCommon, Data.DBXClient, Data.DBXDataSnap, Data.DBXJSON, DSProxy, Classes, System.SysUtils, Data.DB, Data.SqlExpr, Data.DBXDBReaders, Data.DBXJSONReflect;

type
  TServerMethods1Client = class(TDSAdminClient)
  private
    FAdoQueryCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function AdoQuery(strselect: string): TJSONArray;
  end;

implementation

function TServerMethods1Client.AdoQuery(strselect: string): TJSONArray;
begin
  if FAdoQueryCommand = nil then
  begin
    FAdoQueryCommand := FDBXConnection.CreateCommand;
    FAdoQueryCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAdoQueryCommand.Text := 'TServerMethods1.AdoQuery';
    FAdoQueryCommand.Prepare;
  end;
  FAdoQueryCommand.Parameters[0].Value.SetWideString(strselect);
  FAdoQueryCommand.ExecuteUpdate;
  Result := TJSONArray(FAdoQueryCommand.Parameters[1].Value.GetJSONValue(FInstanceOwner));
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
  inherited;
end;

end.

