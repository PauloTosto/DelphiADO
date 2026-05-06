//
// Created by the DataSnap proxy generator.
// 13/11/2012 08:07:53
//

unit UServerAdoQuery;

interface

uses Data.DBXCommon, Data.DBXClient, Data.DBXDataSnap, Data.DBXJSON, DSProxy, Classes, System.SysUtils, Data.DB, Data.SqlExpr, Data.DBXDBReaders, Data.Win.ADODB, Data.DBXJSONReflect;

type
  TServerMethods1Client = class(TDSAdminClient)
  private
    FEchoStringCommand: TDBXCommand;
    FReverseStringCommand: TDBXCommand;
    FAdoQueryCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function EchoString(Value: string): string;
    function ReverseString(Value: string): string;
    function AdoQuery(strselect: string): TADODataSet;
  end;

  TClsTesteClient = class(TDSAdminClient)
  private
    FSomarCommand: TDBXCommand;
    FAdoQueryCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function Somar(A: Double; B: Double): Double;
    function AdoQuery(strselect: string): string;
  end;

implementation

function TServerMethods1Client.EchoString(Value: string): string;
begin
  if FEchoStringCommand = nil then
  begin
    FEchoStringCommand := FDBXConnection.CreateCommand;
    FEchoStringCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FEchoStringCommand.Text := 'TServerMethods1.EchoString';
    FEchoStringCommand.Prepare;
  end;
  FEchoStringCommand.Parameters[0].Value.SetWideString(Value);
  FEchoStringCommand.ExecuteUpdate;
  Result := FEchoStringCommand.Parameters[1].Value.GetWideString;
end;

function TServerMethods1Client.ReverseString(Value: string): string;
begin
  if FReverseStringCommand = nil then
  begin
    FReverseStringCommand := FDBXConnection.CreateCommand;
    FReverseStringCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FReverseStringCommand.Text := 'TServerMethods1.ReverseString';
    FReverseStringCommand.Prepare;
  end;
  FReverseStringCommand.Parameters[0].Value.SetWideString(Value);
  FReverseStringCommand.ExecuteUpdate;
  Result := FReverseStringCommand.Parameters[1].Value.GetWideString;
end;

function TServerMethods1Client.AdoQuery(strselect: string): TADODataSet;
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
  if not FAdoQueryCommand.Parameters[1].Value.IsNull then
  begin
    FUnMarshal := TDBXClientCommand(FAdoQueryCommand.Parameters[1].ConnectionHandler).GetJSONUnMarshaler;
    try
      Result := TADODataSet(FUnMarshal.UnMarshal(FAdoQueryCommand.Parameters[1].Value.GetJSONValue(True)));
      if FInstanceOwner then
        FAdoQueryCommand.FreeOnExecute(Result);
    finally
      FreeAndNil(FUnMarshal)
    end
  end
  else
    Result := nil;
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
  FreeAndNil(FEchoStringCommand);
  FreeAndNil(FReverseStringCommand);
  FreeAndNil(FAdoQueryCommand);
  inherited;
end;

function TClsTesteClient.Somar(A: Double; B: Double): Double;
begin
  if FSomarCommand = nil then
  begin
    FSomarCommand := FDBXConnection.CreateCommand;
    FSomarCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FSomarCommand.Text := 'TClsTeste.Somar';
    FSomarCommand.Prepare;
  end;
  FSomarCommand.Parameters[0].Value.SetDouble(A);
  FSomarCommand.Parameters[1].Value.SetDouble(B);
  FSomarCommand.ExecuteUpdate;
  Result := FSomarCommand.Parameters[2].Value.GetDouble;
end;

function TClsTesteClient.AdoQuery(strselect: string): string;
begin
  if FAdoQueryCommand = nil then
  begin
    FAdoQueryCommand := FDBXConnection.CreateCommand;
    FAdoQueryCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAdoQueryCommand.Text := 'TClsTeste.AdoQuery';
    FAdoQueryCommand.Prepare;
  end;
  FAdoQueryCommand.Parameters[0].Value.SetWideString(strselect);
  FAdoQueryCommand.ExecuteUpdate;
  Result := FAdoQueryCommand.Parameters[1].Value.GetWideString;
end;


constructor TClsTesteClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create(ADBXConnection);
end;


constructor TClsTesteClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create(ADBXConnection, AInstanceOwner);
end;


destructor TClsTesteClient.Destroy;
begin
  FreeAndNil(FSomarCommand);
  FreeAndNil(FAdoQueryCommand);
  inherited;
end;

end.
