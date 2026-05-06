//
// Created by the DataSnap proxy generator.
//

unit lclientproxy;

interface

uses DBXCommon, DBXJSON, Classes, SysUtils, DB, SqlExpr, DBXDBReaders;

type
  TCallbacksServerModuleClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FInvokeCallbackCommand: TDBXCommand;
    FOutProcessImageCommand: TDBXCommand;
    FRetProcessImageCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    //function InvokeCallback(Args: TDBXCallback; LStream: TStream; StreamSize: Int64): string;
    //procedure OutProcessImage(Args: TDBXCallback; LStream: TStream; out OutStream: TStream);
    function RetProcessImage(Args: TDBXCallback; LStream: TStream): TStream;
  end;

implementation

{function TCallbacksServerModuleClient.InvokeCallback(Args: TDBXCallback; LStream: TStream; StreamSize: Int64): string;
begin
  if FInvokeCallbackCommand = nil then
  begin
    FInvokeCallbackCommand := FDBXConnection.CreateCommand;
    FInvokeCallbackCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FInvokeCallbackCommand.Text := 'TCallbacksServerModule.InvokeCallback';
    FInvokeCallbackCommand.Prepare;
  end;
  FInvokeCallbackCommand.Parameters[0].Value.SetCallbackValue(Args);
  FInvokeCallbackCommand.Parameters[1].Value.SetStream(LStream, FInstanceOwner);
  FInvokeCallbackCommand.Parameters[2].Value.SetInt64(StreamSize);
  FInvokeCallbackCommand.ExecuteUpdate;
  Result := FInvokeCallbackCommand.Parameters[3].Value.GetWideString;
end;
 }
{procedure TCallbacksServerModuleClient.OutProcessImage(Args: TDBXCallback; LStream: TStream; out OutStream: TStream);
begin
  if FOutProcessImageCommand = nil then
  begin
    FOutProcessImageCommand := FDBXConnection.CreateCommand;
    FOutProcessImageCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FOutProcessImageCommand.Text := 'TCallbacksServerModule.OutProcessImage';
    FOutProcessImageCommand.Prepare;
  end;
  FOutProcessImageCommand.Parameters[0].Value.SetCallbackValue(Args);
  FOutProcessImageCommand.Parameters[1].Value.SetStream(LStream, FInstanceOwner);
  FOutProcessImageCommand.ExecuteUpdate;
  OutStream := FOutProcessImageCommand.Parameters[2].Value.GetStream(FInstanceOwner);
end;
 }
function TCallbacksServerModuleClient.RetProcessImage(Args: TDBXCallback; LStream: TStream): TStream;
begin
  if FRetProcessImageCommand = nil then
  begin
    FRetProcessImageCommand := FDBXConnection.CreateCommand;
    FRetProcessImageCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FRetProcessImageCommand.Text := 'TCallbacksServerModule.RetProcessImage';
    FRetProcessImageCommand.Prepare;
  end;
  FRetProcessImageCommand.Parameters[0].Value.SetCallbackValue(Args);
  FRetProcessImageCommand.Parameters[1].Value.SetStream(LStream, FInstanceOwner);
  FRetProcessImageCommand.ExecuteUpdate;
  Result := FRetProcessImageCommand.Parameters[2].Value.GetStream(FInstanceOwner);
end;


constructor TCallbacksServerModuleClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
FInstanceOwner := True;
end;


constructor TCallbacksServerModuleClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
FInstanceOwner := AInstanceOwner;
end;


destructor TCallbacksServerModuleClient.Destroy;
begin
  FreeAndNil(FInvokeCallbackCommand);
  FreeAndNil(FOutProcessImageCommand);
  FreeAndNil(FRetProcessImageCommand);
  inherited;
end;

end.
