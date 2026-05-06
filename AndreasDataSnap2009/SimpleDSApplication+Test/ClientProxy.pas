// 
// Created by the DataSnap proxy generator.
// 

unit ClientProxy;

interface

uses DBXCommon, DBXJSON, Classes, SysUtils, DB, SqlExpr, DBXDBReaders;

type
  TCalculatorClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FSumCommand: TDBXCommand;
    FSubtractCommand: TDBXCommand;
    FMultiplyCommand: TDBXCommand;
    FDivideCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function Sum(a: Double; b: Double): Double;
    function Subtract(a: Double; b: Double): Double;
    function Multiply(a: Double; b: Double): Double;
    function Divide(a: Double; b: Double): Double;
  end;

implementation

function TCalculatorClient.Sum(a: Double; b: Double): Double;
begin
  if FSumCommand = nil then
  begin
    FSumCommand := FDBXConnection.CreateCommand;
    FSumCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FSumCommand.Text := 'TCalculator.Sum';
    FSumCommand.Prepare;
  end;
  FSumCommand.Parameters[0].Value.SetDouble(a);
  FSumCommand.Parameters[1].Value.SetDouble(b);
  FSumCommand.ExecuteUpdate;
  Result := FSumCommand.Parameters[2].Value.GetDouble;
end;

function TCalculatorClient.Subtract(a: Double; b: Double): Double;
begin
  if FSubtractCommand = nil then
  begin
    FSubtractCommand := FDBXConnection.CreateCommand;
    FSubtractCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FSubtractCommand.Text := 'TCalculator.Subtract';
    FSubtractCommand.Prepare;
  end;
  FSubtractCommand.Parameters[0].Value.SetDouble(a);
  FSubtractCommand.Parameters[1].Value.SetDouble(b);
  FSubtractCommand.ExecuteUpdate;
  Result := FSubtractCommand.Parameters[2].Value.GetDouble;
end;

function TCalculatorClient.Multiply(a: Double; b: Double): Double;
begin
  if FMultiplyCommand = nil then
  begin
    FMultiplyCommand := FDBXConnection.CreateCommand;
    FMultiplyCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FMultiplyCommand.Text := 'TCalculator.Multiply';
    FMultiplyCommand.Prepare;
  end;
  FMultiplyCommand.Parameters[0].Value.SetDouble(a);
  FMultiplyCommand.Parameters[1].Value.SetDouble(b);
  FMultiplyCommand.ExecuteUpdate;
  Result := FMultiplyCommand.Parameters[2].Value.GetDouble;
end;

function TCalculatorClient.Divide(a: Double; b: Double): Double;
begin
  if FDivideCommand = nil then
  begin
    FDivideCommand := FDBXConnection.CreateCommand;
    FDivideCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDivideCommand.Text := 'TCalculator.Divide';
    FDivideCommand.Prepare;
  end;
  FDivideCommand.Parameters[0].Value.SetDouble(a);
  FDivideCommand.Parameters[1].Value.SetDouble(b);
  FDivideCommand.ExecuteUpdate;
  Result := FDivideCommand.Parameters[2].Value.GetDouble;
end;


constructor TCalculatorClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TCalculatorClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TCalculatorClient.Destroy;
begin
  FreeAndNil(FSumCommand);
  FreeAndNil(FSubtractCommand);
  FreeAndNil(FMultiplyCommand);
  FreeAndNil(FDivideCommand);
  inherited;
end;

end.
