//
// Created by the DataSnap proxy generator.
//

unit DSClientProxy;

interface

uses DBXCommon, DBXJSONReflect, DBXJSON, Classes, SysUtils, Customer,
     DB, SqlExpr, DBXDBReaders;

type
  TUserClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FAddUserCommand: TDBXCommand;
    FIsValidUserCommand: TDBXCommand;
    FDisableUserCommand: TDBXCommand;
    FEnableUserCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    procedure AddUser(FirstLastName: string; Login: string; Password: string);
    function IsValidUser(Login: string; Password: string): Boolean;
    procedure DisableUser(Login: string);
    procedure EnableUser(Login: string);
  end;

  TEmployeeServerRDMClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
  end;

  TDSServerMethodsClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FGetServerDateTimeCommand: TDBXCommand;
    FExecuteJobCommand: TDBXCommand;
    FMVPCustomerCommand: TDBXCommand;
    FListofCustomerCommand: TDBXCommand;
    FListofDifferentTypesCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function GetServerDateTime: TDateTime;
    procedure ExecuteJob(JobId: Integer);
    function MVPCustomer: TJSONValue;
    function ListofCustomer: TJSONArray;
    function ListofDifferentTypes: TJSONArray;
  end;

  TDMMainServerModuleClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FIpAddressCommand: TDBXCommand;
    FServerComputerNameCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    function IpAddress: string;
    function ServerComputerName: string;
  end;

  TLookupServerRDMClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
  end;

  TDepartmentClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FDepartmentDefaultCommand: TDBXCommand;
    FDepartmentOrderByIDCommand: TDBXCommand;
    FDepartmentOrderByNameCommand: TDBXCommand;
    FOrderByFieldCommand: TDBXCommand;
    FGetDepartmentsOrderByCommand: TDBXCommand;
    FGetDepartmentsCommand: TDBXCommand;
    FInsertCommand: TDBXCommand;
    FInsertAsDBXReaderCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    procedure DepartmentDefault;
    procedure DepartmentOrderByID;
    procedure DepartmentOrderByName;
    function OrderByField: string;
    function GetDepartmentsOrderBy: TDBXReader;
    function GetDepartments: TDBXReader;
    function Insert(sParams: TParams): Boolean;
    function InsertAsDBXReader(sDbxParams: TDBXReader): Boolean;
  end;

  TDSServerBatchClient = class
  private
    FDBXConnection: TDBXConnection;
    FInstanceOwner: Boolean;
    FStartBackupCommand: TDBXCommand;
  public
    constructor Create(ADBXConnection: TDBXConnection); overload;
    constructor Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean); overload;
    destructor Destroy; override;
    procedure StartBackup(sMessage: TDBXCallback; sBackupFileName: string);
  end;

implementation

procedure TUserClient.AddUser(FirstLastName: string; Login: string; Password: string);
begin
  if FAddUserCommand = nil then
  begin
    FAddUserCommand := FDBXConnection.CreateCommand;
    FAddUserCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FAddUserCommand.Text := 'TUser.AddUser';
    FAddUserCommand.Prepare;
  end;
  FAddUserCommand.Parameters[0].Value.SetWideString(FirstLastName);
  FAddUserCommand.Parameters[1].Value.SetWideString(Login);
  FAddUserCommand.Parameters[2].Value.SetWideString(Password);
  FAddUserCommand.ExecuteUpdate;
end;

function TUserClient.IsValidUser(Login: string; Password: string): Boolean;
begin
  if FIsValidUserCommand = nil then
  begin
    FIsValidUserCommand := FDBXConnection.CreateCommand;
    FIsValidUserCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FIsValidUserCommand.Text := 'TUser.IsValidUser';
    FIsValidUserCommand.Prepare;
  end;
  FIsValidUserCommand.Parameters[0].Value.SetWideString(Login);
  FIsValidUserCommand.Parameters[1].Value.SetWideString(Password);
  FIsValidUserCommand.ExecuteUpdate;
  Result := FIsValidUserCommand.Parameters[2].Value.GetBoolean;
end;

procedure TUserClient.DisableUser(Login: string);
begin
  if FDisableUserCommand = nil then
  begin
    FDisableUserCommand := FDBXConnection.CreateCommand;
    FDisableUserCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDisableUserCommand.Text := 'TUser.DisableUser';
    FDisableUserCommand.Prepare;
  end;
  FDisableUserCommand.Parameters[0].Value.SetWideString(Login);
  FDisableUserCommand.ExecuteUpdate;
end;

procedure TUserClient.EnableUser(Login: string);
begin
  if FEnableUserCommand = nil then
  begin
    FEnableUserCommand := FDBXConnection.CreateCommand;
    FEnableUserCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FEnableUserCommand.Text := 'TUser.EnableUser';
    FEnableUserCommand.Prepare;
  end;
  FEnableUserCommand.Parameters[0].Value.SetWideString(Login);
  FEnableUserCommand.ExecuteUpdate;
end;

constructor TUserClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TUserClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TUserClient.Destroy;
begin
  FreeAndNil(FAddUserCommand);
  FreeAndNil(FIsValidUserCommand);
  FreeAndNil(FDisableUserCommand);
  FreeAndNil(FEnableUserCommand);
  inherited;
end;


constructor TEmployeeServerRDMClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TEmployeeServerRDMClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TEmployeeServerRDMClient.Destroy;
begin
  inherited;
end;

function TDSServerMethodsClient.GetServerDateTime: TDateTime;
begin
  if FGetServerDateTimeCommand = nil then
  begin
    FGetServerDateTimeCommand := FDBXConnection.CreateCommand;
    FGetServerDateTimeCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FGetServerDateTimeCommand.Text := 'TDSServerMethods.GetServerDateTime';
    FGetServerDateTimeCommand.Prepare;
  end;
  FGetServerDateTimeCommand.ExecuteUpdate;
  Result := FGetServerDateTimeCommand.Parameters[0].Value.AsDateTime;
end;

procedure TDSServerMethodsClient.ExecuteJob(JobId: Integer);
begin
  if FExecuteJobCommand = nil then
  begin
    FExecuteJobCommand := FDBXConnection.CreateCommand;
    FExecuteJobCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FExecuteJobCommand.Text := 'TDSServerMethods.ExecuteJob';
    FExecuteJobCommand.Prepare;
  end;
  FExecuteJobCommand.Parameters[0].Value.SetInt32(JobId);
  FExecuteJobCommand.ExecuteUpdate;
end;

function TDSServerMethodsClient.MVPCustomer: TJSONValue;
begin
  if FMVPCustomerCommand = nil then
  begin
    FMVPCustomerCommand := FDBXConnection.CreateCommand;
    FMVPCustomerCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FMVPCustomerCommand.Text := 'TDSServerMethods.MVPCustomer';
    FMVPCustomerCommand.Prepare;
  end;
  FMVPCustomerCommand.ExecuteUpdate;
  Result := TJSONValue(FMVPCustomerCommand.Parameters[0].Value.GetJSONValue(FInstanceOwner));
end;

function TDSServerMethodsClient.ListofCustomer: TJSONArray;
begin
  if FListofCustomerCommand = nil then
  begin
    FListofCustomerCommand := FDBXConnection.CreateCommand;
    FListofCustomerCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FListofCustomerCommand.Text := 'TDSServerMethods.ListofCustomer';
    FListofCustomerCommand.Prepare;
  end;
  FListofCustomerCommand.ExecuteUpdate;
  Result := TJSONArray(FListofCustomerCommand.Parameters[0].Value.GetJSONValue(FInstanceOwner));
end;

function TDSServerMethodsClient.ListofDifferentTypes: TJSONArray;
begin
  if FListofDifferentTypesCommand = nil then
  begin
    FListofDifferentTypesCommand := FDBXConnection.CreateCommand;
    FListofDifferentTypesCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FListofDifferentTypesCommand.Text := 'TDSServerMethods.ListofDifferentTypes';
    FListofDifferentTypesCommand.Prepare;
  end;
  FListofDifferentTypesCommand.ExecuteUpdate;
  Result := TJSONArray(FListofDifferentTypesCommand.Parameters[0].Value.GetJSONValue(FInstanceOwner));
end;


constructor TDSServerMethodsClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TDSServerMethodsClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TDSServerMethodsClient.Destroy;
begin
  FreeAndNil(FGetServerDateTimeCommand);
  FreeAndNil(FExecuteJobCommand);
  FreeAndNil(FMVPCustomerCommand);
  FreeAndNil(FListofCustomerCommand);
  FreeAndNil(FListofDifferentTypesCommand);
  inherited;
end;

function TDMMainServerModuleClient.IpAddress: string;
begin
  if FIpAddressCommand = nil then
  begin
    FIpAddressCommand := FDBXConnection.CreateCommand;
    FIpAddressCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FIpAddressCommand.Text := 'TDMMainServerModule.IpAddress';
    FIpAddressCommand.Prepare;
  end;
  FIpAddressCommand.ExecuteUpdate;
  Result := FIpAddressCommand.Parameters[0].Value.GetWideString;
end;

function TDMMainServerModuleClient.ServerComputerName: string;
begin
  if FServerComputerNameCommand = nil then
  begin
    FServerComputerNameCommand := FDBXConnection.CreateCommand;
    FServerComputerNameCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FServerComputerNameCommand.Text := 'TDMMainServerModule.ServerComputerName';
    FServerComputerNameCommand.Prepare;
  end;
  FServerComputerNameCommand.ExecuteUpdate;
  Result := FServerComputerNameCommand.Parameters[0].Value.GetWideString;
end;


constructor TDMMainServerModuleClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TDMMainServerModuleClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TDMMainServerModuleClient.Destroy;
begin
  FreeAndNil(FIpAddressCommand);
  FreeAndNil(FServerComputerNameCommand);
  inherited;
end;


constructor TLookupServerRDMClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TLookupServerRDMClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TLookupServerRDMClient.Destroy;
begin
  inherited;
end;

procedure TDepartmentClient.DepartmentDefault;
begin
  if FDepartmentDefaultCommand = nil then
  begin
    FDepartmentDefaultCommand := FDBXConnection.CreateCommand;
    FDepartmentDefaultCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDepartmentDefaultCommand.Text := 'TDepartment.DepartmentDefault';
    FDepartmentDefaultCommand.Prepare;
  end;
  FDepartmentDefaultCommand.ExecuteUpdate;
end;

procedure TDepartmentClient.DepartmentOrderByID;
begin
  if FDepartmentOrderByIDCommand = nil then
  begin
    FDepartmentOrderByIDCommand := FDBXConnection.CreateCommand;
    FDepartmentOrderByIDCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDepartmentOrderByIDCommand.Text := 'TDepartment.DepartmentOrderByID';
    FDepartmentOrderByIDCommand.Prepare;
  end;
  FDepartmentOrderByIDCommand.ExecuteUpdate;
end;

procedure TDepartmentClient.DepartmentOrderByName;
begin
  if FDepartmentOrderByNameCommand = nil then
  begin
    FDepartmentOrderByNameCommand := FDBXConnection.CreateCommand;
    FDepartmentOrderByNameCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FDepartmentOrderByNameCommand.Text := 'TDepartment.DepartmentOrderByName';
    FDepartmentOrderByNameCommand.Prepare;
  end;
  FDepartmentOrderByNameCommand.ExecuteUpdate;
end;

function TDepartmentClient.OrderByField: string;
begin
  if FOrderByFieldCommand = nil then
  begin
    FOrderByFieldCommand := FDBXConnection.CreateCommand;
    FOrderByFieldCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FOrderByFieldCommand.Text := 'TDepartment.OrderByField';
    FOrderByFieldCommand.Prepare;
  end;
  FOrderByFieldCommand.ExecuteUpdate;
  Result := FOrderByFieldCommand.Parameters[0].Value.GetWideString;
end;

function TDepartmentClient.GetDepartmentsOrderBy: TDBXReader;
begin
  if FGetDepartmentsOrderByCommand = nil then
  begin
    FGetDepartmentsOrderByCommand := FDBXConnection.CreateCommand;
    FGetDepartmentsOrderByCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FGetDepartmentsOrderByCommand.Text := 'TDepartment.GetDepartmentsOrderBy';
    FGetDepartmentsOrderByCommand.Prepare;
  end;
  FGetDepartmentsOrderByCommand.ExecuteUpdate;
  Result := FGetDepartmentsOrderByCommand.Parameters[0].Value.GetDBXReader(FInstanceOwner);
end;

function TDepartmentClient.GetDepartments: TDBXReader;
begin
  if FGetDepartmentsCommand = nil then
  begin
    FGetDepartmentsCommand := FDBXConnection.CreateCommand;
    FGetDepartmentsCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FGetDepartmentsCommand.Text := 'TDepartment.GetDepartments';
    FGetDepartmentsCommand.Prepare;
  end;
  FGetDepartmentsCommand.ExecuteUpdate;
  Result := FGetDepartmentsCommand.Parameters[0].Value.GetDBXReader(FInstanceOwner);
end;

function TDepartmentClient.Insert(sParams: TParams): Boolean;
begin
  if FInsertCommand = nil then
  begin
    FInsertCommand := FDBXConnection.CreateCommand;
    FInsertCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FInsertCommand.Text := 'TDepartment.Insert';
    FInsertCommand.Prepare;
  end;
  FInsertCommand.Parameters[0].Value.SetDBXReader(TDBXParamsReader.Create(sParams, FInstanceOwner), True);
  FInsertCommand.ExecuteUpdate;
  Result := FInsertCommand.Parameters[1].Value.GetBoolean;
end;

function TDepartmentClient.InsertAsDBXReader(sDbxParams: TDBXReader): Boolean;
begin
  if FInsertAsDBXReaderCommand = nil then
  begin
    FInsertAsDBXReaderCommand := FDBXConnection.CreateCommand;
    FInsertAsDBXReaderCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FInsertAsDBXReaderCommand.Text := 'TDepartment.InsertAsDBXReader';
    FInsertAsDBXReaderCommand.Prepare;
  end;
  FInsertAsDBXReaderCommand.Parameters[0].Value.SetDBXReader(sDbxParams, FInstanceOwner);
  FInsertAsDBXReaderCommand.ExecuteUpdate;
  Result := FInsertAsDBXReaderCommand.Parameters[1].Value.GetBoolean;
end;

constructor TDepartmentClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TDepartmentClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TDepartmentClient.Destroy;
begin
  FreeAndNil(FDepartmentDefaultCommand);
  FreeAndNil(FDepartmentOrderByIDCommand);
  FreeAndNil(FDepartmentOrderByNameCommand);
  FreeAndNil(FOrderByFieldCommand);
  FreeAndNil(FGetDepartmentsOrderByCommand);
  FreeAndNil(FGetDepartmentsCommand);
  FreeAndNil(FInsertCommand);
  FreeAndNil(FInsertAsDBXReaderCommand);
  inherited;
end;

procedure TDSServerBatchClient.StartBackup(sMessage: TDBXCallback; sBackupFileName: string);
begin
  if FStartBackupCommand = nil then
  begin
    FStartBackupCommand := FDBXConnection.CreateCommand;
    FStartBackupCommand.CommandType := TDBXCommandTypes.DSServerMethod;
    FStartBackupCommand.Text := 'TDSServerBatch.StartBackup';
    FStartBackupCommand.Prepare;
  end;
  FStartBackupCommand.Parameters[0].Value.SetCallbackValue(sMessage);
  FStartBackupCommand.Parameters[1].Value.SetWideString(sBackupFileName);
  FStartBackupCommand.ExecuteUpdate;
end;


constructor TDSServerBatchClient.Create(ADBXConnection: TDBXConnection);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := True;
end;


constructor TDSServerBatchClient.Create(ADBXConnection: TDBXConnection; AInstanceOwner: Boolean);
begin
  inherited Create;
  if ADBXConnection = nil then
    raise EInvalidOperation.Create('Connection cannot be nil.  Make sure the connection has been opened.');
  FDBXConnection := ADBXConnection;
  FInstanceOwner := AInstanceOwner;
end;


destructor TDSServerBatchClient.Destroy;
begin
  FreeAndNil(FStartBackupCommand);
  inherited;
end;

end.

