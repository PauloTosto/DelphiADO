unit ServerContainer;

interface

uses SysUtils, Classes, DSCommonServer, DSTCPServerTransport, DSServer,
  WideStrings, FMTBcd, DB, SqlExpr, Provider, DBClient, Dialogs,
  Generics.Collections, DbxDatasnap, DBXInterbase, User, DBXTransport,
  EmployeeRDM, MethodsServerModule, MainServerModule, DbxCompressionFilter;

type
  TDMServerContainer = class(TDataModule)
    MyDSServer: TDSServer;
    MyDSTCPServerTransport: TDSTCPServerTransport;
    DSSCUser: TDSServerClass;
    DSEmployeeRDM: TDSServerClass;
    DSServerMethods: TDSServerClass;
    DataSnap_Server_Log: TSQLConnection;
    SqlLOG: TSQLDataSet;
    SqlLOGIP_ADDRESS: TWideStringField;
    SqlLOGEVENT: TWideStringField;
    SqlLOGCREATED: TSQLTimeStampField;
    SQLLocalDSServer: TSQLConnection;
    DSMainServerModule: TDSServerClass;
    Employee: TSQLConnection;
    DSLookupRDM: TDSServerClass;
    DSSDepartament: TDSServerClass;
    DSServerBatch: TDSServerClass;
    procedure DSSCUserGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DSServerMethodsGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DSEmployeeRDMGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DSEmployeeRDMCreateInstance(DSCreateInstanceEventObject
        : TDSCreateInstanceEventObject);
    procedure MyDSServerConnect(DSConnectEventObject: TDSConnectEventObject);
    procedure MyDSServerDisconnect(DSConnectEventObject: TDSConnectEventObject);
    procedure DSSCUserCreatereInstance(DSCreateInstanceEventObject
        : TDSCreateInstanceEventObject);
    procedure DSSCUserDestroyInstance(DSDestroyInstanceEventObject
        : TDSDestroyInstanceEventObject);
    procedure MyDSServerError(DSErrorEventObject: TDSErrorEventObject);
    procedure DSMainServerModuleGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DataModuleCreate(Sender: TObject);
    procedure DSLookupRDMGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DSSDepartamentGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure DataModuleDestroy(Sender: TObject);
    procedure DSServerBatchGetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);

  private
    { Private declarations }
    User: TUser;
    ConnectionList: TDictionary<String, TUser>;
    procedure LogEvent(Event: String; ChannelInfo: TDBXChannelInfo); overload;
    procedure LogEvent(Event: String; Error: String); overload;

  public
    { Public declarations }
    procedure StartServer(port: Integer);
    procedure Shutdown;
    function GetEmployeeDBName: String;
    function GetLogDBName: String;
  end;

var
  DMServerContainer: TDMServerContainer;

implementation

uses DBXMetadataHelper, DSServerLogDB, LookupRDM, Department, DebugHelper,
  ServerBatch;
{$R *.dfm}

procedure TDMServerContainer.DataModuleCreate(Sender: TObject);
begin
  DataSnap_Server_Log.Params.Values['Database'] :=
    GetDatabaseDirectory + DB_NAME;
  ConnectionList := TDictionary<String, TUser>.Create;
end;

procedure TDMServerContainer.DataModuleDestroy(Sender: TObject);
begin
  if Assigned(User) then
    FreeAndNil(User);

end;

procedure TDMServerContainer.DSEmployeeRDMCreateInstance
  (DSCreateInstanceEventObject: TDSCreateInstanceEventObject);
begin
  // EmployeeServerRDM := TEmployeeServerRDM.Create(Self);
end;

procedure TDMServerContainer.DSEmployeeRDMGetClass
  (DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
  PersistentClass := TEmployeeServerRDM;
end;

procedure TDMServerContainer.DSLookupRDMGetClass(DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
  PersistentClass := TLookupServerRDM;
end;

procedure TDMServerContainer.DSMainServerModuleGetClass
  (DSServerClass: TDSServerClass; var PersistentClass: TPersistentClass);
begin
  PersistentClass := TDMMainServerModule;
end;

procedure TDMServerContainer.DSSCUserCreatereInstance
  (DSCreateInstanceEventObject: TDSCreateInstanceEventObject);
begin
  if not Assigned(User) then
  begin
    User := TUser.Create;
    TDebuggerHelper.LogDebug('Create a TUser instance');
  end
  else
    TDebuggerHelper.LogDebug('TUser already exist');
  DSCreateInstanceEventObject.ServerClassInstance := User;
end;

procedure TDMServerContainer.DSSCUserDestroyInstance
  (DSDestroyInstanceEventObject: TDSDestroyInstanceEventObject);
begin

  // TDebugerHelper.LogDebug('TUser destroyed');
end;

procedure TDMServerContainer.DSSCUserGetClass(DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
  PersistentClass := TUser;

end;

procedure TDMServerContainer.DSSDepartamentGetClass
  (DSServerClass: TDSServerClass; var PersistentClass: TPersistentClass);
begin
  PersistentClass := TDepartment;
end;

procedure TDMServerContainer.DSServerBatchGetClass
  (DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
  PersistentClass := TDSServerBatch;
end;

procedure TDMServerContainer.DSServerMethodsGetClass
  (DSServerClass: TDSServerClass; var PersistentClass: TPersistentClass);
begin
  PersistentClass := TDSServerMethods;
end;

function TDMServerContainer.GetEmployeeDBName: String;
begin
  Result := DMServerContainer.Employee.Params.Values['Database']
end;

function TDMServerContainer.GetLogDBName: String;
begin
  Result := DMServerContainer.DataSnap_Server_Log.Params.Values['Database']
end;

procedure TDMServerContainer.LogEvent(Event, Error: String);
begin
  SqlLOG.ParamByName('IP_ADDRESS').AsString := 'Undefined';
  SqlLOG.ParamByName('Event').AsString := Copy(Event + Error, 1, 50);
  SqlLOG.ExecSQL();
  // DMMainServerModule.CDSLog.Refresh;
end;

procedure TDMServerContainer.LogEvent(Event: String;
  ChannelInfo: TDBXChannelInfo);
begin

  SqlLOG.ParamByName('IP_ADDRESS').AsString := ChannelInfo.Info;
  SqlLOG.ParamByName('Event').AsString := Event;
  SqlLOG.ExecSQL();
  // DMMainServerModule.CDSLog.Refresh;

end;

procedure TDMServerContainer.MyDSServerConnect
  (DSConnectEventObject: TDSConnectEventObject);
var
  userConn: TUser;
  login, password: String;
begin
  LogEvent('Connect', DSConnectEventObject.ChannelInfo);
  LogEvent('Properties',
    DSConnectEventObject.ConnectProperties.Properties.Text);

  // App := DSConnectEventObject.ConnectProperties.Properties.Values['AppUser'];
  With DSConnectEventObject.ConnectProperties do
  begin
    login := Properties.Values['DSAuthenticationUser'];
    password := Properties.Values['DSAuthenticationPassword'];
  end;

  userConn := TUser.Create;
  try

    if not userConn.IsValidUser(login, password) then
      raise Exception.Create('Invalid Login/Password');

  finally
    userConn.Free;
  end;

end;

procedure TDMServerContainer.MyDSServerDisconnect
  (DSConnectEventObject: TDSConnectEventObject);
begin
  // LogEvent('Disconnect', DSConnectEventObject.ChannelInfo);
end;

procedure TDMServerContainer.MyDSServerError
  (DSErrorEventObject: TDSErrorEventObject);
begin
  LogEvent('Error', DSErrorEventObject.Error.Message);
end;

procedure TDMServerContainer.Shutdown;
begin
  MyDSServer.Stop;
end;

procedure TDMServerContainer.StartServer(port: Integer);
// var
// i : integer;
begin
  // i := MyDSTCPServerTransport.Filters.AddFilter('EncryptionFilter');
  // MyDSTCPServerTransport.Filters.GetFilter(i).SetParameterValue
  // ('Key', '1');
  MyDSTCPServerTransport.port := port;
  MyDSServer.Start;

end;

end.
