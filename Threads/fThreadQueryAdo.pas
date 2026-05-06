unit fThreadQueryAdo;

interface

uses
  System.Classes, SysUtils, Datasnap.Provider, Datasnap.DBClient, Adodb,
  Data.DBXDataSnap
  //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON, ADOint,
  DSProxy, adoparsept, activex,System.JSON;

type
  TThreadQueryAdo = class(TThread)
    private
      fsqlstr: string;
      FSERVIDOR_IP: string;
      FUD_SERVER: String;
      FPATH_BASICO: string;
      // SqlConnection1: TSqlConnection;
     // FQuery: TAdoDataSet;
      Foarray: TJsonArray;
      FQuery: TAdoDataSet;
      { Private declarations }
    protected
      procedure Execute; override;
    public
       Terminou : Boolean;
      // const oSqlConnection:TSqlConnection;
      constructor create(const CreateSuspended: boolean; const Sqlstr: string;
        const SERVIDOR_IP: string; UD_SERVER: String; const PATH_BASICO: string;
        var oquery: TAdoDataSet);
  end;

  TServerMethods1Client_Thread = class(TDSAdminClient)
    private
      FAdoQueryCommand: TDBXCommand;
    public
      constructor create(ADBXConnection: TDBXConnection); overload;
      constructor create(ADBXConnection: TDBXConnection;
        AInstanceOwner: boolean); overload;
      destructor Destroy; override;
      function AdoQuery(diretorio: string; strselect: string; indexname: string)
        : TJsonArray;
  end;

implementation

{
  Important: Methods and properties of objects in visual components can only be
  used in a method called using Synchronize, for example,

  Synchronize(UpdateCaption);

  and UpdateCaption could look like,

  procedure TThreadQueryAdo.UpdateCaption;
  begin
  Form1.Caption := 'Updated in a thread';
  end;

  or

  Synchronize(
  procedure
  begin
  Form1.Caption := 'Updated in thread via an anonymous method'
  end
  )
  );

  where an anonymous method is passed.

  Similarly, the developer can call the Queue method with similar parameters as
  above, instead passing another TThread class as the first parameter, putting
  the calling thread in a queue with the other thread.

}

{ TThreadQueryAdo }

constructor TThreadQueryAdo.create(const CreateSuspended: boolean;
  const Sqlstr: string; const SERVIDOR_IP: string; UD_SERVER: String;
  const PATH_BASICO: string; var oquery: TAdoDataSet);
var
  i: integer;

begin
  fsqlstr := Sqlstr;
  FSERVIDOR_IP := SERVIDOR_IP;
  FPATH_BASICO := PATH_BASICO;
  FUD_SERVER := UD_SERVER;
//  FreeOnTerminate := true;
  FQuery := oquery;
  // SqlConnection1 := oSqlConnection;
  Foarray := TJsonArray.create;
  Terminou := false;
  inherited create(CreateSuspended);

end;

procedure TThreadQueryAdo.Execute;
var
  i: integer;
  ClassTeste: TServerMethods1Client_Thread;
  localquery: TAdoDataSet;
  jsonclass: ClassAdoParse;
  SqlConnection1: TSqlConnection;
begin
  NameThreadForDebugging('fThreadQueryAdo');
  SqlConnection1 := TSqlConnection.create(nil);
  SqlConnection1.DriverName := 'DataSnap';
  SqlConnection1.LoginPrompt := false;

    i := SQLCOnnection1.Params.IndexOfName('HostName');
  SQLCOnnection1.Params[i] := 'HostName='+FSERVIDOR_IP;



  i := SqlConnection1.Params.IndexOfName('CommunicationProtocol');
  SqlConnection1.Params[i] := 'CommunicationProtocol=http';

  i := SqlConnection1.Params.IndexOfName('Port');
  SqlConnection1.Params[i] := 'Port=3517';

  i := SqlConnection1.Params.IndexOfName('DSProxyPort');
  if i <> -1 then
    SqlConnection1.Params[i] := 'DSProxyPort=211'
  else
    SqlConnection1.Params.Add('DSProxyPort=211');

  SqlConnection1.KeepConnection := true;

  try
    SqlConnection1.Connected := true;
    ClassTeste := TServerMethods1Client_Thread.create
      (SqlConnection1.DBXConnection);
    Foarray := ClassTeste.AdoQuery(FUD_SERVER + FPATH_BASICO, fsqlstr, '');

    CoInitialize(nil);

    localquery := TAdoDataSet.create(nil);

    localquery := jsonclass.JSontoAdoDataSet(localquery, Foarray);

    Synchronize(
      procedure
      var
        i: integer;
      begin

        FQuery.RecordSet := nil;
        FQuery.FieldDefs.Clear;
        FQuery.Fields.Clear;
        for i := 0 to localquery.FieldDefs.Count - 1 do
          begin
            FQuery.FieldDefs.Add(localquery.FieldDefs[i].Name,localquery.FieldDefs[i].DataType,
                            localquery.FieldDefs[i].Size);
          
          end;
        FQuery.CreateDataSet;
        FQuery.RecordSet := localquery.RecordSet.Clone(adLockUnspecified);
      end);
    // localquery.Destroy;



  finally
    CoUninitialize();
    localquery.Destroy;
    Foarray.Destroy;
    Terminate();
    Terminou := true;
    //finished := true;
  end;



end;


{ TServerMethods1Client_Thread }

function TServerMethods1Client_Thread.AdoQuery(diretorio, strselect,
  indexname: string): TJsonArray;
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
  Result := TJsonArray(FAdoQueryCommand.Parameters[3].Value.GetJSONValue
    (FInstanceOwner));
end;

constructor TServerMethods1Client_Thread.create(ADBXConnection: TDBXConnection);
begin
  inherited create(ADBXConnection);
end;

{ constructor TServerMethods1Client_Thread.Create(ADBXConnection: TDBXConnection;
  AInstanceOwner: Boolean);
  begin

  end;
}
constructor TServerMethods1Client_Thread.create(ADBXConnection: TDBXConnection;
AInstanceOwner: boolean);
begin

end;

destructor TServerMethods1Client_Thread.Destroy;
begin
  FreeAndNil(FAdoQueryCommand);
  inherited;
end;


end.


