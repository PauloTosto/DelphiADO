unit fThreadAtividade;

interface

uses
  System.Classes, adodb, activex, fAtividade_cltponto, funcoes_trab_cliente, DB,
  Datasnap.Provider, Datasnap.DBClient,
  Data.DBXDataSnap //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON, ADOint,
  DSProxy, adoparsept, fThreadQueryAdo,System.JSON;

type
  TThreadAtividade = class(TThread)
    adogeral: TadoDataSet;
    adoatividade: TadoDataSet;
    ListaCodigo: TStrings;
    protected
      procedure Execute; override;
    public
       Terminou : Boolean;
      // const oSqlConnection:TSqlConnection;
      constructor create(const CreateSuspended: boolean;
        var adogeralcli, adoatividadecli: TadoDataSet; oListaCodigo: TStrings);

  end;

  TThreadPesquisa_Atividade = class(TThread)

    fsqlstr: string;
    FSERVIDOR_IP: string;
    FUD_SERVER: String;
    FPATH_BASICO: string;
    adoatividade: TadoDataSet;
    ListaCodigo: TStrings;
    protected
      procedure Execute; override;
    public
       Terminou : Boolean;
      // const oSqlConnection:TSqlConnection;
      constructor create(const CreateSuspended: boolean; const Sqlstr: string;
        const SERVIDOR_IP: string; UD_SERVER: String; const PATH_BASICO: string;
        var adoatividadecli: TadoDataSet; oListaCodigo: TStrings);

  end;

implementation

uses fnovofiltrotrab;

{
  Important: Methods and properties of objects in visual components can only be
  used in a method called using Synchronize, for example,

  Synchronize(UpdateCaption);

  and UpdateCaption could look like,

  procedure TThreadAtividade.UpdateCaption;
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

{ TThreadAtividade }

constructor TThreadAtividade.create(const CreateSuspended: boolean;
  var adogeralcli, adoatividadecli: TadoDataSet; oListaCodigo: TStrings);
begin

  adogeral := adogeralcli;
  adoatividade := adoatividadecli;
  ListaCodigo := oListaCodigo;

//  Self.FreeOnTerminate := true;
  Terminou := false;
  inherited create(CreateSuspended);

end;

procedure TThreadAtividade.Execute;
begin
  NameThreadForDebugging('fThreadAtividade');
  { Place thread code here }
  try
  CoInitialize(nil);
  Synchronize(
    procedure
    var
      i: integer;
      DiaCodigo: TDiaCodigoExt;

    begin


      adogeral.First;
      while not adogeral.eof do
        begin
          if Self.Terminated then
            begin
              Break;
              // Close;
              CoUnInitialize();
              Exit;
            end;

          adoatividade.Insert;
          for i := 0 to adogeral.FieldCount - 1 do
            begin
              if (adoatividade.FieldDefs.IndexOf(adogeral.Fields[i]
                .DisplayName) < 0) then
                continue;
              if (adogeral.Fields[i].FieldKind = fkdata) then
                begin
                  if (adogeral.Fields[i].DataType = ftstring) then
                    adoatividade.fieldbyname(adogeral.Fields[i].DisplayName)
                      .asString := adogeral.Fields[i].asString
                  else
                    adoatividade.fieldbyname(adogeral.Fields[i].DisplayName)
                      .Value := adogeral.Fields[i].Value;
                end;
            end;
          // frmfiltrotrab.UpdateStatus(adoAtividade.RecordCount);
          DiaCodigo := RetornePonto(adogeral, ListaCodigo);
          if DiaCodigo.Inicio <> 0 then
             adoatividade.fieldbyname('INICIO').AsDateTime :=DiaCodigo.Inicio;
          if DiaCodigo.Fim <> 0 then
             adoatividade.fieldbyname('FIM').AsDateTime :=DiaCodigo.Fim;
          adoatividade.fieldbyname('DIARIAS').AsFloat := DiaCodigo.Diarias;
          adoatividade.fieldbyname('Horas_extra').AsFloat := DiaCodigo.HorasFe +
            DiaCodigo.Horas50;
          adoatividade.fieldbyname('Horas_Efetiva').AsFloat :=
            DiaCodigo.Horas_Efetivas;
          adoatividade.Post;
          adogeral.next;
        end;
      adogeral.First;
      adoatividade.First;
    end);

   finally
     CoUnInitialize();
     Terminate();
     Terminou := true;
    end;

end;

{ TThreadPesquisa_Atividade }

constructor TThreadPesquisa_Atividade.create(const CreateSuspended: boolean;
const Sqlstr, SERVIDOR_IP: string; UD_SERVER: String; const PATH_BASICO: string;
var adoatividadecli: TadoDataSet; oListaCodigo: TStrings);
begin
  fsqlstr := Sqlstr;
  FSERVIDOR_IP := SERVIDOR_IP;
  FPATH_BASICO := PATH_BASICO;
  FUD_SERVER := UD_SERVER;
 // Self.FreeOnTerminate := true;
  adoatividade := adoatividadecli;
  ListaCodigo := oListaCodigo;

 // Self.FreeOnTerminate := true;
   Terminou := false;

  inherited create(CreateSuspended);

end;

procedure TThreadPesquisa_Atividade.Execute;
var
  i: integer;
  ClassTeste: TServerMethods1Client_Thread;
  localquery: TadoDataSet;
  jsonclass: ClassAdoParse;
  SqlConnection1: TSqlConnection;
  Foarray: TJsonArray;
begin

  NameThreadForDebugging('fThreadGerandoAtividade');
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


    localquery := TadoDataSet.create(nil);

    localquery := jsonclass.JSontoAdoDataSet(localquery, Foarray);

    Synchronize(
      procedure
      var
        i: integer;
        DiaCodigo: TDiaCodigoExt;

      begin
        localquery.First;
        while not localquery.eof do
          begin
            if Self.Terminated then
              begin
                Break;
                // Close;
                CoUnInitialize();
                Exit;
              end;

            adoatividade.Insert;
            for i := 0 to localquery.FieldCount - 1 do
              begin
                if (adoatividade.FieldDefs.IndexOf(localquery.Fields[i]
                  .DisplayName) < 0) then
                  continue;
                if (localquery.Fields[i].FieldKind = fkdata) then
                  begin
                    if (localquery.Fields[i].DataType = ftstring) then
                      adoatividade.fieldbyname(localquery.Fields[i].DisplayName)
                        .asString := localquery.Fields[i].asString
                    else
                      adoatividade.fieldbyname(localquery.Fields[i].DisplayName)
                        .Value := localquery.Fields[i].Value;
                  end;
              end;
            // frmfiltrotrab.UpdateStatus(adoAtividade.RecordCount);
            DiaCodigo := RetornePonto(localquery, ListaCodigo);
            adoatividade.fieldbyname('DIARIAS').AsFloat := DiaCodigo.Diarias;
            adoatividade.fieldbyname('Horas_extra').AsFloat := DiaCodigo.HorasFe
              + DiaCodigo.Horas50;
            adoatividade.fieldbyname('Horas_Efetiva').AsFloat :=
              DiaCodigo.Horas_Efetivas;
            adoatividade.Post;
            localquery.next;
          end;
        localquery.First;
        adoatividade.First;
      end);



  finally
    CoUnInitialize();
    Foarray.Destroy;
    Terminate();
     Terminou := true;
  end;


end;

end.
