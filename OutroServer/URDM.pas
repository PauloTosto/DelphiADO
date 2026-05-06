unit URDM;

{$WARN SYMBOL_PLATFORM OFF}

interface

uses
  Windows, Messages, SysUtils, Classes, ComServ, ComObj, VCLCom, DataBkr,
  DBClient, ProOutroServer_TLB, StdVcl,ADODB,ADOINt,ADOR_TLB, ADOX_TLB,
  Provider, DB,UDM;

type
  TOutroServer = class(TRemoteDataModule, IOutroServer)
    ADODataSet1: TADODataSet;
    DataSetProvider1: TDataSetProvider;
  private
    { Private declarations }
  protected
    class procedure UpdateRegistry(Register: Boolean; const ClassID, ProgID: string); override;

  public
    { Public declarations }
    function Method1(const strsql: WideString): Recordset; stdcall;
  end;

implementation
uses uform;
{$R *.DFM}

class procedure TOutroServer.UpdateRegistry(Register: Boolean; const ClassID, ProgID: string);
begin
  if Register then
  begin
    inherited UpdateRegistry(Register, ClassID, ProgID);
    EnableSocketTransport(ClassID);
    EnableWebTransport(ClassID);
    Form1.Label1.Caption := 'EnableSocket';
  end else
  begin
    DisableSocketTransport(ClassID);
    DisableWebTransport(ClassID);
    inherited UpdateRegistry(Register, ClassID, ProgID);
  end;
end;

function TOutroServer.Method1(const strsql: WideString): Recordset;
var
ostring : string;
//oadoDataSet : TAdoQuery;
begin
try
  Form1.Label1.Caption := 'SELECT S';
  ostring := 'Select * FROM MOV_FIN';
   if (strsql <> '') then
      ostring := strsql;
  Result := CoRecordSet.Create;
  Result.CursorLocation := adUseClient;
  Result.Open(ostring, 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor', adOpenStatic, adLockBatchOptimistic, adCmdText);

  except

   raise Exception.Create('Não Resolvi');
end;

end;

initialization
  TComponentFactory.Create(ComServer, TOutroServer,
    Class_OutroServer, ciMultiInstance, tmFree);  //tmApartment
end.
