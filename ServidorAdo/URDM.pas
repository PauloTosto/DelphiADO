unit URDM;

{$WARN SYMBOL_PLATFORM OFF}

interface

uses
  Windows, Messages, SysUtils, Classes, ComServ, ComObj, VCLCom, DataBkr,
  DBClient, StdVcl, Provider, DB, ADODB,OleDb,AdoInt,ProjServidorADo_TLB,
    ADOR_TLB, ADODB_TLB,ActiveX, Midas, OleServer,
      Variants;

type

  TServidorAdo = class(TRemoteDataModule,IServidorAdo )
    ADODataSet1: TADODataSet;
    DataSetProvider1: TDataSetProvider;

  private
    { Private declarations }



  protected

  function MovestAdo(const strsql: WideString): _Recordset; stdcall;
    class procedure UpdateRegistry(Register: Boolean; const ClassID, ProgID: string); override;
  { Public declarations }




  end;




implementation
uses UdataModule;
{$R *.DFM}


function TServidorAdo.MovestAdo(const strsql: WideString): _Recordset;
var
ostring : string;
begin
 // ConnStr := 'FILE NAME=' + DataLinkDir + '\DBDEMOS.UDL';
  ostring := 'Select * FROM MOVEST WHERE (ID = 0)';
  if (strsql <> '') then
      ostring := strsql;
  Result := CoRecordSet.Create;
  Result.CursorLocation := adUseClient;
  Result.Open(ostring, 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor', adOpenStatic, adLockBatchOptimistic, adCmdText);


end;

class procedure TServidorAdo.UpdateRegistry(Register: Boolean; const ClassID, ProgID: string);
begin
  if Register then
  begin
    inherited UpdateRegistry(Register, ClassID, ProgID);
    EnableSocketTransport(ClassID);
    EnableWebTransport(ClassID);
  end else
  begin
    DisableSocketTransport(ClassID);
    DisableWebTransport(ClassID);
    inherited UpdateRegistry(Register, ClassID, ProgID);
  end;
end;

initialization
  TComponentFactory.Create(ComServer, TServidorAdo,
    Class_ServidorAdo, ciMultiInstance, tmFree);
end.
