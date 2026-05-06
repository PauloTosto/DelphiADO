unit UServerParceiro;

{$WARN SYMBOL_PLATFORM OFF}

interface

uses
  Windows, Messages, SysUtils, Classes, ComServ, ComObj, VCLCom, DataBkr,
  DBClient, ProDataSnapServer_TLB, StdVcl,ADODB, Provider, DB, DBXDb2, SqlExpr,
  DBXFirebird, Data.DBXOdbc, Data.FMTBcd;

type
  TServerParceiro = class(TRemoteDataModule, IServerParceiro)
    ConexaoEscritorio: TADOConnection;
    ADODataSet1: TADODataSet;
    DataSetProvider1: TDataSetProvider;
    SQLDataSet1: TSQLDataSet;
    SqlServerMethod1: TSqlServerMethod;
    SQLConnection1: TSQLConnection;
  private
    { Private declarations }
  protected
    class procedure UpdateRegistry(Register: Boolean; const ClassID, ProgID: string); override;
  public
    { Public declarations }
  end;

implementation

{$R *.DFM}

class procedure TServerParceiro.UpdateRegistry(Register: Boolean; const ClassID, ProgID: string);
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
  TComponentFactory.Create(ComServer, TServerParceiro,
    Class_ServerParceiro, ciMultiInstance, tmApartment);
end.
