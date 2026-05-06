unit UServerMySql;

interface

uses
  System.SysUtils, System.Classes, Datasnap.DSServer, Datasnap.DSAuth,
  Data.FMTBcd, Data.DBXMySQL, Datasnap.Provider, Data.DB, Data.SqlExpr;

type
  TDSServerModule1 = class(TDSServerModule)
    SQLDataSet1: TSQLDataSet;
    MYSQLCONNECTION: TSQLConnection;
    DataSetProvider1: TDataSetProvider;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

implementation

{$R *.dfm}

end.

