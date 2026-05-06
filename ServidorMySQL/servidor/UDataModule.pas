unit UDataModule;

interface

uses
  System.SysUtils, System.Classes, Data.DB, Data.Win.ADODB, Data.DBXMySQL,
  Data.FMTBcd, Data.SqlExpr;

type

  TDMServidorAdo = class(TDataModule)
    ADOConnection1: TADOConnection;
    ADODataSet1: TADODataSet;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  DMServidorAdo: TDMServidorAdo;

implementation

{%CLASSGROUP 'System.Classes.TPersistent'}

{$R *.dfm}

end.
