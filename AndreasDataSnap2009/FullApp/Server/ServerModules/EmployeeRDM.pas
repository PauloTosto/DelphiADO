unit EmployeeRDM;

interface

uses
  SysUtils, Classes, DSServer, WideStrings, FMTBcd, Provider,
  DB, SqlExpr, DBXInterbase;

type
  {$MethodInfo ON}
  TEmployeeServerRDM = class(TDSServerModule)
    DSPCountry: TDataSetProvider;
    DSPEmployee: TDataSetProvider;
    COUNTRY: TSQLDataSet;
    EMPLOYEE1: TSQLDataSet;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  EmployeeServerRDM: TEmployeeServerRDM;

implementation

uses ServerContainer;

{$R *.dfm}

end.
