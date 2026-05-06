unit ServerMethodsUnit2;

interface

uses
  SysUtils, Classes, DSServer, Customer, DBXJSON;

type

  TServerMethods2 = class(TDSServerModule)
  private
    { Private declarations }
  protected
    function GetCustomer: TCustomer;
  public
    { Public declarations }
    function MVPCustomer(): TJSONValue;
  end;

var
  ServerMethods2: TServerMethods2;

implementation

{$R *.dfm}

function TServerMethods2.GetCustomer: TCustomer;
begin
  Result := TCustomer.Create;
  Result.Name := 'Pedro';
  Result.Age := 30;
  Result.MaritalStatus := msEligible;
end;

function TServerMethods2.MVPCustomer(): TJSONValue;
var
  myCustomer: TCustomer;
begin
  myCustomer := GetCustomer;
  Result := CustomerToJSON(myCustomer);
  myCustomer.Free;
end;

end.




