unit Customer;

interface

uses
  DBXJSON, DBXJSONReflect, SysUtils;

type
  TMaritalStatus = (msMarried, msEngaged, msEligible);

  TCustomer = class
    private
      FName: string;
      FAge: integer;
      FMaritalStatus: TMaritalStatus;
    public

      property Name: string read FName write FName;
      property Age: integer read FAge write FAge;
      property MaritalStatus: TMaritalStatus read FMaritalStatus write FMaritalStatus;

      function toString : string;override;
  end;

  function CustomerToJSON(customer: TCustomer): TJSONValue;
  function JSONToCustomer(json: TJSONValue): TCustomer;

implementation

  function CustomerToJSON(customer: TCustomer): TJSONValue;
  var
    m: TJSONMarshal;
  begin
    if Assigned(customer) then
    begin
      m := TJSONMarshal.Create(TJSONConverter.Create);
      try
        exit(m.Marshal(customer))
      finally
        m.Free;
      end;
    end
    else
      exit(TJSONNull.Create);
  end;

  function JSONToCustomer(json: TJSONValue): TCustomer;
  var
     unm: TJSONUnMarshal;
  begin
    if json is TJSONNull then
      exit(nil);
    unm := TJSONUnMarshal.Create;
    try
      exit(unm.Unmarshal(json) as TCustomer)
    finally
      unm.Free;
    end;
  end;
{ TCustomer }

function TCustomer.toString: string;
begin
  Result := Self.Name + ' - Idade: ' + IntToStr(Self.Age);
end;

end.
