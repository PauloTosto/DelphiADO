unit DSCalculator;

interface

uses
  SysUtils, Classes, DSServer;

type
  TCalculator = class(TDSServerModule)
  public
    { Public declarations }
    function Sum( a, b : Double) : Double;
    function Subtract( a, b : Double) : Double;
    function Multiply( a, b : Double) : Double;
    function Divide( a, b : Double) : Double;
  end;

implementation

{$R *.dfm}

{ TCalculator }

function TCalculator.Divide(a, b: Double): Double;
begin
  Result := a / b;
end;

function TCalculator.Multiply(a, b: Double): Double;
begin
  Result := a * b;
end;

function TCalculator.Subtract(a, b: Double): Double;
begin
  Result := a - b;
end;

function TCalculator.Sum(a, b: Double): Double;
begin
  Result := a + b;
end;

end.




