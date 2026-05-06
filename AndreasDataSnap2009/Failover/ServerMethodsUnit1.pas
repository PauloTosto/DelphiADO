unit ServerMethodsUnit1;

interface

uses
  SysUtils, Classes, DSServer, ServerContainerUnit1;

type
  TServerMethods1 = class(TDSServerModule)
  private
    { Private declarations }
  public
    { Public declarations }
    function EchoString(Value: string): string;
  end;

var
  ServerMethods1: TServerMethods1;

implementation

{$R *.dfm}

function TServerMethods1.EchoString(Value: string): string;
begin
  Result := Value + ' - (Server ' + IntToStr(ServerContainer1.DSTCPServerTransport1.Port) + ')';
end;

end.




