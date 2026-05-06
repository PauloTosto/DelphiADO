unit CallBackServerMethod;

interface

uses
  SysUtils,
  Classes,
  DSServer,
  DBXJSON,Datasnap.DSProviderDataModuleAdapter,JSon;

type
  TDSServerModule1 = class(TDSServerModule)
  private
    { Private declarations }
  public
    { Public declarations }
    procedure Echo(s: String; Callback: TDBXCallback);
  end;

var
  DSServerModule1: TDSServerModule1;

implementation

{$R *.dfm}
{ TDSServerModule1 }

procedure TDSServerModule1.Echo(s: String; Callback: TDBXCallback);
var
  I: Integer;
  LCallbackValue: TJSONObject;
begin

  for I := 0 to 20 do
  begin
    LCallbackValue := TJSONObject.Create;
    LCallbackValue.AddPair(TJSONPair.Create('Server return', UpperCase(s) + ' - ' + Inttostr(I)));

    Callback.Execute(LCallbackValue);
  end;

end;

end.
