unit FormClient;

interface

uses
  Windows,
  Messages,
  SysUtils,
  Variants,
  Classes,
  Graphics,
  Controls,
  Forms,
  Dialogs,
  WideStrings,
  DbxDatasnap,
  DB,
  SqlExpr,
  DBXJSON,
  StdCtrls,
  ClientProxy,Json, IPPeerClient, Data.DBXCommon;

type
  TDSCallbackMethod = reference to function(const Args: TJSONValue): TJSONValue;

  TForm2 = class(TForm)
    SQLConnection1: TSQLConnection;
    Memo1: TMemo;
    Button1: TButton;
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);

  private
  { Private declarations }
      m: TDSServerModule1Client;
  type

    TMessageCallback = class(TDBXCallback)
    private
      FCallBackMethod: TDSCallbackMethod;

    public
      constructor Create(CallBackMethod: TDSCallbackMethod);
      function Execute(const Arg: TJSONValue): TJSONValue; override;
    end;

  public
    { Public declarations }
    callback: TMessageCallback;

  end;

var
  Form2: TForm2;

implementation

{$R *.dfm}
{ TForm2.TChatCallback }

constructor TForm2.TMessageCallback.Create(CallBackMethod: TDSCallbackMethod);
begin
  FCallBackMethod := CallBackMethod;
end;

function TForm2.TMessageCallback.Execute(const Arg: TJSONValue): TJSONValue;
begin
  Result := FCallbackMethod(Arg);
end;

procedure TForm2.Button1Click(Sender: TObject);
begin

  SQLConnection1.Open;
  m := TDSServerModule1Client.Create(SQLConnection1.DBXConnection);

  m.Echo('Delphi 2010', callback);
end;

procedure TForm2.FormCreate(Sender: TObject);
begin
  callback := TMessageCallback.Create( function(const Args: TJSONValue) : TJSONValue

    var
     LJSONObject: TJSONObject; I: Integer;
     LMessage: string;
    begin
      // Extract information about the transformation from Json
      LJSONObject := TJSONObject(Args);

      for I := 0 to LJSONObject.Size - 1 do begin
         with LJSONObject.Get(I) do
           LMessage := LMessage + Format('%s: "%s"', [JSonString.Value, JsonValue.Value]);

      // Display information in a listbox
        Memo1.Lines.Add(LMessage);
        Memo1.Update;
        Result := TJSONTrue.Create;

      end;
    end);

end;

end.
