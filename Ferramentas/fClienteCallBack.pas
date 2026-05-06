unit fClienteCallBack;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs,DBXJSon,Json, Vcl.StdCtrls, IPPeerClient,
  Datasnap.DSCommon,DsProxy;


type

  TMyDBXCallback = class(TDBXCallback)
      function Execute(const Arg: TJSONValue): TJSONValue; override;

  end;

  TFrmCallBackClient = class(TForm)
    MemoLog: TMemo;
    DSClientCallBackChannelManager1: TDSClientCallbackChannelManager;
    Button1: TButton;
    Edit1: TEdit;
    procedure FormCreate(Sender: TObject);
    procedure Button1Click(Sender: TObject);
  private
     FCallBackId : string;
    { Private declarations }
  public
    { Public declarations }
    procedure Log(s:string);
    //fred
    procedure QueueLogMsg(s:string);

  end;

var
  FrmCallBackClient: TFrmCallBackClient;

implementation

uses u_dmadofinan;
{$R *.dfm}

{ TMyDBXCallback }

function TMyDBXCallback.Execute(const Arg: TJSONValue): TJSONValue;
begin
// não
 FrmCallBackClient.QueueLogMsg(Arg.ToString);
 result := TJsonTrue.Create;
end;

{ TFrmCallBackClient }

procedure TFrmCallBackClient.Button1Click(Sender: TObject);
var
acLient :TDSAdminClient;
begin
acLient :=TDSAdminClient.Create(dmadofinan.SQLConnection1.DBXConnection);
try
   acLient.BroadcastToChannel(DSClientCallBackChannelManager1.ChannelName,
   TjsonString.Create(edit1.Text));
finally
   acLient.Free;
end;
end;

procedure TFrmCallBackClient.FormCreate(Sender: TObject);
begin
//
FCallBackId := TDSSessionHelper.GenerateSessionId;
DSClientCallBackChannelManager1.ManagerId := TDSSessionHelper.GenerateSessionId;
DSClientCallBackChannelManager1.RegisterCallback(FcallBackId,TmyDBXCallBack.Create);
end;

procedure TFrmCallBackClient.Log(s: string);
begin
Memolog.Lines.Add(Datetimetostr(Now)+':'+s);
end;

procedure TFrmCallBackClient.QueueLogMsg(s: string);
begin
 //fredi saivi
  TThread.Queue(nil,
     procedure begin
      Log(s)
     end);

end;

end.
