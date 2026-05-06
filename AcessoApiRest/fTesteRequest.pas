unit fTesteRequest;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, IPPeerClient, REST.Client, REST.Types,
  Data.Bind.Components, Data.Bind.ObjectScope,RequestApi, Vcl.StdCtrls,DBXJSON,System.JSON;


type
  TfrmTesteRequest = class(TForm)
    RESTRequest1: TRESTRequest;
    RESTClient1: TRESTClient;
    RESTResponse1: TRESTResponse;
    Button1: TButton;
    EditID: TEdit;
    Memo1: TMemo;
    procedure Button1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmTesteRequest: TfrmTesteRequest;

implementation

{$R *.dfm}

procedure TfrmTesteRequest.Button1Click(Sender: TObject);
var
  oClassRequestApi:ClassRequestApi;
  oJson : TJsonValue;
  linha:string;
//  o:TEncoding;

begin
//
try




  oClassRequestApi := ClassRequestApi.Create;
 // param :=     Strtoint(editID.Text);
 oClassRequestApi.RESTRequest1.Method :=  TRESTRequestMethod.rmGET;
 oClassRequestApi.RESTRequest1.Timeout := 30000;
 with oClassRequestApi.RESTClient1.Params.AddItem do
 begin
      name := 'ID';
     //kind := pkGETorPOST;
      try
      Value := editID.Text;
      except
          ShowMessage('Tem que ser numero');
      end;
   end;
linha := 'SELECT * from cltcad where demi = ''1899-12-30'' and prazo = ''1899-12-30''';

oClassRequestApi.RESTClient1.BaseURL := 'http://localhost:5000/api/SelectML/1?query='+linha;
oClassRequestApi.RESTRequest1.Execute;
oJson:= oClassRequestApi.RESTResponse1.JSONValue;
Memo1.Lines.Clear;
Memo1.Text := oJson.ToString;
except
   oClassRequestApi.Free;
   ShowMessage('Falha');
end;
//oClassRequestApi.Destroy;


end;

procedure TfrmTesteRequest.FormClose(Sender: TObject; var Action: TCloseAction);
begin
Action := CAFree;
end;

end.
