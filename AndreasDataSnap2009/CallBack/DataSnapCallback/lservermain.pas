unit lservermain;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, DSCommonServer, DSServer, DSHTTPCommon, DSHTTP, DSTCPServerTransport,
  StdCtrls, IPPeerServer;

type
  TForm2 = class(TForm)
    DSServer1: TDSServer;
    DSServerClass1: TDSServerClass;
    DSTCPServerTransport1: TDSTCPServerTransport;
    DSHTTPService1: TDSHTTPService;
    CheckBox1: TCheckBox;
    procedure DSServerClass1GetClass(DSServerClass: TDSServerClass;
      var PersistentClass: TPersistentClass);
    procedure CheckBox1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  Form2: TForm2;

implementation

uses lservermodule;

{$R *.dfm}

procedure TForm2.CheckBox1Click(Sender: TObject);
begin
  if Checkbox1.Checked then
    DSServer1.Start
  else
    DSServer1.Stop;
end;

procedure TForm2.DSServerClass1GetClass(DSServerClass: TDSServerClass;
  var PersistentClass: TPersistentClass);
begin
  PersistentClass := TCallbacksServerModule;
end;

procedure TForm2.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if DSServer1.Started then
    DSServer1.Stop;
end;

procedure TForm2.FormCreate(Sender: TObject);
begin
  if DSServer1.Started then
    CheckBox1.Checked := True;
end;

end.
