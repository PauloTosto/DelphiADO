unit ClientForm;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, WideStrings, DbxDatasnap, StdCtrls, DB, SqlExpr;

type
  TForm12 = class(TForm)
    SQLConnection1: TSQLConnection;
    Button1: TButton;
    procedure Button1Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  Form12: TForm12;

implementation

{$R *.dfm}

uses
  Customer, ClientProxy;

procedure TForm12.Button1Click(Sender: TObject);
var
  proxy: TServerMethods2Client;
  myMVPCustomer: TCustomer;
begin

  SQLConnection1.Open;
  proxy := nil;
  try
    proxy := TServerMethods2Client.Create(SQLConnection1.DBXConnection);
    myMVPCustomer := JSONToCustomer(proxy.MVPCustomer);

    Button1.Caption := myMVPCustomer.ToString;
    myMVPCustomer.Free;
  finally
    SQLConnection1.CloneConnection;
    proxy.Free;
  end;
end;

end.
