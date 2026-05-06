unit MainClient;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, WideStrings, DbxDatasnap, DB, SqlExpr, StdCtrls, ExtCtrls,
  ClientProxy;

type
  TForm2 = class(TForm)
    Label1: TLabel;
    Label2: TLabel;
    edValue1: TEdit;
    edValue2: TEdit;
    Button1: TButton;
    Button2: TButton;
    Button3: TButton;
    Button4: TButton;
    AppServer: TSQLConnection;
    pnResult: TPanel;
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure Button3Click(Sender: TObject);
    procedure Button4Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  Form2: TForm2;

implementation

{$R *.dfm}

procedure TForm2.Button1Click(Sender: TObject);
var
  a, b : Double;
  calc : TCalculatorClient;
begin

  TryStrToFloat(edValue1.Text, a);
  TryStrToFloat(edValue2.Text, b);

  calc := TCalculatorClient.Create(AppServer.DBXConnection);

  try
    pnResult.Caption := FloatToStr( calc.Sum(a, b) );
  finally
    calc.Free;
  end;

end;

procedure TForm2.Button2Click(Sender: TObject);
var
  a, b : Double;
  calc : TCalculatorClient;
begin

  TryStrToFloat(edValue1.Text, a);
  TryStrToFloat(edValue2.Text, b);

  calc := TCalculatorClient.Create(AppServer.DBXConnection);

  try
    pnResult.Caption := FloatToStr( calc.Subtract(a, b) );
  finally
    calc.Free;
  end;

end;

procedure TForm2.Button3Click(Sender: TObject);
var
  a, b : Double;
  calc : TCalculatorClient;
begin

  TryStrToFloat(edValue1.Text, a);
  TryStrToFloat(edValue2.Text, b);

  calc := TCalculatorClient.Create(AppServer.DBXConnection);

  try
    pnResult.Caption := FloatToStr( calc.Multiply(a, b) );
  finally
    calc.Free;
  end;

end;

procedure TForm2.Button4Click(Sender: TObject);
var
  a, b : Double;
  calc : TCalculatorClient;
begin

  TryStrToFloat(edValue1.Text, a);
  TryStrToFloat(edValue2.Text, b);

  calc := TCalculatorClient.Create(AppServer.DBXConnection);

  try
    pnResult.Caption := FloatToStr( calc.Divide(a, b) );
  finally
    calc.Free;
  end;

end;

procedure TForm2.FormCreate(Sender: TObject);
begin
  AppServer.Open;
end;

end.
