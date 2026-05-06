unit UfrmClient;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls , ADODB,ADOint,udm, DB, Grids, DBGrids;

type
  TForm2 = class(TForm)
    Button1: TButton;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    procedure Button1Click(Sender: TObject);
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
ostring : string;
oResult : RecordSet;
begin
try

    DataModule2.RDSConnection1.Connected := true;
 // DataModule2.ADODataSet1.RDSConnection
   DataModule2.ADODataSet1.CommandText := 'Method1';
    DataModule2.ADODataSet1.Active :=true;
     DataSource1.DataSet :=DataModule2.ADODataSet1;
  except

   raise Exception.Create('Não Resolvi');
end;



end;

end.
