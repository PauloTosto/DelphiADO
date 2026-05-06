unit UFrmCliente;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Data.FMTBcd, Vcl.StdCtrls, Data.DB,
  Data.SqlExpr, Vcl.Grids, Vcl.DBGrids, Data.Win.AdoDB, Data.DBXDataSnap,
  IndyPeerImpl, Data.DBXCommon, Datasnap.DBClient, Datasnap.DSConnect,
  Winapi.ADOInt, DBXJSON;

type
  TForm2 = class(TForm)
    SqlServerMethod1: TSqlServerMethod;
    Button1: TButton;
    Edit1: TEdit;
    DataSource1: TDataSource;
    DBGrid1: TDBGrid;
    ClientDataSet1: TClientDataSet;
    TESTE: TSQLConnection;
    DSProviderConnection1: TDSProviderConnection;
    Button2: TButton;
    ADOConnection1: TADOConnection;
    ADODataSet1: TADODataSet;
    DBGrid2: TDBGrid;
    DataSource2: TDataSource;
    Button3: TButton;
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure Button3Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  Form2: TForm2;

implementation
uses UDataModule, UMethodsServer,uServerMySqlQuery,AdoParsePt;
{$R *.dfm}

procedure TForm2.Button1Click(Sender: TObject);
var
 mensagem : string;
 //a : TSqlConnection;
 ClassTeste: TServerMethods1Client;
 oadolocal : TAdoDataSet;
begin

//ClassTeste := TServerMethods1Client.Create(TESTE.DBXConnection);
//try
//ShowMessage(ClassTeste.EchoString(Edit1.Text));

//oadolocal := ClassTeste.AdoQuery('SELECT * FROM BANCOS');
//DataSource1.DataSet :=oadolocal;

//finally


//end;

 // SqlServerMethod1.Params[0].AsString := Edit1.Text;
 //	SqlServerMethod1.ExecuteMethod;
  //Mensagem := SqlServerMethod1.Params[1].Value;
 // ShowMessage('Mensagem Recebida: ' + Mensagem);

 //   ClassTeste := TServerMethods1Client.Create(DataModule1.TESTE.DBXConnection);
 //   mensagem:=ClassTeste.EchoString(Edit1.Text);


 //}

end;

procedure TForm2.Button2Click(Sender: TObject);
var
  capTeste : ClassAdoParse;
  adoDataSet : TAdoDataSet;
  arrayjson : TJSONArray;
begin

      adoDataSet := TAdoDataSet.Create(self);

      capTeste :=  ClassAdoParse.Create;
      adoDataSet1.active := false;
      adoDataSet1.Connection := AdoConnection1;
      adoDataSet1.CommandText := 'SELECT * FROM MOV_FIN order by data_emi';
      adoDataSet1.Connection.Connected := true;
    //  DataSource1.DataSet := nil;
      adoDataSet1.Active := true;
      arrayjson := capTeste.AdoDataSettoJson(adoDataSet1);
      adoDataSet := capTeste.JSontoAdoDataSet(adoDataSet,arrayjson);

      DataSource2.DataSet := adoDataset;

end;




procedure TForm2.Button3Click(Sender: TObject);
var
outrojson :  ClassAdoParse;
oarray :TJsonarray;
ClassTeste: TServerMethods1Client;
adodataset:TAdoDataSet;
begin

TESTE.Connected := true;
ClassTeste := TServerMethods1Client.Create(TESTE.DBXConnection);
try
//ShowMessage(ClassTeste.EchoString(Edit1.Text));


    outrojson :=  ClassAdoParse.Create;
    oarray := ClassTeste.AdoQuery('SELECT * FROM MOV_FIN order by data');
    adodataset := TAdoDataSet.Create(self);
    DataSource2.DataSet := outrojson.JSontoAdoDataSet(adodataset,oarray);
    DataSource2.DataSet.Active := true;
    DbGrid2.DataSource := DataSource2;
finally
   ClassTeste.Free;
    outrojson.Free;
end;

end;

end.
