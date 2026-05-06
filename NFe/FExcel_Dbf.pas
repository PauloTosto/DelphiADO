unit FExcel_Dbf;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Buttons, Vcl.StdCtrls, Data.DB,
  Data.Win.ADODB, Vcl.Grids, Vcl.DBGrids,funcoes_server;
type
  TFrmExcel_Dbf = class(TForm)
    SpeedButton1: TSpeedButton;
    ADOConnection1: TADOConnection;
    DBGrid1: TDBGrid;
    SpeedButton2: TSpeedButton;
    edQuery: TEdit;
    cbPlanilhas: TComboBox;
    DataSource1: TDataSource;
    ADODataSet1: TADODataSet;
    edPlanilha: TEdit;
    SaveDialog1: TSaveDialog;
    Label1: TLabel;
    Label2: TLabel;
    SpeedButton3: TSpeedButton;
    spTransfira: TSpeedButton;
    SpeedButton4: TSpeedButton;
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure SpeedButton3Click(Sender: TObject);
    procedure spTransfiraClick(Sender: TObject);
    procedure SpeedButton4Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmExcel_Dbf: TFrmExcel_Dbf;

implementation
uses u_dmadofinan;
{$R *.dfm}

procedure TFrmExcel_Dbf.FormCreate(Sender: TObject);
begin
  AdoConnection1.LoginPrompt := False;
  AdoDataset1.Connection       := AdoConnection1;
  DataSource1.DataSet        :=  AdoDataset1;
  DBGrid1.DataSource         := DataSource1;
 // DBNavigator1.DataSource    := DataSource1;

 // Application.OnException    := DisplayException;
end;

procedure TFrmExcel_Dbf.SpeedButton1Click(Sender: TObject);
var strConn :  widestring;
begin

//strConn:= 'Driver={Microsoft Excel Driver (*.xls)}; '+
  // 'DriverId=790; Dbq='+EdPlanilha.Text+'; DefaultDir='+EdPlanilha.Text+';';


//strConn:= 'Driver={Microsoft Excel Driver (*.xls,*.xlsx,*.xlsm,*.xlsp)}; '+
//'dbq='+EdPlanilha.Text+';defaultdir=C:\Notas Fiscais;'+
//'driverid=1046;fil=excel 12.0;maxbuffersize=2048;pagetimeout=5';

//strConn:= 'Dsn=Excel_Files;'+
//'dbq=C:\Notas Fiscais\Municipios.xlsx;defaultdir=C:\Notas Fiscais;'+
//'driverid=1046;fil=excel 12.0;maxbuffersize=2048;pagetimeout=5';


//strConn:= 'Dsn=Excel_Files;'+
//'dbq='+EdPlanilha.Text+';defaultdir=C:\novo;'+
//'driverid=1046;fil=excel 12.0;maxbuffersize=2048;pagetimeout=5';


 strConn := 'Provider=Microsoft.ACE.OLEDB.12.0;Data Source='+EdPlanilha.Text+';'+//c:\myFolder\myExcel2007file.xlsx;
 'Extended Properties="Excel 12.0 Xml;HDR=YES";';
   //"HDR=Yes;" indicates that the first row contains columnnames, not data. "HDR=No;" indicates the opposite.
  // AdoDataSet1.Connection := AdoConnection1;
  //ADODataSet1.ConnectionString := ConnStr;
  //ADODataSet1.CommandType := CmdText;
 // ADODataSet1.CommandText := strselect;



//SQL syntax " SELECT * FROM [sheet1$]" .


//Read more: http://www.linhadecodigo.com.br/artigo/1640/connection-strings-para-diversos-bancos-de-dados.aspx#ixzz3icfdhKUP

//  strConn:='Provider=Microsoft.Jet.OLEDB.4.0;' +
  //         'Data Source=' + EdPlanilha.Text + ';' +
    //       'Extended Properties=Excel 8.0;';

  AdoConnection1.Connected:=False;
  AdoConnection1.ConnectionString:=strConn;
  try
    AdoConnection1.Open;
    cbPLanilhas.Items.Clear;
    AdoConnection1.GetTableNames(cbPLanilhas.Items,True);
  except
    ShowMessage('Unable to connect to Excel, make sure '+
                ' the workbook ' + EdPlanilha.Text + ' exist!');
    raise;
  end;



end;


procedure TFrmExcel_Dbf.SpeedButton2Click(Sender: TObject);
begin
  AdoDataSet1.Close;
  AdoDataSet1.CommandText :=    EdQuery.Text;
  try
    AdoDataSet1.Open;
  except
    ShowMessage('Unable to read data from Excel,'+
                ' make sure the query ' + EdQuery.Text +
                 ' is meaningful!');
    raise;
  end;

end;

procedure TFrmExcel_Dbf.SpeedButton3Click(Sender: TObject);
begin
//SaveDialog1.DefaultExt := 'txt';
  //SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
    begin
      edPlanilha.Text := SaveDialog1.FileName;
    end
    else
     exit;

end;

procedure TFrmExcel_Dbf.SpeedButton4Click(Sender: TObject);

var
adoUf : TadoDataSet;
i : integer;
begin
//
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'PAISES.DBF') then
  begin
     ShowMessage('Arquivo PAISES Não Existe');
     exit;
  end;
  if (adodataset1.Active = false) or (adodataset1.RecordCount = 0) then
  begin
     ShowMessage('Planilha Vazia');
     exit;
  end;

  adoUf := TadoDataSet.Create(self);
  adoUf := DevolveQuery('SELECT * FROM PAISES',dmadofinan.PATH_TRABALHO,'',adoUF);
  if (adoUf.RecordCount > 0) then
  begin
     ShowMessage('PAISES não está vazio!!!!');
     exit;
  end;


  adodataset1.First;
  while (not adodataset1.Eof) do
  begin
      adoUf.Insert;
      for I := 0 to adodataset1.FieldDefs.Count - 1 do
      begin
           if (adoUf.FindField(adodataset1.FieldDefs[i].Name) <> nil)
           then
           begin
              adoUf.FieldbyName(adodataset1.FieldDefs[i].Name).Value :=
                    adodataset1.FieldByName(adodataset1.FieldDefs[i].Name).Value;
           end;
      end;
      GraveRegistro(AdoUf,dmadofinan.PATH_TRABALHO,'PAISES');
      AdoUf.Post;
      adodataset1.Next;
  end;


end;



procedure TFrmExcel_Dbf.spTransfiraClick(Sender: TObject);
var
adoUf : TadoDataSet;
i : integer;
begin
//
  if not FileExists(dmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'UF_CIDADE.DBF') then
  begin
     ShowMessage('Arquivo UF_CIDADE Não Existe');
     exit;
  end;
  if (adodataset1.Active = false) or (adodataset1.RecordCount = 0) then
  begin
     ShowMessage('Planilha Vazia');
     exit;
  end;

  adoUf := TadoDataSet.Create(self);
  adoUf := DevolveQuery('SELECT * FROM UF_CIDADE',dmadofinan.PATH_TRABALHO,'',adoUF);
  if (adoUf.RecordCount > 0) then
  begin
     ShowMessage('UF_CIDADE não está vazio!!!!');
     exit;
  end;


  adodataset1.First;
  while (not adodataset1.Eof) do
  begin
      adoUf.Insert;
      for I := 0 to adodataset1.FieldDefs.Count - 1 do
      begin
           if (adoUf.FindField(adodataset1.FieldDefs[i].Name) <> nil)
           then
           begin
              adoUf.FieldbyName(adodataset1.FieldDefs[i].Name).Value :=
                    adodataset1.FieldByName(adodataset1.FieldDefs[i].Name).Value;
           end;
      end;
      GraveRegistro(AdoUf,dmadofinan.PATH_TRABALHO,'UF_CIDADE');
      AdoUf.Post;
      adodataset1.Next;
  end;


end;

end.
