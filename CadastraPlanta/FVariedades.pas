unit FVariedades;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, funcoes_server,
  funcoes_conversao, Data.Win.ADODB, Data.DB, Vcl.ActnList, Vcl.DBActns,
  Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls, Vcl.StdCtrls, System.Actions;

type
  TFrmVariedades = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    DBGrid1: TDBGrid;
    DataSource2: TDataSource;
    ADOConnection_Paradox: TADOConnection;
    DataSource1: TDataSource;
    ActionList1: TActionList;
    DataSetInsert1: TDataSetInsert;
    ADODataSet_Paradox: TADODataSet;
    ADOTable1: TADOTable;
    Button2: TButton;
    Button3: TButton;
    Button4: TButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure Button4Click(Sender: TObject);
  private
    { Private declarations }
     ADOConnection2: TADOConnection;
      AdoDataSetmysql: TADODataSet;
  public
    { Public declarations }
  end;

var
  FrmVariedades: TFrmVariedades;

implementation
uses u_dmadofinan;

{$R *.dfm}

procedure TFrmVariedades.Button2Click(Sender: TObject);
begin
  ADOConnection_Paradox.Connected := true;
  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
  ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
    ' FROM TABCLONE ORDER BY CODIGO';

  ADOTable1.Active := true;
  DataSource1.DataSet := ADOTable1;
  DBGrid1.DataSource := DataSource1;

  // para para a tabclone do paradox
  // Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_PARADOX;Initial Catalog=C:\NOVO\TRABALHO


end;

procedure TFrmVariedades.Button4Click(Sender: TObject);
var
  adoVaried: TADODataSet;
begin
  adoVaried := TADODataSet.Create(self);
  adoVaried := DevolveQuery('Select * from VARIED ', dmadofinan.PATH_TRABALHO,
    '', adoVaried);

  ADOConnection_Paradox.Connected := false;
  ADOConnection_Paradox.Connected := true;
  // para acessar o mysql é preciso instalar na máquina o connector Odb para MySql
  // e depois criar uma dns através do programa  C:\Windows\System32\odbcad32.exe
  // para cada máquina que estiver instalado o programa
  // connection string para mysql
  // Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;

  // para para a tabclone do paradox
  // Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_PARADOX;Initial Catalog=C:\NOVO\TRABALHO

  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
  ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
    ' FROM TABCLONE ORDER BY CODIGO';

  ADOTable1.Active := true;

  while not ADOTable1.Eof do
    begin
      if ADOTable1.FieldByName('VARIEDADE').AsInteger <> 0 then
        begin
          adoVaried.Filtered := false;
          adoVaried.Filter := '(COD = ''' +
            Complete(trim(ADOTable1.FieldByName('VARIEDADE').AsString), 3) +
            ''') AND ' + ' (CULTURA = ''  1'')';
          adoVaried.Filtered := true;
          if adoVaried.RecordCount > 0 then
            begin
              adoVaried.Edit;
              adoVaried.FieldByName('CODNOVO').AsInteger :=
                ADOTable1.FieldByName('CODIGO').AsInteger;
              adoVaried.FieldByName('DESCR').AsString :=
                ADOTable1.FieldByName('NOME').AsString;
              GraveRegistro(adoVaried, dmadofinan.PATH_TRABALHO, 'VARIED');
              adoVaried.Post;
              ADOTable1.Next;
              Continue;
            end;
          adoVaried.Filtered := false;
        end;

      adoVaried.Filtered := false;
      adoVaried.Filter := 'CODNOVO = ' + ADOTable1.FieldByName('CODIGO').AsString ;
      adoVaried.Filtered := true;
      if (adoVaried.RecordCount = 0) then
        begin
          adoVaried.Insert;
          adoVaried.FieldByName('CODNOVO').AsInteger :=
            ADOTable1.FieldByName('CODIGO').AsInteger;
          adoVaried.FieldByName('DESCR').AsString :=
            ADOTable1.FieldByName('NOME').AsString;
          adoVaried.FieldByName('CULTURA').AsString := '  1';
          adoVaried.FieldByName('CLONAL').AsString := 'C'; // é o default..
          GraveRegistro(adoVaried, dmadofinan.PATH_TRABALHO, 'VARIED');
          adoVaried.Post;
        end;
      ADOTable1.Next;
    end;


end;

procedure TFrmVariedades.DataSetInsert1Execute(Sender: TObject);
begin

  ADOTable1.Append;
  ADOTable1.FieldByName('NOME').AsString := '';
  ADOTable1.Post;
  ADOTable1.Active := false;
  ADOTable1.Active := true;
  ADOTable1.Last;

  DBGrid1.Refresh;

end;

procedure TFrmVariedades.FormCreate(Sender: TObject);
begin
//
  ADOConnection2 := TADOConnection.Create(self);
  ADOConnection2.ConnectionString :=
    'Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;';
  ADOConnection2.LoginPrompt := false;
  AdoDataSetmysql := TADODataSet.Create(self);

end;

procedure TFrmVariedades.FormDestroy(Sender: TObject);
begin
//
  AdoDataSetmysql.Destroy;
  ADOConnection2.Connected := false;
  ADOConnection2.Destroy;
  ADOConnection_Paradox.Connected := false;

end;

end.
