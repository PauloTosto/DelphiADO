unit ftransf_mysql_dbf;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls, Db, AdoDb,
  Vcl.Grids, Vcl.DBGrids, Vcl.ActnList, Vcl.DBActns, funcoes_server,
  funcoes_conversao, Vcl.Menus, funcoes_transf_dbf;

type
  TFrmTransf_MySql_Dbf = class(TForm)
    Panel1: TPanel;
    Button1: TButton;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    ADOConnection_Paradox: TADOConnection;
    ADODataSet_Paradox: TADODataSet;
    ADOTable1: TADOTable;
    DataSource2: TDataSource;
    MainMenu1: TMainMenu;
    N1: TMenuItem;
    ClonesParadox1: TMenuItem;
    Label1: TLabel;
    cbSetores: TComboBox;
    ADONovoPLantio: TADODataSet;
    Button2: TButton;
    Button3: TButton;
    Button4: TButton;
    Button5: TButton;
    // ADOConnection1: TADOConnection;
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure ClonesParadox1Click(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure Button3Click(Sender: TObject);
    procedure Button4Click(Sender: TObject);
    procedure Button5Click(Sender: TObject);
  private
    ADOConnection2: TADOConnection;
    AdoDataSetmysql: TADODataSet;
    ADOVaried : TadoDataSet;
    function CrietabelaNovoPlantio: Boolean;

  public
    { Public declarations }

  end;

  NovoObj = class(TObject)
    cod: string;
  end;

var
  FrmTransf_MySql_Dbf: TFrmTransf_MySql_Dbf;

implementation

uses u_dmadofinan, fvariedades;
{$R *.dfm}

procedure TFrmTransf_MySql_Dbf.FormCreate(Sender: TObject);
begin
  ADOConnection2 := TADOConnection.Create(self);
  ADOConnection2.ConnectionString :=
    'Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;';
  ADOConnection2.LoginPrompt := false;
  AdoDataSetmysql := TADODataSet.Create(self);
  // 'DRIVER=SQLite3 ODBC Driver;Database=c:\mydb.db;LongNames=0;Timeout=1000;NoTXN=0;'+
  // 'SyncPragma=NORMAL;StepAPI=0;'

  // "Data Source=c:\\test-database.db;Version=3;New=True;Compress=True;"; // Set the ConnectionString

end;

procedure TFrmTransf_MySql_Dbf.FormDestroy(Sender: TObject);
begin
  AdoDataSetmysql.Destroy;
  ADOConnection2.Connected := false;
  ADOConnection2.Destroy;
  ADOConnection_Paradox.Connected := false;
end;

procedure TFrmTransf_MySql_Dbf.Button1Click(Sender: TObject);
var
  tsetor, str: string;
  velhoCursor: Tcursor;
begin

  if cbSetores.ItemIndex = -1 then
  begin
    exit;
  end;

  if AdoDataSetmysql.RecordCount = 0 then
    exit;

  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  CrietabelaNovoPlantio;

  AdoDataSetmysql.First;

  with cbSetores do
  begin
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
  end;

  str := 'DELETE FROM NOVOPLANTIO WHERE SETOR = ''' + tsetor + '''';
  if not GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO) then
  begin
    ShowMessage('Problemas na Exclusao da tabela NOVOPLANTIO');
    exit;
  end;

  AdoDataSetmysql.DisableControls;
  while not AdoDataSetmysql.Eof do
  begin
    ADONovoPLantio.Insert;

    // if (AdoDataSetMySql.FieldByName('SETOR').AsSTRING = ' 7') then
    // AdoNovoPlantio.FieldByName('SETOR').AsString := ' 8'
    // else
    ADONovoPLantio.FieldByName('SETOR').AsString :=
      AdoDataSetmysql.FieldByName('SETOR').AsString;

    ADONovoPLantio.FieldByName('QUA').AsString :=
      AdoDataSetmysql.FieldByName('QUADRA').AsString;
    ADONovoPLantio.FieldByName('CULTURA').AsString :=
      AdoDataSetmysql.FieldByName('CULTURA').AsString;

    ADONovoPLantio.FieldByName('CAVALO').AsInteger :=
      AdoDataSetmysql.FieldByName('VARIEDADE').AsInteger;
    ADONovoPLantio.FieldByName('VARIEDADE').AsInteger :=
      AdoDataSetmysql.FieldByName('CLONE').AsInteger;
    ADONovoPLantio.FieldByName('QUANT').AsFloat :=
      AdoDataSetmysql.FieldByName('QUANT').AsFloat;
    ADONovoPLantio.FieldByName('DATA_PLANT').AsDateTime :=
      AdoDataSetmysql.FieldByName('DPLANTIO').AsDateTime;

    ADONovoPLantio.FieldByName('TIPOMOV').AsString := 'E';
    GraveRegistro(ADONovoPLantio, dmadofinan.PATH_TRABALHO, 'NOVOPLANTIO');
    ADONovoPLantio.Post;

    AdoDataSetmysql.Next;
  end;

  Screen.cursor := velhoCursor;

end;

procedure TFrmTransf_MySql_Dbf.Button3Click(Sender: TObject);
var
odef : TfieldDef;
begin
  //
  ADOConnection_Paradox.Connected := true;
  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
  ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
    ' FROM TABCLONE ORDER BY CODIGO';

  ADOTable1.Active := true;
  DataSource1.DataSet := ADOTable1;
  odef := ADOTable1.FieldDefList.FieldByName('COR');

  DBGrid1.DataSource := DataSource1;

end;

procedure TFrmTransf_MySql_Dbf.Button4Click(Sender: TObject);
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
  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
  ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
    ' FROM TABCLONE ORDER BY CODIGO';

  ADOTable1.Active := true;

  while not ADOTable1.Eof do
  begin
    adoVaried.Filtered := false;
    adoVaried.Filter := 'CODNOVO = ' + ADOTable1.FieldByName('CODIGO').AsString;
    adoVaried.Filtered := true;
    if (adoVaried.RecordCount <> 0) then
    begin
      adoVaried.Edit;
      adoVaried.FieldByName('COR').AsInteger := ADOTable1.FieldByName('COR')
        .AsInteger;
      adoVaried.FieldByName('ESTILO').AsInteger :=
        ADOTable1.FieldByName('ESTILO').AsInteger;
      adoVaried.FieldByName('CORFUNDO').AsInteger :=
        ADOTable1.FieldByName('CORFUNDO').AsInteger;
      adoVaried.FieldByName('CORFRENTE').AsInteger :=
        ADOTable1.FieldByName('CORFRENTE').AsInteger;

      GraveRegistro(adoVaried, dmadofinan.PATH_TRABALHO, 'VARIED');
      adoVaried.Post;
    end;
    ADOTable1.Next;
  end;

  { while not ADOTable1.Eof do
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
  }
end;

procedure TFrmTransf_MySql_Dbf.Button5Click(Sender: TObject);


begin
  ADOVaried := TadoDataSet.Create(self);
  ADOVaried := DevolveQuery('SELECT * FROM VARIED ',
      dmadofinan.PATH_TRABALHO, '', ADOVaried);

//  ADODataSet_Paradox.Connection := ADOConnection_Paradox;
 // ADODataSet_Paradox.CommandText := 'SELECT   *       ' +
   // ' FROM TABCLONE ORDER BY CODIGO';

  //ADOTable1.Active := true;
  DataSource1.DataSet := ADOVaried;
//  odef := ADOTable1.FieldDefList.FieldByName('COR');

  DBGrid1.DataSource := DataSource1;
//
end;

procedure TFrmTransf_MySql_Dbf.Button2Click(Sender: TObject);

var
  tsetor: string;
begin

  if cbSetores.ItemIndex = -1 then
  begin
    exit;
  end;

  with cbSetores do
  begin
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;
  end;

  if (ADOConnection2.Connected = true) then
    ADOConnection2.Connected := false;
  if (AdoDataSetmysql.Active = true) then
    AdoDataSetmysql.Active := false;

  ADOConnection2.Connected := true;
  // para acessar o mysql é preciso instalar na máquina o connector Odb para MySql
  // e depois criar uma dns através do programa  C:\Windows\System32\odbcad32.exe
  // para cada máquina que estiver instalado o programa
  // connection string para mysql
  // Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;
  AdoDataSetmysql.Connection := ADOConnection2;
  AdoDataSetmysql.CommandText :=
    'SELECT         pl.SETOR, pl.QUADRA, pl.CULTURA, cv.VARIEDADE, CL.CLONE,cv.DPLANTIO, count(DISTINCT PL.idplanta) AS quant '
    + ' FROM            plantasid pl LEFT OUTER JOIN ' +
    '                         plcavalo cv ON pl.IDPLANTA = cv.IDPLANTA left outer JOIN '
    + '                         plclone CL ON cv.IDPLANTA = CL.IDPLANTA ' +
    ' WHERE        (pl.SETOR = ' + trim(tsetor) +
    ') AND    (not isnull(cv.VARIEDADE) ) ' +
    ' GROUP BY pl.SETOR, pl.QUADRA, pl.CULTURA, cv.VARIEDADE, CL.CLONE ,cv.DPLANTIO'
    + ' ORDER BY pl.SETOR, pl.QUADRA';

  {
    SELECT         pl.SETOR, pl.QUADRA, pl.IDFILA,pl.CULTURA, cv.VARIEDADE, CL.CLONE, count(DISTINCT PL.idplanta) AS quant
    FROM            plantasid pl LEFT OUTER JOIN
    plcavalo cv ON pl.IDPLANTA = cv.IDPLANTA left outer JOIN
    plclone CL ON cv.IDPLANTA = CL.IDPLANTA
    WHERE        (pl.SETOR = 3) AND    (not isnull(cv.VARIEDADE) )
    GROUP BY pl.SETOR, pl.QUADRA, pl.idfila,pl.CULTURA, cv.VARIEDADE, CL.CLONE
    ORDER BY pl.SETOR, pl.QUADRA,pl.IDFila

  }

  AdoDataSetmysql.Active := true;
  DataSource2.DataSet := AdoDataSetmysql;
  DBGrid1.DataSource := DataSource2;

  // para para a tabclone do paradox
  // Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_PARADOX;Initial Catalog=C:\NOVO\TRABALHO

end;

procedure TFrmTransf_MySql_Dbf.cbSetoresEnter(Sender: TObject);
var
  guarde: NovoObj;
begin

  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.qrsetores do
    begin
      First;
      while not Eof do
      begin
        if not(FieldByName('FIM').AsFloat = 0) then
        begin
          Next;
          continue;
        end;
        guarde := NovoObj.Create;
        guarde.cod := FieldByName('COD').AsString;
        Items.AddObject(FieldByName('COD').AsString + ' ' + FieldByName('DESCRI')
          .AsString, guarde);
        Next;
      end;
    end;
  end;

end;

procedure TFrmTransf_MySql_Dbf.ClonesParadox1Click(Sender: TObject);
begin
  Application.CreateForm(TFrmVariedades, FrmVariedades);
  FrmVariedades.ShowModal;

end;

function TFrmTransf_MySql_Dbf.CrietabelaNovoPlantio: Boolean;

begin

  ADONovoPLantio.Recordset := nil;
  ADONovoPLantio.FieldDefs.Clear;
  ADONovoPLantio.Fields.Clear;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'NovoPLantio.DBF') then
  begin
    ADONovoPLantio := DevolveQuery('SELECT * FROM NovoPlantio WHERE ID = NULL',
      dmadofinan.PATH_TRABALHO, '', ADONovoPLantio);
    exit;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'QUA';
    DataType := ftString;
    Size := 3;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'CULTURA';
    DataType := ftString;
    Size := 3;
  end;
  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'VARIEDADE';
    DataType := ftInteger;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'CAVALO';
    DataType := ftInteger;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'DATA_PLANT';
    DataType := ftDate;
  end;
  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT';
    DataType := ftBCD;
  end;

  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOMOV';
    DataType := ftString;
    Size := 1;
  end;
  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;
  end;
  with ADONovoPLantio.FieldDefs.AddFieldDef do
  begin
    Name := 'FILA';
    DataType := ftInteger;
  end;

  ADONovoPLantio.CreateDataSet;
  CrieTabelaSQL('NovoPLantio.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', ADONovoPLantio);

end;

{ procedure TFrmTransf_MySql_Dbf.DataSetInsert1Execute(Sender: TObject);
  begin

  ADOTable1.Append;
  ADOTable1.FieldByName('NOME').AsString := '';
  ADOTable1.Post;
  ADOTable1.Active := false;
  ADOTable1.Active := true;
  ADOTable1.Last;

  DBGrid1.Refresh;

  end;
}
procedure TFrmTransf_MySql_Dbf.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CAFREE;
end;

end.
