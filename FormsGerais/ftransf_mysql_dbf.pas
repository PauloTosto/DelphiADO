unit ftransf_mysql_dbf;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls, Db, AdoDb,
  Vcl.Grids, Vcl.DBGrids, Vcl.ActnList, Vcl.DBActns, funcoes_server,
  funcoes_conversao, Vcl.Menus,funcoes_transf_dbf;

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
    // ADOConnection1: TADOConnection;
    procedure Button1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure ClonesParadox1Click(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    private
      ADOConnection2: TADOConnection;
      AdoDataSetmysql: TADODataSet;
      function CrietabelaNovoPlantio:Boolean;


    public
      { Public declarations }

  end;

    NovoObj = class(TObject)
    cod: string;
  end;


var
  FrmTransf_MySql_Dbf: TFrmTransf_MySql_Dbf;

implementation

uses u_dmadofinan,fvariedades;
{$R *.dfm}

procedure TFrmTransf_MySql_Dbf.FormCreate(Sender: TObject);
begin
  ADOConnection2 := TADOConnection.Create(self);
  ADOConnection2.ConnectionString :=
    'Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;';
  ADOConnection2.LoginPrompt := false;
  AdoDataSetmysql := TADODataSet.Create(self);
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
tsetor,str :string;
   velhoCursor : Tcursor;
begin

 if cbSetores.ItemIndex = -1 then
    begin
      exit;
    end;

  if AdoDataSetmysql.RecordCount = 0 then exit;

    velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;


  CrietabelaNovoPlantio;

  AdoDataSetmysql.First;
  tsetor := AdoDataSetmysql.FieldByName('SETOR').AsString;

{  AdoDataSetmysql.CommandText :=
    'SELECT         pl.SETOR, pl.QUADRA, pl.CULTURA, cv.VARIEDADE, CL.CLONE, count(DISTINCT PL.idplanta) AS quant '
    + ' FROM            plantasid pl LEFT OUTER JOIN ' +
    '                         plcavalo cv ON pl.IDPLANTA = cv.IDPLANTA left outer JOIN '
    + '                         plclone CL ON cv.IDPLANTA = CL.IDPLANTA ' +
    ' WHERE        (pl.SETOR = '+trim(tsetor)+') AND    (not isnull(cv.VARIEDADE) ) ' +
    ' GROUP BY pl.SETOR, pl.QUADRA, pl.CULTURA, cv.VARIEDADE, CL.CLONE ' +
    ' ORDER BY pl.SETOR, pl.QUADRA';


   {
   SELECT         pl.SETOR, pl.QUADRA, pl.IDFILA,pl.CULTURA, cv.VARIEDADE, CL.CLONE, count(DISTINCT PL.idplanta) AS quant
FROM            plantasid pl LEFT OUTER JOIN
                         plcavalo cv ON pl.IDPLANTA = cv.IDPLANTA left outer JOIN
                         plclone CL ON cv.IDPLANTA = CL.IDPLANTA
WHERE        (pl.SETOR = 3) AND    (not isnull(cv.VARIEDADE) )
GROUP BY pl.SETOR, pl.QUADRA, pl.idfila,pl.CULTURA, cv.VARIEDADE, CL.CLONE
ORDER BY pl.SETOR, pl.QUADRA,pl.IDFila

   }

    str := 'DELETE FROM NOVOPLANTIO WHERE SETOR = '''+tsetor+'''';
      if not GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO) then
        begin
          ShowMessage('Problemas na Exclusao da tabela NOVOPLANTIO');
          exit;
        end;


 AdoDataSetmysql.DisableControls;
  while not AdoDataSetMySql.Eof do
    begin
          AdoNovoPlantio.Insert;
          AdoNovoPlantio.FieldByName('SETOR').AsString :=
            AdoDataSetMySql.FieldByName('SETOR').AsSTRING;
          AdoNovoPlantio.FieldByName('QUA').AsString :=
            AdoDataSetMySql.FieldByName('QUADRA').AsSTRING;
          AdoNovoPlantio.FieldByName('CULTURA').AsString :=
            AdoDataSetMySql.FieldByName('CULTURA').AsString;

          AdoNovoPlantio.FieldByName('CAVALO').AsInteger :=
            AdoDataSetMySql.FieldByName('VARIEDADE').AsInteger;
          AdoNovoPlantio.FieldByName('VARIEDADE').AsInteger :=
            AdoDataSetMySql.FieldByName('CLONE').AsInteger;
          AdoNovoPlantio.FieldByName('QUANT').AsFloat :=
            AdoDataSetMySql.FieldByName('QUANT').AsFloat;
          AdoNovoPlantio.FieldByName('DATA_PLANT').AsDateTime :=
            AdoDataSetMySql.FieldByName('DPLANTIO').AsDateTime;

          AdoNovoPlantio.FieldByName('TIPOMOV').AsString := 'E';
          GraveRegistro(AdoNovoPlantio, dmadofinan.PATH_TRABALHO, 'NOVOPLANTIO');
          AdoNovoPlantio.Post;

      AdoDataSetMySql.Next;
    end;

  Screen.cursor := velhoCursor;


end;

{procedure TFrmTransf_MySql_Dbf.Button2Click(Sender: TObject);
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
 }
{procedure TFrmTransf_MySql_Dbf.Button4Click(Sender: TObject);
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
 }
procedure TFrmTransf_MySql_Dbf.Button2Click(Sender: TObject);

var
tsetor :string;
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
    ' WHERE        (pl.SETOR = '+trim(tsetor)+') AND    (not isnull(cv.VARIEDADE) ) ' +
    ' GROUP BY pl.SETOR, pl.QUADRA, pl.CULTURA, cv.VARIEDADE, CL.CLONE ,cv.DPLANTIO' +
    ' ORDER BY pl.SETOR, pl.QUADRA';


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
          while not eof do
            begin
              if not(FieldbyName('FIM').AsFloat = 0) then
                begin
                  Next;
                  continue;
                end;
              guarde := NovoObj.Create;
              guarde.cod := FieldbyName('COD').asString;
              Items.AddObject(FieldbyName('COD').asString + ' ' +
                FieldbyName('DESC').asString, guarde);
              Next;
            end;
        end;
    end;

end;

procedure TFrmTransf_MySql_Dbf.ClonesParadox1Click(Sender: TObject);
begin
Application.CreateForm(TFrmVariedades,FrmVariedades);
FrmVariedades.ShowModal;

end;

function TFrmTransf_MySql_Dbf.CrietabelaNovoPlantio: Boolean;


begin

  AdoNovoPLantio.Recordset := nil;
  AdoNovoPLantio.FieldDefs.Clear;
  AdoNovoPLantio.Fields.Clear;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'PLantioQua.DBF') then
    begin
      AdoNovoPLantio := DevolveQuery('SELECT * FROM PLantioQua WHERE ID = NULL',
        dmadofinan.PATH_TRABALHO, '', AdoNovoPLantio);
      exit;
    end;

  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftString;
      Size := 3;
    end;

  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'CULTURA';
      DataType := ftString;
      Size := 3;
    end;
  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'VARIEDADE';
      DataType := ftInteger;
    end;

  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'CAVALO';
      DataType := ftInteger;
    end;


  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_PLANT';
      DataType := ftDate;
    end;
 with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
    end;

  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOMOV';
      DataType := ftString;
      Size := 1;
    end;
  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftString;
      Size := 2;
    end;
  with AdoNovoPLantio.FieldDefs.AddFieldDef do
    begin
      Name := 'FILA';
      DataType := ftInteger;
    end;


  AdoNovoPLantio.CreateDataSet;
  CrieTabelaSQL('NovoPLantio.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', AdoNovoPLantio);

end;

{procedure TFrmTransf_MySql_Dbf.DataSetInsert1Execute(Sender: TObject);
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
