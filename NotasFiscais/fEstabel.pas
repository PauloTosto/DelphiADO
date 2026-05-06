unit fEstabel;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, ExtCtrls, Grids, DBGrids, Buttons, AdoDb,System.JSON,
  //QuickRpt, QRCtrls,  QRextra,
  StdCtrls, ComCtrls, ToolWin, nTableAdo, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  funcoes_server, funcoes_conversao, DBXJSON,
  MetodoExposto, System.Actions;

type
  TfrmEstabel = class(TForm)
    PnGrid: TPanel;
    DBGrid1: TDBGrid;
    Panel2: TPanel;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ImageList1: TImageList;
    Imprime: TDataSetInsert;
    Sair: TDataSetInsert;
    dsLivro: TDataSource;
    adoLivro: TADODataSet;

    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure FormCreate(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);

    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure SairExecute(Sender: TObject);

    private
      { Private declarations }
      procedure FiltroLivro;
      procedure MonteGrids;
      procedure MonteEdits;

      procedure tblLivroBeforePost(DataSet: TDataSet);
      procedure tblLivroNewRecord(DataSet: TDataSet);
      procedure tblLivroBeforeDelete(DataSet: TDataSet);

    public
      oLivro: TAdoFiltroEspecial;
      Edite: boolean;
      EditeLivro: TArmeEdicao;
      oImprime: TObjImprime;
      { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

const

  COD_A = 0;
  DESC_A = 1;
  ULTDOC_A = 2;

var
  frmEstabel: TfrmEstabel;

implementation

uses u_dmadofinan; // dmtrabalho;
{$R *.DFM}

procedure TfrmEstabel.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TfrmEstabel.FormCreate(Sender: TObject);
begin
  oImprime := TObjImprime.Create;
  Edite := false;

  adoLivro := DevolveQuery('SELECT * FROM LIVRO WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', adoLivro);

  oLivro := TAdoFiltroEspecial.Create(self);

  with oLivro do
    begin
      oTable := adoLivro; // 'TabLivro';
      dsLivro.DataSet := oTable;
      oTable.BeforePost := tblLivroBeforePost;
      oTable.BeforeDelete := tblLivroBeforeDelete;
      oTable.OnNewRecord := tblLivroNewRecord;
    end;

  EditeLivro := TArmeEdicao.Create(self, DBGrid1);
  PnGrid.Visible := false;

  dsLivro.DataSet.active := true;
  with oLivro do
    begin
      DBGrid := DBGrid1;

    end;
  oLivro.oTable.DisableControls;

  // if oLivro.Otable.Active = true then   oLivro.Otable.Active := false;

  MonteGrids;


  // oLivro.Otable.Active := true;

  FiltroLivro;

  oLivro.oTable.EnableControls;
  dsLivro.DataSet.EnableControls;

  // dbGrid1.Visible := false;
  oLivro.DBGrid.DataSource := dsLivro;

  DBGrid1.DataSource := dsLivro;
  // dsDados:= dsLivro;

  PnGrid.Visible := true;
  oLivro.ConfigureDBGrid;

  with DBGrid1 do
    begin
      if width > DBGrid1.parent.width then
        width := DBGrid1.parent.width - 12;
      Left := ((DBGrid1.parent.width - width) div 2) - 1;
    end;

  oLivro.oTable.First;
  oLivro.DBGrid.Refresh;

  MonteEdits;

  with EditeLivro do
    begin
      EPanel.parent := PnGrid.parent;
      Top := PnGrid.Top + 5;
      Left := PnGrid.Left + ((PnGrid.width - EPanel.width) div 2) - 1;
    end;

  // oLivro.DbGrid.SetFocus;
  Edite := true;

end;

procedure TfrmEstabel.FormDestroy(Sender: TObject);
begin
  oImprime.Destroy;
  EditeLivro.Destroy;
  oLivro.oTable.active := false;
  oLivro.Destroy;

end;

procedure TfrmEstabel.FiltroLivro;

var

  i: integer;
  pesqgleba: string;

  bMark: TBookMark;

begin

  with oLivro do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;

  oLivro.oTable := DevolveQuery('SELECT * FROM LIVRO ORDER BY COD',
    dmadofinan.PATH_ESCRITOR, '', oLivro.oTable);

  with oLivro do
    begin
      oTable.EnableControls;

    end;

end;

procedure TfrmEstabel.MonteGrids;
begin
  with oLivro do
    begin
      Campos.Clear;
      Campos.AddValores('COD', 'Codigo', 6, false, 0);
      Campos.AddValores('DESCRI', 'Descricao', 28, false, 0);
      Campos.AddValores('ULTDOC', 'Ult.Número', 15, false, 0);

    end;
end;

procedure TfrmEstabel.MonteEdits;
begin

  with EditeLivro do
    begin
      Clear;

      Add('');

      Cabecalho[Count - 1, 0] := DBGrid1.Columns[COD_A].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[COD_A]);

      Add('');

      Cabecalho[Count - 1, 0] := DBGrid1.Columns[DESC_A].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[DESC_A]);

      Add('');

      Cabecalho[Count - 1, 0] := DBGrid1.Columns[ULTDOC_A].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[ULTDOC_A]);

      ArmeEdicao;
    end;

end;

procedure TfrmEstabel.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeLivro <> nil) and (dsLivro <> nil) then // pecando por excesso
    begin
      EditeLivro.Edite;
      dsLivro.Edit;
    end;
end;

procedure TfrmEstabel.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeLivro <> nil) and (dsLivro <> nil) and (dsLivro.DataSet <> nil) then
    (Sender as TAction).Enabled := dsLivro.DataSet.active and
      dsLivro.DataSet.CanModify and not(dsLivro.DataSet.State in [dsEdit])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmEstabel.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeLivro <> nil then
    begin
      EditeLivro.Inserte;
      dsLivro.DataSet.Insert;
    end;

end;

procedure TfrmEstabel.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeLivro <> nil) and (dsLivro <> nil) and (dsLivro.DataSet <> nil) then
    (Sender as TAction).Enabled := dsLivro.DataSet.active and
      dsLivro.DataSet.CanModify and
      not(dsLivro.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmEstabel.DataSetDelete1Execute(Sender: TObject);
begin
  dsLivro.DataSet.delete;
end;

procedure TfrmEstabel.DataSetDelete1Update(Sender: TObject);
begin
  if (dsLivro <> nil) and (dsLivro.DataSet <> nil) then
    (Sender as TAction).Enabled := dsLivro.DataSet.active and
      dsLivro.DataSet.CanModify and
      not(dsLivro.DataSet.Bof and dsLivro.DataSet.Eof) and
      not(dsLivro.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmEstabel.DataSetPost1Execute(Sender: TObject);

begin

  if dsLivro.DataSet.State in [dsInsert, dsEdit] then
    try
      dsLivro.DataSet.Post;
    except
      dsLivro.DataSet.Cancel;
    end
  else
    dsLivro.DataSet.Cancel;

end;

procedure TfrmEstabel.DataSetPost1Update(Sender: TObject);
begin
  if (EditeLivro <> nil) and (dsLivro <> nil) and (dsLivro.DataSet <> nil) then
    (Sender as TAction).Enabled := dsLivro.DataSet.active and
      dsLivro.DataSet.CanModify and (dsLivro.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmEstabel.DataSetCancel1Execute(Sender: TObject);
begin
  dsLivro.DataSet.Cancel;
end;

procedure TfrmEstabel.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeLivro <> nil) and (dsLivro <> nil) and (dsLivro.DataSet <> nil) then
    (Sender as TAction).Enabled := dsLivro.DataSet.active and
      dsLivro.DataSet.CanModify and (dsLivro.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmEstabel.ImprimeExecute(Sender: TObject);
var
  tempresa: string;

begin

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}
  oImprime.empresa := tempresa;
  oImprime.Cabecalho := 'Listagem Livro';
  oImprime.DBGrid := DBGrid1;
  oImprime.ImprimeDBGrid;

end;

procedure TfrmEstabel.ImprimeUpdate(Sender: TObject);
begin
  if not(PnGrid.Visible) then
    begin
      (Sender as TAction).Enabled := false
    end
  else
    (Sender as TAction).Enabled := true;

end;

procedure TfrmEstabel.tblLivroBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Deleta?', mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
    Abort;
  DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'LIVRO');

end;

procedure TfrmEstabel.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmEstabel.tblLivroBeforePost(DataSet: TDataSet);
BEGIN
  if trim(DataSet.FieldByName('DESCRI').asString) = '' then
    begin
      ShowMessage('Complete Informações');
      Abort;
    end;
  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
    Abort;
  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'LIVRO');
END;

procedure TfrmEstabel.tblLivroNewRecord(DataSet: TDataSet);
var
  TMOV_ID: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJSONArray;
  str: string;
begin

  TMOV_ID := 1;
  if (not dmadofinan.SqlConnection1.Connected) then
    dmadofinan.SqlConnection1.Connected := true;
  ClassTeste := TServerMethods1Client.Create
    (dmadofinan.SqlConnection1.DBXConnection);
  str := 'Select MAX(COD)  from LIVRO';
  arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
    dmadofinan.PATH_ESCRITOR, str, '');
  if (arrayjson.Size > 0) then
    begin
      TMOV_ID := strtoint(trim(arrayjson.Get(0).Value)) + 1;
    end;
  if TMOV_ID <> 0 then
    with DataSet do
      FieldByName('COD').asString := PTInttoStr(TMOV_ID, 2);
  ClassTeste.Destroy;
end;

end.
