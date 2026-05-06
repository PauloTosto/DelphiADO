unit fClassMat;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, ExtCtrls, Grids, DBGrids, Buttons, System.JSON,
  // QuickRpt,QRCtrls,  QRextra,
  StdCtrls, ComCtrls, ToolWin, NTableAdo, funcoes_edite,
  funcoes_imprime, DBCtrls, DBActns, ActnList, ImgList, funcoes_obj,
  funcoes_server, adodb, DBXJSON, funcoes_uti, funcoes_conversao,
  Eventos_setget_Text,
  System.Actions,funcoes_uti_API, System.ImageList; // ,U_DMADO;

// dbfuncoes,funcoes,
type
  TfrmClassMat = class(TForm)
    PnGrid: TPanel;
    DsClassMat: TDataSource;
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
    ADOClassMat: TADODataSet;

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
    procedure FiltroClassMat;
    procedure MonteGrids;
    procedure MonteEdits;

    procedure tblClassMatBeforePost(DataSet: TDataSet);
    procedure tblClassMatBeforeDelete(DataSet: TDataSet);

  public
    oClassMat: TAdoFiltroEspecial;
    Edite: boolean;
    EditeClassMat: TArmeEdicao;
    oImprime: TObjImprime;
    DBCBTipo: TDBComboBox;
    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

const

  NOMEMAT_A = 0;
  NOMECONT_A = 1;
  ICODSER_A = 2;

var
  frmClassMat: TfrmClassMat;

implementation

uses U_dmadofinan;
{$R *.DFM}

procedure TfrmClassMat.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TfrmClassMat.FormCreate(Sender: TObject);
begin
  DBCBTipo := TDBComboBox.Create(self);
  with DBCBTipo do
  begin
    parent := self;
    Visible := false;

    Left := 3;
    Top := 75;
    Width := 149;
    Height := 21;
  end;
  Dmadofinan.AtualQuery('TIPOMOV');
  with Dmadofinan.QrTipoMov do
  begin
    // if active = false then active := true;
    First;
    DBCBTipo.Items.clear;
    while not eof do
    begin
      DBCBTipo.Items.Add(uppercase(FieldbyName('DESCRICAO').asString));
      next;
    end;
  end;

  oImprime := TObjImprime.Create;
  Edite := false;

  oClassMat := TAdoFiltroEspecial.Create(self);

  ADOClassMat := DevolveQuery('SELECT * FROM CLASSMAT ',
    Dmadofinan.PATH_ESCRITOR, '', ADOClassMat);

  with oClassMat do
  begin
    oTable := ADOClassMat;
    DsClassMat.DataSet := oTable;
    oTable.BeforePost := tblClassMatBeforePost;
    oTable.BeforeDelete := tblClassMatBeforeDelete;
  end;
  MonteGrids;
  EditeClassMat := TArmeEdicao.Create(self, DBGrid1);
  PnGrid.Visible := false;

  // dsClassMat.Dataset.active := true;
  with oClassMat do
  begin
    DBGrid := DBGrid1;

  end;
  oClassMat.oTable.DisableControls;

  FiltroClassMat;

  oClassMat.oTable.EnableControls;
  DsClassMat.DataSet.EnableControls;

  // dbGrid1.Visible := false;
  oClassMat.DBGrid.DataSource := DsClassMat;

  DBGrid1.DataSource := DsClassMat;
  // dsDados:= dsClassMat;

  PnGrid.Visible := true;
  oClassMat.ConfigureDBGrid;

  with DBGrid1 do
  begin
    if Width > DBGrid1.parent.Width then
      Width := DBGrid1.parent.Width - 12;
    Left := ((DBGrid1.parent.Width - Width) div 2) - 1;
  end;

  oClassMat.oTable.First;
  oClassMat.DBGrid.Refresh;

  MonteEdits;

  with EditeClassMat do
  begin
    EPanel.parent := PnGrid.parent;
    Top := PnGrid.Top + 5;
    Left := PnGrid.Left + ((PnGrid.Width - EPanel.Width) div 2) - 1;
  end;

  // oClassMat.DbGrid.SetFocus;
  Edite := true;

end;

procedure TfrmClassMat.FormDestroy(Sender: TObject);
begin
  oImprime.Destroy;
  EditeClassMat.Destroy;
  oClassMat.oTable.active := false;
  oClassMat.Destroy;

end;

procedure TfrmClassMat.FiltroClassMat;

var

  i: integer;
  pesqgleba: string;

  bMark: TBookMark;

begin

  with oClassMat do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  oClassMat.oTable := DevolveQuery('SELECT * FROM CLASSMAT ',
    Dmadofinan.PATH_ESCRITOR, '', oClassMat.oTable);

  with oClassMat do
  begin
    oTable.EnableControls;
    oTable.First;
  end;

end;

procedure TfrmClassMat.MonteGrids;
begin
  with oClassMat do
  begin
    oTable.FindField('ICODSER').onSetText := TGetSet.TpMovSetText;
    oTable.FindField('ICODSER').onGetText := TGetSet.TpMovGetText;

    Campos.clear;
    Campos.AddValores('NOME_MAT', 'Classe Materiais', 25, false, 0);
    Campos.AddValores('NOME_CONT', 'Léxico Contábil', 25, false, 0);
    Campos.AddValores('ICODSER', 'CATEGORIA ', 25, false, 0);
  end;
end;

procedure TfrmClassMat.MonteEdits;
begin
  with DBCBTipo do
  begin
    Sorted := true;
    DataSource := oClassMat.DBGrid.DataSource;
    DataField := 'ICODSER';
    CharCase := ecUpperCase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  with EditeClassMat do
  begin
    clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[NOMEMAT_A].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[NOMEMAT_A]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGrid1.Columns[NOMECONT_A].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[NOMECONT_A]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGrid1.Columns[ICODSER_A].Title.caption;
    OEdite[Count - 1, 0] := DBCBTipo;

    ArmeEdicao;
  end;

end;

procedure TfrmClassMat.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) then // pecando por excesso
  begin
    EditeClassMat.Edite;
    DsClassMat.Edit;
  end;
end;

procedure TfrmClassMat.DataSetEdit1Update(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) and
    (DsClassMat.DataSet <> nil) then
    (Sender as TAction).Enabled := DsClassMat.DataSet.active and
      DsClassMat.DataSet.CanModify and not(DsClassMat.DataSet.State in [dsEdit])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmClassMat.DataSetInsert1Execute(Sender: TObject);
begin

  if EditeClassMat <> nil then
  begin
    EditeClassMat.Inserte;
    DsClassMat.DataSet.Insert;
  end;

end;

procedure TfrmClassMat.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) and
    (DsClassMat.DataSet <> nil) then
    (Sender as TAction).Enabled := DsClassMat.DataSet.active and
      DsClassMat.DataSet.CanModify and
      not(DsClassMat.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmClassMat.DataSetDelete1Execute(Sender: TObject);
begin
  DsClassMat.DataSet.delete;
end;

procedure TfrmClassMat.DataSetDelete1Update(Sender: TObject);
begin
  if (DsClassMat <> nil) and (DsClassMat.DataSet <> nil) then
    (Sender as TAction).Enabled := DsClassMat.DataSet.active and
      DsClassMat.DataSet.CanModify and
      not(DsClassMat.DataSet.Bof and DsClassMat.DataSet.eof) and
      not(DsClassMat.DataSet.State in [dsEdit, dsInsert])
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmClassMat.DataSetPost1Execute(Sender: TObject);

begin

  if DsClassMat.DataSet.State in [dsInsert, dsEdit] then
    try
      DsClassMat.DataSet.Post;
    except
      DsClassMat.DataSet.Cancel;
    end
  else
    DsClassMat.DataSet.Cancel;

end;

procedure TfrmClassMat.DataSetPost1Update(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) and
    (DsClassMat.DataSet <> nil) then
    (Sender as TAction).Enabled := DsClassMat.DataSet.active and
      DsClassMat.DataSet.CanModify and (DsClassMat.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;
end;

procedure TfrmClassMat.DataSetCancel1Execute(Sender: TObject);
begin
  DsClassMat.DataSet.Cancel;
end;

procedure TfrmClassMat.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeClassMat <> nil) and (DsClassMat <> nil) and
    (DsClassMat.DataSet <> nil) then
    (Sender as TAction).Enabled := DsClassMat.DataSet.active and
      DsClassMat.DataSet.CanModify and (DsClassMat.DataSet.State in dsEditModes)
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmClassMat.ImprimeExecute(Sender: TObject);
var
  tempresa: string;

begin

  tempresa := Dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA}
  tempresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}
  oImprime.empresa := tempresa;
  oImprime.Cabecalho := 'Listagem Classe de Materiais';
  oImprime.DBGrid := DBGrid1;
  oImprime.ImprimeDBGrid;

end;

procedure TfrmClassMat.ImprimeUpdate(Sender: TObject);
begin
  if not(PnGrid.Visible) then
  begin
    (Sender as TAction).Enabled := false
  end
  else
    (Sender as TAction).Enabled := true;

end;

procedure TfrmClassMat.tblClassMatBeforeDelete(DataSet: TDataSet);
var
  str: string;
begin
  if not(MessageDlg('Deleta?', mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
    Abort;
  str := ConstruaDelete((DataSet as TCustomADODataSet), 'MOVEST', 'ID');
  if (str = '') then
  begin
    DataSet.Cancel;
  end
  else
  begin
    if not GenericoAdoEdite(str, Dmadofinan.PATH_ESCRITOR) then
      ShowMessage('Problemas na Edição da tabela:CLASSMAT')
  end;

end;

procedure TfrmClassMat.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmClassMat.tblClassMatBeforePost(DataSet: TDataSet);
var
  tid: integer;
  arrayjson: TJSONARRAY;
  str, cod: string;
BEGIN
  if DataSet.FieldbyName('nome_mat').isNull then
  begin
    ShowMessage('Complete Informações');
    Abort;
  end;
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;
  str := '';
  if DataSet.State in [dsInsert] then
  begin
    tid := 1;
    cod := '';
    str := 'Select MAX(ID),MAX(COD)  from CLASSMAT';
    arrayjson := GenericoPesquisaCampo(str, Dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
    begin
      tid := strtoint(arrayjson.Get(0).Value) + 1;
      cod := PTInttoStr((strtoint(arrayjson.Get(1).Value) + 1), 2);
    end;
    if cod <> '' then
      with DataSet do
        FieldbyName('COD').asString := cod;
    if tid <> 0 then
      with DataSet do
        FieldbyName('ID').asInteger := tid;
    str := ConstruaInclusao((DataSet as TCustomADODataSet), 'CLASSMAT');
  end
  else if DataSet.State in [dsEdit] then
  begin
    str := ConstruaAlteracao((DataSet as TCustomADODataSet), 'CLASSMAT', 'ID');
  end;
  if str <> '' then
  begin
    if not GenericoAdoEdite(str, Dmadofinan.PATH_ESCRITOR) then
      ShowMessage('Problemas na Edição da tabela:CLASSMAT')
  end;

END;

end.
