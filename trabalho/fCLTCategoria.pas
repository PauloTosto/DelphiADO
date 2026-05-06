unit fCLTCategoria;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ExtCtrls, DB, ADODB, ntableado, funcoes_server,
  funcoes_edite, Vcl.ImgList, Vcl.ComCtrls, Vcl.ToolWin; // , u_DMADO;

type
  TFrmCLTCategoria = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    dsCategoria: TDataSource;
    adoCategoria: TADODataSet;
    adoCategoriaid: TIntegerField;
    adoCategoriacodcad: TStringField;
    adoCategorianome: TStringField;
    adoCategorianasc: TDateField;
    adoCategoriadata_cad: TDateField;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolEditar: TToolButton;
    ToolButton4: TToolButton;
    ToolDelete: TToolButton;
    ToolButton6: TToolButton;
    ToolConfirma: TToolButton;
    ToolButton8: TToolButton;
    ToolCancela: TToolButton;
    ToolButton10: TToolButton;
    ToolSair: TToolButton;
    ImageList1: TImageList;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure DBGrid1Exit(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure ToolInserteClick(Sender: TObject);
    procedure ToolEditarClick(Sender: TObject);
    procedure ToolDeleteClick(Sender: TObject);
  private
    { Private declarations }
    MestreBookMark: TBytes; // TArray<System.Byte>;
    alteroucategoria: boolean;
    procedure tblBeforePost(DataSet: TDataSet);
    procedure tblBeforeDelete(DataSet: TDataSet);

  public
    Odetalhe: TAdoFiltroEspecial;
    EditeDetalhe: TArmeEdicao;
    paicodcad: string;
    { Public declarations }
  end;

var
  FrmCLTCategoria: TFrmCLTCategoria;

implementation

uses U_DmAdoFinan, FCLTCAD;

{$R *.DFM}

procedure TFrmCLTCategoria.DBGrid1Exit(Sender: TObject);
var
  velhoestado: TDataSetState;
begin
  velhoestado := dsCategoria.DataSet.State;
  if dsCategoria.DataSet.State in [dsEdit, dsInsert] then
  begin
    try
      dsCategoria.DataSet.post;
    except
      if velhoestado in [dsEdit] then
      begin
        Keybd_Event(VK_ESCAPE, 0, 0, 0);
        Keybd_Event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, 0);
      end;
      DBGrid1.SetFocus;

    end;
  end;
end;

procedure TFrmCLTCategoria.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = VK_ESCAPE) then
  begin
    if (ActiveControl.ClassName = 'TDBGrid') then
    begin
      if (TDBGrid(ActiveControl).DataSource.DataSet = nil) then
        close
      else if not(TDBGrid(ActiveControl).DataSource.DataSet.State
        in [dsEdit, dsInsert]) then
        close;
    end
    else
      close;
  end;

end;

procedure TFrmCLTCategoria.FormCreate(Sender: TObject);
var
  i: integer;
begin

  alteroucategoria := false;

  frmCLTCAD.Enabled := false;
  SysUtils.FormatSettings.TwoDigitYearCenturyWindow := 20;
  Odetalhe := TAdoFiltroEspecial.create(self);


  // MestreBookMark :=   frmCLTCAD.oMestre.oTable.GetBookmark;

  adoCategoria := DevolveQuery('SELECT * FROM CATEGORIA ORDER BY DESCRICAO',
    dmadofinan.Path_trabalho, '', adoCategoria);

  with Odetalhe do
  begin
    oTable := adoCategoria;
    oTable.Name := 'TabCateg';
    dsCategoria.DataSet := oTable;
    oTable.BeforePost := tblBeforePost;
    oTable.BeforeDelete := tblBeforeDelete;
    DBGrid := DBGrid1;
  end;
  Odetalhe.Campos.Clear;

  Odetalhe.Campos.AddValores('DESCRICAO', 'Categoria', 40, false, 0);
  Odetalhe.Campos.AddValores('NUMCAT', 'Indice', 10, false, 0);
  // Odetalhe.Campos.AddValores('MIN_CALC', 'Sal.Min.Base', 12, false, 0);

  Odetalhe.DBGrid.DataSource := dsCategoria;
  Odetalhe.ConfigureDBGrid;

  EditeDetalhe := TArmeEdicao.create(self, DBGrid1);
  with EditeDetalhe do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGrid1.Columns[0].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGrid1.Columns[0]);

    // Add('');
    Cabecalho[Count - 1, 1] := DBGrid1.Columns[1].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGrid1.Columns[1]);

  end;
  EditeDetalhe.ArmeEdicao;
  with EditeDetalhe do
  begin
    EPanel.Parent := Panel1.Parent;
    Top := Panel1.Top + 60;
    Left := Panel1.Left + 30; // + ((PnGrid.width - Epanel.width) div 2) - 1;
  end;

end;

procedure TFrmCLTCategoria.tblBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;
  DeleteRegistro(DataSet, dmadofinan.Path_trabalho, 'CATEGORIA');
  alteroucategoria := true;
end;

procedure TFrmCLTCategoria.tblBeforePost(DataSet: TDataSet);
var
  tid: integer;
  str: string;
begin
  if (DataSet.FieldByName('DESCRICAO').asString = '') or
    (DataSet.FieldByName('NUMCAT').asInteger = 0) then
  begin
    ShowMessage('Complete Informações');
    Abort;
  end;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;
  // DataSet.FieldByName('CODCAD').AsString := frmCLTCAD.oMestre.oTable.FieldByName('CODCAD').AsString;
  GraveRegistro(DataSet, dmadofinan.Path_trabalho, 'CATEGORIA');
  alteroucategoria := true;
end;

procedure TFrmCLTCategoria.ToolDeleteClick(Sender: TObject);
begin
  dsCategoria.DataSet.Delete;
end;

procedure TFrmCLTCategoria.ToolEditarClick(Sender: TObject);
begin
  //
  if (EditeDetalhe <> nil) and (dsCategoria <> nil) then //
  begin
    EditeDetalhe.Edite;
    dsCategoria.DataSet.Edit;
  end;

end;

procedure TFrmCLTCategoria.ToolInserteClick(Sender: TObject);
begin
  if (EditeDetalhe <> nil) and (dsCategoria <> nil) then //
  begin
    EditeDetalhe.Inserte;
    dsCategoria.DataSet.Insert;
  end;

end;

procedure TFrmCLTCategoria.FormClose(Sender: TObject; var Action: TCloseAction);
var
  ndep: integer;
begin
  if dsCategoria.DataSet.State in [dsEdit, dsInsert] then
    dsCategoria.DataSet.post;

  // frmCLTCAD.adoCLtFilhosMenores := DevolveQuery(frmCLTCAD.strfilhosmenores,
  // dmadofinan.PATH_TRABALHO,'',frmCLTCAD.adoCLtFilhosMenores );

  // frmCLTCAD.oMestre.oTable.GotoBookmark(MestreBookMark);
  // frmCLTCAD.tblCLTCadastCalcFields(frmCLTCAD.oMestre.oTable);

  if alteroucategoria then
  begin

    // adocategoria := TadoDataSet.Create(self);

    adoCategoria := DevolveQuery('SELECT * FROM CATEGORIA ORDER BY DESCRICAO',
      dmadofinan.Path_trabalho, '', adoCategoria);

    frmCLTCAD.DBCBCategoria.Items.Clear;
    adoCategoria.First;
    while not adoCategoria.Eof do
    begin
      frmCLTCAD.DBCBCategoria.Items.Add(adoCategoria.FieldByName('DESCRICAO')
        .asString);
      adoCategoria.Next;
    end;

    // adocategoria.Destroy;

  end;

  frmCLTCAD.Enabled := true;
  Action := CAFREE;
end;

procedure TFrmCLTCategoria.FormDestroy(Sender: TObject);
begin
  EditeDetalhe.Destroy;
  Odetalhe.Destroy;
end;

procedure TFrmCLTCategoria.FormActivate(Sender: TObject);
//var
  //i: integer;
begin
  {if paicodcad <> frmCLTCAD.oMestre.oTable.FieldByName('CODCAD').asString then
  begin
    with Odetalhe do
    begin
      oTable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
          Campos.Total[i] := 0;
    end;
    Odetalhe.oTable := DevolveQuery('SElect *   from cltfilho where CODCAD = '''
      + frmCLTCAD.oMestre.oTable.FieldByName('CODCAD').asString + '''',
      dmadofinan.Path_trabalho, '', Odetalhe.oTable);

    with Odetalhe do
    begin
      oTable.EnableControls;

      if oTable.active = false then
        oTable.active := true;
      oTable.First;
    end;
  end; }
end;

end.
