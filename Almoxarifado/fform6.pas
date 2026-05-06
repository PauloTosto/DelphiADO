unit fform6;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Grids, Vcl.ImgList, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Buttons, nTableAdo, db, adodb, funcoes_conversao,
  funcoes_uti,
  Vcl.DBGrids, Vcl.DBCtrls,funcoes_excel, Vcl.OleServer, ExcelXP;

type
  TForm6 = class(TForm)
    Panel2: TPanel;
    sbExcel: TSpeedButton;
    Label1: TLabel;
    CbMarcarTudo: TCheckBox;
    EdServico: TEdit;
    Panel1: TPanel;
    lbROWCOUNT: TLabel;
    Button1: TButton;
    Button2: TButton;
    ImageList1: TImageList;
    edGleba: TEdit;
    Label2: TLabel;
    Label3: TLabel;
    edQuadra: TEdit;
    DataSource1: TDataSource;
    SaveDialog1: TSaveDialog;
    ExcelApplication1: TExcelApplication;
    ScrollBox1: TScrollBox;
    DBGrid1: TDBGrid;
    procedure FormCreate(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    // procedure adosgDadosDrawCell(Sender: TObject; ACol, ARow: Integer;
    // Rect: TRect; State: TGridDrawState);
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    // procedure adosgDadosKeyDown(Sender: TObject; var Key: Word;
    // Shift: TShiftState);
    procedure CbMarcarTudoClick(Sender: TObject);
    // procedure adosgDadosMouseMove(Sender: TObject; Shift: TShiftState;
    // X, Y: Integer);
    // procedure adosgDadosMouseUp(Sender: TObject; Button: TMouseButton;
    // Shift: TShiftState; X, Y: Integer);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure DBGrid1DrawColumnCell(Sender: TObject; const Rect: TRect;
      DataCol: Integer; Column: TColumn; State: TGridDrawState);
    procedure DBGrid1KeyPress(Sender: TObject; var Key: Char);
    procedure DBGrid1CellClick(Column: TColumn);
    procedure EdServicoChange(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
    // Cocher:array[0..300] of Boolean;
    // RegionCheckBox: array [0 .. 500] of HRGN;
    oFiltro: TAdoFiltroEspecial;
    campos: TStrings;
    filtrogleba, filtroquadra, filtroservico: string;
    LinhaMestra: Integer;
    ConstruaCheckBox: Boolean;
    filtrooriginal: string;
    // ListaBMark: TList;
    campoCheck: string;

  end;

  TobjMark = class(TObject)
    bmark: TBytes;
    mudou: Boolean;
  end;

var
  Form6: TForm6;
  buffer: array [0 .. MAX_PATH - 1] of Char;

  PathAppli: String;
  Bitmap1, Bitmap2, Bitmap3: TBitmap;
  BitmapIcon1, BitmapIcon2, BitmapIcon3: TIcon;
  IconLeft, IconRight, IconWidth, IconTop, IconHeight: Integer;

implementation

{$R *.dfm}

procedure TForm6.FormActivate(Sender: TObject);
begin
  DBGrid1.SetFocus;
  LinhaMestra := -1;
  lbROWCOUNT.Caption := 'Atividades:' + inttostr(oFiltro.oTable.RecordCount);

end;

procedure TForm6.Button1Click(Sender: TObject);
begin
  ModalResult := mrOk;
end;

procedure TForm6.Button2Click(Sender: TObject);
begin
  ModalResult := mrCancel;
end;

procedure TForm6.CbMarcarTudoClick(Sender: TObject);

var
  i, j: Integer;
  bmark: TBytes;
begin
  if ConstruaCheckBox = false then exit;

  if (Sender as TCheckBox).Checked then
  begin
    if (uppercase(trim((Sender as TCheckBox).Caption)) = 'MARCAR TUDO') then
    begin
      (Sender as TCheckBox).Caption := 'Desmarcar Tudo';
      bmark := oFiltro.oTable.GetBookmark;
      oFiltro.oTable.DisableControls;
      oFiltro.oTable.First;
      while not oFiltro.oTable.Eof do
      begin
        oFiltro.oTable.Edit;
        oFiltro.oTable.FieldByName(campoCheck).AsString := 'X';
        oFiltro.oTable.Post;
        oFiltro.oTable.Next;
      end;
      oFiltro.oTable.GotoBookmark(bmark);
      oFiltro.oTable.EnableControls;
    end;
  end
  else
  begin
    (Sender as TCheckBox).Caption := 'Marcar Tudo';
    bmark := oFiltro.oTable.GetBookmark;
    oFiltro.oTable.DisableControls;
    oFiltro.oTable.First;
    while not oFiltro.oTable.Eof do
    begin
      oFiltro.oTable.Edit;
      oFiltro.oTable.FieldByName(campoCheck).AsString := ' ';
      oFiltro.oTable.Post;
      oFiltro.oTable.Next;
    end;
    oFiltro.oTable.GotoBookmark(bmark);
    oFiltro.oTable.EnableControls;

  end;

end;

procedure TForm6.DBGrid1CellClick(Column: TColumn);
begin
 if ConstruaCheckBox = false then exit;

  if (uppercase(Column.FieldName) <> upperCase(campoCheck)) then exit;

  if not(Column.Field.DataSet.State in [dsInsert, dsEdit]) then
    Column.Field.DataSet.Edit;

  if (oFiltro.oTable.FieldByName(campoCheck).AsString  = 'X') then
    oFiltro.oTable.FieldByName(campoCheck).AsString  := ' '
  else
    oFiltro.oTable.FieldByName(campoCheck).AsString  := 'X';
  Column.Field.DataSet.Post;
end;

procedure TForm6.DBGrid1DrawColumnCell(Sender: TObject; const Rect: TRect;
  DataCol: Integer; Column: TColumn; State: TGridDrawState);

const
  IsChecked: array [Boolean] of Integer = (DFCS_BUTTONCHECK, DFCS_BUTTONCHECK or
    DFCS_CHECKED);
var
  DrawState: Integer;
  DrawRect: TRect;
begin

  inherited;

  if (uppercase(Column.Field.FieldName) = uppercase(campoCheck)) then
  begin
    DrawRect := Rect;
    InflateRect(DrawRect, -1, -1);
    // DrawState := IsChecked[Column.Field.AsBoolean];
    DBGrid1.Canvas.FillRect(Rect);
    if DBGrid1.Columns.Items[DataCol].Field.AsString = 'X' then
      DrawFrameControl(DBGrid1.Canvas.Handle, DrawRect, DFC_BUTTON,
        DFCS_BUTTONCHECK or DFCS_CHECKED)
    else
      DrawFrameControl(DBGrid1.Canvas.Handle, DrawRect, DFC_BUTTON,
        DFCS_BUTTONCHECK);
  end;

end;

procedure TForm6.DBGrid1KeyPress(Sender: TObject; var Key: Char);
begin
  // if (Key = Chr(9)) then
  // Exit;

  if ConstruaCheckBox = false then exit;

  if (Key = Chr(32)) then //or (Key = Chr(20)) then
  begin
    if not(oFiltro.oTable.State in [dsInsert, dsEdit]) then
      oFiltro.oTable.Edit;
    if (oFiltro.oTable.FieldByName(campoCheck).AsString = 'X') then
      oFiltro.oTable.FieldByName(campoCheck).AsString := ' '
    else
      oFiltro.oTable.FieldByName(campoCheck).AsString := 'X';
    oFiltro.oTable.Post;

  end;
  // if (uppercase(DBGrid1.SelectedField.FieldName)
  // = uppercase(DBCheckBox1.DataField)) then
  // begin
  // DBCheckBox1.SetFocus;
  // SendMessage(DBCheckBox1.Handle, WM_Char, Word(Key), 0);
  // end;
end;

procedure TForm6.EdServicoChange(Sender: TObject);
var
lit_AND:string;
begin
//
  if trim(EdServico.Text) = '' then
  begin
    filtroservico := '';
  end
  else
  begin
    filtroservico := '(SERV LIKE ' +
      QUotedStr('%' + EdServico.Text + '%') + ')';
  end;

  if trim(edGleba.Text) = '' then
  begin
    filtrogleba := '';
  end
  else
  begin
    filtrogleba := '(GLEBA LIKE ' +   QUotedStr('%' + EdGleba.Text + '%') + ')';
  end;

  if trim(edQuadra.Text) = '' then
  begin
    filtroquadra := '';
  end
  else
  begin
    filtroquadra := '(QUADRA LIKE ' + QUotedStr('%' + EdQuadra.Text + '%') + ')';
  end;

  if (filtroquadra = '') and (filtrogleba = '') and (filtroservico = '') then
  begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := False;
  end;
  oFiltro.oTable.Filter := '';
  oFiltro.oTable.Filtered := False;
  lit_AND := '';

  if (filtroservico <> '') then
  begin
    oFiltro.oTable.Filter := filtroservico;
    lit_AND := ' AND ';
  end;
  if (filtrogleba <> '') then
  begin
    oFiltro.oTable.Filter := oFiltro.oTable.Filter + lit_AND + filtrogleba;
    lit_AND := ' AND ';
  end;
  if (filtroquadra <> '') then
  begin
    oFiltro.oTable.Filter := oFiltro.oTable.Filter + lit_AND + filtroquadra;
  end;

  if (oFiltro.oTable.Filter <> '') then
    oFiltro.oTable.Filtered := True;

{  if (oFiltro.oTable.RecordCount = 0) then
  begin
    ShowMessage('Pesquisa Invalida');
    Exit;
    // oFiltro.oTable.Filter := '';
    // oFiltro.oTable.Filtered := false;
  end;
 }


end;

procedure TForm6.FormCreate(Sender: TObject);
begin
  campoCheck := 'MUDOU';
  DBGrid1.Options := DBGrid1.Options - [dgEditing];
  filtrooriginal := '';
  ConstruaCheckBox := True;
end;

procedure TForm6.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = vk_escape) then
  begin
    Button2.Click;
    Exit;
  end
  else if (Key = 13) then
    Button1.Click
  else
    inherited;

end;

procedure TForm6.RadioGroup1Click(Sender: TObject);
var
  ind1, linhas, i: Integer;
  omark: TobjMark;
begin
end;

procedure TForm6.sbExcelClick(Sender: TObject);
var
titulo,periodo:string;
ListaTotal : TStrings;
begin
//
if oFiltro.otable.RecordCount < 1 then
    exit;
 // if PageControl1.TabIndex = 0 then
 // begin
 titulo := self.Caption;
 ListaTotal := nil;
    NovoGenericoExportaExcel(titulo, periodo, oFiltro.otable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, ListaTotal);

end;

end.

//titulo com
{
type
  TAccessDBGrid = class(TDBGrid);

procedure TForm1.DBGrid1DrawColumnCell(Sender: TObject;
  const Rect: TRect; DataCol: Integer; Column: TColumn;
  State: TGridDrawState);
var
  S1, S2: String;
begin
  with TAccessDBGrid(DBGrid1) do
  begin
    // Increase title height
    // Titelhöhe vergrössern
    RowHeights[0] := 32;

    Canvas.Brush.Style := bsClear;

    // Column Titles
    // Spalten Titel setzen
    case Column.Index of
    0: begin
         Column.Title.Caption := '';
         S1 := 'Row 1';
         S2 := 'Row 2';
       end;
    1: begin
         Column.Title.Caption := '';
         S1 := 'Row 1';
         S2 := 'Row 2';
       end;
    end;
    // write title:
    // Titel ausgeben:
    Canvas.TextOut(Rect.Left+2, 2, S1);
    Canvas.TextOut(Rect.Left+2, 16, S2);
  end;
end;


}
/// outra
///
{try override procedure TCustomDBGrid.DrawCellBackground to force background color of title:

procedure TMyDBGrid.DrawCellBackground(const ARect: TRect; AColor: TColor; AState: TGridDrawState; ACol, ARow: integer);
begin
  if (FLastSortedColumnIdx = ACol) and (ACol >= 0) and (ARow = -1) then
    AColor := Columns[ACol].Title.Color;

  inherited;
end;
FLastSortedColumnIdx is field where you have Column.Index of sorted column stored.

Should work in Delphi XE3.

 }
