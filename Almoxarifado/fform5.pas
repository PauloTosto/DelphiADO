unit fform5;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Grids, Vcl.ImgList, Vcl.StdCtrls,
  Vcl.ExtCtrls, Vcl.Buttons, nTableAdo, db, adodb, funcoes_conversao,funcoes_uti;

type
  TForm5 = class(TForm)
    Panel2: TPanel;
    SpeedButton1: TSpeedButton;
    Label1: TLabel;
    CbMarcarTudo: TCheckBox;
    EdServico: TEdit;
    Panel1: TPanel;
    lbROWCOUNT: TLabel;
    Button1: TButton;
    Button2: TButton;
    ImageList1: TImageList;
    ScrollBox1: TScrollBox;
    adosgDados: TStringGrid;
    edGleba: TEdit;
    Label2: TLabel;
    Label3: TLabel;
    edQuadra: TEdit;
    procedure FormCreate(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure adosgDadosDrawCell(Sender: TObject; ACol, ARow: Integer;
      Rect: TRect; State: TGridDrawState);
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure adosgDadosKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure CbMarcarTudoClick(Sender: TObject);
    procedure adosgDadosMouseMove(Sender: TObject; Shift: TShiftState;
      X, Y: Integer);
    procedure adosgDadosMouseUp(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
  private
    { Private declarations }
     function IndexBMark(Lista:TList;bmark:TBytes):integer;
  public
    { Public declarations }
    // Cocher:array[0..300] of Boolean;
    RegionCheckBox: array [0 .. 500] of HRGN;
    oFiltro: TAdoFiltroEspecial;
    campos: TStrings;
    filtrogleba,filtroquadra,filtroservico: string;
    LinhaMestra: Integer;
    ConstruaCheckBox: Boolean;
    filtrooriginal: string;
    ListaBMark : TList;
  end;

  TobjMark = class(TObject)
    bMark: TBytes;
    mudou: Boolean;
  end;

var
  Form5: TForm5;
  buffer: array [0 .. MAX_PATH - 1] of Char;

  PathAppli: String;
  Bitmap1, Bitmap2, Bitmap3: TBitmap;
  BitmapIcon1, BitmapIcon2, BitmapIcon3: TIcon;
  IconLeft, IconRight, IconWidth, IconTop, IconHeight: Integer;

implementation

{$R *.dfm}

procedure TForm5.adosgDadosDrawCell(Sender: TObject; ACol, ARow: Integer;
  Rect: TRect; State: TGridDrawState);
var
  TypeIcon: TIcon;
begin

  with adosgDados do
  begin
    Canvas.Brush.Style := bsClear;

    If ARow = 0 then // AFFICHE LA PREMIERE LIGNE
    begin
      Canvas.Font.Color := ClWhite;
      Canvas.Font.Size := 8;
      Canvas.Font.Name := 'Arial';
      Canvas.Font.Style := [fsBold];
      Canvas.StretchDraw(Rect, Bitmap1);

      DrawText(Canvas.Handle, PChar(Cells[ACol, ARow]), -1, Rect,
        DT_CENTER or DT_NOPREFIX or DT_VCENTER or DT_SINGLELINE);
    end
    else
    begin

      if ConstruaCheckBox then
      begin
        // POSITION LE L'IMAGE DU CHECKBOX
        Rect.Left := adosgDados.ColWidths[0] div 2;
        Rect.Left := Rect.Left - (16 div 2);

        Rect.Top := Rect.Top + (DefaultRowHeight div 2);
        Rect.Top := Rect.Top - (16 div 2);

        // CREATION DE LA REGION DU CHECKBOX
        IconLeft := Rect.Left;
        IconWidth := (IconLeft + 16); // 16 PIXELS DE LARGE
        IconTop := Rect.Top;
        IconHeight := IconTop + 16; // 16 PIXEL DE HAUT

        RegionCheckBox[ARow] := CreateRectRgn(IconLeft, IconTop, IconWidth,
          IconHeight);
        TypeIcon := BitmapIcon1;
        If (ACol = 0) then
        begin

          if (TobjMark(Objects[1, ARow]).mudou = true) then
            Canvas.StretchDraw(Rect, BitmapIcon2)
          else
            Canvas.StretchDraw(Rect, TypeIcon);

        end;
      end;

    end;

    // LIGNE SELECTIONNEE
    if (gdFocused in State) then
    begin
      if ConstruaCheckBox then
      begin
        Rect.Left := -adosgDados.ColWidths[0] div 2;
        Rect.Left := Rect.Left - (16 div 2);;

        Rect.Top := Rect.Top - (DefaultRowHeight div 2);
        Rect.Top := Rect.Top + (16 div 2);

      end;
      Canvas.Font.Color := clYellow;
      Canvas.Font.Style := [];

      If (ACol = 0) and ConstruaCheckBox then
      begin
        Canvas.StretchDraw(Rect, Bitmap2);

        Rect.Left := adosgDados.ColWidths[0] div 2;
        Rect.Left := Rect.Left - (16 div 2);

        Rect.Top := Rect.Top + (DefaultRowHeight div 2);
        Rect.Top := Rect.Top - (16 div 2);

        if (TobjMark(Objects[1, ARow]).mudou = true) then
          Canvas.StretchDraw(Rect, BitmapIcon2)
        else
          Canvas.StretchDraw(Rect, TypeIcon);
      end;
    end;
  end;

end;

procedure TForm5.FormActivate(Sender: TObject);
begin
  adosgDados.SetFocus;
  LinhaMestra := -1;
  lbROWCOUNT.Caption := 'Atividades:' +
    inttostr(adosgDados.RowCount - adosgDados.FixedRows);

end;

procedure TForm5.adosgDadosKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
var
  i,j: Integer;
  mselecao: TGridRect;
begin

  if (Key = vk_space) and ConstruaCheckBox then
  begin
    mselecao := (Sender as TStringGrid).Selection; // linhas selecionadas
    for i := mselecao.Top to mselecao.Bottom do
    begin
      if (TobjMark(adosgDados.Objects[1, i]).mudou = false) then
      begin
        TobjMark(adosgDados.Objects[1, i]).mudou := true;
        ListaBMark.Add(TobjMark(adosgDados.Objects[1, i]).bMark);
      end
      else
      begin
        j := IndexBMark(ListaBMark,TobjMark(adosgDados.Objects[1, i]).bMark);
        if j <> -1 then
           ListaBMark.Delete(j);
        TobjMark(adosgDados.Objects[1, i]).mudou := false;
      end;
    end;

    adosgDados.Refresh;

  end;

end;

procedure TForm5.adosgDadosMouseMove(Sender: TObject; Shift: TShiftState;
  X, Y: Integer);
var
  MX, MY: Integer;
  Coord: TGridCoord;
begin

  Coord := adosgDados.MouseCoord(X, Y);

  // SI LA LIGNE EST > A ZERO ET LA COLONNE EST = ZER0 ALORS FOCUS SUR LA LIGNE
  If (Coord.Y > 0) and (Coord.X = 0) then
    adosgDados.Row := Coord.Y;

  // POSITONS X,Y DE LA SOURIS SUR LE StringGrid
  MX := Mouse.CursorPos.X - adosgDados.ClientOrigin.X;
  MY := Mouse.CursorPos.Y - adosgDados.ClientOrigin.Y;

  // SI LES COORDONNEES DE LA SOURIS SONT EGALES AUX COORDONEES DE LA REGION DE RegionCheckBox[Coord.Y]
  // ALORS LE CURSEUR DE LA SOURIS CHANGE
  if PtInRegion(RegionCheckBox[Coord.Y], MX, MY) = true then
    adosgDados.Cursor := crHandPoint
  else
    adosgDados.Cursor := crDefault;

end;

procedure TForm5.adosgDadosMouseUp(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
var
j : integer;
begin
  //
  // CHECKBOX True OU False
  If adosgDados.Cursor = crHandPoint then
    if (TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou = false) then
    begin
      TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou := true;
      ListaBMark.Add(TobjMark(adosgDados.Objects[1, adosgDados.Row]).bMark);
    end
    else
    begin
      j := IndexBMark(ListaBMark,TobjMark(adosgDados.Objects[1, adosgDados.Row]).bMark);
        if j <> -1 then
           ListaBMark.Delete(j);

      TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou := false;
    end;

  adosgDados.Refresh;

end;

procedure TForm5.Button1Click(Sender: TObject);
begin
  ModalResult := mrOk;
end;

procedure TForm5.Button2Click(Sender: TObject);
begin
  ModalResult := mrCancel;
end;

procedure TForm5.CbMarcarTudoClick(Sender: TObject);

var
  i,j: Integer;
begin
  if (Sender as TCheckBox).Checked then
  begin
    if (uppercase(trim((Sender as TCheckBox).Caption)) = 'MARCAR TUDO') then
    begin
      (Sender as TCheckBox).Caption := 'Desmarcar Tudo';
      for i := 1 to adosgDados.RowCount - 1 do
      begin
        TobjMark(adosgDados.Objects[1, i]).mudou := true;
        ListaBMark.Add(TobjMark(adosgDados.Objects[1, i]).bMark);
      end;
    end;
  end
  else
  begin
    (Sender as TCheckBox).Caption := 'Marcar Tudo';
    for i := 1 to adosgDados.RowCount - 1 do
    begin
        j := IndexBMark(ListaBMark,TobjMark(adosgDados.Objects[1, i]).bMark);
        if j <> -1 then
           ListaBMark.Delete(j);

      TobjMark(adosgDados.Objects[1, i]).mudou := false;
    end;

  end;
  adosgDados.Refresh;
end;

procedure TForm5.FormCreate(Sender: TObject);
begin
  ListaBMark := TList.Create;
  filtrooriginal := '';
  ConstruaCheckBox := true;
  // RETERTOIRE COURANT
  GetCurrentDirectory(SizeOf(buffer), buffer);
  PathAppli := ExtractFilePath(Application.ExeName);

  // MISE EN FORME DU StringGrid
  with adosgDados do
  begin
    DefaultRowHeight := 21;
    FixedCols := 0;
    FixedRows := 1;

    if ConstruaCheckBox then
    begin
      ColWidths[0] := 50;
      Cells[0, 0] := 'X';
    end;
  end;

  // CREATION DES IMAGES
  BitmapIcon1 := TIcon.Create;
  ImageList1.GetIcon(0, BitmapIcon1); // IMAGE CHECKBOX VIDE

  BitmapIcon2 := TIcon.Create;
  ImageList1.GetIcon(3, BitmapIcon2); // IMAGE CHECKBOX COCHE

  BitmapIcon3 := TIcon.Create;
  ImageList1.GetIcon(4, BitmapIcon3); // IMAGE CHECKBOX GRISE

  Bitmap1 := TBitmap.Create;
  ImageList1.GetBitmap(2, Bitmap1); // IMAGE LIGNE FIXE

  Bitmap2 := TBitmap.Create;
  ImageList1.GetBitmap(1, Bitmap2); // IMAGE DE FOND DU STRINGGRID

end;

procedure TForm5.FormKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  if (Key = vk_escape) then
  begin
    Button2.Click;
    exit;
  end
  else if (Key = 13) then
    Button1.Click
  else
    inherited;

end;

function TForm5.IndexBMark(Lista: TList;  bmark:TBytes): integer;
var
i : integer;
begin
result := -1;
for i := 0 to Lista.Count-1 do
begin

 //  if oFIltro.oTable.CompareBookmarks( TValueBuffer(Lista[i]), TValueBuffer(BMark)) = 0 then
  if oFIltro.oTable.CompareBookmarks( TBytes(Lista[i]), BMark) = 0 then
   begin
      result := i;
      break;
   end;
end;


end;

procedure TForm5.RadioGroup1Click(Sender: TObject);
var
  ind1, linhas, i: Integer;
  omark: TobjMark;
begin
  { if ((Sender as TRadioGroup).ItemIndex = 0) then
    begin
    if (filtrosetores = '') then
    begin
    oFiltro.oTable.Filter := '';
    oFiltro.oTable.Filtered := false
    end
    else
    begin
    oFiltro.oTable.Filter := filtrosetores;
    oFiltro.oTable.Filtered := true;
    end;
    end
    else if ((Sender as TRadioGroup).ItemIndex = 1) then
    begin
    if (filtrosetores = '') then
    begin
    oFiltro.oTable.Filter := 'MENSALISTA = ''X''';
    oFiltro.oTable.Filtered := true;
    end
    else
    begin
    oFiltro.oTable.Filter := 'MENSALISTA = ''X'' AND ' + filtrosetores;
    oFiltro.oTable.Filtered := true;
    end;
    end
    else if ((Sender as TRadioGroup).ItemIndex = 2) then
    begin
    if (filtrosetores = '') then
    begin
    oFiltro.oTable.Filter := 'MENSALISTA = null';
    oFiltro.oTable.Filtered := true;
    end
    else
    begin
    oFiltro.oTable.Filter := '(MENSALISTA = null) AND ' + filtrosetores;
    oFiltro.oTable.Filtered := true;

    end;
    end;

    with adosgDados do
    begin
    for ind1 := FixedRows to RowCount - 1 do
    Rows[ind1].Clear;
    // for ind1 := 0 to ColCount - 1 do
    // Cols[ind1].Clear;

    // ColCount := campos.Count + 1;
    linhas := FixedRows;
    RowCount := oFiltro.oTable.RecordCount + FixedRows;
    if RowCount < (FixedRows + 1) then
    RowCount := FixedRows + 1;
    end;

    with oFiltro.oTable do
    begin
    First;
    while not Eof do
    begin
    with adosgDados do
    begin
    if (RowCount - 1) < linhas then
    RowCount := linhas + 1;
    for i := 0 to campos.Count - 1 do
    begin
    if (FindField(campos[i]).Datatype in [ftFloat]) then
    Cells[i + 1, linhas] := Completestring(Canvas,
    floattostrf(FieldByName(campos[i]).asFloat, ffnumber, 12, 2),
    ColWidths[i + 1], false)
    else
    Cells[i + 1, linhas] := FieldByName(campos[i]).AsString;
    end;

    omark := TobjMark.Create;
    omark.bMark := GetBookMark;
    omark.mudou := false;
    Objects[1, linhas] := omark;
    INC(linhas, 1);
    end;
    next;
    end;
    end;
    lbROWCOUNT.Caption := inttostr(adosgDados.RowCount - adosgDados.FixedRows);
  }
end;

procedure TForm5.SpeedButton1Click(Sender: TObject);
var
  setores: TStrings;
  i: Integer;
  ind1, linhas: Integer;
  omark: TobjMark;
  inc_coluna_CheckBox: Integer;
  lit_AND : string;
begin
  if EdServico.Text = '' then
  begin
     filtroServico := '';
  end
  else
  begin
    filtroservico := '(SERV LIKE ' +
      QUotedStr('%'+EdServico.Text+'%') + ')';
  end;

  if EdGleba.Text = '' then
  begin
     filtroGleba := '';
  end
  else
  begin
    filtroGleba := '(GLEBA = ' +
      QUotedStr(EdGleba.Text) + ')';
  end;

  if EdQuadra.Text = '' then
  begin
     filtroQuadra := '';
  end
  else
  begin
    filtroQuadra := '(QUADRA = ' +
      QUotedStr(EdQuadra.Text) + ')';
  end;

  if (filtroquadra = '') and (filtroGleba = '')and (filtroServico = '') then
  begin
      oFiltro.oTable.Filter := '';
      oFiltro.oTable.Filtered := false;
  end;
  oFiltro.oTable.Filter := '';
  oFiltro.oTable.Filtered := false;
  lit_AND := '';

  if  (filtroServico <> '') then
  begin
      oFiltro.oTable.Filter := filtroServico;
      lit_AND := ' AND ';
  end;
  if  (filtroGleba <> '') then
  begin
      oFiltro.oTable.Filter := oFiltro.oTable.Filter +lit_AND+ filtroGleba;
      lit_AND := ' AND ';
  end;
  if  (filtroQuadra <> '') then
  begin
      oFiltro.oTable.Filter := oFiltro.oTable.Filter +lit_AND+ filtroQuadra;
  end;

 if (oFiltro.oTable.Filter <> '') then
     oFiltro.oTable.Filtered := true;

 if (oFiltro.oTable.RecordCount = 0) then
 begin
   ShowMessage('Pesquisa Invalida');
   exit;
    //oFiltro.oTable.Filter := '';
    //oFiltro.oTable.Filtered := false;
 end;



  if ConstruaCheckBox then
    inc_coluna_CheckBox := 1
  else
  begin
    inc_coluna_CheckBox := 0;
  end;

  with adosgDados do
  begin
    for ind1 := FixedRows to RowCount - 1 do
      Rows[ind1].Clear;
    linhas := FixedRows;
    RowCount := oFiltro.oTable.RecordCount + FixedRows;
    if RowCount < (FixedRows + inc_coluna_CheckBox) then
      RowCount := (FixedRows + inc_coluna_CheckBox);
  end;

  with oFiltro.oTable do
  begin
    First;
    while not Eof do
    begin
      with adosgDados do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat]) then
            Cells[i + inc_coluna_CheckBox, linhas] := Completestring(Canvas,
              floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12, 2),
              ColWidths[i + inc_coluna_CheckBox], false)
          else if (FindField(campos[i]).Datatype in [ftDate, ftDateTime]) then
          begin
            if fieldbyname(campos[i]).AsDateTime = DataVazia() then
              Cells[i + inc_coluna_CheckBox, linhas] := '          '
            else
              Cells[i + inc_coluna_CheckBox, linhas] :=
                datetostr(fieldbyname(campos[i]).AsDateTime);
          end
          else

            Cells[i + inc_coluna_CheckBox, linhas] := fieldbyname(campos[i]).asString;

        end;

        omark := TobjMark.Create;
        omark.bMark := GetBookMark;
        if IndexBMark(ListaBMark,omark.bMark) = -1 then
           omark.mudou := false
        else
           omark.mudou := true;

        Objects[1, linhas] := omark;
        INC(linhas, 1);
      end;
      next;
    end;
  end;
  adosgDados.Refresh;
  lbROWCOUNT.Caption := inttostr(adosgDados.RowCount - adosgDados.FixedRows);

end;

end.
