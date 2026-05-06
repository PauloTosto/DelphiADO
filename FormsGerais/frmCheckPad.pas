unit frmCheckPad;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Grids, Vcl.ImgList, Vcl.StdCtrls,
  Vcl.ExtCtrls, nTableAdo, db, adodb, funcoes_conversao, Vcl.Buttons;

type
  TForm3 = class(TForm)
    ImageList1: TImageList;
    adosgDados: TStringGrid;
    Panel1: TPanel;
    Button1: TButton;
    Button2: TButton;
    Panel2: TPanel;
    CheckBox1: TCheckBox;
    RadioGroup1: TRadioGroup;
    lbROWCOUNT: TLabel;
    SpeedButton1: TSpeedButton;
    Label1: TLabel;
    EdSetores: TEdit;
    procedure adosgDadosDrawCell(Sender: TObject; ACol, ARow: Integer;
      Rect: TRect; State: TGridDrawState);
    procedure adosgDadosMouseMove(Sender: TObject; Shift: TShiftState;
      X, Y: Integer);
    procedure adosgDadosMouseUp(Sender: TObject; Button: TMouseButton;
      Shift: TShiftState; X, Y: Integer);
    procedure FormCreate(Sender: TObject);
    procedure FormKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure Button1Click(Sender: TObject);
    procedure Button2Click(Sender: TObject);
    procedure CheckBox1Click(Sender: TObject);
    procedure adosgDadosKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure RadioGroup1Click(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);

    procedure Alter_adosgDadosKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);

    private
      { Private declarations }
    public
      // Cocher:array[0..300] of Boolean;
      RegionCheckBox: array [0 .. 500] of HRGN;
      oFiltro: TAdoFiltroEspecial;
      campos: TStrings;
      filtrosetores : string;
      FechenaSelecao : boolean;
      { Public declarations }
  end;

  TobjMark = class(TObject)
    bMark: TBytes;
    mudou: boolean;
  end;

var
  Form3: TForm3;
  buffer: array [0 .. MAX_PATH - 1] of Char;

  PathAppli: String;
  Bitmap1, Bitmap2, Bitmap3: TBitmap;
  BitmapIcon1, BitmapIcon2, BitmapIcon3: TIcon;
  IconLeft, IconRight, IconWidth, IconTop, IconHeight: Integer;

implementation

{$R *.dfm}

procedure TForm3.FormActivate(Sender: TObject);
begin
   lbRowCount.Caption := inttostr(adosgdados.RowCount-adosgdados.FixedRows);
end;

procedure TForm3.FormCreate(Sender: TObject);
// var
// Fichier: Textfile;
// I,II,PosG,PosD:Integer;
// ColonneB,ColonneC,Ligne:String;
begin
  FechenaSelecao := false;
  filtrosetores := '';
  // RETERTOIRE COURANT
  GetCurrentDirectory(SizeOf(buffer), buffer);
  PathAppli := ExtractFilePath(Application.ExeName);

  // MISE EN FORME DU StringGrid
  with adosgDados do
    begin
      DefaultRowHeight := 21;
      // ColCount :=3;
      FixedCols := 0;
      FixedRows := 1;
      // RowCount:=250;
      ColWidths[0] := 50;
      // ColWidths[1]:=200;
      // ColWidths[2]:=450;
      Cells[0, 0] := 'X';
      // Cells[1,0]:='Information';
      // Cells[2,0]:='Values';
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

  // OUVRE LE FICHIER ET REMPLISSAGE DU StringGrid
  { assignfile(fichier ,string(buffer)+'\Fichier.txt');
    Reset(FIchier);

    II:=1;

    while not EOF(fichier) do
    begin
    Readln(fichier, Ligne);


    // Remplissage de la Colonne 1
    posG := 0;
    ColonneB := Copy(Ligne , posG, Length(Ligne)-posG);
    posD := pos(':',ColonneB);
    ColonneB:= Copy(Ligne , posG,posd-1);
    adosgDados.Cells[1,II]:= Trim(ColonneB);

    // Remplissage de la Colonne 2
    posG := posD+2;
    ColonneC := Copy(Ligne , posG, Length(Ligne)-posG);
    posD :=length(Ligne);
    ColonneC:= Copy(Ligne , posG,posd-1);
    adosgDados.Cells[2,II]:= ColonneC;

    if ColonneB <>'' then II:=II+1;
    end;
    CloseFile(FIchier);

    adosgDados.RowCount :=II;
    for I:=0 to II do Cocher[I]:=False; }
end;

procedure TForm3.FormKeyDown(Sender: TObject; var Key: Word;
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

procedure TForm3.RadioGroup1Click(Sender: TObject);
var
  ind1, linhas, i: Integer;
  omark: TobjMark;
begin
  if ((Sender as TRadioGroup).ItemIndex = 0) then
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
         oFiltro.oTable.Filter := 'MENSALISTA = ''X'' AND '+ filtrosetores;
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
          oFiltro.oTable.Filter := '(MENSALISTA = null) AND '+filtrosetores;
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
      if RowCount < (FixedRows+1) then
         RowCount := FixedRows+1;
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
                    Cells[i + 1, linhas] :=
                      Completestring(Canvas,
                      floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12,
                      2), ColWidths[i + 1], false)
                  else
                    Cells[i + 1, linhas] := fieldbyname(campos[i]).asString;
                end;

              omark := TobjMark.Create;
              omark.bMark := GetBookMark;
              omark.mudou := false;
              Objects[1, linhas] := omark;
              {
              }
              INC(linhas, 1);
            end;
          next;
        end;
    end;
  lbRowCount.Caption := inttostr(adosgdados.RowCount-adosgdados.FixedRows);
end;

procedure TForm3.SpeedButton1Click(Sender: TObject);
var
setores : TStrings;
i : integer;
  ind1, linhas: Integer;
  omark: TobjMark;

begin
if (trim(EdSetores.Text) = '') then
begin
   filtrosetores :='';
end
else
begin
  filtrosetores :='';
  setores := Descomprime(EdSetores.Text);
  for i := 0 to Setores.Count - 1 do
  begin
      if filtrosetores <> '' then
         filtrosetores := filtrosetores + ' OR ';
      filtrosetores := filtrosetores + '(SETOR = '''+setores[i]+''') ';
  end;
end;
if (RadioGroup1.ItemIndex = 0) then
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
  else if (RadioGroup1.ItemIndex = 1) then
    begin
      if (filtrosetores = '') then
      begin
         oFiltro.oTable.Filter := 'MENSALISTA = ''X''';
         oFiltro.oTable.Filtered := true;
      end
      else
      begin
         oFiltro.oTable.Filter := 'MENSALISTA = ''X'' AND '+ filtrosetores;
         oFiltro.oTable.Filtered := true;
      end;
    end
  else if (RadioGroup1.ItemIndex = 2) then
    begin
        if (filtrosetores = '') then
      begin
         oFiltro.oTable.Filter := 'MENSALISTA = null';
         oFiltro.oTable.Filtered := true;
      end
      else
      begin
          oFiltro.oTable.Filter := '(MENSALISTA = null) AND '+filtrosetores;
         oFiltro.oTable.Filtered := true;

      end;
    end;

  with adosgDados do
    begin
      for ind1 := FixedRows to RowCount - 1 do
        Rows[ind1].Clear;
      linhas := FixedRows;
      RowCount := oFiltro.oTable.RecordCount+ FixedRows;
       if RowCount < (FixedRows+1) then
         RowCount := (FixedRows+1);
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
                    Cells[i + 1, linhas] :=
                      Completestring(Canvas,
                      floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12,
                      2), ColWidths[i + 1], false)
                  else
                    Cells[i + 1, linhas] := fieldbyname(campos[i]).asString;
                end;

              omark := TobjMark.Create;
              omark.bMark := GetBookMark;
              omark.mudou := false;
              Objects[1, linhas] := omark;
              {
              }
              INC(linhas, 1);
            end;
          next;
        end;
    end;
  lbRowCount.Caption := inttostr(adosgdados.RowCount-adosgdados.FixedRows);
end;

procedure TForm3.adosgDadosDrawCell(Sender: TObject; ACol, ARow: Integer;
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
          Canvas.Font.Size := 10;
          Canvas.Font.Name := 'Arial';
          Canvas.Font.Style := [fsBold];
          Canvas.StretchDraw(Rect, Bitmap1);

          DrawText(Canvas.Handle, PChar(Cells[ACol, ARow]), -1, Rect,
            DT_CENTER or DT_NOPREFIX or DT_VCENTER or DT_SINGLELINE);
        end
      else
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
          // SI LA COLONNE 2 EST VIDE L'IMAGE SERA LE CHECKBOX GRISE
          // If Cells[2,Arow]<> '' then TypeIcon:=BitmapIcon1 else
          // TypeIcon:=BitmapIcon3;

          If (ACol = 0) then
            begin
              // SI Cocher[ARow]=1 ALORS L'IMAGE SERA LE CHECKBOX COCHE SINON BitampIcon3 (VIDE OU GRISE)
              // if (Cocher[ARow]=True) and (Cells[2,Arow]<>'') then Canvas.StretchDraw(Rect,BitmapIcon2) else
              // Canvas.StretchDraw(Rect,TypeIcon);


              if (TobjMark(Objects[1, ARow]).mudou = true) then
                Canvas.StretchDraw(Rect, BitmapIcon2)
              else
                Canvas.StretchDraw(Rect, TypeIcon);

            end;

        end;

      // LIGNE SELECTIONNEE
      if (gdFocused in State) then
        begin
          Rect.Left := -adosgDados.ColWidths[0] div 2;
          Rect.Left := Rect.Left - (16 div 2);;

          Rect.Top := Rect.Top - (DefaultRowHeight div 2);
          Rect.Top := Rect.Top + (16 div 2);

          Canvas.Font.Color := clYellow;
          Canvas.Font.Style := [];

          If (ACol = 0) then
            begin
              Canvas.StretchDraw(Rect, Bitmap2);

              Rect.Left := adosgDados.ColWidths[0] div 2;
              Rect.Left := Rect.Left - (16 div 2);

              Rect.Top := Rect.Top + (DefaultRowHeight div 2);
              Rect.Top := Rect.Top - (16 div 2);

              // SI Cocher[ARow]=1 ALORS L'IMAGE SERA LE CHECKBOX COCHE SINON BitampIcon3 (VIDE OU GRISE)
              // if (Cocher[ARow]=True) and (Cells[2,Arow]<>'') then Canvas.StretchDraw(Rect,BitmapIcon2) else
              // Canvas.StretchDraw(Rect,TypeIcon);
              if (TobjMark(Objects[1, ARow]).mudou = true) then
                Canvas.StretchDraw(Rect, BitmapIcon2)
              else
                Canvas.StretchDraw(Rect, TypeIcon);
            end;
        end;
    end;

  // AFFICHE LE LIGNE COCHE DANS LE LABEL
  // if Cocher[adosgDados.Row]=True then
  // Label1.Caption :=adosgDados.Cells[2,adosgDados.Row] else Label1.Caption:='' ;

end;

procedure TForm3.adosgDadosKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
var
  i: Integer;
  mselecao: TGridRect;
begin
  if Key = vk_space then
    begin
      mselecao := (Sender as TStringGrid).Selection; // linhas selecionadas
      for i := mselecao.Top to mselecao.Bottom do
        begin
          if (TobjMark(adosgDados.Objects[1, i]).mudou = false) then
          begin
            // and (adosgDados.Cells[2,adosgDados.Row]<>'')
              TobjMark(adosgDados.Objects[1, i]).mudou := true;
              if fechenaselecao then
                  button1.Click;
          end
          else
            TobjMark(adosgDados.Objects[1, i]).mudou := false;
        end;

      adosgDados.Refresh;

    end;

end;


procedure TForm3.Alter_adosgDadosKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
var
  i: Integer;
  mselecao: TGridRect;
begin
  if Key = vk_space then
    begin
      mselecao := (Sender as TStringGrid).Selection; // linhas selecionadas
      for i := mselecao.Top to mselecao.Bottom do
        begin
          if (TobjMark(adosgDados.Objects[1, i]).mudou = false) then
          begin
              TobjMark(adosgDados.Objects[1, i]).mudou := true;
              button1.Click;
          end
          else
            TobjMark(adosgDados.Objects[1, i]).mudou := false;
        end;

      adosgDados.Refresh;

    end;

end;




procedure TForm3.adosgDadosMouseMove(Sender: TObject; Shift: TShiftState;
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

procedure TForm3.adosgDadosMouseUp(Sender: TObject; Button: TMouseButton;
  Shift: TShiftState; X, Y: Integer);
begin

  // CHECKBOX True OU False
  If adosgDados.Cursor = crHandPoint then

    if (TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou = false) then
    begin
      TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou := true;
      if fechenaselecao then
         button1.Click;
    end
    else
      TobjMark(adosgDados.Objects[1, adosgDados.Row]).mudou := false;

  adosgDados.Refresh;

end;




procedure TForm3.Button1Click(Sender: TObject);
begin
  ModalResult := mrOk;
end;

procedure TForm3.Button2Click(Sender: TObject);
begin
  ModalResult := mrCancel;
end;

procedure TForm3.CheckBox1Click(Sender: TObject);
var
  i: Integer;
begin
  if (Sender as TCheckBox).Checked then
    begin
      (Sender as TCheckBox).Caption := 'Desmarcar Todos';
      for i := 1 to adosgDados.RowCount - 1 do
        begin
          TobjMark(adosgDados.Objects[1, i]).mudou := true;
        end;
    end
  else
    begin
      (Sender as TCheckBox).Caption := 'Marcar Todos';
      for i := 1 to adosgDados.RowCount - 1 do
        begin
          TobjMark(adosgDados.Objects[1, i]).mudou := false;
        end;
    end;
  adosgDados.Refresh;
end;

end.
