unit nTableAdo;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, vcl.DBGrids, funcoes_obj, comctrls, ADODB, OleDB, AdoInt, vcl.Grids,
  funcoes_conversao;
// DBTables,
// , funcoes_edite;
// dbfuncoes,

type

  TAdoFiltroEspecial = class(TComponent)
  private
  public
    oTable: TADODataSet;
    Detalhe: Boolean;
    Campos: TStringCampos;
    DbGrid: TDBGRID;
    // objEdite : TArmeEdicao;
    sbTotal: TStatusBar;
    sbTotalGeral: TStatusBar;
    sgTotal: TStringGrid;
    testenumerico: Boolean;
    decimal: integer;
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure ConfigureDBGrid;
    // deverá ser  o método de uma classe nova do TDBGrid
    Procedure ColocaTotal;
    Procedure ColocaTotalStringGrid;
    procedure MudeData_30121899(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure AdjustColumnWidths(DbGrid: TDBGRID);
    procedure DBGridTitleClick(Column: TColumn);
    { Public declarations }
  published
    // function PegPonteiro(oTable:TAdoTable1;GetMode: TGetMode; CbookMark:LongInt):Boolean;
    { Published declarations }
  end;

procedure FuncaoSoma(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
procedure FuncaoSub(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
procedure IndFuncaoSoma(var Campos: TStringCampos; nome_field: string;
  valor: double; sinal: Boolean; geral: Boolean);

implementation

{ TAdoFiltroEspecial }

procedure TAdoFiltroEspecial.ColocaTotal;
var
  i: integer;
begin
  if (oTable <> nil) and oTable.ControlsDisabled then
    exit;
  if (sbTotal = nil) then
    exit;

  sbTotal.Top := DbGrid.Top + DbGrid.Height + 2;
  sbTotal.Left := 14 + DbGrid.Left;
  { if sbTotal.Visible = false then
    sbTotal.Visible := true; }
  for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    begin
      // if DbGrid.Columns[i].Visible then
      // begin
      if (i < sbTotal.Panels.Count) then
      begin
        sbTotal.Panels[i].Text :=
          trim(floattostrf(Campos.Total[i], ffnumber, 12, decimal));
        if sbTotalGeral <> nil then
          sbTotalGeral.Panels[i].Text :=
            trim(floattostrf(Campos.TotalGeral[i], ffnumber, 12, decimal));
      end;
      // end;

    end;
end;

procedure TAdoFiltroEspecial.ColocaTotalStringGrid;
var
  i: integer;
  cont: integer;
begin
  if (oTable <> nil) and oTable.ControlsDisabled then
    exit;
  if (sgTotal = nil) then
    exit;

  sgTotal.Top := DbGrid.Top + DbGrid.Height + 2;
  sgTotal.Left := DbGrid.Left;
  cont := 0;
  for i := 0 to Campos.Count - 1 do
  begin
    if Campos.Soma[i] then
    begin
      Inc(cont, 1);
      // if (i < sgTotal.ColCount) then
      // begin

      sgTotal.Cells[cont, 1] := completestring(sgTotal.Canvas,
        floattostrf(Campos.Total[i], ffnumber, 12, 2),
        sgTotal.ColWidths[cont], false);
      // trim(floattostrf(Campos.Total[i], ffnumber, 12, 2));

      // if sbTotalGeral <> nil then
    end;
  end;

end;

procedure TAdoFiltroEspecial.ConfigureDBGrid;
var
  i, ind: integer;
  owidth, tamanho: integer;
  texto: string;
  fator: double;
begin
  DbGrid.Columns.Clear;

  // with TCustomDbGrid(DBGrid) do
  // Options := Options - [goColMoving];
  for i := 0 to Campos.Count - 1 do
  begin
    DbGrid.Columns.Add;
    DbGrid.Columns[i].FieldName := Campos[i];
    DbGrid.Columns[i].Title.Caption := Campos.Cabecalho[i];

    if (DbGrid.Columns[i].Field = nil) then
      continue;
    if TCampo(Campos.Objects[i]).tamanho > 0 then
    begin
      // tamanho := DBGrid.Columns[i].Width;
      owidth := DbGrid.Columns[i].Field.DisplayWidth;
      DbGrid.Columns[i].Field.DisplayWidth := Campos.tamanho[i];
      tamanho := DbGrid.Columns[i].Width;
      if (DbGrid.Columns[i].Field.DataType in [ftString]) then
      begin
        // tamanho := DBGrid.Columns[i].Width;
        // owidth := DBGrid.Columns[i].Field.DisplayWidth;
        // DBGrid.Columns[i].Field.DisplayWidth := Campos.tamanho[i];
        // tamanho := DBGrid.Columns[i].Width;
        DbGrid.Columns[i].Field.DisplayWidth := owidth;
        DbGrid.Columns[i].Width := tamanho;
      end;
      { if (DBGrid.Columns[i].Field.DataType in [ftString]) then
        begin
        //texto := DBGrid.Columns[i].Field.DisplayText;
        //tamanho := DBGrid.Canvas.TextWidth(DBGrid.Columns[i].Field.DisplayText);
        // fator := tamanho / Length(trim(texto));
        //if (Campos.tamanho[i] * fator) > DBGrid.Columns[i].Width then
        // DBGrid.Columns[i].Width := Trunc(Campos.tamanho[i] * fator)
        //else
        DBGrid.Columns[i].Width := tamanho;
        end; }
    end;
    // (taLeftJustify, taRightJustify, taCenter);
    if (DbGrid.Columns[i].Field.DataType in [ftfloat]) or
      (DbGrid.Columns[i].Field.DataType in [ftbcd]) then
    begin
      DbGrid.Columns[i].Title.Alignment := taRightJustify;
      if testenumerico then
      begin
        // TBCDField(DbGrid.Columns[i].Field).EditFormat := '#,###,##0.00';
        // TBCDField(DbGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
      end
      else
      begin
        TBCDField(DbGrid.Columns[i].Field).EditFormat := '#,###,##0.00';
        TBCDField(DbGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
      end;
    end;
    if (DbGrid.Columns[i].Field.DataType in [ftDate]) or
      (DbGrid.Columns[i].Field.DataType in [ftDateTime]) then
    begin
      DbGrid.Columns[i].Title.Alignment := taCenter;
      DbGrid.Columns[i].Field.OnGetText := MudeData_30121899;
    end;
  end;

  if sbTotal <> nil then
  begin
    sbTotal.Width := 0; // 14;
    sbTotal.Panels.Clear;
  end;
  // se o total fôr stringGrid
  if sgTotal <> nil then
  begin
    sgTotal.Width := 70; // 14;
    sgTotal.RowCount := 2;
    sgTotal.ColCount := 1;
    sgTotal.ColWidths[0] := 60;
    sgTotal.Cells[0, 1] := 'Totais';
    sgTotal.Height := (sgTotal.DefaultRowHeight * 3);
  end;


  // DbGrid.Width := IndicatorWidth + DbGrid.Columns.Count + 21; // 14;
  // 21 é o width do scrool vertical...
  // if (DbGrid.Columns.Count < 5) then
  // DbGrid.Width := DbGrid.Width + 12;

  DbGrid.Width := 0;
  if (dgIndicator in DbGrid.Options) then
  begin
    DbGrid.Width := 21;
    if dgIndicator in DbGrid.Options then
      DbGrid.Width := DbGrid.Width + 14;
    // 14 é o width da coluna indicator
  end;

  { if dgColLines in DBGrid.Options then
    DBGrid.width := DBGrid.width + (DBGrid.Columns.Count*2);

    //add indicator column width
    if dgIndicator in DBGrid.Options then
    DBGrid.width := DBGrid.width + IndicatorWidth;
  }
  // AdjustColumnWidths(DbGrid);

  if dgTitleClick in DbGrid.Options then
    DbGrid.OnTitleClick := DBGridTitleClick
  else
  begin
    DbGrid.Options := DbGrid.Options + [dgTitleClick];
    DbGrid.OnTitleClick := DBGridTitleClick;
  end;

  for i := 0 to DbGrid.Columns.Count - 1 do
  begin
    DbGrid.Width := DbGrid.Width + DbGrid.Columns[i].Width + 1; // +2;
    if sbTotal <> nil then
    begin
      sbTotal.Panels.Add;
      sbTotal.Panels.Items[sbTotal.Panels.Count - 1].Width :=
        DbGrid.Columns[i].Width + 1;

      sbTotal.Width := sbTotal.Width + DbGrid.Columns[i].Width + 1;
      ind := Campos.IndexOf(DbGrid.Columns[i].FieldName);
      if ind <> -1 then
        if Campos.Soma[ind] then
        begin
          sbTotal.Panels.Items[sbTotal.Panels.Count - 1].Bevel := pbLowered;
          sbTotal.Panels.Items[sbTotal.Panels.Count - 1].Alignment :=
            taRightJustify;
        end
        else
          sbTotal.Panels.Items[sbTotal.Panels.Count - 1].Bevel := pbLowered;
      // pbNone;
    end;

    if sgTotal <> nil then
    begin
      // sgTotal.RowCount := 2;
      // sgTotal.ColCount := sgTotal.ColCount+1;
      // sgTotal.ColWidths[i+1] := dbGrid.Columns[i].Width + 1;
      // sgTotal.Width := sgTotal.Width +dbGrid.Columns[i].Width;

      // sbTotal.Width := sbTotal.Width + DbGrid.Columns[i].Width + 1;
      ind := Campos.IndexOf(DbGrid.Columns[i].FieldName);
      if ind <> -1 then
        if Campos.Soma[ind] then
        begin
          sgTotal.ColCount := sgTotal.ColCount + 1;
          sgTotal.ColWidths[sgTotal.ColCount - 1] := DbGrid.Columns[i].Width;
          sgTotal.Width := sgTotal.Width + DbGrid.Columns[i].Width;

          sgTotal.Cells[sgTotal.ColCount - 1, 0] := DbGrid.Columns[i]
            .Title.Caption;
        end;
      // else
      // sgTotal.Cells[sgTotal.ColCount-1,0] := '********';

    end;

  end;
  if sbTotal <> nil then
  begin
    sbTotal.Top := DbGrid.Top + DbGrid.Height + 2;
    if (dgIndicator in DbGrid.Options) then
    begin
      sbTotal.Left := 24 + DbGrid.Left;
    end
    else
      sbTotal.Left := DbGrid.Left;
  end;

  if sbTotalGeral <> nil then
  begin
    sbTotalGeral.Width := 0; // 14;
    for i := 0 to DbGrid.Columns.Count - 1 do
    begin
      if DbGrid.Columns[i].Visible then
      begin
        sbTotalGeral.Panels.Add;
        sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count - 1].Width :=
          DbGrid.Columns[i].Width;
        sbTotalGeral.Width := sbTotalGeral.Width + DbGrid.Columns[i].Width;
        ind := Campos.IndexOf(DbGrid.Columns[i].FieldName);
        if ind <> -1 then
          if Campos.Soma[ind] then
          begin
            sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count - 1].Bevel :=
              pbLowered;
            sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count - 1].Alignment
              := taRightJustify;
          end
          else
            sbTotalGeral.Panels.Items[sbTotalGeral.Panels.Count - 1].Bevel
              := pbNone;
      end;
    end;
    sbTotalGeral.Top := sbTotal.Top + sbTotal.Height + 4;
    sbTotalGeral.Left := sbTotal.Left;
  end;

end;

{
  procedure TAdoFiltroEspecial.DBGrid1TitleClick(Column: TColumn);
  //{$J+ }
// const PreviousColumnIndex : integer = -1;
// {$J-}
{ begin
  if DBGrid1.DataSource.DataSet is TCustomADODataSet then
  with TCustomADODataSet(DBGrid1.DataSource.DataSet) do
  begin
  try
  DBGrid1.Columns[PreviousColumnIndex].title.Font.Style :=
  DBGrid1.Columns[PreviousColumnIndex].title.Font.Style - [fsBold];
  except
  end;

  Column.title.Font.Style :=
  Column.title.Font.Style + [fsBold];
  PreviousColumnIndex := Column.Index;

  if (Pos(Column.Field.FieldName, Sort) = 1)
  andSC', Sort)= 0) then
  Sort := Column.Field.FieldName + ' DESC'
  else
  Sort := Column.Field.FieldName + ' ASC';
  end;
  end;
}

procedure TAdoFiltroEspecial.DBGridTitleClick(Column: TColumn);
// const PreviousColumnIndex : integer = -1;
var
  strsort: string;
  oafter: TDataSetNotifyEvent;
  obook: TBytes;
begin
  if not(DbGrid.DataSource.DataSet is TCustomADODataSet) then
    exit;
  // with TCustomADODataSet(DBGrid.DataSource.DataSet) do
  // begin
  { try
    DBGrid.Columns[PreviousColumnIndex].title.Font.Style :=
    DBGrid.Columns[PreviousColumnIndex].title.Font.Style - [fsBold];
    except
    end;

    Column.title.Font.Style :=
    Column.title.Font.Style + [fsBold];
    PreviousColumnIndex := Column.Index;
  }
  oafter := nil;
  if ASSigned(TCustomADODataSet(DbGrid.DataSource.DataSet).AfterScroll) then
  begin
    oafter := TCustomADODataSet(DbGrid.DataSource.DataSet).AfterScroll;
    TCustomADODataSet(DbGrid.DataSource.DataSet).AfterScroll := nil;
  end;
  strsort := TCustomADODataSet(DbGrid.DataSource.DataSet).Sort;
  if (Pos(Column.Field.FieldName, strsort) = 1) and (Pos(' DESC', strsort) = 0)
  then
    TCustomADODataSet(DbGrid.DataSource.DataSet).Sort :=
      Column.Field.FieldName + ' DESC'
  else
    TCustomADODataSet(DbGrid.DataSource.DataSet).Sort :=
      Column.Field.FieldName + ' ASC';

  if ASSigned(oafter) then
  begin
    obook := TCustomADODataSet(DbGrid.DataSource.DataSet).GetBookmark;
    TCustomADODataSet(DbGrid.DataSource.DataSet).AfterScroll := oafter;
    TCustomADODataSet(DbGrid.DataSource.DataSet).GotoBookmark(obook);

  end;
end;

{
  procedure FixDBGridColumnsWidth(const DBGrid: TDBGrid);
  var
  i : integer;
  TotWidth : integer;
  VarWidth : integer;
  ResizableColumnCount : integer;
  AColumn : TColumn;
  begin
  //total width of all columns before resize
  TotWidth := 0;
  //how to divide any extra space in the grid
  VarWidth := 0;
  //how many columns need to be auto-resized
  ResizableColumnCount := 0;

  for i := 0 to -1 + DBGrid.Columns.Count do
  begin
  TotWidth := TotWidth + DBGrid.Columns[i].Width;
  //   if DBGrid.Columns[i].Field.Tag <> 0 then
  //   Inc(ResizableColumnCount);
  end;

  //add 1px for the column separator line
  if dgColLines in DBGrid.Options then
  TotWidth := TotWidth + DBGrid.Columns.Count;

  //add indicator column width
  if dgIndicator in DBGrid.Options then
  TotWidth := TotWidth + IndicatorWidth;

  //width vale "left"
  VarWidth :=  DBGrid.ClientWidth - TotWidth;

  //Equally distribute VarWidth
  //to all auto-resizable columns
  if ResizableColumnCount > 0 then
  VarWidth := varWidth div ResizableColumnCount;

  for i := 0 to -1 + DBGrid.Columns.Count do
  begin
  AColumn := DBGrid.Columns[i];
  if AColumn.Field.Tag <> 0 then
  begin
  AColumn.Width := AColumn.Width + VarWidth;
  if AColumn.Width < AColumn.Field.Tag then
  AColumn.Width := AColumn.Field.Tag;
  end;
  end;
  end; (*FixDBGridColumnsWidth*)

}

procedure TAdoFiltroEspecial.AdjustColumnWidths(DbGrid: TDBGRID);
var
  TotalColumnWidth, ColumnCount, GridClientWidth, Filler, i: integer;
begin
  ColumnCount := DbGrid.Columns.Count;
  if ColumnCount = 0 then
    exit;

  // compute total width used by grid columns and vertical lines if any
  TotalColumnWidth := 0;
  for i := 0 to ColumnCount - 1 do
    TotalColumnWidth := TotalColumnWidth + DbGrid.Columns[i].Width;
  if dgColLines in DbGrid.Options then
    // include vertical lines in total (one per column)
    TotalColumnWidth := TotalColumnWidth + ColumnCount;

  // compute grid client width by excluding vertical scroll bar, grid indicator,
  // and grid border
  GridClientWidth := DbGrid.Width - GetSystemMetrics(SM_CXVSCROLL);
  if dgIndicator in DbGrid.Options then
  begin
    GridClientWidth := GridClientWidth - IndicatorWidth;
    if dgColLines in DbGrid.Options then
      Dec(GridClientWidth);
  end;
  if DbGrid.BorderStyle = bsSingle then
  begin
    if DbGrid.Ctl3D then // border is sunken (vertical border is 2 pixels wide)
      GridClientWidth := GridClientWidth - 4
    else // border is one-dimensional (vertical border is one pixel wide)
      GridClientWidth := GridClientWidth - 2;
  end;

  // adjust column widths
  if TotalColumnWidth < GridClientWidth then
  begin
    Filler := (GridClientWidth - TotalColumnWidth) div ColumnCount;
    for i := 0 to ColumnCount - 1 do
      DbGrid.Columns[i].Width := DbGrid.Columns[i].Width + Filler;
  end
  else if TotalColumnWidth > GridClientWidth then
  begin
    Filler := (TotalColumnWidth - GridClientWidth) div ColumnCount;
    if (TotalColumnWidth - GridClientWidth) mod ColumnCount <> 0 then
      Inc(Filler);
    for i := 0 to ColumnCount - 1 do
      DbGrid.Columns[i].Width := DbGrid.Columns[i].Width - Filler;
  end;
end;

constructor TAdoFiltroEspecial.Create(AOwner: TComponent);
begin
  Campos := TStringCampos.Create;
  Detalhe := false;
  sbTotalGeral := nil;
  sgTotal := nil;
  decimal := 2;
  testenumerico := false;
end;

destructor TAdoFiltroEspecial.Destroy;
begin

  inherited;
end;

procedure TAdoFiltroEspecial.MudeData_30121899(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  if (Sender as TDateField).Value = strtodate('30/12/1899') then
    Text := ''
  else
  begin
    // if (uppercase(copy((Sender as TDateField).EditMask,1,1)) = 'H') then
    // Text := FormatDateTime('HH:mm', Sender.Value)
    // else
    Text := FormatDateTime('dd/mm/yyyy', Sender.Value);

  end;
end;

procedure FuncaoSoma(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
var
  i: integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
    if Campos.Soma[i] then
    begin
      Campos.Total[i] := Campos.Total[i] + oTable.FieldByName
        (Campos.Strings[i]).asFloat;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] +
          oTable.FieldByName(Campos.Strings[i]).asFloat;
    end;
  end;
end;

procedure FuncaoSub(var Campos: TStringCampos; oTable: TDataSet;
  geral: Boolean);
var
  i: integer;
begin
  for i := 0 to Campos.Count - 1 do
  begin
    if Campos.Soma[i] then
    begin
      Campos.Total[i] := Campos.Total[i] - oTable.FieldByName
        (Campos.Strings[i]).asFloat;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] -
          oTable.FieldByName(Campos.Strings[i]).asFloat;
    end;
  end;
end;

procedure IndFuncaoSoma(var Campos: TStringCampos; nome_field: string;
  valor: double; sinal: Boolean; geral: Boolean);
var
  i: integer;
begin
  i := Campos.IndexOf(nome_field);
  if (i <> -1) and Campos.Soma[i] then
    if sinal then
    begin
      Campos.Total[i] := Campos.Total[i] + valor;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] + valor;
    end
    else
    begin
      Campos.Total[i] := Campos.Total[i] - valor;
      if geral then
        Campos.TotalGeral[i] := Campos.TotalGeral[i] - valor;
    end;

end;

end.
