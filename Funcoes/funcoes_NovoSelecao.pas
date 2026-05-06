unit funcoes_NovoSelecao;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB, Grids, ExtCtrls, DBGrids, funcoes_uti,
  // funcoes,dbtables,
  nTableAdo, fPadraoOk, funcoes_conversao, adodb, FrmCheckPad, fform4, fform5,
  fform6, funcoes_obj;

type
  TListaNovos = class(TComponent)
    SgDados: TStringGrid;
    Form: TForm;
    Form3: TForm3;
    Form4: TForm4;
    Form5: TForm5; // Insumos ponto
    oWinControl: TwinControl;
  public
    incremento_tam: integer;
    campos: TStrings;
    cabecalhos, tamanhos: TStrings;
    BuscaAuto: Boolean;
    InibeRadioGroup1: Boolean;
    Edit: TEdit;
    EditParent: TwinControl;
    constructor Create(AOwner: TComponent);
    destructor Destroy; override;
    function PegDadoFiltro(oFiltro: TAdoFiltroEspecial): TList;
    function AdoPegDadoFiltro(oFiltro: TAdoFiltroEspecial): TAdoDataSet;
    function AdoPegNotasFiscais(oFiltro: TAdoFiltroEspecial): TAdoDataSet;

    function AdoPegComplementaPreco(oFiltro: TAdoFiltroEspecial): TAdoDataSet;

    function AdoPegItensInsumoPonto(oFiltro: TAdoFiltroEspecial;
      Construacheckbox: Boolean = true): TAdoDataSet;
    function AdoDBPegItensInsumoPonto(oFiltro: TAdoFiltroEspecial;
      Construacheckbox: Boolean = true): TAdoDataSet;

  end;

  TRegAssoc = Class(TObject)
    Diarias: Currency;
    Horas50: Currency;
    Horas100: Currency;
    HorasFe: Currency;
    DiariasN: Currency;
    Horas50N: Currency;
    HorasFeN: Currency;

    VlrDiaria: Currency;
    ValorEmp: Currency;
    DIA: array [1 .. 7] of Currency;
    DIA_ANT: array [1 .. 7] of Currency;
    Horas: array [1 .. 7] of Currency;
    DIA_FE: array [1 .. 7] of Currency;
    DIA_FE_ANT: array [1 .. 7] of Currency;
    Compativel: array [1 .. 8] of string;
    // DIA_anterior : array[1..8] of currency;
    FI_1_2_3: integer;
    FI_5_6_7: integer;
    DOMINGO_TRAB: Boolean;
    REMUN: Boolean;
    EmFerias: Boolean;
    DomingoTrab_Anterior: Boolean;
    FI_Anterior: Boolean;
    CODCAD, NOMECAD, SETOR: string;
    SALBASE: double;
    ADMI, ULT_ATUAL: TDateTime;
    // BMark : TBytes;
    // ListaReg : TStrings;
  end;

implementation

constructor TListaNovos.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  oWinControl := AOwner as TwinControl;
  campos := TStringList.Create;
  cabecalhos := TStringList.Create;
  tamanhos := TStringList.Create;
  BuscaAuto := false;
  InibeRadioGroup1 := false;
  incremento_tam := 10;
end;

destructor TListaNovos.Destroy;
begin
  tamanhos.Destroy;
  campos.Destroy;
  cabecalhos.Destroy;
  if Edit <> nil then
    Edit.Visible := false;
  inherited;
end;

Function TListaNovos.PegDadoFiltro(oFiltro: TAdoFiltroEspecial): TList;
var

  mselecao: TGridRect;
  tRecno: LongInt;
  ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  oreg: TRegAssoc;
begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := TList.Create;
  result.Clear;
  if oFiltro.oTable.Eof then
    exit;

  with oFiltro do
  begin
    if oTable.active = false then
      oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; // o parent é tabshet

  Application.CreateForm(TForm, Form);
  with Form do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
    Align := alnone;
    ClientWidth := 500;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;

  SgDados := TStringGrid.Create(self);
  SgDados.Parent := Form;
  with SgDados do
  begin

    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := campos.Count + 1;
    // data ,doc, titular, debitoR$,Credito$, Saldo, Histo,Lanccont
    // ponto.x := 6;
    RowCount := oFiltro.oTable.RecordCount;
    if RowCount < 2 then
      RowCount := 2;
    FixedRows := 1;
    FixedCols := 1;
    // tam da coluna fixa
    ColWidths[0] := 10;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    width := 16;
    with oFiltro.oTable do
    begin
      First;
      for i := 0 to campos.Count - 1 do
      begin
        if ((i + 1) < cabecalhos.Count) then
          Cells[colunas, linhas] := cabecalhos[i + 1];

        ColWidths[colunas] := (FindField(campos[i]).displaywidth * 8);
        if ColWidths[colunas] < (Length(Cells[colunas, linhas]) * 8) then
          ColWidths[colunas] := (Length(Cells[colunas, linhas]) * 8);
        SgDados.width := SgDados.width + ColWidths[colunas] + 6;
        INC(colunas, 1);
      end;
    end;

    linhas := FixedRows;
    colunas := FixedCols;
    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat]) then
            Cells[i + 1, linhas] := Completestring(Canvas,
              floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12, 2),
              ColWidths[i + 1], false)
          else
            Cells[i + 1, linhas] := fieldbyname(campos[i]).asString;
        end;
        oreg := TRegAssoc.Create;
        oreg.CODCAD := fieldbyname('CODCAD').asString;
        oreg.NOMECAD := fieldbyname('NOMECAD').asString;
        oreg.SETOR := fieldbyname('SETOR').asString;
        oreg.SALBASE := fieldbyname('SALBASE').asFloat;
        oreg.ADMI := fieldbyname('ADMI').AsDateTime;
        oreg.ULT_ATUAL := fieldbyname('ULT_ATUAL').AsDateTime;

        Objects[1, linhas] := oreg;
        INC(linhas, 1);
        next;
      end;
    end;
  end;
  with SgDados do
  begin
    if width > Form.ClientWidth then
      Form.ClientWidth := width + 30;
    if (width + 30) < Form.ClientWidth then
      Form.ClientWidth := width + 30;
    Height := Form.ClientHeight - 100;
    Align := alLeft;
    Left := 0;
    if BuscaAuto then
    begin
      Edit.Parent := Form;
      Edit.Visible := true;
      Edit.Text := '';
      Edit.Top := 5;
      Edit.Left := 10;
      Top := 30;
      Edit.TabOrder := 0;
      TabOrder := 1;
    end
    else
    begin
      Top := 10;
      TabOrder := 0;
    end;
    // Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  SgDados.Options := SgDados.Options + [goRangeSelect, goRowSelect] -
    [goEditing];

  if Form.ShowModal = mrOK then
  begin
    mselecao := SgDados.Selection; // linhas selecionadas
    with oFiltro.oTable do
      for i := 1 to SgDados.RowCount - 1 do
      begin
        if (mselecao.Top > i) then
          continue;
        if (mselecao.Bottom < i) then
          break;
        if SgDados.Objects[1, i] = nil then
          continue;
        // GotoBookmark(TBookMark(sgDados.Objects[1,i])) ;

        result.Add(SgDados.Objects[1, i]);
        // result.Add(Pointer(recno));
      end;
  end
  else
    result.Clear;
  if BuscaAuto then
    Edit.Parent := EditParent;
  SgDados.Destroy;
  Form.Destroy;

end;

function TListaNovos.AdoPegComplementaPreco(oFiltro: TAdoFiltroEspecial)
  : TAdoDataSet;
var

  mselecao: TGridRect;
  tRecno: LongInt;
  z, ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  // oreg: TRegAssoc;
  omark: TobjMark;
  otext: string;
  dec: integer;
begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := nil;
  if oFiltro.oTable.RecordCount = 0 then
    exit;

  result := TAdoDataSet.Create(nil);

  with oFiltro do
  begin
    // if oTable.active = false then
    // oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; // o parent é tabshet

  Application.CreateForm(TForm3, Form3);
  with Form3 do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];

    Align := alnone;
    ClientWidth := 500;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;
  // tira todos os efeitos filtros
  Form3.RadioGroup1.Visible := false;
  Form3.CheckBox1.Visible := false;
  Form3.Label1.Visible := false;
  Form3.EdSetores.Visible := false;
  Form3.SpeedButton1.Visible := false;

  with Form3.AdoSgDados do
  begin
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := campos.Count + 1;
    RowCount := oFiltro.oTable.RecordCount;
    Form3.FechenaSelecao := true;

    if RowCount < 2 then
      RowCount := 2;
    FixedRows := 1;
    FixedCols := 0;
    // tam da coluna fixa
    ColWidths[0] := 50;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    width := 50;
    with oFiltro.oTable do
    begin
      First;

      for i := 0 to campos.Count - 1 do
      begin
        if ((i + 1) < cabecalhos.Count) then
          Cells[colunas, linhas] := cabecalhos[i + 1];

        if (tamanhos.Count > i) and (tamanhos[i] <> '') then
        begin
          ColWidths[colunas] := strtoint(tamanhos[i]) * 6;
        end
        else
          ColWidths[colunas] :=
            (FindField(campos[i]).displaywidth * incremento_tam);

        if ColWidths[colunas] < (Length(Cells[colunas, linhas]) * incremento_tam)
        then
          ColWidths[colunas] :=
            (Length(Cells[colunas, linhas]) * incremento_tam);
        Form3.AdoSgDados.width := Form3.AdoSgDados.width + ColWidths[colunas] +
          (incremento_tam + (incremento_tam div 2));
        INC(colunas, 1);
      end;
    end;

    linhas := FixedRows;
    colunas := FixedCols;

    // prepare o adosgdados para filtrar...
    Form3.oFiltro := oFiltro;
    Form3.campos := campos;
    Cells[0, 0] := 'X';
    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat, ftInteger, ftBCD]) then
          begin
            if (FindField(campos[i]).Datatype in [ftInteger]) then
              dec := 0
            else
              dec := 2;
            Cells[i + 1, linhas] :=
              Complete(floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12,
              dec), trunc(ColWidths[i + 1] / incremento_tam) + incremento_tam);

          end
          else
          begin
            if Assigned(fieldbyname(campos[i]).OnGetText) then
            begin
              // FOnGetText(Self, Result, True)

              fieldbyname(campos[i]).OnGetText(fieldbyname(campos[i]),
                otext, true);
              Cells[i + 1, linhas] := otext;
            end
            else
              Cells[i + 1, linhas] := fieldbyname(campos[i]).asString;
          end;
        end;
        omark := TobjMark.Create;
        omark.bMark := GetBookMark;
        omark.mudou := false;
        Objects[1, linhas] := omark;
        {
        }
        INC(linhas, 1);
        next;
      end;
    end;
  end;
  with Form3.AdoSgDados do
  begin
    if width > Form3.width then
      Form3.width := width + 50;
    if (width + 30) < Form3.width then
      Form3.width := width + 50;

    Height := Form3.ClientHeight - 100;
    Align := alLeft;
    Left := 0;
    if BuscaAuto then
    begin
      Edit.Parent := Form3;
      Edit.Visible := true;
      Edit.Text := '';
      Edit.Top := 5;
      Edit.Left := 10;
      Top := 30;
      Edit.TabOrder := 0;
      TabOrder := 1;
    end
    else
    begin
      Top := 10;
      TabOrder := 0;
    end;
    // Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  Form3.AdoSgDados.Options := Form3.AdoSgDados.Options -
    [goRangeSelect, goRowSelect, goEditing];
  Form3.AdoSgDados.ScrollBars := ssBoth;
  Form3.AdoSgDados.Repaint;
  if Form3.ShowModal = mrOK then
  begin
    oFiltro.oTable.Filtered := false;
    with oFiltro.oTable do
      for i := 0 to FieldDefs.Count - 1 do
      begin
        result.FieldDefs.Add(FieldDefs[i].Name, FieldDefs[i].Datatype,
          FieldDefs[i].Size);
      end;
    result.CreateDataSet;

    with oFiltro.oTable do
      for i := 1 to Form3.AdoSgDados.RowCount - 1 do
      begin
        if not TobjMark(Form3.AdoSgDados.Objects[1, i]).mudou then
          continue;
        GotoBookmark(TobjMark(Form3.AdoSgDados.Objects[1, i]).bMark);
        try
          result.Insert;
          for z := 0 to FieldCount - 1 do
          begin
            if (Fields[z].FieldKind = fkdata) then
              result.fieldbyname(Fields[z].DisplayName).Value :=
                Fields[z].Value;
          end;
          result.Post;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        // result.Add(SgDados.Objects[1, i]);
      end;
  end
  else
    result := nil;
  if BuscaAuto then
    Edit.Parent := EditParent;
  // SgDados.Destroy;
  Form3.oFiltro := nil;
  Form3.campos := nil;

  Form3.Destroy;

end;

function TListaNovos.AdoPegDadoFiltro(oFiltro: TAdoFiltroEspecial): TAdoDataSet;
var

  mselecao: TGridRect;
  tRecno: LongInt;
  z, ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  // oreg: TRegAssoc;
  omark: TobjMark;
begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := nil;
  if oFiltro.oTable.Eof then
    exit;

  result := TAdoDataSet.Create(nil);

  with oFiltro do
  begin
    if oTable.active = false then
      oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; // o parent é tabshet

  Application.CreateForm(TForm3, Form3);
  with Form3 do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
    Align := alnone;
    ClientWidth := 500;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;

  if InibeRadioGroup1 then
    Form3.RadioGroup1.Visible := false;

  // SgDados := TStringGrid.Create(self);
  // SgDados.Parent := Form;
  with Form3.AdoSgDados do
  begin
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := campos.Count + 1;
    RowCount := oFiltro.oTable.RecordCount;

    if RowCount < 2 then
      RowCount := 2;
    FixedRows := 1;
    FixedCols := 0;
    // tam da coluna fixa
    ColWidths[0] := 50;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    width := 50;
    with oFiltro.oTable do
    begin
      First;

      for i := 0 to campos.Count - 1 do
      begin
        if ((i + 1) < cabecalhos.Count) then
          Cells[colunas, linhas] := cabecalhos[i + 1];

        ColWidths[colunas] :=
          (FindField(campos[i]).displaywidth * incremento_tam);
        if ColWidths[colunas] < (Length(Cells[colunas, linhas]) * incremento_tam)
        then
          ColWidths[colunas] :=
            (Length(Cells[colunas, linhas]) * incremento_tam);
        Form3.AdoSgDados.width := Form3.AdoSgDados.width + ColWidths[colunas] +
          (incremento_tam + (incremento_tam div 2));
        INC(colunas, 1);
      end;
    end;

    linhas := FixedRows;
    colunas := FixedCols;

    // prepare o adosgdados para filtrar...
    Form3.oFiltro := oFiltro;
    Form3.campos := campos;
    Cells[0, 0] := 'X';
    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat]) then
            Cells[i + 1, linhas] := Completestring(Canvas,
              floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12, 2),
              ColWidths[i + 1], false)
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
        next;
      end;
    end;
  end;
  with Form3.AdoSgDados do
  begin
    if width > Form3.ClientWidth then
      Form3.ClientWidth := width + 30;
    if (width + 30) < Form3.ClientWidth then
      Form3.ClientWidth := width + 30;
    Height := Form3.ClientHeight - 100;
    Align := alLeft;
    Left := 0;
    if BuscaAuto then
    begin
      Edit.Parent := Form3;
      Edit.Visible := true;
      Edit.Text := '';
      Edit.Top := 5;
      Edit.Left := 10;
      Top := 30;
      Edit.TabOrder := 0;
      TabOrder := 1;
    end
    else
    begin
      Top := 10;
      TabOrder := 0;
    end;
    // Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  Form3.AdoSgDados.Options := Form3.AdoSgDados.Options +
    [goRangeSelect, goRowSelect] - [goEditing];
  Form3.AdoSgDados.ScrollBars := ssBoth;
  if Form3.ShowModal = mrOK then
  begin
    oFiltro.oTable.Filtered := false;
    with oFiltro.oTable do
      for i := 0 to FieldDefs.Count - 1 do
      begin
        result.FieldDefs.Add(FieldDefs[i].Name, FieldDefs[i].Datatype,
          FieldDefs[i].Size);
      end;
    result.CreateDataSet;

    with oFiltro.oTable do
      for i := 1 to Form3.AdoSgDados.RowCount - 1 do
      begin
        if not TobjMark(Form3.AdoSgDados.Objects[1, i]).mudou then
          continue;
        GotoBookmark(TobjMark(Form3.AdoSgDados.Objects[1, i]).bMark);
        try
          result.Insert;
          for z := 0 to FieldCount - 1 do
          begin
            if (Fields[z].FieldKind = fkdata) then
              result.fieldbyname(Fields[z].DisplayName).Value :=
                Fields[z].Value;
          end;
          result.Post;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        // result.Add(SgDados.Objects[1, i]);
      end;
  end
  else
    result := nil;
  if BuscaAuto then
    Edit.Parent := EditParent;
  // SgDados.Destroy;
  Form3.oFiltro := nil;
  Form3.campos := nil;

  Form3.Destroy;

end;

function TListaNovos.AdoPegNotasFiscais(oFiltro: TAdoFiltroEspecial)
  : TAdoDataSet;
var

  mselecao: TGridRect;
  tRecno: LongInt;
  z, ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  // oreg: TRegAssoc;
  omark: TobjMark;
begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := nil;
  if oFiltro.oTable.Eof then
    exit;

  result := TAdoDataSet.Create(nil);

  with oFiltro do
  begin
    if oTable.active = false then
      oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; // o parent é tabshet

  Application.CreateForm(TForm4, Form4);
  with Form4 do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
    Align := alnone;
    ClientWidth := 1200;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;

  // if InibeRadioGroup1 then
  // Form4.RadioGroup1.Visible := false;

  // SgDados := TStringGrid.Create(self);
  // SgDados.Parent := Form;
  with Form4.AdoSgDados do
  begin
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := campos.Count + 1;
    RowCount := oFiltro.oTable.RecordCount;

    if RowCount < 2 then
      RowCount := 2;
    FixedRows := 1;
    FixedCols := 0;
    // tam da coluna fixa
    ColWidths[0] := 50;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    width := 50;
    with oFiltro.oTable do
    begin
      First;

      for i := 0 to campos.Count - 1 do
      begin
        if ((i + 1) < cabecalhos.Count) then
          Cells[colunas, linhas] := cabecalhos[i + 1];

        ColWidths[colunas] :=
          (FindField(campos[i]).displaywidth * incremento_tam);
        if ColWidths[colunas] < (Length(Cells[colunas, linhas]) * incremento_tam)
        then
          ColWidths[colunas] :=
            (Length(Cells[colunas, linhas]) * incremento_tam);
        Form4.AdoSgDados.width := Form4.AdoSgDados.width + ColWidths[colunas] +
          (incremento_tam + (incremento_tam div 2));
        INC(colunas, 1);
      end;
    end;
    if Form4.AdoSgDados.width > Form4.ClientWidth then
      Form4.AdoSgDados.width := Form4.ClientWidth;
    linhas := FixedRows;
    colunas := FixedCols;

    // prepare o adosgdados para filtrar...
    Form4.oFiltro := oFiltro;
    Form4.campos := campos;
    Cells[0, 0] := 'X';
    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat]) then
            Cells[i + 1, linhas] := Completestring(Canvas,
              floattostrf(fieldbyname(campos[i]).asFloat, ffnumber, 12, 2),
              ColWidths[i + 1], false)
          else
            Cells[i + 1, linhas] := fieldbyname(campos[i]).asString;
        end;
        omark := TobjMark.Create;
        omark.bMark := GetBookMark;
        omark.mudou := false;
        Objects[1, linhas] := omark;
        INC(linhas, 1);
        next;
      end;
    end;
  end;
  with Form4.AdoSgDados do
  begin
    if width >= Form4.ClientWidth then
      Form4.ClientWidth := width + 30;
    if (width + 30) < Form4.ClientWidth then
      Form4.ClientWidth := width + 30;
    Height := Form4.ClientHeight - 100;
    Align := alLeft;
    Left := 0;
    if BuscaAuto then
    begin
      Edit.Parent := Form4;
      Edit.Visible := true;
      Edit.Text := '';
      Edit.Top := 5;
      Edit.Left := 10;
      Top := 30;
      Edit.TabOrder := 0;
      TabOrder := 1;
    end
    else
    begin
      Top := 10;
      TabOrder := 0;
    end;
    // Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  Form4.AdoSgDados.Options := Form4.AdoSgDados.Options +
    [goRangeSelect, goRowSelect] - [goEditing];
  Form4.AdoSgDados.ScrollBars := ssBoth;

  if Form4.ShowModal = mrOK then
  begin
    oFiltro.oTable.Filtered := false;
    with oFiltro.oTable do
      for i := 0 to FieldDefs.Count - 1 do
      begin
        result.FieldDefs.Add(FieldDefs[i].Name, FieldDefs[i].Datatype,
          FieldDefs[i].Size);
      end;
    result.CreateDataSet;

    with oFiltro.oTable do
      for i := 1 to Form4.AdoSgDados.RowCount - 1 do
      begin
        if not TobjMark(Form4.AdoSgDados.Objects[1, i]).mudou then
          continue;
        GotoBookmark(TobjMark(Form4.AdoSgDados.Objects[1, i]).bMark);
        try
          result.Insert;
          for z := 0 to FieldCount - 1 do
          begin
            if (Fields[z].FieldKind = fkdata) then
              result.fieldbyname(Fields[z].DisplayName).Value :=
                Fields[z].Value;
          end;
          result.Post;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        // result.Add(SgDados.Objects[1, i]);
      end;
  end
  else
    result := nil;
  if BuscaAuto then
    Edit.Parent := EditParent;
  // SgDados.Destroy;
  Form4.oFiltro := nil;
  Form4.campos := nil;

  Form4.Destroy;

end;

function TListaNovos.AdoPegItensInsumoPonto(oFiltro: TAdoFiltroEspecial;
  Construacheckbox: Boolean = true): TAdoDataSet;

var

  mselecao: TGridRect;
  tRecno: LongInt;
  z, ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  // oreg: TRegAssoc;
  omark: TobjMark;
  inc_coluna_CheckBox: integer;

begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := nil;
  if oFiltro.oTable.Eof then
    exit;

  result := TAdoDataSet.Create(nil);

  with oFiltro do
  begin
    if oTable.active = false then
      oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; // o parent é tabshet

  Application.CreateForm(TForm5, Form5);
  Form5.Construacheckbox := Construacheckbox;
  with Form5 do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
    Align := alnone;
    ClientWidth := 1200;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;

  incremento_tam := 8;

  with Form5.AdoSgDados do
  begin
    if Construacheckbox then
      inc_coluna_CheckBox := 1
    else
    begin
      inc_coluna_CheckBox := 0;
      Form5.cbMarcartudo.Visible := false;
    end;

    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := campos.Count + inc_coluna_CheckBox;
    RowCount := oFiltro.oTable.RecordCount;

    if RowCount < 2 then
      RowCount := 2;
    FixedRows := 1;
    FixedCols := 0;
    if Construacheckbox then
    begin
      ColWidths[0] := 50;
      Cells[0, 0] := 'X';
    end;

    colunas := inc_coluna_CheckBox;
    linhas := 0;
    width := 50;
    with oFiltro.oTable do
    begin
      First;

      for i := 0 to campos.Count - 1 do
      begin
        if ((i + 1) < cabecalhos.Count) then
          Cells[colunas, linhas] := cabecalhos[i + 1];

        ColWidths[colunas] :=
          (FindField(campos[i]).displaywidth * incremento_tam);
        if ColWidths[colunas] < (Length(Cells[colunas, linhas]) * incremento_tam)
        then
          ColWidths[colunas] :=
            (Length(Cells[colunas, linhas]) * incremento_tam);
        Form5.AdoSgDados.width := Form5.AdoSgDados.width + ColWidths[colunas] +
          (incremento_tam div 2);
        // (incremento_tam + (incremento_tam div 2));
        INC(colunas, 1);
      end;
    end;
    if Form5.AdoSgDados.width > Form5.ClientWidth then
      Form5.AdoSgDados.width := Form5.ClientWidth;
    linhas := FixedRows;
    colunas := FixedCols;

    // prepare o adosgdados para filtrar...
    Form5.oFiltro := oFiltro;
    Form5.campos := campos;

    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        for i := 0 to campos.Count - 1 do
        begin
          if (FindField(campos[i]).Datatype in [ftFloat, ftBCD]) then
            Cells[i + inc_coluna_CheckBox, linhas] :=
              Complete(floattostrf(fieldbyname(campos[i]).asFloat,
              ffnumber, 8, 0), 8)
          else if (FindField(campos[i]).Datatype in [ftDate, ftDateTime]) then
          begin
            if fieldbyname(campos[i]).AsDateTime = DataVazia() then
              Cells[i + inc_coluna_CheckBox, linhas] := '          '
            else
              Cells[i + inc_coluna_CheckBox, linhas] :=
                datetostr(fieldbyname(campos[i]).AsDateTime);
          end
          else

            Cells[i + inc_coluna_CheckBox, linhas] := fieldbyname(campos[i]
              ).asString;
        end;
        omark := TobjMark.Create;
        omark.bMark := GetBookMark;
        omark.mudou := false;
        Objects[1, linhas] := omark;
        INC(linhas, 1);
        next;
      end;
    end;
  end;
  with Form5.AdoSgDados do
  begin
    if width >= Form5.ClientWidth then
      Form5.ClientWidth := width + 30;
    if (width + 30) < Form5.ClientWidth then
      Form5.ClientWidth := width + 30;
    Height := Form5.ClientHeight - 100;
    Align := alLeft;
    Left := 0;
    if BuscaAuto then
    begin
      Edit.Parent := Form5;
      Edit.Visible := true;
      Edit.Text := '';
      Edit.Top := 5;
      Edit.Left := 10;
      Top := 30;
      Edit.TabOrder := 0;
      TabOrder := 1;
    end
    else
    begin
      Top := 10;
      TabOrder := 0;
    end;
    // Left :=  ((SGDADOS.parent.width - width) div 2) - 1;
  end;
  Form5.AdoSgDados.Options := Form5.AdoSgDados.Options
  // +  [goRangeSelect, goRowSelect]
    - [goEditing] - [goRowSelect];
  Form5.AdoSgDados.ScrollBars := ssBoth;
  if Form5.ShowModal = mrOK then
  begin
    oFiltro.oTable.Filtered := false;
    with oFiltro.oTable do
      for i := 0 to FieldDefs.Count - 1 do
      begin
        result.FieldDefs.Add(FieldDefs[i].Name, FieldDefs[i].Datatype,
          FieldDefs[i].Size);
      end;
    result.CreateDataSet;

    with oFiltro.oTable do
      for i := 1 to Form5.AdoSgDados.RowCount - 1 do
      begin
        if not TobjMark(Form5.AdoSgDados.Objects[1, i]).mudou then
          continue;
        GotoBookmark(TobjMark(Form5.AdoSgDados.Objects[1, i]).bMark);
        try
          result.Insert;
          for z := 0 to FieldCount - 1 do
          begin
            if (Fields[z].FieldKind = fkdata) then
              result.fieldbyname(Fields[z].DisplayName).Value :=
                Fields[z].Value;
          end;
          result.Post;
        except
          ShowMessage('Erro Linha 9280 frelcltprod');
        end;
        // result.Add(SgDados.Objects[1, i]);
      end;
  end
  else
    result := nil;
  if BuscaAuto then
    Edit.Parent := EditParent;
  // SgDados.Destroy;
  Form5.oFiltro := nil;
  Form5.campos := nil;

  Form5.Destroy;

end;

/// /////////////////FORM6////////////////////////////////

function TListaNovos.AdoDBPegItensInsumoPonto(oFiltro: TAdoFiltroEspecial;
  Construacheckbox: Boolean = true): TAdoDataSet;
  procedure ConfigureDBGridLocal(oFiltro: TAdoFiltroEspecial);
  var
    i, ind: integer;
    owidth, tamanho: integer;
    texto: string;
    fator: double;
  begin

    with oFiltro do
    begin
      DbGrid.Columns.Clear;
      for i := 0 to campos.Count - 1 do
      begin
        DbGrid.Columns.Add;
        DbGrid.Columns[i].FieldName := campos[i];
        DbGrid.Columns[i].Title.Caption := campos.Cabecalho[i];

        if (DbGrid.Columns[i].Field = nil) then
          continue;
        if TCampo(campos.Objects[i]).tamanho > 0 then
        begin
          // tamanho := DBGrid.Columns[i].Width;
          owidth := DbGrid.Columns[i].Field.displaywidth;
          DbGrid.Columns[i].Field.displaywidth := campos.tamanho[i];
          tamanho := DbGrid.Columns[i].width;
          if (DbGrid.Columns[i].Field.Datatype in [ftString]) then
          begin
            DbGrid.Columns[i].Field.displaywidth := owidth;
            DbGrid.Columns[i].width := tamanho;
          end;

        end;

        if (DbGrid.Columns[i].Field.Datatype in [ftFloat]) or
          (DbGrid.Columns[i].Field.Datatype in [ftBCD]) then
        begin
          DbGrid.Columns[i].Title.Alignment := taRightJustify;
          TBCDField(DbGrid.Columns[i].Field).EditFormat := '#,###,##0.00';
          TBCDField(DbGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
        end
        else if (DbGrid.Columns[i].Field.Datatype in [ftInteger]) then
        begin
          DbGrid.Columns[i].Title.Alignment := taRightJustify;
          TBCDField(DbGrid.Columns[i].Field).EditFormat := '#,###,##0';
          TBCDField(DbGrid.Columns[i].Field).DisplayFormat := '#,###,##0';
        end
        else if (DbGrid.Columns[i].Field.Datatype in [ftBoolean]) then
        begin
          DbGrid.Columns[i].Title.Alignment := taRightJustify;
          // TBCDField(DbGrid.Columns[i].Field).EditFormat := '#,###,##0';
          // TBCDField(DbGrid.Columns[i].Field).DisplayFormat := '#,###,##0';
        end
        else

          if (DbGrid.Columns[i].Field.Datatype in [ftDate]) or
          (DbGrid.Columns[i].Field.Datatype in [ftDateTime]) then
        begin
          DbGrid.Columns[i].Title.Alignment := taCenter;
          DbGrid.Columns[i].Field.OnGetText := oFiltro.MudeData_30121899;
        end;

        DbGrid.width := 0;
        if (dgIndicator in DbGrid.Options) then
        begin
          DbGrid.width := 21;
          if dgIndicator in DbGrid.Options then
            DbGrid.width := DbGrid.width + 14;
          // 14 é o width da coluna indicator
        end;
      end;

      if dgTitleClick in DbGrid.Options then
        DbGrid.OnTitleClick := DBGridTitleClick
      else
      begin
        DbGrid.Options := DbGrid.Options + [dgTitleClick];
        DbGrid.OnTitleClick := DBGridTitleClick;
      end;

      for i := 0 to DbGrid.Columns.Count - 1 do
      begin
        DbGrid.width := DbGrid.width + DbGrid.Columns[i].width + 1; // +2;
      end;
    end;
  end;

var

  mselecao: TGridRect;
  tRecno: LongInt;
  z, ent_sai, i, ind1, colunas, linhas: integer;
  Inicio: TPoint;
  velhocursor: TCursor;
  // oreg: TRegAssoc;
  omark: TobjMark;
  inc_coluna_CheckBox: integer;
  tcabecalho, TCampo: string;
  tam: integer;
begin
  if BuscaAuto then
    EditParent := Edit.Parent;

  result := nil;
  if oFiltro.oTable.Eof then
    exit;

  result := TAdoDataSet.Create(nil);

  with oFiltro do
  begin
    // if oTable.active = false then
    // oTable.active := true;
    oTable.First;
  end;

  Inicio := oWinControl.ClientOrigin; //

  Application.CreateForm(TForm6, Form6);
  Form6.Construacheckbox := Construacheckbox;
  with Form6 do
  begin
    if cabecalhos.Count > 0 then
      Caption := cabecalhos[0];
    Align := alnone;
    ClientWidth := 1200;
    ClientHeight := 450;
    Left := Inicio.x + 50;
    Top := Inicio.y + 50;
  end;

  // incremento_tam := 8;
  Form6.oFiltro := oFiltro;
  //Form6.oFiltro := oFiltro;
  //Form6.campos := campos;

  with Form6 do
  begin
    if Construacheckbox then
      inc_coluna_CheckBox := 1
    else
    begin
      inc_coluna_CheckBox := 0;
      Form6.cbMarcartudo.Visible := false;
    end;

//    oFiltro.campos.Clear;
    colunas := inc_coluna_CheckBox;
    linhas := 0;
    width := 50;
    //oFiltro.campos.AddValores('MUDOU', 'X', 3, false, 0);
    {for i := 0 to self.campos.Count - 1 do
    begin
      if ((i + 1) < self.cabecalhos.Count) then
        tcabecalho := self.cabecalhos[i + 1];
      TCampo := oFiltro.oTable.FindField(self.campos[i]).FieldName;
      tam := oFiltro.oTable.FindField(self.campos[i]).Size;
      oFiltro.campos.AddValores(TCampo, tcabecalho, tam, false, 0);
    end;}
    oFiltro.DbGrid := Form6.DBGrid1;
    Form6.DataSource1.DataSet := oFiltro.oTable;
    oFiltro.DbGrid.DataSource := Form6.DataSource1;
    oFiltro.ConfigureDBGrid;
   // ConfigureDBGridLocal(oFiltro);
   { Form6.DBCheckBox1.DataSource := Form6.DataSource1;
    Form6.DBCheckBox1.DataField := 'MUDOU';
    Form6.DBCheckBox1.Visible := False;
    Form6.DBCheckBox1.Color := Form6.DBGrid1.Color;
    Form6.DBCheckBox1.Caption := '';}

  end;
  if Form6.DbGrid1.width >= Form6.ClientWidth then
      Form6.ClientWidth := Form6.DbGrid1.width + 30;
  if (Form6.DbGrid1.width + 30) < Form6.ClientWidth then
      Form6.ClientWidth := Form6.DbGrid1.width + 30;
  Form6.oFiltro.oTable.First;

  if Form6.ShowModal = mrOK then
  begin
    oFiltro.oTable.Filtered := false;
    with oFiltro.oTable do
      for i := 0 to FieldDefs.Count - 1 do
      begin
        result.FieldDefs.Add(FieldDefs[i].Name, FieldDefs[i].Datatype,
          FieldDefs[i].Size);
      end;
    result.CreateDataSet;
    oFiltro.oTable.DisableControls;
    with oFiltro.oTable do
    begin
      First;
      while not Eof do
      begin
        if trim(fieldbyname('MUDOU').asString) = '' then
        begin
          next;
          continue;
        end;
        // try
        result.Insert;
        for z := 0 to FieldCount - 1 do
        begin
          if (Fields[z].FieldKind = fkdata) then
            result.fieldbyname(Fields[z].DisplayName).Value := Fields[z].Value;
        end;
        result.Post;
        // except
        // ShowMessage('Erro Linha 9280 frelcltprod');
        // end;
        next;
      end;
    end
  end
  else
    result := nil;
  if BuscaAuto then
    Edit.Parent := EditParent;
  // SgDados.Destroy;
  Form6.oFiltro := nil;
  Form6.campos := nil;

  Form6.Destroy;

end;

end.
