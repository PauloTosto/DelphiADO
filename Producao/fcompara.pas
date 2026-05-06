unit fcompara;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ExtCtrls, Buttons, StdCtrls, ComCtrls, Spin, Grids, Db, ADODB,
  funcoes_conversao, funcoes_server, JSon, Vcl.Clipbrd, Vcl.Menus;

type
  TfrmCompara = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    CbProduto: TComboBox;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    Label2: TLabel;
    seAnos: TSpinEdit;
    dsSetores: TDataSource;
    cbUnidade: TComboBox;
    Label3: TLabel;
    rgPeriodo: TRadioGroup;
    rgEvento: TRadioGroup;
    cbSetores: TComboBox;
    Label5: TLabel;
    CheckBox1: TCheckBox;
    ScrollBox1: TScrollBox;
    sgCompara: TStringGrid;
    sbTotais: TStatusBar;
    PopupMenu1: TPopupMenu;
    CopiaDados1: TMenuItem;
    procedure sbBotaoOkClick(Sender: TObject);
    procedure cbUnidadeChange(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure seAnosChange(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure CheckBox1Click(Sender: TObject);
    procedure CopiaDados1Click(Sender: TObject);
  private
    { Private declarations }
    tamanhoriginal: integer;
    Caixas_KG: Boolean; // kilos = false , caixas = true;
    tsetor: string;
    procedure ComparaAnosOriginal;
    Procedure RelatorioMesesPeriodo;
    procedure AnosRelatorioMeses;
  public
    { Public declarations }

  end;

  NovoObj = class(TObject)
    cod: string;
  end;

  TPeriodos = class(TObject)
    data1: TDateTime;
    data2: TDateTime;
    total: double;
    totalcx: double;
    colKg: integer;
    colCx: integer;
  end;

  TAnoQuebrado = class(TObject)
    ano: string;
    // kgs: array [1 .. 12] of double;
    // cxs: array [1 .. 12] of double;
    mesesQuebrados: TStrings;
  end;

  TMesesQuebrados = class(TObject)
    mes: integer;
    posicao: integer;
    kgPos: integer;
    cxPos: integer;
  end;

  TSomaFazendas = class(TObject)
    ano: string;
    kgs: array [1 .. 12] of double;
    cxs: array [1 .. 12] of double;
    lstAnoQuebrado: TList;
  end;

var
  frmCompara: TfrmCompara;

implementation

uses u_dmadofinan;
{$R *.DFM}

procedure TfrmCompara.sbBotaoOkClick(Sender: TObject);
var
  velhoCursor: TCursor;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e

  frmCompara.ClientWidth := 927;
  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  if (rgPeriodo.ItemIndex = 0) then
    ComparaAnosOriginal
  else
  begin
    if ((seAnos.Value > 1) and (rgPeriodo.ItemIndex = 1)) then
      AnosRelatorioMeses
    else
      RelatorioMesesPeriodo;
  end;
  Screen.Cursor := velhoCursor;
  // sbBotaoOk.Enabled := false;

end;

procedure TfrmCompara.CheckBox1Click(Sender: TObject);
begin
  if (Caixas_KG) then
  BEGIN
    Caixas_KG := false;
    cbUnidade.Enabled := true;
    if (sgCompara.Visible) then
    begin
      sgCompara.Visible := false;
      sbTotais.Visible := false;
    end;

  END
  else
  begin
    Caixas_KG := true;
    cbUnidade.Enabled := false;
  end;

end;

procedure TfrmCompara.ComparaAnosOriginal;
var
  tprod: string;
  i, ind1, colunas, linhas: integer;

  ponto: Tpoint;
  ListPer: TStringList;
  data1, data2: TDateTime;
  ano, mes, Dia: word;
  objperiodo: TPeriodos;
  str: string;
  literaldata: string;
  adoSegue: TAdoDataSet;
  oJson: TJsonArray;
  vJSONPair: TJSONPair;
  jsValue: TJsonValue;
  Quant: double;
  coluna: string;

  ltCAIXA: string;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e

  ListPer := TStringList.Create;

  ClientWidth := tamanhoriginal;
  ind1 := seAnos.Value;
  if ind1 = 0 then
    exit;
  DEC(ind1, 1);

  sbTotais.Visible := false;

  while ind1 > 0 do
  begin
    objperiodo := TPeriodos.Create;
    DecodeDate(dtData1.DateTime, ano, mes, Dia);
    ano := ano - ind1;
    objperiodo.data1 := EncodeDate(ano, mes, Dia);
    DecodeDate(dtData2.DateTime, ano, mes, Dia);
    ano := ano - ind1;
    objperiodo.data2 := EncodeDate(ano, mes, Dia);
    objperiodo.total := 0.00;
    ListPer.AddObject(formatDateTime('yyyy', objperiodo.data1), objperiodo);
    DEC(ind1, 1);
  end;
  objperiodo := TPeriodos.Create;
  objperiodo.data1 := dtData1.DateTime;
  objperiodo.data2 := dtData2.DateTime;
  objperiodo.total := 0.00;
  ListPer.AddObject(formatDateTime('yyyy', objperiodo.data1), objperiodo);

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  adoSegue := TAdoDataSet.Create(self);

  with sgCompara do
  begin

    Enabled := false;
    Visible := false;
    sbTotais.Visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := ListPer.Count + 2; // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Setores';
    ColWidths[colunas] := 26 * ponto.x;
    INC(colunas, 1);

    for i := 0 to ListPer.Count - 1 do
    begin
      Cells[colunas, linhas] := completestring(Canvas, ListPer.Strings[i],
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);
    end;

    // QrSetores.Open;

    colunas := FixedCols;

    objperiodo := TPeriodos(ListPer.Objects[0]);
    data1 := objperiodo.data1;

    objperiodo := TPeriodos(ListPer.Objects[ListPer.Count - 1]);
    data2 := objperiodo.data2;
    linhas := FixedRows;
    dmadofinan.AtualQuery('SETORES');
    //

    ltCAIXA := '';
    if (Caixas_KG) then
      ltCAIXA := 'CX';

    if (rgEvento.ItemIndex = 0) then
      literaldata := 'DATAP'
    else
      literaldata := 'DATAE';

    if dmadofinan.UD_APIMODO then
    begin

      oJson := TJsonArray.Create;
      oJson.Add('DataDe=' + formatDateTime('yyyy-mm-dd', dtData1.Date));
      oJson.Add('DataAte=' + formatDateTime('yyyy-mm-dd', dtData2.Date));
      oJson.Add('nperiodo=' + inttostr(ListPer.Count));
      oJson.Add('Prod=' + tprod);
      oJson.Add('sp_numero=1');   // [dbo].[ProducaoCacau]
      adoSegue := Devolve_SP_Simples(oJson, adoSegue);
      dmadofinan.QrSetores.First;
      while not(dmadofinan.QrSetores.Eof) do
      begin
        if tsetor <> '' then
        begin
          if (dmadofinan.QrSetores.FieldbyName('COD').asString <> tsetor) then
          BEGIN
            dmadofinan.QrSetores.Next;
            continue;
          END;
        end;

        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;

        adoSegue.Filter := 'SETOR = ' +
          QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString);
        adoSegue.Filtered := true;
        if adoSegue.RecordCount = 0 then
        begin
          dmadofinan.QrSetores.Next;
          continue;
        end;
        Cells[1, linhas] := dmadofinan.QrSetores.FieldbyName('DESCRI').asString;

        for i := 0 to ListPer.Count - 1 do
        begin
          objperiodo := TPeriodos(ListPer.Objects[i]);
          coluna := literaldata.Substring(4) + ltCAIXA + '_ANO' +
            formatDateTime('yyyy', objperiodo.data1);
          Quant := adoSegue.FieldbyName(coluna).asFloat;
          if (Caixas_KG) then
            Cells[2 + i, linhas] := completestring(Canvas,
              floattostrf(Quant, ffnumber, 12, 2), ColWidths[2 + i], false)
          else
          begin
            if cbUnidade.ItemIndex <> 1 then
              Cells[2 + i, linhas] := completestring(Canvas,
                floattostrf(Quant, ffnumber, 12, 2), ColWidths[2 + i], false)
            else
              Cells[2 + i, linhas] := completestring(Canvas,
                floattostrf(transfUnid(Quant, true), ffnumber, 12, 2),
                ColWidths[2 + i], false);
          end;

          objperiodo.total := objperiodo.total + Quant;
        end;
        dmadofinan.QrSetores.Next;
        INC(linhas, 1);
      end;
    end
    else
    begin
      dmadofinan.QrSetores.First;

      while not(dmadofinan.QrSetores.Eof) do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;

        str := 'Select sum(Quant) as totQuant, sum(NQuant) as totCxs  FROM Produto '
          + ' where ' + ' ( ' + literaldata + ' BETWEEN CTOD(''' +
          formatDateTime('mm/dd/yyyy', data1) + ''') and CTOD(''' +
          formatDateTime('mm/dd/yyyy', data2) + ''') ) ' + ' and (PROD = ''' +
          tprod + ''') ' + ' and (SETOR = ''' + dmadofinan.QrSetores.FieldbyName
          ('COD').asString + ''') ';

        adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);
        if adoSegue.FieldbyName('TotQuant').isNull then
        begin
          dmadofinan.QrSetores.Next;
          continue;
        end;
        Cells[1, linhas] := dmadofinan.QrSetores.FieldbyName('DESCRI').asString;
        for i := 0 to ListPer.Count - 1 do
        begin
          objperiodo := TPeriodos(ListPer.Objects[i]);
          str := 'Select sum(Quant) as totQuant  , sum(NQuant) as totCxs FROM Produto '
            + ' where ' + ' ( ' + literaldata + ' BETWEEN CTOD(''' +
            formatDateTime('mm/dd/yyyy', objperiodo.data1) + ''') and CTOD(''' +
            formatDateTime('mm/dd/yyyy', objperiodo.data2) + ''') ) ' +
            ' and (PROD = ''' + tprod + ''') ' + ' and (SETOR = ''' +
            dmadofinan.QrSetores.FieldbyName('COD').asString + ''') ';

          adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);
          if cbUnidade.ItemIndex <> 1 then
            Cells[2 + i, linhas] := completestring(Canvas,
              floattostrf(adoSegue.FieldbyName('TotQuant').asFloat, ffnumber,
              12, 2), ColWidths[2 + i], false)
          else
            Cells[2 + i, linhas] := completestring(Canvas,
              floattostrf(transfUnid(adoSegue.FieldbyName('TotQuant').asFloat,
              true), ffnumber, 12, 2), ColWidths[2 + i], false);
          objperiodo.total := objperiodo.total + adoSegue.FieldbyName
            ('TotQuant').asFloat;
          ListPer.Objects[i] := objperiodo;
        end;
        INC(linhas, 1);
        dmadofinan.QrSetores.Next;
      end;

    end;

    sgCompara.Width := 20;
    Height := DefaultRowHeight * RowCount + 10;

    if (ListPer.Count - 1 > 0) then
    begin
      sbTotais.Panels.Clear;
      for i := 0 to ListPer.Count - 1 do
        sbTotais.Panels.Add;
    end;
    sbTotais.Left := Left;
    for i := 0 to (ColCount - 1) do
    begin
      sgCompara.Width := sgCompara.Width + ColWidths[i] + 1;
      if i < 2 then
      begin
        sbTotais.Left := sbTotais.Left + ColWidths[i] + 1;
      end;
    end;
    sbTotais.Top := Top + Height + 5;
    sbTotais.Width := 0;
    for i := 0 to (sbTotais.Panels.Count - 1) do
    begin
      sbTotais.Panels.Items[i].Width := ColWidths[2 + i] + 1;
      sbTotais.Width := sbTotais.Width + ColWidths[2 + i] + 1
    end;
    for i := 0 to ListPer.Count - 1 do
    begin
      objperiodo := TPeriodos(ListPer.Objects[i]);

      if (Caixas_KG) then
      begin
        sbTotais.Panels.Items[i].text :=
          completestring(Canvas, floattostrf(objperiodo.total, ffnumber, 12, 2),
          ColWidths[2], false)

      end
      else
      begin
        if cbUnidade.ItemIndex <> 1 then
          sbTotais.Panels.Items[i].text :=
            completestring(Canvas, floattostrf(objperiodo.total, ffnumber, 12,
            2), ColWidths[2], false)
        else
          sbTotais.Panels.Items[i].text :=
            completestring(Canvas, floattostrf(transfUnid(objperiodo.total,
            true), ffnumber, 12, 2), ColWidths[2], false);
      end;
    end;
    Enabled := true;
    Visible := true;
    sbTotais.Visible := true;
  end;
  ListPer.Free;
  adoSegue.Destroy;
end;

procedure TfrmCompara.CopiaDados1Click(Sender: TObject);
var
  S: string;
  x, Y, i: integer;
  linha: integer;
begin

  with sgCompara do
  begin

    S := '';
    // copiar os titulos das colunas
    linha := 0;
    for i := 1 to (ColCount - 1) do
    begin
      // tam := ColWidths[i] div ponto.x;
      S := S + Cells[i, linha] + #9;
    end;
    S := S + sLineBreak;

  end;

  for Y := sgCompara.Selection.Top to sgCompara.Selection.Bottom do
  begin
    for x := sgCompara.Selection.Left to sgCompara.Selection.Right - 1 do
      S := S + sgCompara.Cells[x, Y] + #9;
    S := S + sgCompara.Cells[sgCompara.Selection.Right, Y] + sLineBreak;
  end;
  Delete(S, Length(S) - Length(sLineBreak) + 1, Length(sLineBreak));
  Clipboard.AsText := S;

end;

procedure TfrmCompara.dtData1Change(Sender: TObject);
begin
  sbBotaoOk.Enabled := true;
end;

procedure TfrmCompara.RelatorioMesesPeriodo;

var
  tprod: string;
  i, ind1, colunas, linhas: integer;
  adoSegue: TAdoDataSet;
  ponto: Tpoint;
  ListPer: TStringList;
  data1, data2: TDateTime;
  ano, mes, Dia: word;
  Ano2, Mes2, Dia2: word;
  objperiodo: TPeriodos;
  str: string;
  literaldata: string;
  inicio: Tdate;
  tamanho: integer;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e

  ListPer := TStringList.Create;
  if (seAnos.Value <> 1) then
    exit;

  DecodeDate(dtData2.DateTime, Ano2, Mes2, Dia2);
  DecodeDate(dtData1.DateTime, ano, mes, Dia);

  ind1 := (Ano2 - ano) * 12;
  ind1 := ind1 + (Mes2 - mes);
  // numero de meses
  if (ind1 > 12) then
  begin
    ShowMessage('Limite 12 meses');
    exit;
  end;

  // DEC(ind1,1);
  inicio := dtData1.DateTime;
  i := 0;
  while inicio <= dtData2.DateTime do
  begin
    objperiodo := TPeriodos.Create;
    objperiodo.data1 := inicio;
    objperiodo.total := 0.00;
    objperiodo.totalcx := 0.00;
    objperiodo.colKg := i;
    if (Caixas_KG) then
      INC(i, 1);
    objperiodo.colCx := i;

    ListPer.AddObject(formatDateTime('yyyymm', objperiodo.data1), objperiodo);
    DecodeDate(inicio, ano, mes, Dia);
    if (mes < 12) then
      INC(mes, 1)
    else
    begin
      mes := 1;
      INC(ano, 1);
    end;

    if (ano = Ano2) and (mes = Mes2) then
      inicio := dtData2.DateTime;

    inicio := EncodeDate(ano, mes, 1);
    INC(i, 1);

  end;

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  adoSegue := TAdoDataSet.Create(self);

  with sgCompara do
  begin
    Enabled := false;
    Visible := false;
    sbTotais.Visible := false;
    ponto := GetAveCharSize(Canvas);

    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;
    if (Caixas_KG) then
      ColCount := (ListPer.Count * 2) + 2
    else
      ColCount := ListPer.Count + 2;

    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Setores';
    ColWidths[colunas] := 25 * ponto.x;
    INC(colunas, 1);

    for i := 0 to ListPer.Count - 1 do
    begin
      objperiodo := TPeriodos(ListPer.Objects[i]);
      if (Caixas_KG) then
      begin
        ColWidths[colunas] := 11 * ponto.x;
        Cells[colunas, linhas] := completestring(Canvas,
          copy(ListPer.Strings[i], 5, 2) + '/' + copy(ListPer.Strings[i], 1, 4)
          + '(kg)', 14, false);
        INC(colunas, 1);
        ColWidths[colunas] := 7 * ponto.x;
        Cells[colunas, linhas] := completestring(Canvas, '  (cx) ', 7, false)
      end
      else
      begin
        ColWidths[colunas] := 10 * ponto.x;
        Cells[colunas, linhas] := completestring(Canvas,
          copy(ListPer.Strings[i], 5, 2) + '/' + copy(ListPer.Strings[i], 1, 4),
          10, false);
      end;
      // ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);
    end;

    // QrSetores.Open;

    colunas := FixedCols;

    // objperiodo := TPeriodos(ListPer.Objects[0]);
    data1 := dtData1.DateTime; // .data1;

    if (rgEvento.ItemIndex = 0) then
      literaldata := 'DATAP'
    else
      literaldata := 'DATAE';

    // objperiodo := TPeriodos(ListPer.Objects[ListPer.Count - 1]);
    data2 := dtData2.DateTime;

    linhas := FixedRows;
    dmadofinan.AtualQuery('SETORES');
    dmadofinan.QrSetores.First;

    if dmadofinan.UD_APIMODO then
      str := 'Select SETOR,substr(dtos(' + literaldata +
        '), 1, 6) AS anomes,  sum(Quant) as totQuant,  sum(NQuant) as totCxs  FROM Produto '
        + ' where ' + ' ( ' + literaldata + ' BETWEEN CTOD(''' +
        formatDateTime('mm/dd/yyyy', data1) + ''') and CTOD(''' +
        formatDateTime('mm/dd/yyyy', data2) + ''') ) ' + ' and (PROD = ''' +
        tprod + ''') ' + ' GROUP BY SETOR,substring(dtos(' + literaldata +
        '), 1, 6)'
    else
      str := 'Select SETOR,substr(dtos(' + literaldata +
        '), 1, 6) AS anomes,  sum(Quant) as totQuant, sum(NQuant) as totCxs  FROM Produto '
        + ' where ' + ' ( ' + literaldata + ' BETWEEN CTOD(''' +
        formatDateTime('mm/dd/yyyy', data1) + ''') and CTOD(''' +
        formatDateTime('mm/dd/yyyy', data2) + ''') ) ' + ' and (PROD = ''' +
        tprod + ''') ' + ' GROUP BY SETOR,ANOMES';

    adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);

    dmadofinan.QrSetores.First;

    while not(dmadofinan.QrSetores.Eof) do
    begin
      if tsetor <> '' then
      begin
        if (dmadofinan.QrSetores.FieldbyName('COD').asString <> tsetor) then
        BEGIN
          dmadofinan.QrSetores.Next;
          continue;
        END;
      end;

      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      adoSegue.Filtered := false;
      adoSegue.Filter := ' SETOR = ' +
        QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString);
      adoSegue.Filtered := true;
      if adoSegue.RecordCount = 0 then
      begin
        dmadofinan.QrSetores.Next;
        continue;

      end;

      Cells[1, linhas] := dmadofinan.QrSetores.FieldbyName('DESCRI').asString;

      for i := 0 to ListPer.Count - 1 do
      begin
        objperiodo := TPeriodos(ListPer.Objects[i]);
        adoSegue.Filtered := false;
        adoSegue.Filter := '(SETOR = ' +
          QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString) + ') AND '
          + ' (ANOMES = ' + QuotedStr(ListPer[i]) + ')';
        adoSegue.Filtered := true;
        if adoSegue.RecordCount = 0 then
          continue;
        if (Caixas_KG = false) then
        begin
          if cbUnidade.ItemIndex <> 1 then
            Cells[2 + i, linhas] := completestring(Canvas,
              floattostrf(adoSegue.FieldbyName('TotQuant').asFloat, ffnumber,
              12, 2), ColWidths[2 + i], false)
          else
            Cells[2 + i, linhas] := completestring(Canvas,
              floattostrf(transfUnid(adoSegue.FieldbyName('TotQuant').asFloat,
              true), ffnumber, 12, 2), ColWidths[2 + i], false);
          objperiodo.total := objperiodo.total + adoSegue.FieldbyName
            ('TotQuant').asFloat;
        end
        else
        begin
          objperiodo := TPeriodos(ListPer.Objects[i]);
          Cells[2 + objperiodo.colKg, linhas] :=
            completestring(Canvas, floattostrf(adoSegue.FieldbyName('TotQuant')
            .asFloat, ffnumber, 10, 2), ColWidths[2 + objperiodo.colKg], false);

          Cells[2 + objperiodo.colCx, linhas] :=
            completestring(Canvas, floattostrf(adoSegue.FieldbyName('TotCxs')
            .asFloat, ffnumber, 7, 2), ColWidths[2 + objperiodo.colCx], false);

          objperiodo.total := objperiodo.total + adoSegue.FieldbyName
            ('TotQuant').asFloat;
          objperiodo.totalcx := objperiodo.totalcx + adoSegue.FieldbyName
            ('TotCxs').asFloat;

        end;

        ListPer.Objects[i] := objperiodo;
      end;
      INC(linhas, 1);
      dmadofinan.QrSetores.Next;
    end;

    Width := 20;
    Height := DefaultRowHeight * (RowCount + 1) + 10;

    tamanho := 0;
    for i := 0 to (ColCount - 1) do
    begin
      tamanho := tamanho + ColWidths[i] + 1 + 1;
      Width := Width + ColWidths[i] + 1;

    end;

    // sbTotais.visible := true;
    Enabled := true;
    Visible := true;

    Cells[1, linhas] := 'TOTAL FAZENDAS';

    for i := 0 to ListPer.Count - 1 do
    begin
      objperiodo := TPeriodos(ListPer.Objects[i]);
      if (Caixas_KG) then
      begin
        Cells[2 + objperiodo.colKg, linhas] :=
          completestring(Canvas, floattostrf(objperiodo.total, ffnumber, 10, 2),
          ColWidths[2 + objperiodo.colKg], false);
        Cells[2 + objperiodo.colCx, linhas] :=
          completestring(Canvas, floattostrf(objperiodo.totalcx, ffnumber, 7,
          2), ColWidths[2 + objperiodo.colCx], false)
      end
      else
      begin
        if cbUnidade.ItemIndex <> 1 then
          Cells[2 + i, linhas] := completestring(Canvas,
            floattostrf(objperiodo.total, ffnumber, 12, 2),
            ColWidths[2 + i], false)
        else
          Cells[2 + i, linhas] := completestring(Canvas,
            floattostrf(transfUnid(objperiodo.total, true), ffnumber, 12, 2),
            ColWidths[2 + i], false);
      end;
    end;

    ListPer.Free;

    if frmCompara.ClientWidth < (tamanho + sgCompara.Left + 50) then
      frmCompara.ClientWidth := tamanho + sgCompara.Left + 50;
    // Panel2.Refresh();
  end;
  adoSegue.Destroy;
end;

procedure TfrmCompara.AnosRelatorioMeses;

var
  tprod: string;
  i, j, z, ind1, colunas, linhas, colhido_produzido: integer;
  adoSegue, adoPrevisao: TAdoDataSet;
  ponto: Tpoint;
  ListPer: TStringList;
  data1, data2: TDateTime;
  ano, mes, Dia: word;
  Ano2, Mes2, Dia2: word;
  objperiodo: TPeriodos;
  str: string;
  literaldata: string;
  inicio: Tdate;
  tamanho: integer;

  oJson: TJsonArray;
  listtable: TList;

  posfixoKg, posfixoCx: string;
  meslit: string;
  mesInt: integer;
  meses: array [1 .. 12] of string;
  anoinicial, anoFinal ,anoProducao: integer;
  listaAno: TStrings;
  AnoQuebrado: TStrings;
  objsoma: TSomaFazendas;
  objquebrado: TAnoQuebrado;
  poscoluna: integer;
  mesQuebrado: TMesesQuebrados;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e
meses[1] := 'JAN';
meses[2] := 'FEV';
meses[3] := 'MAR';
meses[4] := 'ABR';
meses[5] := 'MAI';
meses[6] := 'JUN';
meses[7] := 'JUL';
meses[8] := 'AGO';
meses[9] := 'SET';
meses[10] := 'OUT';
meses[11] := 'NOV';
meses[12] := 'DEZ';




  // meses :=  ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul',
  // 'ago', 'set', 'out', 'nov', 'dez'];

  posfixoKg := '_kg';
  posfixoKg := '_cx';
  ListPer := TStringList.Create;
  // if (seAnos.Value <> 1) then
  // exit;

  DecodeDate(dtData2.DateTime, Ano2, Mes2, Dia2);
  DecodeDate(dtData1.DateTime, ano, mes, Dia);

  ind1 := (Ano2 - ano) * 12;
  ind1 := ind1 + (Mes2 - mes);
  // numero de meses
  if (ind1 > 12) then
  begin
    ShowMessage('Limite 12 meses');
    exit;
  end;

  listaAno := TStringList.Create;

  anoinicial := ano - seAnos.Value;
  anoFinal := ano;
  while anoinicial <= anoFinal do
  begin
    objsoma := TSomaFazendas.Create;
    for i := Low(objsoma.kgs) to High(objsoma.kgs) do
      objsoma.kgs[i] := 0;
    for i := Low(objsoma.cxs) to High(objsoma.cxs) do
      objsoma.cxs[i] := 0;

    objsoma.lstAnoQuebrado := TList.Create;
    // TAnoQuebrado
    // pesquisa meses
    objquebrado := TAnoQuebrado.Create;
    objquebrado.mesesQuebrados := TStringList.Create;
    objquebrado.ano := anoinicial.ToString();
    objsoma.lstAnoQuebrado.Add(objquebrado);
    // TMesesQuebrados
    inicio := dtData1.DateTime;
    i := 0;
    poscoluna := 0;
    anoProducao := anoInicial;
    while inicio <= dtData2.DateTime do
    begin
      DecodeDate(inicio, ano, mes, Dia);
      if (mes < 12) then
      begin
        mesQuebrado := TMesesQuebrados.Create;
        mesQuebrado.mes := mes;
        mesQuebrado.posicao := poscoluna;
        mesQuebrado.kgPos := i;
        INC(i, 1);
        mesQuebrado.cxPos := i;
        objquebrado.mesesQuebrados.AddObject(AnoProducao.ToString(), mesQuebrado);
        INC(mes, 1);
      end
      else
      begin
        mesQuebrado := TMesesQuebrados.Create;
        mesQuebrado.mes := mes;
        mesQuebrado.posicao := poscoluna;
        mesQuebrado.kgPos := i;
        INC(i, 1);
        mesQuebrado.cxPos := i;
        objquebrado.mesesQuebrados.AddObject(anoProducao.ToString(), mesQuebrado);

        mes := 1;
        INC(ano, 1);
        INC(AnoProducao,1);
        objquebrado := TAnoQuebrado.Create;
        objquebrado.mesesQuebrados := TStringList.Create;
        objquebrado.ano := AnoProducao.toString();
        objsoma.lstAnoQuebrado.Add(objquebrado);

      end;
      if (ano = Ano2) and (mes = Mes2) then
        inicio := dtData2.DateTime;
      inicio := EncodeDate(ano, mes, 1);
      INC(poscoluna, 1);
      INC(i, 1);
    end;

    listaAno.AddObject(inttostr(anoinicial), objsoma);
    INC(anoinicial, 1);
  end;

  // DEC(ind1,1);
  inicio := dtData1.DateTime;
  i := 0;
  while inicio <= dtData2.DateTime do
  begin
    objperiodo := TPeriodos.Create;
    objperiodo.data1 := inicio;
    objperiodo.total := 0.00;
    objperiodo.totalcx := 0.00;
    objperiodo.colKg := i;
    INC(i, 1);
    objperiodo.colCx := i;

    ListPer.AddObject(formatDateTime('yyyymm', objperiodo.data1), objperiodo);
    DecodeDate(inicio, ano, mes, Dia);
    if (mes < 12) then
      INC(mes, 1)
    else
    begin
      mes := 1;
      INC(ano, 1);
      // listaAno.Add(ano.ToString());
    end;

    if (ano = Ano2) and (mes = Mes2) then
      inicio := dtData2.DateTime;

    inicio := EncodeDate(ano, mes, 1);
    INC(i, 1);

  end;

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  adoSegue := TAdoDataSet.Create(self);

  with sgCompara do
  begin
    Enabled := false;
    Visible := false;
    sbTotais.Visible := false;
    ponto := GetAveCharSize(Canvas);

    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;
    ColCount := (ListPer.Count * 2) + 3;
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Descrição';
    ColWidths[colunas] := 20 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Ano';
    ColWidths[colunas] := 13 * ponto.x;
    INC(colunas, 1);

    for i := 0 to ListPer.Count - 1 do
    begin
      j := strtoint(copy(ListPer[i], 5, 2));
      objperiodo := TPeriodos(ListPer.Objects[i]);
      ColWidths[colunas] := 11 * ponto.x;
      Cells[colunas, linhas] := completestring(Canvas, meses[j] + '[kg]',
        11, false);
      INC(colunas, 1);
      ColWidths[colunas] := 7 * ponto.x;
      Cells[colunas, linhas] := completestring(Canvas, meses[j] + '[cx]',
        7, false);
      INC(colunas, 1);
    end;

    // QrSetores.Open;

    colunas := FixedCols;

    // objperiodo := TPeriodos(ListPer.Objects[0]);
    data1 := dtData1.DateTime; // .data1;

    if (rgEvento.ItemIndex = 0) then
    begin
      colhido_produzido := 1;
      literaldata := 'DATAP'
    end
    else
    begin
      literaldata := 'DATAE';
      colhido_produzido := 2;
    end;
    // objperiodo := TPeriodos(ListPer.Objects[ListPer.Count - 1]);
    data2 := dtData2.DateTime;

    linhas := FixedRows;

    dmadofinan.AtualQuery('SETORES');
    dmadofinan.QrSetores.First;

    listtable := TList.Create;
    adoPrevisao := TAdoDataSet.Create(self);

    listtable.Add(adoSegue);
    listtable.Add(adoPrevisao);
    oJson := TJsonArray.Create;
    oJson.Add('datade=' + formatDateTime('yyyy-mm-dd', dtData1.Date));
    oJson.Add('dataate=' + formatDateTime('yyyy-mm-dd', dtData2.Date));
    oJson.Add('nperiodo=' + inttostr(ListaAno.Count-1));
    oJson.Add('parteAno=12');
    oJson.Add('colhido_Produzido=' + inttostr(0));
    oJson.Add('sp_numero=303');     //[dbo].[ApiProdCacau_Meses]
    listtable := Devolve_SP_MULTI(oJson, listtable);
    adoSegue := TAdoDataSet(listtable[0]);


    adoPrevisao := TAdoDataSet(listtable[1]);

    dmadofinan.QrSetores.First;

    posfixoKg := '_kg';
    posfixoCx := '_cx';

    // if tsetor = '' then
    // begin

    for j := 0 to listaAno.Count - 1 do
    begin
      objsoma := TSomaFazendas(listaAno.Objects[j]);
      for z := 0 to objsoma.lstAnoQuebrado.Count - 1 do
      begin
        objquebrado := TAnoQuebrado(objsoma.lstAnoQuebrado[z]);

        adoSegue.Filtered := false;
        if tsetor <> '' THEN
          adoSegue.Filter := '(SETOR = ' +
            QuotedStr(tsetor) +
            ') AND ' + ' (ANO = ' + objquebrado.ano + ')'
        else
          adoSegue.Filter := ' (ANO = ' + objquebrado.ano + ')';

        adoSegue.Filtered := true;
  //      adoSegue.First;
        while not adoSegue.Eof do
        begin
          for i := 0 to objquebrado.mesesQuebrados.Count - 1 do
          begin

            mesQuebrado := TMesesQuebrados
              (objquebrado.mesesQuebrados.Objects[i]);
            mesInt := mesQuebrado.mes;
            poscoluna := mesQuebrado.posicao;
            meslit := inttostr(mesInt);
            objsoma.kgs[poscoluna] := objsoma.kgs[poscoluna] +
              adoSegue.FieldbyName(meslit + posfixoKg).asFloat;
            objsoma.cxs[poscoluna] := objsoma.cxs[poscoluna] +
              adoSegue.FieldbyName(meslit + posfixoCx).asFloat;
          end;
          adoSegue.Next;
        end;

      end;
      listaAno.Objects[j] := objsoma;
    end;

    for j := 0 to listaAno.Count - 1 do
    begin
      if (j = 0) then
      BEGIN
          if (tsetor = '') then
            Cells[1, linhas] := 'M.LIBANIO'
          else
          begin
             dmadofinan.QrSetores.Filtered := false;
             dmadofinan.QrSetores.Filter := 'COD = '+QuotedStr(tsetor);
             dmadofinan.QrSetores.Filtered := true;
             Cells[1, linhas] :=  dmadofinan.QrSetores.FieldByName('DESCRI').AsString;
             dmadofinan.QrSetores.Filtered := false;
          end;

      END;
      objsoma := TSomaFazendas(listaAno.Objects[j]);
      Cells[2, linhas] := listaAno[j];
      if (objsoma.lstAnoQuebrado.Count > 1) then
      begin
          Cells[2, linhas] := Cells[2, linhas] + '/'+
            TAnoQuebrado(objsoma.lstAnoQuebrado[objsoma.lstAnoQuebrado.Count-1]).ano;
      end;

      for z := 0 to objsoma.lstAnoQuebrado.Count - 1 do
      begin
        objquebrado := TAnoQuebrado(objsoma.lstAnoQuebrado[z]);

        for i := 0 to objquebrado.mesesQuebrados.Count - 1 do
        begin
          mesQuebrado := TMesesQuebrados(objquebrado.mesesQuebrados.Objects[i]);
          mesInt := mesQuebrado.mes;
          poscoluna := mesQuebrado.posicao;
          meslit := inttostr(mesInt);
          Cells[3 + mesQuebrado.kgPos, linhas] :=
            completestring(Canvas, floattostrf(objsoma.kgs[poscoluna], ffnumber,
            10, 2), ColWidths[3 + objperiodo.colKg], false);
          Cells[3 + mesQuebrado.cxPos, linhas] :=
            completestring(Canvas, floattostrf(objsoma.cxs[poscoluna], ffnumber,
            7, 2), ColWidths[3 + objperiodo.colCx], false);
          objperiodo := TPeriodos(ListPer.Objects[poscoluna]);
          objperiodo.total := objperiodo.total + objsoma.kgs[poscoluna];
           objperiodo.totalcx := objperiodo.totalcx + objsoma.cxs[poscoluna];
          ListPer.Objects[poscoluna] := objperiodo;
        end;
      end;

      INC(linhas, 1);
      RowCount := linhas + 1;
    end;

    Width := 20;
    Height := DefaultRowHeight * (RowCount + 2) + 10;

    tamanho := 0;
    for i := 0 to (ColCount - 1) do
    begin
      tamanho := tamanho + ColWidths[i] + 1 + 1;
      Width := Width + ColWidths[i] + 1;

    end;

    // sbTotais.visible := true;
    Enabled := true;
    Visible := true;

    Cells[2, linhas] := 'MEDIA ' + inttostr((seAnos.Value + 1)) + ' ANOS';

    for i := 0 to ListPer.Count - 1 do
    begin
      objperiodo := TPeriodos(ListPer.Objects[i]);
      Cells[3 + objperiodo.colKg, linhas] :=
        completestring(Canvas,
        floattostrf(objperiodo.total / (seAnos.Value + 1), ffnumber, 10, 2),
        ColWidths[3 + objperiodo.colKg], false);
      Cells[3 + objperiodo.colCx, linhas] :=
        completestring(Canvas,
        floattostrf(objperiodo.totalcx / (seAnos.Value + 1), ffnumber, 7, 2),
        ColWidths[3 + objperiodo.colCx], false)
    end;

    INC(linhas, 1);

    RowCount := linhas + 1;

    Cells[2, linhas] := 'SOMA ' + inttostr((seAnos.Value + 1)) + ' ANOS';;

    for i := 0 to ListPer.Count - 1 do
    begin
      objperiodo := TPeriodos(ListPer.Objects[i]);
      Cells[3 + objperiodo.colKg, linhas] :=
        completestring(Canvas, floattostrf(objperiodo.total, ffnumber, 10, 2),
        ColWidths[3 + objperiodo.colKg], false);
      Cells[3 + objperiodo.colCx, linhas] :=
        completestring(Canvas, floattostrf(objperiodo.totalcx, ffnumber, 7, 2),
        ColWidths[3 + objperiodo.colCx], false)
    end;

    ListPer.Free;

    if frmCompara.ClientWidth < (tamanho + sgCompara.Left + 50) then
      frmCompara.ClientWidth := tamanho + sgCompara.Left + 50;
    // Panel2.Refresh();
  end;
  adoSegue.Destroy;
end;

procedure TfrmCompara.seAnosChange(Sender: TObject);
begin
  { if (Sender as TSpinEdit).Value = 1 then
    begin
    rgPeriodo.Items.Clear;
    rgPeriodo.Items.Add('Anual');
    rgPeriodo.Items.Add('Mensal');
    rgPeriodo.ItemIndex := 0;
    end
    else
    begin
    rgPeriodo.Items.Clear;
    rgPeriodo.Items.Add('Anual');
    rgPeriodo.Items.Add('Mensal');
    rgPeriodo.ItemIndex := 0;
    end;

    sbBotaoOk.Enabled := true;
  }
end;

procedure TfrmCompara.cbSetoresEnter(Sender: TObject);
var
  guarde: NovoObj;
begin
  with Sender as TComboBox do
  begin
    if (Items.Count > 0) then
      exit;
    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.QrSetores do
    begin
      First;
      while not Eof do
      begin
        guarde := NovoObj.Create;
        guarde.cod := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' +
          FieldbyName('DESCRI').asString, guarde);
        Next;
      end;
    end;
  end;

end;

procedure TfrmCompara.cbUnidadeChange(Sender: TObject);
var
  ParaArroba: Boolean;
  lin, colun: integer;
  visiveltot: Boolean;
  decimal: integer;
begin
  // Caixas_Kg = false;
  ParaArroba := false;
  visiveltot := sbTotais.Visible;
  if (sgCompara.Visible = true) then
  begin
    with Sender as TComboBox do
      if ItemIndex = 1 then
        ParaArroba := true;
    with sgCompara do
    begin
      Visible := false;
      decimal := 2;
      if not ParaArroba then
        decimal := 0;
      for lin := 1 to RowCount - 1 do
      begin
        for colun := 2 to ColCount - 1 do
        begin
          if Cells[colun, lin] <> '' then
            Cells[colun, lin] := completestring(Canvas,
              floattostrf(transfUnid(checkstrtofloat(Cells[colun, lin]),
              ParaArroba), ffnumber, 12, decimal), ColWidths[colun], false);
        end;
      end;
      sbTotais.Visible := false;
      for colun := 0 to (sbTotais.Panels.Count - 1) do
        sbTotais.Panels[colun].text := completestring(Canvas,
          floattostrf(transfUnid(checkstrtofloat(sbTotais.Panels[colun].text),
          ParaArroba), ffnumber, 12, 2), ColWidths[2], false);
      Visible := true;
      sbTotais.Visible := visiveltot;
    end;
  end;
end;

procedure TfrmCompara.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TfrmCompara.FormCreate(Sender: TObject);

var
  guarde: NovoObj;
  ano, mes, Dia: word;
begin

  tamanhoriginal := ClientWidth;

  dmadofinan.AtualQuery('CATPROD');

  CbProduto.Items.Clear;
  with dmadofinan.QrCatProd do
  begin
    First;
    while not Eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldbyName('COD').asString;
      CbProduto.Items.AddObject(FieldbyName('DESCRI').asString, guarde);
      Next;
    end;
    First;
  end;
  if CbProduto.Items.Count > 0 then
    CbProduto.ItemIndex := 0;

  DecodeDate(Date, ano, mes, Dia);
  // inicio safra
  if mes < 4 then
    DEC(ano, 1);
  mes := 4;
  Dia := 1;

  dtData1.DateTime := EncodeDate(ano, mes, Dia);
  dtData2.DateTime := Date;

  cbUnidade.ItemIndex := 0; // quilos...

  rgPeriodo.Items.Clear;
  rgPeriodo.Items.Add('Anual');
  rgPeriodo.Items.Add('Mensal');
  rgPeriodo.ItemIndex := 0;
  seAnos.Value := 1;
end;

end.

{
  procedure TfrmCompara.AnosRelatorioMeses;

  var
  tprod: string;
  i, j, ind1, colunas, linhas, colhido_produzido: integer;
  adoSegue, adoPrevisao: TAdoDataSet;
  ponto: Tpoint;
  ListPer: TStringList;
  data1, data2: TDateTime;
  ano, Mes, Dia: word;
  Ano2, Mes2, Dia2: word;
  objperiodo: TPeriodos;
  str: string;
  literaldata: string;
  inicio: Tdate;
  tamanho: integer;

  oJson: TJsonArray;
  listtable: TList;

  posfixoKg, posfixoCx: string;
  meslit: string;
  mesInt: integer;
  meses: array [1 .. 12] of string;
  anoinicial: integer;
  listaAno: Tstrings;
  objsoma: TSomaFazendas;
  begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e
  meses[1] := 'jan';
  meses[2] := 'fev';
  meses[3] := 'mar';
  meses[4] := 'abr';
  meses[5] := 'mai';
  meses[6] := 'jun';
  meses[7] := 'jul';
  meses[8] := 'ago';
  meses[9] := 'set';
  meses[10] := 'out';
  meses[11] := 'nov';
  meses[12] := 'dez';




  // meses :=  ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul',
  // 'ago', 'set', 'out', 'nov', 'dez'];

  posfixoKg := '_kg';
  posfixoKg := '_cx';
  ListPer := TStringList.Create;
  // if (seAnos.Value <> 1) then
  // exit;

  DecodeDate(dtData2.DateTime, Ano2, Mes2, Dia2);
  DecodeDate(dtData1.DateTime, ano, Mes, Dia);

  ind1 := (Ano2 - ano) * 12;
  ind1 := ind1 + (Mes2 - Mes);
  // numero de meses
  if (ind1 > 12) then
  begin
  ShowMessage('Limite 12 meses');
  exit;
  end;

  listaAno := TStringList.Create;

  anoinicial := ano - seAnos.Value;
  while anoinicial <= ano do
  begin
  objsoma := TSomaFazendas.Create;
  for i := Low(objsoma.kgs) to High(objsoma.kgs) do
  objsoma.kgs[i] := 0;
  for i := Low(objsoma.cxs) to High(objsoma.cxs) do
  objsoma.cxs[i] := 0;
  listaAno.AddObject(inttostr(anoinicial), objsoma);
  INC(anoinicial, 1);
  end;

  // DEC(ind1,1);
  inicio := dtData1.DateTime;
  i := 0;
  while inicio <= dtData2.DateTime do
  begin
  objperiodo := TPeriodos.Create;
  objperiodo.data1 := inicio;
  objperiodo.total := 0.00;
  objperiodo.totalcx := 0.00;
  objperiodo.colKg := i;
  INC(i, 1);
  objperiodo.colCx := i;

  ListPer.AddObject(formatDateTime('yyyymm', objperiodo.data1), objperiodo);
  DecodeDate(inicio, ano, Mes, Dia);
  if (Mes < 12) then
  INC(Mes, 1)
  else
  begin
  Mes := 1;
  INC(ano, 1);
  listaAno.Add(ano.ToString());
  end;

  if (ano = Ano2) and (Mes = Mes2) then
  inicio := dtData2.DateTime;

  inicio := EncodeDate(ano, Mes, 1);
  INC(i, 1);

  end;

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
  tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
  ShowMessage('Produto Não Selecionao');
  exit;
  end;

  adoSegue := TAdoDataSet.Create(self);

  with sgCompara do
  begin
  Enabled := false;
  Visible := false;
  sbTotais.Visible := false;
  ponto := GetAveCharSize(Canvas);

  for ind1 := 0 to RowCount - 1 do
  Rows[ind1].Clear;
  for ind1 := 0 to ColCount - 1 do
  Cols[ind1].Clear;
  ColCount := (ListPer.Count * 2) + 3;
  FixedRows := 1;
  FixedCols := 1;
  // ponto.x := 6;
  RowCount := 2;
  // tam da coluna fixa
  ColWidths[0] := ponto.x;
  // Montagem do cabecário de 2 linhas
  // ind2
  colunas := 1;
  linhas := 0;
  Cells[colunas, linhas] := 'Setor';
  ColWidths[colunas] := 25 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Ano';
  ColWidths[colunas] := 5 * ponto.x;
  INC(colunas, 1);

  for i := 0 to ListPer.Count - 1 do
  begin
  j := strtoint(copy(ListPer[i], 5, 2));
  objperiodo := TPeriodos(ListPer.Objects[i]);
  ColWidths[colunas] := 11 * ponto.x;
  Cells[colunas, linhas] := completestring(Canvas, meses[j] + ' (kg)',
  11, false);
  INC(colunas, 1);
  ColWidths[colunas] := 7 * ponto.x;
  Cells[colunas, linhas] := completestring(Canvas, meses[j] + ' (cx)',
  7, false);
  INC(colunas, 1);
  end;

  // QrSetores.Open;

  colunas := FixedCols;

  // objperiodo := TPeriodos(ListPer.Objects[0]);
  data1 := dtData1.DateTime; // .data1;

  if (rgEvento.ItemIndex = 0) then
  begin
  colhido_produzido := 1;
  literaldata := 'DATAP'
  end
  else
  begin
  literaldata := 'DATAE';
  colhido_produzido := 2;
  end;
  // objperiodo := TPeriodos(ListPer.Objects[ListPer.Count - 1]);
  data2 := dtData2.DateTime;

  linhas := FixedRows;

  dmadofinan.AtualQuery('SETORES');
  dmadofinan.QrSetores.First;

  listtable := TList.Create;
  adoPrevisao := TAdoDataSet.Create(self);
  listtable.Add(adoPrevisao);
  listtable.Add(adoSegue);
  oJson := TJsonArray.Create;
  oJson.Add('datade=' + formatDateTime('yyyy-mm-dd', dtData1.Date));
  oJson.Add('dataate=' + formatDateTime('yyyy-mm-dd', dtData2.Date));
  oJson.Add('nperiodo=' + inttostr(ListPer.Count));
  oJson.Add('parteAno=12');
  oJson.Add('colhido_Produzido=' + inttostr(0));
  oJson.Add('sp_numero=303');
  listtable := Devolve_SP_MULTI(oJson, listtable);
  adoPrevisao := TAdoDataSet(listtable[0]);
  adoSegue := TAdoDataSet(listtable[1]);

  dmadofinan.QrSetores.First;

  posfixoKg := '_kg';
  posfixoCx := '_cx';

  if tsetor = '' then
  begin

  for j := 0 to listaAno.Count - 1 do
  begin
  adoSegue.Filtered := false;
  if tsetor <> '' THEN
  adoSegue.Filter := '(SETOR = ' +
  QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString) +
  ') AND ' + ' (ANO = ' + QuotedStr(listaAno[j]) + ')'
  else
  adoSegue.Filter := ' (ANO = ' + QuotedStr(listaAno[j]) + ')';

  adoSegue.Filtered := true;
  objsoma := TSomaFazendas(listaAno.Objects[j]);
  while not adoSegue.Eof do
  begin
  for i := 0 to ListPer.Count - 1 do
  begin
  mesInt := strtoint(copy(ListPer[i], 5, 2));
  meslit := inttostr(mesInt);
  objsoma.kgs[mesInt] := objsoma.kgs[mesInt] +
  adoSegue.FieldbyName(meslit + posfixoKg).asFloat;
  objsoma.cxs[mesInt] := objsoma.cxs[mesInt] +
  adoSegue.FieldbyName(meslit + posfixoCx).asFloat;
  end;
  adoSegue.Next;
  end;
  listaAno.Objects[j] := objsoma;
  end;
  for j := 0 to listaAno.Count - 1 do
  begin
  if (tsetor = '') then
  Cells[1, linhas] := 'M.LIBANIO';
  Cells[2, linhas] := listaAno[j];
  objsoma := TSomaFazendas(listaAno.Objects[j]);
  for i := 0 to ListPer.Count - 1 do
  begin
  mesInt := strtoint(copy(ListPer[i], 5, 2));
  meslit := inttostr(mesInt);
  // objSoma.kgs[MesInt] := objSoma.kgs[MesInt] +  adoSegue.FieldbyName(meslit + posfixoKg).asFloat;
  // objSoma.cxs[MesInt] := objSoma.cxs[MesInt] +  adoSegue.FieldbyName(meslit + posfixoCx).asFloat;

  objperiodo := TPeriodos(ListPer.Objects[i]);
  Cells[3 + objperiodo.colKg, linhas] :=
  completestring(Canvas, floattostrf(objsoma.kgs[mesInt], ffnumber,
  10, 2), ColWidths[3 + objperiodo.colKg], false);

  Cells[3 + objperiodo.colCx, linhas] :=
  completestring(Canvas, floattostrf(objsoma.cxs[mesInt], ffnumber, 7,
  2), ColWidths[3 + objperiodo.colCx], false);

  objperiodo.total := objperiodo.total + objsoma.kgs[mesInt];
  objperiodo.totalcx := objperiodo.totalcx + objsoma.cxs[mesInt];
  ListPer.Objects[i] := objperiodo;
  end;
  INC(linhas, 1);
  RowCount := linhas + 1;
  end;

  end;
  if tsetor <> '' then
  begin
  while not(dmadofinan.QrSetores.Eof) do
  begin
  if (dmadofinan.QrSetores.FieldbyName('COD').asString <> tsetor) then
  BEGIN
  dmadofinan.QrSetores.Next;
  continue;
  END;

  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;
  adoSegue.Filtered := false;
  adoSegue.Filter := ' SETOR = ' +
  QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString);
  adoSegue.Filtered := true;
  if adoSegue.RecordCount = 0 then
  begin
  dmadofinan.QrSetores.Next;
  continue;

  end;

  for j := 0 to listaAno.Count - 1 do
  begin

  Cells[1, linhas] := dmadofinan.QrSetores.FieldbyName
  ('DESCRI').asString;
  adoSegue.Filtered := false;
  adoSegue.Filter := '(SETOR = ' +
  QuotedStr(dmadofinan.QrSetores.FieldbyName('COD').asString) +
  ') AND ' + ' (ANO = ' + QuotedStr(listaAno[j]) + ')';
  adoSegue.Filtered := true;
  if adoSegue.RecordCount = 0 then
  continue;
  Cells[2, linhas] := listaAno[j];

  for i := 0 to ListPer.Count - 1 do
  begin
  meslit := inttostr(strtoint(copy(ListPer[i], 5, 2)));

  objperiodo := TPeriodos(ListPer.Objects[i]);
  Cells[3 + objperiodo.colKg, linhas] :=
  completestring(Canvas,
  floattostrf(adoSegue.FieldbyName(meslit + posfixoKg).asFloat,
  ffnumber, 10, 2), ColWidths[3 + objperiodo.colKg], false);

  Cells[3 + objperiodo.colCx, linhas] :=
  completestring(Canvas,
  floattostrf(adoSegue.FieldbyName(meslit + posfixoCx).asFloat,
  ffnumber, 7, 2), ColWidths[3 + objperiodo.colCx], false);

  objperiodo.total := objperiodo.total + adoSegue.FieldbyName
  (meslit + posfixoKg).asFloat;
  objperiodo.totalcx := objperiodo.totalcx +
  adoSegue.FieldbyName(meslit + posfixoCx).asFloat;
  ListPer.Objects[i] := objperiodo;
  end;
  INC(linhas, 1);
  RowCount := linhas + 1;
  end;
  dmadofinan.QrSetores.Next;
  end;
  end;

  Width := 20;
  Height := DefaultRowHeight * (RowCount + 2) + 10;

  tamanho := 0;
  for i := 0 to (ColCount - 1) do
  begin
  tamanho := tamanho + ColWidths[i] + 1 + 1;
  Width := Width + ColWidths[i] + 1;

  end;

  // sbTotais.visible := true;
  Enabled := true;
  Visible := true;

  Cells[1, linhas] := 'MEDIA ' + inttostr((seAnos.Value + 1)) + ' ANOS';

  for i := 0 to ListPer.Count - 1 do
  begin
  objperiodo := TPeriodos(ListPer.Objects[i]);
  Cells[3 + objperiodo.colKg, linhas] :=
  completestring(Canvas,
  floattostrf(objperiodo.total / (seAnos.Value + 1), ffnumber, 10, 2),
  ColWidths[3 + objperiodo.colKg], false);
  Cells[3 + objperiodo.colCx, linhas] :=
  completestring(Canvas,
  floattostrf(objperiodo.totalcx / (seAnos.Value + 1), ffnumber, 7, 2),
  ColWidths[3 + objperiodo.colCx], false)
  end;

  INC(linhas, 1);

  RowCount := linhas + 1;

  Cells[1, linhas] := 'SOMA ' + inttostr((seAnos.Value + 1)) + ' ANOS';;

  for i := 0 to ListPer.Count - 1 do
  begin
  objperiodo := TPeriodos(ListPer.Objects[i]);
  Cells[3 + objperiodo.colKg, linhas] :=
  completestring(Canvas, floattostrf(objperiodo.total, ffnumber, 10, 2),
  ColWidths[3 + objperiodo.colKg], false);
  Cells[3 + objperiodo.colCx, linhas] :=
  completestring(Canvas, floattostrf(objperiodo.totalcx, ffnumber, 7, 2),
  ColWidths[3 + objperiodo.colCx], false)
  end;

  ListPer.Free;

  if frmCompara.ClientWidth < (tamanho + sgCompara.Left + 50) then
  frmCompara.ClientWidth := tamanho + sgCompara.Left + 50;
  // Panel2.Refresh();
  end;
  adoSegue.Destroy;
  end;



}
