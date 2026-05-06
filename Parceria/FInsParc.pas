unit FInsParc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, Grids, DBGrids, StdCtrls, Mask, ExtCtrls, Buttons, //funcoes,
  ComCtrls, ufuncoes, Data.Win.ADODB, funcoes_server,funcoes_conversao;

type
  TObjSoma = class(TObject)
    sdoant: double;
    debito: double;
    credito: double;
    sdoatual: double;
    sdoPassado: double;
    Producao: double;
    Vendas: double;
    Producao_Pa: double;
    Vendas_Pa: double;
    RI: double;
  end;

  TfrmInsParc = class(TForm)
    Panel1: TPanel;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
    sbBotaoOk: TSpeedButton;
    dtData2: TDateTimePicker;
    Label4: TLabel;
    dtData1: TDateTimePicker;
    Label8: TLabel;
    DsMestre: TDataSource;
    Panel2: TPanel;
    SpeedButton1: TSpeedButton;
    qrSetor: TADODataSet;
    qrParc: TADODataSet;
    QrCCPARC: TADODataSet;
    PageControl1: TPageControl;
    tsParc: TTabSheet;
    sgParceiro: TStringGrid;
    sgDinheiro: TStringGrid;
    procedure cbSetoresChange(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure sgParceiroSelectCell(Sender: TObject; ACol, ARow: Integer;
      var CanSelect: Boolean);
    procedure sgParceiroEnter(Sender: TObject);
    procedure sgParceiroExit(Sender: TObject);
    procedure sbImpClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure dtData2Change(Sender: TObject);

    private

      function TotaisDinheiro(tsetor, tcentro: string; inicio, fim: TDate)
        : TObjSoma;

      { Private declarations }
    public

      //
      procedure ApronteDinheiro(linhaParc: Integer);
      //

      { Public declarations }
  end;

  TObjDoc = class(TObject)
    // tcod : string;
    tDoc: string;
  end;

var
  frmInsParc: TfrmInsParc;

implementation

uses u_dmadofinan, fqrcc, fQrInsumoParc; // fQrCCParc;
{$R *.DFM}

procedure TfrmInsParc.cbSetoresChange(Sender: TObject);
begin
  cbCentro.Text := '';
  cbCentro.Items.Clear;
  tsParc.Visible := False;
end;

procedure TfrmInsParc.cbSetoresEnter(Sender: TObject);

var
  guarde: TObjDoc;
  str: string;
begin
  with cbSetores do
    begin
 
      if (Items.Count > 0) then
        EXIT;

      str := 'SELECT DISTINCT COD, SETORES.DESCRI FROM SETORES ' +
        ' WHERE COD = any ' + '( SELECT GLEBAS.SETOR FROM  CONTRATO,' +
        ' GLEBAS WHERE (CONTRATO.GLEBA = GLEBAS.COD)' +
        ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
        dtData1.DateTime) + ''') ) and (CONTRATO.FIM >= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) ) ' +
        ' order by COD';

      qrSetor := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSetor);
      //
      with qrSetor do
        begin
          first;

          while not eof do
            begin
              if (fieldbyName('DESCRI').isnull) then
                begin
                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              Items.AddObject(fieldbyName('COD').AsString + ' ' +
                fieldbyName('DESCRI').AsString, guarde);
              next;
            end;
          active := False;

        end;
    end;

end;

procedure TfrmInsParc.cbCentroEnter(Sender: TObject);
var
  guarde: TObjDoc;
  tsetor: string;
begin
  if cbSetores.ItemIndex = -1 then
    begin
      EXIT;
    end;

  with Sender as TComboBox do
    begin
      if (Items.Count > 0) then
        EXIT;
      guarde := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]);
      tsetor := guarde.tDoc;
      dmadofinan.AtualQuery('GLEBAS');
      dmadofinan.QrGlebas.Filter := 'SETOR = ''' + tsetor + '''';
      dmadofinan.QrGlebas.Filtered := true;
      with dmadofinan.QrGlebas do
        begin
          while not eof do
            begin
              if not(fieldbyName('FIM').asFloat = 0) then
                begin
                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').AsString;
              Items.AddObject(fieldbyName('COD').AsString + ' ' +
                fieldbyName('DESCRI').AsString, guarde);
              next;
            end;
           filtered := false;
        end;
    end;

end;

procedure TfrmInsParc.sbBotaoOkClick(Sender: TObject);
var
  data1, data2: TDateTime;
  tsdo, tdeb, tcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;

  SomaParc: TObjSoma;
  TotdINHEIRO: TObjSoma;
  str : string;
  tDoc, tsetor, tcentro: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;
begin

  TotdINHEIRO := TObjSoma.Create;
  TotdINHEIRO.sdoant := 0.00;
  TotdINHEIRO.debito := 0.00;
  TotdINHEIRO.credito := 0.00;
  TotdINHEIRO.sdoatual := 0.00;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]).tDoc;

  tcentro := '';
  if (cbCentro.ItemIndex > -1) then
    tcentro := TObjDoc(cbCentro.Items.Objects[cbCentro.ItemIndex]).tDoc;

  { tproduto := '';
    if (cbProduto.ItemIndex > - 1)  then
    tproduto := TobjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tdoc;
  }

        with qrParc do
      begin

        str := 'SELECT CONTRATO.GLEBA, PARCEIRO.NOME,PARCEIRO.COD,GLEBAS.SETOR ,SETORES.DESCRI as DESCRICAO,'+
           'CONTRATO.INICIO,CONTRATO.FIM,NCONTRA FROM CONTRATO'
        + ' ,PARCEIRO,GLEBAS,SETORES  WHERE (CONTRATO.COD = PARCEIRO.COD)  ' +
          '  AND  (CONTRATO.GLEBA = GLEBAS.COD) ' +
          ' AND (GLEBAS.SETOR = SETORES.COD) '+
          ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
          dtData2.DateTime) + ''') ) and (CONTRATO.FIM >= CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + '''))' +
          ' and (CONTRATO.ncontra is not null )';
        if tsetor <> '' then
          str := str + ' and  (GLEBAS.SETOR = ''' + tsetor + ''')';
        if tcentro <> '' then
          str := str + ' and  (CONTRATO.GLEBA = ''' + tcentro + ''')';

        str := str + ' order by GLEBAS.SETOR,CONTRATO.GLEBA,COntrato.ncontra';
        qrParc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrParc);

      end;





  tsdo := 0;

  try
        str := 'Select data,centro,Setor,Hist,DOC, valor  from CUSPARC' +
      ' where data BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.DateTime) + ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.DateTime) + ''') ' + ' and PARC = ''P'' '+
      ' and ((DOC = ''OBJ1'') or (DOC = ''OBJ2'') or (DOC = ''OBJ3'') ) ';
    if (tsetor <> '') then
      str := str + ' and (SETOR = ''' + tsetor + ''') ';
    if (tcentro <> '') then
      str := str + ' and (CENTRO = ''' + tcentro + ''') ';

    str := str + ' ORDER BY setor,centro,data';

    QrCCPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrCCPARC);


  except
    raise;
  end;

  with sgParceiro do
    begin
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      RowCount := qrParc.RecordCount+1;
      ColCount := 4 + 2 + 1; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;

      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;

      linhas := 0;
      Cells[colunas, linhas] := 'Setor';
      ColWidths[colunas] := 7 * ponto.x;
      INC(colunas, 1);

      linhas := 0;
      Cells[colunas, linhas] := 'Gleba';
      ColWidths[colunas] := 7 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Parceiro';
      ColWidths[colunas] := 35 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Inicio';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Término';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := 'Cntr.';
      ColWidths[colunas] := 5 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      linhas := FixedRows;
      colunas := FixedCols;
      qrParc.first;
      while not(qrParc.eof) do
        begin
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;
          Cells[1, linhas] := qrParc.fieldbyName('Setor').AsString;
          Cells[2, linhas] := qrParc.fieldbyName('Gleba').AsString;
          Cells[3, linhas] := qrParc.fieldbyName('Nome').AsString;
          Cells[4, linhas] := qrParc.fieldbyName('Inicio').AsString;
          Cells[5, linhas] := qrParc.fieldbyName('Fim').AsString;
          Cells[6, linhas] := qrParc.fieldbyName('NCONTRA').AsString;
          qrParc.next;
          INC(linhas, 1);
        end;

      qrParc.first;

    end;

  with sgParceiro do
    begin
      Width := 20;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i] + 1;
    end;

  TotdINHEIRO.Free;

  tsParc.Visible := true;
  ApronteDinheiro(sgParceiro.Row);

  sgParceiro.SetFocus;

end;

procedure TfrmInsParc.ApronteDinheiro(linhaParc: Integer);
  function SoUnid(thist: string): string;
  var
    ind, i: Integer;
  begin
    result := '';
    ind := pos(' ', thist);
    for i := ind + 1 to Length(thist) do
      begin
        if thist[i] = ' ' then
          break;
        result := result + thist[i];
      end;

  end;
  function SoDESC(thist: string): string;
  var
    ind, i: Integer;
  begin
    result := '';
    ind := pos(' ', thist);
    result := copy(thist, ind + 1, (Length(thist) - ind));
    ind := pos(' ', result);
    result := copy(result, ind + 1, (Length(result) - ind));
  end;

var
  tsdo: double;
  // guarde : TObjDoc;
  ponto: Tpoint;

  inicio, fim: TDateTime;
  tsetor, tcentro: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;
begin

  { if linhaParc < 0 then
    begin
    with SgDinheiro do
    begin
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
    Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
    Cols[ind1].Clear;
    RowCount := 2;
    ColCount := 2;  // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    end;
    exit;
    end; }
  if linhaParc > sgParceiro.RowCount - 1 then
    EXIT;

  { if linhaParc <> -1 then
    begin
    tsetor := sgPArceiro.Cells[1,LinhaParc];
    tcentro := sgPArceiro.Cells[2,LinhaParc];
    inicio := strtodate(sgPArceiro.Cells[4,LinhaParc]);
    fim :=    strtodate(sgPArceiro.Cells[5,LinhaParc]);
    end
    else
    begin
    inicio := dtData1.DateTime;
    fim    := dtData2.DateTime;
    tcentro := QrParc.fieldbyName('Gleba').asString;
    tsetor  := QrParc.fieldbyName('Setor').asString;
    end; }


  // tsetor := sgPArceiro.Cells[1,LinhaParc];
  // tcentro := sgPArceiro.Cells[2,LinhaParc];

  try
    if linhaParc <> -1 then
      begin
        tsetor := sgParceiro.Cells[1, linhaParc];
        tcentro := sgParceiro.Cells[2, linhaParc];
        inicio := strtodate(sgParceiro.Cells[4, linhaParc]);
        fim := strtodate(sgParceiro.Cells[5, linhaParc]);
      end
    else
      begin
        inicio := dtData1.DateTime;
        fim := dtData2.DateTime;
        tcentro := qrParc.fieldbyName('Gleba').AsString;
        tsetor := qrParc.fieldbyName('Setor').AsString;
      end;
  except
    raise;
  end;

  tsdo := 0;

  { tsdo := 0;
    with QrSdoRecPArc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;
    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    if (tsetor+tcentro) = (fieldbyName('Setor').asString + fieldbyName('Centro').asString) then
    tsdo := FieldByName('SdoValor').asFloat;
    end;

    with QrSdoccParc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;

    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    if (tsetor+tcentro) = (fieldbyName('Setor').asString + fieldbyName('Centro').asString) then
    tsdo := tsdo - FieldByName('SdoValor').asFloat;
    end;

    with QrRecParc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;

    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    end; }

  with QrCCPARC do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').AsString +
        fieldbyName('Centro').AsString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').AsString +
        fieldbyName('Centro').AsString)) do
        next;
    end;

  sgDinheiro.Enabled := true;

  with sgDinheiro do
    begin

      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      ColCount := 2; // data ,produto, entrega, fecha, saldo
      RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

    end;

  if ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').AsString +
    QrCCPARC.fieldbyName('Centro').AsString))

  then

    with sgDinheiro do
      begin
        ColCount := 5; //
        FixedRows := 1;
        FixedCols := 1;
        // ponto.x := 6;
        ponto := GetAveCharSize(Canvas);
        RowCount := 3;
        // if RowCount = 1 then
        // RowCount := RowCount+1;

        // tam da coluna fixa
        ColWidths[0] := ponto.x;
        // Montagem do cabecário de 2 linhas
        // ind2
        colunas := 1;
        linhas := 0;

        ColWidths[colunas] := 11 * ponto.x;
        Cells[colunas, linhas] := 'Quant.';
        INC(colunas, 1);

        ColWidths[colunas] := 11 * ponto.x;
        Cells[colunas, linhas] := 'Unid';
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Materiais/Serviços  ';
        ColWidths[colunas] := 60 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Valor(R$)';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[1, linhas] := completestring(Canvas, Cells[1, linhas],
          ColWidths[1], False);
        for i := 2 to 3 do
          Cells[i, linhas] := completestring(Canvas, Cells[i, linhas],
            ColWidths[i], true);

        Cells[4, linhas] := completestring(Canvas, Cells[4, linhas],
          ColWidths[4], False);

        linhas := FixedRows;
        colunas := FixedCols;

        { if tsdo <> 0 then
          begin
          Cells[1,linhas] := FormatDateTime('dd/mm/yyyy',(dtData1.DateTime-1));
          Cells[2,linhas] := 'Transporte Sdo Anterior';
          Cells[3,linhas] := ' ';
          Cells[4,linhas] := ' ';

          Cells[5,linhas] := CompleteString(Canvas,floattostrf(tsdo,ffnumber,11,2),ColWidths[5],false);
          INC(linhas,1);
          end; }

        while (not(QrCCPARC.eof) and
          ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').AsString +
          QrCCPARC.fieldbyName('Centro').AsString))) do

          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrCCPARC.fieldbyName('Data').AsDateTime < inicio) or
              (QrCCPARC.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrCCPARC.next;
                continue;
              end;
            tsdo := tsdo +
              ptRound((QrCCPARC.fieldbyName('VALOR').asFloat * 2), 2);
            if QrCCPARC.fieldbyName('DOC').AsString <> 'OBJ3' THEN
              begin
                Cells[1, linhas] := 'XXXXX';
                // FormatDateTime('dd/mm/yyyy',QrCcParc.FieldbyName('Data').asDateTime);
                Cells[2, linhas] := 'XXXX';
                Cells[3, linhas] := QrCCPARC.fieldbyName('Hist').AsString;

              end
            else
              begin
                Cells[1, linhas] := completestring(Canvas,
                  floattostrf(ptRound(QrCCPARC.fieldbyName('QUANT').asFloat * 2,
                  2), ffnumber, 11, 2), ColWidths[1], False);
                Cells[2, linhas] :=
                  SoUnid(QrCCPARC.fieldbyName('Hist').AsString);
                Cells[3, linhas] :=
                  SoDESC(QrCCPARC.fieldbyName('Hist').AsString);
              end;
            Cells[4, linhas] := completestring(Canvas,
              floattostrf(ptRound(QrCCPARC.fieldbyName('VALOR').asFloat * 2, 2),
              ffnumber, 11, 2), ColWidths[4], False);
            QrCCPARC.next;
            INC(linhas, 1);
          end;
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        Cells[1, linhas] := 'XXXXX';
        Cells[2, linhas] := 'XXXX';
        Cells[3, linhas] := '                   ' + 'TOTAL => ';
        Cells[4, linhas] := completestring(Canvas, floattostrf(tsdo, ffnumber,
          11, 2), ColWidths[4], False);
        // Linha de Totais

      end;


  // tsdo := (QrSdoCCPARC.FieldByName('SdoValor').asFloat - QrSdoRECPARC.FieldByName('SdoValor').asFloat);

  sgDinheiro.Visible := true;

  with sgDinheiro do
    begin
      Width := 22;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i];
    end;

  { if tsdo = 0 then
    sgDinheiro.Rows.Clear; }

end;

function TfrmInsParc.TotaisDinheiro(tsetor, tcentro: string; inicio, fim: TDate)
  : TObjSoma;
var
  i: Integer;
begin
  result := TObjSoma.Create;
  result.sdoant := 0.00;
  result.debito := 0.00;
  result.credito := 0.00;
  result.sdoatual := 0.00;
  { with QrSdoRecPArc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;
    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    if (tsetor+tcentro) = (fieldbyName('Setor').asString + fieldbyName('Centro').asString) then
    result.sdoant := FieldByName('SdoValor').asFloat;
    end;

    with QrSdoccParc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;

    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    if (tsetor+tcentro) = (fieldbyName('Setor').asString + fieldbyName('Centro').asString) then
    result.sdoant := result.sdoant - FieldByName('SdoValor').asFloat;
    end;

    with QrRecParc do
    begin
    while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    prior;

    while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Centro').asString)) do
    next;
    end;
  }
  with QrCCPARC do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').AsString +
        fieldbyName('Centro').AsString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').AsString +
        fieldbyName('Centro').AsString)) do
        next;
    end;

  while not(QrCCPARC.eof) and
    ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').AsString +
    QrCCPARC.fieldbyName('Centro').AsString)) do
    begin
      if (QrCCPARC.fieldbyName('Data').AsDateTime >= inicio) and
        (QrCCPARC.fieldbyName('Data').AsDateTime <= fim) then
        result.debito := result.debito + QrCCPARC.fieldbyName('Valor').asFloat;
      QrCCPARC.next;
    end;

  { while not(QrRecParc.Eof) and ((tsetor+tcentro) =  (QrRecParc.fieldbyName('Setor').asString + QrrecPArc.fieldbyName('Centro').asString))
    do begin
    if (QrRecParc.FieldbyName('Data').asDateTime >= inicio) and (QrRecParc.FieldbyName('Data').asDateTime <= fim) then
    result.credito := result.credito + QrRecParc.FieldbyName('Valor').asFloat;
    QrRecParc.Next;
    end; }

  result.sdoatual := result.sdoant + result.credito - result.debito;

end;

procedure TfrmInsParc.sgParceiroSelectCell(Sender: TObject; ACol, ARow: Integer;
  var CanSelect: Boolean);
begin
  ApronteDinheiro(ARow);
end;

procedure TfrmInsParc.sgParceiroEnter(Sender: TObject);
begin
  // with Sender as TStringGrid do
  // begin
  // color := clBackGround;
  // end;
end;

procedure TfrmInsParc.sgParceiroExit(Sender: TObject);
begin
  // with Sender as TStringGrid do
  // begin
  // color := clWindow;
  // end;
end;

procedure TfrmInsParc.sbImpClick(Sender: TObject);
begin
{$ifndef QR}
  _OpenWindow(TfrmQrCc, frmQrCc);

  frmQrCc.QuickRep1.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataField := 'Nome';
  frmQrCc.QrDbGleba.DataSet := qrParc;
  frmQrCc.QrDbGleba.DataField := 'Gleba';

  frmQrCc.QRLabPeriodo.caption := 'Periodo:' + FormatDateTime('dd/mm/yyyy',
    dtData1.DateTime) + '  a  ' + FormatDateTime('dd/mm/yyyy',
    dtData2.DateTime);

  frmQrCc.QuickRep1.Preview;

  frmQrCc.Close;

  {$endif}
end;

procedure TfrmInsParc.SpeedButton1Click(Sender: TObject);
begin
  if qrParc.active = False then
    EXIT;
    {$ifndef QR}
  _OpenWindow(TfrmQrInsumoParc, frmQrInsumoParc);

  frmQrInsumoParc.QuickRep1.DataSet := qrParc;
  frmQrInsumoParc.QrDbOutorgado.DataSet := qrParc;
  frmQrInsumoParc.QrDbOutorgado.DataField := 'Nome';
  frmQrInsumoParc.QrDbAssinatura.DataSet := qrParc;
  frmQrInsumoParc.QrDbAssinatura.DataField := 'Nome';

  frmQrInsumoParc.QrDbGleba.DataSet := qrParc;
  frmQrInsumoParc.QrDbGleba.DataField := 'Gleba';
  frmQrInsumoParc.QrDbFAZENDA.DataSet := qrParc;
  frmQrInsumoParc.QrDbFAZENDA.DataField := 'DESCRICAO';
  // FrmQrInsumoParc.QrDBContrato.Dataset := QrParc;
  // FrmQrInsumoParc.QrDBContrato.DataField := 'NCOntra';
  // FrmQrInsumoParc.QrDbInicio.Dataset := QrParc;
  // rmQrInsumoParc.QrDbInicio.DataField := 'Inicio';
  // FrmQrInsumoParc.QrLB.Dataset := QrParc;
  frmQrInsumoParc.QrInicio.caption := FormatDateTime('dd/mm/yyyy',
    dtData1.date);
  frmQrInsumoParc.QrFim.caption := FormatDateTime('dd/mm/yyyy', dtData2.date);;

  frmQrInsumoParc.QRLabLocalData.caption := 'Gandu(Ba),' +
    FormatDateTime('dd/mm/yyyy', dtData2.DateTime);

  frmQrInsumoParc.QuickRep1.PreviewModal;

  frmQrInsumoParc.Close;
  {$endif}

  sgParceiro.SetFocus;
  ApronteDinheiro(sgParceiro.Row);

end;

procedure TfrmInsParc.FormCreate(Sender: TObject);
var
  ano, mes, dia: word;
  guarde: TObjDoc;

begin

  DecodeDate(date, ano, mes, dia);
  // inicio safra
  dia := 1;
  dtData1.DateTime := EncodeDate(ano, mes, dia);
  INC(mes, 1);
  if mes > 12 then
    begin
      INC(ano, 1);
      mes := 1;
    end;
  dtData2.DateTime := EncodeDate(ano, mes, dia) - 1;

  tsParc.Visible := False;

end;

procedure TfrmInsParc.FormClose(Sender: TObject; var Action: TCloseAction);
begin

  // if QrParc.Active then  QrParc.active := false;
  // if QrSetor.Active then  QrSetor.active := false;
  // if QrCCPArc.Active then  QrCCPArc.active := false;
  Action := CAFREE;

end;

procedure TfrmInsParc.dtData2Change(Sender: TObject);
begin
  tsParc.Visible := False;
end;

end.


{  qrareas
  DatabaseName = 'DbCampo'
    SQL.Strings = (
      'SELECT Areas.QUA, Produto.QUA, Areas.HA, Produto.DATAE'
      'FROM "AREAS.DBF" Areas'
      '   LEFT OUTER JOIN ":Trabalho:PRODUTO.DBF" Produto'
      '   ON  (Areas.QUA = Produto.QUA)  , "AREAS.DBF" Areas_1')


object QrRealizado: TQuery
    OnCalcFields = QrRealizadoCalcFields
    DatabaseName = 'DbTrabalho'
    SQL.Strings = (

        'SELECT SETOR, CENTRO, PRODUTIV,SALDOTIV,REDITIV, O_PRODUT, Prod_' +
        'TOT,'
      '       PARC_MOB,  CUSTOMOB,  CUSTOINS,'

        '      CUSTOOUT,  INVEST,  Saldo,  Redito, AREA, PLANTAS, O_PRODT' +
        'OT, O_SALDO, O_REDITO,'
      '      R_PRODUT, R_PRODTOT, R_SALDO, R_REDITO'
      'FROM "RELGLEB.DBF" Relgleb'
      'ORDER BY PRODUTIV desc')
object QrRealizadoSETOR: TStringField
      FieldName = 'SETOR'
      Origin = 'DBTRABALHO."RELGLEB.DBF".SETOR'
      Size = 3
    end
    object QrRealizadoCENTRO: TStringField
      FieldName = 'CENTRO'
      Origin = 'DBTRABALHO."RELGLEB.DBF".CENTRO'
      Size = 4
    end
    object QrRealizadoPRODUTIV: TFloatField
      FieldName = 'PRODUTIV'
      Origin = 'DBTRABALHO."RELGLEB.DBF".PRODUTIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoO_PRODUT: TFloatField
      FieldName = 'O_PRODUT'
      Origin = 'DBTRABALHO."RELGLEB.DBF".O_PRODUT'
      DisplayFormat = '#0'
    end
    object QrRealizadoProd_TOT: TFloatField
      FieldName = 'Prod_TOT'
      Origin = 'DBTRABALHO."RELGLEB.DBF".PROD_TOT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoPARC_MOB: TFloatField
      FieldName = 'PARC_MOB'
      Origin = 'DBTRABALHO."RELGLEB.DBF".PARC_MOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoCUSTOMOB: TFloatField
      FieldName = 'CUSTOMOB'
      Origin = 'DBTRABALHO."RELGLEB.DBF".CUSTOMOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoCUSTOINS: TFloatField
      FieldName = 'CUSTOINS'
      Origin = 'DBTRABALHO."RELGLEB.DBF".CUSTOINS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoCUSTOOUT: TFloatField
      FieldName = 'CUSTOOUT'
      Origin = 'DBTRABALHO."RELGLEB.DBF".CUSTOOUT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoINVEST: TFloatField
      FieldName = 'INVEST'
      Origin = 'DBTRABALHO."RELGLEB.DBF".INVEST'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoSaldo: TFloatField
      FieldName = 'Saldo'
      Origin = 'DBTRABALHO."RELGLEB.DBF".SALDO'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoRedito: TFloatField
      FieldName = 'Redito'
      Origin = 'DBTRABALHO."RELGLEB.DBF".REDITO'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoAREA: TFloatField
      FieldName = 'AREA'
      Origin = 'DBTRABALHO."RELGLEB.DBF".AREA'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoSALDOTIV: TFloatField
      FieldName = 'SALDOTIV'
      Origin = 'DBTRABALHO."RELGLEB.DBF".SALDOTIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoREDITIV: TFloatField
      FieldName = 'REDITIV'
      Origin = 'DBTRABALHO."RELGLEB.DBF".REDITIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoPLANTAS: TFloatField
      FieldName = 'PLANTAS'
      Origin = 'DBTRABALHO."RELGLEB.DBF".PLANTAS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealizadoO_PRODTOT: TFloatField
      FieldName = 'O_PRODTOT'
      Origin = 'DBTRABALHO."RELGLEB.DBF".O_PRODTOT'
      DisplayFormat = '###'
    end
    object QrRealizadoO_SALDO: TFloatField
      FieldName = 'O_SALDO'
      Origin = 'DBTRABALHO."RELGLEB.DBF".O_SALDO'
      DisplayFormat = '###'
    end
    object QrRealizadoO_REDITO: TFloatField
      FieldName = 'O_REDITO'
      Origin = 'DBTRABALHO."RELGLEB.DBF".O_REDITO'
      DisplayFormat = '###'
    end
    object QrRealizadoR_PRODUT: TFloatField
      FieldName = 'R_PRODUT'
      DisplayFormat = '###'
    end
    object QrRealizadoR_PRODTOT: TFloatField
      FieldName = 'R_PRODTOT'
      DisplayFormat = '###'
    end
    object QrRealizadoR_SALDO: TFloatField
      FieldName = 'R_SALDO'
      DisplayFormat = '###'
    end
    object QrRealizadoR_REDITO: TFloatField
      FieldName = 'R_REDITO'
      DisplayFormat = '###'
    end
    object QrRealizadoNomedoParceiro: TStringField
      FieldKind = fkCalculated
      FieldName = 'NomedoParceiro'
      Size = 35
      Calculated = True
    end


}

{

 OnCalcFields = QrRealTotalCalcFields
    DatabaseName = 'DbTrabalho'
    SQL.Strings = (
      'SELECT  SUM(Prod_TOT) as TPROD_TOT,'

        '       SUM(PARC_MOB) as TPARC_MOB,  SUM(CUSTOMOB) as TCUSTOMOB, ' +
        'SUM(CUSTOINS) as TCUSTOINS,'
      '      SUM(CUSTOOUT) as TCUSTOOUT,  SUM(INVEST) AS TINVEST,'

        '      SUM(Saldo) as TSALDO,  SUM(Redito) AS TREDITO, SUM(AREA) A' +
        'S TAREA, SUM(PLANTAS) as TPLANTAS'
      'FROM "RELGLEB.DBF" Relgleb'
      '')
    object QrRealTotalTPROD_TOT: TFloatField
      FieldName = 'TPROD_TOT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTPARC_MOB: TFloatField
      FieldName = 'TPARC_MOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTCUSTOMOB: TFloatField
      FieldName = 'TCUSTOMOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTCUSTOINS: TFloatField
      FieldName = 'TCUSTOINS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTCUSTOOUT: TFloatField
      FieldName = 'TCUSTOOUT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTINVEST: TFloatField
      FieldName = 'TINVEST'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTSALDO: TFloatField
      FieldName = 'TSALDO'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTREDITO: TFloatField
      FieldName = 'TREDITO'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTAREA: TFloatField
      FieldName = 'TAREA'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalTPLANTAS: TFloatField
      FieldName = 'TPLANTAS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealTotalMeProdutiv: TFloatField
      FieldKind = fkCalculated
      FieldName = 'MeProdutiv'
      DisplayFormat = '#,##0.00'
      Calculated = True
    end
    object QrRealTotalMeSaldo: TFloatField
      FieldKind = fkCalculated
      FieldName = 'MeSaldo'
      DisplayFormat = '#,##0.00'
      Calculated = True
    end
    object QrRealTotalMeRedito: TFloatField
      FieldKind = fkCalculated
      FieldName = 'MeRedito'
      DisplayFormat = '#,##0.00'
      Calculated = True
    end

}

{
DatabaseName = 'DBTRABALHO'
    SQL.Strings = (
      'SELECT SETOR,  PRODUTIV,SALDOTIV,REDITIV, O_PRODUT, Prod_TOT,'
      '       PARC_MOB,  CUSTOMOB,  CUSTOINS,'

        '      CUSTOOUT,  INVEST,  Saldo,  Redito, AREA, PLANTAS, O_PRODT' +
        'OT, O_SALDO, O_REDITO'
      'FROM "RELSETOR.DBF" RelSETOR'
      'ORDER BY PRODUTIV desc')
    object QrRealSetorSETOR: TStringField
      FieldName = 'SETOR'
      Size = 3
    end
    object QrRealSetorPRODUTIV: TFloatField
      FieldName = 'PRODUTIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorSALDOTIV: TFloatField
      FieldName = 'SALDOTIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorREDITIV: TFloatField
      FieldName = 'REDITIV'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorProd_TOT: TFloatField
      FieldName = 'Prod_TOT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorPARC_MOB: TFloatField
      FieldName = 'PARC_MOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorCUSTOMOB: TFloatField
      FieldName = 'CUSTOMOB'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorCUSTOINS: TFloatField
      FieldName = 'CUSTOINS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorCUSTOOUT: TFloatField
      FieldName = 'CUSTOOUT'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorINVEST: TFloatField
      FieldName = 'INVEST'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorSaldo: TFloatField
      FieldName = 'Saldo'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorRedito: TFloatField
      FieldName = 'Redito'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorAREA: TFloatField
      FieldName = 'AREA'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorPLANTAS: TFloatField
      FieldName = 'PLANTAS'
      DisplayFormat = '#,##0.00'
    end
    object QrRealSetorO_PRODUT: TFloatField
      FieldName = 'O_PRODUT'
      DisplayFormat = '##'
    end
    object QrRealSetorO_PRODTOT: TFloatField
      FieldName = 'O_PRODTOT'
      DisplayFormat = '##'
    end
    object QrRealSetorO_REDITO: TFloatField
      FieldName = 'O_REDITO'
      DisplayFormat = '##'
    end
    object QrRealSetorO_SALDO: TFloatField
      FieldName = 'O_SALDO'
      DisplayFormat = '##'
    end

}
