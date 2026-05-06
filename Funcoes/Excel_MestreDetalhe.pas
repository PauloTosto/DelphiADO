unit Excel_MestreDetalhe;

interface

uses Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Data.DB,
  Vcl.DBGrids,

  Vcl.Dialogs, adodb, ExcelXP, ComObj, funcoes_COnversao, DateUtils;

type
  TExcel_MstDetalhe = class
    NumLinha, ContLinha: integer;
    alturalinhacorrente, alturacabecalho, alturalinhaembranco: double;
    inicio, fim: integer;
    linhastr: string;
    adotable, adodetalhe: TadoDataSet;
    dbGrid, dbGridDetalhe: TDBGrid;
    ultimafolha: integer;
    function Letras(numerocol: integer): string;

    function MestreDetalheExportaExcel(titulorel, tperiodo: string;

      SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication;
      ListaTotal: TStrings; NoRepeteCabecalho: boolean): boolean;

    function MestreDetalheModeloPastas(titulorel, tperiodo: string;

      SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication;
      ListaCampo: TStrings; NoRepeteCabecalho: boolean): boolean;

    function EscrevaLinha(oworkSheet: _workSheet; vdbGrid: TDBGrid;
      nlinha: integer; mestre: boolean): boolean;

    function Cabecalho(oworkSheet: _workSheet; vdbGrid: TDBGrid;
      mestre: boolean): boolean;

    function FormateLinha(oworkSheet: _workSheet; vdbGrid: TDBGrid;
      iniciolinha, fimlinha: integer; mestre: boolean): boolean;

  public
    fatorfonte: double;
    empresa: string;
    constructor create(vdbGrid, vdbGridDetalhe: TDBGrid);

    procedure Destroy();

  end;

const
  Letras: array [1 .. 23] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X');

  formata_colunasNumericas = '#.##0,00_ ;-#.##0,00 ';

  Letras_alfa: array [1 .. 26] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G',
    'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V',
    'W', 'X', 'Y', 'Z');

implementation

{ TExcel_MstDetalhe }

constructor TExcel_MstDetalhe.create(vdbGrid, vdbGridDetalhe: TDBGrid);
begin
  adotable := vdbGrid.DataSource.DataSet as TadoDataSet;
  adodetalhe := vdbGridDetalhe.DataSource.DataSet as TadoDataSet;
  dbGrid := vdbGrid;
  dbGridDetalhe := vdbGridDetalhe;
end;

procedure TExcel_MstDetalhe.Destroy;
begin

end;

function TExcel_MstDetalhe.FormateLinha(oworkSheet: _workSheet;
  vdbGrid: TDBGrid; iniciolinha, fimlinha: integer; mestre: boolean): boolean;
var
  numcol, iniciocol: integer;
  lnStrInicio, lnStrFim: string;
  oDbGrid: TDBGrid;
  linhastr: string;
begin
  oDbGrid := vdbGrid;
  lnStrInicio := Inttostr(iniciolinha);
  lnStrFim := Inttostr(fimlinha);

  if mestre then
  begin
    iniciocol := 0 + 1;
  end
  else
    iniciocol := 1 + 1;

  with oworkSheet do
  begin
    fim := oDbGrid.Columns.Count - 1;
    inicio := 0;
    // altura da linha

    with Range[Letras(inicio + iniciocol) + lnStrInicio, Letras(fim + iniciocol)
      + lnStrFim] do
      RowHeight := alturalinhacorrente;

    // formatação de linhas e colunas
    for numcol := 0 to oDbGrid.Columns.Count - 1 do
    begin
      if oDbGrid.Columns.Items[numcol].Field.DataType in [ftfloat, ftBCD] then
      begin
        with Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim] do
          horizontalAlignment := xlRight;

        Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim].NumberFormat :=
          '#.##0,00_);(#.##0,00)';
      end
      else if oDbGrid.Columns.Items[numcol].Field.DataType
        in [ftDateTime, ftDate] then
      begin
        with Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim] do
          horizontalAlignment := xlCenter;

        Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim].NumberFormat := 'dd/mm/aaaa';
      end
      else
        with Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim] do
          horizontalAlignment := xlLeft;
      // tamnho das colunas do mestre não pode ser  menor que o do detalhe
      if (not mestre) then
      begin
        if (Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim].ColumnWidth <
          oDbGrid.Columns.Items[numcol].Width / 7.2) then
          Range[Letras(numcol + iniciocol) + lnStrInicio,
            Letras(numcol + iniciocol) + lnStrFim].ColumnWidth :=
            oDbGrid.Columns.Items[numcol].Width / 7.2;
      end
      else
      begin
        Range[Letras(numcol + iniciocol) + lnStrInicio,
          Letras(numcol + iniciocol) + lnStrFim].ColumnWidth :=
          oDbGrid.Columns.Items[numcol].Width / 7.2;
      end;

      with Range[Letras(numcol + iniciocol) + lnStrInicio,
        Letras(numcol + iniciocol) + lnStrFim].Font do
      begin
        Name := 'Arial';
        Size := 7;
      end;
    end;

  end;
end;

{
}

function TExcel_MstDetalhe.EscrevaLinha(oworkSheet: _workSheet;
  vdbGrid: TDBGrid; nlinha: integer; mestre: boolean): boolean;
var
  numcol, iniciocol, inicio, fim: integer;
  lnStrInicio, lnStrFim: string;
  oDbGrid: TDBGrid;
  linhastr: string;
begin
  oDbGrid := vdbGrid;

  if mestre then
  begin
    iniciocol := 0 + 1;
  end
  else
    iniciocol := 1 + 1;

  linhastr := Inttostr(nlinha);
  with oworkSheet do
  begin
    for numcol := 0 to oDbGrid.Columns.Count - 1 do
    begin

      if oDbGrid.Columns.Items[numcol].Field.DataType
        in [ftBCD, ftfloat, ftInteger] then
      begin

        { try
          variant := oDbGrid.Columns.Items[numcol].Field.Text
          finally

          end; }
        if Enumerico_Currency(oDbGrid.Columns.Items[numcol].Field.Text) then
          Range[Letras(numcol + iniciocol) + linhastr,
            Letras(numcol + iniciocol) + linhastr].Value2 :=
            oDbGrid.Columns.Items[numcol].Field.Value
        else
          Range[Letras(numcol + iniciocol) + linhastr,
            Letras(numcol + iniciocol) + linhastr].Value2 :=
            oDbGrid.Columns.Items[numcol].Field.Text;
        // VarArrayOf([oDbGrid.Columns.Items[numcol].Field.Value])
      end
      else
      begin
        if oDbGrid.Columns.Items[numcol].Field.DataType in [ftDate, ftDateTime]
        then
          Range[Letras(numcol + iniciocol) + linhastr,
            Letras(numcol + iniciocol) + linhastr].Value2 :=
            VarArrayOf([oDbGrid.Columns.Items[numcol].Field.Value])
        else

          Range[Letras(numcol + iniciocol) + linhastr,
            Letras(numcol + iniciocol) + linhastr].Value2 :=
            oDbGrid.Columns.Items[numcol].Field.Text;
      end;
      // VarArrayOf([oDbGrid.Columns.Items[numcol].Field.Text]);
    end;

    if not mestre then
    begin
      inicio := 0;
      fim := oDbGrid.Columns.Count - 1;
      with Range[Letras(inicio + iniciocol) + linhastr, Letras(fim + iniciocol)
        + linhastr] do
      begin
        With Borders[xlLeft] do
        begin
          LineStyle := xlDouble; // xlDouble;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
        end;
        With Borders[xlRight] do
        begin
          LineStyle := xlDouble; // xlDouble;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
        end;
      end;

    end
    else
    begin
      fim := oDbGrid.Columns.Count - 1;
      inicio := 0;
      numcol := 0;
      with oworkSheet do
      begin

        with Range[Letras(numcol + iniciocol) + linhastr,
          Letras(fim + iniciocol) + linhastr].Font do
        begin
          Name := 'Arial';
          Bold := true;
          Size := 8;
        end;

      end;
    end;
  end;
end;

function TExcel_MstDetalhe.Cabecalho(oworkSheet: _workSheet; vdbGrid: TDBGrid;
  mestre: boolean): boolean;
var
  numcol, iniciocol: integer;
  linhastr: string;
  oDbGrid: TDBGrid;

begin
  oDbGrid := vdbGrid;

  if mestre then
  begin
    iniciocol := 0 + 1;
  end
  else
    iniciocol := 1 + 1;

  with oworkSheet do
  begin
    linhastr := Inttostr(NumLinha);
    for numcol := 0 to oDbGrid.Columns.Count - 1 do
    begin
      if oDbGrid.Columns.Items[numcol].Field.DataType in [ftBCD, ftfloat] then
      begin
        with Range[Letras(numcol + iniciocol) + linhastr,
          Letras(numcol + iniciocol) + linhastr] do
          horizontalAlignment := xlRight;

      end
      else if oDbGrid.Columns.Items[numcol].Field.DataType in [ftInteger] then
      begin
        with Range[Letras(numcol + iniciocol) + linhastr,
          Letras(numcol + iniciocol) + linhastr] do
          horizontalAlignment := xlCenter;

      end
      else
        with Range[Letras(numcol + iniciocol) + linhastr,
          Letras(numcol + iniciocol) + linhastr] do
          horizontalAlignment := xlLeft;
      Range[Letras(numcol + iniciocol) + linhastr, Letras(numcol + iniciocol) +
        linhastr].Value2 := oDbGrid.Columns.Items[numcol].Title.Caption;

    end;

  end;
  // detalhe
  NumLinha := NumLinha + 1;
  fim := oDbGrid.Columns.Count - 1;
  inicio := 0;
  numcol := 0;
  with oworkSheet do
  begin

    with Range[Letras(numcol + iniciocol) + linhastr, Letras(fim + iniciocol) +
      linhastr].Font do
    begin
      Name := 'Arial';
      if mestre then
        Bold := true
      else
        Bold := false;
      Size := 8;
    end;

    with Range[Letras(inicio + iniciocol) + linhastr, Letras(fim + iniciocol) +
      linhastr] do
    begin
      With Borders[xlEdgeTop] do
      begin
        LineStyle := xlDouble; // xlDouble;
        Weight := xlThin;
        ColorIndex := xlAutomatic;
      end;
      With Borders[xlEdgeBottom] do
      begin
        LineStyle := xlDouble; // xlDouble;
        Weight := xlThin;
        ColorIndex := xlAutomatic;
      end;
    end;

  end;

end;

function TExcel_MstDetalhe.Letras(numerocol: integer): string;
var
  inteiro: integer;
  resto: integer;
begin
  if numerocol > 26 then
  begin
    inteiro := numerocol div 26;
    resto := numerocol mod 26;
    result := Letras_alfa[inteiro] + Letras_alfa[resto];
  end
  else
  begin
    result := Letras_alfa[numerocol];
  end;

end;

function TExcel_MstDetalhe.MestreDetalheExportaExcel(titulorel,
  tperiodo: string; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
  NoRepeteCabecalho: boolean): boolean;

var
  LCID: integer;
  BMark, BMarkDet: TBytes;
  tvalor: variant;
  largura, larguramst, larguradet: single;
  contsoma, numcol, i: integer;
  numerolinhas, numerolinhascabecalho, totalpaginas,
    totallinhasprevisto: integer;
  alturapage, largurapage, identado: single;
  incremento: integer;
  // empresa:string;
begin
  result := true;

  larguramst := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    larguramst := larguramst + dbGrid.Columns.Items[numcol].Width;
  end;

  identado := 60;
  larguradet := identado;
  for numcol := 0 to dbGridDetalhe.Columns.Count - 1 do
  begin
    larguradet := larguradet + dbGridDetalhe.Columns.Items[numcol].Width;
  end;

  if (larguramst > larguradet) then
    largura := larguramst
  else
    largura := larguradet;
  largura := largura * (0.0352777); // em cm

  try

    with SaveDialog1 do
    begin
      FileName := '';
      Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
      DefaultExt := 'XLS';
      Title := 'Exportação para o Excel';
      if Execute then
      begin
        LCID := GetUserDefaultLCID;
        with ExcelApplication1 do
        begin
          connect;
          try
            Visible[LCID] := false;
            Workbooks.Add(emptyparam, LCID);

            with ActiveWorkBook.Sheets[1] as _workSheet do
            begin
              alturacabecalho := 12;
              numerolinhascabecalho := 1;
              PageSetUp.PaperSize := xlPaperA4;
              // altura = 29.7 x 21       carta = altura = 27.94 cm
              PageSetUp.LeftMargin := CentimetersToPoints(1.3);
              // padrão é 1.3
              PageSetUp.RightMargin := CentimetersToPoints(1.3);
              // padrão é 1.3

              largurapage := CentimetersToPoints(21);
              numerolinhascabecalho := 1;
              PageSetUp.HeaderMargin := CentimetersToPoints(0.5);
              if (largura * fatorfonte) > 21 then
              begin
                // incremento := 33;
                PageSetUp.Orientation := xlLandscape;
                alturapage := CentimetersToPoints(21);
                numerolinhas := 55;
                PageSetUp.TopMargin := CentimetersToPoints(1); // padrão é 1.3
                PageSetUp.BottomMargin := CentimetersToPoints(1);
                // padrão é 1.3

                // alturapage := (alturapage - PageSetUp.RightMargin) -
                // PageSetUp.LeftMargin;
              end
              else
              begin
                alturapage := CentimetersToPoints(29.7);

                PageSetUp.Orientation := xlPortrait;
                PageSetUp.TopMargin := CentimetersToPoints(1.3);
                // padrão é 1.3
                PageSetUp.BottomMargin := CentimetersToPoints(1.3);
                // padrão é 1.3

                numerolinhas := 63;

              end;
              alturapage := (alturapage - PageSetUp.TopMargin) -
                PageSetUp.BottomMargin;

              alturapage := alturapage -
                (numerolinhascabecalho * alturacabecalho);
              // cabecalhos

              numerolinhas := Round(alturapage / 11);

              alturalinhacorrente := alturapage / (numerolinhas - 1);

              PageSetUp.PrintTitleRows := '$1:$1';

              PageSetUp.LeftHeader := '&"Arial"' + '&7' + empresa + CHR(10)
                + tperiodo;
              PageSetUp.CenterHeader := '&"Arial"' + '&7' + titulorel;
              PageSetUp.RightHeader := '&"Arial"' + '&7' + 'pg:&P';

              incremento := numerolinhas + numerolinhascabecalho;


              // formata as Colunas do mestre
              // linhastr := Inttostr(totallinhasprevisto);

              with adotable do
              begin
                first;
                ContLinha := incremento + 1;
                NumLinha := 1;
                while not Eof do
                begin
                  if ((NoRepeteCabecalho = false) and (ContLinha > incremento))
                    or ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                  begin
                    ContLinha := 0;
                    // if (NumLinha = 1) then
                    // begin
                    Cabecalho(ActiveWorkBook.Sheets[1] as _workSheet,
                      dbGrid, true);
                    Inc(ContLinha, 1);

                  end
                  else
                  begin
                    Cabecalho(ActiveWorkBook.Sheets[1] as _workSheet,
                      dbGrid, true);
                    Inc(ContLinha, 1);

                  end;
                  FormateLinha((ActiveWorkBook.Sheets[1] as _workSheet), dbGrid,
                    NumLinha, NumLinha + 1, true);
                  EscrevaLinha((ActiveWorkBook.Sheets[1] as _workSheet), dbGrid,
                    NumLinha, true);
                  Inc(ContLinha, 1);
                  Inc(NumLinha, 1);
                  if (adodetalhe.RecordCount > 0) then
                  begin
                    adodetalhe.first;
                    Cabecalho(ActiveWorkBook.Sheets[1] as _workSheet,
                      dbGridDetalhe, false);
                    // Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                    FormateLinha((ActiveWorkBook.Sheets[1] as _workSheet),
                      dbGridDetalhe, NumLinha,
                      (NumLinha + adodetalhe.RecordCount), false);

                    while not adodetalhe.Eof do
                    begin
                      EscrevaLinha((ActiveWorkBook.Sheets[1] as _workSheet),
                        dbGridDetalhe, NumLinha, false);
                      Inc(ContLinha, 1);
                      Inc(NumLinha, 1);
                      adodetalhe.Next;
                    end;
                  end;

                  Next;
                end;
                /// // Linha de Totais

              end;
            end;
            ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);

          finally
            Disconnect;
          end;
        end;
      end;
    end;
  finally
  end;

end;

function TExcel_MstDetalhe.MestreDetalheModeloPastas(titulorel,
  tperiodo: string; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaCampo: TStrings;
  NoRepeteCabecalho: boolean): boolean;
var
  LCID: integer;
  BMark, BMarkDet: TBytes;
  tvalor: variant;
  largura, larguramst, larguradet: single;
  contsoma, numcol, i: integer;
  numerolinhas, numerolinhascabecalho, totalpaginas,
    totallinhasprevisto: integer;
  alturapage, largurapage, identado: single;
  incremento: integer;
  // empresa:string;
  ind: integer;
  nomeplanilha: string;
  chave_contrato: boolean;
begin
  result := true;

  larguramst := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    larguramst := larguramst + dbGrid.Columns.Items[numcol].Width;
  end;

  identado := 60;
  larguradet := identado;
  for numcol := 0 to dbGridDetalhe.Columns.Count - 1 do
  begin
    larguradet := larguradet + dbGridDetalhe.Columns.Items[numcol].Width;
  end;

  if (larguramst > larguradet) then
    largura := larguramst
  else
    largura := larguradet;
  largura := largura * (0.0352777); // em cm

  try

    with SaveDialog1 do
    begin
      FileName := '';
      Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
      DefaultExt := 'XLS';
      Title := 'Exportação para o Excel';
      if Execute then
      begin
        LCID := GetUserDefaultLCID;
        with ExcelApplication1 do
        begin
          connect;
          try
            Visible[LCID] := false;
            Workbooks.Add(emptyparam, LCID);
            adotable.first;
            ind := 0;
            while not adotable.Eof do
            begin
              if Sheets.Get_Count < (ind + 1) then
                Sheets.Add(emptyparam, emptyparam, 1, emptyparam, LCID);
              adotable.Next;
              Inc(ind, 1);
            end;

            ind := 1;
            adotable.first;
            while not adotable.Eof do
            begin
              nomeplanilha := '';
              // campos que o nome da planilha
              if (ListaCampo.Count > 0) then
              begin
                for i := 0 to ListaCampo.Count - 1 do
                begin
                  if (adotable.FindField(ListaCampo[i]) <> nil) then
                  begin
                    if (adotable.FindField(ListaCampo[i]).DataType
                      in [ftDate, ftDateTime]) then
                    begin
                      nomeplanilha := nomeplanilha + ' ' +
                        FormatFloat('0000',
                        (Yearof(adotable.FindField(ListaCampo[i]).AsDateTime)))
                        + '-' + FormatFloat('00',
                        (Monthof(adotable.FindField(ListaCampo[i])
                        .AsDateTime)));
                    end
                    else
                      nomeplanilha := nomeplanilha + ' ' +
                        trim(adotable.FindField(ListaCampo[i]).AsString);

                  end;
                end;
              end
              else
                nomeplanilha := 'PLAN_PT' + Inttostr(ind);


              with ActiveWorkBook.Sheets[ind] as _workSheet do
              begin
                name := nomeplanilha;
                alturacabecalho := 12;
                numerolinhascabecalho := 1;
                PageSetUp.PaperSize := xlPaperA4;
                // altura = 29.7 x 21       carta = altura = 27.94 cm
                PageSetUp.LeftMargin := CentimetersToPoints(1.3);
                // padrão é 1.3
                PageSetUp.RightMargin := CentimetersToPoints(1.3);
                // padrão é 1.3

                largurapage := CentimetersToPoints(21);
                numerolinhascabecalho := 1;
                PageSetUp.HeaderMargin := CentimetersToPoints(0.5);
                if (largura * fatorfonte) > 21 then
                begin
                  PageSetUp.Orientation := xlLandscape;
                  alturapage := CentimetersToPoints(21);
                  numerolinhas := 55;
                  PageSetUp.TopMargin := CentimetersToPoints(1);
                  // padrão é 1.3
                  PageSetUp.BottomMargin := CentimetersToPoints(1);
                end
                else
                begin
                  alturapage := CentimetersToPoints(29.7);

                  PageSetUp.Orientation := xlPortrait;
                  PageSetUp.TopMargin := CentimetersToPoints(1.3);
                  // padrão é 1.3
                  PageSetUp.BottomMargin := CentimetersToPoints(1.3);
                  // padrão é 1.3

                  numerolinhas := 63;

                end;
                alturapage := (alturapage - PageSetUp.TopMargin) -
                  PageSetUp.BottomMargin;

                alturapage := alturapage -
                  (numerolinhascabecalho * alturacabecalho);
                // cabecalhos

                numerolinhas := Round(alturapage / 11);

                alturalinhacorrente := alturapage / (numerolinhas - 1);

                PageSetUp.PrintTitleRows := '$1:$1';

                PageSetUp.LeftHeader := '&"Arial"' + '&7' + empresa + CHR(10)
                  + tperiodo;
                PageSetUp.CenterHeader := '&"Arial"' + '&7' + titulorel;
                PageSetUp.RightHeader := '&"Arial"' + '&7' + 'pg:&P';

                incremento := numerolinhas + numerolinhascabecalho;


                // formata as Colunas do mestre
                // linhastr := Inttostr(totallinhasprevisto);

                with adotable do
                begin
                  ContLinha := incremento + 1;
                  NumLinha := 1;
                  // chave para controlar a saida quando for diversos em uma só planilha
                  chave_contrato := false;
                  while not chave_contrato do // eof;
                  begin
                    if ((NoRepeteCabecalho = false) and (ContLinha > incremento)
                      ) or ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                      ContLinha := 0;

                    Cabecalho(ActiveWorkBook.Sheets[ind] as _workSheet,
                      dbGrid, true);
                    Inc(ContLinha, 1);

                    FormateLinha((ActiveWorkBook.Sheets[ind] as _workSheet),
                      dbGrid, NumLinha, NumLinha + 1, true);
                    EscrevaLinha((ActiveWorkBook.Sheets[ind] as _workSheet),
                      dbGrid, NumLinha, true);
                    Inc(ContLinha, 1);
                    Inc(NumLinha, 1);
                    if (adodetalhe.RecordCount > 0) then
                    begin
                      adodetalhe.first;
                      Cabecalho(ActiveWorkBook.Sheets[ind] as _workSheet,
                        dbGridDetalhe, false);
                      // Inc(NumLinha, 1);
                      Inc(ContLinha, 1);
                      FormateLinha((ActiveWorkBook.Sheets[ind] as _workSheet),
                        dbGridDetalhe, NumLinha,
                        (NumLinha + adodetalhe.RecordCount), false);

                      while not adodetalhe.Eof do
                      begin
                        EscrevaLinha((ActiveWorkBook.Sheets[ind] as _workSheet),
                          dbGridDetalhe, NumLinha, false);
                        Inc(ContLinha, 1);
                        Inc(NumLinha, 1);
                        adodetalhe.Next;
                      end;
                    end;
                    adotable.Next;
                    if (adodetalhe.RecordCount > 0) or (adotable.Eof) then
                      chave_contrato := true
                    else
                    begin

                      chave_contrato := adotable.Eof;
                    end;
                  end;

                  /// // Linha de Totais
                end;

              end;
              Inc(ind);
            end;
            ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);

          finally
            Disconnect;
          end;
        end;
      end;
    end;
  finally
  end;

end;

end.
