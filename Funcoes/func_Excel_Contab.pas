unit func_Excel_Contab;

interface

uses Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Data.DB,
  // Vcl.Controls, Vcl.Forms, Vcl.ExtDlgs,  Vcl.OleServer,Vcl.Graphics,
  // Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Buttons, Vcl.ComCtrls, Vcl.Grids,
  Vcl.DBGrids, funcoes_uti,
  ComObj,
  Vcl.Dialogs, adodb, ExcelXP;

type
  TExcel_Diario = class
    adotable: TadoDataSet;
    dbGrid: TDBGrid;
    ExcelApplication1: TExcelApplication;
    NumLinha, ContLinha: integer;
    alturalinhacorrente, alturacabecalho, alturalinhaembranco: double;
    inicio, fim, numpag, numcol: integer;
    linhastr: string;

    ultimafolha: integer;
    empresa, titulorel, tperiodo: string;

    function Cabecalho(): Boolean;
    function DiarioExportaExcel(oempresa, otitulorel, otperiodo: string;
      oultimafolha: integer; SaveDialog1: TSaveDialog; ListaTotal: TStrings;
      NoRepeteCabecalho: Boolean = false): Boolean;
  public
    constructor create(oExcelApplication: TExcelApplication;
      oAdotable: TadoDataSet; oDbGrid: TDBGrid);

  end;

function BalanceteExportaExcel(empresa, titulorel, tperiodo: string;
  ultimafolha: integer; adotable: TadoDataSet; dbGrid: TDBGrid;
  SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication;
  ListaTotal: TStrings; NoRepeteCabecalho: Boolean = false): Boolean;

// function ArvoreExportaExcel(;SaveDialog1:TSaveDialog;ExcelApplication1:TExcelApplication):Boolean;
const
  Letras: array [1 .. 23] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X');
  // formata_colunasNumericas = '#.##0,00_);(#.##0,00)'; modelo numero personalizado ()
  formata_colunasNumericas = '#.##0,00_ ;-#.##0,00 ';

implementation

function BalanceteExportaExcel(empresa, titulorel, tperiodo: string;
  ultimafolha: integer; adotable: TadoDataSet; dbGrid: TDBGrid;
  SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication;
  ListaTotal: TStrings; NoRepeteCabecalho: Boolean = false): Boolean;
var
  NumLinha, numcol, ContLinha, incremento, inicio, fim, numpag, i: integer;
  linhastr: String;
  LCID: integer;
  BMark: TBytes;
  tvalor: variant;
  largura: single;
  contsoma: integer;
  // balancete: string;
  mudagrau: string;
  mudougrau: Boolean;
  alturapage: double;
  alturalinhacorrente, alturacabecalho: double;
  numerolinhas, numerolinhascabecalho: integer;
  visibilidadeExcel : boolean;
begin

  result := true;
  BMark := adotable.GetBookmark();

  largura := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    // else
    // largura := largura + (((dbGrid.Columns.Items[NumCol].Width/7.4) / 72) * 2.54);
    largura := largura + dbGrid.Columns.Items[numcol].Width;
  end;
  largura := largura * (0.035); // em cm

  adotable.DisableControls;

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
          try
            connect;
          except
            result := false;
          end;
          try

            Visible[LCID] := true;
            Workbooks.Add(emptyparam, LCID);

            with ActiveWorkBook.Sheets[1] as _workSheet do
            begin
              alturacabecalho := 14;
              numerolinhas := 60;
              numerolinhascabecalho := 3;
              PageSetUp.Orientation := xlPortrait;
              PageSetUp.PaperSize := xlPaperA4;
              // altura = 29.7 x 21       carta = altura = 27.94 cm
              PageSetUp.LeftMargin := CentimetersToPoints(1.8); // padrão é 1.3
              PageSetUp.RightMargin := CentimetersToPoints(0.8); // padrão é 1.3
              alturapage := CentimetersToPoints(29.7);
              alturapage := (alturapage - PageSetUp.TopMargin) -
                PageSetUp.BottomMargin;
              alturapage := alturapage -
                (numerolinhascabecalho * alturacabecalho); // cabecalhos
              alturalinhacorrente := alturapage / (numerolinhas - 1);
              PageSetUp.PrintTitleRows := '$1:$1';

              {
                1 polegada = 2,54cm
                margens top e bottom
                em cm = 2 cm
                carta = 27,94 -> - 4 = 23,94 área util vertical
                1 ponto = 0.035cm
                3 linhas de 14 pontos = 1,47 cm,
                restam 22,47 cm para 56 linhas, o que dá
                //0,40125cm por linha
                em pontos = 11,46428
                With ActiveSheet.PageSetup
                .LeftHeader = ""
                .CenterHeader = ""
                .RightHeader = ""
                .LeftFooter = ""
                .CenterFooter = ""
                .RightFooter = ""
                .LeftMargin = Application.InchesToPoints(0.511811024)
                .RightMargin = Application.InchesToPoints(0.511811024)
                .TopMargin = Application.InchesToPoints(0.787401575)
                .BottomMargin = Application.InchesToPoints(0.787401575)
                .HeaderMargin = Application.InchesToPoints(0.31496062)
                .FooterMargin = Application.InchesToPoints(0.31496062)
                .PrintHeadings = False
                .PrintGridlines = False
                .PrintComments = xlPrintNoComments
                .CenterHorizontally = False
                .CenterVertically = False
                .Orientation = xlPortrait
                .Draft = False
                .PaperSize = xlPaperLetter
                .FirstPageNumber = xlAutomatic
                .Order = xlDownThenOver
                .BlackAndWhite = False
                .Zoom = 100
                .PrintErrors = xlPrintErrorsDisplayed
                .OddAndEvenPagesHeaderFooter = False
                .DifferentFirstPageHeaderFooter = False
                .ScaleWithDocHeaderFooter = True
                .AlignMarginsHeaderFooter = True
                .EvenPage.LeftHeader.Text = ""
                .EvenPage.CenterHeader.Text = ""
                .EvenPage.RightHeader.Text = ""
                .EvenPage.LeftFooter.Text = ""
                .EvenPage.CenterFooter.Text = ""
                .EvenPage.RightFooter.Text = ""
                .FirstPage.LeftHeader.Text = ""
                .FirstPage.CenterHeader.Text = ""
                .FirstPage.RightHeader.Text = ""
                .FirstPage.LeftFooter.Text = ""
                .FirstPage.CenterFooter.Text = ""
                .FirstPage.RightFooter.Text = ""
                End With

              }

              incremento := numerolinhas + numerolinhascabecalho;

              numpag := ultimafolha;

              // formata todas as colunas...
              linhastr := Inttostr(60000);
              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftfloat, ftBCD] then
                begin
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlRight;

                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := formata_colunasNumericas;
                  // '#.##0,00_);(#.##0,00)';
                end
                else if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftDateTime, ftDate] then
                begin
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlCenter;

                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := 'dd/mm/aaaa';
                end
                else
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlLeft;

                Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                  .ColumnWidth := dbGrid.Columns.Items[numcol].Width / 8.2;

                with Range[Letras[numcol + 1] + '1',
                  Letras[numcol + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
                  Size := 7;
                  // dbGrid.Columns.Items[NumCol].Font.Size;
                end;
                { Range[Letras[NumCol + 1] + '1', Letras[NumCol + 1] + LinhaStr]
                  .ColumnWidth := dbGrid.Columns.Items[NumCol].Width / 7.2;

                  with Range[Letras[NumCol + 1] + '1',
                  Letras[NumCol + 1] + LinhaStr].Font do
                  begin
                  Name := 'Arial';
                  Size := 6dbGrid.Columns.Items[NumCol].Font.Size;
                  end; }
              end;
            end;

            with adotable do
            begin
              first;
              mudagrau := copy(adotable.FieldByName('NUMCONTA').asString, 1, 1);
              mudougrau := true;
              ContLinha := incremento + 1;
              NumLinha := 1;
              while not Eof do
              begin

                if ((NoRepeteCabecalho = false) and (ContLinha > incremento)) or
                  ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                begin
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;

                  if (mudougrau = false) then
                  begin
                    linhastr := Inttostr(NumLinha - 1);
                    with Range[Letras[inicio + 1] + linhastr,
                      Letras[fim + 1] + linhastr] do
                    begin

                      With Borders[xlEdgeBottom] do
                      begin
                        LineStyle := xlContinuous; // xlDouble;
                        Weight := xlThin;
                        ColorIndex := xlAutomatic;
                      end;
                    end;

                  end;
                  mudougrau := false;

                  ContLinha := 0;
                  Inc(numpag, 1);

                  if (NumLinha = 1) then
                  begin
                    // incremento := incremento + 1;
                    linhastr := Inttostr(NumLinha);
                    with Range[Letras[inicio + 1] + linhastr,
                      Letras[fim + 1] + linhastr] do
                      RowHeight := alturacabecalho;

                    linhastr := Inttostr(NumLinha);
                    Range[Letras[1] + linhastr, Letras[1] + linhastr].Value2
                      := empresa;

                    Range[Letras[2] + linhastr, Letras[2] + linhastr].Value2 :=
                      titulorel;

                    with Range[Letras[2] + linhastr, Letras[3] + linhastr] do
                    begin
                      horizontalAlignment := xlLeft;
                      MergeCells := true;
                      { With Borders[xlEdgeTop] do
                        begin
                        LineStyle := xlNone; // xlDouble;
                        end; }

                    end;
                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                  end
                  else
                  begin
                    Inc(ContLinha, 1);
                    // if (incremento = (numerolinhas + numerolinhascabecalho)) then
                    // INC(incremento,1);
                  end;

                  // if (tperiodo <> '') then
                  // begin
                  linhastr := Inttostr(NumLinha);
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                    RowHeight := alturacabecalho;

                  Range[Letras[1] + linhastr, Letras[1] + linhastr].Value2
                    := tperiodo;

                  Range[Letras[dbGrid.Columns.Count] + linhastr,
                    Letras[dbGrid.Columns.Count] + linhastr].Value2 :=
                    'folha N.:' + Inttostr(numpag);

                  Inc(NumLinha, 1);
                  Inc(ContLinha, 1);
                  // end;

                  linhastr := Inttostr(NumLinha);
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    if dbGrid.Columns.Items[numcol].Field.DataType
                      in [ftBCD, ftfloat] then
                    begin
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        horizontalAlignment := xlRight;

                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].NumberFormat := '@';

                    end
                    else if dbGrid.Columns.Items[numcol].Field.DataType
                      in [ftInteger] then
                    begin
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        horizontalAlignment := xlCenter;
                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].NumberFormat := '@';

                    end
                    else
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        horizontalAlignment := xlLeft;
                    Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr].Value2 :=
                      dbGrid.Columns.Items[numcol].Title.Caption;

                    if (numcol <> (dbGrid.Columns.Count - 1)) then

                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                      begin
                        With Borders[xlEdgeRight] do
                        begin
                          LineStyle := xlContinuous;
                          Weight := xlThin;
                          ColorIndex := xlAutomatic;
                        end;
                      end;
                  end;
                  // fim := dbGrid.Columns.Count - 1;
                  // inicio := 0;
                  numcol := 0;

                  // fonte cabeçalho....
                  with Range[Letras[numcol + 1] + linhastr,
                    Letras[fim + 1] + linhastr].Font do
                  begin
                    Name := 'Arial';
                    // Bold := true;
                    Size := 8;
                  end;
                  // altura da linha???
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                    RowHeight := alturacabecalho;
                  // moldura cabecalho
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                  begin
                    With Borders[xlEdgeTop] do
                    begin
                      LineStyle := xlContinuous; // xlDouble;
                      Weight := xlThin;
                      ColorIndex := xlAutomatic;
                    end;
                    With Borders[xlEdgeBottom] do
                    begin
                      LineStyle := xlContinuous; // xlDouble;
                      Weight := xlThin;
                      ColorIndex := xlAutomatic;
                    end;
                  end;

                  Inc(NumLinha, 1);
                  Inc(ContLinha, 1);
                  continue;
                end

                else
                begin
                  /// /Linha da escrita
                  linhastr := Inttostr(NumLinha);

                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;
                  // altura da linha
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                    RowHeight := alturalinhacorrente;

                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    if (numcol <> (dbGrid.Columns.Count - 1)) then
                    begin
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        With Borders[xlEdgeRight] do
                        begin
                          LineStyle := xlContinuous;
                          Weight := xlThin;
                          ColorIndex := xlAutomatic;
                        end;
                    end;
                    if dbGrid.Columns.Items[numcol].Field.DataType
                      in [ftBCD, ftfloat, ftDate, ftInteger] then
                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].Value2 :=
                        VarArrayOf([dbGrid.Columns.Items[numcol].Field.Value])
                    else
                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].Value2 :=
                        VarArrayOf([dbGrid.Columns.Items[numcol].Field.Text]);
                  end;
                end;
                Inc(ContLinha, 1);
                Inc(NumLinha, 1);
                Next;

                if (mudagrau <> copy(adotable.FieldByName('NUMCONTA').asString,
                  1, 1)) then
                begin
                  mudagrau := copy(adotable.FieldByName('NUMCONTA')
                    .asString, 1, 1);
                  mudougrau := true;
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;
                  linhastr := Inttostr(NumLinha - 1);
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                  begin

                    With Borders[xlEdgeBottom] do
                    begin
                      LineStyle := xlContinuous; // xlDouble;
                      Weight := xlThin;
                      ColorIndex := xlAutomatic;
                    end;
                  end;
                  while ContLinha < (incremento + 1) do
                  begin
                    linhastr := Inttostr(NumLinha - 1);
                    with Range[Letras[inicio + 1] + linhastr,
                      Letras[fim + 1] + linhastr] do
                    begin
                      RowHeight := alturalinhacorrente;
                    end;
                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                  end;
                end;

              end;
              // após ultima linha do relatorio
              if ContLinha < incremento then
              begin
                fim := dbGrid.Columns.Count - 1;
                inicio := 0;
                linhastr := Inttostr(NumLinha - 1);
                with Range[Letras[inicio + 1] + linhastr,
                  Letras[fim + 1] + linhastr] do
                begin

                  With Borders[xlEdgeBottom] do
                  begin
                    LineStyle := xlContinuous; // xlDouble;
                    Weight := xlThin;
                    ColorIndex := xlAutomatic;
                  end;
                end;
              end;

              // fim da linha de totais

              first;

            end;
            ActiveWorkBook.SaveAs(FileName, OleVAriant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
             ActiveWorkBook.Close(EmptyParam,FileName,EmptyPAram,LCID);
            Visible[LCID] := false;
          finally
            Disconnect;
          end;
        end;
      end;
    end;
  finally
    adotable.GotoBookMark(BMark);
    adotable.EnableControls;

  end;

end;

constructor TExcel_Diario.create(oExcelApplication: TExcelApplication;
  oAdotable: TadoDataSet; oDbGrid: TDBGrid);
begin
  ExcelApplication1 := oExcelApplication;
  adotable := oAdotable;
  dbGrid := oDbGrid;
end;
{ TExcel_Diario }

function TExcel_Diario.Cabecalho: Boolean;
var
  numcol: integer;
  linhacab1,linhacab2,folha:string;
begin
  with ExcelApplication1 do
    with ActiveWorkBook.Sheets[1] as _workSheet do
    begin
      fim := dbGrid.Columns.Count - 1;
      inicio := 0;

      ContLinha := 0;
      Inc(numpag, 1);

      linhacab1 := StringofChar(' ', 10 + 21) + titulorel;

      folha := 'FOLHA N.' + Complete(Inttostr(numpag), 8);
      // linha cab 2
      tperiodo := uppercase(formatDateTime('mmmm', adotable.FieldByName('Data')
        .AsDateTime)) + ' DE ' + formatDateTime('yyyy',
        adotable.FieldByName('Data').AsDateTime);
      // StringofChar(' ', 10) +
      linhacab2 := 'FIRMA: ' + empresa;

      /// CABECA 1
      linhastr := Inttostr(NumLinha);
      with Range[Letras[inicio + 1] + linhastr, Letras[fim + 1] + linhastr] do
        RowHeight := alturacabecalho;

      with Range[Letras[inicio + 1] + linhastr,
        Letras[fim + 1] + linhastr].Font do
      begin
        Name := 'Arial';
        Size := 8;
      end;

      Range[Letras[2] + linhastr, Letras[2] + linhastr].Value2 := linhacab1;

      with Range[Letras[inicio + 1] + linhastr, Letras[fim] + linhastr] do
      begin
        horizontalAlignment := xlCenter;
        MergeCells := true;
        Font.Name := 'Arial';
        Font.Size := 8;
      end;
      // num folha
      with Range[Letras[fim + 1] + linhastr, Letras[fim + 1] + linhastr] do
      begin
        Value2 := folha;
        horizontalAlignment := xlRight;
      end;

      Inc(NumLinha, 1);
      Inc(ContLinha, 1);
      // caabecalho 2
      linhastr := Inttostr(NumLinha);

      with Range[Letras[inicio + 1] + linhastr, Letras[fim + 1] + linhastr] do
        RowHeight := alturacabecalho;

      with Range[Letras[inicio + 1] + linhastr,
        Letras[fim + 1] + linhastr].Font do
      begin
        Name := 'Arial';
        Size := 8;
      end;

      Range[Letras[2] + linhastr, Letras[2] + linhastr].Value2 := linhacab2;

      with Range[Letras[2] + linhastr, Letras[fim] + linhastr] do
      begin
        horizontalAlignment := xlLeft;
        MergeCells := true;
        Font.Name := 'Arial';
        Font.Size := 8;
      end;

      with Range[Letras[fim + 1] + linhastr, Letras[fim + 1] + linhastr] do
      begin
        Value2 := tperiodo;
        horizontalAlignment := xlRight;
      end;
      // uma linha em branco
      Inc(NumLinha, 1);
      Inc(ContLinha, 1);
      linhastr := Inttostr(NumLinha);
      with Range[Letras[inicio + 1] + linhastr, Letras[fim + 1] + linhastr] do
        RowHeight := alturalinhaembranco;
      // moldura cabecalho

      Inc(NumLinha, 1);
      Inc(ContLinha, 1);
      // end;
      // Cabecalho mesmo
      linhastr := Inttostr(NumLinha);
      for numcol := 0 to dbGrid.Columns.Count - 1 do
      begin
        if dbGrid.Columns.Items[numcol].Field.DataType in [ftBCD, ftfloat] then
        begin
          with Range[Letras[numcol + 1] + linhastr,
            Letras[numcol + 1] + linhastr] do
            horizontalAlignment := xlRight;

          Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] + linhastr]
            .NumberFormat := '@';

        end
        else if dbGrid.Columns.Items[numcol].Field.DataType in [ftInteger] then
        begin
          with Range[Letras[numcol + 1] + linhastr,
            Letras[numcol + 1] + linhastr] do
            horizontalAlignment := xlCenter;
          Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] + linhastr]
            .NumberFormat := '@';

        end
        else
        begin
          if (numcol = 4) or (numcol = 0) then
            // coluna HISTORICO e data
            with Range[Letras[numcol + 1] + linhastr,
              Letras[numcol + 1] + linhastr] do
              horizontalAlignment := xlCenter
          else
            with Range[Letras[numcol + 1] + linhastr,
              Letras[numcol + 1] + linhastr] do
              horizontalAlignment := xlLeft;

        end;

        Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] + linhastr]
          .Value2 := dbGrid.Columns.Items[numcol].Title.Caption;

      end;
      numcol := 0;

      // fonte cabeçalho....
      with Range[Letras[inicio + 1] + linhastr,
        Letras[fim + 1] + linhastr].Font do
      begin
        Name := 'Arial';
        Size := 7;
      end;
      // altura da linha???
      with Range[Letras[inicio + 1] + linhastr, Letras[fim + 1] + linhastr] do
        RowHeight := alturalinhacorrente;
      // moldura cabecalho

      Inc(NumLinha, 1);
      Inc(ContLinha, 1);
    end;

end;

function TExcel_Diario.DiarioExportaExcel(oempresa, otitulorel,
  otperiodo: string; oultimafolha: integer; SaveDialog1: TSaveDialog;
  ListaTotal: TStrings; NoRepeteCabecalho: Boolean): Boolean;

var
  incremento, i,numcol: integer;
  linhastr: String;
  LCID: integer;
  BMark: TBytes;
  tvalor: variant;
  largura: single;
  contsoma: integer;
  // balancete: string;
  alturapage: double;

  numerolinhas, numerolinhascabecalho: integer;
  linhacab1, linhacab2, folha, linhatotal, debito, credito: string;
  tamcolunas: integer;
  diadebito, diacredito: double;
  datacompara: Tdate;
  oE:OleVariant;
  visibilidadeExcel : boolean;
begin
  result := true;
 { try
  oE := GetActiveOleObject('Excel.Application');
  oE.Quit;
  //oE.Workbooks.Quit;
  ShowMessage('Feche a conexão Excel e tente outra vez');
  exit;

  except
                    //  oE := CreateOleObject('Excel.Application');
  end;
  }

  empresa := oempresa;
  ultimafolha := oultimafolha;
  tperiodo := otperiodo;
  titulorel := otitulorel;


  BMark := adotable.GetBookmark();

  largura := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    // else
    // largura := largura + (((dbGrid.Columns.Items[NumCol].Width/7.4) / 72) * 2.54);
    largura := largura + dbGrid.Columns.Items[numcol].Width;
  end;
  largura := largura * (0.035); // em cm

  adotable.DisableControls;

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
          try
            connect;
          except
            result := false;
          end;
          try
            visibilidadeExcel := Visible[LCID];
          //  if Visible[LCID] = false then
            //   Visible[LCID] := true;

            Workbooks.Add(emptyparam, LCID);

            with ActiveWorkBook.Sheets[1] as _workSheet do
            begin
              alturalinhaembranco := 9;
              alturacabecalho := 18;
              numerolinhas := 59 + 7; // considerei o cabecalho como linha
              numerolinhascabecalho := 2;
              PageSetUp.Orientation := xlPortrait;
              PageSetUp.PaperSize := xlPaperA4;
              // altura = 29.7 x 21       carta = altura = 27.94 cm
              PageSetUp.LeftMargin := CentimetersToPoints(1.8); // padrão é 1.3
              PageSetUp.RightMargin := CentimetersToPoints(0.8); // padrão é 1.3
              PageSetUp.TopMargin := CentimetersToPoints(1); // padrão é 2
              PageSetUp.BottomMargin := CentimetersToPoints(1); // padrão  2

              alturapage := CentimetersToPoints(29.7);
              alturapage := (alturapage - PageSetUp.TopMargin) -
                PageSetUp.BottomMargin;
              alturapage := alturapage -
                (numerolinhascabecalho * alturacabecalho) -
                (1 * alturalinhaembranco); // cabecalhos
              alturalinhacorrente := alturapage / (numerolinhas - 1);

              // PageSetUp.PrintTitleRows := '$1:$1';

              incremento := numerolinhas + numerolinhascabecalho;

              numpag := ultimafolha;

              // formata todas as colunas...
              linhastr := Inttostr(60000);
              tamcolunas := 0;
              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftfloat, ftBCD] then
                begin
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlRight;

                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := formata_colunasNumericas;
                end
                else if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftDateTime, ftDate] then
                begin
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlCenter;

                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := 'dd/mm/aaaa';
                end
                else
                  with Range[Letras[numcol + 1] + '1',
                    Letras[numcol + 1] + linhastr] do
                    horizontalAlignment := xlLeft;

                Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                  .ColumnWidth := dbGrid.Columns.Items[numcol].Width / 8.2;

                tamcolunas := tamcolunas + Range[Letras[numcol + 1] + '1',
                  Letras[numcol + 1] + linhastr].ColumnWidth;

                with Range[Letras[numcol + 1] + '1',
                  Letras[numcol + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
                  Size := 7;
                end;
              end;
            end;

            with adotable do
            begin
              first;
              datacompara := adotable.FieldByName('DATA').AsDateTime;
              diadebito := 0;
              diacredito := 0;
              ContLinha := incremento + 1;
              NumLinha := 1;
              while not Eof do
              begin

                if ((NoRepeteCabecalho = false) and (ContLinha > incremento)) or
                  ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                begin
                  Cabecalho();
                  { fim := dbGrid.Columns.Count - 1;
                    inicio := 0;

                    ContLinha := 0;
                    Inc(numpag, 1);

                    linhacab1 := StringofChar(' ', 10 + 21) + titulorel;

                    folha := 'FOLHA N.' + Complete(Inttostr(numpag), 8);
                    // linha cab 2
                    tperiodo :=
                    uppercase(formatDateTime('mmmm',
                    adotable.FieldByName('Data').AsDateTime)) + ' DE ' +
                    formatDateTime('yyyy', adotable.FieldByName('Data')
                    .AsDateTime);
                    // StringofChar(' ', 10) +
                    linhacab2 := 'FIRMA: ' + empresa;

                    /// CABECA 1
                    LinhaStr := Inttostr(NumLinha);
                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    RowHeight := alturacabecalho;

                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr].Font do
                    begin
                    Name := 'Arial';
                    Size := 8;
                    end;

                    Range[Letras[2] + LinhaStr, Letras[2] + LinhaStr].Value2 :=
                    linhacab1;

                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim] + LinhaStr] do
                    begin
                    horizontalAlignment := xlCenter;
                    MergeCells := true;
                    Font.Name := 'Arial';
                    Font.Size := 8;
                    end;
                    // num folha
                    with Range[Letras[fim + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    begin
                    Value2 := folha;
                    horizontalAlignment := xlRight;
                    end;

                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                    // caabecalho 2
                    LinhaStr := Inttostr(NumLinha);

                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    RowHeight := alturacabecalho;

                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr].Font do
                    begin
                    Name := 'Arial';
                    Size := 8;
                    end;

                    Range[Letras[2] + LinhaStr, Letras[2] + LinhaStr].Value2 :=
                    linhacab2;

                    with Range[Letras[2] + LinhaStr, Letras[fim] + LinhaStr] do
                    begin
                    horizontalAlignment := xlLeft;
                    MergeCells := true;
                    Font.Name := 'Arial';
                    Font.Size := 8;
                    end;

                    with Range[Letras[fim + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    begin
                    Value2 := tperiodo;
                    horizontalAlignment := xlRight;
                    end;
                    // uma linha em branco
                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                    LinhaStr := Inttostr(NumLinha);
                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    RowHeight := alturalinhaembranco;
                    // moldura cabecalho

                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                    // end;
                    // Cabecalho mesmo
                    LinhaStr := Inttostr(NumLinha);
                    for NumCol := 0 to dbGrid.Columns.Count - 1 do
                    begin
                    if dbGrid.Columns.Items[NumCol].Field.DataType
                    in [ftBCD, ftfloat] then
                    begin
                    with Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr] do
                    horizontalAlignment := xlRight;

                    Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr].NumberFormat := '@';

                    end
                    else if dbGrid.Columns.Items[NumCol].Field.DataType
                    in [ftInteger] then
                    begin
                    with Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr] do
                    horizontalAlignment := xlCenter;
                    Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr].NumberFormat := '@';

                    end
                    else
                    begin
                    if (NumCol = 4) or (NumCol = 0) then
                    // coluna HISTORICO e data
                    with Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr] do
                    horizontalAlignment := xlCenter
                    else
                    with Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr] do
                    horizontalAlignment := xlLeft;

                    end;

                    Range[Letras[NumCol + 1] + LinhaStr,
                    Letras[NumCol + 1] + LinhaStr].Value2 :=
                    dbGrid.Columns.Items[NumCol].Title.Caption;

                    end;
                    NumCol := 0;

                    // fonte cabeçalho....
                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr].Font do
                    begin
                    Name := 'Arial';
                    Size := 7;
                    end;
                    // altura da linha???
                    with Range[Letras[inicio + 1] + LinhaStr,
                    Letras[fim + 1] + LinhaStr] do
                    RowHeight := alturalinhacorrente;
                    // moldura cabecalho

                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1); }
                  continue;
                end

                else
                begin
                  /// /Linha da escrita
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;

                  if (datacompara <> adotable.FieldByName('DATA').AsDateTime)
                  then
                  begin
                    datacompara := adotable.FieldByName('DATA').AsDateTime;
                    linhastr := Inttostr(NumLinha);
                    debito := 'DEBITO:' +
                      Complete(floattostrf(diadebito, ffNumber, 16, 2), 20);
                    credito := 'CREDITO:' +
                      Complete(floattostrf(diacredito, ffNumber, 16, 2), 20);
                    linhatotal := ' TOTAIS DO DIA' + StringofChar(' ', 40) +
                      debito + StringofChar(' ', 30) + credito;
                    diadebito := 0;
                    diacredito := 0;
                    with Range[Letras[inicio + 1] + linhastr,
                      Letras[fim + 1] + linhastr] do
                      RowHeight := alturalinhacorrente;
                    Range[Letras[2] + linhastr, Letras[2] + linhastr].Value2 :=
                      linhatotal;
                    with Range[Letras[2] + linhastr,
                      Letras[fim + 1] + linhastr] do
                    begin
                      horizontalAlignment := xlLeft;
                      MergeCells := true;
                    end;
                    Inc(ContLinha, 1);
                    Inc(NumLinha, 1);
                    continue;
                  end;

                  linhastr := Inttostr(NumLinha);

                  // altura da linha
                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
                    RowHeight := alturalinhacorrente;

                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    { if (NumCol <> (dbGrid.Columns.Count - 1)) then
                      begin
                      with Range[Letras[NumCol + 1] + LinhaStr,
                      Letras[NumCol + 1] + LinhaStr] do
                      With Borders[xlEdgeRight] do
                      begin
                      LineStyle := xlContinuous;
                      Weight := xlThin;
                      ColorIndex := xlAutomatic;
                      end;
                      end; }
                    if dbGrid.Columns.Items[numcol].Field.DataType
                      in [ftBCD, ftfloat, ftDate, ftInteger] then
                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].Value2 :=
                        VarArrayOf([dbGrid.Columns.Items[numcol].Field.Value])
                    else
                      Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr].Value2 :=
                        VarArrayOf([dbGrid.Columns.Items[numcol].Field.Text]);
                  end;
                end;
                Inc(ContLinha, 1);
                Inc(NumLinha, 1);
                if adotable.FieldByName('DEBITONUM').asString <> '' then
                  diadebito := diadebito + adotable.FieldByName
                    ('VALOR').AsFloat;
                if adotable.FieldByName('CREDITONUM').asString <> '' then
                  diacredito := diacredito - adotable.FieldByName
                    ('VALOR').AsFloat;

                Next;

              end;
              // após ultima registro
              if ((diacredito <> 0) or (diadebito <> 0)) then
              begin
                if ((NoRepeteCabecalho = false) and (ContLinha > incremento)) or
                  ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                begin
                  Cabecalho();
                end;

                datacompara := adotable.FieldByName('DATA').AsDateTime;
                linhastr := Inttostr(NumLinha);
                debito := 'DEBITO:' + Complete(floattostrf(diadebito, ffNumber,
                  16, 2), 20);
                credito := 'CREDITO:' +
                  Complete(floattostrf(diacredito, ffNumber, 16, 2), 20);
                linhatotal := ' TOTAIS DO DIA' + StringofChar(' ', 40) + debito
                  + StringofChar(' ', 30) + credito;
                diadebito := 0;
                diacredito := 0;
                with Range[Letras[inicio + 1] + linhastr,
                  Letras[fim + 1] + linhastr] do
                  RowHeight := alturalinhacorrente;
                Range[Letras[2] + linhastr, Letras[2] + linhastr].Value2 :=
                  linhatotal;
                with Range[Letras[2] + linhastr, Letras[fim + 1] + linhastr] do
                begin
                  horizontalAlignment := xlLeft;
                  MergeCells := true;
                end;
              end;

              // após ultima linha do relatorio
              { if ContLinha < incremento then
                begin
                fim := dbGrid.Columns.Count - 1;
                inicio := 0;
                LinhaStr := Inttostr(NumLinha - 1);
                with Range[Letras[inicio + 1] + LinhaStr,
                Letras[fim + 1] + LinhaStr] do
                begin

                With Borders[xlEdgeBottom] do
                begin
                LineStyle := xlContinuous; // xlDouble;
                Weight := xlThin;
                ColorIndex := xlAutomatic;
                end;
                end;
                end; }

              // fim da linha de totais

              first;

            end;
             if visibilidadeExcel = false then
                Visible[LCID] := true;

            ActiveWorkBook.SaveAs(FileName, OleVAriant(xlNormal), '', '', false,false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            ActiveWorkBook.Close(EmptyParam,FileName,EmptyPAram,LCID);
            Visible[LCID] :=  visibilidadeExcel;
            //Visible[LCID] := false;
         //   Quit;
          finally
            Disconnect;
          end;
        end;
      end;
    end;
  finally
    adotable.GotoBookMark(BMark);
    adotable.EnableControls;

  end;

end;

end.

{ Application.ProcessMessages;
  screen.Cursor := crHourGlass;
  try
  MSExcel := CreateOleObject('Excel.Application');
  MSExcel.Application.DisplayAlerts := False;
  try
  ExcelBook := MSExcel.WorkBooks.Open(sdPlanilha.FileName);
  ...

  MSExcel.Application.DisplayAlerts := False;
  MSExcel.Visible := True;
  except
  On E : Exception do
  begin
  MessageDlg('Erro gerando planilha: ' + #13#10 + E.Message, mtError, [mbok],0);
  MSExcel.Application.Quit;
  MSExcel := null;
  end;
  end;
  finally
  pnlAguarde.Visible := False;
  Screen.Cursor := crDefault;
  end;
}
{
  uses ComObj; ..

  procdure startExcel;
  var
  oE:Variant;
  begin
  try
  oE := GetActiveOleObject('Excel.Application');
  except
  oE := CreateOleObject('Excel.Application');
  end;
  oE.Workbooks.Open(filename, false, false);
  oE.Visible := True;
  end;
}
{
  //Largura das colunas
  Sheet.Range['A1'].ColumnWidth    := 1;
  Sheet.Range['B1:D1'].ColumnWidth := 21.71;
  Sheet.Range['E1'].ColumnWidth    := 1;

  (*----------------------------------------------------------------------------*)

  //altura das células
  Sheet.Range['A1'].RowHeight  := 9;
  Sheet.Range['A2'].RowHeight  := 23.25;
  Sheet.Range['A3'].RowHeight  := 7.5;
  Sheet.Range['A4'].RowHeight  := 20.25;
  Sheet.Range['A5'].RowHeight  := 12;
  Sheet.Range['A6'].RowHeight  := 20.25;
  Sheet.Range['A7'].RowHeight  := 18;
  Sheet.Range['A8'].RowHeight  := 18;
  Sheet.Range['A9'].RowHeight  := 18;
  Sheet.Range['A10'].RowHeight := 9;

  (*----------------------------------------------------------------------------*)

  //Mesclando Células
  Sheet.Range['B2:D2'].MergeCells := true;
  Sheet.Range['B4:D4'].MergeCells := true;
  Sheet.Range['B6:D6'].MergeCells := true;

  (*----------------------------------------------------------------------------*)

}

{ uses Windows, Messages, SysUtils, Classes, Graphics, Controls,
  ExcelXP, funcoes_conversao, funcoes_server;

  type

  TExcel_Contabilidade = class
  ExcelApplication1: TexcelApplication;

  public
  indset: integer; // indice que indica a planilha (setor)
  linhas: integer;
  LocalLinha: integer;
  incremento: integer;
  InicioPagina: integer;
  fatorincremento: integer;
  ColInicio: integer;
  ColFim: integer;
  NumPagina: integer;
  NomeRelatorio: string;
  SubTitulo: string;
  numconta: string;
  function Cabecalho(): integer;
  function Formate(): integer;
  function FormateLinhaCorrente(): integer;
  function LinhaProdutividade(tprod: string;
  tquant, tarea, tquant_ant, tarea_ant: double): string;
  function LinhaProduto(tprod: string; tarea: double): string;
  function LinhaParceria(tempresa, tparceiro: double): string;
  function LinhaProducao(tproducao, tarea: double): string;
  public
  constructor create(oExcelApplication: TexcelApplication);

  function Mudança_Pagina(): Boolean;
  function IncLocalLinha(): Boolean;
  function LinhaStr(): string;
  function PinteLinha(): Boolean;
  end;

  const
  Letras: array [1 .. 20] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
  'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T');

  implementation

  function TExcel_Contabilidade.PinteLinha(): Boolean;
  var
  // linhastr: string;
  inicio: integer;
  fim: integer;
  begin
  // linhastr := inttostr(linhas);
  inicio := 1;
  fim := 10;

  with ExcelApplication1 do
  begin
  with ActiveWorkBook.Sheets[indset] as _workSheet do
  if ((linhas mod 2) = 0) then
  with Range[Letras[1] + LinhaStr(), Letras[fim] + LinhaStr()].Interior do
  begin
  ColorIndex := 15;
  Pattern := xlSolid;
  end;
  end;
  result := true;
  end;

  function TExcel_Contabilidade.Cabecalho(): integer;
  var
  NumCol, inicio, fim, i: integer;
  linha_pg: string;
  // linhastr: string;
  begin
  result := 0;

  inicio := ColInicio;
  fim := ColFim;
  // a partir da segunda pagina colocar subtitulo de continuação
  if (linhas > 10) then
  begin
  Inc(NumPagina, 1);
  linha_pg := (linhas).Tostring();
  with ExcelApplication1 do
  begin
  with ActiveWorkBook.Sheets[indset] as _workSheet do
  begin

  with Range[Letras[ColInicio] + linha_pg,
  Letras[ColFim] + linha_pg].Font do
  begin
  Name := 'Arial';
  Size := 6;
  Italic := true;
  end;
  For NumCol := inicio to (fim - 1) do
  with Range[Letras[NumCol] + linha_pg, Letras[NumCol] + linha_pg] do
  With Borders[xlRight] do
  begin
  LineStyle := xlDot; // xlDouble;
  // Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  NumCol := 1;
  Range[Letras[NumCol] + linha_pg, Letras[NumCol] + linha_pg].Value2 :=
  SubTitulo;
  NumCol := ColFim;
  Range[Letras[NumCol] + linha_pg, Letras[NumCol] + linha_pg].Value2 :=
  'pagina:' + Inttostr(NumPagina);
  end;
  end;
  end;

  with ExcelApplication1 do
  begin
  with ActiveWorkBook.Sheets[indset] as _workSheet do
  begin
  Inc(linhas);
  // linhastr := inttostr(linhas);
  if ((linhas mod 2) = 0) then
  with Range[Letras[inicio] + LinhaStr(), Letras[fim] + LinhaStr()
  ].Interior do
  begin
  ColorIndex := 15;
  Pattern := xlSolid;
  end;

  if (numconta <> '') then
  begin
  NumCol := 1;
  with Range[Letras[NumCol] + LinhaStr(),
  Letras[NumCol] + LinhaStr()].Font do
  begin
  Name := 'Arial';
  Bold := true;
  Size := 8;
  end;

  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2
  := trim(setor) + '   ' + '  (Valores em R$)';
  end;

  NumCol := 2;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  ' ENTRADAS  ';

  NumCol := 4;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  '  FOLHAS   ';
  NumCol := 6;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  '   INSUMOS ';
  NumCol := 7;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  'DIVERSOS';
  NumCol := 8;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  'MAQ.EQUIP. ';
  NumCol := 9;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  '    RATEIOS';

  NumCol := 10;
  Range[Letras[NumCol] + LinhaStr(), Letras[NumCol] + LinhaStr()].Value2 :=
  '      SALDO';

  NumCol := 2;
  with Range[Letras[NumCol] + LinhaStr(),
  Letras[fim + 1] + LinhaStr()].Font do
  begin
  Name := 'Arial';
  Bold := true;
  Size := 7;
  end;

  with Range[Letras[NumCol] + LinhaStr(), Letras[NumCol + fim - 1] +
  LinhaStr()] do
  horizontalAlignment := xlRight;
  with Range[Letras[inicio] + LinhaStr(), Letras[fim] + LinhaStr()] do
  begin
  With Borders[xlEdgeBottom] do
  begin
  LineStyle := xlDash; // xlDouble;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  end;

  Inc(linhas);


  // Inc(linhas);
  // LinhaStr() := inttostr(linhas);
  PinteLinha();

  end;
  end;
  result := linhas;
  end;

  constructor TExcel_Contabilidade.create(oExcelApplication
  : TexcelApplication);
  begin
  ExcelApplication1 := oExcelApplication;
  InicioPagina := 0;
  LocalLinha := 0;
  end;

  function TExcel_Contabilidade.Formate(): integer;
  var
  NumCol: integer;
  LinhaStr, LinhaStr2: string;
  inccol: integer;
  begin
  result := 0;
  LinhaStr := Inttostr(InicioPagina);
  LinhaStr2 := Inttostr(InicioPagina + LocalLinha);
  inccol := ColFim + 1;
  with ExcelApplication1 do
  begin
  with ActiveWorkBook.Sheets[indset] as _workSheet do
  begin
  NumCol := ColInicio;
  // primeira coluna
  For NumCol := 1 to (inccol - 1) do
  with Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr2] do
  begin
  Borders[xlDiagonalDown].LineStyle := xlNone;
  Borders[xlDiagonalUp].LineStyle := xlNone;
  With Borders[xlEdgeRight] do
  begin
  LineStyle := xlContinuous;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeBottom] do
  begin
  LineStyle := xlContinuous; // xlDouble;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeTop] do
  begin
  LineStyle := xlContinuous; // xlDouble;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeLeft] do
  begin
  LineStyle := xlContinuous;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  end;
  end;
  end;
  end;

  function TExcel_Contabilidade.FormateLinhaCorrente: integer;
  begin
  with ExcelApplication1 do
  begin
  with ActiveWorkBook.Sheets[indset] as _workSheet do
  begin

  with Range[Letras[ColInicio] + LinhaStr(),
  Letras[ColFim] + LinhaStr()] do
  begin
  With Borders[xlEdgeRight] do
  begin
  LineStyle := xlContinuous;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeBottom] do
  begin
  LineStyle := xlDouble;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeTop] do
  begin
  LineStyle := xlDouble;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  With Borders[xlEdgeLeft] do
  begin
  LineStyle := xlContinuous;
  Weight := xlThin;
  ColorIndex := xlAutomatic;
  end;
  end;
  end;
  end;

  end;

  function TExcel_Contabilidade.IncLocalLinha: Boolean;
  begin
  Inc(linhas);
  Inc(LocalLinha);
  Mudança_Pagina();
  PinteLinha();

  end;

  function TExcel_Contabilidade.LinhaProdutividade(tprod: string;
  tquant, tarea, tquant_ant, tarea_ant: double): string;
  var
  tprodutividade, antprodutividade: double;
  tunid: string;
  begin
  result := '';
  tprodutividade := 0;
  antprodutividade := 0;
  if (tarea <> 0) and (tquant <> 0) then
  begin
  if tprod = '  1' then
  tprodutividade := TransfUnid(tquant, true) / tarea
  else
  tprodutividade := tquant / tarea;
  end;
  if (tarea_ant <> 0) and (tquant_ant <> 0) and (tarea_ant = tarea) then
  begin
  if tprod = '  1' then
  antprodutividade := TransfUnid(tquant_ant, true) / tarea_ant
  else
  antprodutividade := tquant_ant / tarea_ant;
  end;

  if (tprodutividade = 0) and (antprodutividade = 0) then
  exit;
  if tprod <> '  1' then
  tunid := trim(ProdutoUnid(tprod))
  else
  tunid := '@';

  result := '[' + tunid + '/Ha]  Safra '; // tunid+'/Ha';

  if antprodutividade <> 0 then
  result := result + '  Ant.:' +
  trim(floattostrf(antprodutividade, ffnumber, 9, 2));

  if tprodutividade <> 0 then
  result := result + '  Atual:' +
  trim(floattostrf(tprodutividade, ffnumber, 9, 2));

  end;

  function TExcel_Contabilidade.LinhaProduto(tprod: string;
  tarea: double): string;
  var
  tunid: string;
  begin
  result := '';
  result := trim(ProdutoDesc(tprod));
  if tprod <> '  1' then
  tunid := trim(ProdutoUnid(tprod))
  else
  tunid := '@';

  result := result + '( ' + tunid + ' )';

  end;

  function TExcel_Contabilidade.LinhaStr: string;
  begin
  result := Inttostr(linhas);
  end;

  function TExcel_Contabilidade.Mudança_Pagina: Boolean;
  begin
  if LocalLinha >= incremento then
  begin
  incremento := fatorincremento + 1; // 38;
  Formate();
  LocalLinha := 0;
  InicioPagina := linhas + 1;
  Cabecalho();
  end;
  end;

  function TExcel_Contabilidade.LinhaProducao(tproducao,
  tarea: double): string;
  var
  tunid: string;
  begin
  result := '';

  result := 'Produção:' + trim(floattostrf(tproducao, ffnumber, 9, 2));

  if (tarea <> 0) then
  begin
  result := result + '  Area:' +
  trim(floattostrf(tarea, ffnumber, 7, 3)) + 'Ha';
  end;

  end;

  function TExcel_Contabilidade.LinhaParceria(tempresa,
  tparceiro: double): string;
  var
  tunid: string;
  begin
  result := '';
  if tparceiro <> 0 then
  begin
  result := result + '  Empresa:' +
  trim(floattostrf(tempresa, ffnumber, 8, 2));
  result := result + '  Parceria:' +
  trim(floattostrf(tparceiro, ffnumber, 8, 2));
  end;
  end;

}
