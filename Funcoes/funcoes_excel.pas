unit funcoes_excel;

interface

uses Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Data.DB,
  // Vcl.Controls, Vcl.Forms, Vcl.ExtDlgs,  Vcl.OleServer,Vcl.Graphics,
  // Vcl.StdCtrls, Vcl.ExtCtrls, Vcl.Buttons, Vcl.ComCtrls, Vcl.Grids,
  Vcl.DBGrids,

  Vcl.Dialogs, adodb, ExcelXP, ComObj;

type
  TExcel_Generico = class
    { adotable: TadoDataSet;
      dbGrid: TDBGrid;
      DataSource: TDataSource;
      ExcelApplication1: TExcelApplication;
      // OleVariant : TOlevariant;
    }
    NumLinha, ContLinha: integer;
    alturalinhacorrente, alturacabecalho, alturalinhaembranco: double;
    inicio, fim: integer;
    linhastr: string;

    ultimafolha: integer;
    function Letras(numerocol: integer): string;
    function Cabecalho(): boolean;
    function SuperGenericoExportaExcel(titulorel, tperiodo: string;
      adotable: TadoDataSet; dbGrid: TDBGrid; SaveDialog1: TSaveDialog;
      ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
      NoRepeteCabecalho: boolean = false): boolean;

  public
    fatorfonte: double;
    empresa: string;
    constructor create();

    procedure Destroy();

  end;


  // function ArvoreExportaExcel(;SaveDialog1:TSaveDialog;ExcelApplication1:TExcelApplication):Boolean;

function GenericoExportaExcel(adotable: TadoDataSet; dbGrid: TDBGrid;
  SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication): boolean;

function NovoGenericoExportaExcel(titulorel, tperiodo: string;
  adotable: TadoDataSet; dbGrid: TDBGrid; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
  NoRepeteCabecalho: boolean = false): boolean;

function FecheExcel(): boolean;

// function ArvoreExportaExcel(;SaveDialog1:TSaveDialog;ExcelApplication1:TExcelApplication):Boolean;
const
  Letras: array [1 .. 23] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X');

  formata_colunasNumericas = '#.##0,00_ ;-#.##0,00 ';

  Letras_alfa: array [1 .. 26] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G',
    'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V',
    'W', 'X', 'Y', 'Z');

  {
    type
    TobjValor = class(TObject)
    valor: variant;
    end; }

implementation

function FecheExcel(): boolean;
var
  oE: OleVariant;
begin
  result := true;
  try
    try
      oE := GetActiveOleObject('Excel.Application');
      oE.Quit;
      // oE.Workbooks.Quit;
      // ShowMessage('Feche a conexão Excel e tente outra vez');
      // exit;

    except
      result := false;
      // oE := CreateOleObject('Excel.Application');
    end;

  finally

  end;
end;

function GenericoExportaExcel(adotable: TadoDataSet; dbGrid: TDBGrid;
  SaveDialog1: TSaveDialog; ExcelApplication1: TExcelApplication): boolean;
var
  NumLinha, numcol, ContLinha, inicio, fim, incremento: integer;
  linhastr: String;
  LCID: integer;
  BMark: TBytes;
begin
  result := true;
  BMark := adotable.GetBookmark();
  adotable.DisableControls;
  // adoTable.First;
  try
    incremento := 65;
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
            //Visible[LCID] := true;
            Workbooks.Add(emptyparam, LCID);

            with adotable do
            begin
              first;

              ContLinha := incremento + 1;
              NumLinha := 1;
              while not(Eof) do
              begin
                if ContLinha > incremento then
                begin // cabeçalho
                  linhastr := Inttostr(NumLinha);
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr].Value2 :=
                      VarArrayOf([dbGrid.Columns.Items[numcol].Title.Caption]);
                  end;

                  ContLinha := 2;
                  Inc(NumLinha, 1);
                  continue;
                end
                else
                begin
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    linhastr := Inttostr(NumLinha);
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
                // Inc(ContLinha, 1);
                Inc(NumLinha, 1);
                Next;
              end;
              first;
              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftInteger, ftfloat, ftBCD] then
                begin
                  // Range[Letras[numcol+1]+'1',Letras[numcol+1]+LinhaStr].ColumnWidth := DbGrid.Columns.Items[numcol].Field.DataSize;
                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := '#.##0,00_);(#.##0,00)';
                  // '#.##0_);(#.##0)';TNumericField(DbGrid.Columns.Items[numcol].Field).DisplayFormat;     //'#.##0_);(#.##0)';        end
                end
                else if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftDateTime, ftDate] then
                begin
                  Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                    .NumberFormat := 'dd/mm/aaaa';
                end;
                // else
                Range[Letras[numcol + 1] + '1', Letras[numcol + 1] + linhastr]
                  .ColumnWidth := dbGrid.Columns.Items[numcol].Width / 6;

                with Range[Letras[numcol + 1] + '1',
                  Letras[numcol + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
                  // FontStyle := 'Itálico';
                  // Bold := true;
                  Size := dbGrid.Columns.Items[numcol].Font.Size;
                end;

              end;
            end;
            ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            Quit;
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

function NovoGenericoExportaExcel(titulorel, tperiodo: string;
  adotable: TadoDataSet; dbGrid: TDBGrid; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
  NoRepeteCabecalho: boolean = false): boolean;
var
  NumLinha, numcol, ContLinha, incremento, inicio, fim, numpag, i: integer;
  linhastr: String;
  LCID: integer;
  BMark: TBytes;
  tvalor: variant;
  largura: single;
  contsoma: integer;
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
  {
    Similar to this question which asks about points instead of centimeters.
    There are 72 points per inch and there are 2.54 centimeters per inc
  }
  {
    You can specify a row height of 0 (zero) to 409.
    This value represents the height measurement in points
    (1 point equals approximately 1/72 inch or 0.035 cm).
    The default row height is 12.75 points (approximately 1/6 inch or 0.4 cm).
    If a row has a height of 0 (zero), the row is hidden.

  }

  // CentimetersToPoints()
  // PointstoInches(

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
          connect;
          try
            Visible[LCID] := true;
            Workbooks.Add(emptyparam, LCID);

            with ActiveWorkBook.Sheets[1] as _workSheet do
            begin
              // if (rgRelatorio.ItemIndex <> 0) then
              // PageSetUp.Orientation := xlPortrait;
              // else
              if largura > 21 then
              begin
                incremento := 33;
                PageSetUp.Orientation := xlLandscape;
              end
              else
              begin
                PageSetUp.Orientation := xlPortrait;
                incremento := 49;
              end;
              if (titulorel <> '') or (tperiodo <> '') then
                DEC(incremento, 1); // := 32
              numpag := 0;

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
                    .NumberFormat := '#.##0,00_);(#.##0,00)';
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
                  .ColumnWidth := dbGrid.Columns.Items[numcol].Width / 7.2;

                with Range[Letras[numcol + 1] + '1',
                  Letras[numcol + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
                  Size := dbGrid.Columns.Items[numcol].Font.Size;
                end;
              end;
            end;

            with adotable do
            begin
              first;
              ContLinha := incremento + 1;
              NumLinha := 1;
              while not Eof do
              begin

                if ((NoRepeteCabecalho = false) and (ContLinha > incremento)) or
                  ((NoRepeteCabecalho = true) and (NumLinha = 1)) then
                begin
                  ContLinha := 0;
                  Inc(numpag, 1);

                  if (titulorel <> '') or (tperiodo <> '') then
                  begin
                    linhastr := Inttostr(NumLinha);
                    Range[Letras[1] + linhastr, Letras[1] + linhastr].Value2 :=
                      titulorel;

                    linhastr := Inttostr(NumLinha);
                    Range[Letras[4] + linhastr, Letras[4] + linhastr].Value2
                      := tperiodo;

                    Range[Letras[dbGrid.Columns.Count] + linhastr,
                      Letras[dbGrid.Columns.Count] + linhastr].Value2 :=
                      'Pg:' + Inttostr(numpag);

                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                  end;

                  linhastr := Inttostr(NumLinha);
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    // VarArrayOf([dbGrid.Columns.Items[NumCol].Title.Caption]);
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

                  end;
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;
                  numcol := 0;

                  with Range[Letras[numcol + 1] + linhastr,
                    Letras[fim + 1] + linhastr].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                  end;

                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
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
                  Inc(NumLinha, 1);
                  Inc(ContLinha, 1);
                  continue;
                end

                else
                begin
                  linhastr := Inttostr(NumLinha);
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin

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
              end;
              /// // Linha de Totais
              if (ListaTotal <> nil) and (ListaTotal.Count > 0) then
              begin // se for a ultima linha
                if ContLinha > incremento then
                begin
                  ContLinha := 0;
                  Inc(numpag, 1);
                  if (titulorel <> '') or (tperiodo <> '') then
                  begin
                    linhastr := Inttostr(NumLinha);
                    Range[Letras[1] + linhastr, Letras[1] + linhastr].Value2 :=
                      titulorel;

                    linhastr := Inttostr(NumLinha);
                    Range[Letras[4] + linhastr, Letras[4] + linhastr].Value2
                      := tperiodo;

                    Range[Letras[dbGrid.Columns.Count] + linhastr,
                      Letras[dbGrid.Columns.Count] + linhastr].Value2 :=
                      'Pg:' + Inttostr(numpag);
                    Inc(NumLinha, 1);
                    Inc(ContLinha, 1);
                  end;

                  linhastr := Inttostr(NumLinha);
                  for numcol := 0 to dbGrid.Columns.Count - 1 do
                  begin
                    Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr].Value2 :=
                      VarArrayOf([dbGrid.Columns.Items[numcol].Title.Caption]);
                    if dbGrid.Columns.Items[numcol].Field.DataType
                      in [ftBCD, ftInteger, ftfloat] then
                    begin
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        horizontalAlignment := xlRight;

                    end
                    else
                      with Range[Letras[numcol + 1] + linhastr,
                        Letras[numcol + 1] + linhastr] do
                        horizontalAlignment := xlLeft;

                  end;
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;
                  numcol := 0;

                  with Range[Letras[numcol + 1] + linhastr,
                    Letras[fim + 1] + linhastr].Font do
                  begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                  end;

                  with Range[Letras[inicio + 1] + linhastr,
                    Letras[fim + 1] + linhastr] do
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
                  Inc(NumLinha, 1);
                  Inc(ContLinha, 1);
                end;
                /// / linha de total
                linhastr := Inttostr(NumLinha);

                Range[Letras[1] + linhastr, Letras[1] + linhastr].Value2 :=
                  VarArrayOf(['TOTAIS']);
                for i := 0 to ListaTotal.Count - 1 do
                begin
                  try
                    numcol := Strtoint(ListaTotal[i]);
                    Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr].FormulaR1C1 :=
                      '=SUM(R[-1]C:R[' + Inttostr((1 - NumLinha)) + ']C)';
                    with Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr] do
                      horizontalAlignment := xlRight;

                  except
                    continue;
                  end;

                end;
                fim := dbGrid.Columns.Count - 1;
                inicio := 0;
                numcol := 0;

                with Range[Letras[numcol + 1] + linhastr,
                  Letras[fim + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
                  Bold := true;
                  Size := 8;
                end;

                with Range[Letras[inicio + 1] + linhastr,
                  Letras[fim + 1] + linhastr] do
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
              // fim da linha de totais

              first;
              { for NumCol := 0 to dbGrid.Columns.Count - 1 do
                begin
                if dbGrid.Columns.Items[NumCol].Field.DataType
                in [ftfloat, ftBCD] then
                begin
                with Range[Letras[NumCol + 1] + '1',
                Letras[NumCol + 1] + LinhaStr] do
                horizontalAlignment := xlRight;

                Range[Letras[NumCol + 1] + '1', Letras[NumCol + 1] + LinhaStr]
                .NumberFormat := '#.##0,00_);(#.##0,00)';
                end
                else if dbGrid.Columns.Items[NumCol].Field.DataType
                in [ftDateTime, ftDate] then
                begin
                with Range[Letras[NumCol + 1] + '1',
                Letras[NumCol + 1] + LinhaStr] do
                horizontalAlignment := xlCenter;

                Range[Letras[NumCol + 1] + '1', Letras[NumCol + 1] + LinhaStr]
                .NumberFormat := 'dd/mm/aaaa';
                end
                else
                with Range[Letras[NumCol + 1] + '1',
                Letras[NumCol + 1] + LinhaStr] do
                horizontalAlignment := xlLeft;

                Range[Letras[NumCol + 1] + '1', Letras[NumCol + 1] + LinhaStr]
                .ColumnWidth := dbGrid.Columns.Items[NumCol].Width / 7.2;

                with Range[Letras[NumCol + 1] + '1',
                Letras[NumCol + 1] + LinhaStr].Font do
                begin
                Name := 'Arial';
                Size := dbGrid.Columns.Items[NumCol].Font.Size;
                end;
                end; }
            end;
            ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            Quit;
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

{ function SuperGenericoExportaExcel(titulorel, tperiodo: string;
  adotable: TadoDataSet; dbGrid: TDBGrid; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;NoRepeteCabecalho:Boolean = false): Boolean;

  end;
  ?





  { TExcel_Generico }

function TExcel_Generico.Cabecalho: boolean;
begin

end;

constructor TExcel_Generico.create();
begin
  empresa := 'M.LIBANIO AGRICOLA S.A.';
  fatorfonte := 1;
end;

procedure TExcel_Generico.Destroy;
begin

end;

function TExcel_Generico.Letras(numerocol: integer): string;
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

function TExcel_Generico.SuperGenericoExportaExcel(titulorel, tperiodo: string;
  adotable: TadoDataSet; dbGrid: TDBGrid; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
  NoRepeteCabecalho: boolean): boolean;

var
  // NumLinha,  ContLinha, incremento, inicio, fim, numpag, i: integer;
  // linhastr: String;
  LCID: integer;
  BMark: TBytes;
  tvalor: variant;
  largura: single;
  contsoma, numcol, i: integer;
  numerolinhas, numerolinhascabecalho, totalpaginas,
    totallinhasprevisto: integer;
  alturapage, largurapage: single;
  incremento: integer;
  // empresa:string;
begin
  result := true;

  BMark := adotable.GetBookmark();

  largura := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    largura := largura + dbGrid.Columns.Items[numcol].Width;
  end;
  largura := largura * (0.0352777); // em cm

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
          connect;
          try
          try
           
            Visible[LCID] := false;
            Workbooks.Add(emptyparam, LCID);

            with ActiveWorkBook.Sheets[1] as _workSheet do
            begin
              alturacabecalho := 12;
              numerolinhascabecalho := 1;
              PageSetUp.PaperSize := xlPaperA4;
              // altura = 29.7 x 21       carta = altura = 27.94 cm
              PageSetUp.LeftMargin := CentimetersToPoints(1.3); // padrão é 1.3
              PageSetUp.RightMargin := CentimetersToPoints(1.3); // padrão é 1.3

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
                PageSetUp.TopMargin := CentimetersToPoints(1.3); // padrão é 1.3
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

              // total paginas
              totalpaginas := (adotable.RecordCount div numerolinhas) + 3;
              totallinhasprevisto := totalpaginas * (incremento);

              // numpag := ultimafolha;

              // formata todas as colunas...
              linhastr := Inttostr(totallinhasprevisto);

              fim := dbGrid.Columns.Count - 1;
              inicio := 0;
              // altura da linha
              with Range[Letras(inicio + 1) + '1',
                Letras(fim + 1) + linhastr] do
                RowHeight := alturalinhacorrente;

              // formatação de linhas e colunas
              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftfloat, ftBCD] then
                begin
                  with Range[Letras(numcol + 1) + '1',
                    Letras(numcol + 1) + linhastr] do
                    horizontalAlignment := xlRight;

                  Range[Letras(numcol + 1) + '1', Letras(numcol + 1) + linhastr]
                    .NumberFormat := '#.##0,00_);(#.##0,00)';
                end
                else if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftDateTime, ftDate] then
                begin
                  with Range[Letras(numcol + 1) + '1',
                    Letras(numcol + 1) + linhastr] do
                    horizontalAlignment := xlCenter;

                  Range[Letras(numcol + 1) + '1', Letras(numcol + 1) + linhastr]
                    .NumberFormat := 'dd/mm/aaaa';
                end
                else
                  with Range[Letras(numcol + 1) + '1',
                    Letras(numcol + 1) + linhastr] do
                    horizontalAlignment := xlLeft;

                Range[Letras(numcol + 1) + '1', Letras(numcol + 1) + linhastr]
                  .ColumnWidth := dbGrid.Columns.Items[numcol].Width / 7.2;

                with Range[Letras(numcol + 1) + '1',
                  Letras(numcol + 1) + linhastr].Font do
                begin
                  Name := 'Arial';
                  Size := 7; // dbGrid.Columns.Items[numcol].Font.Size;
                end;
              end;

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
                    if (NumLinha = 1) then
                    begin
                      linhastr := Inttostr(NumLinha);
                      for numcol := 0 to dbGrid.Columns.Count - 1 do
                      begin
                        if dbGrid.Columns.Items[numcol].Field.DataType
                          in [ftBCD, ftfloat] then
                        begin
                          with Range[Letras(numcol + 1) + linhastr,
                            Letras(numcol + 1) + linhastr] do
                            horizontalAlignment := xlRight;

                          Range[Letras(numcol + 1) + linhastr,
                            Letras(numcol + 1) + linhastr].NumberFormat := '@';

                        end
                        else if dbGrid.Columns.Items[numcol].Field.DataType
                          in [ftInteger] then
                        begin
                          with Range[Letras(numcol + 1) + linhastr,
                            Letras(numcol + 1) + linhastr] do
                            horizontalAlignment := xlCenter;
                          Range[Letras(numcol + 1) + linhastr,
                            Letras(numcol + 1) + linhastr].NumberFormat := '@';

                        end
                        else
                          with Range[Letras(numcol + 1) + linhastr,
                            Letras(numcol + 1) + linhastr] do
                            horizontalAlignment := xlLeft;
                        Range[Letras(numcol + 1) + linhastr,
                          Letras(numcol + 1) + linhastr].Value2 :=
                          dbGrid.Columns.Items[numcol].Title.Caption;

                      end;
                      fim := dbGrid.Columns.Count - 1;
                      inicio := 0;
                      numcol := 0;

                      with Range[Letras(numcol + 1) + linhastr,
                        Letras(fim + 1) + linhastr].Font do
                      begin
                        Name := 'Arial';
                        Bold := true;
                        Size := 8;
                      end;

                      with Range[Letras(inicio + 1) + linhastr,
                        Letras(fim + 1) + linhastr] do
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
                      Inc(NumLinha, 1);
                      Inc(ContLinha, 1);
                    end
                    else
                      Inc(ContLinha, 1);
                    continue;
                  end

                  else
                  begin
                    linhastr := Inttostr(NumLinha);
                    for numcol := 0 to dbGrid.Columns.Count - 1 do
                    begin

                      if dbGrid.Columns.Items[numcol].Field.DataType
                        in [ftBCD, ftfloat, ftDate, ftInteger] then
                        Range[Letras(numcol + 1) + linhastr,
                          Letras(numcol + 1) + linhastr].Value2 :=
                          VarArrayOf([dbGrid.Columns.Items[numcol].Field.Value])
                      else
                        Range[Letras(numcol + 1) + linhastr,
                          Letras(numcol + 1) + linhastr].Value2 :=
                          VarArrayOf([dbGrid.Columns.Items[numcol].Field.Text]);
                    end;
                  end;
                  Inc(ContLinha, 1);
                  Inc(NumLinha, 1);
                  Next;
                end;
                /// // Linha de Totais
                if (ListaTotal <> nil) and (ListaTotal.Count > 0) then
                begin // se for a ultima linha
                  /// / linha de total
                  linhastr := Inttostr(NumLinha);

                  Range[Letras(1) + linhastr, Letras(1) + linhastr].Value2 :=
                    VarArrayOf(['TOTAIS']);
                  for i := 0 to ListaTotal.Count - 1 do
                  begin
                    try
                      numcol := Strtoint(ListaTotal[i]);
                      Range[Letras(numcol + 1) + linhastr,
                        Letras(numcol + 1) + linhastr].FormulaR1C1 :=
                        '=SUM(R[-1]C:R[' + Inttostr((1 - NumLinha)) + ']C)';
                      with Range[Letras(numcol + 1) + linhastr,
                        Letras(numcol + 1) + linhastr] do
                        horizontalAlignment := xlRight;

                    except
                      continue;
                    end;

                  end;
                  { fim := dbGrid.Columns.Count - 1;
                    inicio := 0;
                    numcol := 0;

                    with Range[Letras(numcol + 1) + linhastr,
                    Letras(fim + 1) + linhastr].Font do
                    begin
                    Name := 'Arial';
                    Bold := true;
                    Size := 8;
                    end;

                    with Range[Letras(inicio + 1) + linhastr,
                    Letras(fim + 1) + linhastr] do
                    begin
                    With Borders[xlEdgeTop] do
                    begin
                    LineStyle := xlDouble; // xlDouble;
                    Weight := xlThin;
                    ColorIndex := xlAutomatic;
                    end;
                    With Borders[xlEdgeBottom] do
                    begin
                    LineStyle := xlDouble;
                    // xlDouble;
                    Weight := xlThin;
                    ColorIndex := xlAutomatic;
                    end;
                  }
                end;
                // fim da linha de totais

                if totallinhasprevisto > NumLinha then
                begin
                  linhastr := Inttostr(NumLinha);
                  fim := dbGrid.Columns.Count - 1;
                  inicio := 0;
                  // altura da linha
                  with Range[Letras(inicio + 1) + linhastr,
                    Letras(fim + 1) + Inttostr(totallinhasprevisto)] do
                  begin
                    EntireRow.Delete(emptyparam);
                  end;
                end;

                first;
              end;
            end;
            ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
              false, xlNochange, xlUserResolution, false, emptyparam,
              emptyparam, emptyparam, LCID);
            ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);
            // Quit;

            // ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
            // false, xlNochange, xlUserResolution, false, emptyparam, emptyparam,
            // emptyparam, LCID);
            { ExcelApplication1.ActiveWorkBook.SaveAs(FileName,
              OleVariant(xlNormal), '', '', false, false, xlExclusive,
              xlLocalSessionChanges, false, emptyparam, emptyparam,
              emptyparam, LCID);
            }

            // Application.DisplayAlerts[1] := true;
            // ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);

          
          
          except
            //Disconnect;
            result := false;
          end;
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

{ function TExcel_Generico.MestreDetalheExportaExcel(titulorel, tperiodo: string;
  adotable,adodetalhe: TadoDataSet; dbGrid,dbGridDetalhe: TDBGrid; SaveDialog1: TSaveDialog;
  ExcelApplication1: TExcelApplication; ListaTotal: TStrings;
  NoRepeteCabecalho: boolean): boolean;


  end;
}


end.
