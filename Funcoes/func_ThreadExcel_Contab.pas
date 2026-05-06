unit func_ThreadExcel_Contab;

interface

uses Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Data.DB,
  Vcl.DBGrids, funcoes_uti,
  ComObj, Forms,
  Vcl.Dialogs, adodb, ExcelXP, OleCtrls, ComCtrls, ActiveX, DateUtils,
  eventos_SetGet_text;

type

  TExcel_Diario = class;
  TExcel_Balancete = class;

  {


    protected
    procedure Execute; override;
    procedure HandleException; virtual;

  }

  TExportExcel = class(TThread)
  private
    FException: Exception;
    oRelDiario: TExcel_Diario;
    oRelBalancete: TExcel_Balancete;
    FNome_Empresa: string;
    Fperiodo: string;
    Fultimafolha: integer;
    Ftitulo: string;
    FFileName: string;
    Fno_repete_cabecalho: boolean;
    procedure SetsNome_Empresa(const Value: String);
    procedure SetsPeriodo(const Value: String);
    procedure SetsTitulo(const Value: String);
    procedure SetsFileName(const Value: String);

    procedure SetiUltimaFolha(const Value: integer);
    procedure SetbRepeteCabecalho(const Value: boolean);
    procedure DoHandleException;
  public
    // OleVariant : oleVariant;
    procedure Execute; override;

    procedure HandleException; virtual;
    procedure CreateTExcel_Diario(oAdotable: TadoDataSet; oDbGrid: TDBGrid);
    procedure CreateTExcel_Balancete(oAdotable: TadoDataSet; oDbGrid: TDBGrid;
      tipobalanco: integer);
    property Nome_Empresa: String read FNome_Empresa write SetsNome_Empresa;
    property tperiodo: String read Fperiodo write SetsPeriodo;
    property titulo: String read Ftitulo write SetsTitulo;
    property ultimafolha: integer read Fultimafolha write SetiUltimaFolha;
    property no_repete_Cabecalho: boolean read Fno_repete_cabecalho
      write SetbRepeteCabecalho;
    property FileName: String read FFileName write SetsFileName;
    // procedure MostraProgress;
    procedure OnTerminate(Sender: TObject);

  end;

  TExcel_Diario = class
    adotable: TadoDataSet;
    dbGrid: TDBGrid;
    DataSource: TDataSource;
    ExcelApplication1: TExcelApplication;
    // OleVariant : TOlevariant;
    NumLinha, ContLinha: integer;
    alturalinhacorrente, alturacabecalho, alturalinhaembranco: double;
    inicio, fim, numpag, numcol: integer;
    linhastr: string;

    ultimafolha: integer;
    empresa, titulorel, tperiodo: string;

    function Cabecalho(): boolean;
    function DiarioExportaExcel(objThread: TExportExcel;
      FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
      norepetecabecalho: boolean = false): boolean;
  public
    constructor create(oAdotable: TadoDataSet; oDbGrid: TDBGrid);
    procedure Destroy();
  end;

  TExcel_Balancete = class
    adotable: TadoDataSet;
    dbGrid: TDBGrid;
    DataSource: TDataSource;
    ExcelApplication1: TExcelApplication;
    // OleVariant : TOlevariant;
    NumLinha, ContLinha: integer;
    alturalinhacorrente, alturacabecalho, alturalinhaembranco: double;
    inicio, fim, numpag, numcol: integer;
    linhastr: string;

    ultimafolha: integer;
    empresa, titulorel, tperiodo: string;

    function Cabecalho(): boolean;
    function BalanceteExportaExcel(objThread: TExportExcel;
      FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
      norepetecabecalho: boolean = false): boolean;
    function SuperBalanceteExportaExcel(objThread: TExportExcel;
      FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
      norepetecabecalho: boolean = false): boolean;

  public
    constructor create(oAdotable: TadoDataSet; oDbGrid: TDBGrid;
      tipobalanco: integer);
    procedure Destroy();
  end;

  // function ArvoreExportaExcel(;SaveDialog1:TSaveDialog;ExcelApplication1:TExcelApplication):Boolean;
const
  Letras: array [1 .. 23] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X');
  formata_colunasNumericas = '#.##0,00_ ;-#.##0,00 ';

implementation

uses fdiario, fbalanconovo;

constructor TExcel_Diario.create(oAdotable: TadoDataSet; oDbGrid: TDBGrid);
var
  i: integer;
begin
  adotable := TadoDataSet.create(nil);
  adotable.Clone(oAdotable);
  dbGrid := TDBGrid.create(nil);
  DataSource := TDataSource.create(nil);
  DataSource.DataSet := adotable;
  dbGrid.DataSource := DataSource;
  for i := 0 to oDbGrid.Columns.Count - 1 do
  begin
    dbGrid.Columns.Add;
    dbGrid.Columns[i].FieldNAme := oDbGrid.Columns[i].FieldNAme;
    dbGrid.Columns[i].Title.Caption := oDbGrid.Columns[i].Title.Caption;
    dbGrid.Columns[i].Width := oDbGrid.Columns[i].Width;
    dbGrid.Columns[i].Field.DisplayWidth := oDbGrid.Columns[i]
      .Field.DisplayWidth;
    if (dbGrid.Columns[i].Field.DataType in [ftfloat]) or
      (dbGrid.Columns[i].Field.DataType in [ftbcd]) then
    begin
      dbGrid.Columns[i].Title.Alignment := taRightJustify;
      TBCDField(dbGrid.Columns[i].Field).EditFormat := '#,###,##0.00';
      TBCDField(dbGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
    end;
    if (dbGrid.Columns[i].Field.DataType in [ftDate]) or
      (dbGrid.Columns[i].Field.DataType in [ftDateTime]) then
    begin
      dbGrid.Columns[i].Title.Alignment := taCenter;
      dbGrid.Columns[i].Field.OnGetText := TGetSet.MudeData_30121899;
    end;
  end;

end;
{ TExcel_Diario }

procedure TExcel_Diario.Destroy;
begin
  if dbGrid <> nil then
    dbGrid.Destroy;

  if adotable <> nil then
    adotable.Destroy;
end;

function TExcel_Diario.Cabecalho: boolean;
var
  numcol: integer;
  linhacab1, linhacab2, folha: string;
begin
  // with ExcelApplication1 do
  with ExcelApplication1.ActiveWorkBook.Sheets[1] as _workSheet do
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
      if dbGrid.Columns.Items[numcol].Field.DataType in [ftbcd, ftfloat] then
      begin
        with Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] +
          linhastr] do
          horizontalAlignment := xlRight;

        Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] + linhastr]
          .NumberFormat := '@';

      end
      else if dbGrid.Columns.Items[numcol].Field.DataType in [ftInteger] then
      begin
        with Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] +
          linhastr] do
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

      Range[Letras[numcol + 1] + linhastr, Letras[numcol + 1] + linhastr].Value2
        := dbGrid.Columns.Items[numcol].Title.Caption;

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

function TExcel_Diario.DiarioExportaExcel(objThread: TExportExcel;
  FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
  norepetecabecalho: boolean = false): boolean;

var
  incremento, i, numcol: integer;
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
  oE: OleVariant;
  visibilidadeExcel: boolean;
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


  // OleInitialize(nil); //Para poder criar o objeto excel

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

    ExcelApplication1 := TExcelApplication.create(nil);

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
        // if Visible[LCID] = false then
        // Visible[LCID] := true;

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
          alturapage := alturapage - (numerolinhascabecalho * alturacabecalho) -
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
            if dbGrid.Columns.Items[numcol].Field.DataType in [ftfloat, ftbcd]
            then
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

            with Range[Letras[numcol + 1] + '1', Letras[numcol + 1] +
              linhastr].Font do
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
            objThread.Synchronize(
              procedure
              begin
                frmDiario.lbThread.Caption := 'Registro: ' +
                  Inttostr(adotable.RecNo) + ' de ' +
                  Inttostr(adotable.RecordCount);
                frmDiario.ProgressBar1.Max := adotable.RecordCount;
                frmDiario.ProgressBar1.Position := adotable.RecNo;
                // Application.ProcessMessages;
              end);

            if (objThread.Terminated) then
            begin
              adotable.Last;
              adotable.NExt;
              { objThread.Synchronize(
                procedure
                begin
                frmDiario.lbThread.Caption := '';
                frmDiario.ProgressBar1.Max := 0;
                frmDiario.ProgressBar1.Position := 0;
                frmDiario.sbinterrompeExcel.Visible := false;
                frmDiario.ProgressBar1.Visible := false;
                end);
              }
              continue;
            end;

            if ((norepetecabecalho = false) and (ContLinha > incremento)) or
              ((norepetecabecalho = true) and (NumLinha = 1)) then
            begin
              Cabecalho();
              continue;
            end

            else
            begin
              /// /Linha da escrita
              fim := dbGrid.Columns.Count - 1;
              inicio := 0;

              if (datacompara <> adotable.FieldByName('DATA').AsDateTime) then
              begin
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
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftbcd, ftfloat, ftDate, ftInteger] then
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
              diadebito := diadebito + adotable.FieldByName('VALOR').AsFloat;
            if adotable.FieldByName('CREDITONUM').asString <> '' then
              diacredito := diacredito - adotable.FieldByName('VALOR').AsFloat;

            NExt;

          end;
          // após ultima registro
          if ((diacredito <> 0) or (diadebito <> 0)) then
          begin
            if ((norepetecabecalho = false) and (ContLinha > incremento)) or
              ((norepetecabecalho = true) and (NumLinha = 1)) then
            begin
              Cabecalho();
            end;

            datacompara := adotable.FieldByName('DATA').AsDateTime;
            linhastr := Inttostr(NumLinha);
            debito := 'DEBITO:' + Complete(floattostrf(diadebito, ffNumber,
              16, 2), 20);
            credito := 'CREDITO:' + Complete(floattostrf(diacredito, ffNumber,
              16, 2), 20);
            linhatotal := ' TOTAIS DO DIA' + StringofChar(' ', 40) + debito +
              StringofChar(' ', 30) + credito;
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
        // if visibilidadeExcel = false then
        // Visible[LCID] := true;

        try
          ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
            false, xlNochange, xlUserResolution, false, emptyparam, emptyparam,
            emptyparam, LCID);
        except
        end;
        try
          ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);
        except
        end;
        Visible[LCID] := visibilidadeExcel;

        // Visible[LCID] := false;
        // Quit;
      finally
        Disconnect;

      end;
    end;

  finally
    adotable.GotoBookMark(BMark);
    adotable.EnableControls;
    ExcelApplication1.Destroy;

    // objThread.Terminate;

  end;

end;

{ TExcel_Balancete }

function TExcel_Balancete.BalanceteExportaExcel(objThread: TExportExcel;
FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
norepetecabecalho: boolean): boolean;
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
  mudougrau: boolean;
  alturapage: double;
  alturalinhacorrente, alturacabecalho: double;
  numerolinhas, numerolinhascabecalho: integer;
  visibilidadeExcel: boolean;
begin

  empresa := oempresa;
  titulorel := otitulorel;
  tperiodo := otperiodo;
  ultimafolha := oultimafolha;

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

    ExcelApplication1 := TExcelApplication.create(nil);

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

        // Visible[LCID] := true;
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
          alturapage := alturapage - (numerolinhascabecalho * alturacabecalho);
          // cabecalhos
          alturalinhacorrente := alturapage / (numerolinhas - 1);
          PageSetUp.PrintTitleRows := '$1:$1';

          incremento := numerolinhas + numerolinhascabecalho;

          numpag := ultimafolha;

          // formata todas as colunas...
          linhastr := Inttostr(60000);
          for numcol := 0 to dbGrid.Columns.Count - 1 do
          begin
            if dbGrid.Columns.Items[numcol].Field.DataType in [ftfloat, ftbcd]
            then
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

            with Range[Letras[numcol + 1] + '1', Letras[numcol + 1] +
              linhastr].Font do
            begin
              Name := 'Arial';
              Size := 7;
              // dbGrid.Columns.Items[NumCol].Font.Size;
            end;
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
            //
            objThread.Synchronize(
              procedure
              begin
                frmBalancoNovo.lbThread.Caption := 'Registro: ' +
                  Inttostr(adotable.RecNo) + ' de ' +
                  Inttostr(adotable.RecordCount);
                frmBalancoNovo.ProgressBar1.Max := adotable.RecordCount;
                frmBalancoNovo.ProgressBar1.Position := adotable.RecNo;
              end);

            // objThread.Synchronize(objThread.MostraProgress);

            if (objThread.Terminated) then
            begin
              adotable.Last;
              adotable.NExt;
              objThread.Synchronize(
                procedure
                begin
                  frmBalancoNovo.lbThread.Caption := '';
                  frmBalancoNovo.ProgressBar1.Max := 0;
                  frmBalancoNovo.ProgressBar1.Position := 0;
                  frmBalancoNovo.sbinterrompeExcel.Visible := false;
                  frmBalancoNovo.ProgressBar1.Visible := false;
                end);

              continue;
            end;

            if ((norepetecabecalho = false) and (ContLinha > incremento)) or
              ((norepetecabecalho = true) and (NumLinha = 1)) then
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
                Letras[dbGrid.Columns.Count] + linhastr].Value2 := 'folha N.:' +
                Inttostr(numpag);

              Inc(NumLinha, 1);
              Inc(ContLinha, 1);
              // end;

              linhastr := Inttostr(NumLinha);
              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftbcd, ftfloat] then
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
                  Letras[numcol + 1] + linhastr].Value2 := dbGrid.Columns.Items
                  [numcol].Title.Caption;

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
                  in [ftbcd, ftfloat, ftDate, ftInteger] then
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
            NExt;

            if (mudagrau <> copy(adotable.FieldByName('NUMCONTA').asString,
              1, 1)) then
            begin
              mudagrau := copy(adotable.FieldByName('NUMCONTA').asString, 1, 1);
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
        try
          // Application.DisplayAlerts[1] := False;
          ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
            false, xlNochange, xlUserResolution, false, emptyparam, emptyparam,
            emptyparam, LCID);
          // Application.DisplayAlerts[1] := true;
          ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);
        except
        end;
        Visible[LCID] := visibilidadeExcel;
      finally
        Disconnect;
      end;
    end;

  finally
    adotable.GotoBookMark(BMark);
    adotable.EnableControls;
    ExcelApplication1.Destroy;
    { objThread.Synchronize(
      procedure
      begin
      frmBalancoNovo.lbThread.Caption := '';
      frmBalancoNovo.ProgressBar1.Max := 0;
      frmBalancoNovo.ProgressBar1.Position := 0;
      frmBalancoNovo.sbinterrompeExcel.Visible := false;
      frmBalancoNovo.ProgressBar1.Visible := false;
      frmBalancoNovo.sbExcel.Enabled := true;
      end); }

  end;

end;

function TExcel_Balancete.Cabecalho: boolean;
begin
  //
end;

constructor TExcel_Balancete.create(oAdotable: TadoDataSet; oDbGrid: TDBGrid;
tipobalanco: integer);
var
  i: integer;
  Campo: TField;
begin
  // ExcelApplication1 := oExcelApplication;
  adotable := TadoDataSet.create(nil);
  adotable.Clone(oAdotable);
  Campo := adotable.FindField('NUMCONTA');
  if Campo <> nil then
  begin
    if tipobalanco = 0 then
      Campo.OnGetText := TGetSet.Balancete5GrauNumcontaGetText
    else
      Campo.OnGetText := TGetSet.Balancete4GrauNumcontaGetText;

  end;
  adotable.Filter := oAdotable.Filter;
  if (adotable.Filter <> '') then
    adotable.Filtered := true;

  dbGrid := TDBGrid.create(nil);
  DataSource := TDataSource.create(nil);
  DataSource.DataSet := adotable;
  dbGrid.DataSource := DataSource;
  for i := 0 to oDbGrid.Columns.Count - 1 do
  begin
    dbGrid.Columns.Add;
    dbGrid.Columns[i].FieldNAme := oDbGrid.Columns[i].FieldNAme;
    dbGrid.Columns[i].Title.Caption := oDbGrid.Columns[i].Title.Caption;
    dbGrid.Columns[i].Width := oDbGrid.Columns[i].Width;
    dbGrid.Columns[i].Field.DisplayWidth := oDbGrid.Columns[i]
      .Field.DisplayWidth;
    if (dbGrid.Columns[i].Field.DataType in [ftfloat]) or
      (dbGrid.Columns[i].Field.DataType in [ftbcd]) then
    begin
      dbGrid.Columns[i].Title.Alignment := taRightJustify;
      TBCDField(dbGrid.Columns[i].Field).EditFormat := '#,###,##0.00';
      TBCDField(dbGrid.Columns[i].Field).DisplayFormat := '#,###,##0.00';
    end;
    if (dbGrid.Columns[i].Field.DataType in [ftDate]) or
      (dbGrid.Columns[i].Field.DataType in [ftDateTime]) then
    begin
      dbGrid.Columns[i].Title.Alignment := taCenter;
      dbGrid.Columns[i].Field.OnGetText := TGetSet.MudeData_30121899;
    end;
  end;

end;

function TExcel_Balancete.SuperBalanceteExportaExcel(objThread: TExportExcel;
FileName, oempresa, otitulorel, otperiodo: string; oultimafolha: integer;
norepetecabecalho: boolean): boolean;
var
  NumLinha, numcol, ContLinha, incremento, inicio, fim, numpag, i: integer;
  linhastr, linhastrfim: String;
  LCID: integer;
  BMark: TBytes;
  tvalor: variant;
  largura: single;
  contsoma: integer;
  // balancete: string;
  mudagrau: string;
  mudougrau: boolean;
  alturapage: double;
  alturalinhacorrente, alturacabecalho, alturalinhaMorta: double;
  numerolinhas, numerolinhascabecalho: integer;
  visibilidadeExcel: boolean;
  totalpaginas, totallinhasPrevisto: integer;
begin

  empresa := oempresa;
  titulorel := otitulorel;
  tperiodo := otperiodo;
  ultimafolha := oultimafolha;

  result := true;
  BMark := adotable.GetBookmark();

  largura := 0;
  for numcol := 0 to dbGrid.Columns.Count - 1 do
  begin
    largura := largura + dbGrid.Columns.Items[numcol].Width;
  end;
  largura := largura * (0.035); // em cm

  adotable.DisableControls;

  try

    ExcelApplication1 := TExcelApplication.create(nil);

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

        Workbooks.Add(emptyparam, LCID);

        with ActiveWorkBook.Sheets[1] as _workSheet do
        begin
          alturacabecalho := 14;
          numerolinhas := 63;
          numerolinhascabecalho := 1;
          PageSetUp.Orientation := xlPortrait;
          PageSetUp.PaperSize := xlPaperA4;
          // altura = 29.7 x 21       carta = altura = 27.94 cm
          PageSetUp.LeftMargin := CentimetersToPoints(1.8); // padrão é 1.3
          PageSetUp.RightMargin := CentimetersToPoints(1.3); // padrão é 1.3
          alturapage := CentimetersToPoints(29.7);
          alturapage := (alturapage - PageSetUp.TopMargin) -
            PageSetUp.BottomMargin;
          alturapage := alturapage - (numerolinhascabecalho * alturacabecalho);
          // cabecalhos
          // alturalinhaMorta := 0.15;
          alturalinhacorrente := alturapage / (numerolinhas - 1);
          PageSetUp.PrintTitleRows := '$1:$1';

          PageSetUp.FirstPageNumber := oultimafolha + 1;
          PageSetUp.LeftHeader := '&"Arial"' + '&7' + empresa + CHR(10)
            + tperiodo;
          PageSetUp.CenterHeader := '&"Arial"' + '&7' + otitulorel;
          // "&""-,Itálico""&14BALANCETE ANALITICO"
          PageSetUp.RightHeader := '' + CHR(10) + '&"Arial"' + '&7' +
            'folha:&P';
          // &"Arial,Negrito itálico"&14

          incremento := numerolinhas + numerolinhascabecalho;

          // total paginas
          totalpaginas := (adotable.RecordCount div numerolinhas) + 3;
          totallinhasPrevisto := totalpaginas * (incremento);

          //numpag := ultimafolha;

          // formata todas as colunas...
          linhastr := Inttostr(totallinhasPrevisto);

          fim := dbGrid.Columns.Count - 1;
          inicio := 0;
          // altura da linha
          with Range[Letras[inicio + 1] + '1', Letras[fim + 1] + linhastr] do
            RowHeight := alturalinhacorrente;

          for numcol := 0 to dbGrid.Columns.Count - 1 do
          begin
            if (numcol <> (dbGrid.Columns.Count - 1)) then
            begin
              with Range[Letras[numcol + 1] + '1',
                Letras[numcol + 1] + linhastr] do
                With Borders[xlEdgeRight] do
                begin
                  LineStyle := xlContinuous;
                  Weight := xlThin;
                  ColorIndex := xlAutomatic;
                end;
            end;
            if dbGrid.Columns.Items[numcol].Field.DataType in [ftfloat, ftbcd]
            then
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

            with Range[Letras[numcol + 1] + '1', Letras[numcol + 1] +
              linhastr].Font do
            begin
              Name := 'Arial';
              Size := 7;
              // dbGrid.Columns.Items[NumCol].Font.Size;
            end;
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
            //
            objThread.Synchronize(
              procedure
              begin
                frmBalancoNovo.lbThread.Caption := 'Registro: ' +
                  Inttostr(adotable.RecNo) + ' de ' +
                  Inttostr(adotable.RecordCount);
                frmBalancoNovo.ProgressBar1.Max := adotable.RecordCount;
                frmBalancoNovo.ProgressBar1.Position := adotable.RecNo;
              end);

            // objThread.Synchronize(objThread.MostraProgress);

            if (objThread.Terminated) then
            begin
              adotable.Last;
              adotable.NExt;
              objThread.Synchronize(
                procedure
                begin
                  frmBalancoNovo.lbThread.Caption := '';
                  frmBalancoNovo.ProgressBar1.Max := 0;
                  frmBalancoNovo.ProgressBar1.Position := 0;
                  frmBalancoNovo.sbinterrompeExcel.Visible := false;
                  frmBalancoNovo.ProgressBar1.Visible := false;
                end);

              continue;
            end;

            if ((norepetecabecalho = false) and (ContLinha > incremento)) or
              ((norepetecabecalho = true) and (NumLinha = 1)) then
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
                linhastr := Inttostr(NumLinha);
                for numcol := 0 to dbGrid.Columns.Count - 1 do
                begin
                  // apague as linhas laterais
                  if (numcol <> (dbGrid.Columns.Count - 1)) then
                  begin
                    with Range[Letras[numcol + 1] + linhastr,
                      Letras[numcol + 1] + linhastr] do
                      With Borders[xlEdgeRight] do
                      begin
                        LineStyle := xlNone;
                      end;
                  end;
                end;

                linhastr := Inttostr(NumLinha);
                for numcol := 0 to dbGrid.Columns.Count - 1 do
                begin
                  if dbGrid.Columns.Items[numcol].Field.DataType
                    in [ftbcd, ftfloat] then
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
                numcol := 0;

                // fonte cabeçalho....
                with Range[Letras[numcol + 1] + linhastr,
                  Letras[fim + 1] + linhastr].Font do
                begin
                  Name := 'Arial';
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
              end
              else
              begin
                Inc(ContLinha, 1);
              end;
              continue;
            end

            else
            begin
              /// /Linha da escrita
              linhastr := Inttostr(NumLinha);

              fim := dbGrid.Columns.Count - 1;
              inicio := 0;

              for numcol := 0 to dbGrid.Columns.Count - 1 do
              begin
                if dbGrid.Columns.Items[numcol].Field.DataType
                  in [ftbcd, ftfloat, ftDate, ftInteger] then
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
            NExt;

            if (mudagrau <> copy(adotable.FieldByName('NUMCONTA').asString,
              1, 1)) then
            begin
              mudagrau := copy(adotable.FieldByName('NUMCONTA').asString, 1, 1);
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
              linhastr := Inttostr(NumLinha);
              numcol := 0;
              Range[Letras[numcol + 1] + linhastr,
                Letras[numcol + 1] + linhastr].Rows.PageBreak :=
                xlPageBreakManual;
              ContLinha := incremento+1;
             // Inc(NumLinha, 1);
              {while ContLinha < (incremento + 1) do
              begin
                Inc(ContLinha, 1);
              end;}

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
              with Borders[xlEdgeBottom] do
              begin
                LineStyle := xlContinuous; // xlDouble;
                Weight := xlThin;
                ColorIndex := xlAutomatic;
              end;
            end;
          end;
          linhastr := Inttostr(NumLinha);
          linhastrfim := Inttostr(totallinhasPrevisto);

          fim := dbGrid.Columns.Count - 1;
          inicio := 0;
          // altura da linha
          with Range[Letras[inicio + 1] + linhastr,
            Letras[fim + 1] + linhastrfim] do
          begin
            EntireRow.Delete(emptyparam);
          end;
          // fim da linha de totais
          first;
        end;
        try
          // Application.DisplayAlerts[1] := False;
          ActiveWorkBook.SaveAs(FileName, OleVariant(xlNormal), '', '', false,
            false, xlNochange, xlUserResolution, false, emptyparam, emptyparam,
            emptyparam, LCID);
          // Application.DisplayAlerts[1] := true;
          ActiveWorkBook.Close(emptyparam, FileName, emptyparam, LCID);
        except
        end;
        Visible[LCID] := visibilidadeExcel;
      finally
        Disconnect;
      end;
    end;

  finally
    adotable.GotoBookMark(BMark);
    adotable.EnableControls;
    ExcelApplication1.Destroy;

  end;

end;

procedure TExcel_Balancete.Destroy;
begin
  adotable.Destroy;
  dbGrid.Destroy;
end;

{
  //manejando exceptions nas thread


  TMyThread = class(TThread)
  private
  FException: Exception;
  procedure DoHandleException;
  protected
  procedure Execute; override;
  procedure HandleException; virtual;
  public
  end;


  procedure TMyThread.DoHandleException;
  begin
  // Cancel the mouse capture
  if GetCapture <> 0 then SendMessage(GetCapture, WM_CANCELMODE, 0, 0);
  // Now actually show the exception
  if FException is Exception then
  Application.ShowException(FException)
  else
  SysUtils.ShowException(FException, nil);
  end;

  procedure TMyThread.Execute;
  begin
  FException := nil;
  try
  // raise an Exception
  raise Exception.Create('I raised an exception');
  except
  HandleException;
  end;
  end;

  procedure TMyThread.HandleException;
  begin
  // This function is virtual so you can override it
  // and add your own functionality.
  FException := Exception(ExceptObject);
  try
  // Don't show EAbort messages
  if not (FException is EAbort) then
  Synchronize(DoHandleException);
  finally
  FException := nil;
  end;
  end;




}

{ function BalanceteExportaExcel(empresa, titulorel, tperiodo: string;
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

}

{ TExportExcel }

{ procedure TExportExcel.Execute;
  var
  Planilha : OLEVariant;
  begin
  inherited;
  try
  try
  OleInitialize(nil); //Para poder criar o objeto excel
  Planilha := CreateOleObject('Excel.Application');
  Synchronize(MostraProgress);
  //  Planilha.Columns.AutoFit;

  // caso queira proteger a Planilha com senha
  //
  // Planilha.WorkBooks[1].Sheets[1].Protect(DrawingObjects := True, Contents:=true,
  // Scenarios := true, Password := '1234');
  // IF SaveDialog1.Execute then       // colocar um compnente SaveDialog no form
  //     Planilha.WorkBooks[1].SaveAs(SaveDialog1.FileName);
  //
  Planilha.Visible := True;
  finally
  Planilha := Unassigned;
  end; // TRY
  except
  on e:Exception do

  ;
  end;

  end; }

procedure TExportExcel.CreateTExcel_Balancete(oAdotable: TadoDataSet;
oDbGrid: TDBGrid; tipobalanco: integer);
begin
  oRelBalancete := TExcel_Balancete.create(oAdotable, oDbGrid, tipobalanco);

end;

procedure TExportExcel.CreateTExcel_Diario(oAdotable: TadoDataSet;
oDbGrid: TDBGrid);
begin
  oRelDiario := TExcel_Diario.create(oAdotable, oDbGrid);

end;

procedure TExportExcel.Execute;
// var

// Planilha : OLEVariant;
begin
  inherited;
  FException := nil;
  try
    try

      OleInitialize(nil); // Para poder criar o objeto excel
      // Planilha := CreateOleObject('Excel.Application');

      if oRelDiario <> nil then
      begin
        Synchronize(
          procedure
          begin
            frmDiario.lbThread.Caption := '';
            frmDiario.ProgressBar1.Max := 0;
            frmDiario.ProgressBar1.Position := 0;
            frmDiario.sbinterrompeExcel.Visible := true;
            frmDiario.ProgressBar1.Visible := true;
          end);
        try
          oRelDiario.DiarioExportaExcel(self, FileName, Nome_Empresa, titulo,
            tperiodo, ultimafolha);
        finally
          Synchronize(
            procedure
            begin
              frmDiario.lbThread.Caption := '';
              frmDiario.ProgressBar1.Max := 0;
              frmDiario.ProgressBar1.Position := 0;
              frmDiario.sbinterrompeExcel.Visible := false;
              frmDiario.ProgressBar1.Visible := false;
            end);

        end;
      end
      else if oRelBalancete <> nil then
      begin
        Synchronize(
          procedure
          begin
            frmBalancoNovo.lbThread.Caption := '';
            frmBalancoNovo.ProgressBar1.Max := 0;
            frmBalancoNovo.ProgressBar1.Position := 0;
            frmBalancoNovo.sbinterrompeExcel.Visible := true;
            frmBalancoNovo.ProgressBar1.Visible := true;
          end);
        try
          oRelBalancete.SuperBalanceteExportaExcel(self, FileName, Nome_Empresa,
            titulo, tperiodo, ultimafolha);
        finally
          Synchronize(
            procedure
            begin
              frmBalancoNovo.lbThread.Caption := '';
              frmBalancoNovo.ProgressBar1.Max := 0;
              frmBalancoNovo.ProgressBar1.Position := 0;
              frmBalancoNovo.sbinterrompeExcel.Visible := false;
              frmBalancoNovo.ProgressBar1.Visible := false;
            end);

        end;
      end;


      // Synchronize(MostraProgress);
      // Planilha.Columns.AutoFit;

      // caso queira proteger a Planilha com senha
      //
      // Planilha.WorkBooks[1].Sheets[1].Protect(DrawingObjects := True, Contents:=true,
      // Scenarios := true, Password := '1234');
      // IF SaveDialog1.Execute then       // colocar um compnente SaveDialog no form
      // Planilha.WorkBooks[1].SaveAs(SaveDialog1.FileName);
      //
      // Planilha.Visible := True;
    finally
      // Planilha := Unassigned;
    end; // TRY
  except
    HandleException;
    // on e: Exception do

    // ;
  end;

end;

procedure TExportExcel.HandleException;
begin
  // This function is virtual so you can override it
  // and add your own functionality.
  FException := Exception(ExceptObject);
  try
    // Don't show EAbort messages
    if not(FException is EAbort) then
      Synchronize(DoHandleException);
  finally
    FException := nil;
  end;
end;

procedure TExportExcel.DoHandleException;
begin
  // Cancel the mouse capture
  if GetCapture <> 0 then
    SendMessage(GetCapture, WM_CANCELMODE, 0, 0);
  // Now actually show the exception
  if FException is Exception then
    Application.ShowException(FException)
  else
    ShowException(FException, nil);

end;

procedure TExportExcel.OnTerminate(Sender: TObject);
begin
  // oRelDiario.Destroy;
  FreeAndNil(self);
end;

procedure TExportExcel.SetbRepeteCabecalho(const Value: boolean);
begin
  Fno_repete_cabecalho := Value;
end;

procedure TExportExcel.SetiUltimaFolha(const Value: integer);
begin
  Fultimafolha := Value;
end;

procedure TExportExcel.SetsFileName(const Value: String);
begin
  FFileName := Value;
end;

procedure TExportExcel.SetsNome_Empresa(const Value: String);
begin
  FNome_Empresa := Value;
end;

procedure TExportExcel.SetsPeriodo(const Value: String);
begin
  Fperiodo := Value
end;

procedure TExportExcel.SetsTitulo(const Value: String);
begin
  Ftitulo := Value;
end;

end.

{
  //------------------------------------------------------------------------------
  //
  //     Autor: Adriano
  //               Data: 01/04/2011
  //                     Classe Threds para exportar para excel
  //      Criado propriedades pq as telas de chamada  são idênticas
  //           e vou chamar esta classe em locais distintos no aplicativo
  //               tem algumas dependências, pos causa que uso apenas neste //                                     aplicativo.
  //
  //
  //------------------------------------------------------------------------------

  unit uTExportExcel;

  interface

  uses
  Classes, DB, ZAbstractRODataset, ZAbstractDataset, ZDataset, ZConnection,
  ComObj, Variants, Forms, OleCtrls, ComCtrls, ActiveX, DateUtils, SysUtils;

  type
  TExportExcel = class(TThread)
  private
  FQryExportExcel: TZQuery;
  FDataFin: TDateTime;
  FDataIni: TDateTime;
  FbSelectSemana: Boolean;
  FbSelectTodos: Boolean;
  FbClientes: Boolean;
  FbTodosServ: Boolean;
  FbCondutores: Boolean;
  FbSelectMes: Boolean;
  FbData: Boolean;
  FsCondutores: String;
  FsClientes: String;
  FbDataEmissaoDesc: Boolean;
  FbSelectDia: Boolean;
  bTipoSelect: Boolean;
  FDataEmissao: TDateTime;
  FbChkDate: Boolean;
  function MontaSQLOrdemServ: String;
  procedure MostraProgress;
  procedure SetDataFin(const Value: TDateTime);
  procedure SetDataIni(const Value: TDateTime);
  procedure SetbClientes(const Value: Boolean);
  procedure SetbCondutores(const Value: Boolean);
  procedure SetbData(const Value: Boolean);
  procedure SetbSelectMes(const Value: Boolean);
  procedure SetbSelectSemana(const Value: Boolean);
  procedure SetbSelectTodos(const Value: Boolean);
  procedure SetbTodosServ(const Value: Boolean);
  procedure SetsClientes(const Value: String);
  procedure SetsCondutores(const Value: String);
  procedure SetbDataEmissaoDesc(const Value: Boolean);
  procedure SetbSelectDia(const Value: Boolean);
  procedure SetDataEmissao(const Value: TDateTime);
  procedure SetbChkDate(const Value: Boolean);
  public
  procedure Execute; override;
  property DataEmissao: TDateTime read FDataEmissao write SetDataEmissao;
  property DataIni: TDateTime read FDataIni write SetDataIni;
  property DataFin: TDateTime read FDataFin write SetDataFin;
  property bTodosServ: Boolean read FbTodosServ write SetbTodosServ;
  property bDataEmissaoDesc: Boolean read FbDataEmissaoDesc write SetbDataEmissaoDesc;
  property bSelectTodos: Boolean read FbSelectTodos write SetbSelectTodos;
  property bSelectDia: Boolean read FbSelectDia write SetbSelectDia;
  property bSelectSemana: Boolean read FbSelectSemana write SetbSelectSemana;
  property bSelectMes: Boolean read FbSelectMes write SetbSelectMes;
  property bClientes: Boolean read FbClientes write SetbClientes;
  property bCondutores: Boolean read FbCondutores write SetbCondutores;
  property bData: Boolean read FbData write SetbData;
  property bChkDate: Boolean read FbChkDate write SetbChkDate;
  property sClientes: String read FsClientes write SetsClientes;
  property sCondutores: String read FsCondutores write SetsCondutores;
  end;

  implementation

  uses udm, uMain, Ufuncoes;

  //Aqui vou passar por parametros para chamar em outros forms a classe
  //esta desta forma ainda por que esta em testes em apenas um formulario.
  procedure TExportExcel.MostraProgress;
  begin
  frmcadordserv.Label29.Caption := 'Registro: '+IntToStr(FQryExportExcel.RecNo)+
  ' de '+IntToStr(FQryExportExcel.RecordCount);
  frmcadordserv.ProgressBar1.Max := FQryExportExcel.RecordCount;
  frmcadordserv.ProgressBar1.Position := FQryExportExcel.RecNo;
  Application.ProcessMessages;
  end;

  function TExportExcel.MontaSQLOrdemServ: String;
  begin
  try
  Result := 'SELECT'+
  '    ordemserv.block,'+
  '    ordemserv.kms,'+
  '    ordemserv.servico,'+
  '    ordemserv.idordem sequencial,'+
  '    ordemserv.nrordemserv controle,'+
  '    ordemserv.emissao data_emisao,'+
  '    ordemserv.horaemissao hora_chamada,'+
  '    ordemserv.nomeclie cliente,'+
  '    ordemserv.solicitante nome_solicitante,'+
  '    ordemserv.condpgto condicao_pagamento,'+
  '    ordemserv.nomecondutor condutor,'+
  '    ordemserv.centrocusto centro_custo,'+
  '    servicos.vrlservico valor_servico,'+
  '    servicos.tipo,'+
  '    ordemserv.horadespacho hora_despacho,'+
  '    ordemserv.enddestino,'+
  '    ordemserv.bairrodestino,'+
  '    ordemserv.statusservico,'+
  '    ordemserv.observacao'+
  '  FROM ordemserv'+
  '  INNER JOIN servicos ON (ordemserv.idordem = servicos.idordem)';
  if not bTodosServ then
  begin
  //Trata por filtro entre datas
  if (FDataIni <> 0) and (FDataFin <> 0) then
  Result := Result +  '  WHERE ordemserv.emissao BETWEEN :dataini AND :datafin'
  else
  //Trata por dia
  if (bSelectDia) and (not(bChkDate)) then
  begin
  Result := Result +  '  WHERE ordemserv.emissao = CURRENT_DATE';
  bTipoSelect := bSelectDia;
  end
  else
  //Trata por semana
  if (bSelectSemana) and (not(bChkDate)) then
  begin
  Result := Result +  '  WHERE ordemserv.emissao BETWEEN'+
  ' (CURRENT_DATE - EXTRACT(WEEKDAY FROM CURRENT_DATE) - 7)'+
  ' AND (CURRENT_DATE - EXTRACT(WEEKDAY FROM CURRENT_DATE) - 1)';
  bTipoSelect := bSelectSemana;
  end
  else
  //Refinar por data do calendario
  if bChkDate then
  begin
  //Por data e condutor
  if (FDataEmissao <> 0) and (FsCondutores <> EmptyStr) then
  begin
  Result := Result + '  WHERE ordemserv.nomecondutor = :NOMECONDUTOR';
  Result := Result + '  AND ordemserv.emissao = :DATACALENDARIO';
  end
  else
  //Por data e clientes
  if (FDataEmissao <> 0) and (FsClientes <> EmptyStr) then
  begin
  Result := Result + '  WHERE ordemserv.nomeclie = :NOMECLIENTE';
  Result := Result + '  AND ordemserv.emissao = :DATACALENDARIO';
  end
  else
  //Por data
  if (FDataEmissao <> 0) and (FsCondutores = EmptyStr) and
  (FsClientes = EmptyStr) then
  begin
  Result := Result + '  WHERE ordemserv.emissao = :DATACALENDARIO';
  end;
  bTipoSelect := True;
  end
  else
  //Trata por mes
  if (bSelectMes) and (not(bChkDate)) then
  begin
  Result := Result +  '  WHERE ordemserv.emissao BETWEEN :mesini AND :mesfin';
  end;
  end;
  //Verifica a ordenação por data DC ou ASC
  if not bDataEmissaoDesc then
  Result := Result +  '     ORDER BY ordemserv.emissao,'+
  '    ordemserv.horaemissao, ordemserv.idordem'
  else
  Result := Result +  '     ORDER BY ordemserv.emissao DESC,'+
  '    ordemserv.horaemissao, ordemserv.idordem';
  finally
  //Modo silencioso
  end;
  end;

  procedure TExportExcel.Execute;
  var
  Planilha : OLEVariant;
  Linha : Integer;
  begin
  // Place thread code here
  inherited;
  FQryExportExcel := TZQuery.Create(nil);
  try
  try
  OleInitialize(nil); //Para poder criar o objeto excel
  FQryExportExcel.Connection := dm.connection;
  //Passando o resultsql para o DataSet
  FQryExportExcel.Close;
  FQryExportExcel.SQL.Clear;
  FQryExportExcel.SQL.Text := MontaSQLOrdemServ;
  if not bTodosServ then
  begin
  if (not bTipoSelect) or (FDataIni <> 0) then
  FQryExportExcel.ParamByName('dataini').AsDate := FDataIni;
  if (not bTipoSelect) or (FDataFin <> 0) then
  FQryExportExcel.ParamByName('datafin').AsDate := FDataFin;

  if bChkDate then
  begin
  //Por data e condutor
  if (FDataEmissao <> 0) and (FsCondutores <> EmptyStr) then
  begin
  FQryExportExcel.ParamByName('nomecondutor').AsString := FsCondutores;
  FQryExportExcel.ParamByName('datacalendario').AsDate := FDataEmissao;
  end
  else
  //Por data e clientes
  if (FDataEmissao <> 0) and (FsClientes <> EmptyStr) then
  begin
  FQryExportExcel.ParamByName('nomecliente').AsString := FsClientes;
  FQryExportExcel.ParamByName('datacalendario').AsDate := FDataEmissao;
  end
  else
  //Por data
  if (FDataEmissao <> 0) and (FsCondutores = EmptyStr) and
  (FsClientes = EmptyStr) then
  begin
  FQryExportExcel.ParamByName('datacalendario').AsDate := FDataEmissao;
  end;
  end;

  if bSelectMes then
  begin
  FQryExportExcel.ParamByName('mesini').AsDate := PrimeiroDiaMes; //pega a função que retorna o primeiro dia do mes
  FQryExportExcel.ParamByName('mesfin').AsDate := UltimoDiaMes(PrimeirodiaMes); //Pego o primeiro dia do mes e faço calculo para chegar no ultimo dia do mes
  end;
  end;

  FQryExportExcel.Open;
  FQryExportExcel.FetchAll;

  //Passando para planilha excel
  FQryExportExcel.Filtered := False;
  Linha :=2;
  Planilha := CreateOleObject('Excel.Application');
  Planilha.Caption := 'LISTAGEM DOS SERVIÇOS PENDÊNTES E CONCLUÍDOS';
  Planilha.Visible := False;
  Planilha.WorkBooks.add(1);
  // TITULO DAS COLUNAS
  Planilha.Cells[1,1] := 'Sequencia';
  Planilha.Cells[1,2] := 'Controle';
  Planilha.Cells[1,3] := 'Data de Emissão';
  Planilha.Cells[1,4] := 'Hora de Chamada';
  Planilha.Cells[1,5] := 'Clientes';
  Planilha.Cells[1,6] := 'Solicitante';
  Planilha.Cells[1,7] := 'Observação';
  Planilha.Cells[1,8] := 'Condutor';
  Planilha.Cells[1,9] := 'Valor do Serviço';
  Planilha.Cells[1,10]:= 'Hora Desp.';
  Planilha.Cells[1,11]:= 'Centro de Custo';
  Planilha.Cells[1,12]:= 'Cond.Pgto.';
  Planilha.Cells[1,13]:= 'Tipo Execução';
  Planilha.Cells[1,14]:= 'Status O.S';
  //Desabilito os controles pra ver se melhora a performance
  FQryExportExcel.DisableControls;

  // PRRENCHIMENTO DAS CÉLULAS COM OS VALORES DOS CAMPOS DA TABELA
  try
  while not FQryExportExcel.Eof do
  begin
  Planilha.Cells[Linha,1] := FQryExportExcel.FieldByName('SEQUENCIAL').Value;
  Planilha.Cells[linha,2] := FQryExportExcel.FieldByName('CONTROLE').Value;
  Planilha.Cells[Linha,3] := FQryExportExcel.FieldByName('DATA_EMISAO').Value;
  Planilha.Cells[Linha,4] := FQryExportExcel.FieldByName('HORA_CHAMADA').Value;
  Planilha.Cells[Linha,5] := FQryExportExcel.FieldByName('CLIENTE').Value;
  Planilha.Cells[Linha,6] := FQryExportExcel.FieldByName('NOME_SOLICITANTE').Value;
  Planilha.Cells[Linha,7] := FQryExportExcel.FieldByName('OBSERVACAO').Value;
  Planilha.Cells[Linha,8] := FQryExportExcel.FieldByName('CONDUTOR').Value;
  Planilha.Cells[Linha,9] := FQryExportExcel.FieldByName('VALOR_SERVICO').AsCurrency;
  Planilha.Cells[Linha,10]:= FQryExportExcel.FieldByName('HORA_DESPACHO').Value;
  Planilha.Cells[Linha,11]:= FQryExportExcel.FieldByName('CENTRO_CUSTO').Value;
  Planilha.Cells[Linha,12]:= FQryExportExcel.FieldByName('CONDICAO_PAGAMENTO').Value;
  Planilha.Cells[Linha,13]:= FQryExportExcel.FieldByName('TIPO').Value;
  Planilha.Cells[Linha,14]:= FQryExportExcel.FieldByName('STATUSSERVICO').Value;
  Linha := Linha + 1;
  FQryExportExcel.Next;
  Synchronize(MostraProgress);
  end;
  Planilha.Columns.AutoFit;

  // caso queira proteger a Planilha com senha
  //
  // Planilha.WorkBooks[1].Sheets[1].Protect(DrawingObjects := True, Contents:=true,
  // Scenarios := true, Password := '1234');
  // IF SaveDialog1.Execute then       // colocar um compnente SaveDialog no form
  //     Planilha.WorkBooks[1].SaveAs(SaveDialog1.FileName);
  //
  Planilha.Visible := True;
  finally
  FQryExportExcel.EnableControls;
  Planilha := Unassigned;
  end; // TRY
  except
  on e:Exception do
  dm.connection.Rollback;
  end;
  finally
  FreeAndNil(FQryExportExcel);
  end;
  end;

  procedure TExportExcel.SetDataFin(const Value: TDateTime);
  begin
  FDataFin := Value;
  end;

  procedure TExportExcel.SetDataIni(const Value: TDateTime);
  begin
  FDataIni := Value;
  end;

  procedure TExportExcel.SetbClientes(const Value: Boolean);
  begin
  FbClientes := Value;
  end;

  procedure TExportExcel.SetbCondutores(const Value: Boolean);
  begin
  FbCondutores := Value;
  end;

  procedure TExportExcel.SetbData(const Value: Boolean);
  begin
  FbData := Value;
  end;

  procedure TExportExcel.SetbSelectMes(const Value: Boolean);
  begin
  FbSelectMes := Value;
  end;

  procedure TExportExcel.SetbSelectSemana(const Value: Boolean);
  begin
  FbSelectSemana := Value;
  end;

  procedure TExportExcel.SetbSelectTodos(const Value: Boolean);
  begin
  FbSelectTodos := Value;
  end;

  procedure TExportExcel.SetbTodosServ(const Value: Boolean);
  begin
  FbTodosServ := Value;
  end;

  procedure TExportExcel.SetsClientes(const Value: String);
  begin
  FsClientes := Value;
  end;

  procedure TExportExcel.SetsCondutores(const Value: String);
  begin
  FsCondutores := Value;
  end;

  procedure TExportExcel.SetbDataEmissaoDesc(const Value: Boolean);
  begin
  FbDataEmissaoDesc := Value;
  end;

  procedure TExportExcel.SetbSelectDia(const Value: Boolean);
  begin
  FbSelectDia := Value;
  end;

  procedure TExportExcel.SetDataEmissao(const Value: TDateTime);
  begin
  FDataEmissao := Value;
  end;

  procedure TExportExcel.SetbChkDate(const Value: Boolean);
  begin
  FbChkDate := Value;
  end;

  end.

}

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
