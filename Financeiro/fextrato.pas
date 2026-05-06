unit fextrato;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Menus, StdCtrls, Buttons, Grids, ExtCtrls, DBGrids, AdoDb,
  // funcoes,funcoespesq,
  OleServer, variants, funcoes_conversao,
   ExcelXP, funcoespesq, funcoes_server,
  QuickRpt, QRCtrls, QRextra, Printers, qrprntr;
type
  TFrmExtrato = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    MainMenu1: TMainMenu;
    Ferramentas1: TMenuItem;
    ImprimeExtrato1: TMenuItem;
    sgExtrato: TStringGrid;
    lbBanco: TLabel;
    ExcelApplication1: TExcelApplication;
    ExportapExcel1: TMenuItem;
    Sair1: TMenuItem;
    Reconstrua1: TMenuItem;
    LbPeriodo: TLabel;
    OpenDialog1: TOpenDialog;
    procedure ImprimeExtrato1Click(Sender: TObject);
    procedure ExportapExcel1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure Sair1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure Reconstrua1Click(Sender: TObject);
    private
      { Private declarations }
    public
      { Public declarations }
  end;

var
  FrmExtrato: TFrmExtrato;

implementation

uses fqrGeral, ffinan, u_dmadofinan;
{$R *.DFM}

procedure TFrmExtrato.ImprimeExtrato1Click(Sender: TObject);
var
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
begin

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';

  posicao := 0;
  posicao_inicial := sgExtrato.Left + 1;
 {$ifndef QR}

  Application.CreateForm(TfrmQrGeral, frmQrGeral);
  try
    with frmQrGeral do
      begin
      // QuickRep1.Visible := true;
     //   QuickRep1.PrinterSettings.UseStandardprinter := true;
      //  QuickRep1.QRPrinter := TqrPrinter.Create(QuickRep1);//Printers.Printer;
       // QuickRep1.QRPrinter.UseStandardPrinter := true;
        qrLbEmpresa.Caption := tempresa;

        QrLbRelatorio.Caption := 'Extrato ' + trim(lbBanco.Caption) +
          ' no Periodo de:' + LbPeriodo.Caption;

        ponto := GetAveCharSize(sgExtrato.Canvas);
        QuickRep1.Font.Assign(sgExtrato.Font);
        for z := 1 TO sgExtrato.ColCount - 1 do
          posicao_inicial := (posicao_inicial + sgExtrato.ColWidths[z] + 1);

        i := 0;
        while i < QRStrings.ControlCount do
          begin
            if ((copy(QRStrings.Controls[i].Name, 1, 3) = 'Exp') or
              (copy(QRStrings.Controls[i].Name, 1, 3) = 'Lab') or
              (copy(QRStrings.Controls[i].Name, 1, 5) = 'SVert')) then
              TQRExpr(QRStrings.Controls[i]).Free
            else
              INC(i, 1);
          end;
        i := 0;

        while i < QRColuna.ControlCount do
          begin
            if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
              (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
              (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
              (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
              TQRExpr(QRColuna.Controls[i]).Free
            else
              INC(i, 1);
          end;

        tamanholabel := 17;

        //
        QRColuna.Height := (tamanholabel * 2) + 3;

        i := 1;
        posicao := 0;
        // shape |
       { j := 0;
        with TQRShape.Create(frmQrGeral) do
          begin
            name := 'CVert' + inttostr(j);
            Left := posicao;
            top := 2 + tamanholabel;
            Height := tamanholabel;
            width := 1;
            parent := QRColuna;
           // ParentReport := QuickRep1;
          end;

        for j := 1 to sgExtrato.ColCount - 1 do
          begin
            posicao := posicao + ponto.x;
            with TQRLabel.Create(frmQrGeral) do
              begin
                name := 'CLab' + inttostr(j);
                Left := posicao;
                top := 2 + tamanholabel;
                Height := tamanholabel;
                width := sgExtrato.ColWidths[j];
                parent := QRColuna;
               // ParentReport := QuickRep1;
                Caption := trim(sgExtrato.Cells[j, 0]);
                if (j = 4) or (j = 5) then
                  alignment := taRightJustify
                else
                  alignment := taLeftJustify;
              end;
            posicao := posicao + sgExtrato.ColWidths[j];
            with TQRShape.Create(frmQrGeral) do
              begin
                name := 'CVert' + inttostr(j);
                Left := posicao;
                top := 2 + tamanholabel;
                Height := tamanholabel;
                width := 1;
                parent := QRColuna;
             //   ParentReport := QuickRep1;
              end;
          end;

        posicao := posicao + 1;
        // shape  -
        with TQRShape.Create(frmQrGeral) do
          begin
            name := 'CVert' + inttostr(j + 1);
            Left := 0;
            top := QRColuna.Height - 1;
            Height := 1;
            width := posicao;
            parent := QRColuna;
           // ParentReport := QuickRep1;
          end;
        // traço vertical de cima
        with TQRShape.Create(frmQrGeral) do
          begin
            name := 'CVert' + inttostr(j + 2);
            Left := 0;
            top := 1 + tamanholabel;
            Height := 1;
            width := posicao;
            parent := QRColuna;
           // ParentReport := QuickRep1;
          end;

        i := 1;
        posicao := 0;
        j := 0;
        with TQRShape.Create(frmQrGeral) do
          begin
            name := 'SVert' + inttostr(j);
            Left := posicao;
            top := 0;
            Height := QRStrings.Height - 1;
            width := 1;
            parent := QRStrings;
          //  ParentReport := QuickRep1;
          end;  }
        for j := 1 to sgExtrato.ColCount - 1 do
          begin
            posicao := posicao + ponto.x;
            with TQRExpr.Create(frmQrGeral) do
              begin
                 parent := QRStrings;
                name := 'Expr' + inttostr(j);
                Left := posicao;
                top := 0;
                Height := QRStrings.Height - 1;
                width := sgExtrato.ColWidths[j];
                Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                  inttostr(sgExtrato.ColWidths[j] div ponto.x) + ')';
                // QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgExtrato.ColWidths[j] div 6)+ ')';
                i := i + (sgExtrato.ColWidths[j] div ponto.x);

                //ParentReport := QuickRep1;
              end;
            posicao := posicao + sgExtrato.ColWidths[j];
            // + (incremento div 2);
          {  with TQRShape.Create(frmQrGeral) do
              begin
                name := 'SVert' + inttostr(j);
                Left := posicao;
                top := 0;
                Height := QRStrings.Height - 1;
                width := 1;
                parent := QRStrings;
               // ParentReport := QuickRep1;
              end;}
          end;

        posicao := posicao + 1;

        // horizontal
      {  with TQRShape.Create(frmQrGeral) do
          begin
            name := 'SVert' + inttostr(j + 1);
            Left := 0;
            top := QRStrings.Height - 1;
            Height := 1;
            width := posicao;
            parent := QRStrings;
           // ParentReport := QuickRep1;
          end;
       }
        // carrega lista
        QRStrings.Items.Clear;

        for i := 1 to sgExtrato.RowCount - 1 do
          begin
            tlinha := '';
            for j := 1 to sgExtrato.ColCount - 1 do
              begin
                tcampo := '';
                // if (j = 1) and (sgExtrato.Cells[j,i] = '') then  break;
                tcampo := trim(sgExtrato.Cells[j, i]);
                if (j <> 4) and (j <> 5) then // valores numéricos
                  while (length(tcampo) <
                    (sgExtrato.ColWidths[j] div ponto.x)) do
                    tcampo := tcampo + ' '
                else
                  while (length(tcampo) <
                    (sgExtrato.ColWidths[j] div ponto.x)) do
                    tcampo := ' ' + tcampo;

                tlinha := tlinha + tcampo;
              end;
            if tlinha <> '' then
              QRStrings.Items.add(tlinha);
          end;

        QuickRep1.Page.Orientation := poLandsCAPE;
        QuickRep1.Preview;
       // frmQrGeral.Show;
      end;
  finally
    frmQrGeral.Destroy;
  end;
  {$endif}

end;

procedure TFrmExtrato.ExportapExcel1Click(Sender: TObject);
const
  Letras: array [1 .. 15] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G', 'H',
    'I', 'J', 'K', 'L', 'M', 'N', 'O');
  Incremento: integer = 45;
var
  NumLinha, NumCol, i, j, inicial_col, inicial_lin: integer;
  LinhaStr, LinhaStr1: String;

  data1, data2: TDateTime;
  Ano, Mes, Dia: word;
  igleba: integer;
  Linhas, ncol: integer;
  Pagina, LocalLinha: integer;
  LCID: integer;
  pFileName, novoFileName: OleVAriant;
  txls: string;
  velhoCursor: TCursor;
  ConteRegistros: integer;
  CanceleProcesso: Boolean;
  ponto: Tpoint;
begin
  velhoCursor := Screen.Cursor;
  ConteRegistros := 0;
  Screen.Cursor := crHourGlass;
  CanceleProcesso := false;
  ponto := GetAveCharSize(sgExtrato.Canvas);
  inicial_col := 1;
  inicial_lin := 3;
  with ExcelApplication1 do
    begin
      try
        connect;
        LCID := GetUserDefaultLCID;

        WorkBooks.add(EmptyParam, LCID);

        Linhas := inicial_lin;
        LinhaStr := inttostr(Linhas);
        NumCol := inicial_col;
        for j := 1 to sgExtrato.ColCount - 1 do
          begin
            Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
              .ColumnWidth := (sgExtrato.ColWidths[j] div ponto.x);
            INC(NumCol);
          end;

        INC(Linhas);
        LocalLinha := 0;

        LinhaStr := inttostr(Linhas);
        for i := 1 to sgExtrato.RowCount - 1 do
          begin
            // cabeçalho
            if LocalLinha = 0 then
              begin
                // titulo geral
                NumCol := 3;
                Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                  .Font.Size := 16;
                Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                  .Value2 := lbBanco.Caption;
                INC(Linhas);
                LinhaStr := inttostr(Linhas);
                // numcol := 3;
                Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                  .Font.Size := 16;
                Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                  .Value2 := 'Extrato Periodo';

                INC(Linhas);
                INC(Linhas);
                LinhaStr := inttostr(Linhas);
                // Ponha o Cabeçalho que é a linha zero do seu stringGrid
                NumCol := inicial_col;
                for j := 1 to sgExtrato.ColCount - 1 do
                  begin
                    Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                      .Value2 := sgExtrato.Cells[j, 0];
                    INC(NumCol, 1);
                  end;
                // formate a linha de cabecalho
                with Range[Letras[inicial_col] + LinhaStr,
                  Letras[NumCol] + LinhaStr] do
                  begin
                    Borders[xlDiagonalDown].LineStyle := xlNone;
                    Borders[xlDiagonalUp].LineStyle := xlNone;
                    Borders[xlEdgeTop].LineStyle := xlNone;
                    Borders[xlEdgeBottom].LineStyle := xlNone;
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
                  end;
              end;
            INC(Linhas);
            INC(LocalLinha);
            LinhaStr := inttostr(Linhas);
            NumCol := inicial_col;
            for j := 1 to sgExtrato.ColCount - 1 do
              begin
                if (j <> 4) then
                  Range[Letras[NumCol] + LinhaStr, Letras[NumCol] + LinhaStr]
                    .Value2 := sgExtrato.Cells[j, i]
                else
                  begin
                    if sgExtrato.Cells[j, i] <> '' then
                      Range[Letras[NumCol] + LinhaStr,
                        Letras[NumCol] + LinhaStr].Value2 :=
                        checkstrtofloat(trim(sgExtrato.Cells[j, i]));
                  end;
                INC(NumCol, 1);
              end;
            if (LocalLinha > Incremento) then
              begin
                // formatar bordas das celulas
                ConteRegistros := 0;
                INC(Linhas);
                LinhaStr := inttostr(Linhas);
                for NumCol := inicial_col to sgExtrato.ColCount - 1 do
                  with Range[Letras[NumCol] + inttostr(Linhas - (LocalLinha + 1)
                    ), Letras[NumCol] + LinhaStr] do
                    begin
                      Borders[xlDiagonalDown].LineStyle := xlNone;
                      Borders[xlDiagonalUp].LineStyle := xlNone;
                      With Borders[xlEdgeLeft] do
                        begin
                          LineStyle := xlContinuous;
                          Weight := xlThin;
                          ColorIndex := xlAutomatic;
                        end;
                    end;

                { numcol := 1;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value :=
                  VarArrayOf(['TOTAIS']);
                  numcol := 4;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].FormulaR1C1 :=
                  '=SUM(R[-'+inttostr(localLinha)+']C:R[-1]C)';
                  numcol := 5;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].FormulaR1C1 :=
                  '=SUM(R[-'+inttostr(localLinha)+']C:R[-1]C)';
                }
                NumCol := inicial_col;
                with Range[Letras[NumCol] + LinhaStr,
                  Letras[NumCol + (sgExtrato.ColCount - 1)] + LinhaStr] do
                  begin
                    Borders[xlDiagonalDown].LineStyle := xlNone;
                    Borders[xlDiagonalUp].LineStyle := xlNone;
                    Borders[xlEdgeTop].LineStyle := xlNone;
                    Borders[xlEdgeBottom].LineStyle := xlNone;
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
                  end;
                LocalLinha := 0;
                // Lançar as impressões digitais

                Linhas := Linhas + 5;
                LinhaStr := inttostr(Linhas);

              end;

          end;
        // no cabeçalho totais gerais
        { LinhaStr := IntToStr(1);

          numcol := 1;
          Range[Letras[numcol]+'1',Letras[numcol]+'1'].Value :=
          'TOTAIS GERAIS DA FOLHA';
          numcol := 6;
          Range[Letras[numcol]+LinhaStr,Letras[numcol+3]+LinhaStr].NumberFormat := '#.##0,00_);(#.##0,00)';

          numcol := 7;
          Range[Letras[numcol]+'1',Letras[numcol]+'1'].Value :=
          VarArrayOf([totBruto]);

          numcol := 8;
          Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value :=
          VarArrayOf([(totBruto-totLiq)]);

          numcol := 9;
          Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value :=
          VarArrayOf([totLiq]);
        }

        txls := ExtractFilePAth(ParamStr(0)) + 'Extrato_' +
        // trim(lbBanco.Caption)+
          copy(formatDataArquivo(Date), 1, 7) + '.xls';

        OpenDialog1.FileName := txls;
        if OpenDialog1.Execute then
          begin
            txls := OpenDialog1.FileName;
            if FileExists(txls) = true then
              DeleteFile(txls);
            pFileName := txls;

            ActiveWorkBook.SaveAs(pFileName, EmptyParam, EmptyParam, EmptyParam,
              false, false, xlExclusive, EmptyParam, true, EmptyParam,
              EmptyParam, EmptyParam, LCID);
          end
        else
          ActiveWorkBook.Close(false, EmptyParam, EmptyParam, LCID);

        // pFileNAme := txls;

        // ActiveWorkBook.SaveAs( PFileName,EmptyParam,EmptyParam,EmptyParam,false,false,xlExclusive,
        // EmptyPAram,true,EmptyParam,EmptyParam,LCID);
        Quit;
      finally

        Screen.Cursor := velhoCursor;

        // self.Visible := true;
        Disconnect;
      end;
    end;

end;

procedure TFrmExtrato.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := caFree;
end;

procedure TFrmExtrato.Sair1Click(Sender: TObject);
begin
  Close;
end;

procedure TFrmExtrato.FormCreate(Sender: TObject);
begin
  Reconstrua1.Click;
end;

procedure TFrmExtrato.Reconstrua1Click(Sender: TObject);
var
  saldo: double;
  i, j: integer;
  ind1, Linhas, colunas: integer;
  ponto: Tpoint;
  vetSub: TStrings;
  // adoBancos : TAdoDataSet;
begin
  // adoBancos := TAdoDataSet.Create(self );
  vetSub := PegSubCampos(frmfinan.ContaFinanceira);
  lbBanco.Caption := '';
  LbPeriodo.Caption := DataExtendida(frmfinan.Data1Fin) + '  a  ' +
    DataExtendida(frmfinan.Data2Fin);
  { dmadofinan.AtualQuery('BANCOS');
    with dmAdoFinan.QrBancos do
    begin
    // active := true;
    // Active := false;
    end;
  }
  for i := 0 to vetSub.Count - 1 do
    begin
      if (i > 0) then
        lbBanco.Caption := lbBanco.Caption + ';';
      // adoBancos := DevolveQuery('SELECT NOME_BANCO FROM BANCOS WHERE NBANCO = '+VetSub.Strings[i],dmadofinan.PATH_ESCRITOR,'',adoBancos);
      // if adoBancos.RecordCount > 0 then
      lbBanco.Caption := lbBanco.Caption + NomeDoBanco(vetSub.Strings[i]);
      // adoBancos.FieldByName('NOME_BANCO').Asstring;

    end;
  // adoBancos.Destroy;
  saldo := frmfinan.saldofinanceiro;
  with sgExtrato do
    begin
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := 4 + 2 + 1 + 1;
      // data ,doc, titular, debitoR$,Credito$, Saldo, Histo,Lanccont
      // ponto.x := 6;
      RowCount := frmfinan.QRMovFin.RecordCount;
      if RowCount < 2 then
        RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      Linhas := 0;
      Cells[colunas, Linhas] := 'Data';
      ColWidths[colunas] := 10 * ponto.x;
      INC(colunas, 1);

      Cells[colunas, Linhas] := 'Documento';
      ColWidths[colunas] := 13 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, Linhas] := 'Titular';
      ColWidths[colunas] := 40 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, Linhas] := '  Valor(R$)';
      ColWidths[colunas] := 14 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      Cells[colunas, Linhas] := completestring(Canvas, Cells[colunas, 0],
        ColWidths[colunas], false);
      INC(colunas, 1);

      Cells[colunas, Linhas] := '  Saldo(R$)';
      ColWidths[colunas] := 14 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      Cells[colunas, Linhas] := completestring(Canvas, Cells[colunas, 0],
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 40 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      Cells[colunas, Linhas] := 'Historico';
      INC(colunas, 1);

      ColWidths[colunas] := 25 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      Cells[colunas, Linhas] := 'Lanc.Contabil';
      INC(colunas, 1);

      if vetSub.Count > 1 then
        begin
          ColCount := ColCount + 1;
          ColWidths[colunas] := 5 * ponto.x;
          // Canvas.TextWidth(Cells[colunas,linhas])+4;
          Cells[colunas, Linhas] := 'Cta';
          INC(colunas, 1);
        end;

      Linhas := FixedRows;
      colunas := FixedCols;
      with frmfinan.QRMovFin do
        begin
          first;
          if not eof then
            begin
              Cells[1, Linhas] := fieldbyname('Data').asString;
              Cells[2, Linhas] := '';
              Cells[3, Linhas] := 'TRANSPORTE SDO ANTERIOR';
              Cells[5, Linhas] := completestring(Canvas,
                floattostrf(saldo, ffnumber, 14, 2), ColWidths[5], false);
              INC(Linhas, 1);
            end;
          while not(eof = true) do
            begin
              if (RowCount - 1) < Linhas then
                RowCount := Linhas + 1;

              Cells[1, Linhas] := fieldbyname('Data').asString;
              Cells[2, Linhas] := fieldbyname('Doc').asString;
              Cells[3, Linhas] := fieldbyname('Forn').asString;
              if vetSub.Indexof(trim(fieldbyname('Credito').asString)) <> -1
              then
                begin
                  Cells[4, Linhas] := completestring(Canvas,
                    floattostrf((fieldbyname('Valor').asFloat * -1), ffnumber,
                    14, 2), ColWidths[5], false);
                  saldo := saldo - fieldbyname('Valor').asFloat;
                  Cells[7, Linhas] := fieldbyname('Debito').asString;
                  if vetSub.Count > 1 then
                    Cells[8, Linhas] := fieldbyname('Credito').asString;
                end
              else
                begin
                  Cells[4, Linhas] := completestring(Canvas,
                    floattostrf(fieldbyname('Valor').asFloat, ffnumber, 14, 2),
                    ColWidths[5], false);
                  saldo := saldo + fieldbyname('Valor').asFloat;
                  Cells[7, Linhas] := fieldbyname('Credito').asString;
                  if vetSub.Count > 1 then
                    Cells[8, Linhas] := fieldbyname('Debito').asString;
                end;
              Cells[5, Linhas] := completestring(Canvas,
                floattostrf(saldo, ffnumber, 14, 2), ColWidths[5], false);

              Cells[6, Linhas] := fieldbyname('Hist').asString;

              INC(Linhas, 1);
              next;
            end;
        end;
    end;

end;

end.
