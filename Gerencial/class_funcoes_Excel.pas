unit class_funcoes_Excel;

interface

uses Windows, Messages, SysUtils, Classes, Graphics, Controls,
  ExcelXP, funcoes_conversao, funcoes_server;

type

  TExcel_RelatorioGerencial = class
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
    Setor: string;
    function Cabecalho(): integer;
    function Formate(): integer;
    function FormateLinhaCorrente(): integer;
    function LinhaProdutividade(tprod: string;
      tquant, tarea, tquant_ant, tarea_ant: double): string;
    function LinhaProduto(tprod: string; tarea: double): string;
    function LinhaParceria(tempresa, tparceiro: double): string;
    function LinhaProducao(tproducao, tarea: double): string;
    function LinhaTipoProduto(tprod: string; bulk, fino, dalton, po: double): string;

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

function TExcel_RelatorioGerencial.PinteLinha(): Boolean;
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

function TExcel_RelatorioGerencial.Cabecalho(): integer;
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

      if (Setor <> '') then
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
          := trim(Setor) + '   ' + '  (Valores em R$)';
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

constructor TExcel_RelatorioGerencial.create(oExcelApplication
  : TexcelApplication);
begin
  ExcelApplication1 := oExcelApplication;
  InicioPagina := 0;
  LocalLinha := 0;
end;

function TExcel_RelatorioGerencial.Formate(): integer;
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

function TExcel_RelatorioGerencial.FormateLinhaCorrente: integer;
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

function TExcel_RelatorioGerencial.IncLocalLinha: Boolean;
begin
  Inc(linhas);
  Inc(LocalLinha);
  result := Mudança_Pagina();
  PinteLinha();

end;


function TExcel_RelatorioGerencial.LinhaTipoProduto(tprod: string;
  bulk, fino, dalton, po: double): string;
var
  tprodutividade, antprodutividade: double;
  tunid: string;
begin
  result := '';
  if tprod <> '  1' then exit;

  if ((bulk+ fino+ dalton+ po) = 0) then
      exit;

  if bulk <> 0 then
    result := result + ' Bulk:' +
      trim(floattostrf(bulk, ffnumber, 8, 1));
  if fino <> 0 then
    result := result + ' Fino:' +
      trim(floattostrf(Fino, ffnumber, 8, 1));
  if dalton <> 0 then
    result := result + ' Dltn:' +
      trim(floattostrf(Dalton, ffnumber, 8, 1));
  if Po <> 0 then
    result := result + ' Po:' +
      trim(floattostrf(Po, ffnumber, 5, 1));


end;



function TExcel_RelatorioGerencial.LinhaProdutividade(tprod: string;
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
    //if tprod = '  1' then
    //  tprodutividade := TransfUnid(tquant, true) / tarea
   // else
      tprodutividade := tquant / tarea;
  end;
  if (tarea_ant <> 0) and (tquant_ant <> 0) and (tarea_ant = tarea) then
  begin
   // if tprod = '  1' then
    //  antprodutividade := TransfUnid(tquant_ant, true) / tarea_ant
    //else
      antprodutividade := tquant_ant / tarea_ant;
  end;

  if (tprodutividade = 0) and (antprodutividade = 0) then
    exit;
  if tprod <> '  1' then
    tunid := trim(ProdutoUnid(tprod))
  else
    tunid := 'Kg';//'@';

  result := '[' + tunid + '/Ha]  Safra '; // tunid+'/Ha';

  if antprodutividade <> 0 then
    result := result + '  Ant.:' +
      trim(floattostrf(antprodutividade, ffnumber, 9, 1));

  if tprodutividade <> 0 then
    result := result + '  Atual:' +
      trim(floattostrf(tprodutividade, ffnumber, 9, 1));

end;

function TExcel_RelatorioGerencial.LinhaProduto(tprod: string;
  tarea: double): string;
var
  tunid: string;
begin
  result := '';
  result := trim(ProdutoDesc(tprod));
  if tprod <> '  1' then
    tunid := trim(ProdutoUnid(tprod))
  else
    tunid := 'Kg';//'@';

  result := result + '( ' + tunid + ' )';

end;

function TExcel_RelatorioGerencial.LinhaStr: string;
begin
  result := Inttostr(linhas);
end;

function TExcel_RelatorioGerencial.Mudança_Pagina: Boolean;
begin
  result:=false;
  if LocalLinha >= incremento then
  begin
    incremento := fatorincremento + 1; // 38;
    Formate();
    LocalLinha := 0;
    InicioPagina := linhas + 1;
    Cabecalho();
    result := true;
  end;
end;

function TExcel_RelatorioGerencial.LinhaProducao(tproducao,
  tarea: double): string;
var
  tunid: string;
begin
  result := '';

  result := 'Produção:' + trim(floattostrf(tproducao, ffnumber, 9, 1));

  if (tarea <> 0) then
  begin
    result := result + '  Area:' +
      trim(floattostrf(tarea, ffnumber, 7, 3)) + 'Ha';
  end;

end;

function TExcel_RelatorioGerencial.LinhaParceria(tempresa,
  tparceiro: double): string;
var
  tunid: string;
begin
  result := '';
  if tparceiro <> 0 then
  begin
    result := result + '  Empresa:' +
      trim(floattostrf(tempresa, ffnumber, 8, 1));
    result := result + '  Parceria:' +
      trim(floattostrf(tparceiro, ffnumber, 8, 1));
  end;
end;

end.
