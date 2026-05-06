unit FSelCompleto;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Buttons, OleServer, StdCtrls, Mask, ExtCtrls,//Funcoes, funcoesFiltro,funcoesPesq,
   Db, ADODB, Excel2000, variants, funcoes_aprop, ExcelXP,funcoes_server,
  funcoes_conversao,funcoes_parceria;


type
  TFrm2SelCompleto = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    medDataDe: TMaskEdit;
    spExcel: TSpeedButton;
    ExcelApplication1: TExcelApplication;
    sbExcel2: TSpeedButton;
    medDataAte: TMaskEdit;
    Label2: TLabel;
    cbSetores: TComboBox;
    OpenDialog1: TOpenDialog;
    rgRelatorio: TRadioGroup;
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    //procedure sbExcel2Click(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure sbExcel2Click(Sender: TObject);
  private
    { Private declarations }
    Function Previsto:Boolean;
    Function Prev_Real:Boolean;
    function PreenchaPrecMedio(data1,data2:Tdate;tprod:string): double;
  public
    { Public declarations }
  end;

   NovoObj = class(TObject)
    cod : string;
  end;

  TTotais = class(TObject)
    VLRR_A: double;
    VLRR: double;
    QUANTR_A: double;
    QUANTR: double;
    VLRP_A: double;
    VLRP: double;
    QUANTP_A: double;
    QUANTP: double;
  end;


  TAcao = record
     Quant  : double;
     Valor  : double;
     CodSer : string;
  end;

    XModelo = record
     Acoes : array of TAcao;
     Modelo : string;
     TamAcoes : Integer;
     Quant  : double;
     Valor  : double;
  end;

  XCentro = record
     Modelos : array of XModelo;
     Centro : string;
     TamMod : integer;
     Quant  : double;
     Valor  : double;
  end;


  XSetor = record
     Centros : array of XCentro;
     Setor : string;
     TamCentro : integer;
     Quant  : double;
     Valor  : double;
  end;

  XGeral = record
     VetSetores : array of XSetor;
  end;



//  function CargaTrabalho(Data2:TDateTime;IncluiServ:Boolean):TGeral;

var
  Frm2SelCompleto: TFrm2SelCompleto;

implementation

uses u_dmadofinan;//DmTrabalho;

{$R *.DFM}

procedure TFrm2SelCompleto.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
 Action := CaFree;
end;



procedure TFrm2SelCompleto.sbExcel2Click(Sender: TObject);
begin
if (rgRelatorio.ItemIndex = 0) or (rgRelatorio.ItemIndex = 1) then
begin
  Previsto
end else
if (rgRelatorio.ItemIndex = 2) then
begin
  Prev_Real;
end;


end;






Function TFrm2SelCompleto.Previsto:Boolean;
const
Letras : array[1..20] of char = ('A','B','C','D','E','F','G','H','I','J',
                                  'K','L','M','N','O','P','Q','R','S','T');


function PinteLinha(indset,linhas,fim:integer):boolean;
var
linhastr : string;
inicio : Integer;
begin
linhastr := inttostr(linhas);
inicio := 1;
if fim = 0 then
   fim := 12;

with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 if ((linhas mod 2) = 0) then
 with Range[Letras[1]+LinhaStr,Letras[fim]+LinhaStr].Interior do
 begin
   ColorIndex := 15;
   Pattern := xlSolid;
 end;
end;
result := true;
end;


function Cabecalho(linhas,indset:integer):Integer;
var
NumCol,inicio,fim, i : Integer;
LinhaStr : string;
begin
result := 0;

inicio := 1;
fim := 12;

with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 begin
    Inc(linhas);
    LinhaStr := IntToStr(linhas);
    if ((linhas mod 2) = 0) then
    with Range[Letras[inicio]+LinhaStr,Letras[fim]+LinhaStr].Interior do
    begin
        ColorIndex := 15;
        Pattern := xlSolid;
    end;
    numcol := 2;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '  PRODUÇÃO ';

    numcol := 3;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '  PARCERIA ';

    numcol := 4;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   ' RECEITAS  ';

    numcol := 5;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '        TRABALHADORES RURAIS';
    numcol := 8;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   INSUMOS ';
    numcol := 9;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               'SERV. TERC.';
    numcol := 10;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               ' MAQ.EQUIP.';
    numcol := 11;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '    RATEIOS';


    numcol := 12;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '      SALDO';

    numcol := 2;
    with Range[Letras[numcol]+LinhaStr,Letras[fim+1]+LinhaStr].Font do
    begin
        Name := 'Arial';
        Bold := true;
        Size := 7;
    end;

    Inc(linhas);
    LinhaStr := IntToStr(linhas);
    if ((linhas mod 2) = 0) then
    with Range[Letras[inicio]+LinhaStr,Letras[fim]+LinhaStr].Interior do
    begin
        ColorIndex := 15;
        Pattern := xlSolid;
    end;
    numcol := 2;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               ' (Quant.)';
     numcol := 3;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               ' (Quant.)';

    numcol := 4;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)  ';


    numcol := 5;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '     Açoes';
     numcol := 6;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   Valor(R$)';
     numcol := 7;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '    P.Médio';
     numcol := 8;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)';
     numcol := 9;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)';
     numcol := 10;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)';
     numcol := 11;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)';

     numcol := 12;
     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
               '   (R$)';


     numcol := 2;
     with Range[Letras[numcol]+LinhaStr,Letras[numcol+fim-1]+LinhaStr].Font do
     begin
         Name := 'Arial';
         Bold := true;
         Size := 8;
     end;

     with Range[Letras[numcol]+LinhaStr,Letras[numcol+fim-1]+LinhaStr] do
         horizontalAlignment := xlRight;

     Inc(linhas);
     LinhaStr := IntToStr(linhas);
     PinteLinha(indset,linhas,12);

 end;
end;
result := linhas;
end;



function Formate(Linhaini,incLinha,colIni,IncCol,IndSet:Integer):Integer;
var
NumCol : Integer;
LinhaStr, LinhaStr2 : string;
begin
result := 0;
LinhaStr := IntToStr(LinhaIni);
LinhaStr2 := IntToStr(LinhaIni+IncLinha+1);

with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 begin
   numcol := ColIni;
   // primeira coluna

   For numcol := 1 to 4 do
   with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;


   with Range[Letras[5]+LinhaStr,Letras[7]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;
   For numcol := 8 to (inccol - 1) do
   with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;
 end;
end;
end;

function LinhaProdutividade(tprod:string;tquant,tarea,tquant_ant,tarea_ant:double):string;
var
tprodutividade, antprodutividade : double;
tunid : string;
begin
  result := '';
  tprodutividade := 0;
  antprodutividade := 0;
  if (tarea <> 0 ) and ( tquant <> 0) then
  begin
     if tprod = '  1' then
        tprodutividade := TransfUnid(tquant,true)/tarea
     else
       tprodutividade := tquant/tarea;
  end;
  if (tarea_ant <> 0) and (tquant_Ant <> 0) then
  begin
      if tprod = '  1' then
         antprodutividade := TransfUnid(tquant_ant,true)/tarea_ant
      else
         antprodutividade := tquant_ant/tarea_Ant;
  end;

  if (tprodutividade = 0) and (antprodutividade = 0) then exit;
  if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
  else  tunid := '@';

  result := '['+tunid+'/Ha]' ; // tunid+'/Ha';

  if antprodutividade <> 0 then
      result := result+ '  Safra Ant.:'+trim(floattostrf(antprodutividade,ffnumber,9,2));

   if tprodutividade <> 0 then
      result := result+ '  Atual:'+trim(floattostrf(tprodutividade,ffnumber,9,2));


end;

function LinhaProduto(tprod:string;tarea:double):string;
var
tunid : string;
begin
  result := '';
  result := trim(ProdutoDesc(tprod));
  if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
     else  tunid := '@';

  result := result + '( '+tunid+' )';

{  if (tarea <> 0 )  then
  begin
     result := result+ '   Area:'+trim(floattostrf(tarea,ffnumber,9,3))+ 'Ha';
  end;}
end;
function LinhaProducao(tproducao,tarea:double):string;
var
tunid : string;
begin
  result := '';

  result := 'Produção:'+trim(floattostrf(tproducao,ffnumber,9,2));
 { if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
     else  tunid := '@';

  result := result + '( '+tunid+' )';}

  if (tarea <> 0 )  then
  begin
     result := result+ '   Area:'+trim(floattostrf(tarea,ffnumber,9,3))+ 'Ha';
  end;


end;



var
Linhas,NumLinha, NumCol : Integer;
LinhaStr,LinhaMod, LinhaSet, LinhaCentro, tdescCentro, tdescSetor, tsetor : String;
data1,data2,dataparc : TDateTime;

LCID : Integer;
pFileName : OleVAriant;
NumSheet : IDispatch;
txls : string;
velhoCursor : TCursor;
Geral : XGeral;
i,tamSet,indSet,indCentro,indNum, indCod : Integer;
tnomeplan, tliteral : string;
oPlanilha : TExcelWorksheet;
ListaSoma, LSomaCentro,Servicos : TStrings;
Ano,Mes,Dia : word;
contServ : integer;
tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod : string;
oRelGerencial : TGerencialRelat;
totInsumos, totsaldo : double;
LocalLinha,Incremento , InicioPagina: integer;
oQuery, QrMov : TAdoDataSet;
tabelaRelatorio, prefixoexcel, titulorel : string;
tipoprod : boolean;
strmov,str : string;
begin

result := false;

if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
begin
   try
     Data1 := StrToDate(medDatade.Text);
     Data2 := StrToDate(medDataaTE.Text);
   except
     ShowMessage('Informe Periodo Incorreto');
     exit;
   end;
   if data1 > data2 then
   begin
     ShowMessage('Informe Periodo Incorreto');
     exit;
   end;
end
else
begin
  ShowMessage('Informe Periodo Completo');
  exit;
end;

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;

if rgRelatorio.ItemIndex = 0 then
begin
  oRelGerencial := TGerencialRelat.Create(self);
  oRelGErencial.Data1Fin := Data1;
  oRelGErencial.Data2Fin := Data2;
  oRelGerencial.AbreGerencialRelatorio;
  tabelaRelatorio := 'PROVREL2';
  prefixoexcel := 'CDIRETO';
  tituloRel :=  'Relatório Custos Economicos Diretos';
  dataparc := DATA2;
end
else
if rgRelatorio.ItemIndex = 1  then
begin
  oRelGerencial := TGerencialRelat.Create(self);
  oRelGErencial.Data1Fin := Data1;
  oRelGErencial.Data2Fin := Data2;
  oRelGerencial.AbrePrevisaoRelatorio;
  tabelaRelatorio := 'PREVREL2';
  prefixoexcel := 'Previsao';
  tituloRel :=  'Relatório Previsão Custos Diretos';
  dataparc := DATA1;
end
else

begin
 Screen.Cursor := velhocursor;
 exit;
end;

oQuery := TAdoDataSet.Create(self);
QrMov := TAdoDataSet.Create(self);

if tsetor <> '' then
   prefixoexcel := prefixoexcel+'_Setor'+tsetor+'_';

{try
with oQuery do
begin
   active := false;
   DataBaseName := 'DBESCRITOR';
   Params.Clear;
   Params.CreateParam(ftString,'PSETOR',ptunKnown);

   With SQL do
   begin
      Clear;
      Add('SELECT SETOR, PROD, SUM(SAIDA) as Saida,SUM(QUANT) as Quant,SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 ');
      Add('  FROM  '+ tabelarelatorio);
      Add(' where ( SETOR = :PSETOR)');
      Add(' and (PROD <> '''') ');
      Add(' group by Setor,PROD');
      Add(' order by Setor,PROD');
   end;
   prepare;
end;
except
 oquery.Destroy;
 orelGerencial.Destroy;
 ShowMessage('Erro na Soma Produtos');
 exit;
end;
 }
{try
 with QrMov do
 begin
   active := false;
   DataBaseName := 'DBESCRITOR';
   Params.Clear;
   if trim(tsetor) <> '' then
      Params.CreateParam(ftString,'PSETOR',ptunKnown);
   With SQL do
   begin
     Clear;
     Add('SELECT SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER,  SUM(SAIDA) as Saida,SUM(QUANT) as Quant,SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 ');
     Add('  FROM '+ tabelaRelatorio);

     Add(' where ( ICODSER <> 99)');   // icodser = 8 -> producao ;icodser = 99 significa dados de produtividade
     if  tsetor <> '' then
        Add('and ( SETOR = :PSETOR)');
     Add(' group by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER ');
     Add(' order by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER  ');
   end;
   prepare;
 end;
except
 Qrmov.Destroy;
 oquery.Destroy;
 orelGerencial.Destroy;
 ShowMessage('Erro na Tabela Provisória');
 exit;
end;
     }





with ExcelApplication1   do
begin

 ListaSoma := TStringList.Create;
 LSomaCentro := TStringList.Create;
 LSomaCentro.Clear;
 connect;


 try

  LCID := GetUserDefaultLCID;

 // Visible[LCID]:=true;
  WorkBooks.Add(EmptyParam,LCID);


     strmov :='SELECT SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER,  SUM(SAIDA) as Saida,SUM(QUANT) as Quant,SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 '+
     '  FROM '+ tabelaRelatorio +
      ' where ( ICODSER <> 99)';   // icodser = 8 -> producao ;icodser = 99 significa dados de produtividade
     if  tsetor <> '' then
        strmov := strmov + ' and ( SETOR = '''+tsetor+''') ';
     strmov := strmov + ' group by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER '+
        ' order by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER  ';

    QrMov := DevolveQuery(strmov,dmadofinan.PATH_ESCRITOR,'',QrMov);

    indset := 0;
 with QrMov do
 begin

    while not eof do
    begin
      tsetAtual := FieldbyName('SETOR').asString;
      if Sheets.Get_Count < (indSet+1) then
        Sheets.Add(EmptyParam,EmptyPAram,1,emptyParam,LCID);
       while not eof and (tsetAtual = FieldbyName('SETOR').asString) do
            QrMov.Next;
      INC(indset,1);
    end;
 end;



 with QrMov do
 begin
  //if  tsetor <> '' then   ParambyName('PSETOR').AsString := tsetor;

  //Active := true;
  first;
  indset := 1;
  while not eof do
  begin
   with ActiveWorkBook.Sheets[indset] as _workSheet do
   begin
    PageSetUp.Orientation := xlLandscape;
    PageSetUp.LeftMargin := InchesToPoints((0.393700787401575)/2);
    PageSetUp.RightMargin :=InchesToPoints((0.393700787401575)/2);
    PageSetUp.TopMargin :=  InchesToPoints(0.511811023622047);
    PageSetUp.BottomMargin:=InchesToPoints(0.511811023622047);

    ListaSoma.Clear;

    linhas := 2;
    LinhaStr := IntToStr(linhas);
    // tamanho da 1.coluna
    numcol := 1;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].ColumnWidth := 35;

          // tamanho das colunas numericas
    inc(numCol);
    Range[Letras[numcol]+LinhaStr,Letras[numcol+11]+LinhaStr].ColumnWidth := 9;

    //Titulo da Empresa
    linhas := 1;
    LinhaStr := IntToStr(linhas);
    numcol := 1;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
         'M.Libanio Agricola S.A.';
    with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       size := 12;
    end;

    // Titulo do Relatorio e Periodo
    INC(Linhas);
    LinhaStr := IntToStr(linhas);
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := titulorel;

    numcol := 3;

    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
         'Periodo:'+DataExtendida(Data1) + '  a  '+ DataExtendida(Data2);
    with Range[Letras[1]+LinhaStr,Letras[numcol]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       Size := 10;
    end;


    linhas := 3;
    Incremento := 36;

    InicioPagina := linhas+1;
    linhas := Cabecalho(linhas,indset);
    LocalLinha := 0;

    numcol := 1;
    LinhaStr := IntToStr(linhas);
    tdescSetor := SetorDesc(FieldbyName('Setor').AsString);
    if tdescSetor = '' then
        tdescSetor := 'Falta_Setor_'+trim(FieldbyName('Setor').AsString);
    with Range[Letras[numcol]+LinhaStr,Letras[numcol+11]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       Size := 8;
    end;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=   tdescSetor + '  (Resumo em R$)';
    Name := Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2;
    linhaSet := LinhaStr;


    // Coloca os valores da producao para o setor
 ///   oQuery.ParambyName('PSETOR').asString := fieldbyName('SETOR').asString;
  ///  oQuery.active := true;

    str :='SELECT SETOR, PROD, SUM(SAIDA) as Saida,SUM(QUANT) as Quant,SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 '+
      '  FROM  '+ tabelarelatorio +
    ' where ( SETOR = '''+fieldbyName('SETOR').asString+''') '+
      ' and (PROD <> '''') ' +
      ' group by Setor,PROD'+
      ' order by Setor,PROD';

   oQuery := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',oQuery);

    if oQuery.RecordCount > 0 then
    begin
     oQuery.First;
     while not oQuery.Eof do
     begin
        Inc(linhas);
        Inc(LocalLinha);
        LinhaStr := IntToStr(linhas);
        PinteLinha(indset,linhas,0);
        numcol:= 1;
        with Range[Letras[numcol]+LinhaStr,Letras[numcol+2]+LinhaStr].Font do
        begin
          Name := 'Arial';
          Bold := true;
          Size := 8;
         // colorIndex := 32;
        end;
        Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := LinhaProduto(oQuery.FieldbyName('PROD').asString,0);

        Inc(linhas);
        Inc(LocalLinha);
        LinhaStr := IntToStr(linhas);
        PinteLinha(indset,linhas,0);
        numcol:= 1;
        with Range[Letras[numcol]+LinhaStr,Letras[numcol+2]+LinhaStr].Font do
        begin
          Name := 'Arial';
          Bold := true;
          Size := 8;
//          colorIndex := 32;
        end;
        if oQuery.FieldbyName('PROD').asString <> '  1' then
        begin
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
             LinhaProducao((oQuery.FieldbyName('Saida').asFloat+oQuery.FieldbyName('QUANT').asFloat),oQuery.FieldbyName('AREA').asFloat);
        end
        else
        begin
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
             LinhaProducao(TransfUnid((oQuery.FieldbyName('Saida').asFloat+oQuery.FieldbyName('QUANT').asFloat),true),oQuery.FieldbyName('AREA').asFloat);

        end;


        numcol := 2;
        Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';

        numcol := 3;
        Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';

        if oQuery.FieldbyName('PROD').asString <> '  1' then
        begin
            numcol := 2;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   oQuery.FieldbyName('Saida').asFloat;
            numcol := 3;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                  oQuery.FieldbyName('QUANT').asFloat;  // parcela do parceiro
        end
        else
        begin
            numcol := 2;
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   TransfUnid(oQuery.FieldbyName('Saida').asFloat,true);
             numcol := 3;
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                   TransfUnid(oQuery.FieldbyName('QUANT').asFloat,true);  // parcela do parceiro


        end;

        tliteral := LinhaProdutividade(oQuery.FieldbyName('PROD').asString,
                             oQuery.FieldbyName('Saida').asFloat + oQuery.FieldbyName('Quant').asFloat,oQuery.FieldbyName('Area').asFloat,
                            oQuery.FieldbyName('PROD_ANT1').asFloat,oQuery.FieldbyName('Area_Ant1').asFloat);
        if tliteral <> '' then
        begin
           Inc(linhas);
           Inc(LocalLinha);
           LinhaStr := IntToStr(linhas);
           PinteLinha(indset,linhas,12);
           numcol := 1;
           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := tliteral;
           with Range[Letras[numcol]+LinhaStr,Letras[numcol+1]+LinhaStr].Font do
           begin
              Name := 'Arial';
              Size := 8;
           end;
        end;

        oQuery.Next;
     end;
    end;

    Inc(linhas);
    Inc(LocalLinha);
    LinhaStr := IntToStr(linhas);
    PinteLinha(indset,linhas,12);

    LSomaCentro.Clear;
    tsetAtual := FieldbyName('SETOR').asString;

    while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof do
    begin
      numcol := 1;
      Inc(linhas);
      Inc(Locallinha);
      if LocalLinha  >= Incremento then
      begin
         INCREMENTO := 37;
         Formate(InicioPagina,LocalLinha,1,13,indset);
         LocalLinha := 0;
         Inc(linhas,1);
         InicioPagina := Linhas+1;
         Linhas := Cabecalho(Linhas,indset);
      end;

      LinhaStr := IntToStr(linhas);
      PinteLinha(indset,linhas,12);
      linhaCentro := LinhaStr;

      with Range[Letras[numcol]+LinhaStr,Letras[numcol+12]+LinhaStr].Font do
      begin
         Name := 'Arial';
         Bold := true;
         Size := 8;
      end;
      Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
         FieldbyName('CENTRO').asString + ' - '+ GlebaDesc(FieldbyName('CENTRO').asString);

      tcentro := FieldbyName('CENTRO').asString;
      while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
        and  (tcentro = FieldbyName('CENTRO').asString)  do
      begin
         numcol := 1;
         Inc(linhas);
         Inc(LocalLinha);
         if LocalLinha >= Incremento then
         begin
            INCREMENTO := 37;
            Formate(InicioPagina,LocalLinha,1,13,indset);
            LocalLinha := 0;
            Inc(linhas,1);
            InicioPagina := Linhas+1;
            Linhas := Cabecalho(Linhas,IndSet);
         end;
         LinhaStr := IntToStr(linhas);
         PinteLinha(indset,linhas,12);

         linhaMod := LinhaStr;
         numcol := 1;
         if trim(FieldByName('NUM_MOD').asString) <> '' then
         begin
           with Range[Letras[numcol]+LinhaStr,Letras[numcol+11]+LinhaStr].Font do
           begin
              Name := 'Arial';
              Bold := TRUE;
              Size := 8;
           end;
           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 :=
                       '     '+'   '+ ModeloDesc(FieldbyName('NUM_MOD').asString)
         end
         else

         begin
            with Range[Letras[numcol]+LinhaStr,Letras[numcol+2]+LinhaStr].Font do
            begin
              Name := 'Arial';
              Bold := TRUE;
              Size := 8;
            end;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := '        '+LinhaProduto(FieldbyName('PROD').asString,FieldbyName('AREA').asFloat);
            Inc(linhas);
            Inc(LocalLinha);
            LinhaStr := IntToStr(linhas);
            PinteLinha(indset,linhas,12);
            numcol:= 1;
            with Range[Letras[numcol]+LinhaStr,Letras[numcol+2]+LinhaStr].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 8;
            end;
            if FieldbyName('PROD').asString <> '  1' then
            begin
                Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := '        '+LinhaProducao((FieldbyName('Saida').asFloat+FieldbyName('QUANT').asFloat),FieldbyName('AREA').asFloat);
            end
            else
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2 := '        '+LinhaProducao(TransfUnid((FieldbyName('Saida').asFloat+FieldbyName('QUANT').asFloat),true),FieldbyName('AREA').asFloat);
            end;


            numcol := 2;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
            numcol := 3;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
            numcol :=2;
            if FieldbyName('PROD').asString <> '  1' then
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       FieldbyName('Saida').asFloat;
               numcol := 3;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       FieldbyName('QUANT').asFloat;  // parcela do parceiro
            end
            else
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(FieldbyName('Saida').asFloat,true);
               numcol := 3;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     TransfUnid(FieldbyName('QUANT').asFloat,true);  // parcela do parceiro
            end;

         end;
         tipoProd := false;
         tnumMod := FieldbyName('NUM_MOD').asString+FieldbyName('PROD').asString;
         while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
              and  (tcentro = FieldbyName('CENTRO').asString) and (tnumMod = FieldbyName('NUM_MOD').asString+FIELDBYNAME('PROD').AsString) do
            begin

              if ( trim(fieldbyName('NUM_MOD').asString) <> '')   then
              begin
                 Inc(linhas);
                 Inc(LocalLinha);
                 if LocalLinha >= Incremento then
                 begin
                   INCREMENTO := 37;
                   Formate(InicioPagina,LocalLinha,1,13,indset);
                   LocalLinha := 0;
                   Inc(linhas,1);
                   InicioPagina := Linhas+1;
                   Linhas := Cabecalho(Linhas,Indset);
                 end;

                 LinhaStr := IntToStr(linhas);
                 PinteLinha(indset,linhas,12);

               numcol := 1;
               with Range[Letras[numcol]+LinhaStr,Letras[numcol+12]+LinhaStr].Font do
               begin
                  Name := 'Arial';
                  Size := 8;
               end;


               for numCol := 4 to 6 do
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
               numcol :=7;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00000_);_(* (#.##0,00000);_(* ""-""??_);_(@_)';
               for numCol := 8 to 12 do
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';


               numcol := 1;

               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '       '+
                           '        ' +ServicoDesc(fieldbyName('CodSer').asString);
               tcodser := FieldbyName('CODSER').asString;
               totinsumos := 0;
               totsaldo := 0;
               while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
                   and  (tcentro = FieldbyName('CENTRO').asString) and (tnumMod = FieldbyName('NUM_MOD').asString)
                   and (tcodser = FieldbyName('CODSER').asString) do
               begin
                  totsaldo := totsaldo + FieldbyName('saida').asFloat;
                  if fieldbyname('ICODSER').asinteger = 1 then
                  begin
                     numcol :=5;
                     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     FieldbyName('Quant').asFloat;
                     numcol := 6;
                     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     FieldbyName('saida').asFloat;

                     if FieldbyName('Quant').asFloat > 1 then
                     begin
                       numcol := 7;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                         checkstrtofloat( floattostrf((FieldbyName('sAIDA').asFloat/
                          FieldbyName('Quant').asFloat),ffNumber,13,5)) ;
                     end;
                  end
                  else if (fieldbyname('ICODSER').asinteger = 2) or (fieldbyname('ICODSER').asinteger = 3) then
                  begin
                     totinsumos := totInsumos + FieldbyName('saida').asFloat;
                  end
                  else if fieldbyname('ICODSER').asinteger = 4 then
                  begin
                    numcol := 9;
                    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      FieldbyName('saida').asFloat;
                  end else if fieldbyname('ICODSER').asinteger = 5 then
                  begin
                    numcol := 10;
                    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     FieldbyName('saida').asFloat;
                  end else if fieldbyname('ICODSER').asinteger = 11 then  //valores rateio db e cr
                  begin
                    numcol := 11;
                    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      FieldbyName('saida').asFloat;
                  end
                  else if fieldbyname('ICODSER').asinteger = 21 then    // valores receitas
                  begin
                    numcol := 4;
                    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      FieldbyName('saida').asFloat;
                  end;
                  QrMov.next;
               end;
               if totinsumos <> 0 then
               begin
                  numcol := 8;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   totinsumos;
                  totInsumos := 0;
               end;
               if totSaldo <> 0 then
               begin
                  numcol := 12;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   totSaldo;
                  totSaldo := 0;
               end;
            end
            else
            begin

               tliteral := LinhaProdutividade(QrMov.FieldbyName('PROD').asString,
                            QrMov.FieldbyName('Saida').asFloat +  QrMov.FieldbyName('Quant').asFloat,QrMov.FieldbyName('Area').asFloat,
                            QrMov.FieldbyName('PROD_ANT1').asFloat,QrMov.FieldbyName('Area_Ant1').asFloat);
               if tliteral <> '' then
               begin
                  Inc(linhas);
                  Inc(LocalLinha);
                  if LocalLinha >= Incremento then
                  begin
                     INCREMENTO := 37;
                     Formate(InicioPagina,LocalLinha,1,13,indset);
                     LocalLinha := 0;
                     Inc(linhas,1);
                     InicioPagina := Linhas+1;
                     Linhas := Cabecalho(Linhas,Indset);
                  end;
                  LinhaStr := IntToStr(linhas);
                  PinteLinha(indset,linhas,12);
                  numcol := 1;
                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '        '+tliteral;
                  with Range[Letras[numcol]+LinhaStr,Letras[numcol+1]+LinhaStr].Font do
                  begin
                    Name := 'Arial';
                    Size := 8;
                  end;
               end;
               if QrMOv.FieldByName('QUANT').asFloat <> 0 then
               begin
                  Inc(linhas);
                  Inc(LocalLinha);
                  if LocalLinha >= Incremento then
                  begin
                     INCREMENTO := 37;
                     Formate(InicioPagina,LocalLinha,1,13,indset);
                     LocalLinha := 0;
                     Inc(linhas,1);
                     InicioPagina := Linhas+1;
                     Linhas := Cabecalho(Linhas,Indset);
                  end;
                  LinhaStr := IntToStr(linhas);
                  PinteLinha(indset,linhas,12);

                  numcol := 1;

                  Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      '        ' +'Parceiro:'+ParceiroPelaGleba(fieldbyName('Centro').Asstring,(DataParc-5));

                  with Range[Letras[numcol]+LinhaStr,Letras[numcol+2]+LinhaStr].Font do
                  begin
                    Name := 'Arial';
                    Size := 8;
                  end;
               end;
               QrMov.next;
            end;

           end;
           numcol := 2;
           contserv := strtoint(linhaMod) - strtoint(linhaCentro);
           if linhaMod <> linhaStr then
           begin
              numcol := 4;
              Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';

              numcol := 6;
              Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';

              for numcol := 8 to 12 do
                Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';

              LSomaCentro.Add('R['+inttostr(contserv)+']C');

              contServ := Linhas - strtoint(linhaMod);
              numcol := 4;
              Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';
              numcol := 6;
              Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';


              for numcol := 8 to 12 do
                Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                         '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';

           //   contserv := strtoint(linhaMod) - strtoint(linhaSet);
           //   ListaSoma.Add('R['+inttostr(contserv)+']C');

           end;
       end;
       numcol := 2;
       contserv := strtoint(linhaCentro) - strtoint(linhaSet);
       if (linhaCentro <> linhaStr) and (LsomaCentro.Count > 0) then
       begin
           tcampo := '=SUM(';
           for i := 0 to (LSomaCentro.Count - 1) do
           begin
             if i <> 0 then
               tcampo := tcampo + '+';
             tcampo := tcampo + LSomaCentro.Strings[i];
           end;
           tcampo := tcampo + ')';
           numcol := 4;
           Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
            tcampo;
           numcol := 6;
           Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
            tcampo;
           for numcol := 8 to 12 do
             Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
              tcampo;

           contserv := strtoint(linhaCentro) - strtoint(linhaSet);
           ListaSoma.Add('R['+inttostr(contserv)+']C');

           LSomaCentro.Clear;
           Inc(linhas);
           Inc(LocalLinha);
           if LocalLinha >= Incremento then
           begin
               INCREMENTO := 37;
               Formate(InicioPagina,LocalLinha,1,13,indset);
               LocalLinha := 0;
               Inc(linhas,1);
               InicioPagina := linhas+1;
               Linhas := Cabecalho(Linhas,indset);
           end;
           LinhaStr := IntToStr(linhas);
           PinteLinha(indset,linhas,12);
       end;
     end;
     if LSomaCentro.Count > 0 then
     begin
       tcampo := '=SUM(';
       for i := 0 to (LSomaCentro.Count - 1) do
       begin
          if i <> 0 then
             tcampo := tcampo + '+';
          tcampo := tcampo + LSomaCentro.Strings[i];
       end;
       tcampo := tcampo + ')';
       numcol := 4;
       Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
           tcampo;

       numcol := 6;
       Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
           tcampo;
       for numcol := 8 to 12 do
         Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
           tcampo;
       contserv := strtoint(linhaCentro) - strtoint(linhaSet);
       ListaSoma.Add('R['+inttostr(contserv)+']C');

       LSomaCentro.Clear;
       tcampo := '';
     end;
     if ListaSoma.Count > 0 then
     begin
       tcampo := '=SUM(';
       for i := 0 to (ListaSoma.Count - 1) do
       begin
          if i <> 0 then
             tcampo := tcampo + '+';
          tcampo := tcampo + ListaSoma.Strings[i];
       end;
       tcampo := tcampo + ')';
       numcol := 4;
       Range[Letras[numcol]+LinhaSet,Letras[numcol]+LinhaSet].FormulaR1C1 :=
           tcampo;

       numcol := 6;
       Range[Letras[numcol]+LinhaSet,Letras[numcol]+LinhaSet].FormulaR1C1 :=
           tcampo;
       for numcol := 8 to 12 do
       Range[Letras[numcol]+LinhaSet,Letras[numcol]+LinhaSet].FormulaR1C1 :=
           tcampo;

       ListaSoma.Clear;
       tcampo := '';
     end;
    end;
    if LocalLinha > 0 then    Formate(InicioPagina,LocalLinha+1,1,13,indset);
    Inc(indSet,1);
   end;


  end;


  txls :=   ExtractFilePAth(ParamStr(0))+prefixoExcel+
          Copy(formatDataArquivo(strTodate(medDataDe.text)),1,7)+'_a_'+Copy(formatDataArquivo(strTodate(medDataAte.text)),1,7)+'.xls';
  oPenDialog1.FileName := txls;
  if OpenDialog1.Execute then
  begin
    txls :=  oPenDialog1.FileName;
    if FileExists(txls) = true then   DeleteFile(txls);
    pFileNAme := txls;
    ActiveWorkBook.SaveAs(PFileName,EmptyParam,EmptyParam,EmptyParam,false,false,xlExclusive,
            EmptyPAram,true,EmptyParam,EmptyParam,EmptyParam,LCID);
  end
  else
     ActiveWorkBook.Close(false,EmptyParam,EmptyParam,LCID);
  Quit;


  finally

    ListaSoma.Free;
    LSomaCentro.Free;
    Disconnect;
    Screen.Cursor := VelhoCursor;
  end;
END;
//oQuery.Active := false;
oQuery.Destroy;
//QrMov.Active := false;
QrMov.Destroy;

oRelGerencial.TableProv.Active := false;
oRelGerencial.Destroy;
result := true;

end;




procedure TFrm2SelCompleto.cbSetoresEnter(Sender: TObject);
var
guarde : NovoObj;
begin
with Sender as TComboBox do
begin
   if (Items.Count > 0) then EXIT;

   with dmadofinan.QrSetores do begin
     filtered := false;
     first;
     while not eof do
     begin
       {if not (fieldbyName('FIM').isnull) then
       begin
         next;
         continue;
       end;
       if (fieldbyName('DESC').isnull) then
       begin
         next;
         continue;
       end;}
       guarde := NovoObj.Create;
       guarde.Cod := fieldbyName('COD').AsString;
       Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DESC').asString,guarde);
       next;
     end;
   end;
end;


end;


function TFrm2SelCompleto.Prev_Real:Boolean;
const
Letras : array[1..20] of char = ('A','B','C','D','E','F','G','H','I','J',
                                  'K','L','M','N','O','P','Q','R','S','T');


function PinteLinha(indset,linhas:integer):boolean;
var                              
linhastr : string;
inicio,fim, i : Integer;
begin
linhastr := inttostr(linhas);
inicio := 1;
if fim = 0 then
   fim := 7;
with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 if ((linhas mod 2) = 0) then
 with Range[Letras[inicio]+LinhaStr,Letras[fim]+LinhaStr].Interior do
 begin
   ColorIndex := 15;
   Pattern := xlSolid;
 end;
end;
result := true;
end;


function Cabecalho(linhas,indset:integer;data1,dATA2:TDate):Integer;
var
NumCol,inicio,fim, i : Integer;
LinhaStr : string;
begin
result := 0;
inicio := 1;
fim := 7;

with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 begin
    Inc(linhas);
    LinhaStr := IntToStr(linhas);
    if ((linhas mod 2) = 0) then
    with Range[Letras[inicio]+LinhaStr,Letras[fim]+LinhaStr].Interior do
    begin
        ColorIndex := 15;
        Pattern := xlSolid;
    end;
    numcol := 3;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
       UPPERCASE(FormatDateTime('mmmm',Data2));

    numcol := 5;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
           UPPERCASE('Acumulado '+ FormatDateTime('mmmm',Data1)+ ' a '+FormatDateTime('mmmm',Data2)+'/ '+FormatDateTime('YYYY',Data2)) ;




    numcol := 2;
    with Range[Letras[numcol]+LinhaStr,Letras[fim+1]+LinhaStr].Font do
    begin
        Name := 'Arial';
        Bold := true;
        Size := 7;
    end;

    Inc(linhas);
    LinhaStr := IntToStr(linhas);
    if ((linhas mod 2) = 0) then
    with Range[Letras[inicio]+LinhaStr,Letras[fim]+LinhaStr].Interior do
    begin
        ColorIndex := 15;
        Pattern := xlSolid;
    end;

     // acumulado
    numcol := 2;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               '  PREVISTO';
    numcol := 3;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               ' REALIZADO';
    numcol := 4;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               ' DIFERENÇA';

    numcol := 5;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               '  PREVISTO';
    numcol := 6;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               ' REALIZADO';
    numcol := 7;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
               ' DIFERENÇA';


     numcol := 2;
     with Range[Letras[numcol]+LinhaStr,Letras[numcol+fim-1]+LinhaStr].Font do
     begin
         Name := 'Arial';
         Bold := true;
         Size := 8;
     end;

     with Range[Letras[numcol]+LinhaStr,Letras[numcol+fim-1]+LinhaStr] do
         horizontalAlignment := xlRight;

     Inc(linhas);
     LinhaStr := IntToStr(linhas);
     PinteLinha(indset,linhas);

 end;
end;
result := linhas;
end;



function Formate(Linhaini,incLinha,colIni,IncCol,IndSet:Integer):Integer;
var
NumCol : Integer;
LinhaStr, LinhaStr2 : string;
begin
result := 0;
LinhaStr := IntToStr(LinhaIni);
LinhaStr2 := IntToStr(LinhaIni+IncLinha+1);

with ExcelApplication1   do
begin
 with ActiveWorkBook.Sheets[indset] as _workSheet do
 begin
   numcol := ColIni;
   // primeira coluna

   numcol := 1;
   with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;


   with Range[Letras[2]+LinhaStr,Letras[4]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;
   with Range[Letras[5]+LinhaStr,Letras[7]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;
 {  For numcol := 8 to (inccol - 1) do
   with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr2] do
   begin
       Borders[xlDiagonalDown].LineStyle := xlNone;
       Borders[xlDiagonalUp].LineStyle := xlNone;
       With Borders[xlEdgeRight] do begin
          LineStyle := xlContinuous;
          Weight := xlThin;
          ColorIndex := xlAutomatic;
       end;
        With Borders[xlEdgeBottom] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
        With Borders[xlEdgeTop] do begin
           LineStyle := xlDouble;
           Weight := xlThin;
           ColorIndex := xlAutomatic;
        end;
         With Borders[xlEdgeLeft] do begin
            LineStyle := xlContinuous;
            Weight := xlThin;
            ColorIndex := xlAutomatic;
         end;
   end;}
 end;
end;
end;

function LinhaProdutividade(tprod:string;tquant,tarea,tquant_ant,tarea_ant:double):string;
var
tprodutividade, antprodutividade : double;
tunid : string;
begin
  result := '';
  tprodutividade := 0;
  antprodutividade := 0;
  if (tarea <> 0 ) and ( tquant <> 0) then
  begin
     if tprod = '  1' then
        tprodutividade := TransfUnid(tquant,true)/tarea
     else
       tprodutividade := tquant/tarea;
  end;
  if (tarea_ant <> 0) and (tquant_Ant <> 0) then
  begin
      if tprod = '  1' then
         antprodutividade := TransfUnid(tquant_ant,true)/tarea_ant
      else
         antprodutividade := tquant_ant/tarea_Ant;
  end;

  if (tprodutividade = 0) and (antprodutividade = 0) then exit;
  if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
  else  tunid := '@';

  result := '['+tunid+'/Ha]' ; // tunid+'/Ha';

  if antprodutividade <> 0 then result := result+ '  Safra Ant.:'+trim(floattostrf(antprodutividade,ffnumber,9,2));

   if tprodutividade <> 0 then
      result := result+ '  Atual:'+trim(floattostrf(tprodutividade,ffnumber,9,2));


end;

function LinhaProduto(tprod:string;tarea:double):string;
var
tunid : string;
begin
  result := '';
  result := trim(ProdutoDesc(tprod));
  if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
     else  tunid := '@';

  result := result + '( '+tunid+' )';

{  if (tarea <> 0 )  then
  begin
     result := result+ '   Area:'+trim(floattostrf(tarea,ffnumber,9,3))+ 'Ha';
  end;}
end;
function LinhaProducao(tproducao,tarea:double):string;
var
tunid : string;
begin
  result := '';

  result := 'Produção:'+trim(floattostrf(tproducao,ffnumber,9,2));
 { if tprod <> '  1' then tunid := trim(ProdutoUnid(tprod))
     else  tunid := '@';

  result := result + '( '+tunid+' )';}

  if (tarea <> 0 )  then
  begin
     result := result+ '   Area:'+trim(floattostrf(tarea,ffnumber,9,3))+ 'Ha';
  end;

end;

function PegClasse(tcodigo:string):string;

begin
  result := 'não classificado';
  if trim(tcodigo) = '1' then result := '(m.de obra)';
  if trim(tcodigo) = '2' then result := '(insumos almox.)';
  if trim(tcodigo) = '3' then result := '(mat.divs,insumos)';
  if trim(tcodigo) = '4' then result := '(serv. terc./viagens)';
  if trim(tcodigo) = '5' then result := '(peças,maq.& equip.)';
  if trim(tcodigo) = '11' then result := '(rateios empresa)';
  if trim(tcodigo) = '21' then result := '(rateios parceiros)';
  if trim(tcodigo) = '31' then result := '(receitas)';

end;


{function LinhaAnalitica(linhas,indset:integer):Integer;
var
NumCol,inicio,fim, i : Integer;
LinhaStr : string;
begin
result := linhas;
inicio := 1;
fim := 8;

end;}



var
Linhas,NumLinha, NumCol : Integer;
LinhaStr,LinhaMod, LinhaSet, LinhaCentro, tdescCentro, tdescSetor, tsetor : String;
data1,data2,dataparc : TDateTime;

LCID : Integer;
pFileName : OleVAriant;
NumSheet : IDispatch;
txls : string;
velhoCursor : TCursor;
Geral : XGeral;
i,tamSet,indSet,indCentro,indNum, indCod : Integer;
tnomeplan, tliteral : string;
oPlanilha : TExcelWorksheet;
ListaSoma, LSomaCentro,Servicos, LSomaServico : TStrings;
Ano,Mes,Dia : word;
contServ : integer;
tcampo, tsetatual, tcentro, tnummod, tcodser, ticodser, tprod : string;
oRelGerencial : TGerencialRelat;
totInsumos, totsaldo : double;
LocalLinha,Incremento , InicioPagina, indtot: integer;
oQuery, QrMov : TAdoDataSet;
tabelaRelatorio, prefixoexcel, titulorel, codigotransformado : string;
TotAnaliticas : TStrings;
oTotais : TTotais;
tipoProd : boolean;
strmov,str:string;
begin



if (medDataDe.Text <> '  /  /    ') and (medDataAte.Text <> '  /  /    ') then
begin
   try
     Data1 := StrToDate(medDatade.Text);
     Data2 := StrToDate(medDataaTE.Text);
   except
     ShowMessage('Informe Periodo Incorreto');
     exit;
   end;
   if data1 > data2 then
   begin
     ShowMessage('Informe Periodo Incorreto');
     exit;
   end;
end
else
begin
  ShowMessage('Informe Periodo Completo');
  exit;
end;

tsetor := '';
if (cbSetores.ItemIndex > - 1)  then
  tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod;

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;

if rgRelatorio.ItemIndex = 2  then
begin
  oRelGerencial := TGerencialRelat.Create(self);
  oRelGErencial.Data1Fin := Data1;
  oRelGErencial.Data2Fin := Data2;
  oRelGerencial.AbrePrevRealRelatorio;
  tabelaRelatorio := 'PREVREAL';
  prefixoexcel := 'PrevReal';
  tituloRel :=  'Relatório Previsto x Realizado';
  dataparc := DATA1;
end
else
begin
 Screen.Cursor := velhocursor;
 exit;
end;

oQuery := TAdoDataSet.Create(self);
QrMov := TAdoDataSet.Create(self);

if tsetor <> '' then
   prefixoexcel := prefixoexcel+'_Setor'+tsetor+'_';

{try
with oQuery do
begin
   active := false;
   DataBaseName := 'DBESCRITOR';
   Params.Clear;
   Params.CreateParam(ftString,'PSETOR',ptunKnown);

   With SQL do
   begin
      Clear;
      Add('SELECT SETOR, PROD ,');
      Add(' SUM(VLRR_AC) as PRODR_A ,SUM(QUANTR_AC) as PARCR_A,');
      Add(' SUM(VLRR) as PRODR ,SUM(QUANTR) as PARCR, ');
      Add(' SUM(VLRP_AC) as PRODPREV_A ,SUM(QUANTP_AC) as PARCPREV_A,');
      Add(' SUM(VLRP) as PRODPREV ,SUM(QUANTP) as PARCPREV, ');
      Add(' SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 ');
      Add('  FROM  '+ tabelarelatorio);
      Add(' where ( SETOR = :PSETOR)');
      Add(' and (PROD <> '''') ');
      Add(' group by Setor,PROD');
      Add(' order by Setor,PROD');
   end;
   prepare;




end;
except
 oquery.Destroy;
 orelGerencial.Destroy;
 ShowMessage('Erro na Soma Produtos');
 exit;
end;
 }
{try
 with QrMov do
 begin
   active := false;
   DataBaseName := 'DBESCRITOR';
   Params.Clear;
   if trim(tsetor) <> '' then
      Params.CreateParam(ftString,'PSETOR',ptunKnown);
   With SQL do
   begin
     Clear;
     Add('SELECT SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER,');
     Add(' SUM(VLRR_AC) as VLRR_A ,SUM(QUANTR_AC) as QUANTR_A,');
     Add(' SUM(VLRR) as VLRR ,SUM(QUANTR) as QUANTR, ');
     Add(' SUM(VLRP_AC) as VLRP_A ,SUM(QUANTP_AC) as QUANTP_A,');
     Add(' SUM(VLRP) as VLRP ,SUM(QUANTP) as QUANTP, ');
     Add(' SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 ');
     Add('  FROM '+ tabelaRelatorio);

     Add(' where ( ICODSER <> 99)');   // icodser = 8 -> producao ;icodser = 99 significa dados de produtividade
     if  tsetor <> '' then
        Add('and ( SETOR = :PSETOR)');
     Add(' group by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER ');
     Add(' order by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER  ');
   end;
   prepare;




 end;
except
 Qrmov.Destroy;
 oquery.Destroy;
 orelGerencial.Destroy;
 ShowMessage('Erro na Tabela Provisória');
 exit;
end;

 }



with ExcelApplication1   do
begin
 TotAnaliticas := TStringList.Create;
 ListaSoma := TStringList.Create;
 LSomaCentro := TStringList.Create;
 LSomaServico  := TStringList.Create;
 LSomaCentro.Clear;
 LSomaServico.Clear;
 connect;

 try

  LCID := GetUserDefaultLCID;

  WorkBooks.Add(EmptyParam,LCID);


  strmov :='SELECT SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER,'+
         ' SUM(VLRR_AC) as VLRR_A ,SUM(QUANTR_AC) as QUANTR_A,'+
     ' SUM(VLRR) as VLRR ,SUM(QUANTR) as QUANTR, '+
     ' SUM(VLRP_AC) as VLRP_A ,SUM(QUANTP_AC) as QUANTP_A,'+
     ' SUM(VLRP) as VLRP ,SUM(QUANTP) as QUANTP, '+
     ' SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 '+

     '  FROM '+ tabelaRelatorio +
      ' where ( ICODSER <> 99)';   // icodser = 8 -> producao ;icodser = 99 significa dados de produtividade
     if  tsetor <> '' then
        strmov := strmov + ' and ( SETOR = '''+tsetor+''') ';
     strmov := strmov + ' group by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER '+
        ' order by SETOR, CENTRO, NUM_MOD, CODSER, PROD,ICODSER  ';

    QrMov := DevolveQuery(strmov,dmadofinan.PATH_ESCRITOR,'',QrMov);

 with QrMov do
 begin

    indset := 0;
    while not eof do
    begin
      tsetAtual := FieldbyName('SETOR').asString;
      if Sheets.Get_Count < (indSet+1) then
        Sheets.Add(EmptyParam,EmptyPAram,1,emptyParam,LCID);
       while not eof and (tsetAtual = FieldbyName('SETOR').asString) do
            QrMov.Next;
      INC(indset,1);
    end;
 end;


 with QrMov do
 begin
  first;
  indset := 1;
  while not eof do
  begin
   with ActiveWorkBook.Sheets[indset] as _workSheet do
   begin
    PageSetUp.Orientation := xlPortrait;
    PageSetUp.LeftMargin := InchesToPoints((0.393700787401575)/2);
    PageSetUp.RightMargin :=InchesToPoints((0.393700787401575)/2);
    PageSetUp.TopMargin :=  InchesToPoints(0.511811023622047);
    PageSetUp.BottomMargin:=InchesToPoints(0.511811023622047);

    ListaSoma.Clear;

    linhas := 2;
    LinhaStr := IntToStr(linhas);
    // tamanho da 1.coluna
    numcol := 1;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].ColumnWidth := 35;

          // tamanho das colunas numericas
    inc(numCol);
    Range[Letras[numcol]+LinhaStr,Letras[numcol+12]+LinhaStr].ColumnWidth := 9;

    //Titulo da Empresa
    linhas := 1;
    LinhaStr := IntToStr(linhas);
    numcol := 1;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
         'M.Libanio Agricola S.A.';
    with Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       size := 12;
    end;

    // Titulo do Relatorio e Periodo
    INC(Linhas);
    LinhaStr := IntToStr(linhas);
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := titulorel;

    numcol := 3;

    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
         'Periodo:'+DataExtendida(Data1) + '  a  '+ DataExtendida(Data2);
    with Range[Letras[1]+LinhaStr,Letras[numcol]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       Size := 10;
    end;


    linhas := 3;
    Incremento := 36 + 19;

    InicioPagina := linhas+1;
    linhas := Cabecalho(linhas,indset,Data1,DAta2);
    LocalLinha := 0;

    numcol := 1;
    LinhaStr := IntToStr(linhas);
    tdescSetor := SetorDesc(FieldbyName('Setor').AsString);
    if tdescSetor = '' then
        tdescSetor := 'Falta_Setor_'+trim(FieldbyName('Setor').AsString);
    with Range[Letras[numcol]+LinhaStr,Letras[numcol+11]+LinhaStr].Font do
    begin
       Name := 'Arial';
       Bold := true;
       Size := 8;
    end;
    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=   tdescSetor;
    Name := Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].Value2;
    linhaSet := LinhaStr;


    // Coloca os valores da producao para o setor
       str :='SELECT SETOR, PROD, '+
        ' SUM(VLRR_AC) as PRODR_A ,SUM(QUANTR_AC) as PARCR_A,'+
      ' SUM(VLRR) as PRODR ,SUM(QUANTR) as PARCR, '+
      ' SUM(VLRP_AC) as PRODPREV_A ,SUM(QUANTP_AC) as PARCPREV_A,'+
      ' SUM(VLRP) as PRODPREV ,SUM(QUANTP) as PARCPREV, '+
      ' SUM(AREA) as Area,SUM(PROD_ANT1) as PROD_ANT1, SUM(AREA_ANT1) as Area_Ant1 '+

      '  FROM  '+ tabelarelatorio +
    ' where ( SETOR = '''+fieldbyName('SETOR').asString+''') '+
      ' and (PROD <> '''') ' +
      ' group by Setor,PROD'+
      ' order by Setor,PROD';

   oQuery := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',oQuery);



    if oQuery.RecordCount > 0 then
    begin
     oQuery.First;
     while not oQuery.Eof do
     begin
        Inc(linhas);
        Inc(LocalLinha);
        LinhaStr := IntToStr(linhas);
        PinteLinha(indset,linhas);
        numcol:= 1;
        with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
        begin
          Name := 'Arial';
          Bold := true;
          Size := 8;
          colorIndex := 32;
        end;

        Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
           LinhaProduto(oQuery.FieldbyName('PROD').asString,0);

        Inc(linhas);
        Inc(LocalLinha);
        LinhaStr := IntToStr(linhas);
        PinteLinha(indset,linhas);
        numcol:= 1;
        with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
        begin
          Name := 'Arial';
          Bold := true;
          Size := 8;
          colorIndex := 32;
        end;

        if oQuery.FieldbyName('PROD').asString <> '  1' then
        begin
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := LinhaProducao(
            oQuery.FieldbyName('PRODR_A').asFloat+oQuery.FieldbyName('PARCR_A').asFloat ,oQuery.FieldbyName('AREA').asFloat);
        end
        else
        begin
             Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := LinhaProducao(TransfUnid((oQuery.FieldbyName('PRODR_A').asFloat+
             oQuery.FieldbyName('PARCR_A').asFloat),true),
             oQuery.FieldbyName('AREA').asFloat);
        end;

        for numcol := 2 to 7 do
        begin
     //      if (numcol = 4) or (numcol = 7) then
       //       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '#.##0,00;[Red]#.##0,00'
         //  else
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';
        end;


        if oQuery.FieldbyName('PROD').asString <> '  1' then
        begin
            numcol := 2;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   oQuery.FieldbyName('PRODPREV').asFloat;
            numcol := 3;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  oQuery.FieldbyName('PRODR').asFloat;  //
            numcol := 4;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (oQuery.FieldbyName('PRODPREV').asFloat - oQuery.FieldbyName('PRODR').asFloat)*-1;  //
             numcol := 5;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   oQuery.FieldbyName('PRODPREV_A').asFloat;
            numcol := 6;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  oQuery.FieldbyName('PRODR_A').asFloat;  //
            numcol := 7;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (oQuery.FieldbyName('PRODPREV_A').asFloat - oQuery.FieldbyName('PRODR_A').asFloat)*-1;  //
        end
        else
        begin
            numcol := 2;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(oQuery.FieldbyName('PRODPREV').asFloat,true);
            numcol := 3;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(oQuery.FieldbyName('PRODR').asFloat,true);  //
            numcol := 4;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((oQuery.FieldbyName('PRODPREV').asFloat - oQuery.FieldbyName('PRODR').asFloat)*-1,true);  //
            numcol := 5;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(oQuery.FieldbyName('PRODPREV_A').asFloat,true);
            numcol := 6;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(oQuery.FieldbyName('PRODR_A').asFloat,true);  //
            numcol := 7;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((oQuery.FieldbyName('PRODPREV_A').asFloat - oQuery.FieldbyName('PRODR_A').asFloat)*-1,true);  //

        end;
        // Linha da Parceria Agricola
        if (oQuery.FieldbyName('PARCR_A').asFloat + oQuery.FieldbyName('PARCR').asFloat +
            oQuery.FieldbyName('PARCPREV_A').asFloat + oQuery.FieldbyName('PARCPREV').asFloat) <> 0 then
        begin
           Inc(linhas);
           Inc(LocalLinha);
           LinhaStr := IntToStr(linhas);
           PinteLinha(indset,linhas);
           numcol:= 1;
              numcol:= 1;
           with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
           begin
             Name := 'Arial';
             Bold := true;
             Size := 8;
             colorIndex := 32;
           end;

           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '    PARCERIAS AGRÍCOLAS';
           for numcol := 2 to 7 do
           begin
            //  if (numcol = 4) or (numcol = 7) then
             //    Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '#.##0,00;[Red]#.##0,00'
              //else
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';
           end;


           if oQuery.FieldbyName('PROD').asString <> '  1' then
           begin
              numcol := 2;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   oQuery.FieldbyName('PARCPREV').asFloat;
              numcol := 3;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  oQuery.FieldbyName('PARCR').asFloat;  //
              numcol := 4;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (oQuery.FieldbyName('PARCPREV').asFloat - oQuery.FieldbyName('PARCR').asFloat)*-1;  //
              numcol := 5;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   oQuery.FieldbyName('PARCPREV_A').asFloat;
              numcol := 6;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  oQuery.FieldbyName('PARCR_A').asFloat;  //
              numcol := 7;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (oQuery.FieldbyName('PARCPREV_A').asFloat - oQuery.FieldbyName('PARCR_A').asFloat)*-1;  //
           end
           else
           begin
               numcol := 2;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(oQuery.FieldbyName('PARCPREV').asFloat,true);
               numcol := 3;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(oQuery.FieldbyName('PARCR').asFloat,true);  //
               numcol := 4;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((oQuery.FieldbyName('PARCPREV').asFloat - oQuery.FieldbyName('PARCR').asFloat)*-1,true);  //
               numcol := 5;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(oQuery.FieldbyName('PARCPREV_A').asFloat,true);
               numcol := 6;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(oQuery.FieldbyName('PARCR_A').asFloat,true);  //
               numcol := 7;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((oQuery.FieldbyName('PARCPREV_A').asFloat - oQuery.FieldbyName('PARCR_A').asFloat)*-1,true);  //
           end;
        end;


        // Verificar se devo ou não incluir a produtividade
       { tliteral := LinhaProdutividade(oQuery.FieldbyName('PROD').asString,
                              oQuery.FieldbyName('Saida').asFloat,oQuery.FieldbyName('Area').asFloat,
                            oQuery.FieldbyName('PROD_ANT1').asFloat,oQuery.FieldbyName('Area_Ant1').asFloat);
        if tliteral <> '' then
        begin
           Inc(linhas);
           Inc(LocalLinha);
           LinhaStr := IntToStr(linhas);
           PinteLinha(indset,linhas);
           numcol := 1;
           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := tliteral;
           with Range[Letras[numcol]+LinhaStr,Letras[numcol+1]+LinhaStr].Font do
           begin
              Name := 'Arial';
              Size := 8;
           end;
        end;}

        oQuery.Next;
     end;
    end;
    oQuery.active := false;

    Inc(linhas);
    Inc(LocalLinha);
    LinhaStr := IntToStr(linhas);
    PinteLinha(indset,linhas);

    LSomaCentro.Clear;
    tsetAtual := FieldbyName('SETOR').asString;

    while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof do
    begin
      numcol := 1;
      Inc(linhas);
      Inc(Locallinha);
      if LocalLinha  >= Incremento then
      begin
         INCREMENTO := 37+19;
         Formate(InicioPagina,LocalLinha,1,13,indset);
         LocalLinha := 0;
         Inc(linhas,1);
         InicioPagina := Linhas+1;
         Linhas := Cabecalho(Linhas,indset,Data1,DAta2);
      end;

      LinhaStr := IntToStr(linhas);
      PinteLinha(indset,linhas);
      linhaCentro := LinhaStr;

      with Range[Letras[numcol]+LinhaStr,Letras[numcol+12]+LinhaStr].Font do
      begin
         Name := 'Arial';
         Bold := true;
         Size := 8;
      end;
      Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
         FieldbyName('CENTRO').asString + ' - '+ GlebaDesc(FieldbyName('CENTRO').asString);

      tcentro := FieldbyName('CENTRO').asString;
      while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
        and  (tcentro = FieldbyName('CENTRO').asString)  do
      begin
         numcol := 1;
         Inc(linhas);
         Inc(LocalLinha);
         if LocalLinha >= Incremento then
         begin
            INCREMENTO := 37+19;
            Formate(InicioPagina,LocalLinha,1,13,indset);
            LocalLinha := 0;
            Inc(linhas,1);
            InicioPagina := Linhas+1;
            Linhas := Cabecalho(Linhas,IndSet,Data1,DAta2);
         end;
         LinhaStr := IntToStr(linhas);
         PinteLinha(indset,linhas);

         linhaMod := LinhaStr;
         numcol := 1;
         if trim(FieldByName('NUM_MOD').asString) <> '' then
         begin
           with Range[Letras[numcol]+LinhaStr,Letras[numcol+11]+LinhaStr].Font do
           begin
              Name := 'Arial';
              Bold := TRUE;
              Size := 8;
           end;
           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       '     '+ ModeloDesc(FieldbyName('NUM_MOD').asString)
         end
         else

         begin
            numcol:= 1;
            with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
            begin
             Name := 'Arial';
             Bold := true;
             Size := 8;
             colorIndex := 32;
            end;


            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '     '+LinhaProduto(FieldbyName('PROD').asString,FieldbyName('AREA').asFloat);
            Inc(linhas);
            Inc(LocalLinha);
            LinhaStr := IntToStr(linhas);
            PinteLinha(indset,linhas);
            numcol:= 1;
            with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
            begin
              Name := 'Arial';
              Bold := true;
              Size := 8;
              colorIndex := 32;
            end;


            if FieldbyName('PROD').asString <> '  1' then
            begin
                Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                 '     '+LinhaProducao((FieldbyName('VLRR_A').asFloat+FieldbyName('QUANTR_A').asFloat  ),FieldbyName('AREA').asFloat);
            end
            else
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                '     '+LinhaProducao(TransfUnid((FieldbyName('VLRR_A').asFloat+FieldbyName('QUANTR_A').asFloat  ),true),FieldbyName('AREA').asFloat);
            end;
            for numcol := 2 to 7 do
            begin
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';
            end;


            if FieldbyName('PROD').asString <> '  1' then
            begin
              numcol := 2;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   FieldbyName('VLRP').asFloat;
              numcol := 3;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  FieldbyName('VLRR').asFloat;  //
              numcol := 4;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (FieldbyName('VLRP').asFloat - FieldbyName('VLRR').asFloat)*-1;  //
              numcol := 5;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   FieldbyName('VLRP_A').asFloat;
              numcol := 6;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  FieldbyName('VLRR_A').asFloat;  //
              numcol := 7;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  (FieldbyName('VLRP_A').asFloat - FieldbyName('VLRR_A').asFloat)*-1;  //
            end
            else
            begin
              numcol := 2;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(FieldbyName('VLRP').asFloat,true);
              numcol := 3;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(FieldbyName('VLRR').asFloat,true);  //
              numcol := 4;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((FieldbyName('VLRP').asFloat - FieldbyName('VLRR').asFloat)*-1,true);  //
              numcol := 5;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(FieldbyName('VLRP_A').asFloat,true);
              numcol := 6;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(FieldbyName('VLRR_A').asFloat,true);  //
              numcol := 7;
              Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TRansfUnid((FieldbyName('VLRP_A').asFloat - FieldbyName('VLRR_A').asFloat)*-1,true);  //
            end;
            // Linha da Parceria Agricola
            if (FieldbyName('VLRR_A').asFloat + FieldbyName('VLRR').asFloat +
               FieldbyName('QUANTP_A').asFloat + FieldbyName('QUANTP').asFloat) <> 0 then
            begin
              Inc(linhas);
              Inc(LocalLinha);
              LinhaStr := IntToStr(linhas);
              PinteLinha(indset,linhas);
              numcol:= 1;
              with Range[Letras[numcol]+LinhaStr,Letras[numcol+6]+LinhaStr].Font do
              begin
                 Name := 'Arial';
                 Bold := true;
                 Size := 8;
                 colorIndex := 32;
               end;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      '        ' +'Parceiro:'+ParceiroPelaGleba(fieldbyName('Centro').Asstring,(DataParc-5));

              for numcol := 2 to 7 do
              begin
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';  // '#.###_);(#.###)';
              end;

              if FieldbyName('PROD').asString <> '  1' then
              begin
                 numcol := 2;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     FieldbyName('QUANTP').asFloat;
                 numcol := 3;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    FieldbyName('QUANTR').asFloat;  //
                 numcol := 4;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    (FieldbyName('QUANTP').asFloat - FieldbyName('QUANTR').asFloat)*-1;  //
                 numcol := 5;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     FieldbyName('QUANTP_A').asFloat;
                 numcol := 6;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    FieldbyName('QUANTR_A').asFloat;  //
                 numcol := 7;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    (FieldbyName('QUANTP_A').asFloat - FieldbyName('QUANTR_A').asFloat)*-1;  //
              end
              else
              begin
                 numcol := 2;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(FieldbyName('QUANTP').asFloat,true);
                 numcol := 3;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                   TransfUnid(FieldbyName('QUANTR').asFloat,true);  //
                 numcol := 4;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    TRansfUnid((FieldbyName('QUANTP').asFloat - FieldbyName('QUANTR').asFloat)*-1,true);  //
                 numcol := 5;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    TransfUnid(FieldbyName('QUANTP_A').asFloat,true);
                 numcol := 6;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    TransfUnid(FieldbyName('QUANTR_A').asFloat,true);  //
                 numcol := 7;
                 Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                    TRansfUnid((FieldbyName('QUANTP_A').asFloat - FieldbyName('QUANTR_A').asFloat)*-1,true);  //
              end;
           end;


          {  numcol := 2;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
            numcol := 3;
            Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
            numcol :=2;
            if FieldbyName('PROD').asString <> '  1' then
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       FieldbyName('Saida').asFloat;
               numcol := 3;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       FieldbyName('QUANT').asFloat;  // parcela do parceiro
            end
            else
            begin
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                  TransfUnid(FieldbyName('Saida').asFloat,true);
               numcol := 3;
               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                     TransfUnid(FieldbyName('QUANT').asFloat,true);  // parcela do parceiro
            end;}

         end;
         tnumMod := FieldbyName('NUM_MOD').asString+FieldbyName('PROD').asString;
         LSomaServico.Clear;
         tipoProd := false;
         while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
            and  (tcentro = FieldbyName('CENTRO').asString) and (tnumMod = FieldbyName('NUM_MOD').asString+FIELDBYNAME('PROD').AsString) do
         begin

            if ( trim(fieldbyName('NUM_MOD').asString) <> '')   then
            begin
               Inc(linhas);
               Inc(LocalLinha);
               if LocalLinha >= Incremento then
               begin
                  INCREMENTO := 37+19;
                  Formate(InicioPagina,LocalLinha,1,14,indset);
                  LocalLinha := 0;
                  Inc(linhas,1);
                  InicioPagina := Linhas+1;
                  Linhas := Cabecalho(Linhas,Indset,Data1,DAta2);
               end;

               LinhaStr := IntToStr(linhas);
               PinteLinha(indset,linhas);

               numcol := 1;
               with Range[Letras[numcol]+LinhaStr,Letras[numcol+7]+LinhaStr].Font do
               begin
                  Name := 'Arial';
                  Size := 8;
               end;
               for numcol := 2 to 7 do
               begin
                     Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
               end;



               numcol := 1;

               Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '     '+
                           '     ' +ServicoDesc(fieldbyName('CodSer').asString);
               tcodser := FieldbyName('CODSER').asString;
               TotAnaliticas.Clear;
               TStringList(TotAnaliticas).Sorted := true;

               while (tsetAtual = FieldbyName('SETOR').asString) and Not Eof
                   and  (tcentro = FieldbyName('CENTRO').asString) and (tnumMod = FieldbyName('NUM_MOD').asString)
                   and (tcodser = FieldbyName('CODSER').asString) do
               begin
                 codigoTransformado := fieldbyname('ICODSER').asString;
               {  if (fieldbyname('ICODSER').asinteger = 2) or (fieldbyname('ICODSER').asinteger = 3) then // insumos
                    codigoTransformado := '2'
                 else
                    codigoTransformado := fieldbyname('ICODSER').asString;}

                 if  TotAnaliticas.IndexOf(CodigoTRansformado) = -1 then
                 begin
                    oTotais := TTotais.Create;
                    oTotais.VLRP_A := FieldbyName('VLRP_A').asFloat;
                    oTotais.VLRP := FieldbyName('VLRP').asFloat;
                    oTotais.QUANTP_A := FieldbyName('QUANTP_A').asFloat;
                    oTotais.QUANTP := FieldbyName('QUANTP').asFloat;

                    oTotais.VLRR_A := FieldbyName('VLRR_A').asFloat;
                    oTotais.VLRR := FieldbyName('VLRR').asFloat;
                    oTotais.QUANTR_A := FieldbyName('QUANTR_A').asFloat;
                    oTotais.QUANTR := FieldbyName('QUANTR').asFloat;
                    TotAnaliticas.AddObject(CodigoTRansformado,oTotais)
                 end
                 else
                 begin
                    oTotais := TTotais(TotAnaliticas.Objects[TotAnaliticas.IndexOf(Codigotransformado)]);
                    oTotais.VLRP_A := oTotais.VLRP_A + FieldbyName('VLRP_A').asFloat;
                    oTotais.VLRP := oTotais.VLRP + FieldbyName('VLRP').asFloat;
                    oTotais.QUANTP_A := oTotais.QUANTP_A + FieldbyName('QUANTP_A').asFloat;
                    oTotais.QUANTP := oTotais.QUANTP + FieldbyName('QUANTP').asFloat;

                    oTotais.VLRR_A := oTotais.VLRR_A + FieldbyName('VLRR_A').asFloat;
                    oTotais.VLRR := oTotais.VLRR + FieldbyName('VLRR').asFloat;
                    oTotais.QUANTR_A := oTotais.QUANTR_A + FieldbyName('QUANTR_A').asFloat;
                    oTotais.QUANTR := oTotais.QUANTR + FieldbyName('QUANTR').asFloat;
                    TotAnaliticas.Objects[TotAnaliticas.IndexOf(Codigotransformado)] := oTotais;
                 end;


                  QrMov.next;
               end;
               if (TotAnaliticas.Count > 0) then
               begin
                   oTotais := TTotais.Create;
                   oTotais.VLRP :=  0;
                   oTotais.VLRP_A := 0;
                   oTotais.VLRR :=   0;
                   oTotais.VLRR_A :=  0;
                   for indtot := 0 to (TotAnaliticas.Count - 1) do
                   begin
                      oTotais.VLRP :=  oTotais.VLRP + TTotais(TotAnaliticas.Objects[indtot]).VLRP;
                      oTotais.VLRP_A :=  oTotais.VLRP_A + TTotais(TotAnaliticas.Objects[indtot]).VLRP_A;
                      oTotais.VLRR :=  oTotais.VLRR + TTotais(TotAnaliticas.Objects[indtot]).VLRR;
                      oTotais.VLRR_A :=  oTotais.VLRR_A + TTotais(TotAnaliticas.Objects[indtot]).VLRR_A;
                   end;
                   numcol := 2;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       oTotais.VLRP;
                   numcol := 3;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      oTotais.VLRR;  //
                   numcol := 4;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      (oTotais.VLRR - oTotais.VLRP);  //
                   numcol := 5;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                       oTotais.VLRP_A;
                   numcol := 6;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      oTotais.VLRR_A;  //
                   numcol := 7;
                   Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                      oTotais.VLRR_A - oTotais.VLRP_A;  //
                   LSomaServico.Add(linhastr);

                   if (TotAnaliticas.Count > 1) or ((TotAnaliticas.Count = 1) and (trim(TotAnaliticas.Strings[0]) <> '1') )  then
                   begin
                      for indtot := 0 to (TotAnaliticas.Count - 1) do
                      begin
                        Inc(linhas);
                        Inc(LocalLinha);
                        if LocalLinha >= Incremento then
                        begin
                          INCREMENTO := 37+19;
                          Formate(InicioPagina,LocalLinha,1,14,indset);
                          LocalLinha := 0;
                          Inc(linhas,1);
                          InicioPagina := Linhas+1;
                          Linhas := Cabecalho(Linhas,Indset,Data1,DAta2);
                        end;
                        LinhaStr := IntToStr(linhas);

                        PinteLinha(indset,linhas);

                        numcol := 1;
                        with Range[Letras[numcol]+LinhaStr,Letras[numcol+7]+LinhaStr].Font do
                        begin
                           Name := 'Arial';
                           Size := 8;
                           italic := true;
                        end;
                        for numcol := 2 to 7 do
                        begin
                           Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].NumberFormat :=  '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
                        end;
                        numcol := 1;
                        Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 := '     '+
                           '       - ' + PegClasse(TotAnaliticas.Strings[indtot]);

                       numcol := 2;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                          TTotais(TotAnaliticas.Objects[indtot]).VLRP;
                       numcol := 3;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                         TTotais(TotAnaliticas.Objects[indtot]).VLRR;  //
                       numcol := 4;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                         TTotais(TotAnaliticas.Objects[indtot]).VLRR - TTotais(TotAnaliticas.Objects[indtot]).VLRP;  //
                       numcol := 5;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                          TTotais(TotAnaliticas.Objects[indtot]).VLRP_A;
                       numcol := 6;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                          TTotais(TotAnaliticas.Objects[indtot]).VLRR_A;  //
                       numcol := 7;
                       Range[Letras[numcol]+LinhaStr,Letras[numcol]+LinhaStr].value2 :=
                         TTotais(TotAnaliticas.Objects[indtot]).VLRR_A - TTotais(TotAnaliticas.Objects[indtot]).VLRP_A;  //

                      end;
                   end;
                   oTotais.Free;
                   for indtot := 0 to (TotAnaliticas.Count - 1) do
                   begin
                       if TotAnaliticas.Objects[indtot] <> nil then
                           TTotais(TotAnaliticas.Objects[indtot]).Free;
                   end;
               end;

            end
            else
            begin
               TipoProd := true;
               QrMov.next;
            end;

           end;
           numcol := 2;
           contserv := strtoint(linhaMod) - strtoint(linhaCentro);

           if (linhaMod <> linhaStr) and (not tipoprod) then
           begin
              {for numcol := 2 to 7 do
              begin
                 Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                          '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';
              end;}
              LSomaCentro.Add('R['+inttostr(contserv)+']C');

            //  contServ := Linhas - strtoint(linhaMod);
              tcampo := '=SUM(';
              for i := 0 to LSomaServico.Count - 1 do
              begin
                   contserv := strtoint(LSomaServico.Strings[i]) - strtoint(linhaMod);
                   if i <> 0 then    tcampo := tcampo + '+';
                   tcampo := tcampo + 'R['+inttostr(contserv)+']C';
              end;
              tcampo := tcampo + ')';
              LSomaServico.Clear;
              for numcol := 2 to 7 do
                    Range[Letras[numcol]+LinhaMod,Letras[numcol]+LinhaMod].FormulaR1C1 :=
                          tcampo;  //               '=SUM(R[1]C:R['+inttostr(Contserv)+']C)';

              contserv := strtoint(linhaMod) - strtoint(linhaSet);
              ListaSoma.Add('R['+inttostr(contserv)+']C');

           end;
       end;
       numcol := 2;
       contserv := strtoint(linhaCentro) - strtoint(linhaSet);
       if (linhaCentro <> linhaStr) and (LsomaCentro.Count > 0) and (not tipoprod) then
       begin
           tcampo := '=SUM(';
           for i := 0 to (LSomaCentro.Count - 1) do
           begin
             if i <> 0 then
               tcampo := tcampo + '+';
             tcampo := tcampo + LSomaCentro.Strings[i];
           end;
           tcampo := tcampo + ')';

           for numcol := 2 to 7 do
           begin
               Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
                  tcampo;
           end;

           LSomaCentro.Clear;
           Inc(linhas);
           Inc(LocalLinha);
           if LocalLinha >= Incremento then
           begin
               INCREMENTO := 37+19;
               Formate(InicioPagina,LocalLinha,1,13,indset);
               LocalLinha := 0;
               Inc(linhas,1);
               InicioPagina := linhas+1;
               Linhas := Cabecalho(Linhas,indset,Data1,DAta2);
           end;
           LinhaStr := IntToStr(linhas);
           PinteLinha(indset,linhas);
       end;

     end;
     if (LSomaCentro.Count > 0) and (not tipoprod)then
     begin
       tcampo := '=SUM(';
       for i := 0 to (LSomaCentro.Count - 1) do
       begin
          if i <> 0 then
             tcampo := tcampo + '+';
          tcampo := tcampo + LSomaCentro.Strings[i];
       end;
       tcampo := tcampo + ')';
       for numcol := 2 to 7 do
          Range[Letras[numcol]+LinhaCentro,Letras[numcol]+LinhaCentro].FormulaR1C1 :=
                  tcampo;

       LSomaCentro.Clear;
       tcampo := '';
     end;
     if (ListaSoma.Count > 0) and (not tipoprod) then
     begin
       tcampo := '=SUM(';
       for i := 0 to (ListaSoma.Count - 1) do
       begin
          if i <> 0 then
             tcampo := tcampo + '+';
          tcampo := tcampo + ListaSoma.Strings[i];
       end;
       tcampo := tcampo + ')';
       for numcol := 2 to 7 do
       begin
           Range[Letras[numcol]+LinhaSet,Letras[numcol]+LinhaSet].FormulaR1C1 :=
                  tcampo;
       end;

       ListaSoma.Clear;
       tcampo := '';
     end;
    end;
    if LocalLinha > 0 then    Formate(InicioPagina,LocalLinha+1,1,13,indset);
    Inc(indSet,1);
   end;


  end;


  txls :=   ExtractFilePAth(ParamStr(0))+prefixoExcel+
          Copy(formatDataArquivo(strTodate(medDataDe.text)),1,7)+'_a_'+Copy(formatDataArquivo(strTodate(medDataAte.text)),1,7)+'.xls';
  oPenDialog1.FileName := txls;
  if OpenDialog1.Execute then
  begin
    txls :=  oPenDialog1.FileName;
    if FileExists(txls) = true then   DeleteFile(txls);
    pFileNAme := txls;

    ActiveWorkBook.SaveAs(PFileName,EmptyParam,EmptyParam,EmptyParam,false,false,xlExclusive,
            EmptyPAram,true,EmptyParam,EmptyParam,EmptyParam,LCID);
  end
  else
     ActiveWorkBook.Close(false,EmptyParam,EmptyParam,LCID);
  Quit;


  finally

    ListaSoma.Free;
    LSomaCentro.Free;
    Disconnect;
    Screen.Cursor := VelhoCursor;
  end;
END;
oQuery.Active := false;
oQuery.Destroy;
QrMov.Active := false;
QrMov.Destroy;

oRelGerencial.TableProv.Active := false;
oRelGerencial.Destroy;

end;






function TFrm2SelCompleto.PreenchaPrecMedio(data1,data2:Tdate;tprod:string): double;
var
qrVendas : TAdoDataSet;
str : string;
begin
result := 1;
QrVendas := TAdoDataSet.create(self);

 str := 'select sum(valor) as vvalor,(sum(quant)) as vquant, (sum(valor)/(sum(quant))) as pmedio from vendas'+
   'where '+
   '  (VENDAS.DATA BETWEEN CTOD('''+FormatDateTime('mm/dd/yyyy',data1)+''') '+
                      'AND CTOD('''+FormatDateTime('mm/dd/yyyy',data2)+''') ) '+
   ' and (VENDAS.PROD = '''+tprod+''' )' ;

qrVendas := DevolveQuery(str,dmadofinan.PATH_ESCRITOR,'',qrVendas);
if qrVendas.RecordCount > 0 then
   result := qrVendas.Fieldbyname('pmedio').Value;

 qrVendas.destroy;


end;






end.
