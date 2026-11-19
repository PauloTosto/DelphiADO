unit Funcoes;


interface

uses
  Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, DB,    ExtCtrls, Mask,registry,variants; // Ntable1,
//  QuickRpt,QRCtrls, QRextra;

 { type

  TDadosParceiro = class(TObject)
  public
   codParc      : string;
   nContra      : string;
   Gleba        : string;
   inicio       : tdate;
   fim          : tdate;
   EParceiro : boolean;
   constructor create(tqua,tgleba,tprod:string;tdata:TDate);
  end;



  function NumeroValido(tcampo:string;quantos:cardinal):Integer;
  function ConvertaStr(ttext:string;quantos:Integer):string;
  function ConvertaStrZero(ttext:string;quantos:Integer):string;

  function TestaParceiro(tcod:string;oTable2:TTable):Boolean;
  function TestaGleba(tcod:string):Boolean;
 // function ProximoContrato(oTable:TTable1;quantos:cardinal):string;
 // function ProximoSubCod(oTable:TTable1;quantos:cardinal):string;
  procedure CopiaArquivos(ArqEnt,ArqSai : String); //365 dicas..pg.264
  function GlebaDesc(tcod:string;Dm:TDataModule):string;
  function Plantacoes(tcod:string):TStringList;
  function DetalhesPlantacoes(tsetor,tgleba,tquadra:string):TStringList;
  function Idade(nasc,hoje:TDate):Double;
  function DataExtendida(tdata:TDate):string;


  function GlebaAtual(DM:TDataModule;qua:string;tdata:TDate):string;
  function Gleba_pela_Data(DM:TDataModule;qua:string;tdata:TDate):string;

  function ProdutoDesc(tcod:string):string;
  function GetAveCharSize(Canvas: TCanvas): TPoint;
  function EParceiro(tcod:string;Dm:TDataModule;tdata:TDate):string;
  function Ver_Parceria(tqua,tgleba,tprod:string;tdata:TDate):Boolean;
  function DadosParceiro(tcod,tprod:string;Dm:TDataModule;tdata:TDate):TStringList;
  function PArceiroDesc(tcod:string;Dm:TDataModule):string;
  function ParceiroPelaGleba(tgleba:string;Dm:TDataModule;tdata:TDate):string;
//  function ParceironoProdutoGleba(tgleba,tprod:string;Dm:TDataModule;tdata:TDate):Boolean;
  function ModeloCentro(tcod:string):string;
  function ModeloDesc(tcod:string):string;
  function ModeloCultura(tcod:string):string;
  function ModeloNatureza(tcod:string):string;
  function ModeloProduto(tcod:string):string;
  //function ModeloCod(tcod:string):string;
  function ServicoDesc(tcod:string):string;
  function NomedaEmpresa(tcod:string):string;
  //function ServicoCod(tcod:string):string;
  function ServicoUnid(tcod:string):string;
  function CulturaDesc(tcod:string):string;
  function VariedadeCulturaDesc(tcod,tcult:string):string;
  function CavaloCulturaDesc(tcod,tcult:string):string;
  function TipoMOvDesc(tcod:integer):string;
  function TipoMOvTPMOV(tcod:String):integer;

  // listaPartilha e selpartilha
  function checkstrtoInt(tcampo:string):integer;
  function formatDataArquivo(tdata:TDate):string;
 function Complete(tcampo:string;quantos:integer):string;
 function CompleteDireita(tcampo:string;quantos:integer):string;
 function checkstrtoFloat(tcampo:string):double;
 function checkFloattostr(tcampo:double):string;
 function SetorDesc(tcod:string):string;
 function PTInttoStr(numero:Integer;quantos:Integer):string;

 function CLTCadNome(tcod:string):string;
 function AssocNome(tcod:string):string;

 function CLTCadNCart(tcod:string):string;
 function CLTCadSerie(tcod:string):string;
 function CLTNumeroTrab(tcod:string):string; // codigo oficial do Trabalhador

 function ProdutoUnid(tcod:string):string;

 function CLTCadCod(tnome:string):string;
 function CLTCadCentro(tcod:string):string;
 function CLTAvulsoCentro(tcod:string):string;

 function UmAnoAMais(tdata:TDateTime):TDateTime;
 function UmAnoAMenos(tdata:TDateTime):TDateTime;
 function NovaDataAquis(tcod:string;tadmi:TDateTime):TDateTime;

 function CompleteString(Canvas:TCanvas;tcampo:string;quantos:integer;direita:boolean):string;
 procedure PegaUsuarioeCompanhia(var Usuario,companhia: String);
 function TransfUnid(tvalor:double;ParaArroba:Boolean):double;
 function ValorLiteral(tvalor:string):string;
 function Posicione(tcampo:string;tam1,tam2:integer):TStrings;
 function CalcSalMedio(tcod:string;tinicio,tfim:TDateTime;tsalmin:double):double;
 function Domingo_HExtra(thoras,tsal:double):double;
 function Normal_HExtra(thoras,tsal:double):double;
 function Noturno_HExtra(thoras,tsal:double):double;
 function EMenor(tnasc,thoje:TDateTime;tidadelimite:integer):Boolean;
 function tireHifen(tcampo:string):string;
 function TestaArea(tcod:string;oTable:TTable):Boolean;
 function SetorAtual(tgleba:string):string;
 function NegocioAtual(tsetor:string):Integer;
 function SetorAtualData(tgleba:string;tdata:TDateTime):string;
 function Incra(tcod:string):string; // pega na tabela livro
 function IdadeAnos(nasc,hoje:TDate):integer;
 function GlebacomContrato(tgleba:string;inicio,fim:TDateTime):string;
 function PrecoItemsPrg(num_mod,arq,chave,codser:string;tdata:TDate;tsetor,tgleba:string):double;
 function MesLiteral(mes:integer):string;
 //function EstoqueDesc(tcod:string):string;
 function EstoqueUnid(tcod:string):string;
 function ClassMatEstoque(tcod:string):String;
 function PesqPreco(oTable:TTable;tsetor,tgleba,num_mod,arq,codser,chave:string;tdata:Tdate):double;
 function ptcopy(tcampo:string;i,j:integer):string;
 function GetAveMaiuscula(Canvas: TCanvas): TPoint;
 function ptRound(tvalor : double; numero : cardinal):double;
 function ptTruncRound(tvalor : double; numero : cardinal):double;
 function UltimoDiaMes(tdata:TDateTime):TDateTime;
 function PrimeiroDiaMes(tdata:TDateTime):TDateTime;
 function ColunaValida(A : array of integer; numero : integer):boolean;
 //function DescClassMat(tcod:string):string;
// function CodClassMat(tcod:string):string;

 function ptstrtodate(tcod:string):TdateTime;

 function PegPlantas(tquadra,tcult:string):double;
 function PegHectares(tquadra:string):double;
 function PegCaixas(tquadra:string;dtaponto,dtafim:tdate):double;


 function EMaior(ttotal,tvalor:double) : boolean;
 function TireosDecimais(tlit:string):string;

 function DataRetornoFerias(tdata:TDateTime):TDateTime;
 function DataPgINSS(tdata:TDateTime):TDateTime;
 function DataPgFGTS(tdata:TDateTime):TDateTime;

 function NPeridoDecimo(tinicio,tfim:TDateTime;ttrab:string) : integer;
 function VlrAdiantDecimo(tinicio,tfim:TDateTime;ttrab:string) : double;
 function Descomprime(campo:string):TStrings;
function PEGDiretorio(ArqEnt,CODIGO : String):string;





function SituacaoProdOrdem(tprod,tsafra,tcont,tcliente:string;tdata:TDateTime;tsdoquant,tsdovalor:double):Boolean;
}

type
 PLantioObj = class(TObject)
  cult      : string;
  Variedade : string;
  adultos   : double;
  emdesenv  : double;
 end;


 TObjPreco = class(TObject)
    preco : double;
 end;

 TObjetoVariant = class(TObject)
   bookmark : TBookMark;//OleVariant;
 end;

 TRegistroFin = class(TObject)
  data    : string;
  forn    : string;
  valor   : double;
  hist    : string;
  doc     : string;
  doc_fisc     : string;
  ctafinan : string;
  ListBMark   : TList;
  impcheque : char;
end;


 TRegRelatorio = Class(TObject)  // objeto do frelclt
    cod : string;
    SALARIO : double;   //
    GRATIF : double;   //
    INSS : double;    //
    IRFONTE : double;    //
    SALFAM  : double;  //
    EDUC  : double;  //
    TERC  : double;  //
    FGTS : double; //
    DECIMO : double; // + fgts_dec
    FERIAS : double;   // + fgts_fe
    VLR_HXA : double;  //
    HX: double; //
    VLR_HXN : double;  //
    HXA: double; //
    HXN: double; //
    VLR_HXS : double;  // mlsa
    ISIND : double;  // mlsa
    Nome : string;
    ADIANT : Double;
    Categoria : string;
    CBO : string;
    data : tDatetime;
    Salbase : double;
    Ponto1 : array[1..16] of string;
    ponto2 : array[1..16] of string;
    hist1,hist2 : string;
    SALCONTRIB : double;
    BASEIRF : double;
    SALLIQ : double;
    TXINSS : double;
    CONTABANCO : string;
    Mensalista : boolean;
  end;



 { Tcacau_Dolar = Class
  private
   otable : TTable;
   //adoPrec
   indCacau : double;
   indDolar : double;
   dataref  : TdateTime;
   public
      constructor Create;
      destructor Destroy;
      procedure Cacau_Dolar(data : Tdatetime);
      Function Cacau : double;
      Function Dolar : double;
      Function Data : Tdatetime;
      Function ValoremCacau(vlrreal:double) : double;
      Function ValoremDolar(vlrreal:double) : double;
  end;
  }

  // EC 141/2026 - helpers data-aware.
  // Espelham dbo.fn_DivisorHorasExtras / dbo.fn_SegundoDSRAtivo no SQL
  // e TDataControlTrabalho.DivisorHE / SegundoDSRAtivo no C# (ClassLibTrabalho).
  // Manter as tres copias sincronizadas: mesmas datas, mesmos valores.
  // Corte em 16/12/2026 (e 16/12/2027). O parametro e a data do DIA: no mes em que o
  // divisor muda, horas de 1 a 15 usam o divisor anterior e as de 16 em diante o novo.
  function DivisorHE(fim: TDateTime): double;
  function SegundoDSRAtivo(fim: TDateTime): Boolean;

implementation
//uses DMTRABalho;


{constructor TCacau_Dolar.Create;
begin
   inherited create;
   indcacau := 0;
   indDolar := 0;
   oTable := dmtrab.tblIndPreco;
   with otable do
   begin
       indexname := 'IND1';
       if active = false then active :=true;
       IndexDefs.Update;
   end;
end;

destructor TCacau_Dolar.Destroy;
begin
   if otable.active then
      otable.active := false;
   inherited Destroy;
end;

procedure TCacau_Dolar.Cacau_Dolar(data : TdateTime);
begin
  indcacau := 0;
  indDolar := 0;
  with otable do
  begin
    SetKey;
    FieldbyName('DATA').AsDateTime := data;
    GotoNearest;
    while eof and not bof do
       Prior;
    if (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',Data) ) then
      while not bof  and (formatDateTime('yyyymm',FieldbyName('DATA').AsDateTime) > formatDateTime('yyyymm',Data) ) do
          Prior;
    if Bof then
       ShowMessage('Informe Indice')
    else
    begin
      indcacau := FieldbyName('CACAU').asFloat;
      indDolar := FieldbyName('DOLAR').asFloat;
      dataref := data;
    end;
  end;

end;

function TCacau_Dolar.Cacau:double;
begin
 result := indcacau;
end;

function TCacau_Dolar.Dolar:double;
begin
 result := indDolar;
end;

function TCacau_Dolar.Data:TdateTime;
begin
 result := Dataref;
end;
Function TCacau_Dolar.ValoremCacau(vlrreal:double) : double;
begin
 if indcacau <> 0 then
    result := ptRound(vlrreal/indcacau,2)
 else
    result := 0;
end;

Function TCacau_Dolar.ValoremDolar(vlrreal:double) : double;
begin
 if indDolar <> 0 then
    result := ptRound(vlrreal/indDolar,2)
 else
    result := 0;
end;

function GetAveMaiuscula(Canvas: TCanvas): TPoint;
var
  I: Integer;
  Buffer: array[0..25] of Char;
begin
  for I := 0 to 25 do Buffer[I] := Chr(I + Ord('A'));
 // for I := 0 to 25 do Buffer[I + 26] := Chr(I + Ord('a'));
  GetTextExtentPoint(Canvas.Handle, Buffer, 26, TSize(Result));
  Result.X := Result.X div 26;
end;




function ConvertaStr(ttext:string;quantos:Integer):string;
var
num : Integer;
begin
num := NumeroValido(ttext,cardinal(quantos));
if num = 0 then
   result := ' '
else
   result := inttostr(num);

while strlen(PChar(result)) < cardinal(quantos) do
   result := ' '+result;
end;

function ptstrtodate(tcod:string):TdateTime;
begin
try
  result := strtodate(tcod);
except
  result := null;
end;
end;


function ConvertaStrZero(ttext:string;quantos:Integer):string;
var
num : Integer;
begin
num := NumeroValido(ttext,cardinal(quantos));
if num = 0 then
   result := '0'
else
   result := inttostr(num);

while strlen(PChar(result)) < cardinal(quantos) do
   result := '0'+result;
end;


function NumeroValido(tcampo:string;quantos:cardinal):Integer;
var
i : Integer;
x : integer;
begin
tcampo := trim(tcampo);
i := Pos(' ',tcampo);
result := 0;
if i > 1 then
   begin
   x := (integer(quantos)+1) - i;
   Delete(tcampo,i,x);
   end;


try
 begin
   i := strtoint(tcampo);
   result := i;
 end
except
 on EConvertError do
        ShowMessage('Numero Invalido');
 end;
end;


{function TestaGleba(tcod:string):Boolean;
begin
   with DmTrab.tblGlebas do
   begin
    if Active = false then
        Active := true;
    IndexDefs.Update;
    IndexName := 'IGLE1';
    SetKey;
    FieldbyName('COD').AsString := tcod;
    result := GoToKey;
    end;
end;

function TestaParceiro(tcod:string;oTable2:TTable):Boolean;
begin
    OTable2.Active := true;
    try
    with oTable2 do
    begin
       IndexName := 'IPAR1';
       SetKey;
       FieldbyName('COD').AsString := tcod;
       result := GoToKey;
    end;
    finally
       oTable2.Close;
    end;
end;

function ProximoContrato(oTable:TTable1;quantos:cardinal):string;
var
tcod : string;
tcontra : string;
Table2 : TTable;
tnum : Integer;
begin
    tcod := oTable.FieldByName('COD').Value;
    Table2 := TTable.Create(oTable.Owner);
    Table2.Name := 'tbPesquisa';
    Table2.DataBaseName := TTable(oTable).DataBaseName;
    Table2.TableName := TTable(oTable).TableName;
    Table2.IndexFiles := TTable(oTable).IndexFiles;
    Table2.Active := true;
    Table2.IndexDefs.Update;
    Table2.IndexName := 'ICON2';
//    bMark := Table2.GetBookMark;
    Table2.SetKey;
    Table2.FieldbyName('COD').AsString := tcod;
    Table2.FieldbyName('NCONTRA').AsString := '';
    Table2.GoToNearest;
    tcontra := '0';
    try
      while (Table2.FieldbyName('COD').value = tcod) and
         not(Table2.Eof = true) do
      begin
         if (not Table2.FieldByName('NCONTRA').isNull) then
            tcontra := Table2.FieldByName('NCONTRA').Value;
         Table2.Next;
      end;
  //    Table2.GoToBookMark(BMark);
   //   Table2.FreeBookMark(bMark);
    finally
       Table2.Close;
      Table2.Destroy;
    end;
    if strlen(pchar(tcontra)) > (quantos-1) then
       delete(tcontra,quantos,1);
    tnum := NumeroValido(tcontra,quantos);
    result := inttostr(tnum+1);
    while strlen(PChar(result)) < (quantos-1) do
          result := ' '+result;
    result := result + ' ';
end;

function ProximoSubCod(oTable:TTable1;quantos:cardinal):string;
var
tcod : string;
tsub : string;
Table2 : TTable;
tnum : Integer;
begin
    tcod := oTable.FieldByName('COD').Value;
    Table2 := TTable.Create(oTable.Owner);
    Table2.Name := 'tbFamPesq';
    Table2.DataBaseName := TTable(oTable).DataBaseName;
    Table2.TableName := TTable(oTable).TableName;
    Table2.IndexFiles := TTable(oTable).IndexFiles;
    Table2.Active := true;
    Table2.IndexDefs.Update;
    Table2.IndexName := 'IFAM1';
//    bMark := Table2.GetBookMark;
    Table2.SetKey;
    Table2.FieldbyName('COD').AsString := tcod;
  //  Table2.FieldbyName('SUBCOD').AsString := '';
    Table2.GoToNearest;
    tsub := '0';
    try
      while (Table2.FieldbyName('COD').value = tcod) and
         not(Table2.Eof = true) do
      begin
         if (not Table2.FieldByName('SUBCOD').isNull) then

            if comparestr(tsub,Table2.FieldByName('SUBCOD').Value) < 0 then
               tsub := Table2.FieldByName('SUBCOD').Value;
         Table2.Next;
      end;
  //    Table2.GoToBookMark(BMark);
   //   Table2.FreeBookMark(bMark);
    finally
       Table2.Close;
      Table2.Destroy;
    end;
    if strlen(pchar(tsub)) > (quantos-1) then
       delete(tsub,quantos,1);
    tnum := NumeroValido(tsub,quantos);
    result := inttostr(tnum+1);
    while strlen(PChar(result)) < (quantos-1) do
          result := ' '+result;
end;

function GlebaDesc(tcod:string;Dm:TDataModule):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
 //   oTable.TableName  := 'FAZEND.DBF';
 //   oTable.IndexFiles.Clear;
 //   oTable.IndexFiles.Add('FAZEND.CDX');
 //   oTable.Open;
 //   oTable.IndexDefs.Update;
 //   oTable.IndexName := 'IFAZ1'
    oTable.TableName  := 'GLEBAS.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('GLEBAS.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IGLE1';
    with oTable do
    begin
       SetKey;
       FieldbyName('COD').AsString := tcod;
       if GoToKey then
          result := oTable.FieldbyName('DESC').AsString;
    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
end;

function SetorDesc(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblSetores do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ISET1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 result := '';
 if GoToKey then
    result := FieldbyName('DESC').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;



function ProdutoDesc(tcod:string):string;
begin
 result := '';
 with DmTrab.tblCatProd do
    begin
    try
      if active = false then
         active := true;
      IndexDefs.Update;
      IndexName := 'ICAT1';
      SetKey;
      FieldbyName('COD').AsString := tcod;
      if GoToKey then
         result := FieldbyName('DESC').AsString;
    except
       ShowMessage('Erro ao Pesquisar Tabela');
       raise;
    end;
 end;
end;

function ProdutoUnid(tcod:string):string;
begin
 result := '';
 with DmTrab.tblCatProd do
    begin
    try
      if active = false then
         active := true;
      IndexDefs.Update;
      IndexName := 'ICAT1';
      SetKey;
      FieldbyName('COD').AsString := tcod;
      if GoToKey then
         result := FieldbyName('UNID_BENE').AsString;
    except
       ShowMessage('Erro ao Pesquisar Tabela');
       raise;
    end;
 end;
end;

procedure CopiaArquivos(ArqEnt,ArqSai : String);
var
StrmEnt, StrmSai : TFileStream;
begin
  if not FileExists(ArqEnt) then begin
     ShowMessage('Falta :'+arqent);
     exit;
  end;
  StrmEnt := TFileStream.Create(ArqEnt,fmOpenRead);
  try
    // if FileExists(ArqSai)
     StrmSai := TFileStream.Create(ArqSai,fmOpenWrite or fmCreate);
     try
       StrmSai.CopyFrom(StrmEnt,StrmEnt.size);
     finally
     StrmSai.Free;
     end;
  finally
     StrmEnt.Free;
  end;
end;


function PEGDiretorio(ArqEnt,CODIGO : String):string;
var
F: TextFile;
S: string;


begin
 result := '';


  if not FileExists(ArqEnt) then begin
     exit;
  end;



 // if OpenDialog1.Execute then
 // begin

 try
    AssignFile(F, arqent);
    Reset(F);
    while not SeekEof(F) do
    begin
      Readln(F, S);
      if pos(codigo,s) <> 0 then
         result := trim(copy(s,Length(codigo)+2,Length(s)));
    end;
    CloseFile(F);
  except
    CloseFile(F);
  end;
  if result <> '' then
  begin
     if copy(result,length(result),1) <> '\' then
        result := result+'\';
     if not directoryexists(result) then
     begin
        showmessage('Diretorio Invalido:'+result);
        result := '';
     end;

  end
end;


      //FileMode.Open,
           //   FileAccess.read);



function Idade(nasc,hoje:TDate):Double;
var
Ano2,Ano1,Mes2,Mes1,Dia2,Dia1: word;
begin
 DecodeDate(hoje,Ano2,Mes2,Dia2);
 DecodeDate(Nasc,Ano1,Mes1,Dia1);
 if Dia2 > Dia1 then
    if Mes2 > Mes1 then
       Dec(mes2)
    else begin
       Mes2 := 12;
       Dec(ano2);
    end;
 if Mes2 < Mes1 then begin
    Dec(ano2);
    Inc(mes2,12);
 end;
 Ano2 := Ano2 - Ano1;
 Mes2 := Mes2 - Mes1;
 result := integer(Ano2) + (integer(Mes2)/12);
end;





function IdadeAnos(nasc,hoje:TDate):integer;
var
Ano2,Ano1,Mes2,Mes1,Dia2,Dia1: word;
begin
 DecodeDate(hoje,Ano2,Mes2,Dia2);
 DecodeDate(Nasc,Ano1,Mes1,Dia1);
 if Dia2 > Dia1 then
    if Mes2 > Mes1 then
       Dec(mes2)
    else begin
       Mes2 := 12;
       Dec(ano2);
    end;
 if Mes2 < Mes1 then begin
    Dec(ano2);
    Inc(mes2,12);
 end;
 Ano2 := Ano2 - Ano1;
 Mes2 := Mes2 - Mes1;
 result := integer(Ano2);
end;


function Plantacoes(tcod:string):TStringList;
var
otable : TTable;
tqua : string;
ind1,ind2 : Integer;
oList : TList;
tsoma : integer;
begin
 with dmtrab do
 begin
 oTable := TTable.Create(tblQuadras.Owner);
 try
    Result := TStringList.Create;
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'PLANTIO.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('PLANTIO.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IPLA1';
    oTable.Active := true;
    with tblCultura do
    begin
        if Active = false then
           Active := true;
        IndexName := 'ICUL1';
   end;
    with tblQuadras do
    begin
        if Active = false then
           Active := true;
        IndexName := 'IQUA2';
        SetKey;
        FieldbyName('GLEBA').AsString := tcod;
        FieldbyName('QUA').AsString := '';
        GoToNearest;
        while (not eof) and (FieldbyName('GLEBA').AsString = tcod) do
        begin
            if FieldbyName('FIM').IsNull then begin
               tqua := FieldbyName('QUA').AsString;
               with otable do
               begin
                  SetKey;
                  FieldbyName('QUA').AsString := tqua;
                  FieldbyName('CULTURA').AsString := '';
                  FieldbyName('VARIEDADE').AsString := '';
                  GoToNearest;
                  while (not eof) and (FieldbyName('QUA').AsString = tqua) do
                  begin
                    tblCultura.SetKey;
                    tblCultura.FieldbyName('COD').AsString := FieldbyName('CULTURA').AsString;
                    if tblCultura.GotoKey then begin
                       ind1 := Result.Indexof(tblCultura.FieldbyName('DESC').AsString);
                       if (ind1 = -1) then begin
                          oList := TList.Create;
                          oList.Add(pointer(0));
                          oList.Add(pointer(0));
                          ind1 := Result.AddObject(tblCultura.FieldbyName('DESC').AsString,TObject(olist));
                       end;
                       if Idade(FieldbyName('DATA_PLANT').AsDateTime,Date) >= tblCultura.FieldbyName('INICIO_PRO').AsFloat then
                          ind2 := 0
                       else
                          ind2 := 1;
                       tsoma := Integer(TList(Result.Objects[ind1]).Items[ind2]);
                       if FieldbyName('TIPOMOV').AsString = 'E' then
                          tsoma := tsoma + FieldbyName('QUANT').AsInteger
                       else
                          tsoma := tsoma - FieldbyName('QUANT').AsInteger;

                       TList(Result.Objects[ind1]).Items[ind2] := pointer(tsoma);

                    end;
                    Next;
                  end;
               end;
            end;
          Next;
        end;
    end;
 finally
    oTable.Close;
    oTable.Destroy;
    if tblQuadras.Active = true then
       tblQuadras.Active := false;
    if tblCultura.Active = true then
       tblCultura.Active := false;
 end;
 end;
end;


function DetalhesPlantacoes(tsetor,tgleba,tquadra:string):TStringList;
var
otable : TTable;
tqua,tdesccult,tdescvar : string;
ind1,ind2: Integer;
oList : TStringList;
tsoma : integer;
tiniciocult :double;
objcampo, objVaried : PLantioObj;
ret : Boolean;

begin
 Result := TStringList.Create;
 with dmtrab do
 begin
 oTable := TTable.Create(tblQuadras.Owner);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'PLANTIO.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('PLANTIO.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IPLA1';
    oTable.Active := true;
    with tblCultura do
    begin
        if Active = false then
           Active := true;
        IndexName := 'ICUL1';
   end;
   with tblCultura do
   begin
        if Active = false then
           Active := true;
        IndexName := 'ICUL1';
   end;
   with tblVariedade do
   begin
        if Active = false then
           Active := true;
        IndexName := 'IVAR1';
   end;

   if tsetor <> '' then
   begin
      with tblGlebas do
      begin
        if Active = false then Active := true;
        IndexName := 'IGLE2';
        SetKey;
        FieldbyName('SETOR').AsString := tsetor;
        FieldbyName('COD').AsString   := '';
        GoToNearest;
      end;
   end;
   ret := true;
   while ret do
   begin
     if tsetor <> '' then
     begin
         if (not tblGlebas.eof) and (tblGlebas.FieldbyName('SETOR').AsString = tsetor) then
         begin
           if tblGlebas.FieldbyName('FIM').IsNull then
              tgleba := tblGlebas.FieldbyName('COD').AsString;
           tblGlebas.next;
         end
         else
         begin
           ret := false;
           continue;
         end;
     end;
     with tblQuadras do
     begin
        if Active = false then
           Active := true;

          IndexName := 'IQUA2';
          SetKey;
          FieldbyName('GLEBA').AsString := tgleba;
          if tquadra <> '' then
            FieldbyName('QUA').AsString := tquadra
          else
            FieldbyName('QUA').AsString := '';
          GoToNearest;

          while (not eof) and (FieldbyName('GLEBA').AsString = tgleba) do
          begin
            if (tquadra <> '') and (FieldbyName('QUA').AsString <> tquadra) then  break;
            if FieldbyName('FIM').IsNull then
            begin
               tqua := FieldbyName('QUA').AsString;
               with otable do
               begin
                  SetKey;
                  FieldbyName('QUA').AsString := tqua;
                  FieldbyName('CULTURA').AsString := '';
                  FieldbyName('VARIEDADE').AsString := '';
                  GoToNearest;
                  while (not eof) and (FieldbyName('QUA').AsString = tqua) do
                  begin
                    tblCultura.SetKey;
                    tblCultura.FieldbyName('COD').AsString := FieldbyName('CULTURA').AsString;
                    tdesccult := '';
                    tiniciocult := 0;
                    if tblCultura.GotoKey then
                    begin
                       tdesccult   := trim(tblCultura.FieldbyName('DESC').AsString);
                       tiniciocult := tblCultura.FieldbyName('INICIO_PRO').AsFloat;
                    end;
                    tblVariedade.SetKey;
                    tblVariedade.FieldbyName('CULTURA').AsString := FieldbyName('CULTURA').AsString;
                    tblVariedade.FieldbyName('COD').AsString := FieldbyName('VARIEDADE').AsString;
                    tdescvar := '';
                    //tiniciovar := 0;
                    if tblVariedade.GotoKey then
                    begin
                       tdescvar   := trim(tblVariedade.FieldbyName('DESC').AsString);
                        // o inicio passa a ser da variedade
                       if tblVariedade.FieldbyName('INICIO_PRO').AsFloat <> 0 then
                          tiniciocult := tblVariedade.FieldbyName('INICIO_PRO').AsFloat;
                    end;

                    ind1 := Result.Indexof(tdesccult);
                    if (ind1 = -1) then
                    begin
                       oList := TStringList.Create;
                       objcampo := PLantioObj.Create;
                       objcampo.cult := tdesccult;
                       objcampo.Variedade := '';
                       objcampo.adultos  := 0;
                       objcampo.emdesenv  := 0;
                       oList.AddObject('',ObjCampo);
                       ind1 := Result.AddObject(tdesccult,oList);
                       ind2 := 0;
                       ind1 := (result.Count-1);
                    end
                    else
                    begin
                       oList := TStringList(Result.objects[ind1]);
                       objcampo := PLantioObj(oList.objects[0]);
                    end;

                    if tdescvar <> '' then
                    begin
                       ind2 := oList.Indexof(tdescvar);
                       if (ind2 = -1) then
                       begin
                          objvaried      := PLantioObj.Create;
                          objvaried.cult      := tdesccult;
                          objvaried.Variedade := tdescvar;
                          objvaried.adultos  := 0;
                          objvaried.emdesenv  := 0;
                          oList.AddObject(tdescvar,objvaried);
                          ind2 := (oList.Count - 1);
                       end
                       else
                          objVaried := PLantioObj(oList.Objects[ind2]);
                    end;

                    if FieldbyName('TIPOMOV').AsString = 'E' then
                    begin
                       if (Idade(FieldbyName('DATA_PLANT').AsDateTime,Date) >= tiniciocult) then
                          objcampo.adultos := objcampo.adultos + FieldbyName('QUANT').AsInteger
                       else
                          objcampo.emdesenv := objcampo.emdesenv + FieldbyName('QUANT').AsInteger;
                    end
                    else
                       if (Idade(FieldbyName('DATA_PLANT').AsDateTime,Date) >= tiniciocult) then
                          objcampo.adultos := objcampo.adultos - FieldbyName('QUANT').AsInteger
                       else
                         objcampo.emdesenv := objcampo.emdesenv - FieldbyName('QUANT').AsInteger;
                    if ind2 <> -1 then
                    begin
                      if FieldbyName('TIPOMOV').AsString = 'E' then
                      begin
                        if (Idade(FieldbyName('DATA_PLANT').AsDateTime,Date) >= tiniciocult) then
                           objvaried.adultos := objvaried.adultos + FieldbyName('QUANT').AsInteger
                        else
                           objvaried.emdesenv := objvaried.emdesenv + FieldbyName('QUANT').AsInteger;
                      end
                      else
                        if (Idade(FieldbyName('DATA_PLANT').AsDateTime,Date) >= tiniciocult) then
                           objvaried.adultos := objvaried.adultos - FieldbyName('QUANT').AsInteger
                        else
                          objvaried.emdesenv := objvaried.emdesenv - FieldbyName('QUANT').AsInteger;

                    end;
                    Next;
                  end;
               end;
            end;
          Next;
        end;
     end;
     if tsetor = '' then ret := false;
   end;
 finally
    oTable.Close;
    oTable.Destroy;
    if tblQuadras.Active = true then
       tblQuadras.Active := false;
    if tblCultura.Active = true then
       tblCultura.Active := false;
    if tblGlebas.Active = true then
       tblGlebas.Active := false;
 end;
 end;
end;




function DataExtendida(tdata:TDate):string;
const meses : array[1..12] of PChar = ('Janeiro','Fevereiro','Março','Abril',
            'Maio','Junho','Julho','Agosto',
            'Setembro','Outubro','Novembro','Dezembro');
var
Ano,Mes,Dia: word;
begin
 DecodeDate(tdata,Ano,Mes,Dia);
// meses :=
 result := inttostr(integer(dia)) + ' de '+meses[integer(mes)]+
            ' de ' + inttostr(integer(Ano));
end;

function Gleba_pela_Data(DM:TDataModule;qua:string;tdata:TDate):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'QUADRAS.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('QUADRAS.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IQUA3';
    with oTable do
    begin
       SetKey;
       FieldbyName('QUA').AsString := qua;
       FieldbyName('INICIO').AsString := '';
       GoToNearest;
       while (not eof) and (FieldbyName('QUA').AsString = qua) do
       begin
          if (trunc(FieldbyName('INICIO').asDatetime) <= tdata)  and
              (trunc(FieldbyName('FIM').asDatetime) >= tdata)  then

         begin
           result := FieldbyName('GLEBA').AsString;
           exit;
         end;
         if  (FieldbyName('FIM').isNull) then
         begin
           result := FieldbyName('GLEBA').AsString;
           exit;
         end;
         next;
       end;

    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
end;

function GlebaAtual(DM:TDataModule;qua:string;tdata:TDate):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'QUADRAS.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('QUADRAS.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IQUA3';
    with oTable do
    begin
       SetKey;
       FieldbyName('QUA').AsString := qua;
       FieldbyName('INICIO').AsString := '';
       GoToNearest;
       while (not eof) and (FieldbyName('QUA').AsString = qua) do
       begin
         if (FieldbyName('FIM').isNull) then
         begin
           result := FieldbyName('GLEBA').AsString;
           exit;
         end;
         next;
       end;

    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
end;

function Ver_Parceria(tqua,tgleba,tprod:string;tdata:TDate):Boolean;
var
tactive : boolean;
tindex : string;
bMark : TBookMark;
begin
 result := false;
 try

    with dmTrab.tblPrgArea do
    begin
       tactive := active;
       tindex := IndexName;
       if active = false then active := true;
       bMArk := GetBookMark;
       IndexName := 'IPRG2';
       IndexDefs.Update;
       SetKey;
       FieldbyName('GLEBA').AsString := tgleba;
       FieldbyName('PROD').AsString := tprod;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tgleba)
         and (FieldbyName('PROD').AsString = tprod)   do
       begin
          if (fieldbyName('QUA').isNull) or
              (fieldbyName('QUA').asString = tqua) then
          begin
            if (trunc(tdata) >= trunc(FieldbyName('INICIO').asDateTime)) and
                (trunc(tdata) <= trunc(FieldbyName('FIM').asDateTime)) then
             begin
               result := true;
               break;
             end;
          end;
         next;
       end;
       if tindex <> 'IPRG2' then
       begin
          IndexName := tindex;
          IndexDefs.Update;
       end;
       GotoBookMark(bMark);
       FreeBookMark(bMark);
       active := tactive;
    end;

 except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;

 end;

end;




function ptRound(tvalor : double; numero : cardinal):double;
const
  divisor : array[1..5] of Integer = (10,100,1000,10000,100000);
begin
result := tvalor;
if numero > 5 then
begin
  ShowMessage('Limite de PtRound = 5');
  exit;
end;

try
 result := (round(tvalor * divisor[numero])/divisor[numero]);
except
 result := tvalor;
 raise;
end;
end;

function tireosdecimais(tlit:string):string;
var
i : integer;
begin
  result := '';
  for i := 1 to Length(tlit)  do
    if ((tlit[i] <> ',') and (tlit[i] <> '.')) then
       result  := result + tlit[i]
    else
       break;

end;

function ptTruncRound(tvalor : double; numero : cardinal):double;
const
  divisor : array[1..5] of double = (10.0,100.0,1000.0,10000.0,100000.0);
var
  tint : double;
  tfrace : double;
  tfraceint : integer;
  tlit : string;
begin
result := tvalor;
if numero > 4 then
begin
  ShowMessage('Limite de PtTruncRound = 4');
  exit;
end;
if numero < 2 then
begin
  ShowMessage('Limite de PtTruncRound > 1');
  exit;
end;


try
 if tvalor > 19 then
    tint := int(tvalor)
 else
    tint := int(tvalor);

 tfrace := (tvalor - tint);
 tfrace := tfrace * divisor[numero];
// tfrace := tfrace / divisor[numero-1];
 if tfrace > 0 then
 begin
    tlit := format('%2.1f',[tfrace]);
    tlit := tireosdecimais(trim(tlit));
    tfraceint := strtoint(tlit);
    tfrace := tfraceint/ divisor[numero];
 end;

 result := tint + tfrace;
except
 result := tvalor;
 raise;
end;
end;

function EParceiro(tcod:string;Dm:TDataModule;tdata:TDate):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'PRGAREA.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('PRGAREA.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IPRG2';
    with oTable do
    begin
       SetKey;
       FieldbyName('GLEBA').AsString := tcod;
       FieldbyName('PROD').AsString := '';  //tprod;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tcod)
          do  begin
          if (tdata >= FieldbyName('INICIO').asDateTime) and
             (tdata <= FieldbyName('FIM').asDateTime)
           then
             begin
               result := FieldbyName('COD').AsString;
               break;
             end;
         next;
       end;

    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
 if result = '' then begin
    result := 'Sem Parceiro ';
    exit;
 end;
 result := ParceiroDesc(result,dm);
end;

function DadosParceiro(tcod,tprod:string;Dm:TDataModule;tdata:TDate):TstringList;
var
otable : TTable;
begin
 result := TStringList.Create;
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'PRGAREA.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('PRGAREA.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IPRG2';
    with oTable do
    begin
       SetKey;
       FieldbyName('GLEBA').AsString := tcod;
       FieldbyName('PROD').AsString := tprod;  //tprod;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tcod)
          do  begin
          if tprod <> '' then
          begin
             if tprod <> FieldbyName('PROD').AsString then
             begin
               next;
               continue;
             end;
          end;

          if (tdata >= FieldbyName('INICIO').asDateTime) and
             (tdata <= FieldbyName('FIM').asDateTime)
           then
             begin
               if Result.Count < 1 then
               begin
                  Result.Add(ParceiroDesc(FieldbyName('COD').AsString,dm));
                  result.Add(FormatDateTime('dd/mm/yyyy',FieldbyName('INICIO').asDateTime));
                  result.Add(FormatDateTime('dd/mm/yyyy',FieldbyName('FIM').asDateTime));
               end;
               result.Add(FieldbyName('QUA').asString);
               //break;
             end;
         next;
       end;

    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
 if result.Count < 1 then
    exit;

// result.Strings[0] := ParceiroDesc(result.Strings[0],dm);
end;



function ParceiroDesc(tcod:string;Dm:TDataModule):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'PARCEIRO.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('PARCEIRO.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'IPAR1';
    with oTable do
    begin
       SetKey;
       FieldbyName('COD').AsString := tcod;
       if GoToKey then
          result := oTable.FieldbyName('NOME').AsString;
    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
end;

function ParceiroPelaGleba(tgleba:string;Dm:TDataModule;tdata:TDate):string;
var
otable : TTable;
begin
 result := '';
 oTable := TTable.Create(Dm);
 try
    oTable.DataBAseName := 'DBCAMPO';
    oTable.TableName  := 'CONTRATO.DBF';
    oTable.IndexFiles.Clear;
    oTable.IndexFiles.Add('CONTRATO.CDX');
    oTable.Open;
    oTable.IndexDefs.Update;
    oTable.IndexName := 'ICON3';
    with oTable do
    begin
       SetKey;
       FieldbyName('GLEBA').AsString := tgleba;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tgleba)
          do  begin
          if (tdata >= FieldbyName('INICIO').asDateTime) and
             (tdata <= FieldbyName('FIM').asDateTime)
           then
             begin
               result := FieldbyName('COD').AsString;
               break;
             end;
         next;
       end;

    end;
 finally
    oTable.Close;
    oTable.Destroy;
 end;
 if result = '' then begin
    result := 'Sem Parceiro ';
    exit;
 end;
 result := ParceiroDesc(result,dm);

end;



function ModeloCentro(tcod:string):string;
const
 tipos    : array[0..4] of char = ('I','M','C','P','O');
 SigTipos : array[0..4] of string = ( 'INV', 'M.I.','CUST','PARC','OUTG');
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IMOD3';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUM').AsString := tcod;
 FieldbyName('COD').AsString := '';
 GotoNearest;
 if (not eof) and (FieldbyName('NUM').AsString = tcod) then
 begin
    for i := 0 to High(tipos) do
        if FieldbyName('TIPO').AsString = tipos[i] then break;
    result := trim(CulturaDesc(FieldbyName('PROD').AsString));
    if i < 3 then result := result  + ' '+ SigTipos[i];
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;

function ModeloDesc(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IMOD3';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUM').AsString := tcod;
 FieldbyName('COD').AsString := '';
 GotoNearest;
 if (not eof) and (FieldbyName('NUM').AsString = tcod) then
 begin
    result := FieldbyName('DESC').AsString;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;

function ModeloCultura(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IMOD3';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUM').AsString := tcod;
 FieldbyName('COD').AsString := '';
 GotoNearest;
 if (not eof) and (FieldbyName('NUM').AsString = tcod) then
 begin
    result := FieldbyName('PROD').AsString;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;

function ModeloProduto(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IMOD3';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUM').AsString := tcod;
 FieldbyName('COD').AsString := '';
 GotoNearest;
 if (not eof) and (FieldbyName('NUM').AsString = tcod) then
 begin
    result := FieldbyName('CULT').AsString;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;

function ModeloCod(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;

 velhoindex := IndexName;
 IndexName := 'IMOD5';
 IndexDefs.Update;
 bMark := GetBookMark;
 SetKey;
 FieldbyName('DESC').AsString := tcod;
 GotoKey;
 if (not eof) then
 begin
    result := FieldbyName('NUM').AsString;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;



function ModeloNatureza(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblModelo do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IMOD3';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUM').AsString := tcod;
 FieldbyName('COD').AsString := '';
 IF GotoKey then
 begin
      if trim(FieldbyName('Tipo').asString) = 'I' then
       result := 'INVESTIMENTO '
    else if trim(FieldbyName('Tipo').asString) = 'M' then
       result := 'MANUT.INVEST.'
    else if trim(FieldbyName('Tipo').asString) = 'C' then
       result := 'CUSTEIO      '
    else if trim(FieldbyName('Tipo').asString) = 'R' then
       result := 'RECEITA      '
    else if trim(FieldbyName('Tipo').asString) = 'T' then
       result := 'TRANSFERENCIA'
    else   if trim(FieldbyName('Tipo').asString) = 'P' then
       result := 'CUST.PARCEIRO'
    else   if trim(FieldbyName('Tipo').asString) = 'O' then
       result := 'CUST.OUTORGAN'

    else if trim(FieldbyName('Tipo').asString) = '' then
       result := 'Sem Definição';

 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;


function ServicoDesc(tcod:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 result := '';
 with DmTrab.tblServico do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'ISERV1';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 if GoToKey then
    result := FieldbyName('DESC').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;


function NomedaEmpresa(tcod:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 tcod := '00000000';
 result := '';
 with DmTrab.tblPlacon do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'IPLA1';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('NUMCONTA').AsString := tcod;
 if GoToKey then
    result := FieldbyName('DESCRICAO').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;



function ServicoCod(tcod:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 result := '';
 with DmTrab.tblServico do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'ISERV2';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('DESC').AsString := tcod;
 if GoToKey then
    result := FieldbyName('COD').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;


function ServicoUnid(tcod:string):string;
var
bMark :TBookMark;
velhoIndex : string;
begin
 result := '';
 with DmTrab.tblServico do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'ISERV1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 if GoToKey then
    result := FieldbyName('UNID').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
end;
end;

function CulturaDesc(tcod:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 result := '';
 with DmTrab.tblCultura do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'ICUL1';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 if GoToKey then
    result := FieldbyName('DESC').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;

function VariedadeCulturaDesc(tcod,tcult:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 result := '';
 with DmTrab.tblVariedade do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'IVAR1';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 FieldbyName('CULTURA').AsString := tcult;
 if GoToKey then
    result := FieldbyName('DESC').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;

function CavaloCulturaDesc(tcod,tcult:string):string;
var
bMark :TBookMark;
velhoIndex : string;

begin
 result := '';
 with DmTrab.tblcavalo do
 begin
 if active = false then active :=true;
 velhoindex := IndexName;
 IndexDefs.Update;
 IndexName := 'ICAV1';

 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 FieldbyName('CULTURA').AsString := tcult;
 if GoToKey then
    result := FieldbyName('DESC').AsString;

 GoToBookMark(BMark);
 FreeBookMark(bMark);

 IndexName := velhoIndex;
 end;
end;


function CLTNumeroTrab(tcod:string):string; // codigo oficial do Trabalhador
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('NUMERO').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;


function CLTCadNCart(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('CARTTRAB').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;



function CLTCadSerie(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('SERIE').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
end;
end;

function CLTCadNome(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('NOMECAD').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;




function CLTCadCentro(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTCad do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('GLECAD').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;

function CLTAvulsoCentro(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
  tactive : boolean;
begin

 result := '';
 with DmTrab.tblCLTAvulso do
 begin
  tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'IAV1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('CODCAD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('GLECAD').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
  active := tActive;
 end;
end;


function AssocNome(tcod:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
 tactive : boolean;
begin
 result := '';
 with DmTrab.tblCoopCad do
 begin
 tactive := active;
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICOO1';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('COD').AsString := tcod;
 if GotoKey  then
    result := FieldbyName('NOME').AsString;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 active := tActive;
 end;
end;

function CLTCadCod(tnome:string):string;
var
 i : integer;
 bMark :TBookMark;
 velhoIndex : string;
begin
 result := '';
 with DmTrab.tblCLTCad do
 begin
 if active = false then active :=true;
 IndexDefs.Update;
 velhoindex := IndexName;
 IndexName := 'ICLTC2';
 bMark := GetBookMark;
 SetKey;
 FieldbyName('NOMECAD').AsString := tnome;
 GotoKey;
 if (not eof)  then
 begin
    result := FieldbyName('CODCAD').AsString;
 end;
 GoToBookMark(BMark);
 FreeBookMark(bMark);
 IndexName := velhoIndex;
 end;
end;




function checkstrtoInt(tcampo:string):integer;
begin
 if trim(tcampo) = '' then
    result := 0
 else
    try
    result := strtoint(tcampo);
    except
     result := 0;
     showmessage('problemas de Converter inteiro');
    end;
end;

function checkstrtoFloat(tcampo:string):double;
var
tcampo2 : string;
i : integer;
begin

 if trim(tcampo) = '' then
    result := 0
 else
    try
    tcampo := trim(tcampo);
    if (length(tcampo) > 3) and (copy(tcampo,length(tcampo)-2,1) = '.') then
       tcampo := copy(tcampo,1,length(tcampo)-3)+','+copy(tcampo,length(tcampo)-1,2);

    while Pos('.',tcampo) > 0 do
    begin
       tcampo2 := '';
       for i := 1 to length(tcampo) do
           if tcampo[i] <> '.' then
              tcampo2 := tcampo2 + tcampo[i];
       tcampo := tcampo2;
    end;
    result := strtofloat(tcampo);
    except
     result := 0;
     showmessage('problemas de Converter Numero Double');
    end;
end;

function checkFloattostr(tcampo:double):string;
begin
result := floattostrf(tcampo,ffNumber,12,2);
end;


function formatDataArquivo(tdata:TDate):string;
var
Ano,Mes,Dia: word;
tcampo : string;
begin
 DecodeDate(tdata,Ano,Mes,Dia);
 tcampo := inttostr(mes);
 if length(tcampo) < 2 then
    tcampo := '0'+tcampo;
 result := inttostr(ano)+'_'+ tcampo;
 tcampo := inttostr(dia);
 if length(tcampo) < 2 then
    tcampo := '0'+tcampo;
 result := result+'_'+tcampo;
 end;

function Complete(tcampo:string;quantos:integer):string;
begin
result := tcampo;
while Length(result) < quantos do
   result := ' '+result;
end;

function CompleteDireita(tcampo:string;quantos:integer):string;
begin
result := tcampo;
while Length(result) < quantos do
   result := result+' ';
end;



function GetAveCharSize(Canvas: TCanvas): TPoint;
var
  I: Integer;
  Buffer: array[0..51] of Char;
begin
  for I := 0 to 25 do Buffer[I] := Chr(I + Ord('A'));
  for I := 0 to 25 do Buffer[I + 26] := Chr(I + Ord('a'));
  GetTextExtentPoint(Canvas.Handle, Buffer, 52, TSize(Result));
  Result.X := Result.X div 52;
end;



function PTInttoStr(numero:Integer;quantos:Integer):string;
begin
result := InttoStr(Numero);
while strlen(PChar(result)) < cardinal(quantos) do
   result := ' '+result;
end;

function UmAnoAMais(tdata:TDateTime):TDateTime;
var
dia,mes,ano:Word;
begin
  DecodeDate(tdata,ano,mes,dia);
  INC(ano);
  if (mes = 02) and (dia = 29) then
  begin
     dia := 28;
  end;
  result := EncodeDate(Ano,mes,dia)
end;

function UmAnoAMenos(tdata:TDateTime):TDateTime;
var
dia,mes,ano:Word;
begin
  DecodeDate(tdata,ano,mes,dia);
  DEC(ano);
  if (mes = 02) and (dia = 29) then
  begin
    dia := 28;
  end;
  result := EncodeDate(Ano,mes,dia);
end;


function NovaDataAquis(tcod:string;tadmi:TDateTime):TDateTime;
var
 bMark :TBookMark;
 velhoIndex : string;
begin
 with DmTrab.tblFerias do
 begin
    if active = false then active :=true;
    IndexDefs.Update;
    velhoindex := IndexName;
    IndexName := 'IRFER1';  //ordem cod+data_aqui
    bMark := GetBookMark;
    result := tadmi-1;
    setkey;
    FieldbyName('COD').asString := tcod;
    FieldbyName('AQUIS_INI').asDateTime := tadmi;
    gotoNearest;
    while (not eof) and (FieldbyName('COD').asString = tcod) do
    begin
       result := FieldbyName('AQUIS_FIM').asDateTime;
       Next;
    end;
    // defina a data de vencimento da férias mais antiga e não paga
    result := UmAnoaMais(result+1)-1;

    GoToBookMark(BMark);
    FreeBookMark(bMark);

    IndexName := velhoIndex;
 end;
end;


function CompleteString(Canvas:TCanvas;tcampo:string;quantos:integer;direita:boolean):string;
var
R : TRect;
P : TPoint;
begin
result := tcampo;

P := GetAveCharSize(Canvas);
while ((Canvas.TextWidth(result)+p.x) < quantos)  do
begin
   if direita then
      result := result+ ' '
   else
   begin
      result := ' '+result;
   end;

end;

end;


procedure PegaUsuarioeCompanhia(var Usuario,companhia: String);
var
Reg : Tregistry;
begin
 usuario := '';
 companhia := 'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA
 companhia := '';
{$ENDIF
    // rever essa rotina
end;

function TransfUnid(tvalor:double;paraArroba:boolean):double;

begin
if tvalor = 0 then
begin
  result := 0;
  exit;
end;
if  ParaArroba = true then
begin
    result :=  (trunc(tvalor) div 15) + ((trunc(tvalor) mod 15)/100);
end
else
begin
    result :=  (frac(tvalor)*100) + (trunc(tvalor) * 15)
end;


end;

function ValorLiteral(tvalor:string):string;
const
 Ordem : array [1..3,1..2] of PChar =  ( ( ' mil' , ' mil' ), (' mi-lhao',' mi-lho-es'), (' bi-lhao', ' bi-lho-es') );


 vet_cem : array [1..9] of PChar =  ( ' cen-to' , ' du-zen-tos', ' tre-zen-tos', ' qua-tro-cen-tos', ' qui-nhen-tos',
                      ' se-is-cen-tos', ' se-te-cen-tos', ' oi-to-cen-tos', ' no-ve-cen-tos');


 vet_dez : array[1..8] of PChar =  (' vin-te', ' trin-ta', ' qua-ren-ta',' cin-quen-ta', ' ses-sen-ta', ' se-ten-ta',' oi-ten-ta',' no-ven-ta');
 vet_19  : array[1..19] of PChar = ( ' um', ' dois', ' tres', ' qua-tro', ' cin-co', ' se-is', ' se-te', ' oi-to', ' no-ve',
                    ' dez', ' on-ze', ' do-ze', ' tre-ze', ' qua-tor-ze',' quin-ze', ' de-zes-se-is',
                    ' de-ze-sse-te', ' de-zoi-to', ' de-ze-no-ve');

 moeda:string =  ' re-ais';
 cents:string =  ' cen-ta-vos';

 moeda_sing:string = ' re-al';
 cent_sing:string  =  ' cen-ta-vo';



function  Dezenas(campo:string):string;
begin
result := '';
if checkstrtoint(campo) < 20  then
begin
   result :=  vet_19[ checkstrtoint(campo) ];
   exit;
end;
result  := vet_dez[ checkstrtoint(copy(campo,1,1) ) - 1 ];
if checkstrtoint(copy(campo,2,1))  <> 0 then
   result := result  + ' e'+ vet_19[checkstrtoint(copy(campo,2,1))  ];

end;

function Centavos(campo,tresp_ant:string):string;
var
tum : string;
begin
result := '';
if (checkstrtoint(copy(campo,1,2)) = 0) then
   exit;

IF tresp_ant <> '' then
   result := result + ' ,';

tum := Dezenas(copy(campo,1,2) );
result := result + tum;
if trim(tum) = 'um' then
   result := result + cent_sing
else
   result := result + cents;

end;



function extenso(campo,tresp_ant:string):string;

begin
 result := '';
 if checkstrtoint(copy(campo,1,1)) <> 0  then
 begin
   IF tresp_ant <> '' then
      result := result + ' ,';

   result := result + vet_cem[checkstrtoint(copy(campo,1,1))];
   if checkstrtoint(copy(campo,2,2)) <> 0 then
      result := result + ' e'
   else
   begin
      if copy(campo,1,1) = '1' then
         result := result + 'cem';  // excessao do cem X cento
      exit;
   end;
 end
 else
 begin
   IF checkstrtoint(copy(campo,2,2)) = 0 then exit;
   IF tresp_ant <> '' then
      result := result + ' ,';

 end;

result := result + Dezenas( copy(campo,2,2) );

end;

var
 j , i, tordem : integer;
 digitos : integer;
begin

 tvalor := trim(tvalor);
 digitos := pos('.',tvalor);
 if digitos = 0 then
    digitos := pos(',',tvalor);
 if digitos <> 0 then
    DEC(digitos,1);
 j := (digitos mod 3);
 if j <> 0 then
 begin
    j := 3 - j;
    while j <> 0 do
    begin
       tvalor := ' '+tvalor;
       DEC(j,1);
    end;
 end;
 tordem := ((length(tvalor)-3) div 3) - 1;
 result := '';
 i := 1;
 while i <= (length(tvalor)-3) do
 begin
    result := result + Extenso(copy(tvalor,i,3),result);
    if (tordem <> 0) and (checkstrtoint(copy(tvalor,i,3)) <> 0) then
       if checkstrtoint(copy(tvalor,i,3)) = 1 then
          result := result + ordem[tordem,1]
       else
          result := result + ordem[tordem,2];
    DEC(tordem,1);
    INC(i,4);
 end;
 if result <> '' then
    if trim(result) = 'um' then
       result := result +  moeda_sing
    else
       result := result +  moeda;

 result := result + Centavos(copy(tvalor,i,3),result);


end;

function Posicione(tcampo:string;tam1,tam2:integer):TStrings;
var
i,j, z,padrao : integer;
tdisplay,dig : string;
begin
result := TstringList.Create;
if tam1 = 0 then
   tam1 := 80;
padrao := tam1;
tdisplay := '';
i := 1;
while (i  <= length(tcampo)) do
begin
   if (tdisplay = '') and (copy(tcampo,i,1) = ' ') then
   begin
      INC(i,1);
      continue;
   end;
   if copy(tcampo,i,1) <> '-' then
   begin
      tdisplay  := tdisplay +  copy(tcampo,i,1);
      DEC(padrao,1);
      if (padrao < 1) or ( (i = Length(tcampo)) and (tdisplay<>'') ) then
      begin
         if (i = length(tcampo)) or (copy(tcampo,i + 1,1) = ' ') then
            result.Add(tdisplay)
         else
         begin
           j := i;
           while j <> 1 do
           begin
             if copy(tcampo,j,1) = '-'  then
             begin
                result.Add( copy(tdisplay,1, length(tdisplay) - (i-j)  ) +'-' );
                break;
             end
             else
             begin
                if copy(tdisplay,j,1) = ' ' then
                begin
                   result.Add(copy(tdisplay,1, length(tdisplay) - (i-j)));
                   break;
                end;
             end;
             Dec(j,1);
           end;
           i := j;
         end;
         tdisplay := '';
         padrao := tam2;
      end;
   END;
   INC(i,1);
end;
if result.Count < 2 then
   result.Add('');
for i := 0 to result.Count - 1 do
begin
   padrao := tam2;
   if i = 0 then
      padrao := tam1;
   if length(result.Strings[i])  < padrao then
   begin
       result.Strings[i] := result.Strings[i] + ' ';
       dig := 'x';
       while length(result.Strings[i])  <   padrao do
       begin
           result.Strings[i] := result.Strings[i] +  dig;
           IF dig = 'x' then
              dig := '-'
           ELSE
              dig := 'x'
           END;
       end;
    END;
end;

function tireHifen(tcampo:string):string;
var
i : integer;
begin
 result := '';
 i := 1;
 while (i  <= length(tcampo)) do
 begin
   if  (copy(tcampo,i,1) = '-') then
   begin
      INC(i,1);
      continue;
   end;
   result  := result +  copy(tcampo,i,1);
   INC(i,1);
 end;

end;


function CalcSalMedio(tcod:string;tinicio,tfim:TDateTime;tsalmin:double):double;
var
 nperiodo : integer;
 ano,mes,dia :WORD;
 ano2,mes2,dia2 :WORD;
 primeira : TDateTime;
 tot_hxn, tot_hxa, tot_hxs,tot_gratif : double;
begin
result := 0;
with dmtrab.tblCLTFOLHA do
begin
 if active = false then
   active := true;
 if IndexName <> 'ICLOF2' then
 begin
    IndexName := 'ICLOF2';
    IndexDefs.Update;
 end;

  SetKey;
  FieldbyName('TRAB').asString := tcod;
  FieldbyName('DATA').asDateTime := tinicio;
  GotoNearest;
  tot_hxn := 0;
  tot_hxa := 0;
  tot_hxs := 0;
  tot_gratif := 0;
  primeira := 0;
  while (not eof) and (FieldbyName('TRAB').asString = tcod) and
       (formatDateTime('yyyymm',FieldbyName('DATA').asDateTime) <= formatDateTime('yyyymm',tfim))
  do
  begin
     if primeira = 0 then   primeira := FieldbyName('DATA').asDateTime;
     tot_hxs := tot_hxs +  FieldbyName('HXS').asFloat;
     tot_hxn := tot_hxn +  FieldbyName('HXN').asFloat;
     tot_hxa := tot_hxa +  FieldbyName('HXA').asFloat;
     tot_gratif := tot_gratif + FieldbyName('GRATIF').asFloat;
     Next;
  end;
end;

     if tot_hxs <> 0 then  //domingo
       tot_hxs := Domingo_HExtra(tot_hxs,tsalmin);
    if tot_hxa <> 0 then
       tot_hxa := Normal_HExtra(tot_hxA,tsalmin);
    if tot_hxn <> 0 then
       tot_hxn := Noturno_HExtra(tot_hxn,tsalmin);
    result := (tot_hxs+tot_hxn+tot_hxa+tot_gratif);
    if result = 0 then exit;

    DecodeDate(primeira,ano,mes,dia);
    DecodeDate(tfim,ano2,mes2,dia2);
    nperiodo := (ano2 - ano) * 12;
    nperiodo := nperiodo + ((mes2 - mes)+1);


    if nperiodo > 0 then
       result := (result/nperiodo);

end;


function Domingo_HExtra(thoras,tsal:double):double;
var
tstring : string;
begin
result := 0;
IF thoras = 0 then exit;
result := thoras * (tsal/240);
tstring := floattostrf(result,ffNumber,12,2);
result := Checkstrtofloat(trim(tstring));
end;


function Normal_HExtra(thoras,tsal:double):double;
var
tstring : string;
begin
result := 0;
IF thoras = 0 then exit;
result := (thoras * (tsal/220)) * 1.50;
tstring := floattostrf(result,ffNumber,12,2);
result := Checkstrtofloat(trim(tstring));
end;

function Noturno_HExtra(thoras,tsal:double):double;
var
tstring : string;
begin
result := 0;
IF thoras = 0 then exit;
result := (thoras * (tsal/220)) * 2.25;

tstring := floattostrf(result,ffNumber,12,2);

result := Checkstrtofloat(trim(tstring));
end;

function EMenor(tnasc,thoje:TDateTime;tidadelimite:integer):Boolean;
var
ano,ano2,mes,mes2,dia,dia2:word;
begin
  result := false;
  DecodeDate(tnasc,ano,mes,dia);
  DecodeDate(thoje,ano2,mes2,dia2);
  if (ano2 - ano)<= 16 then
  begin
    if (ano2 - ano)< 16 then
        result := true
    else
    begin
      if (mes2 - mes) < 0 then
         result := true
      else
      begin
         if (dia2 - dia) < 0 then
            result := true;
      end;
    end;
  end;
end;




function TestaArea(tcod:string;oTable:TTable):Boolean;
var
oTable2:TTable;
begin
 oTable2 := TTable.Create(oTable.Owner);
 oTable2.Name := 'tbPesqArea';
 oTable2.DataBaseName := oTable.DataBaseName;
 oTable2.TableName := oTable.TableName;
 oTable2.IndexFiles := oTable.IndexFiles;

 OTable2.Active := true;
 oTable2.IndexName := 'IARE1';
 try
 with oTable2 do
 begin
   SetKey;
   FieldbyName('QUA').AsString := tcod;
   result := GoToKey;
 end;
 finally
   oTable2.Close;
   oTable2.Free;
 end;

end;

function SetorAtual(tgleba:string):string;
begin
result := '';
with DmTrab.tblGlebas do
begin
  if Active = false then Active := true;
  IndexDefs.Update;
  IndexName := 'IGLE3';
  SetKey;
  FieldbyName('COD').AsString := tgleba;
  FieldbyName('INICIO').AsString := '';

  GoToNearest;
  while (not eof) and (FieldbyName('COD').AsString = tgleba) do
  begin
      if (FieldbyName('FIM').isNull) and (not (FieldbyName('INICIO').isNull)) then
      begin
          result := FieldbyName('SETOR').AsString;
           break;
      end;
      next;
  end;

end;

end;

function NegocioAtual(tsetor:string):integer;
begin
result := 0;
with DmTrab.tblSetores do
begin
  if Active = false then Active := true;
  IndexDefs.Update;
  IndexName := 'ISET1';
  SetKey;
  FieldbyName('COD').AsString := tsetor;
  if GoToKey then
     result := FieldbyName('NEGOCIO').AsInteger;
end;

end;




function SetorAtualData(tgleba:string;tdata:TDateTime):string;
begin
result := '';
with DmTrab.tblGlebas do
begin
  if Active = false then Active := true;
  IndexName := 'IGLE3';
  IndexDefs.Update;
  SetKey;
  FieldbyName('COD').AsString := tgleba;
  FieldbyName('INICIO').AsString := '';

  GoToNearest;
  while (not eof) and (FieldbyName('COD').AsString = tgleba) do
  begin
      if (not (FieldbyName('FIM').isNull)) then
      begin
        if (tdata >= FieldbyName('INICIO').asDateTime) and
            (tdata <= FieldbyName('FIM').asDateTime) then
        begin
            result := FieldbyName('SETOR').AsString;
             break;
        end;
      end
      else
      if (not (FieldbyName('INICIO').isNull)) and (FieldbyName('INICIO').asDateTime < tdata) then
      begin
          result := FieldbyName('SETOR').AsString;
           break;
      end;

      next;
  end;

end;

end;





function Incra(tcod:string):string;
begin
result := '';
with DmTrab.tblLivro do
begin
  if Active = false then Active := true;
  IndexDefs.Update;
  IndexName := 'LV11';
  SetKey;
  FieldbyName('COD').AsString := tcod;
  FieldbyName('TIPO').AsString := '';
  FieldbyName('NORDEM').AsInteger := 0;
  if GoToKey = true then
      result := FieldbyName('INCRA').AsString ;
  active := false;

end;
end;

function GlebacomContrato(tgleba:string;inicio,fim:TDateTime):string;
var
Table2 : TTable;
begin
result := ''; //devolve o código do Parceiro que tem aquele contrato
Table2 := TTable.Create(dmtrab.tblContrato.Owner);
Table2.Name := 'tblContra_Pesq';
Table2.DataBaseName := TTable(dmtrab.tblContrato).DataBaseName;
Table2.TableName := TTable(dmtrab.tblContrato).TableName;
Table2.IndexFiles := TTable(dmtrab.tblContrato).IndexFiles;
Table2.Active := true;
Table2.IndexDefs.Update;
Table2.IndexName := 'ICON3';
//    bMark := Table2.GetBookMark;
Table2.SetKey;
Table2.FieldbyName('GLEBA').AsString := tgleba;
Table2.GoToNearest;
try
  while (Table2.FieldbyName('GLEBA').value = tgleba) and
         not(Table2.Eof = true) do
  begin
       if (not Table2.FieldByName('INICIO').isNull) and
          (not Table2.FieldByName('FIM').isNull)     then
       begin
          if ((inicio >= Table2.FieldByName('INICIO').asDateTime) and
              (inicio <= Table2.FieldByName('FIM').asDateTime) ) or
             ((fim >= Table2.FieldByName('INICIO').asDateTime) and
             (fim <= Table2.FieldByName('FIM').asDateTime) ) then
               result := Table2.FieldByName('COD').asString;
       end;
       Table2.Next;
  end;
finally
  Table2.Close;
  Table2.Destroy;
end;

end;

function PrecoItemsPrg(num_mod,arq,chave,codser:string;tdata:TDate;tsetor,tgleba:String):double;
var
a : integer;
begin
result := 0;
with DmTrab.tblPrecoPrg do
begin
  try
   IndexName := 'IPRC2';
  except
    ShowMessage('Falta Index IPRC2');
  end;
  if Active = false then Active := true;
  IndexDefs.Update;
  //if (chave = '670')  then
  //   result := PesqPreco(DmTrab.tblPrecoPrg,tsetor,tgleba,num_mod,arq,codser,chave,tdata)
 // else
  result := PesqPreco(DmTrab.tblPrecoPrg,tsetor,tgleba,num_mod,arq,codser,chave,tdata);
  if result = 0 then
     result := PesqPreco(DmTrab.tblPrecoPrg,tsetor,'',num_mod,arq,codser,chave,tdata);
  if result = 0 then
     result := PesqPreco(DmTrab.tblPrecoPrg,'','',num_mod,arq,codser,chave,tdata);
end;
end;

function PesqPreco(oTable:TTable;tsetor,tgleba,num_mod,arq,codser,chave:string;tdata:Tdate):double;
begin
result := 0;
with oTable do
begin
  SetKey;
  FieldbyName('SETOR').AsString := tsetor;
  FieldbyName('GLEBA').AsString := tgleba;
  FieldbyName('NUM_MOD').AsString := Num_mod;
  FieldbyName('ARQ').AsString := arq;
  FieldbyName('CODSER').AsString := codser;
  FieldbyName('CHAVE').AsString := chave;
  FieldbyName('DATA').AsDateTime := tdata;
  GoToNearest;
  if ((eof) or (bof)) then exit;

  if not ( (FieldbyName('NUM_MOD').AsString = Num_mod) and
    (FieldbyName('ARQ').AsString = arq) and (FieldbyName('SETOR').AsString = tsetor) and
    (FieldbyName('GLEBA').AsString = tgleba) and
      (FieldbyName('CHAVE').AsString = chave)) then
     Prior;

  while ((FieldbyName('NUM_MOD').AsString = Num_mod) and
       (FieldbyName('ARQ').AsString = arq) and
       (FieldbyName('CHAVE').AsString = chave)and
       (not bof)) and ((FormatDateTime('yyyymm',FieldbyName('DATA').asDateTime) >
         FormatDateTime('yyyymm',tData))) do
     Prior;


 if ((FieldbyName('SETOR').AsString <> tsetor) or
     (FieldbyName('GLEBA').AsString <> tgleba))then
 begin
   while ((FieldbyName('NUM_MOD').AsString = Num_mod) and
     (FieldbyName('ARQ').AsString = arq) and
       (FieldbyName('CHAVE').AsString = chave)and ((FieldbyName('SETOR').AsString > tsetor) or
     (FieldbyName('GLEBA').AsString <> tgleba)) and
      (not bof) )
        do Prior;
 end;

  if ((FieldbyName('NUM_MOD').AsString = Num_mod) and
    (FieldbyName('ARQ').AsString = arq) and
      (FieldbyName('CHAVE').AsString = chave)and (FieldbyName('SETOR').AsString = tsetor) and
    (FieldbyName('GLEBA').AsString = tgleba) and
     (not bof)) then
       result := FieldbyName('PUNIT').Value;
end;
end;




function MesLiteral(mes:integer):string;
const meses : array[1..12] of PChar = ('JAN','FEV','MAR','ABR',
            'MAI','JUN','JUL','AGO',
            'SET','OUT','NOV','DEZ');
begin
// meses :=
 result := meses[integer(mes)];
end;

function EstoqueDesc(tcod:string):string;
var
bMark : TBookMark;
begin
 result := '';
 if tcod = '' then exit;
 with DmTrab.tblCadEst do
    begin
      if active = false then
         active := true;
      IndexName := 'ICES1';
      IndexDefs.Update;

      bMark := GetBookMark;
      SetKey;
      FieldbyName('COD').Asstring := tcod;
      if GoToKey then
         result := FieldbyName('DESC').AsString;
      GoToBookMark(BMark);
      FreeBookMark(bMark);
   end;
end;
function EstoqueUnid(tcod:string):string;
var
bMark : TBookMark;
begin
 result := '';
 if tcod = '' then exit;
 with DmTrab.tblCadEst do
    begin
      if active = false then
         active := true;
      IndexName := 'ICES1';
      IndexDefs.Update;

      bMark := GetBookMark;
      SetKey;
      FieldbyName('COD').Asstring := tcod;
      if GoToKey then
         result := FieldbyName('UNID').AsString;
      GoToBookMark(BMark);
      FreeBookMark(bMark);
   end;
end;



function ClassMatEstoque(tcod:string):string;
begin
 result := '';
 if tcod = '' then exit;
 with DmTrab.tblCadEst do
    begin
      if active = false then
         active := true;
            IndexDefs.Update;
      IndexName := 'ICES1';
      SetKey;
      FieldbyName('COD').Asstring := tcod;
      if GoToKey then
         result := FieldbyName('TP_MAT').AsString;
   end;
end;

function Emaior(Ttotal,tvalor:double):boolean;
begin
result := false;
if checkstrtofloat(floattostrf(ttotal,ffnumber,12,2)) > checkstrtofloat(floattostrf(tvalor,ffnumber,12,2)) then
   result := true;
end;


function UltimoDiaMes(tdata:TDateTime):TDateTime;
var
ano,mes,dia: word;

begin
  decodeDate(tdata,ano,mes,dia);
  dia := 28;
  result := encodeDate(ano,mes,dia);
  while strtoint(FormatDateTime('mm',result)) = mes do
     result := result + 1;
  result := result - 1;

end;

function PrimeiroDiaMes(tdata:TDateTime):TDateTime;
var
ano,mes,dia: word;

begin
  decodeDate(tdata,ano,mes,dia);
  dia := 1;
  result := encodeDate(ano,mes,dia);
end;


function DataRetornoFerias(tdata:TDateTime):TDateTime;
var
ano,mes,dia: word;
ultimodia : TdateTime;
begin
 result := tdata;
  while (DAYOFWEEK(result) = 1)  do // or (DayofWeek(result) = 7)  do
     result := result + 1;
end;


function DataPgINSS(tdata:TDateTime):TDateTime;
var
ano,mes,dia: word;
ultimodia : TdateTime;
begin
  decodeDate(UltimoDiaMes(tdata),ano,mes,dia);
  inc(mes,1);
  if mes > 12 then
  begin
    INC(ano,1);
    mes := 1;
  end;
  result := encodeDate(ano,mes,2);                                                   // sábado e domin
  while (DAYOFWEEK(result) = 1) or (DayofWeek(result) = 7)  do
     result := result - 1;

end;

function DataPgFGTS(tdata:TDateTime):TDateTime;
var
ano,mes,dia: word;
ultimodia : TdateTime;
begin
  decodeDate(UltimoDiaMes(tdata),ano,mes,dia);
  inc(mes,1);
  if mes > 12 then
  begin
    INC(ano,1);
    mes := 1;
  end;
  result := encodeDate(ano,mes,7);
  while (DAYOFWEEK(result) = 1) or (DayofWeek(result) = 7) do
     result := result + 1;

end;


function ptcopy(tcampo:string;i,j:integer):string;
begin
  result := copy(tcampo,i,j);
end;
function ColunaValida(A : array of integer; numero : integer):boolean;
var
 i : integer;
begin
  result := false;
  for i := 0 to High(A) do
     if a[i] = numero then
     begin
        result := true;
        break;
     end;

end;

function PegPlantas(tquadra,tcult:string):double;

var
 bMark :TBookMark;
 velhoIndex : string;
 tactive : Boolean;
begin
 result := 0;
 with DmTrab.tblPLantio do
 begin
    tactive := active;
    if active = false then active :=true;
    IndexDefs.Update;
    velhoindex := IndexName;
    IndexName := 'IPLA1';  //ordem cod+data_aqui
    bMark := GetBookMark;
    setkey;
    FieldbyName('QUA').asString := tquadra;
    FieldbyName('CULTURA').asString := tCult;
    gotonearest;
    while not eof
    and (FieldbyName('QUA').asString = tquadra)
    and (FieldbyName('CULTURA').asString = tCult) do
    begin
       if FieldbyName('TIPOMOV').asString = 'S' then
          result := result - fieldbyName('QUANT').asFloat
       else
          result := result + fieldbyName('QUANT').asFloat;
        next;
    end;
    GoToBookMark(BMark);
    FreeBookMark(bMark);
    IndexName := velhoIndex;
    active := tactive;
 end;

end;

function PegCaixas(tquadra:string;dtaponto,dtafim:tdate):double;
var
oquery : tQuery;

begin
 result := 0;
 oQuery := TQuery.Create(dmtrab);
// if tquadra = '472' then
 //  if datetostr(dtaponto) ='12/1/2007' then
  //  result := 0;
 with oQuery do
 begin
   active := false;
   DataBaseName := 'DBTRABALHO';
   Params.Clear;
   Params.CreateParam(ftDate,'PDATA1',ptunKnown);
   Params.CreateParam(ftDate,'PDATA2',ptunKnown);
   Params.CreateParam(ftString,'PQUA',ptunKnown);
   With SQL do
   begin
     Clear;
     Add('Select QUA,DATAE,NQUANT FROM PRODUTO ');
     Add(' where ');
     Add(' ( DATAE BETWEEN :PDATA1 and :PDATA2)');
     Add(' AND ( QUA = :PQUA)' );
   end;
   ParambyName('PData1').AsDateTime := dtaponto-2;
   ParambyName('PData2').AsDateTime := dtafim + 7;
   ParambyName('PQUA').Asstring := tquadra;
   active := true;
   while not eof do
   begin
      result := result + fieldbyname('NQUANT').asfloat;
      next;
   end;
   active := false;
   sql.clear;
 end;
 if (result = 0) then
 with oQuery do
 begin
   active := false;
   DataBaseName := 'DBTRABALHO';
   Params.Clear;
   Params.CreateParam(ftDate,'PDATA1',ptunKnown);
   Params.CreateParam(ftDate,'PDATA2',ptunKnown);
   Params.CreateParam(ftString,'PQUA',ptunKnown);
   With SQL do
   begin
     Clear;
     Add('Select QUA,DATAE,NQUANT FROM PRODUTO ');
     Add(' where ');
     Add(' ( DATAE BETWEEN :PDATA1 and :PDATA2)');
     Add(' AND ( QUA = :PQUA)' );


   end;
   ParambyName('PData1').AsDateTime := dtaponto - 2;
   ParambyName('PData2').AsDateTime := dtafim + 15;
   ParambyName('PQUA').Asstring := tquadra;
   active := true;
   while not eof do
   begin
      result := result + fieldbyname('NQUANT').asfloat;
      next;
   end;
   active := false;
   sql.clear;
end;
oQuery.Destroy;





end;


function PegHectares(tquadra:string):double;
var
 bMark :TBookMark;
 velhoIndex : string;
 tactive : Boolean;
begin
 result := 0;
 with DmTrab.tblAreas do
 begin
    tactive := active;
    if active = false then active :=true;
    IndexDefs.Update;
    velhoindex := IndexName;
    IndexName := 'IARE1';  //ordem cod+data_aqui
    bMark := GetBookMark;
    setkey;
    FieldbyName('QUA').asString := tquadra;
    if gotokey then
    begin
      result := ((fieldbyname('HA').asFloat*10000) + (fieldbyname('AIR').asFloat*100)
         +  fieldbyname('CENT').asFloat)/10000;
    end;
    GoToBookMark(BMark);
    FreeBookMark(bMark);
    IndexName := velhoIndex;
    active := tactive;
 end;

end;


function NPeridoDecimo(tinicio,tfim:TDateTime;ttrab:string) : integer;
var
nper : integer;
ano,mes,dia,ano2,mes2,dia2:word;
numerodias : double;
tinicioAno, tproxima,tmesanterior : TDateTime;
oQuery : TQuery;
MeioMes:integer;
begin
result := 0;
if ttrab = '' then exit;

oQuery := TQuery.Create(dmtrab);
oQuery.DatabaseName := 'DBTRABALHO';
with oQuery do
begin
     Params.Clear;
     Params.CreateParam(ftDate,'PDATA1',ptunKnown);
     Params.CreateParam(ftDate,'PDATA2',ptunKnown);
     Params.CreateParam(ftString,'PTRAB',ptunKnown);
     with SQL do
     begin
         Clear;
         Add('Select DATA, SUM(HX)/8 as tdias ');
         Add('   FROM CLTFOLHA');
         Add(' where ');
         Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
         Add(' and ( TRAB =  :PTRAB) and (TIPO = ''D'') and (TRAB <> '''')');
         Add(' group by DATA order by DATA');
     end;
end;


nper := 0;




DecodeDAte(tfim,ano,mes,dia);

if Mes = 2 then
   MeioMes := 14
else
   meioMes := 15;

tinicioAno := EncodeDate(ano,01,01);
//Determinação do inicio do perído aquisitivo

if tinicio > tinicioAno then
begin
   decodedate(tinicio,ano,mes,dia);
   DecodeDate(UltimoDiaMes(tinicio),ano2,mes,dia2);

   if ((dia2 - dia)+1) < 15 then
   begin
      if mes > 11 then
      begin
         mes := 1;
         INC(ano,1);
      end
      else
         INC(mes,1);
      tproxima := EncodeDate(ano,mes,01);
   end
   else
      tproxima :=  tinicio;
end
else
  tproxima := tinicioAno;


//Determinação do fIM do perído aquisitivo (QUE PODERÁ ser a data da demissão)
DecodeDate(tfim,ano,mes,dia);
if dia < MeioMes then
begin
  DEC(Mes,1);
  if mes < 1 then
  begin
     mes := 12;
     DEC(ano,1);
  end;
  tfim := UltimodiaMes(EncodeDate(ano,mes,01));
end;


with oQuery do
begin
   ParambyName('PData1').AsDateTime := tproxima;
   ParambyName('PData2').AsDateTime := ultimodiames(tfim);
   ParambyName('PTRAB').AsString := ttrab;
   active := true;
end;




while (ultimodiaMes(tproxima) < tfim) do
begin
   numerodias := -1;
   DecodeDate(tproxima,ano,mes,dia);
   if Mes = 2 then
       MeioMes := 14
   else
       meioMes := 15;

   if (oQuery.RecordCount > 0)  then
   with oQuery do
   begin
     First;
     while (not eof) and (not FieldbyName('DATA').isNull)  do
     begin
        if (FormatDateTime('yyyymm',FieldbyName('DATA').asDateTime) <> FormatDateTime('yyyymm',tproxima) ) then
        begin
          next;
          continue;
        end;
        if (not FieldbyName('tdias').isnull) then
           numerodias  :=  FieldbyName('tdias').asFloat
        else
           numerodias := 0;
        break;
     end;
   end;
   if numerodias > (MeioMes - 1) then
      INC(nper,1)
   else
      if numerodias = -1 then INC(nper,1) // não existe folha
      else
      begin
        //Verifica o gozo de ferias
        with dmtrab.tblFerias do
        begin
           active := true;
           IndexName := 'IRFER4';
           IndexDefs.Update;
           SetKey;
           FieldbyName('GOZO_INI').AsDateTime := tproxima;
           GoToNearest;
           while not(Eof = true) and
            (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) = FormatDateTime('yyyymm',tproxima))
           do
           begin
                if ttrab <> fieldbyname('COD').asString then
                begin
                  next;
                  Continue;
                end;
                tinicioano := FieldbyName('GOZO_INI').asDateTime;
                while (tinicioAno <= UltimoDiaMes(tproxima)) and (tinicioano <= FieldbyName('GOZO_FIM').asDateTime) do
                begin
                   tinicioano := tinicioano + 1;
                   NumeroDias := NumeroDias + 1;
                end;
                break;
           end;
           if (NumeroDias = 0) then
           begin
             DecodeDate(tproxima,ano,mes,dia);
             DEC(Mes,1);
             if mes < 1 then
             begin
                mes := 12;
                DEC(ano,1);
             end;
             tmesanterior := EncodeDAte(ano,mes,1);
             SetKey;
             FieldbyName('GOZO_INI').AsDateTime := tmesanterior;
             GoToNearest;
             while not(Eof = true) and
               (FormatDateTime('yyyymm',FieldbyName('GOZO_INI').AsDateTime) = FormatDateTime('yyyymm',tmesanterior))
             do
             begin
                if ttrab <> fieldbyname('COD').asString then
                begin
                  next;
                  Continue;
                end;
                tinicioano := FieldbyName('GOZO_INI').asDateTime;
                while (tinicioAno <= UltimoDiaMes(tmesanterior)) and (tinicioano <= FieldbyName('GOZO_FIM').asDateTime) do
                begin
                   tinicioano := tinicioano + 1;
                end;
                while (tinicioAno <= UltimoDiaMes(tProxima)) and (tinicioano <= FieldbyName('GOZO_FIM').asDateTime) do
                begin
                   tinicioano := tinicioano + 1;
                   NumeroDias := NumeroDias + 1;
                end;
                break;
             end;
           end;
           active := false;
        end;
        if numerodias > (MeioMes-1) then
           INC(nper,1)
      end;

   decodedate(tproxima,ano,mes,dia);
   INC(mes,1);
   if mes > 12 then
   begin
      mes := 1;
      INC(ano,1);
   end;
   tproxima := EncodeDate(ano,mes,01);
end;
// ULTIMO MES
if (tproxima < tfim)  then
begin
   numerodias := 0;

   DecodeDate(tproxima,ano,mes,dia);
   if Mes = 2 then
       MeioMes := 14
   else
       meioMes := 15;

   if (oQuery.RecordCount > 0) then
   with oQuery do
   begin
    First;
     while (not eof) and (not FieldbyName('tdias').isNull) and (not FieldbyName('DATA').isNull)  do
     begin
        if (FormatDateTime('yyyymm',FieldbyName('DATA').asDateTime) <> FormatDateTime('yyyymm',tproxima) ) then
        begin
          next;
          continue;
        end;                                                           //(FieldbyName('DATA').asDateTime  <> ultimodiaMes(tproxima)) then
        if (not FieldbyName('tdias').isnull) then
           numerodias  :=  FieldbyName('tdias').asFloat;
         break;
     end;
   end;
   if numerodias > (MeioMes-1) then
      INC(nper,1)
   else
      if numerodias = 0 then INC(nper,1);
end;

result := nper;
oQuery.Active := false;
oQuery.Destroy;


end;








function VlrAdiantDecimo(tinicio,tfim:TDateTime;ttrab:string) : double;
var
nper : integer;
ano,mes,dia,ano2,mes2,dia2:word;
tinicioAno : TDateTime;
QrDecimo : TQuery;
begin
result := 0;
QrDecimo := TQuery.Create(dmtrab);
QrDecimo.DatabaseName := 'DBTRABALHO';
with QrDecimo do
begin
     Params.CreateParam(ftDate,'PDATA1',ptunKnown);
     Params.CreateParam(ftDate,'PDATA2',ptunKnown);
     Params.CreateParam(ftString,'PCOD',ptunKnown);
     with SQL do
     begin
         Clear;
         Add('Select  SUM(VLR) as tsaL ');
         Add('   FROM CLTDECIM');
         Add(' where ');
         Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
         Add(' and ( COD =  :PCOD) ');
     end;
     ParambyName('PData1').AsDateTime := tInicio;
     ParambyName('PData2').AsDateTime := tfim;
     ParambyName('PCOD').AsString := ttrab;
     active := true;
     if not eof and (not FieldbyName('tsal').IsNull) then
        result := Fieldbyname('tsal').asFloat;
     active := false;
end;
qrDecimo.Destroy;

end;

function TipoMOvDesc(tcod:integer):string;
var
oQuery : TQuery;
begin
result := '                           ';
if tcod = 0 then exit;
oQuery := TQuery.Create(dmtrab);
with oQuery do
begin
  DataBaseName := 'DBTRABALHO';
  Params.CreateParam(ftInteger,'PTPMOV',ptunKnown);
  with SQL do
  begin
      Clear;
      Add('Select  Descricao');
      Add('   FROM TIPOMOV');
      Add(' where ');
      Add('( :PTPMOV = TPMOV )');
  end;
  ParambyName('PTPMOV').AsInteger := tcod;
  active := true;
  if not (eof and bof) then
  begin
    result := fieldbyname('Descricao').asString;
  end;
  active := False;
  Destroy;
end;

end;

function TipoMOvTPMOV(tcod:String):integer;
var
oQuery : TQuery;
begin
result := 0;
if trim(tcod) = '' then exit;
oQuery := TQuery.Create(dmtrab);
with oQuery do
begin
  DataBaseName := 'DBTRABALHO';
  Params.clear;
  Params.CreateParam(ftString,'PDESCRICAO',ptunKnown);
  with SQL do
  begin
      Clear;
      Add('Select  TPMOV');
      Add('   FROM TIPOMOV');
      Add(' where ');
      Add('( :PDESCRICAO = DESCRICAO )');
  end;
  ParambyName('PDESCRICAO').AsString := tcod;
  active := true;
  if not (eof and bof) then
  begin
    result := fieldbyname('TPMOV').asInteger;
  end;
  active := False;
  Destroy;
end;

end;


function Descomprime(campo:string):TStrings;
var
 ind : integer;
begin
 result := TStringList.Create;

 ind := pos('/',campo);
 while (ind <> 0) do
 begin
    result.add(copy(campo,1,(ind-1)) );
    delete(campo,1,ind);
    ind := pos('/',campo);
 end;
 if campo <> '' then
    result.add(campo);

end;


function SituacaoProdOrdem(tprod,tsafra,tcont,tcliente:string;tdata:TDateTime;tsdoquant,tsdovalor:double):Boolean;


var
tot_quant : double;
tot_valor ,necessita1,necessita2,sobra1,sobra2: double;
//
begin
result := false;
with dmTRab.tblITENSFIS do
begin
  tot_valor := 0;
  tot_quant := 0;
  active := true;
  indexname := 'ITFIS2'; // ' AddIndex('ITFIS2','PROD+CONT+DTOS(DATA_EMI)+E_ORIG',[ixExpression]);
  setkey;
  Fieldbyname('PROD').asString := tprod;
  fieldbyName('CONT').asString := '';
  gotonearest;
  while not eof and (Fieldbyname('PROD').asString = tprod) and
    (fieldbyName('CONT').asString = '') do
  begin
     if  (FieldbyName('FORN_CLI').asString = tcliente) and
        (FieldbyName('DATA').asDateTime <= tdata)  and
        (FieldbyName('CODIGOF').asString = '599') then
     begin
        if (tsdoquant >= (tot_quant + FieldByName('QUANT').asFloat)) then
        begin
            tot_quant := tot_quant + FieldByName('QUANT').asFloat;
            tot_valor := tot_Valor + FieldByName('VALOR').asFloat;
            edit;
            FieldbyName('CONT').asString := tsafra+tcont;
            post;
            result := true;
            //tbuff += L2BIN(RECNO())
         end
         else
         begin

            necessita1 := (tsdoquant - tot_quant); // sdo necessario para comp. nota
            necessita2 := ptRound(((FieldbyName('VALOR').asFloat/FieldbyName('QUANT').asFloat)* necessita1),2);
            if necessita1 <= 0 then break;
            sobra1 := FieldbyName('QUANT').asFloat - necessita1;
            sobra2 := FieldbyName('VALOR').asFloat - necessita2;
            edit;
            FieldbyName('CONT').asString := tsafra+tcont;
            FieldbyName('QUANT').asFloat := necessita1;
            FieldbyName('VALOR').asFloat := necessita2;
            post;
            result := true;
            if (sobra1 > 0) then
            begin
              appendRecord([Fields[0].value,Fields[1].value,
                Fields[2].value,Fields[3].value,
                Fields[4].value, Fields[5].value,
                Fields[6].value, Fields[7].value,
                Fields[8].value, Fields[9].value,
                Fields[10].value, Fields[11].value,
                Fields[12].value, Fields[13].value,
                Fields[14].value, Fields[15].value,
                Fields[16].value, Fields[17].value,
                Fields[18].value, Fields[19].value ]);
                edit;
                FieldbyName('QUANT').asFloat := sobra1;
                FieldbyName('VALOR').asFloat := sobra2;
                post;
            end;
            tot_quant := tot_quant + FieldByName('QUANT').asFloat;
            tot_valor := tot_Valor + FieldByName('VALOR').asFloat;
            break;
         end;
     end;
     next;

  end;
  active := false;
end;

end;


{ TDadosParceiro

constructor TDadosParceiro.create(tqua, tgleba, tprod: string;
  tdata: TDate);
var
//
tactive : boolean;
tindex : string;
bMark : TBookMark;
begin
 codParc      :='';
 nContra      :='';
 Gleba        :='';
 inicio       := 0;
 fim          := 0;
 EParceiro :=  false;

 try
    with dmTrab.tblPrgArea do
    begin
       tactive := active;
       tindex := IndexName;
       if active = false then active := true;
       bMArk := GetBookMark;
       IndexName := 'IPRG2';
       IndexDefs.Update;
       SetKey;
       FieldbyName('GLEBA').AsString := tgleba;
       FieldbyName('PROD').AsString := tprod;
       GoToNearest;
       while (not eof) and (FieldbyName('GLEBA').AsString = tgleba)
         and (FieldbyName('PROD').AsString = tprod)   do
       begin
          if (fieldbyName('QUA').isNull) or
              (fieldbyName('QUA').asString = tqua) then
          begin
            if (trunc(tdata) >= trunc(FieldbyName('INICIO').asDateTime)) and
                (trunc(tdata) <= trunc(FieldbyName('FIM').asDateTime)) then
             begin
               eparceiro := true;
               codparc := FieldbyName('COD').asstring;
               ncontra := FieldbyName('NCONTRA').asstring;
               inicio := FieldbyName('INICIO').asDateTime;
               fim := FieldbyName('FIM').asDateTime;
               gleba := FieldbyName('GLEBA').AsString;
               if (trim(codparc) = '') or (trim(ncontra) = '') then
                  eparceiro := false;

               break;
             end;
          end;
         next;
       end;
       if tindex <> 'IPRG2' then
       begin
          IndexName := tindex;
          IndexDefs.Update;
       end;
       GotoBookMark(bMark);
       FreeBookMark(bMark);
       active := tactive;
    end;

 except
    ShowMessage('Erro de acesso Tabela:tlbPrgArea');
    raise;

 end;


end;   }

// =====================================================================
// EC 141/2026 - helpers data-aware
// =====================================================================
function DivisorHE(fim: TDateTime): double;
begin
  if fim < EncodeDate(2011, 12, 1) then
    result := 240.0
  else if fim < EncodeDate(2026, 12, 16) then
    result := 220.0
  else if fim < EncodeDate(2027, 12, 16) then
    result := 210.0
  else
    result := 200.0;
end;

function SegundoDSRAtivo(fim: TDateTime): Boolean;
begin
  result := fim >= EncodeDate(2026, 12, 16);
end;

end.
