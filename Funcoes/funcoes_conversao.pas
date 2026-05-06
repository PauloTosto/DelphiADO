unit funcoes_conversao;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  Dialogs, DBCtrls, ExtCtrls, Mask, registry, variants;//,
//  QuickRpt, QRCtrls, QRextra;

function NumeroValido(tcampo: string; quantos: cardinal): Integer;
function ConvertaStr(ttext: string; quantos: Integer): string;
function ConvertaStrZero(ttext: string; quantos: Integer): string;
function PrimeiraPalavra(tlit: string): string;

function PegCaminho(filename: string): String;
function PegExtensao(filename: string): String;


function CopiaArquivos(ArqEnt, ArqSai: String): Boolean; // 365 dicas..pg.264
function Idade(nasc, hoje: TDate): Double;
function DataExtendida(tdata: TDate): string;

function GetAveCharSize(Canvas: TCanvas): TPoint;
// function ServicoCod(tcod:string):string;

// listaPartilha e selpartilha
function checkstrtoInt(tcampo: string): Integer;
function formatDataArquivo(tdata: TDate): string;
function Complete(tcampo: string; quantos: Integer): string;
function CompleteDireita(tcampo: string; quantos: Integer): string;
function Palavras(tcampo: string; quantos: Integer): string;

function CompleteZeros(tcampo: string; quantos: Integer): string;
function checkstrtoFloat(tcampo: string): Double;
function checkFloattostr(tcampo: Double): string;
function PTInttoStr(numero: Integer; quantos: Integer): string;
function SoNumericoBB(tlit: string): string;
function troquevirgulaporponto(tcampo: string): string;

// extrai o ultimo diretorio ou tabela depois de um '\'
function UltimaPalavra(tlit: string): string;

function FormateReaisBB(tcampo: string): string;

function UmAnoAMais(tdata: TDateTime): TDateTime;
function UmAnoAMenos(tdata: TDateTime): TDateTime;

function AnoAMais(tdata: TDateTime;anos:integer): TDateTime;
function AnoAMenos(tdata: TDateTime;anos:integer): TDateTime;

function CompleteString(Canvas: TCanvas; tcampo: string; quantos: Integer;
  direita: Boolean): string;
procedure PegaUsuarioeCompanhia(var Usuario, companhia: String);
function TransfUnid(tvalor: Double; ParaArroba: Boolean): Double;
function ValorLiteral(tvalor: string): string;
function Posicione(tcampo: string; tam1, tam2: Integer): TStrings;
function Domingo_HExtra(thoras, tsal: Double): Double;
function Normal_HExtra(thoras, tsal: Double): Double;
function Noturno_HExtra(thoras, tsal: Double): Double;
function EMenor(tnasc, thoje: TDateTime; tidadelimite: Integer): Boolean;
function tireHifen(tcampo: string): string;
function IdadeAnos(nasc, hoje: TDate): Integer;
function MesLiteral(mes: Integer): string;
// function EstoqueDesc(tcod:string):string;
function ptcopy(tcampo: string; i, j: Integer): string;
function GetAveMaiuscula(Canvas: TCanvas): TPoint;
function ptRound(tvalor: Double; numero: cardinal): Double;
//function ptTruncRound(tvalor: Double; numero: cardinal): Double;
function UltimoDiaMes(tdata: TDateTime): TDateTime;
function PrimeiroDiaMes(tdata: TDateTime): TDateTime;
function ColunaValida(A: array of Integer; numero: Integer): Boolean;
// function DescClassMat(tcod:string):string;
// function CodClassMat(tcod:string):string;

function ptstrtodate(tcod: string): TDateTime;

function EMaior(ttotal, tvalor: Double): Boolean;
function TireosDecimais(tlit: string): string;
function SoNumerico(tlit: string): string;

function ENumerico(tlit: string): Boolean;
function ENumerico_Currency(tlit: string): boolean;

function SoAlfaNumerico(tlit: string): string;

function Descomprime(campo: string): TStrings;
function PEGDiretorio(ArqEnt, CODIGO: String): string;
function DataPgINSS(tdata: TDateTime): TDateTime;
function DataPgFGTS(tdata: TDateTime): TDateTime;
function DataRetornoFerias(tdata: TDateTime): TDateTime;

function CheckDataValida(aa, mm, dd: word): TDateTime;

function SoNumerico_Incluezero(tlit: string): string;

function formatadoDBF(tcampo:string):string;


//function NomedaEmpresa(tcod:string):string;
{var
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
 }



function Troque(original,substitui,ostring:string):string;

// em funcoesFiltro
//function PegLista(Lista:TStrings;tcampo:string):string;
//function VlrDireto(tnomecampo:string;tcampo:string):string;

function CondicaoValida(tsubvalor,tvalor:string):Boolean;
function PegSubCampos(tcampo:string):TStrings;

// function TransfUnid(tvalor:double;paraArroba:boolean):double;

function PesquisaIgualdade(tsubvalor, tcampo: string): Boolean;

type
  PLantioObj = class(TObject)
    cult: string;
    Variedade: string;
    adultos: Double;
    emdesenv: Double;
  end;

  TObjPreco = class(TObject)
    preco: Double;
  end;

  TRegistroFin = class(TObject)
    data: string;
    forn: string;
    valor: Double;
    hist: string;
    doc: string;
    doc_fisc: string;
    ctafinan: string;
    ListBMark: TList;
    impcheque: char;
  end;

  TRegRelatorio = Class(TObject) // objeto do frelclt
    cod: string;
    SALARIO: Double; //
    GRATIF: Double; //
    INSS: Double; //
    IRFONTE: Double; //
    SALFAM: Double; //
    EDUC: Double; //
    TERC: Double; //
    FGTS: Double; //
    DECIMO: Double; // + fgts_dec
    FERIAS: Double; // + fgts_fe
    VLR_HXA: Double; //
    HX: Double; //
    VLR_HXN: Double; //
    HXA: Double; //
    HXN: Double; //
    VLR_HXS: Double; // mlsa
    ISIND: Double; // mlsa
    Nome: string;
    ADIANT: Double;
    Categoria: string;
    CBO: string;
    data: TDateTime;
    Salbase: Double;
    Ponto1: array [1 .. 16] of string;
    ponto2: array [1 .. 16] of string;
    hist1, hist2: string;
    SALCONTRIB: Double;
    BASEIRF: Double;
    SALLIQ: Double;
    TXINSS: Double;
    CONTABANCO: string;
    Mensalista: Boolean;
  end;

implementation

uses u_dmadofinan;

function GetAveMaiuscula(Canvas: TCanvas): TPoint;
var
  i: Integer;
  Buffer: array [0 .. 25] of char;
begin
  for i := 0 to 25 do
    Buffer[i] := Chr(i + Ord('A'));
  // for I := 0 to 25 do Buffer[I + 26] := Chr(I + Ord('a'));
  GetTextExtentPoint(Canvas.Handle, Buffer, 26, TSize(Result));
  Result.X := Result.X div 26;
end;

function ConvertaStr(ttext: string; quantos: Integer): string;
var
  num: Integer;
begin
  num := NumeroValido(ttext, cardinal(quantos));
  if num = 0 then
    Result := ' '
  else
    Result := inttostr(num);

  while strlen(PChar(Result)) < cardinal(quantos) do
    Result := ' ' + Result;
end;

function ptstrtodate(tcod: string): TDateTime;
begin
  try
    Result := strtodate(tcod);
  except
    Result := null;
  end;
end;

function ConvertaStrZero(ttext: string; quantos: Integer): string;
var
  num: Integer;
begin
  num := NumeroValido(ttext, cardinal(quantos));
  if num = 0 then
    Result := '0'
  else
    Result := inttostr(num);

  while strlen(PChar(Result)) < cardinal(quantos) do
    Result := '0' + Result;
end;

function NumeroValido(tcampo: string; quantos: cardinal): Integer;
var
  i: Integer;
  X: Integer;
begin
  tcampo := trim(tcampo);
  i := Pos(' ', tcampo);
  Result := 0;
  if i > 1 then
    begin
      X := (Integer(quantos) + 1) - i;
      Delete(tcampo, i, X);
    end;

  try
    begin
      i := strtoint(tcampo);
      Result := i;
    end
  except
    on EConvertError do
      ShowMessage('Numero Invalido');
  end;
end;

function PegCaminho(filename: string): String;
var
  i: integer;
begin
  Result := '';
  i := Length(filename);
  while (i > 0) do
  begin
    if (copy(filename, i, 1) = '\') then
    begin
      Result := Filename;
      break;
    end;
    Delete(filename, i, 1);
    Dec(i,1);

  end;
end;

function PegExtensao(filename: string): String;
var
  i: integer;
begin
  Result := '';
  i := Length(filename);
  while (i > 0) do
  begin
    if (copy(filename, i, 1) = '.') then
    begin
      break;
    end;
    result := copy(filename, i, 1)+result;
    Dec(i,1);
  end;
end;



function CopiaArquivos(ArqEnt, ArqSai: String): Boolean;
var
  StrmEnt, StrmSai: TFileStream;
begin
  Result := false;
  if not FileExists(ArqEnt) then
    begin
      ShowMessage('Falta :' + ArqEnt);
      exit;
    end;
  Result := true;
  StrmEnt := TFileStream.Create(ArqEnt, fmOpenRead);
  try
    try
      // if FileExists(ArqSai)
      StrmSai := TFileStream.Create(ArqSai, fmOpenWrite or fmCreate);
      try
        StrmSai.CopyFrom(StrmEnt, StrmEnt.size);
      finally
        StrmSai.Free;
      end;
    finally
      StrmEnt.Free;
    end;
  except
    Result := false;
  end;
end;

function CheckDataValida(aa, mm, dd: word): TDateTime;
begin
 { if dd < 1 then
  begin


  end;}

  if (mm < 1) then
    begin
      mm := 12;
      aa := aa - 1;
    end;
  if (mm > 13) then
    begin
      mm := 1;
      aa := aa + 1;
    end;
  // check ultimo dia de agosto
  if (mm = 2) and (dd > 28) then
    begin
      if not isLeapYear(aa) then
        dd := 28
      else
        dd := 29;
    end;

  Result := EncodeDate(aa, mm, dd);

end;

function PEGDiretorio(ArqEnt, CODIGO: String): string;
var
  F: TextFile;
  S: string;

begin
  Result := '';

  if not FileExists(ArqEnt) then
    begin
      exit;
    end;



  // if OpenDialog1.Execute then            { Display Open dialog box }
  // begin

  try
    AssignFile(F, ArqEnt); { File selected in dialog }
    Reset(F);
    while not SeekEof(F) do
      begin
        Readln(F, S);
        if Pos(CODIGO, S) <> 0 then
          Result := trim(copy(S, Length(CODIGO) + 2, Length(S)));
      end;
    CloseFile(F);
  except
    CloseFile(F);
  end;
  if Result <> '' then
    begin
      if copy(Result, Length(Result), 1) <> '\' then
        Result := Result + '\';
      if not directoryexists(Result) then
        begin
          ShowMessage('Diretorio Invalido:' + Result);
          Result := '';
        end;

    end
end;

function Idade(nasc, hoje: TDate): Double;
var
  Ano2, Ano1, Mes2, Mes1, Dia2, Dia1: word;
begin
  DecodeDate(hoje, Ano2, Mes2, Dia2);
  DecodeDate(nasc, Ano1, Mes1, Dia1);
  if Dia2 > Dia1 then
    if Mes2 > Mes1 then
      Dec(Mes2)
    else
      begin
        Mes2 := 12;
        Dec(Ano2);
      end;
  if Mes2 < Mes1 then
    begin
      Dec(Ano2);
      Inc(Mes2, 12);
    end;
  Ano2 := Ano2 - Ano1;
  Mes2 := Mes2 - Mes1;
  Result := Integer(Ano2) + (Integer(Mes2) / 12);
end;

function IdadeAnos(nasc, hoje: TDate): Integer;
var
  Ano2, Ano1, Mes2, Mes1, Dia2, Dia1: word;
begin
  DecodeDate(hoje, Ano2, Mes2, Dia2);
  DecodeDate(nasc, Ano1, Mes1, Dia1);
  if Dia2 > Dia1 then
    if Mes2 > Mes1 then
      Dec(Mes2)
    else
      begin
        Mes2 := 12;
        Dec(Ano2);
      end;
  if Mes2 < Mes1 then
    begin
      Dec(Ano2);
      Inc(Mes2, 12);
    end;
  Ano2 := Ano2 - Ano1;
  Mes2 := Mes2 - Mes1;
  Result := Integer(Ano2);
end;

function DataExtendida(tdata: TDate): string;
const
  meses: array [1 .. 12] of PChar = ('Janeiro', 'Fevereiro', 'Março', 'Abril',
    'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro',
    'Dezembro');
var
  Ano, mes, Dia: word;
begin
  DecodeDate(tdata, Ano, mes, Dia);
  // meses :=
  Result := inttostr(Integer(Dia)) + ' de ' + meses[Integer(mes)] + ' de ' +
    inttostr(Integer(Ano));
end;

function ptRound(tvalor: Double; numero: cardinal): Double;
const
  divisor: array [1 .. 7] of Integer = (10, 100, 1000, 10000, 100000,1000000,10000000);
begin
  Result := tvalor;
  if numero > 7 then
    begin
      ShowMessage('Limite de PtRound = 7');
      exit;
    end;

  try
    Result := (round(tvalor * divisor[numero]) / divisor[numero]);
  except
    Result := tvalor;
    raise;
  end;
end;

function TireosDecimais(tlit: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(tlit) do
    begin
      if ((tlit[i] <> ',') and (tlit[i] <> '.')) then
        Result := Result + tlit[i];
    end;
  // break;

end;

     // extr
function UltimaPalavra(tlit: string): string;
var
  i: Integer;
 // n : integer;
begin
  Result := '';
  i := Length(tlit);
 // i := n;
  While  i > 0 do
    begin
      if ((tlit[i] <> '\')) then
        Result := tlit[i] + Result
      else
        break;
      i := i - 1;
    end;
  // break;

end;

function PrimeiraPalavra(tlit: string): string;
var
  i: Integer;
  n : integer;
begin
  Result := '';
  i := 1;
  n := Length(tlit);
  While  i < (n+1) do
    begin
      if ((copy(tlit,i,1) <> ' ')) then
        Result :=  Result + copy(tlit,i,1)
      else
        break;
      i := i + 1;
    end;
  // break;

end;





function Palavras(tcampo: string; quantos: Integer): string;
var
palavra_cont,i : integer;
begin
  Result := '';
  palavra_cont := 0;
  for i := 1 to Length(tcampo) do
    begin
      if (tcampo[i] <> ' ')  then
        Result := Result + tcampo[i]
      else
      begin
         INC(palavra_cont,1);
         if palavra_cont = quantos then break;
         result := result + ' ';
      end;
    end;
end;





function SoNumerico(tlit: string): string;
var
  i: Integer;
begin // nao coloca zero à esquerda
  Result := '';
  for i := 1 to Length(tlit) do
    if ((tlit[i] = '0') or (tlit[i] = '1') or (tlit[i] = '2') or (tlit[i] = '3')
      or (tlit[i] = '4') or (tlit[i] = '5') or (tlit[i] = '6') or
      (tlit[i] = '7') or (tlit[i] = '8') or (tlit[i] = '9')) then
      begin
        if ((tlit[i] = '0') and (Result = '')) then
          continue;
        Result := Result + tlit[i];
      end;

end;

function ENumerico(tlit: string): boolean;
var
  i: Integer;
begin // nao coloca zero à esquerda
  Result := true;
  for i := 1 to Length(tlit) do
  begin
    if not((tlit[i] = '0') or (tlit[i] = '1') or (tlit[i] = '2') or (tlit[i] = '3')
      or (tlit[i] = '4') or (tlit[i] = '5') or (tlit[i] = '6') or
      (tlit[i] = '7') or (tlit[i] = '8') or (tlit[i] = '9')) then
      begin
        result := false;
        break;
      end;
  end;
end;

function ENumerico_Currency(tlit: string): boolean;
var
  i: Integer;
begin // nao coloca zero à esquerda
  Result := true;
  tlit := trim(tlit);
  for i := 1 to Length(tlit) do
  begin
    if not((tlit[i] = '0') or (tlit[i] = '1') or (tlit[i] = '2') or (tlit[i] = '3')
      or (tlit[i] = '4') or (tlit[i] = '5') or (tlit[i] = '6') or
      (tlit[i] = '7') or (tlit[i] = '8') or (tlit[i] = '9') or (tlit[i] = '.') or (tlit[i] = ',')) then
      begin
        result := false;
        break;
      end;
  end;
end;



function SoNumerico_Incluezero(tlit: string): string;
var
  i: Integer;
begin // nao coloca zero à esquerda
  Result := '';
  for i := 1 to Length(tlit) do
    if ((tlit[i] = '0') or (tlit[i] = '1') or (tlit[i] = '2') or (tlit[i] = '3')
      or (tlit[i] = '4') or (tlit[i] = '5') or (tlit[i] = '6') or
      (tlit[i] = '7') or (tlit[i] = '8') or (tlit[i] = '9')) then
      begin

        Result := Result + tlit[i];
      end;

end;




function SoNumericoBB(tlit: string): string;
var
  i: Integer;
begin // Tira os hifens
  Result := '';
  for i := 1 to Length(tlit) do
  begin
    if (tlit[i] = '-')  then continue;
    Result := Result + tlit[i];
  end;

end;




function SoAlfaNumerico(tlit: string): string;
var
  i: Integer;
begin
  {
    function StripNonAlphaNumeric(const AValue: string): string;
    var
    SrcPtr, DestPtr: PChar;
    begin
    SrcPtr := PChar(AValue);
    SetLength(Result, Length(AValue));
    DestPtr := PChar(Result);
    while SrcPtr <> #0 do begin
    if SrcPtr[0] in ['a'..'z', 'A'..'Z', '0'..'9'] then begin
    DestPtr[0] := SrcPtr[0];
    Inc(DestPtr);
    end;
    Inc(SrcPtr);
    end;
    SetLength(Result, DestPtr - PChar(Result));
    end;
  }

  Result := '';
  for i := 1 to Length(tlit) do
    begin
      if not(tlit[i] in ['a' .. 'z', 'A' .. 'Z', '0' .. '9', ' ']) then
        continue;
      Result := Result + tlit[i];
    end;

end;

function FormateReaisBB(tcampo: string): string;
var
  //tcampo2: string;
  i: Integer;

begin
  if trim(tcampo) = '' then
    Result := '0'
  else
    try
      tcampo := trim(tcampo);
      i := Pos(',',tcampo);
      if i = 0 then
      begin
         tcampo := tcampo + '00';
      end
      else
          tcampo := copy(tcampo,1,i-1)+copy(tcampo,i+1,2);
      result := '';
      for i := 1 to Length(tcampo) do
         if tcampo[i] <> '.' then
            result := result + tcampo[i];
    except
      Result := '0';
      ShowMessage('problemas tirar virgula');
    end;

end;




function ptTruncRound(tvalor: Double; numero: cardinal): Double;
const
  divisor: array [1 .. 5] of Double = (10.0, 100.0, 1000.0, 10000.0, 100000.0);
var
  tint: Double;
  tfrace: Double;
  tfraceint: Integer;
  tlit: string;
begin
  Result := tvalor;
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
        tlit := format('%2.1f', [tfrace]);
        tlit := TireosDecimais(trim(tlit));
        tfraceint := strtoint(tlit);
        tfrace := tfraceint / divisor[numero];
      end;

    Result := tint + tfrace;
  except
    Result := tvalor;
    raise;
  end;
end;

function checkstrtoInt(tcampo: string): Integer;
begin
  if trim(tcampo) = '' then
    Result := 0
  else
    try
      Result := strtoint(tcampo);
    except
      Result := 0;
      ShowMessage('problemas de Converter inteiro');
    end;
end;

function checkstrtoFloat(tcampo: string): Double;
var
  tcampo2: string;
  i: Integer;
begin

  if trim(tcampo) = '' then
    Result := 0
  else
    try
      tcampo := trim(tcampo);
      if (Length(tcampo) > 3) and (copy(tcampo, Length(tcampo) - 2, 1) = '.')
      then
        tcampo := copy(tcampo, 1, Length(tcampo) - 3) + ',' +
          copy(tcampo, Length(tcampo) - 1, 2);

      while Pos('.', tcampo) > 0 do
        begin
          tcampo2 := '';
          for i := 1 to Length(tcampo) do
            if tcampo[i] <> '.' then
              tcampo2 := tcampo2 + tcampo[i];
          tcampo := tcampo2;
        end;
      Result := strtofloat(tcampo);
    except
      Result := 0;
      ShowMessage('problemas de Converter Numero Double');
    end;
end;

function troquevirgulaporponto(tcampo: string): string;
var
  tcampo2: string;
  i: Integer;

begin
  if trim(tcampo) = '' then
    Result := '0'
  else
    try
      tcampo := trim(tcampo);

      while Pos(',', tcampo) > 0 do
        begin
          tcampo2 := '';
          for i := 1 to Length(tcampo) do
            if tcampo[i] <> ',' then
              tcampo2 := tcampo2 + tcampo[i]
            else
              tcampo2 := tcampo2 + '.';
          tcampo := tcampo2;
        end;
      Result := tcampo;
    except
      Result := '0';
      ShowMessage('problemas tirar virgula');
    end;

end;

function checkFloattostr(tcampo: Double): string;
begin
  Result := floattostrf(tcampo, ffNumber, 12, 2);
end;

function formatDataArquivo(tdata: TDate): string;
var
  Ano, mes, Dia: word;
  tcampo: string;
begin
  DecodeDate(tdata, Ano, mes, Dia);
  tcampo := inttostr(mes);
  if Length(tcampo) < 2 then
    tcampo := '0' + tcampo;
  Result := inttostr(Ano) + '_' + tcampo;
  tcampo := inttostr(Dia);
  if Length(tcampo) < 2 then
    tcampo := '0' + tcampo;
  Result := Result + '_' + tcampo;
end;

function Complete(tcampo: string; quantos: Integer): string;
begin
  Result := tcampo;
  while Length(Result) < quantos do
    Result := ' ' + Result;
end;

function CompleteZeros(tcampo: string; quantos: Integer): string;
begin
  Result := trim(tcampo);
  while Length(Result) < quantos do
    Result := '0' + Result;
end;

function CompleteDireita(tcampo: string; quantos: Integer): string;
begin
  Result := tcampo;
  while Length(Result) < quantos do
    Result := Result + ' ';
end;

function GetAveCharSize(Canvas: TCanvas): TPoint;
var
  i: Integer;
  Buffer: array [0 .. 51] of char;
begin
  for i := 0 to 25 do
    Buffer[i] := Chr(i + Ord('A'));
  for i := 0 to 25 do
    Buffer[i + 26] := Chr(i + Ord('a'));
  GetTextExtentPoint(Canvas.Handle, Buffer, 52, TSize(Result));
  Result.X := (Result.X div 52) + 1;

end;

function PTInttoStr(numero: Integer; quantos: Integer): string;
begin
  Result := inttostr(numero);
  while strlen(PChar(Result)) < cardinal(quantos) do
    Result := ' ' + Result;
end;

function UmAnoAMais(tdata: TDateTime): TDateTime;
var
  Dia, mes, Ano: word;
begin
  DecodeDate(tdata, Ano, mes, Dia);
  Inc(Ano);
  if (mes = 02) and (Dia = 29) then
    begin
      if not isLeapYear(Ano) then
        Dia := 28;
    end;
  Result := EncodeDate(Ano, mes, Dia)
end;

function UmAnoAMenos(tdata: TDateTime): TDateTime;
var
  Dia, mes, Ano: word;
begin
  DecodeDate(tdata, Ano, mes, Dia);
  Dec(Ano);
  if (mes = 02) and (Dia = 29) then
    begin
      if not isLeapYear(Ano) then
        Dia := 28;
    end;
  Result := EncodeDate(Ano, mes, Dia);
end;


function AnoAMais(tdata: TDateTime;anos:integer): TDateTime;
var
  Dia, mes, Ano: word;
begin
  DecodeDate(tdata, Ano, mes, Dia);

  Ano := ano + anos;
  if (mes = 02) and (Dia = 29) then
    begin
      if not isLeapYear(Ano) then
        Dia := 28;
    end;
  Result := EncodeDate(Ano, mes, Dia)
end;

function AnoAMenos(tdata: TDateTime;anos:integer): TDateTime;
var
  Dia, mes, Ano: word;
begin
  DecodeDate(tdata, Ano, mes, Dia);
  Ano := ano - anos;
  if (mes = 02) and (Dia = 29) then
    begin
      if not isLeapYear(Ano) then
        Dia := 28;
    end;
  Result := EncodeDate(Ano, mes, Dia);
end;




function CompleteString(Canvas: TCanvas; tcampo: string; quantos: Integer;
  direita: Boolean): string;
var
  R: TRect;
  P: TPoint;
begin
  Result := tcampo;

  P := GetAveCharSize(Canvas);
  while ((Canvas.TextWidth(Result) + P.X) < quantos) do
    begin
      if direita then
        Result := Result + ' '
      else
        begin
          Result := ' ' + Result;
        end;

    end;

end;

procedure PegaUsuarioeCompanhia(var Usuario, companhia: String);
var
  Reg: Tregistry;
begin
  Usuario := '';
  companhia := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
{$IFNDEF MLSA}
  companhia := '';
{$ENDIF}
  // rever essa rotina
  { Reg := TRegistry.Create;
    Reg.rootkey := HKEY_CURRENT_USER;
    if reg.OpenKey('Software\Microsoft\MS Setup (ACME)\'
    + 'User Info',false) then
    begin
    usuario   := Reg.ReadString('DefName');
    companhia := Reg.ReadString('DefCompany');
    end; }
end;

function TransfUnid(tvalor: Double; ParaArroba: Boolean): Double;

begin
  if tvalor = 0 then
    begin
      Result := 0;
      exit;
    end;
  if ParaArroba = true then
    begin
      Result := (trunc(tvalor) div 15) + ((trunc(tvalor) mod 15) / 100);
    end
  else
    begin
      Result := (frac(tvalor) * 100) + (trunc(tvalor) * 15)
    end;

end;

function ValorLiteral(tvalor: string): string;
const
  Ordem: array [1 .. 3, 1 .. 2] of PChar = ((' mil', ' mil'),
    (' mi-lhao', ' mi-lho-es'), (' bi-lhao', ' bi-lho-es'));

  vet_cem: array [1 .. 9] of PChar = (' cen-to', ' du-zen-tos', ' tre-zen-tos',
    ' qua-tro-cen-tos', ' qui-nhen-tos', ' se-is-cen-tos', ' se-te-cen-tos',
    ' oi-to-cen-tos', ' no-ve-cen-tos');

  vet_dez: array [1 .. 8] of PChar = (' vin-te', ' trin-ta', ' qua-ren-ta',
    ' cin-quen-ta', ' ses-sen-ta', ' se-ten-ta', ' oi-ten-ta', ' no-ven-ta');
  vet_19: array [1 .. 19] of PChar = (' um', ' dois', ' tres', ' qua-tro',
    ' cin-co', ' se-is', ' se-te', ' oi-to', ' no-ve', ' dez', ' on-ze',
    ' do-ze', ' tre-ze', ' qua-tor-ze', ' quin-ze', ' de-zes-se-is',
    ' de-ze-sse-te', ' de-zoi-to', ' de-ze-no-ve');

  moeda: string = ' re-ais';
  cents: string = ' cen-ta-vos';

  moeda_sing: string = ' re-al';
  cent_sing: string = ' cen-ta-vo';

  function Dezenas(campo: string): string;
  begin
    Result := '';
    if checkstrtoInt(campo) < 20 then
      begin
        Result := vet_19[checkstrtoInt(campo)];
        exit;
      end;
    Result := vet_dez[checkstrtoInt(copy(campo, 1, 1)) - 1];
    if checkstrtoInt(copy(campo, 2, 1)) <> 0 then
      Result := Result + ' e' + vet_19[checkstrtoInt(copy(campo, 2, 1))];

  end;

  function Centavos(campo, tresp_ant: string): string;
  var
    tum: string;
  begin
    Result := '';
    if (checkstrtoInt(copy(campo, 1, 2)) = 0) then
      exit;

    IF tresp_ant <> '' then
      Result := Result + ' ,';

    tum := Dezenas(copy(campo, 1, 2));
    Result := Result + tum;
    if trim(tum) = 'um' then
      Result := Result + cent_sing
    else
      Result := Result + cents;

  end;

  function extenso(campo, tresp_ant: string): string;

  begin
    Result := '';
    if checkstrtoInt(copy(campo, 1, 1)) <> 0 then
      begin
        IF tresp_ant <> '' then
          Result := Result + ' ,';

        Result := Result + vet_cem[checkstrtoInt(copy(campo, 1, 1))];
        if checkstrtoInt(copy(campo, 2, 2)) <> 0 then
          Result := Result + ' e'
        else
          begin
            if copy(campo, 1, 1) = '1' then
              Result := Result + 'cem'; // excessao do cem X cento
            exit;
          end;
      end
    else
      begin
        IF checkstrtoInt(copy(campo, 2, 2)) = 0 then
          exit;
        IF tresp_ant <> '' then
          Result := Result + ' ,';

      end;

    Result := Result + Dezenas(copy(campo, 2, 2));

  end;

var
  j, i, tordem: Integer;
  digitos: Integer;
begin

  tvalor := trim(tvalor);
  digitos := Pos('.', tvalor);
  if digitos = 0 then
    digitos := Pos(',', tvalor);
  if digitos <> 0 then
    Dec(digitos, 1);
  j := (digitos mod 3);
  if j <> 0 then
    begin
      j := 3 - j;
      while j <> 0 do
        begin
          tvalor := ' ' + tvalor;
          Dec(j, 1);
        end;
    end;
  tordem := ((Length(tvalor) - 3) div 3) - 1;
  Result := '';
  i := 1;
  while i <= (Length(tvalor) - 3) do
    begin
      Result := Result + extenso(copy(tvalor, i, 3), Result);
      if (tordem <> 0) and (checkstrtoInt(copy(tvalor, i, 3)) <> 0) then
        if checkstrtoInt(copy(tvalor, i, 3)) = 1 then
          Result := Result + Ordem[tordem, 1]
        else
          Result := Result + Ordem[tordem, 2];
      Dec(tordem, 1);
      Inc(i, 4);
    end;
  if Result <> '' then
    if trim(Result) = 'um' then
      Result := Result + moeda_sing
    else
      Result := Result + moeda;

  Result := Result + Centavos(copy(tvalor, i, 3), Result);

end;

function Troque(original,substitui,ostring:string):string;
//var
//pos : integer;
//len : integer;
begin

{before := 'This is a way to live A big life';

  after  := StringReplace(before, ' a ', ' THE ',
                          [rfReplaceAll, rfIgnoreCase]);
  ShowMessage('Before = '+before);
  ShowMessage('After  = '+after);}

result := StringReplace(ostring,original,substitui,[rfIgnoreCase]);

end;

function Posicione(tcampo: string; tam1, tam2: Integer): TStrings;
var
  i, j, z, padrao: Integer;
  tdisplay, dig: string;
begin
  Result := TstringList.Create;
  if tam1 = 0 then
    tam1 := 80;
  padrao := tam1;
  tdisplay := '';
  i := 1;
  while (i <= Length(tcampo)) do
    begin
      if (tdisplay = '') and (copy(tcampo, i, 1) = ' ') then
        begin
          Inc(i, 1);
          continue;
        end;
      if copy(tcampo, i, 1) <> '-' then
        begin
          tdisplay := tdisplay + copy(tcampo, i, 1);
          Dec(padrao, 1);
          if (padrao < 1) or ((i = Length(tcampo)) and (tdisplay <> '')) then
            begin
              if (i = Length(tcampo)) or (copy(tcampo, i + 1, 1) = ' ') then
                Result.Add(tdisplay)
              else
                begin
                  j := i;
                  while j <> 1 do
                    begin
                      if copy(tcampo, j, 1) = '-' then
                        begin
                          Result.Add
                            (copy(tdisplay, 1,
                            Length(tdisplay) - (i - j)) + '-');
                          break;
                        end
                      else
                        begin
                          if copy(tdisplay, j, 1) = ' ' then
                            begin
                              Result.Add
                                (copy(tdisplay, 1, Length(tdisplay) - (i - j)));
                              break;
                            end;
                        end;
                      Dec(j, 1);
                    end;
                  i := j;
                end;
              tdisplay := '';
              padrao := tam2;
            end;
        END;
      Inc(i, 1);
    end;
  if Result.Count < 2 then
    Result.Add('');
  for i := 0 to Result.Count - 1 do
    begin
      padrao := tam2;
      if i = 0 then
        padrao := tam1;
      if Length(Result.Strings[i]) < padrao then
        begin
          Result.Strings[i] := Result.Strings[i] + ' ';
          dig := 'x';
          while Length(Result.Strings[i]) < padrao do
            begin
              Result.Strings[i] := Result.Strings[i] + dig;
              IF dig = 'x' then
                dig := '-'
              ELSE
                dig := 'x'
            END;
        end;
    END;
end;

function tireHifen(tcampo: string): string;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while (i <= Length(tcampo)) do
    begin
      if (copy(tcampo, i, 1) = '-') then
        begin
          Inc(i, 1);
          continue;
        end;
      Result := Result + copy(tcampo, i, 1);
      Inc(i, 1);
    end;

end;

function formatadoDBF(tcampo: string): string;
var
  i: Integer;
begin
  Result := '';
  i := 1;
  while (i <= Length(tcampo)) do
    begin
      if (copy(tcampo, i, 1) = '-') or (copy(tcampo, i, 1) = '+') or (copy(tcampo, i, 1) = ' ') or
         (copy(tcampo, i, 1) = '*') or  (copy(tcampo, i, 1) = '.')
          then
        begin
          Result := Result + '_';
          Inc(i, 1);
          continue;
        end;
      Result := Result + copy(tcampo, i, 1);
      Inc(i, 1);
    end;

end;




function Domingo_HExtra(thoras, tsal: Double): Double;
var
  tstring: string;
begin
  Result := 0;
  IF thoras = 0 then
    exit;
  Result := thoras * (tsal / 240);
  tstring := floattostrf(Result, ffNumber, 12, 2);
  Result := checkstrtoFloat(trim(tstring));
end;

function Normal_HExtra(thoras, tsal: Double): Double;
var
  tstring: string;
begin
  Result := 0;
  IF thoras = 0 then
    exit;
  Result := (thoras * (tsal / 220)) * 1.50;
  tstring := floattostrf(Result, ffNumber, 12, 2);
  Result := checkstrtoFloat(trim(tstring));
end;

function Noturno_HExtra(thoras, tsal: Double): Double;
var
  tstring: string;
begin
  Result := 0;
  IF thoras = 0 then
    exit;
  Result := (thoras * (tsal / 220)) * 2.25;

  tstring := floattostrf(Result, ffNumber, 12, 2);

  Result := checkstrtoFloat(trim(tstring));
end;

function EMenor(tnasc, thoje: TDateTime; tidadelimite: Integer): Boolean;
var
  Ano, Ano2, mes, Mes2, Dia, Dia2: word;
begin
  Result := false;
  DecodeDate(tnasc, Ano, mes, Dia);
  DecodeDate(thoje, Ano2, Mes2, Dia2);
  if (Ano2 - Ano) <= 16 then
    begin
      if (Ano2 - Ano) < 16 then
        Result := true
      else
        begin
          if (Mes2 - mes) < 0 then
            Result := true
          else
            begin
              if (Dia2 - Dia) < 0 then
                Result := true;
            end;
        end;
    end;
end;

function MesLiteral(mes: Integer): string;
const
  meses: array [1 .. 12] of PChar = ('JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN',
    'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ');
begin
  // meses :=
  Result := meses[Integer(mes)];
end;

function EMaior(ttotal, tvalor: Double): Boolean;
begin
  Result := false;
  if checkstrtoFloat(floattostrf(ttotal, ffNumber, 12, 2)) >
    checkstrtoFloat(floattostrf(tvalor, ffNumber, 12, 2)) then
    Result := true;
end;

function UltimoDiaMes(tdata: TDateTime): TDateTime;
var
  Ano, mes, Dia: word;

begin
  DecodeDate(tdata, Ano, mes, Dia);
  Dia := 28;
  Result := EncodeDate(Ano, mes, Dia);
  while strtoint(FormatDateTime('mm', Result)) = mes do
    Result := Result + 1;
  Result := Result - 1;

end;

function PrimeiroDiaMes(tdata: TDateTime): TDateTime;
var
  Ano, mes, Dia: word;

begin
  DecodeDate(tdata, Ano, mes, Dia);
  Dia := 1;
  Result := EncodeDate(Ano, mes, Dia);
end;

function DataRetornoFerias(tdata: TDateTime): TDateTime;
var
  Ano, mes, Dia: word;
  ultimodia: TDateTime;
begin
  Result := tdata;
  while (DAYOFWEEK(Result) = 1) do // or (DayofWeek(result) = 7)  do
    Result := Result + 1;
end;

function DataPgINSS(tdata: TDateTime): TDateTime;
var
  Ano, mes, Dia: word;
  ultimodia: TDateTime;
begin
  DecodeDate(UltimoDiaMes(tdata), Ano, mes, Dia);
  Inc(mes, 1);
  if mes > 12 then
    begin
      Inc(Ano, 1);
      mes := 1;
    end;
  Result := EncodeDate(Ano, mes, 2); // sábado e domin
  while (DAYOFWEEK(Result) = 1) or (DAYOFWEEK(Result) = 7) do
    Result := Result - 1;

end;

function DataPgFGTS(tdata: TDateTime): TDateTime;
var
  Ano, mes, Dia: word;
  ultimodia: TDateTime;
begin
  DecodeDate(UltimoDiaMes(tdata), Ano, mes, Dia);
  Inc(mes, 1);
  if mes > 12 then
    begin
      Inc(Ano, 1);
      mes := 1;
    end;
  Result := EncodeDate(Ano, mes, 7);
  while (DAYOFWEEK(Result) = 1) or (DAYOFWEEK(Result) = 7) do
    Result := Result + 1;

end;

function ptcopy(tcampo: string; i, j: Integer): string;
begin
  Result := copy(tcampo, i, j);
end;

function ColunaValida(A: array of Integer; numero: Integer): Boolean;
var
  i: Integer;
begin
  Result := false;
  for i := 0 to High(A) do
    if A[i] = numero then
      begin
        Result := true;
        break;
      end;

end;

function Descomprime(campo: string): TStrings;
var
  ind: Integer;
begin
  Result := TstringList.Create;

  ind := Pos('/', campo);
  while (ind <> 0) do
    begin
      Result.Add(copy(campo, 1, (ind - 1)));
      Delete(campo, 1, ind);
      ind := Pos('/', campo);
    end;
  if campo <> '' then
    Result.Add(campo);

end;

function PesquisaIgualdade(tsubvalor, tcampo: string): Boolean;
var
  vetSub: TStrings;
  ind, i: Integer;
begin
  Result := false;

  vetSub := TstringList.Create;

  ind := Pos('/', tsubvalor);
  while (ind <> 0) do
    begin
      vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
      Delete(tsubvalor, 1, ind);
      ind := Pos('/', tsubvalor);
    end;
  if tsubvalor <> '' then
    vetSub.Add(tsubvalor);

  for ind := 0 to (vetSub.Count - 1) do
    begin
      if (vetSub[ind] = tcampo) then
        begin
          Result := true;
          break;
        end;
    end;
  vetSub.Free;

end;

{ // em funcoesfiltro
function PegLista(Lista:TStrings;tcampo:string):string;
var
i,ind : integer;
begin
result := '';
for i := 0 to Lista.Count - 1 do
begin
  result := VlrDireto(tcampo,Lista.Strings[i]);
  if result <> '' then
     break;
end;

end;

function VlrDireto(tnomecampo:string;tcampo:string):string;
var
i,ind : integer;
begin
result := '';
//if Lista.Count < 2 then exit;
tnomecampo := tnomecampo+'=';
ind := Pos(tnomecampo,tcampo);
if ind > 0 then
   begin
   result := tcampo;
   ind := Pos('=',tcampo);
   if ind > 0 then
      delete(result,1,ind);
   end;
end;
 }

function CondicaoValida(tsubvalor,tvalor:string):Boolean;
var
 vetSub : TStrings;
 ind : integer;
begin
 result := false;
 vetSub := TStringList.Create;
 ind := pos('/',tsubvalor);
 while (ind <> 0) do
 begin
    VetSub.add(copy(tsubvalor,1,(ind-1)) );
    delete(tsubvalor,1,ind);
    ind := pos('/',tsubvalor);
 end;
 if tsubvalor <> '' then
    VetSub.add(tsubvalor);
 for ind := 0 to (vetSub.Count - 1) do
   if pos(VetSub.Strings[ind],tvalor) <> 0 then
   begin
      result := true;
      break;
   end;
vetSub.Free;
end;

function PegSubCampos(tcampo:string):TStrings;
var
ind : integer;
tsubvalor : string;
begin
   result := TStringList.Create;
   tsubvalor := tcampo;
   ind := pos('/',tsubvalor);
   while (ind <> 0) do
   begin
      Result.add(copy(tsubvalor,1,(ind-1)) );
      delete(tsubvalor,1,ind);
      ind := pos('/',tsubvalor);
   end;
   if tsubvalor <> '' then
      Result.add(tsubvalor);

end;


{
  function tireosdecimais(tlit:string):string;
  var
  i : integer;
  begin
  result := '';
  for i := 1 to Length(tlit)  do
  if ((tlit[i] <> ',') and (tlit[i] <> '.')) then
  result  := result + tlit[i]
  else
  continue;

  end;
}

{ TDadosParceiro }

end.
