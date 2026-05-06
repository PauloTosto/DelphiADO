unit funcoes_uti_servidor;

interface
uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  DB, Dialogs, ADODB, ADOINT, adoparsept, DBXJSON, variants,System.JSON,Math;

function AdoQueryLocal(adodataset: TAdoDataSet; diretorio: String;
  strselect: string; indexname: string = ''): TAdoDataSet;

function ptRound(tvalor: double; numero: cardinal): double;
function ptTruncRound(tvalor: double; numero: cardinal): double;
function ptRoundUp(tvalor: double; numero: cardinal): double;

function UltimoDiaMes(tdata: TDateTime): TDateTime;
function PrimeiroDiaMes(tdata: TDateTime): TDateTime;
function Complete(tcampo: string; quantos: integer): string;
function CompleteZero(tcampo: string; quantos: integer): string;
function CompleteDireita(tcampo: string; quantos: integer): string;
function SubstituaVirgula(tcampo: string): string;
function checkstrtoFloat(tcampo: string): double;
function PreencheEspaco(tcampo: string; quantos: integer): string;
function DataVazia():TDateTime;

function MaxId(diretorio, strselect: string): integer;
function AdoQuery_Desconectado(diretorio: String; strselect: string;
  adodataset: TAdoDataSet): TAdoDataSet;
function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string)
  : string; overload;
function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string;
  ExcluaCampos: TStrings): string; overload;

procedure InicializeTodosFields(otabela: TCustomADODataSet);


implementation

function AdoQueryLocal(adodataset: TAdoDataSet; diretorio: String;
  strselect: string; indexname: string = ''): TAdoDataSet;
var
  ConnStr: WideString;
begin
  if adodataset.Active then
    adodataset.Close;
  result := adodataset; // adodataset;
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  result.ConnectionString := ConnStr;
  result.CommandType := CmdText;
  result.CommandText := strselect;
  result.CursorLocation := clUseClient;
  if (indexname <> '') then
    result.indexname := indexname
  else
    result.indexname := '';
  result.Active := true;
  result.First;
end;
function ptRound(tvalor: double; numero: cardinal): double;
const
  divisor: array [1 .. 6] of integer = (10, 100, 1000, 10000, 100000, 1000000);
begin
  result := tvalor;
  if numero > 6 then
    begin
      ShowMessage('Limite de PtRound = 6');
      exit;
    end;

  try

    result := (round(tvalor * divisor[numero]) / divisor[numero]);
  except
    result := tvalor;
    raise;
  end;
end;

function tireosdecimais(tlit: string): string;
var
  i: integer;
begin
  result := '';
  for i := 1 to Length(tlit) do
    if ((tlit[i] <> ',') and (tlit[i] <> '.')) then
      result := result + tlit[i]
    else
      break;

end;

function ptTruncRound(tvalor: double; numero: cardinal): double;
const
  divisor: array [1 .. 5] of double = (10.0, 100.0, 1000.0, 10000.0, 100000.0);
var
  tint: double;
  tfrace: double;
  tfraceint: integer;
  tlit: string;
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
    if tfrace > 0 then
      begin
        tlit := format('%2.1f', [tfrace]);
        tlit := tireosdecimais(trim(tlit));
        tfraceint := strtoint(tlit);
        tfrace := tfraceint / divisor[numero];
      end;

    result := tint + tfrace;
  except
    result := tvalor;
    raise;
  end;
end;


function ptRoundUp(tvalor: double; numero: cardinal): double;
const
  divisor: array [1 .. 5] of double = (10.0, 100.0, 1000.0, 10000.0, 100000.0);
var
  tint: double;
  tfrace: double;
  tfraceint: integer;
  tlit: string;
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
    tint := int(tvalor);

    tfrace := (tvalor - tint);

    tfrace := tfrace * divisor[numero];
    // tfrace := tfrace / divisor[numero-1];
    if tfrace > 0 then
      begin
       // tfrace  := Math.SimpleRoundTo(tfrace,0);
        tlit := format('%2.4f', [tfrace]);
        tfrace := strtofloat(tlit);
        tfrace :=  Math.SimpleRoundTo(tfrace,0);
        tfrace := tfrace / divisor[numero];
      end;

    result := tint + tfrace;
  except
    result := tvalor;
    raise;
  end;
end;



function UltimoDiaMes(tdata: TDateTime): TDateTime;
var
  ano, mes, dia: word;

begin
  decodeDate(tdata, ano, mes, dia);
  dia := 28;
  result := encodeDate(ano, mes, dia);
  while strtoint(FormatDateTime('mm', result)) = mes do
    result := result + 1;
  result := result - 1;

end;

function PrimeiroDiaMes(tdata: TDateTime): TDateTime;
var
  ano, mes, dia: word;

begin
  decodeDate(tdata, ano, mes, dia);
  dia := 1;
  result := encodeDate(ano, mes, dia);
end;

function CompleteDireita(tcampo: string; quantos: integer): string;
begin
  result := tcampo;
  while Length(result) < quantos do
    result := result + ' ';
end;

function Complete(tcampo: string; quantos: integer): string;
begin
  result := tcampo;
  while Length(result) < quantos do
    result := ' ' + result;

end;

function CompleteZero(tcampo: string; quantos: integer): string;
begin
  result := tcampo;
  while Length(result) < quantos do
    result := '0' + result;
end;


function PreencheEspaco(tcampo: string; quantos: integer): string;
begin
  result := trim(tcampo);
  while Length(result) < quantos do
    result := result+' ';

  if Length(result) > quantos then
     result := copy(result,1,quantos);

end;


function checkstrtoFloat(tcampo: string): double;
var
  tcampo2: string;
  i: integer;
begin

  if trim(tcampo) = '' then
    result := 0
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
      result := strtofloat(tcampo);
    except
      result := 0;
      ShowMessage('problemas de Converter Numero Double');
    end;
end;

function SubstituaVirgula(tcampo: string): string;
var
  i: integer;
begin
  result := '';
  i := 1;
  while (i <= Length(tcampo)) do
    begin
      if (copy(tcampo, i, 1) = ',') then
        result := result + '.'
      else
        result := result + copy(tcampo, i, 1);
      INC(i, 1);
    end;

end;
function DataVazia():TDateTime;
begin
   result := strtodate('30/12/1899');
end;


function AdoQuery_Desconectado(diretorio: String; strselect: string;
  adodataset: TAdoDataSet): TAdoDataSet;
var
  ConnStr: WideString;
  adoclass: ClassAdoParse;
  arrayjson: TJSONArray;
  adoconnection: TadoConnection;
begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  adoconnection := TadoConnection.Create(nil);
  adoconnection.LoginPrompt := false;
  adoconnection.ConnectionString := ConnStr;
  result := adodataset;
  // result.ConnectionString := ConnStr;
  result.Connection := adoconnection;
  result.CommandType := CmdText;
  result.CommandText := strselect;
  result.CursorLocation := clUseClient;
  result.Active := true;

  arrayjson := adoclass.AdoDataSettoJson(result);

  result.Connection.Close;
  result := adoclass.JSontoAdoDataSet(result, arrayjson);

end;


function ConstruaInclusao(const otabela: TCustomADODataSet;
  tablename: string): string;
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  oexclua:TStrings;
begin



  // dá valores iniciais a todos os campos não editados...
  InicializeTodosFields(otabela);

  with otabela do
    begin
      result := 'INSERT INTO ' + tablename + ' ( ';
      with otabela do
        virgula := '';
      for i := 0 to Fields.Count - 1 do
        begin
          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          result := result + virgula;
          if (uppercase(Fields[i].FieldName) = 'DESCRI') then
            result := result + '`DESCRI`'
          else
            result := result + Fields[i].FieldName;

          if (virgula = '') then
            virgula := ', ';

        end;
      result := result + ' )   values ( ';
      virgula := '';
      for i := 0 to Fields.Count - 1 do
        begin
          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          tipo := Fields[i].DataType;

          dado := VarToStr(Fields[i].Value);

          case tipo of
            ftDate, ftDateTime:
              begin
                if (dado = '00:00:00') then
                  dado := 'CTOD('''')'
                else
                  begin
                    dado := copy(dado, 1, 10);
                    dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                      strtodate(dado)) + ''')';
                  end;
              end;
            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle, ftLargeInt,
              ftcurrency:
              if (Pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if (trim(dado) = '') then
                dado := '0'
              else
                dado := dado;
            ftBoolean:
              if (dado = 'False') then
                dado := '0'
              else
                dado := '1'
                // ftBlob: Fields[i].newvalue := '';//Result := ftBlob;
          end;

          result := result + virgula;
          result := result + dado;
          if (virgula = '') then
            virgula := ', ';

        end;
      result := result + ' )';

    end;

end;



function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string;
  ExcluaCampos: TStrings): string; overload;
var
  i, z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  ret: Boolean;
begin


  // dá valores iniciais a todos os campos não editados...
  InicializeTodosFields(otabela);

  with otabela do
    begin
      result := 'INSERT INTO ' + tablename + ' ( ';
      with otabela do
        virgula := '';
      for i := 0 to Fields.Count - 1 do
        begin
          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          ret := false;
          for z := 0 to ExcluaCampos.Count - 1 do
            if trim(uppercase(ExcluaCampos[z]))
              = trim((uppercase(Fields[i].FieldName))) then
              begin
                ret := true;
                break;
              end;
          if ret then
            continue;

          result := result + virgula;
          if (uppercase(Fields[i].FieldName) = 'DESCRI') then
            result := result + '`DESCRI`'
          else
            result := result + Fields[i].FieldName;

          if (virgula = '') then
            virgula := ', ';

        end;
      result := result + ' )   values ( ';
      virgula := '';
      for i := 0 to Fields.Count - 1 do
        begin
          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          ret := false;
          for z := 0 to ExcluaCampos.Count - 1 do
            if trim(uppercase(ExcluaCampos[z]))
              = trim((uppercase(Fields[i].FieldName))) then
              begin
                ret := true;
                break;
              end;
          if ret then
            continue;

          tipo := Fields[i].DataType;

          dado := VarToStr(Fields[i].Value);

          case tipo of
            ftDate, ftDateTime:
              begin
                if (dado = '00:00:00') then
                  dado := 'CTOD('''')'
                else
                  begin
                    dado := copy(dado, 1, 10);
                    dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                      strtodate(dado)) + ''')';
                  end;
              end;
            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,  ftLargeInt,
              ftcurrency:
              if (Pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if (trim(dado) = '') then
                dado := '0'
              else
                dado := dado;
            ftBoolean:
              if (dado = 'False') then
                dado := '0'
              else
                dado := '1'
                // ftBlob: Fields[i].newvalue := '';//Result := ftBlob;
          end;

          result := result + virgula;
          result := result + dado;
          if (virgula = '') then
            virgula := ', ';

        end;
      result := result + ' )';

    end;

end;

procedure InicializeTodosFields(otabela: TCustomADODataSet);
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
begin

  with otabela do
    for i := 0 to Fields.Count - 1 do
      begin
        valor := Fields[i].Value;
        if Fields[i].Calculated then
          continue;
        if Fields[i].Lookup then
          continue;

        if (VarToStr(Fields[i].Value) <> '') then
          continue;

        tipo := Fields[i].DataType;

        // ShowMessage( Fields[i].FieldName + ' '+VarToStr(valor));

        // if (not VarIsNull(valor)) then continue;

        case tipo of

          ftSmallInt:
            Fields[i].newvalue := 0;
          ftInteger:
            Fields[i].newvalue := 0; // Result := ftInteger;
          ftLargeInt:
            Fields[i].newvalue := 0; // Result := ftLargeInt;
          ftWord:
            Fields[i].newvalue := 0; // Result := ftWord;
          ftFloat:
            Fields[i].newvalue := 0; // ftFloat;
          ftBCD:
            Fields[i].newvalue := 0; // ftBCD;
          ftBoolean:
            Fields[i].newvalue := false; // ftBoolean;
          ftDate:
            Fields[i].newvalue := 0; // Date();//ftDate;
          ftTime:
            Fields[i].newvalue := 0; // ftTime;
          ftDateTime:
            Fields[i].newvalue := 0; // Date();//Result := ftDateTime;
          ftFixedChar:
            Fields[i].newvalue := ''; // ftFixedChar;
          ftstring:
            Fields[i].newvalue := ''; // Result := ftString;
          ftWideString:
            Fields[i].newvalue := ''; // Result := ftWideString;
          ftMemo:
            Fields[i].newvalue := ''; // Result := ftMemo;
          ftBlob:
            Fields[i].newvalue := ''; // Result := ftBlob;
        end;
      end;
end;

function MaxId(diretorio, strselect: string): integer;
var
  ConnStr: WideString;
  ADOQuery: TADOQuery;
  i: integer;
begin

  result := 0;

  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADOQuery := TADOQuery.Create(nil); // CoRecordSet.Create;
  ADOQuery.ConnectionString := ConnStr;
  ADOQuery.SQL.Add(strselect);
  ADOQuery.CursorLocation := clUseClient;
  ADOQuery.Active := true;
  ADOQuery.First;
  if (not ADOQuery.Eof) then
    begin
      result := ADOQuery.Fields[0].AsInteger;
    end;
  ADOQuery.Active := false;
  ADOQuery.Destroy;

end;



end.
