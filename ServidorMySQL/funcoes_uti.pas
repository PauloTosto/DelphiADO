unit funcoes_uti;

interface

uses
  Windows, Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  DB, Dialogs, ADODB, ADOINT, adoparsept, DBXJSON, variants,System.JSON,Math,API_ConstruaGrave;
       // CriaTabelas_Movimento;



function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;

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
// function PegPlantas(diretorio,tquadra,tcult:string):double;
// function PegHectares(diretorio,tquadra:string):double;
// function PegCaixas(diretorio,tquadra:string;dtaponto,dtafim:tdate):double;
// function SetorAtualData(diretorio,tgleba:string;tdata:TDateTime):string;



function FileTimetoDateTime(FileTime:TFileTime):TdateTime;
function DateTimetoFileTime(FileTime:TDateTime):TFileTime;



function MaxId(diretorio, strselect: string): integer;

// function RetornaFiltroAdo(tfiltro:string;const adodataset:TAdoDataSet):_recordset;
function GraveRegistroLocal(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;

function GraveSoIncluaRegistroLocalSemID(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;

function GraveRegistroLocalComID(DataSet: TDataSet;
  diretorio, nometabela: string; tid: integer): Boolean;

function AdoQueryLocal(adodataset: TAdoDataSet; diretorio: String;
  strselect: string; indexname: string = ''): TAdoDataSet;
function LocalAdoEdite(diretorio, strselect: string): Boolean;
function LocalAdoEditeExclusive(diretorio, strselect: string): Boolean;

function AdoQuery_Desconectado(diretorio: String; strselect: string;
  adodataset: TAdoDataSet): TAdoDataSet;
function AdoQuery_DesconectadoMySql(database, user, password: String;
  strselect: string; adodataset: TAdoDataSet): TAdoDataSet;


 function AdoEditeArray(diretorio: String; strselect: TJSONArray)
  : TJSONArray;



{function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string)
  : string; overload;
function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string;
  ExcluaCampos: TStrings): string; overload;

function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string): string; overload;
function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; ExcluaCampos: TStrings): string; overload;
 }

 function ConstruaInclusaoINVERSA(const otabela: TCustomADODataSet;
  tablename: string): string; overload;

 function ConstruaInclusaoINVERSA(const otabela: TCustomADODataSet;
  tablename: string;ExcluaCampos: TStrings): string; overload;


 function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string)
  : string; overload;
function ConstruaInclusao(const otabela: TCustomADODataSet; tablename: string;
  ExcluaCampos: TStrings): string; overload;

function ConstruaInclusaoLocal(const otabela: TCustomADODataSet;
  tablename: string): string;



function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string): string; overload;
function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; ExcluaCampos: TStrings): string; overload;


function ConstruaAlteracaoSoCampos(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; IncluaCampos: TStrings): string;

function ConstruaDelete(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string): string;
procedure InicializeTodosFields(otabela: TCustomADODataSet);
function SeSenao(ACondicao: Boolean; ATrue,
  AFalse: Variant): Variant;



// function UltimoDiaMes(tdata:TDateTime):TDateTime;
// function PrimeiroDiaMes(tdata:TDateTime):TDateTime;
implementation
uses u_dmadofinan;

function DataVazia():TDateTime;
begin
   result := strtodate('30/12/1899');
end;

function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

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

if (dmadofinan.UD_APIMODO) then
 begin
     oexclua:=TStringList.Create;
     result := APIConstruaInclusao(otabela, tablename,oexclua);
     exit;
 end
 else

 if (dmadofinan.ApiDBF <> 1) then
 begin
   exit;
 end;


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
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,ftLargeInt,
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

function ConstruaInclusaoLocal(const otabela: TCustomADODataSet;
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






                                // de sql formato para DBF
function ConstruaInclusaoINVERSA(const otabela: TCustomADODataSet;
  tablename: string;ExcluaCampos: TStrings): string;
var
  i,z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  oexclua:TStrings;
  ret : boolean;
begin




{
if (dmadofinan.UD_APIMODO) then
 begin
     oexclua:=TStringList.Create;
     result := APIConstruaInclusao(otabela, tablename,oexclua);
     exit;
 end;
 }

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
            result := result + 'DESC'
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
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,   ftLargeInt,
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


function ConstruaInclusaoINVERSA(const otabela: TCustomADODataSet;
  tablename: string): string;
var
  i,z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;

  tret : boolean;
begin




{
if (dmadofinan.UD_APIMODO) then
 begin
     oexclua:=TStringList.Create;
     result := APIConstruaInclusao(otabela, tablename,oexclua);
     exit;
 end;
 }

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
            result := result + 'DESC'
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

 if (dmadofinan.UD_APIMODO) then
 begin
     exit;
 end;

 if (dmadofinan.UD_APIMODO) then
 begin
      result := APIConstruaInclusao(otabela, tablename,
        ExcluaCampos);


     exit;
 end
 else

 if (dmadofinan.ApiDBF <> 1) then
 begin
   exit;
 end;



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
{ StrToDateDef(valor,datadefault) }

function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string): string;
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
  datadefault: TDate;
  oExclua : TStrings;

begin
 if (dmadofinan.UD_APIMODO) then
 begin
      oExclua := TStringList.Create;

     result := APIConstruaAlteracao(otabela, tablename,
        campopesquisa,oExclua);
     exit;
 end;


  datadefault := strtodate('30/12/1899');
  with otabela do
    begin
      result := 'UPDATE ' + tablename + ' SET ';
      with otabela do
        virgula := '';
      vlrcampoPesquisa := '';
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
                if (Fields[i].Value = null) then
                  datas := datadefault
                else
                  datas := VarToDateTime(Fields[i].Value);
                if (datas = datadefault) then
                  dado := 'CTOD('''')'
                else
                  dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                    datas) + ''')';
              end;
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle, ftLargeInt,
              ftcurrency:

              if (Pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if dado = '' then
                dado := '0'
              else
                dado := dado;

            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);
            ftBoolean:
              if (dado = 'False') then
                dado := '0'
              else
                dado := '1'
          end;
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              vlrcampoPesquisa := dado;
              continue;
            end;
          // if (Fields[i].ReadOnly) then continue

          result := result + virgula;
          if (uppercase(Fields[i].FieldName) = 'DESCRI') then
            result := result + trim(tablename) + '.' + Fields[i].FieldName +
              ' = ' + dado
          else
            result := result + Fields[i].FieldName + ' = ' + dado;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;

function ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; ExcluaCampos: TStrings): string; overload;
var
  i, z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
  datadefault: TDate;
  ret: Boolean;
begin

if (dmadofinan.UD_APIMODO) then
 begin
     result := APIConstruaAlteracao(otabela, tablename,
        campopesquisa,ExcluaCampos);
     exit;
 end;


  datadefault := strtodate('30/12/1899');
  with otabela do
    begin

      result := 'UPDATE ' + tablename + ' SET ';
      with otabela do
        virgula := '';
      vlrcampoPesquisa := '';
      for i := 0 to Fields.Count - 1 do
        begin

          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          // if not (Fields[i].FieldKind = fkData) then continue;            //(fkData, fkCalculated, fkLookup, fkInternalCalc, fkAggregate)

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
                if (Fields[i].Value = null) then
                  datas := datadefault
                else
                  datas := VarToDateTime(Fields[i].Value);
                if (datas = datadefault) then
                  dado := 'CTOD('''')'
                else
                  dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                    datas) + ''')';
              end;
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,
              ftcurrency:

              if (Pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if dado = '' then
                dado := '0'
              else
                dado := dado;

            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);
            ftBoolean:
              if (dado = 'False') then
                dado := '0'
              else
                dado := '1'
          end;
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              vlrcampoPesquisa := dado;
              continue;
            end;
          // if (Fields[i].ReadOnly) then continue

          result := result + virgula;
          if (uppercase(Fields[i].FieldName) = 'DESCRI') then
            result := result + trim(tablename) + '.' + Fields[i].FieldName +
              ' = ' + dado
          else
            result := result + Fields[i].FieldName + ' = ' + dado;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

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


function FileTimetoDateTime(FileTime:TFileTime):TdateTime;

var
ModifiedTime :TFileTime;
SystemTime : TSystemTime;
begin
  result := 0;
  if (FileTime.dwLowDateTime = 0) and  (FileTime.dwHighDateTime = 0) then
      Exit;

  try
     FileTimetoLocalFileTime(FileTime,ModifiedTime);
     FileTimetoSystemTime(ModifiedTime,SystemTIme);
     result := SystemTImetoDateTime(SystemTime);
  except
    Result := now;

  end;
end;

function DateTimetoFileTime(FileTime:TDateTime):TFileTime;
var
LocalFileTime,Ft:TFileTime;
SystemTime : TSystemTime;
begin
   result.dwLowDateTime := 0;
   result.dwHighDateTime := 0;
   DateTimetoSystemTime(FileTime,SystemTime);
   SystemTimetoFileTime(SystemTime,LOcalFileTime);
   LOcalFileTimetoFileTime(LOcalFileTime,Ft);
   result := ft;
end;







function MaxId(diretorio, strselect: string): integer;
var
  ConnStr: WideString;
  ADOQuery: TADOQuery;
  i: integer;
begin

  result := 0;
if (Dmadofinan.UD_APIMODO) then
begin
  ShowMessage('Implementar funcoes_uti 380');
  exit;

end;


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















function GraveRegistroLocal(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;
var
  str: string;
  tid: integer;
  adoPesq: TAdoDataSet;
begin
  result := false;
  if DataSet.State in [dsInsert] then
    begin
      try
        tid := MaxId(diretorio, 'Select MAX(ID) from ' + nometabela) + 1;

        { str := 'Select MAX(ID) from '+nometabela;
          adoPesq := TAdoDataset.Create(nil);
          adoPesq :=   AdoQuery_Desconectado(str,diretorio,adoPesq);
          if (adoPesq.RecordCount > 0) then
          begin
          tid := strtoint(adoPesq.Fields[0].Value)+1;
          end; }
        if tid <> 0 then
          with DataSet do
            FieldByName('ID').AsInteger := tid;
      except
        DataSet.Cancel;
        Abort;
      end;
    end;
  if (DataSet is TCustomADODataSet) then
    begin
      str := '';
      if DataSet.State in [dsInsert] then
        begin
          str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela);
          LocalAdoEdite(diretorio, str);
        end
      else if DataSet.State in [dsEdit] then
        begin
          str := ConstruaAlteracao((DataSet as TCustomADODataSet),
            nometabela, 'ID');
          LocalAdoEdite(diretorio, str);
        end;
    end;
end;

function GraveSoIncluaRegistroLocalSemID(DataSet: TDataSet;
  diretorio, nometabela: string): Boolean;
var
  str: string;
  tid: integer;
  adoPesq: TAdoDataSet;
begin
  result := false;

  if (DataSet is TCustomADODataSet) then
    begin
      str := '';
      if DataSet.State in [dsInsert] then
        begin
          str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela);
          LocalAdoEdite(diretorio, str);
        end;
      {else if DataSet.State in [dsEdit] then
        begin
          str := ConstruaAlteracao((DataSet as TCustomADODataSet),
            nometabela, 'ID');
          LocalAdoEdite(diretorio, str);
        end; }
    end;
end;



function GraveRegistroLocalComID(DataSet: TDataSet;
  diretorio, nometabela: string; tid: integer): Boolean;
var
  str: string;
  adoPesq: TAdoDataSet;
begin
  result := false;
  if DataSet.State in [dsInsert] then
    begin
      try

        if tid <> 0 then
          with DataSet do
            FieldByName('ID').AsInteger := tid;
      except
        DataSet.Cancel;
        Abort;
      end;
    end;
  if (DataSet is TCustomADODataSet) then
    begin
      str := '';
      if DataSet.State in [dsInsert] then
        begin
          str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela);
          LocalAdoEdite(diretorio, str);
        end
      else if DataSet.State in [dsEdit] then
        begin
          str := ConstruaAlteracao((DataSet as TCustomADODataSet),
            nometabela, 'ID');
          LocalAdoEdite(diretorio, str);
        end;
    end;

end;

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

function AdoQuery_DesconectadoMySql(database, user, password: String;
  strselect: string; adodataset: TAdoDataSet): TAdoDataSet;
var
  ConnStr: WideString;
  adoclass: ClassAdoParse;
  arrayjson: TJSONArray;
begin

  ConnStr := 'Driver={MySQL ODBC 5.2 ANSI Driver};Server=localhost;Database=' +
    database + ';User=' + user + ';Password=' + password + ';Option=3;';
  // ConnStr := 'Provider=MSDASQL.1;Persist Security Info=False;Data Source ='+datasource+';';
  result := adodataset;
  result.ConnectionString := ConnStr;
  result.CommandType := CmdText;
  result.CommandText := strselect;
  result.CursorLocation := clUseClient;
  result.Active := true;
  arrayjson := adoclass.AdoDataSettoJson(result);
  result := adoclass.JSontoAdoDataSet(result, arrayjson);

end;

function LocalAdoEdite(diretorio, strselect: string): Boolean;
var
  AdoCommand: TAdoCommand;
begin
  result := true;
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  AdoCommand.CommandText := strselect;
  try
    try
      AdoCommand.Execute;
    except
      result := false;
      raise;
    end;
  finally
    AdoCommand.Destroy;
  end;

end;

        // CriaTabelas_Movimento




function AdoEditeArray(diretorio: String; strselect: TJSONArray)
  : TJSONArray;
var
  AdoCommand: TAdoCommand;
  I: INTEGER;
  strExecScript: string;
begin

  result := TJSONArray.Create;
  result.Add('0');

  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';';
  if (strselect.Get(0).Value <> '0') then
    begin // normall
      try
        try
          for I := 0 to strselect.Size - 1 do
            Begin
              AdoCommand.CommandText := strselect.Get(I).Value;
              AdoCommand.Execute;
            End;
        except
          // result.Value := '-1';
          result := TJSONArray.Create;
          result.Add('-1');

        end;
      finally
        AdoCommand.Destroy;
      end;
    end
  else
    begin // com execscript
  {    try
        try
          strExecScript := '';
          for I := 1 to strselect.Size - 1 do
            Begin
              if (strExecScript = '') then
                strExecScript := strExecScript + '[' + strselect.Get(I).Value + ']'
              else
                strExecScript := strExecScript + '+[' + strselect.Get(I).Value + ']';
              if I < strselect.Size - 2 then
                strExecScript := strExecScript + '+CHR(13)';
            end;
          strExecScript := 'execscript(' + strExecScript + ')';


        AdoCommand.CommandText := strExecScript;
        AdoCommand.Execute;
      except
        result := TJSONArray.Create;
        result.Add('-1');

      end;
    finally
      AdoCommand.Destroy;
    end;
   }
end;

end;







function LocalAdoEditeExclusive(diretorio, strselect: string): Boolean;
var
  AdoCommand: TAdoCommand;
begin
  result := true;
  AdoCommand := TAdoCommand.Create(nil);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    diretorio + ';'+'Exclusive=Yes;';
  AdoCommand.CommandText := strselect;
  try
    try
      AdoCommand.Execute;
    except
      result := false;
      raise;
    end;
  finally
    AdoCommand.Destroy;
  end;

end;




{
  function RetornaFiltroAdo(tfiltro:string;const adodataset:TAdoDataSet):_recordset;
  begin
  result := adodataset.Recordset.Clone(adLockReadOnly);
  result.Filter := tfiltro;
  end;
}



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
function SeSenao(ACondicao: Boolean; ATrue,
  AFalse: Variant): Variant;
begin
  Result := AFalse;
  if ACondicao then
    Result := ATrue;
end;
 function ConstruaAlteracaoSoCampos(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; IncluaCampos: TStrings): string;
var
  i, z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
  datadefault: TDate;
  ret: Boolean;
begin

if (dmadofinan.UD_APIMODO) then
 begin
     SHowMessage('IMPLEMENTAR funcoes_uti linha 1070');
     result := '';
     exit;
 end;



  datadefault := strtodate('30/12/1899');
  with otabela do
    begin

      result := 'UPDATE ' + tablename + ' SET ';
      with otabela do
        virgula := '';
      vlrcampoPesquisa := '';
      for i := 0 to Fields.Count - 1 do
        begin
          // o valor do campo a ser endereçado necessariamente tem que estar na str..(ID)
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin

              vlrcampoPesquisa := VarToStr(Fields[i].Value);;
              continue;
            end;

          ret := false;
          for z := 0 to IncluaCampos.Count - 1 do
            if trim(uppercase(IncluaCampos[z]))
              = trim((uppercase(Fields[i].FieldName))) then
              begin
                ret := true;
                break;
              end;
          if not ret then
            continue;

          tipo := Fields[i].DataType;

          dado := VarToStr(Fields[i].Value);

          case tipo of
            ftDate, ftDateTime:
              begin
                if (Fields[i].Value = null) then
                  datas := datadefault
                else
                  datas := VarToDateTime(Fields[i].Value);
                if (datas = datadefault) then
                  dado := 'CTOD('''')'
                else
                  dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                    datas) + ''')';
              end;
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,
              ftcurrency:

              if (Pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if dado = '' then
                dado := '0'
              else
                dado := dado;

            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);
            ftBoolean:
              if (dado = 'False') then
                dado := '0'
              else
                dado := '1'
          end;
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              vlrcampoPesquisa := dado;
              continue;
            end;
          // if (Fields[i].ReadOnly) then continue

          result := result + virgula;
          if (uppercase(Fields[i].FieldName) = 'DESCRI') then
            result := result + trim(tablename) + '.' + Fields[i].FieldName +
              ' = ' + dado
          else
            result := result + Fields[i].FieldName + ' = ' + dado;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;
function ConstruaDelete(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string): string;
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
begin
  with otabela do
    begin

      result := 'DELETE FROM ' + tablename;;
      with otabela do
        vlrcampoPesquisa := '';
      for i := 0 to Fields.Count - 1 do
        begin

          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              tipo := Fields[i].DataType;
              dado := VarToStr(Fields[i].Value);
              case tipo of
                ftDate, ftDateTime:
                  begin
                    datas := VarToDateTime(Fields[i].Value);
                    dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                      datas) + ''')';
                  end;
                ftstring, ftWideString, ftMemo:
                  dado := QuotedStr(dado);//'''' + dado + '''';
                ftBoolean:
                  if (dado = 'False') then
                    dado := '0'
                  else
                    dado := '1'
              end;
              vlrcampoPesquisa := dado;
              break;
            end;
          // if (Fields[i].ReadOnly) then continue
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;

end.
