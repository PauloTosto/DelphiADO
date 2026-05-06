unit API_ConstruaGrave;

interface
uses  ADODB, ADOINT,DB, adoparsept, DBXJSON, variants,System.JSON,Math,SysUtils,Classes;
                                                                       //funcoes_uti,
function APIConstruaInclusao(const otabela: TCustomADODataSet;
  tablename: string;ExcluaCampos: TStrings): string;

function APIConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string;ExcluaCampos: TStrings): string;

function APIConstruaAlteracaoSoCampos(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; IncluaCampos: TStrings): string;

function APIConstruaDeleteRegistro(otabela: TDataSet;
  tablename,campoPesquisa: string):string;




procedure APIInicializeTodosFields(otabela: TCustomADODataSet);
function SubstituaVirgula(tcampo: string): string;

implementation
uses u_dmadofinan;

function APIConstruaInclusao(const otabela: TCustomADODataSet; tablename: string;
  ExcluaCampos: TStrings): string;
var
  i, z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  ret: Boolean;
  funcao,nova:string;
begin


  if (tablename.ToUpper().Contains('.DBF')) then
  begin
    funcao := '.DBF';
    nova := '';
    tablename := tablename.ToUpper().Replace(funcao, nova);
  end;


  // dá valores iniciais a todos os campos não editados...
  APIInicializeTodosFields(otabela);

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
          if dmAdofinan.ApiDBF <> 1 then
          begin
            if (Fields[i].FieldName.ToUpper() = 'ID') then
                  continue;
          end;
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

          result := result+ virgula;
          if dmAdofinan.ApiDBF = 1 then
          begin
              if ((tablename.ToUpper() = 'SERVIC') or (tablename.ToUpper() = 'MODELO'))
              and  (Fields[i].FieldName = 'DESCRI')
               then
                  result := result + '`DESC`'
              else
                 result := result +Fields[i].FieldName;
          end
          else
          begin
             result := result + '['+Fields[i].FieldName+']';
          end;
          if (virgula = '') then
            virgula := ', ';

        end;
        //CAST(scope_identity() AS int)
        //OUTPUT INSERTED.ID
      if dmAdofinan.ApiDBF = 1 then
          result := result + ' )  VALUES ( '
      else
          result := result + ' )  OUTPUT INSERTED.ID VALUES ( ';
      virgula := '';
      for i := 0 to Fields.Count - 1 do
        begin
          if Fields[i].Calculated then
            continue;
          if Fields[i].Lookup then
            continue;
          if dmAdofinan.ApiDBF <> 1 then
          begin
             if (Fields[i].FieldName.ToUpper() = 'ID') then
                 continue;
          end;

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
            begin
              dado.Replace('''',''''''); // replace possível ' por '' (sintax TRANSACT)
              dado := QuotedStr(dado);
            end;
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
{ StrToDateDef(valor,datadefault) }

function APIConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string;ExcluaCampos: TStrings): string;
var
  i,z: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
  datadefault: TDate;
  ret : boolean;
  funcao,nova:string;
begin
  if (tablename.ToUpper().Contains('.DBF')) then
  begin
    funcao := '.DBF';
    nova := '';
    tablename := tablename.ToUpper().Replace(funcao, nova);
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
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,ftLargeInt,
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
          if (dmAdoFinan.ApiDBF <> 1) then
              result := result + '['+Fields[i].FieldName +']'+ ' = ' + dado
          else
          begin
              if ((tablename.ToUpper() = 'SERVIC') or (tablename.ToUpper() = 'MODELO'))
                       and  (Fields[i].FieldName = 'DESCRI')  then
                  result := result +'`DESC`' + ' = ' + dado
              else
                  result := result +Fields[i].FieldName+ ' = ' + dado;
          end;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;


function APIConstruaAlteracaoSoCampos(const otabela: TCustomADODataSet;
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
  funcao,nova:string;
begin
  if (tablename.ToUpper().Contains('.DBF')) then
  begin
    funcao := '.DBF';
    nova := '';
    tablename := tablename.ToUpper().Replace(funcao, nova);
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
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,  ftLargeInt,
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
          result := result + virgula;
          if (dmAdoFinan.ApiDBF <> 1) then
              result := result + '['+Fields[i].FieldName +']'+ ' = ' + dado
          else
          begin
              if ((tablename.ToUpper() = 'SERVIC') or (tablename.ToUpper() = 'MODELO'))
                       and  (Fields[i].FieldName = 'DESCRI')  then
                  result := result +'`DESC`' + ' = ' + dado
              else
                  result := result +Fields[i].FieldName+ ' = ' + dado;
          end;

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
  funcao,nova:string;
begin
 if (tablename.ToUpper().Contains('.DBF')) then
  begin
    funcao := '.DBF';
    nova := '';
    tablename := tablename.ToUpper().Replace(funcao, nova);
  end;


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
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;


function APIConstruaDeleteRegistro(otabela: TDataSet;
  tablename,campoPesquisa: string):string;
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
  datas: TDateTime;
  vlrcampoPesquisa: string;
  funcao,nova:string;
begin

if (tablename.ToUpper().Contains('.DBF')) then
  begin
    funcao := '.DBF';
    nova := '';
    tablename := tablename.ToUpper().Replace(funcao, nova);
  end;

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
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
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




procedure APIInicializeTodosFields(otabela: TCustomADODataSet);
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

{function APIConstruaInclusao(const otabela: TCustomADODataSet;
  tablename: string): string;
var
  i: integer;
  tipo: TFieldType;
  valor: variant;
  virgula: string;
  dado: string;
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
          if (uppercase(Fields[i].FieldName) = 'DSC') then
            result := result + '`ESC`'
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
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,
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
}

end.
