unit ClassAcessoSql;

interface

uses System.Json, MetodoExposto, System.SysUtils, AdoParsePt, ADODB, DB, stdctrls,
  ADOint, Dialogs,DBXJSon,
  Data.SqlExpr, variants, Classes;

type

  TAcessoSql = class(TObject)
    private
      FSqlConnection: TSqlConnection;
      Fdatabase: string;
      Fuser: string;
      Fpassword: string;
      FFieldID: string;
      FProvedor: String;
      FUD: string;
      Findex: string;
      FCamposExcluidos: TStrings;
      procedure SetProvedor(provedor: string);

      // Funcoes do funcoes_uti
      function ConstruaInclusao(const otabela: TCustomADODataSet;
        tablename: string): string; overload;
      function ConstruaInclusao(const otabela: TCustomADODataSet;
        tablename: string; ExcluaCampos: TStrings): string; overload;

      procedure InicializeTodosFields(otabela: TCustomADODataSet);
      function ConstruaDelete(const otabela: TCustomADODataSet;
        tablename, campopesquisa: string): string;

      function ConstruaAlteracao(const otabela: TCustomADODataSet;
        tablename, campopesquisa: string): string; overload;
      function ConstruaAlteracao(const otabela: TCustomADODataSet;
        tablename, campopesquisa: string; ExcluaCampos: TStrings)
        : string; overload;
      // estas funcoes gerais de construçoes de comandos sql estão originalmente na funcoes_uti.pas
      function SubstituaVirgula(tcampo: string): string;
      // fim das funcoes que estao no funcoes_uti

    public
      function DevolveQuery(sqlstring: string; adodataset: TAdoDataSet)
        : TAdoDataSet;
      // function GenericoAdoMySqlEdite(str):Boolean;
   //   function GraveRegistro(DataSet: TDataSet; nometabela: string): integer;overload;
//      function GraveRegistro(DataSet: TDataSet; nometabela: string; ExcluaCampos: TStrings): integer;overload;
      function GraveRegistro(DataSet: TDataSet; nometabela: string): integer;
      function DeleteRegistro(DataSet: TDataSet; nometabela: string): Boolean;
      function GenericoAdoEdite(str, database, user, password: string)
        : Boolean; overload;

      // Rotinas que estão no funcoes_server

      function GraveRegistroComID(DataSet: TDataSet;
        diretorio, nometabela: string; tid: integer): Boolean;

      // genericos pesquisa no server
      // function DevolveQuery(sqlstring: string;
      // adodataset: TAdoDataSet): TAdoDataSet;
      function GenericoPesquisaCampo(str, path: string): TJSonArray;
      function GenericoAdoEdite(str, path: string): Boolean; overload;
      // fim das funcoes_server

      constructor Create(); overload;
      constructor Create(oSqlConnection: TSqlConnection;
        odatabase, ouser, opassword: string); overload;
      constructor Create(oSqlConnection: TSqlConnection;
        ud, diretorio: string); overload;

      destructor Destroy; override;
    published
      property SqlConnection: TSqlConnection read FSqlConnection
        write FSqlConnection;
      property database: string read Fdatabase write Fdatabase;
      property user: string read Fuser write Fuser;
      property password: string read Fpassword write Fpassword;
      property FieldID: string read FFieldID write FFieldID;
      property provedor: string read FProvedor write SetProvedor;
      property ud: string read FUD write FUD;
      property CamposExcluidos: TStrings read FCamposExcluidos
        write FCamposExcluidos;
  end;

implementation

{ TAcessoSql }

constructor TAcessoSql.Create;
begin
  FFieldID := 'ID';
  FSqlConnection := nil;
  Fdatabase := '';
  Fuser := '';
  Fpassword := '';
  FProvedor := 'MYSQL';
  FUD := '';
  Findex := '';
end;

constructor TAcessoSql.Create(oSqlConnection: TSqlConnection;
  odatabase, ouser, opassword: string);
begin
  FFieldID := 'ID';
  FSqlConnection := oSqlConnection;
  Fdatabase := odatabase;
  Fuser := ouser;
  Fpassword := opassword;
  FProvedor := 'MYSQL';
  FUD := '';
  Findex := '';
end;

constructor TAcessoSql.Create(oSqlConnection: TSqlConnection;
  ud, diretorio: string);
begin
  FFieldID := 'ID';
  FSqlConnection := oSqlConnection;
  Fdatabase := diretorio;
  FUD := ud;
  Fpassword := '';
  Fuser := '';
  FProvedor := 'FOXPRO';
  Findex := '';

end;

destructor TAcessoSql.Destroy;
begin

  inherited;
end;

function TAcessoSql.DevolveQuery(sqlstring: string; adodataset: TAdoDataSet)
  : TAdoDataSet;
var
  ClassTeste: TServerMethods1Client;
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJSonArray;
begin
  try
    result := adodataset;
    if (FSqlConnection = nil) then
      begin
        ShowMessage('Falta definir SqlConnection');
        exit;
      end;
    if (FProvedor = 'MYSQL') and ((Fuser = '') or (Fdatabase = '') or
      (Fpassword = '')) then
      begin
        ShowMessage('Falta definir User/fdatabase/fpassword');
        exit;
      end;
    if (FProvedor = 'FOXPRO') and ((Fdatabase = '') or (FUD = '')) then
      begin
        ShowMessage('Falta definir Diretorio');
        exit;
      end;

    if (not FSqlConnection.Connected) then
      FSqlConnection.Connected := true;
    ClassTeste := TServerMethods1Client.Create(FSqlConnection.DBXConnection);
    jsonclass := ClassAdoParse.Create;
    if (FProvedor = 'FOXPRO') then
      arrayjson := ClassTeste.AdoQuery(ud + '\' + database, database, Findex)
    else
      arrayjson := ClassTeste.AdoMySqlQuery(database, user, password,
        sqlstring);
    if adodataset.Active then
      adodataset.Active := false;
    result := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);
  except
    ShowMessage('Pesquisa Invalida:' + sqlstring);
    raise;
  end;

end;

function TAcessoSql.DeleteRegistro(DataSet: TDataSet;
  nometabela: string): Boolean;
var
  str: string;
begin
  if (FSqlConnection = nil) then
    begin
      ShowMessage('Falta definir SqlConnection');
      exit;
    end;

  if (FProvedor = 'MYSQL') and ((Fuser = '') or (Fdatabase = '') or
    (Fpassword = '')) then
    begin
      ShowMessage('Falta definir User/fdatabase/fpassword');
      exit;
    end;
  if (FProvedor = 'FOXPRO') and ((Fdatabase = '') or (FUD = '')) then
    begin
      ShowMessage('Falta definir Diretorio');
      exit;
    end;

  str := ConstruaDelete((DataSet as TCustomADODataSet), nometabela, FFieldID);
  if str <> '' then
    begin
      if (FProvedor = 'FOXPRO') then
        begin
          if not GenericoAdoEdite(str, ud + database) then
            ShowMessage('Problemas na Exclusao da tabela:' + nometabela);
        end
      else if (FProvedor = 'MYSQL') then
        begin
          if not GenericoAdoEdite(str, database, user, password) then
            ShowMessage('Problemas na Exclusao da tabela:' + nometabela);
        end;
    end;

end;

function TAcessoSql.GraveRegistro(DataSet: TDataSet;
  nometabela: string): integer;
var
  str: string;
  tid: integer;
  arrayjson: TJSonArray;
  adoPesquisa: TAdoDataSet;
begin
  result := -1;
  if (FSqlConnection = nil) then
    begin
      ShowMessage('Falta definir SqlConnection');
      exit;
    end;

  if (FProvedor = 'MYSQL') and ((Fuser = '') or (Fdatabase = '') or
    (Fpassword = '')) then
    begin
      ShowMessage('Falta definir User/fdatabase/fpassword');
      exit;
    end;
  if (FProvedor = 'FOXPRO') and ((Fdatabase = '') or (FUD = '')) then
    begin
      ShowMessage('Falta definir Diretorio');
      exit;
    end;

  if FProvedor = 'FOXPRO' then
    begin
      // FoxPro
      if DataSet.State in [dsInsert] then
        begin
          try
            tid := 1;
            str := 'Select MAX(' + FFieldID + ') from ' + nometabela;
            arrayjson := GenericoPesquisaCampo(str, FUD + database);
            if (arrayjson.Size > 0) then
              begin
                tid := strtoint(arrayjson.Get(0).Value) + 1;
              end;
            if tid <> 0 then
              with DataSet do
                FieldByName(FFieldID).asInteger := tid;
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
              if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
                str := ConstruaInclusao((DataSet as TCustomADODataSet),
                  nometabela, FCamposExcluidos)
              else
                str := ConstruaInclusao((DataSet as TCustomADODataSet),
                  nometabela);
            end
          else if DataSet.State in [dsEdit] then
            begin
              if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
                str := ConstruaAlteracao((DataSet as TCustomADODataSet),
                  nometabela, FFieldID, FCamposExcluidos)
              else
                str := ConstruaAlteracao((DataSet as TCustomADODataSet),
                  nometabela, FFieldID);
            end;
          GenericoAdoEdite(str, FUD + database);
        end;

    end
  else
    begin
      /// MySql
      if (DataSet is TCustomADODataSet) then
        begin
          str := '';
          if DataSet.State in [dsInsert] then
            begin
              if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
                str := ConstruaInclusao((DataSet as TCustomADODataSet),
                  nometabela, FCamposExcluidos)
              else

                str := ConstruaInclusao((DataSet as TCustomADODataSet),
                  nometabela);
              if (GenericoAdoEdite(str, database, user, password) = true) then
                begin
                  adoPesquisa := TAdoDataSet.Create(nil);
                  str := 'Select MAX(' + FFieldID + ') as Maxid from ' +
                    nometabela;
                  adoPesquisa := DevolveQuery(str, adoPesquisa);
                  if adoPesquisa.RecordCount > 0 then
                    begin
                      result := adoPesquisa.FieldByName('MAXID').asInteger;
                      DataSet.FieldByName(FFieldID).asInteger := result;
                    end;
                end;

            end
          else if DataSet.State in [dsEdit] then
            begin
              if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
                str := ConstruaAlteracao((DataSet as TCustomADODataSet),
                  nometabela, FFieldID, FCamposExcluidos)
              else
                str := ConstruaAlteracao((DataSet as TCustomADODataSet),
                  nometabela, FFieldID);
              if (GenericoAdoEdite(str, database, user, password) = true) then
                begin
                  result := DataSet.FieldByName(FFieldID).asInteger;
                end;

            end;
        end;
    end;

end;

procedure TAcessoSql.SetProvedor(provedor: string);
begin
  if uppercase(provedor) = 'MySQL' then
    FProvedor := 'MYSQL'
  else if uppercase(provedor) = 'FOXPRO' then
    FProvedor := 'FOXPRO'
  else
    FProvedor := '';
end;

function TAcessoSql.GenericoAdoEdite(str, database, user,
  password: string): Boolean;
var
  serverclass: TServerMethods1Client;
begin
  result := false;
  if (FSqlConnection = nil) then
    begin
      ShowMessage('Falta definir SqlConnection');
      exit;
    end;

  if (FProvedor = 'MYSQL') and ((Fuser = '') or (Fdatabase = '') or
    (Fpassword = '')) then
    begin
      ShowMessage('Falta definir User/fdatabase/fpassword');
      exit;
    end;
  if (FProvedor = 'FOXPRO') and ((Fdatabase = '')) then
    begin
      ShowMessage('Falta definir Diretorio');
      exit;
    end;

  result := true;
  try
    if (FSqlConnection.Connected) then
      FSqlConnection.Connected := true;
    serverclass := TServerMethods1Client.Create(FSqlConnection.DBXConnection);
    serverclass.AdoMySqlEdite(database, user, password, str);

  except
    result := false;
    raise;
  end;

end;

function TAcessoSql.ConstruaInclusao(const otabela: TCustomADODataSet;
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
          //if (uppercase(Fields[i].FieldName) = 'DESCRI') then
           // result := result + ''
          //else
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
                // str_to_date('07/12/2004', '%m/%d/%Y')
                if FProvedor = 'FOXPRO' then
                  begin

                    if (dado = '00:00:00') then
                      dado := 'CTOD('''')'
                    else
                      begin
                        dado := copy(dado, 1, 10);
                        dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                          strtodate(dado)) + ''')';
                      end;
                  end
                else if FProvedor = 'MYSQL' then
                  begin
                    if (dado = '00:00:00') then
                      dado := 'STR_TO_DATE(''00/00/0000'', ''%m/%d/%Y'')'
                    else
                      begin
                        dado := copy(dado, 1, 10);
                        dado := 'STR_TO_DATE(''' + FormatDateTime('mm/dd/yyyy',
                          strtodate(dado)) + ''',''%m/%d/%Y'')';
                      end;

                  end;
              end;
            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);//'''' + dado + '''';

            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,ftLargeInt,
              ftcurrency:
              if (pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if (trim(dado) = '') then
                dado := '0'
              else
                dado := dado;
            ftBoolean:
              if (dado = 'False') then
                dado := '.F.'
              else
                dado := '.T.'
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

function TAcessoSql.ConstruaInclusao(const otabela: TCustomADODataSet;
  tablename: string; ExcluaCampos: TStrings): string;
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
         // if (uppercase(Fields[i].FieldName) = 'DESC') then
           // result := result + '`DESC`'
         // else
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
                if FProvedor = 'FOXPRO' then
                  begin

                    if (dado = '00:00:00') then
                      dado := 'CTOD('''')'
                    else
                      begin
                        dado := copy(dado, 1, 10);
                        dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                          strtodate(dado)) + ''')';
                      end;
                  end
                else if FProvedor = 'MYSQL' then
                  begin
                    if (dado = '00:00:00') then
                      dado := 'STR_TO_DATE(''00/00/0000'', ''%m/%d/%Y'')'
                    else
                      begin
                        dado := copy(dado, 1, 10);
                        dado := 'STR_TO_DATE(''' + FormatDateTime('mm/dd/yyyy',
                          strtodate(dado)) + ''',''%m/%d/%Y'')';
                      end;

                  end;

              end;
            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);//'''' + dado + '''';

            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,  ftLargeInt,
              ftcurrency:
              if (pos(',', dado) <> 0) then
                begin
                  dado := SubstituaVirgula(dado);
                end
              else if (trim(dado) = '') then
                dado := '0'
              else
                dado := dado;
            ftBoolean:
              if (dado = 'False') then
                dado := '.F.'
              else
                dado := '.T.'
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

procedure TAcessoSql.InicializeTodosFields(otabela: TCustomADODataSet);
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

function TAcessoSql.ConstruaAlteracao(const otabela: TCustomADODataSet;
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

begin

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

                if FProvedor = 'FOXPRO' then
                  begin
                    if (datas = datadefault) then
                      dado := 'CTOD('''')'
                    else
                      dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                        datas) + ''')';

                  end
                else if FProvedor = 'MYSQL' then
                  begin
                    if (datas = datadefault) then
                      dado := 'STR_TO_DATE(''00/00/0000'', ''%m/%d/%Y'')'
                    else
                      begin
                        dado := 'STR_TO_DATE(''' + FormatDateTime('mm/dd/yyyy',
                          datas) + ''',''%m/%d/%Y'')';
                      end;

                  end;

              end;

            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,
              ftcurrency:
              begin
                if (dado = '') then
                  dado := '0';
                if (pos(',', dado) <> 0) then
                  begin
                    dado := SubstituaVirgula(dado);
                  end
                else
                  dado := dado;
              end;
            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);//'''' + dado + '''';
            ftBoolean:
              if (dado = 'False') then
                dado := '.F.'
              else
                dado := '.T.'
          end;
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              vlrcampoPesquisa := dado;
              continue;
            end;
          // if (Fields[i].ReadOnly) then continue

          result := result + virgula;
        //  if (uppercase(Fields[i].FieldName) = 'DESC') then
          //  result := result + trim(tablename) + '.' + Fields[i].FieldName +
            //  ' = ' + dado
         // else
            result := result + Fields[i].FieldName + ' = ' + dado;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;

function TAcessoSql.ConstruaAlteracao(const otabela: TCustomADODataSet;
  tablename, campopesquisa: string; ExcluaCampos: TStrings): string;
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

                if FProvedor = 'FOXPRO' then
                  begin
                    if (datas = datadefault) then
                      dado := 'CTOD('''')'
                    else
                      dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                        datas) + ''')';

                  end
                else if FProvedor = 'MYSQL' then
                  begin
                    if (datas = datadefault) then
                      dado := 'STR_TO_DATE(''00/00/0000'', ''%m/%d/%Y'')'
                    else
                      begin
                        dado := 'STR_TO_DATE(''' + FormatDateTime('mm/dd/yyyy',
                          datas) + ''',''%m/%d/%Y'')';
                      end;

                  end;

                { if (Fields[i].Value = null) then
                  datas := datadefault
                  else
                  datas := VarToDateTime(Fields[i].Value);
                  if (datas = datadefault) then
                  dado := 'CTOD('''')'
                  else
                  dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                  datas) + ''')'; }
              end;
            ftBCD, ftFloat, ftFMTBCD, ftInteger, ftautoinc, ftsingle,
              ftcurrency:
              begin
                if (dado = '') then
                  dado := '0';
                if (pos(',', dado) <> 0) then
                  begin
                    dado := SubstituaVirgula(dado);
                  end
                else
                  dado := dado;
              end;

            ftstring, ftWideString, ftMemo:
              dado := QuotedStr(dado);//'''' + dado + '''';
            ftBoolean:
              if (dado = 'False') then
                dado := '.F.'
              else
                dado := '.T.'
          end;
          if (uppercase(Fields[i].FieldName) = uppercase(campopesquisa)) then
            begin
              vlrcampoPesquisa := dado;
              continue;
            end;
          // if (Fields[i].ReadOnly) then continue

          result := result + virgula;
          //if (uppercase(Fields[i].FieldName) = 'DESC') then
          //  result := result + trim(tablename) + '.' + Fields[i].FieldName +
          //    ' = ' + dado
         // else
            result := result + Fields[i].FieldName + ' = ' + dado;
          if (virgula = '') then
            virgula := ', ';
        end;
      result := result + ' WHERE ( ' + campopesquisa + ' = ' +
        vlrcampoPesquisa + ' )';
    end;

end;

function TAcessoSql.ConstruaDelete(const otabela: TCustomADODataSet;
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
                    if FProvedor = 'FOXPRO' then
                      begin
                        dado := 'CTOD(''' + FormatDateTime('mm/dd/yyyy',
                          datas) + ''')';
                      end
                    else if FProvedor = 'MYSQL' then
                      begin
                        dado := 'STR_TO_DATE(''' + FormatDateTime('mm/dd/yyyy',
                          datas) + ''',''%m/%d/%Y'')';
                      end;
                  end;
                ftstring, ftWideString, ftMemo:
                  dado := QuotedStr(dado);//'''' + dado + '''';
                ftBoolean:
                  if (dado = 'False') then
                    dado := '.F.'
                  else
                    dado := '.T.'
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

function TAcessoSql.SubstituaVirgula(tcampo: string): string;
var
  i: integer;
begin
  result := '';
  i := 1;
  while (i <= length(tcampo)) do
    begin
      if (copy(tcampo, i, 1) = ',') then
        result := result + '.'
      else
        result := result + copy(tcampo, i, 1);
      INC(i, 1);
    end;

end;

// funcoes que estão no funcoes_server
function TAcessoSql.GraveRegistroComID(DataSet: TDataSet;
  diretorio, nometabela: string; tid: integer): Boolean;
var
  str: string;
  arrayjson: TJSonArray;
begin
  result := false;
  if DataSet.State in [dsInsert] then
    begin
      try
        if tid <> 0 then
          with DataSet do
            FieldByName(FFieldID).asInteger := tid;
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
          if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
            str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela,
              FCamposExcluidos)
          else
            str := ConstruaInclusao((DataSet as TCustomADODataSet), nometabela);
        end
      else if DataSet.State in [dsEdit] then
        begin
          if (FCamposExcluidos <> nil) and (FCamposExcluidos.Count > 0) then
            str := ConstruaAlteracao((DataSet as TCustomADODataSet), nometabela,
              FFieldID, FCamposExcluidos)
          else
            str := ConstruaAlteracao((DataSet as TCustomADODataSet), nometabela,
              FFieldID);
        end;
      GenericoAdoEdite(str, FUD + database);
    end;

end;
{ function AcessoSql.DevolveQuery(sqlstring:string;adodataset:TAdoDataSet):TAdoDataSet;
  var
  ClassTeste : TServerMethods1Client;
  jsonclass : ClassAdoParse;//.Create;
  arrayjson : TJSonArray;
  begin
  try
  if (not SqlConnection.Connected) then
  SqlConnection.Connected := true;
  ClassTeste := TServerMethods1Client.Create(SqlConnection.DBXConnection);
  jsonclass := ClassAdoParse.Create;
  arrayjson := ClassTeste.AdoQuery(UD+database,sqlstring,findex);
  if adodataset.Active then
  adodataset.Active := false;
  result := jsonclass.JSontoAdoDataSet(adodataset,arrayjson);
  except
  ShowMessage('Pesquisa Invalida:'+sqlstring);
  raise;
  end;
  end;

}

function TAcessoSql.GenericoPesquisaCampo(str, path: string): TJSonArray;
var
  ClassTeste: TServerMethods1Client;
begin
  try
    if (not SqlConnection.Connected) then
      SqlConnection.Connected := true;
    ClassTeste := TServerMethods1Client.Create(SqlConnection.DBXConnection);
    result := ClassTeste.PesquisaNomes(path, str, '');
  except
    raise;
  end;

end;

function TAcessoSql.GenericoAdoEdite(str, path: string): Boolean;
var
  serverclass: TServerMethods1Client;
begin
  result := true;
  try
    if (not SqlConnection.Connected) then
      SqlConnection.Connected := true;
    serverclass := TServerMethods1Client.Create(SqlConnection.DBXConnection);
    serverclass.AdoEdite(path, str);

  except
    result := false;
    raise;
  end;

end;

end.
