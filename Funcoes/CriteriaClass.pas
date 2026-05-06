unit CriteriaClass;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, variants, funcoes_conversao;

const
  AND_OPERATOR = ' AND ';

const
  OR_OPERATOR = ' OR ';

type

  TExpression = class

  public
    function dump(): string; virtual; abstract;
  public
    function dumpAdoFilter(): string; virtual; abstract;

  end;

  TFilter = class(TExpression)
  private
    variable: string;
  private
    operador: string;
  private
    valor: variant;

  public
    constructor create(variable: string; operador: string; valor: variant);

  private
    function transform(valor: variant): string;

  public
    function dump(): string; override;
  public
    function dumpAdoFilter(): string; override;

  public
    function Rever_RefenciaArquivo(tabela_campo: string): string;

  end;

  TCriterio = class(TExpression)

  private
    expressions: array of TExpression;
  private
    operators: array of string;
  private
    properties: array of string;

  public
    constructor create();

  public
    procedure Add(expressao: TExpression; operador: string = AND_OPERATOR);

  public
    function dump(): string; override;

  public
    function dumpAdoFilter(): string; override;

  public
    function dump_strsql_manual(especifico: string): string;

  public
    procedure setProperty(value: string);
  public
    function getProperty(): string;

  public
    function Rever_Or(stringOr, stringand: string): string;
  public
    function Clone():TCriterio;


  end;

implementation

{ TFilter }

constructor TFilter.create(variable, operador: string; valor: variant);

begin

  self.variable := variable;
  self.operador := operador;
  if (UpperCase(copy(operador, 1, 6)) = 'STRSQL') then
  begin
    self.valor := valor;
  end
  else
  begin
    if not VarIsStr(valor) then
    begin
      self.valor := transform(valor);
    end
    else
      self.valor := valor;
  end;
end;

function TFilter.dump: string;
begin
  result := '';
  if (UpperCase(copy(operador, 1, 6)) = 'STRSQL') then
    result := ' ( ' + valor + ' ) '
  else
  begin
    result := ' (' + variable + ' ' + operador + ' ' + valor + ') ';
  end;
end;

function TFilter.dumpAdoFilter: string;
begin
  result := '';
  if (UpperCase(copy(operador, 1, 6)) = 'STRSQL') then
    result := ' ( ' + valor + ' ) '
  else
    result := ' (' + Rever_RefenciaArquivo(variable) + ' ' + operador + ' ' +
      valor + ') ';

end;

function TFilter.transform(valor: variant): string;
var
  data: TDAteTime;
begin
  try
    if VarIsEmpty(valor) then
    begin
      result := '''''';
      exit;
    end;
    if VarIsNull(valor) then
    begin
      result := 'null';
      exit;
    end;

    if VarIsStr(valor) then
    begin
      result := valor;
      result := '''' + result + '''';
      exit;
    end;
    if (VarIsNumeric(valor)) then
    begin
      result := TroqueVirgulaporPonto(floattostr(valor));

      exit;
    end;

    try
      data := VarToDateTime(valor);
      result := FormatDateTime('mm/dd/yyyy', data);
      result := ' CTOD('' ' + result + ''')';
    except
      result := '';
    end;
  except
    result := '';
  end;

end;

{ TCriterio }

procedure TCriterio.Add(expressao: TExpression; operador: string);
begin

  SetLength(expressions, Length(expressions) + 1);
  SetLength(operators, Length(operators) + 1);
  if (Length(expressions) = 1) then
  begin
    operators[0] := '';
    expressions[0] := expressao;
  end
  else
  begin
    operators[Length(operators) - 1] := operador;
    expressions[Length(expressions) - 1] := expressao;
  end;

end;

function TCriterio.Clone: TCriterio;
var
i : integer;
begin
result := TCriterio.create();
SetLength(result.expressions, Length(expressions) + 1);
SetLength(result.operators, Length(operators) + 1);
SetLength(result.properties, Length( properties) + 1);
for I := Low(expressions)   to High(expressions) do
    result.expressions[i] := expressions[i];
for I := Low(operators)   to High(operators) do
    result.operators[i] := operators[i];
for I := Low(properties)   to High(properties) do
    result.properties[i] := properties[i];
end;

constructor TCriterio.create();
begin
  // nada a fazer
end;

function TCriterio.dump: string;
var
  i: integer;
begin
  result := '';
  for i := LOw(expressions) to High(expressions) do
  begin

    if (expressions[i] is TCriterio) then
      result := result + operators[i] + ' ( ' + expressions[i].dump() + ' ) '
    else
    begin
      if (expressions[i] is TFilter) then
      begin
        if (UpperCase(copy(TFilter(expressions[i]).operador, 1, 6)) = 'STRSQL')
          and (TFilter(expressions[i]).variable <> '') then
          continue
        else
        begin
          if (result = '') then
            operators[i] := '';
          result := result + operators[i] + TFilter(expressions[i]).dump();
          continue;
        end;
      end;
      if (result = '') then
        operators[i] := '';
      result := result + operators[i] + expressions[i].dump();
    end;
  end;

end;

function TCriterio.dumpAdoFilter: string;
var
  i: integer;
  stringtipo: string;
begin
  result := '';
  for i := LOw(expressions) to High(expressions) do
  begin

    if (expressions[i] is TCriterio) then
    begin
      stringtipo := expressions[i].dumpAdoFilter();
      if (POs(' OR ', stringtipo) > 0) and (operators[i] = AND_OPERATOR) then
        result := Rever_Or(stringtipo, result)
      else
        result := result + operators[i] + expressions[i].dumpAdoFilter()
    end
    else
    begin
      if (expressions[i] is TFilter) then
      begin
        if (UpperCase(copy(TFilter(expressions[i]).operador, 1, 6)) = 'STRSQL')
          and (TFilter(expressions[i]).variable <> '') then
          continue
        else
        begin
          if (result = '') then
            operators[i] := '';
          stringtipo := TFilter(expressions[i]).dumpAdoFilter();
          if (POs(' OR ', stringtipo) > 0) and (operators[i] = AND_OPERATOR)
          then
            result := Rever_Or(stringtipo, result)
          else
            result := result + operators[i] + TFilter(expressions[i])
              .dumpAdoFilter();
          continue;
        end;
      end;
      if (result = '') then
        operators[i] := '';
      result := result + operators[i] + expressions[i].dumpAdoFilter();
    end;
  end;

end;

function TCriterio.dump_strsql_manual(especifico: string): string;
var
  i: integer;
  ofiltro: TFilter;
begin
  result := '';
  for i := LOw(expressions) to High(expressions) do
  begin

    if (expressions[i] is TFilter) then
    begin
      ofiltro := (expressions[i] as TFilter);
      if UpperCase(copy(ofiltro.operador, 1, 6)) <> 'STRSQL' then
        continue;
      if UpperCase(ofiltro.variable) <> UpperCase(especifico) then
        continue;
      result := ofiltro.valor;
      break;
    end;

  end;

end;

function TCriterio.getProperty: string;
var
  i: integer;
begin
  result := '';
  for i := LOw(properties) to High(properties) do
  begin
    result := result + properties[i] + '   ';

  end;

end;

procedure TCriterio.setProperty(value: string);
begin
  if (value = '') then
    exit;

  SetLength(properties, Length(properties) + 1);
  properties[Length(properties) - 1] := value;

end;

function TCriterio.Rever_Or(stringOr, stringand: string): string;
  function DecodifiqueExpresao(oString: string): TStrings;
  var
    ind: integer;
  begin
    result := TStringList.create;
    if trim(oString) = '' then
      exit;

    ind := POs(' OR ', oString);
    while (ind <> 0) do
    begin
      result.Add(copy(oString, 1, (ind)));
      delete(oString, 1, ind + 3);
      ind := POs(' OR ', oString);
    end;
    if oString <> '' then
      result.Add(oString);

  end;

var
  olistaor, olistaand: TStrings;
  i, j: integer;
  olistaresult: TStrings;
begin
  olistaresult := TStringList.create;
  result := '';
  olistaor := DecodifiqueExpresao(stringOr);
  olistaand := DecodifiqueExpresao(stringand);
  for i := 0 to olistaor.Count - 1 do
  begin
    for j := 0 to olistaand.Count - 1 do
      olistaresult.Add('( ' + olistaor[i] + AND_OPERATOR + olistaand[j] + ') ');
  end;
  for i := 0 to olistaresult.Count - 1 do
  begin
    result := result + olistaresult[i];
    if (i <> olistaresult.Count - 1) then
      result := result + OR_OPERATOR;
  end;

end;

function TFilter.Rever_RefenciaArquivo(tabela_campo: string): string;
  function DecodifiqueExpresao(oString: string): string;
  var
    ind: integer;
  begin
    result := '';
    if trim(oString) = '' then
      exit;

    ind := POs('.', oString);
    if (ind <> 0) then
    begin
      result := copy(oString, ind + 1);
    end
    else
      result := oString;
    // teste duplos parenteses...
    // for ind := Low to High do

  end;

begin
  result := DecodifiqueExpresao(tabela_campo);
end;

{ TCriterioPorTipo }
{
  procedure TCriterioPorTipo.AddSql(campopesquisa: string; sqlpronta:string);
  begin

  strsql.AddObject(campopesquisa,TObject(sqlpronta));
  end;

  constructor TCriterioPorTipo.create;
  begin
  strsql := TStringList.Create;
  end;

  function TCriterioPorTipo.dump: string;
  begin

  end;
}
end.
