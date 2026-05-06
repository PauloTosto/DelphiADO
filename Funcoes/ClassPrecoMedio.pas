unit ClassPrecoMedio;

interface
uses
  Windows, Messages, SysUtils, Classes,
  Db, ADODB,funcoes_server;
type

 TPrecoMedio = class(TObject)
    tipocacau: integer;
    certificado: integer;
    PMEDIO: double;
    QUANT: double;
    VALOR: double;
  end;


TClassPrecoMedio = class(TObject)
    oListaPreco:TStrings;

    // ListaCargos: TStrings;
  private

  public
     TabPrecoCacau: TadoDataSet;

    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    function Execute: boolean;
    function CrieTabelaPreco: Boolean;
    function PreenchaPrecMedio(data1, data2: Tdate; tprod: string)
       : TStrings;



end;

implementation
uses u_dmadofinan;
{ TClassPrecoMedio }

constructor TClassPrecoMedio.Create(AOwner: TComponent);
begin
  inherited;


end;

destructor TClassPrecoMedio.Destroy;
begin

  inherited;
end;

function TClassPrecoMedio.Execute: boolean;
begin

end;


function TClassPrecoMedio.CrieTabelaPreco: Boolean;
begin
  result := false;
  with TabPrecoCacau do
  begin
    Name := 'PrecoCacau';

    Recordset := nil;
    Fields.Clear;
    with FieldDefs do
    begin
      Clear;
      Add('TIPOPROD', ftInteger, 0, false); // origem

      Add('CERTIF', ftInteger, 0, false);
      Add('DESC_TIPO', ftString, 25, false);
      Add('DESC_CERTIF', ftString, 25, false);
      Add('VLR', ftFloat, 0, false);
      Add('QUANT', ftFloat, 0, false);

      Add('PMEDIO', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      //ShowMessage('Erro ao Criar Tabela ' + Name);
      exit;
    end;
    // active := true;

  end;
  result := true;

end;
function TClassPrecoMedio.PreenchaPrecMedio(data1, data2: Tdate; tprod: string)
  : TStrings;
var
  // qrVendas: TadoDataSet;
  str: string;
  opreco, oPrecogeral: TPrecoMedio;
begin
  result := TStringList.Create;
  // qrVendas := TadoDataSet.Create(self);
  str := 'SELECT vendas.prod_tp , tipoprod.descricao, vendas.certif, SPACE(25) as CERTIFICACAO, '
    + 'sum(valor) as VALOR,' +
    '(sum(quant)) as QUANT, 0.0000 as PMEDIO from VENDAS,TIPOPROD ' + ' where '
    + '(vendas.prod_tp = tipoprod.cod) and (vendas.prod = tipoprod.PROD) and ' +
    '  (VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy', data1) +
    ''') ' + 'AND CTOD(''' + FormatDateTime('mm/dd/yyyy', data2) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' )' +
    ' GROUP BY vendas.prod_tp, tipoprod.descricao, vendas.certif,certificacao ';


  TabPrecoCacau := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    TabPrecoCacau);

  oPrecogeral := TPrecoMedio.Create;
  oPrecogeral.tipocacau := -1;
  oPrecogeral.certificado := -1;
  oPrecogeral.QUANT := 0;
  oPrecogeral.VALOR := 0;
  result.AddObject('Geral', oPrecogeral);
  with TabPrecoCacau do
  begin
    while not TabPrecoCacau.Eof do
    begin
      oPrecogeral.QUANT := oPrecogeral.QUANT + FieldbyName('QUANT').Value;
      oPrecogeral.VALOR := oPrecogeral.VALOR + FieldbyName('VALOR').Value;
      opreco := TPrecoMedio.Create;

      opreco.QUANT := FieldbyName('quant').Value;
      opreco.VALOR := FieldbyName('valor').Value;
      if opreco.QUANT <> 0 then
      begin
        opreco.PMEDIO := opreco.VALOR / opreco.QUANT;
        edit;
        if FieldbyName('certif').asInteger = 0 then
          FieldbyName('certificacao').asString := 'S/CERTIFICACAO'

        else if FieldbyName('certif').asInteger = 1 then
          FieldbyName('certificacao').asString := 'RAIN FORREST'

        else if FieldbyName('certif').asInteger = 2 then
          FieldbyName('certificacao').asString := 'UTZ'

        else if FieldbyName('certif').asInteger = 3 then
          FieldbyName('certificacao').asString := 'RAIN FORREST/UTZ'
        else if FieldbyName('certif').asInteger = 99 then
          FieldbyName('certificacao').asString := 'INDIFERENTE'

        else
          FieldbyName('certificacao').asString := FieldbyName('certif')
            .asString;

        FieldbyName('PMEDIO').asFloat := (opreco.PMEDIO * 15);
        Post;
      end;
      opreco.tipocacau := FieldbyName('prod_tp').asInteger;
      opreco.certificado := FieldbyName('certif').asInteger;

      result.AddObject(FieldbyName('DESCRICAO').asString, opreco);

      TabPrecoCacau.Next;
    end;
    if oPrecogeral.QUANT <> 0 then
      oPrecogeral.PMEDIO := oPrecogeral.VALOR / oPrecogeral.QUANT;
  end;

end;


end.
