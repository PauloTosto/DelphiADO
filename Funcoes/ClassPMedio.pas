unit ClassPMedio;

interface

uses
  Windows, Messages, SysUtils, Classes,
  Db, ADODB, funcoes_server;

type

  TPrecoMedio = class(TObject)
    tipocacau: integer;
    certificado: integer;
    PMEDIO: double;
    QUANT: double;
    VALOR: double;
  end;

  TClassPMedio = class(TObject)
    // ListaCargos: TStrings;
  private
    prod: string;
    FListaPreco: TStrings;
    FTabPrecoCacau: TadoDataSet;
    FTabPrecoporTipo: TadoDataSet;
    Fdata1, Fdata2: Tdate;

    // function CrieTabelaPreco: Boolean;
  public
    constructor Create();
    destructor Destroy; override;
    procedure PreenchaPrecMedio(odata1, odata2: Tdate; tprod: string;
      Force: boolean = false);

    property oListaPreco: TStrings read FListaPreco;
    property TabPrecoCacau: TadoDataSet read FTabPrecoCacau;
    property TabPrecoporTipo: TadoDataSet read FTabPrecoporTipo;
    property data1: Tdate read Fdata1;
    property data2: Tdate read Fdata2;
  end;

implementation

uses u_dmadofinan;
{ TClassPMedio }

constructor TClassPMedio.Create();
begin
  inherited;
  FTabPrecoCacau := TadoDataSet.Create(nil);
  FTabPrecoporTipo := TadoDataSet.Create(nil);
  with FTabPrecoporTipo do
  begin
    Name := 'PrecoTipo';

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
      Add('PMEDIOARR', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      // ShowMessage('Erro ao Criar Tabela ' + Name);
      exit;
    end;
  end;

end;

destructor TClassPMedio.Destroy;
begin
  FTabPrecoCacau.Destroy;
  FTabPrecoporTipo.Destroy;
  inherited;
end;

{ function TClassPMedio.CrieTabelaPreco: Boolean;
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

  end; }
procedure TClassPMedio.PreenchaPrecMedio(odata1, odata2: Tdate; tprod: string;
  Force: boolean);
var
  // qrVendas: TadoDataSet;
  str: string;
  opreco, oPrecogeral: TPrecoMedio;
begin
  if not Force then
  begin
    if ((Fdata1 = odata1) and (Fdata2 = odata2) and (prod = tprod)) then
      exit;
  end;

  Fdata1 := odata1;
  Fdata2 := odata2;
  prod := tprod;
  if (FListaPreco <> nil) then
  begin
    FListaPreco.Clear;
    FListaPreco.Free;
  end;
  FListaPreco := TStringList.Create;
  // Desconsidera o ano da SAFRA e PEGA o PERIODO INDICADO
  str := 'SELECT vendas.prod_tp , tipoprod.descricao, vendas.certif, SPACE(25) as CERTIFICACAO, '
    + 'sum((valor + ISNULL(compl.VALOR_COMPLEM,0))) as VALOR,' +
    '(sum(quant)) as QUANT, 0.0000 as PMEDIO, 0.0000 as PMEDIOKG from VENDAS '
    +' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and '
    +'compl.PROD = vendas.PROD and compl.CONT = vendas.CONT  ,TIPOPROD '
    + ' where ' +
    '(vendas.prod_tp = tipoprod.cod) and (vendas.prod = tipoprod.PROD) and ' +
    '  (VENDAS.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy', data1) +
    ''') ' + 'AND CTOD(''' + FormatDateTime('mm/dd/yyyy', data2) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' )' +
    'and (iif((vendas.data = ''2015-05-25'' and vendas.PROD_TP<>4),1,iif(vendas.PROD_TP<>4,1,0)) = 1) '+
    ' GROUP BY vendas.prod_tp, tipoprod.descricao, vendas.certif ';

  FTabPrecoCacau := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    FTabPrecoCacau);

  oPrecogeral := TPrecoMedio.Create;
  oPrecogeral.tipocacau := -1;
  oPrecogeral.certificado := -1;
  oPrecogeral.QUANT := 0;
  oPrecogeral.VALOR := 0;
  FListaPreco.AddObject('Geral', oPrecogeral);
  with FTabPrecoCacau do
  begin
    while not FTabPrecoCacau.Eof do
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
        FieldbyName('PMEDIOKG').asFloat := opreco.PMEDIO;
        FieldbyName('PMEDIO').asFloat := (opreco.PMEDIO * 15);
        Post;
      end;
      opreco.tipocacau := FieldbyName('prod_tp').asInteger;
      opreco.certificado := FieldbyName('certif').asInteger;

      FListaPreco.AddObject(FieldbyName('DESCRICAO').asString, opreco);

      FTabPrecoCacau.Next;
    end;
    if oPrecogeral.QUANT <> 0 then
      oPrecogeral.PMEDIO := oPrecogeral.VALOR / oPrecogeral.QUANT;

    {
      Add('TIPOPROD', ftInteger, 0, false); // origem
      Add('CERTIF', ftInteger, 0, false);
      Add('DESC_TIPO', ftString, 25, false);
      Add('DESC_CERTIF', ftString, 25, false);
      Add('VLR', ftFloat, 0, false);
      Add('QUANT', ftFloat, 0, false);
      Add('PMEDIO', ftFloat, 0, false);
    }

    FTabPrecoporTipo.Recordset := nil;
    FTabPrecoporTipo.CreateDataSet;
    FTabPrecoCacau.First;
    while not FTabPrecoCacau.Eof do
    begin
      FTabPrecoporTipo.Filter := '(TIPOPROD = ' + FieldbyName('prod_tp')
        .asString + ') and ' + '(CERTIF = ' + FieldbyName('certif')
        .asString + ')';
      FTabPrecoporTipo.Filtered := true;
      if (FTabPrecoporTipo.RecordCount = 0) then
      begin
        FTabPrecoporTipo.Insert;
        FTabPrecoporTipo.FieldbyName('TIPOPROD').asInteger :=
          FieldbyName('prod_tp').asInteger;
        FTabPrecoporTipo.FieldbyName('CERTIF').asInteger :=
          FieldbyName('certif').asInteger;
        FTabPrecoporTipo.FieldbyName('VLR').asFloat :=
          FieldbyName('valor').asFloat;
        FTabPrecoporTipo.FieldbyName('QUANT').asFloat :=
          FieldbyName('QUANT').asFloat;
        if (FTabPrecoporTipo.FieldbyName('QUANT').asFloat <> 0) then
        begin
          FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat :=
            FTabPrecoporTipo.FieldbyName('VLR').asFloat /
            FTabPrecoporTipo.FieldbyName('QUANT').asFloat;
           FTabPrecoporTipo.FieldbyName('PMEDIOARR').asFloat := (FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat * 15);
        end;
        FTabPrecoporTipo.Post;
      end
      else
      begin
        FTabPrecoporTipo.edit;
        FTabPrecoporTipo.FieldbyName('VLR').asFloat :=
          FTabPrecoporTipo.FieldbyName('VLR').asFloat +
          FieldbyName('valor').asFloat;
        FTabPrecoporTipo.FieldbyName('QUANT').asFloat :=
          FTabPrecoporTipo.FieldbyName('QUANT').asFloat +
          FieldbyName('QUANT').asFloat;
        if (FTabPrecoporTipo.FieldbyName('QUANT').asFloat <> 0) then
        begin
          FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat :=
            FTabPrecoporTipo.FieldbyName('VLR').asFloat /
            FTabPrecoporTipo.FieldbyName('QUANT').asFloat;
            FTabPrecoporTipo.FieldbyName('PMEDIOARR').asFloat := (FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat * 15);
        end;

        FTabPrecoporTipo.Post;
      end;
      FTabPrecoporTipo.Filter := '(TIPOPROD = ' + FieldbyName('prod_tp')
        .asString + ') and ' + '(CERTIF = -1)';
       FTabPrecoporTipo.Filtered := true;
      if (FTabPrecoporTipo.RecordCount = 0) then
      begin
        FTabPrecoporTipo.Insert;
        FTabPrecoporTipo.FieldbyName('TIPOPROD').asInteger :=
          FieldbyName('prod_tp').asInteger;
        FTabPrecoporTipo.FieldbyName('DESC_TIPO').asString :=
          FieldbyName('DESCRICAO').asString;
        FTabPrecoporTipo.FieldbyName('CERTIF').asInteger := -1;
        FTabPrecoporTipo.FieldbyName('VLR').asFloat :=
          FieldbyName('valor').asFloat;
        FTabPrecoporTipo.FieldbyName('QUANT').asFloat :=
          FieldbyName('QUANT').asFloat;
        if (FTabPrecoporTipo.FieldbyName('QUANT').asFloat <> 0) then
        begin
          FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat :=
            FTabPrecoporTipo.FieldbyName('VLR').asFloat /
            FTabPrecoporTipo.FieldbyName('QUANT').asFloat;
            FTabPrecoporTipo.FieldbyName('PMEDIOARR').asFloat := (FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat * 15);
        end;
        FTabPrecoporTipo.Post;
      end
      else
      begin
        FTabPrecoporTipo.edit;
        FTabPrecoporTipo.FieldbyName('VLR').asFloat :=
          FTabPrecoporTipo.FieldbyName('VLR').asFloat +
          FieldbyName('valor').asFloat;
        FTabPrecoporTipo.FieldbyName('QUANT').asFloat :=
          FTabPrecoporTipo.FieldbyName('QUANT').asFloat +
          FieldbyName('QUANT').asFloat;
        if (FTabPrecoporTipo.FieldbyName('QUANT').asFloat <> 0) then
        begin
          FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat :=
            FTabPrecoporTipo.FieldbyName('VLR').asFloat /
            FTabPrecoporTipo.FieldbyName('QUANT').asFloat;
            FTabPrecoporTipo.FieldbyName('PMEDIOARR').asFloat := (FTabPrecoporTipo.FieldbyName('PMEDIO').asFloat * 15);
        end;
        FTabPrecoporTipo.Post;
      end;
      FTabPrecoCacau.Next;
    end;
    FTabPrecoporTipo.Filtered := false;
  end;

end;

end.
