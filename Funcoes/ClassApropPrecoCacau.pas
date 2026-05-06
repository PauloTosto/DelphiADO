unit ClassApropPrecoCacau;

interface

uses
  Windows, Messages, SysUtils, Classes,
  Db, ADODB, funcoes_server, ClassPMedio;

type

  TCacauTipo = class(TObject)
    Bulk_lkQUANT: double;
    Bulk_lkVALOR: double;
    Bulk_NolkQUANT: double;
    Bulk_noLkVALOR: double;
    Fino_lkQUANT: double;
    Fino_lkVALOR: double;
    Fino_NolkQUANT: double;
    Fino_noLkVALOR: double;
    Dalton_lkQUANT: double;
    Dalton_lkVALOR: double;
    Dalton_NolkQUANT: double;
    Dalton_noLkVALOR: double;
    Po_noLkQuant: double;
    constructor create;
  end;

  TApropPrecoCacau = class

  private
    oClassPrecos: TClassPMedio;
    Data1Fin, Data2Fin: TdateTime;
    QrBulk, qrFino, qrDalton: TAdoDataSet;
    QrBulk_No, QrDalton_No, QrFino_No: TAdoDataSet;
    QrPo: TAdoDataSet;
  public
    constructor create();
    destructor Destroy; override;
    procedure Execute(data1, data2: TDate; ClassPrecos: TClassPMedio);

    function PegueLnkGleba(tset, tgleba: string): TCacauTipo;

    function PegueLnkSetor(tset: string): TCacauTipo;

    property Bulk: TAdoDataSet read QrBulk;
    property Fino: TAdoDataSet read qrFino;
    property Dalton: TAdoDataSet read qrDalton;
    property Po: TAdoDataSet read QrPo;

    property Bulk_NO: TAdoDataSet read QrBulk_No;
    property Fino_NO: TAdoDataSet read QrFino_No;
    property Dalton_NO: TAdoDataSet read QrDalton_No;

  private
    function Ponha_Preco(tipo: integer; oQuery: TAdoDataSet): boolean;
    function Inserte_QuantFalta(var Padrao, Diferenca: TAdoDataSet;
      tipo: integer): boolean;
    Function GerePesquisaString_LoteFalta(tipo: integer): string;
    Function GerePesquisaString(tipo: integer): string;
    function Sql_Quant_Cacau_Tipo(tipo: integer; Alias: string): string;
  end;

implementation

uses U_dmAdoFinan;
{ TApropPrecoCacau }

constructor TApropPrecoCacau.create;
begin

end;

destructor TApropPrecoCacau.Destroy;
begin

  inherited;
end;

procedure TApropPrecoCacau.Execute(data1, data2: TDate;
  ClassPrecos: TClassPMedio);
var
  str: string;

  id_lote, id_venda: integer;
  // Preco, totlote: double;
  filtro: string;
  bMark: TBytes;
  filtrado: boolean;

begin
  Data1Fin := data1;

  Data2Fin := data2;
  oClassPrecos := ClassPrecos;
  str := GerePesquisaString_LoteFalta(1);

  QrFino_No := TAdoDataSet.create(nil);
  QrFino_No := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', QrFino_No);

  str := GerePesquisaString_LoteFalta(11);
  QrDalton_No := TAdoDataSet.create(nil);
  QrDalton_No := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', QrDalton_No);

  str := GerePesquisaString_LoteFalta(0);
  QrBulk_No := TAdoDataSet.create(nil);
  QrBulk_No := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', QrBulk_No);



  // LOTES QUE FICARAM LINKADOS A ALGUM CONTRATO DE VENDA através do (LOT_VENDA)
  // O CAMPO DIF_LOTE INDICA SE O LOTE FICOU TOTALMENTE DENTRO DO CONTRATO DE VENDA
  // OU QUANTOS KILOS DO LOTE FICOU SEM SER LIGADO

  // fino
  str := GerePesquisaString(1);
  qrFino := TAdoDataSet.create(nil);
  qrFino := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', qrFino);
  // bulk
  str := GerePesquisaString(0);
  QrBulk := TAdoDataSet.create(nil);
  QrBulk := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', QrBulk);
  //
  str := GerePesquisaString(11);
  qrDalton := TAdoDataSet.create(nil);
  qrDalton := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', qrDalton);

  // insere os quilos da tabela produto cujos lote não foi inteiramente linkado a um contrato de venda
  // às tabelas dos lotes que não ficarm linkados
  Inserte_QuantFalta(qrFino, QrFino_No, 1);
  Inserte_QuantFalta(QrBulk, QrBulk_No, 0);
  Inserte_QuantFalta(qrDalton, QrDalton_No, 11);

  QrPo := TAdoDataSet.create(nil);
  str := 'SELECT produto.Setor, produto.qua,produto.datap,QUADRAS.GLEBA, ' +
    ' SUM(iif((tipoprod = 0),PO,0)) as PO_BULK, ' +
    ' SUM(iif((tipoprod = 1) or (tipoprod = 11), po ,0 )) as po, ' +
    ' SUM( po ) as QuantVirtual ' + ' FROM  produto,QUADRAS WHERE ' +
    ' (produto.DATAP >= CTOD(''' + Formatdatetime('mm/dd/yyyy', Data1Fin) +
    ''') ) ' + ' AND (produto.DATAP <= CTOD(''' + Formatdatetime('mm/dd/yyyy',
    Data2Fin) + ''') ) ' + ' and (produto.PROD = ''' + '  1' + ''') and ' +
    ' (PRODUTO.QUA = Quadras.QUA) AND alltrim(DTOS(QUADRAS.FIM)) = ''''  ' +

    ' GROUP BY ' + ' produto.Setor, produto.qua,produto.datap,Quadras.GLEBA ';
  QrPo := DevolveQuery(str, dmAdoFinan.PATH_TRABALHO, '', QrPo);

  oClassPrecos.TabPrecoporTipo.DisableControls;
  filtro := oClassPrecos.TabPrecoporTipo.Filter;
  filtrado := oClassPrecos.TabPrecoporTipo.Filtered;
  bMark := oClassPrecos.TabPrecoporTipo.GetBookmark;

  Ponha_Preco(1, QrFino_No);
  Ponha_Preco(11, QrDalton_No);
  Ponha_Preco(0, QrBulk_No);

  oClassPrecos.TabPrecoporTipo.Filter := filtro;
  oClassPrecos.TabPrecoporTipo.Filtered := filtrado;
  oClassPrecos.TabPrecoporTipo.GotoBookmark(bMark);
  oClassPrecos.TabPrecoporTipo.EnableControls;

end;

function TApropPrecoCacau.GerePesquisaString(tipo: integer): string;
var
  bulkstr, finostr, Prod2finostr: string;
  lotebulkstr, lotefinostr: string;
  Daltonstr, Prod2daltonstr, Prod2bulkstr: string;
  loteDaltonstr, Padrao: string;
  str: string;
  padraostr, lotepadrao: string; // Prod2padraoStr,
begin

  lotebulkstr :=
    '(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0)+'
    + ' iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0)+'
    + ' iif((tipoprod = 1)or(tipoprod=11),MOFO,0) - iif(tipoprod = 0,PO,0)) ';
  lotefinostr := ' iif((tipoprod = 1), (bom-mofo) ,0 ) ';

  loteDaltonstr := ' iif((tipoprod = 11), (bom-mofo) ,0 ) ';

  if (tipo = 0) then
  begin
    Padrao := 'bulk_KG';
    padraostr := Sql_Quant_Cacau_Tipo(0, 'Produto');
    // Prod2padraoStr := Sql_Quant_Cacau_Tipo(0, 'Produto2');
    lotepadrao := lotebulkstr;
  end
  else if (tipo = 1) then
  begin
    Padrao := 'fino';
    padraostr := Sql_Quant_Cacau_Tipo(1, 'Produto');
    // Prod2padraoStr := Sql_Quant_Cacau_Tipo(1, 'Produto2');
    lotepadrao := lotefinostr;
  end
  else if (tipo = 11) then
  begin
    Padrao := 'Dalton';
    padraostr := Sql_Quant_Cacau_Tipo(11, 'Produto');
    // Prod2padraoStr := Sql_Quant_Cacau_Tipo(11, 'Produto2');
    lotepadrao := loteDaltonstr;
  end
  else
  begin
    result := '';
    exit;
  end;

  str := 'SELECT  ' + ' produto.setor,  produto.qua,Quadras.Gleba,'
  // 'lot_venda.id_lote , lot_venda.id_venda,lot_venda.dta_venda, '
    + 'lot_venda.apronte,'
  // quant_venda
    + 'lot_venda.' + Padrao + ' as quantVenda,'
  // dif_lote
    + ' (SELECT SUM(lot_venda2.' + Padrao + ') from lot_venda lot_venda2 where '
    + 'lot_venda2.id_lote = lot_venda.id_lote ) -' + ' (SELECT  SUM(' +
    lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote ) as dif_lote,' +

    ' (SELECT  SUM(' + lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote )' + ' as QuantLote, ' +
  // setor e quadra

  // Quant desta Quadra
    padraostr + ' as quantQuadra,' +

    ' ROUND ( ( (' + padraostr + ') * ' + '(lot_venda.' + Padrao + ' / ' +
    ' (SELECT  SUM(' + lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote )' +
    ' ) ),4 ) as quantvirtual,'

    + ' ( ROUND(   ' + ' ( (' + padraostr + ') / ' + ' (SELECT  SUM(' +
    lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote ) ) * '

    + '((SELECT SUM(lot_venda2.' + Padrao + ') from lot_venda lot_venda2 where '
    + 'lot_venda2.id_lote = lot_venda.id_lote ) -' + ' (SELECT  SUM(' +
    lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote ) )  ' // as dif_lote,' +
    + ' * (lot_venda.' + Padrao + '/(SELECT SUM(lot_venda2.' + Padrao +
    ') from lot_venda lot_venda2 where ' +
    'lot_venda2.id_lote = lot_venda.id_lote ))' + ',4 ) * -1) as quantfalta, '

  // preco
    + ' (select vendas.preco from vendas where vendas.vendas_id = lot_venda.id_venda) as PMedio ,'

  // Valorvirtual
    + ' ROUND(ROUND ( ( (' + padraostr + ') * (lot_venda.' + Padrao +
    ' / (SELECT  SUM(' + lotepadrao + ') ' +
    ' from lote where lote.id_lote = lot_venda.id_lote  )    ) ) ,2 ) ' +
    ' * (select vendas.preco from vendas where vendas.vendas_id = lot_venda.id_venda),2) '
    + ' as Valorvirtual, '

    + trim(inttostr(tipo)) + ' as tipoCacau,' +
    ' 0.0000 as sobra,   0.0000 as quantefetivo ,  0.0000 as valor,'
    + ' produto.safra, produto.lote ' + ' FROM  produto, lot_venda,QUADRAS ' +
    ' WHERE produto.prod = ''  1'' and ' +
    'produto.safra = lot_venda.safra AND produto.setor = lot_venda.setor AND' +
    ' produto.prod = lot_venda.prod AND produto.lote = lot_venda.lote  and' +
    ' (PRODUTO.QUA = Quadras.QUA) AND alltrim(DTOS(QUADRAS.FIM)) = ''''  and ' +

    ' lot_venda.tipokg = ' + trim(inttostr(tipo)) + ' AND' +
    ' (PRODUTO.DATAP BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', Data1Fin)
    + ''')  ' + ' and  CTOD(''' + Formatdatetime('mm/dd/yyyy', Data2Fin) +
    ''')) ' + 'order by lot_venda.id_lote,lot_venda.id_venda,produto.setor,produto.qua';

  result := str;

end;

function TApropPrecoCacau.GerePesquisaString_LoteFalta(tipo: integer): string;
begin

  // introduzi o imcompleto para marcar a origem do lançamento
  // diferenciando os originados em lotes parcialmente linkados a uma venda (2) dos
  // lotes que não foram linkados a nenhuma venda
  result := 'SELECT Produto.Setor, Produto.Qua,Quadras.GLeba,Lote.Apronte, ' +
    inttostr(tipo) + ' as tipokg, ' + Sql_Quant_Cacau_Tipo(tipo, 'Produto') +
    ' as quantVirtual, ' +
    ' 1 as incompleto, 0.0000 as PMedio, 0.0000 as ValorVirtual ' +
    ' FROM PRODUTO,LOTE,QUADRAS ' + ' WHERE (produto.prod = ''  1'') and ' +
    ' (PRODUTO.DATAP BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', Data1Fin)
    + ''')  ' + ' and  CTOD(''' + Formatdatetime('mm/dd/yyyy', Data2Fin) +
    ''')) ' + ' AND (PRODUTO.QUA = Quadras.QUA) AND alltrim(DTOS(QUADRAS.FIM)) = '''' '
    + ' and (produto.safra = lote.safra AND produto.setor = lote.setor AND' +
    ' produto.prod = lote.prod AND produto.lote = lote.lote)  ' +
    ' and not Exists(select lot_venda.id_Lote from lot_venda ' +
    '   where (Lot_venda.id_lote = Lote.ID_Lote) and (lot_venda.tipokg = ' +
    inttostr(tipo) + '))' + ' and (' + Sql_Quant_Cacau_Tipo(tipo, 'Produto')
    + ' <> 0)';

end;

function TApropPrecoCacau.Inserte_QuantFalta(var Padrao, Diferenca: TAdoDataSet;
  tipo: integer): boolean;
begin
  // insere os lotes que ficaram incompletamente linkados a um
  // contrato de venda
  with Padrao do
  begin
    Filter := 'dif_lote <> 0';
    Filtered := true;
    while not eof do
    begin
      Diferenca.Insert;
      Diferenca.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
      Diferenca.FieldbyName('QUA').asString := FieldbyName('QUA').asString;
      Diferenca.FieldbyName('GLEBA').asString := FieldbyName('GLEBA').asString;
      Diferenca.FieldbyName('APRONTE').asDateTime := FieldbyName('APRONTE')
        .asDateTime;
      Diferenca.FieldbyName('tipokg').asInteger := tipo;
      Diferenca.FieldbyName('QUANTVirtual').asFloat :=
        FieldbyName('QuantFalta').asFloat;
      Diferenca.FieldbyName('INCOMPLETO').asInteger := 2;
      // marcação da orgigem
      // Diferenca.FieldByName('CERTIFICADO').AsString := FieldByName('CERTIFICADO').AsString;
      Diferenca.post;
      next;
    end;
    Filter := '';
    Filtered := false;
    First;
  end;
end;

function TApropPrecoCacau.PegueLnkGleba(tset, tgleba: string): TCacauTipo;
begin
  result := TCacauTipo.create;
  with Bulk do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Bulk_lkQUANT := result.Bulk_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Bulk_lkVALOR := result.Bulk_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Bulk_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Bulk_NolkQUANT := result.Bulk_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Bulk_noLkVALOR := result.Bulk_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  // valor do bulk (ligados e nâo ligados)
  // PesqeGrave_receitas(TableProv, tset, tgleba, '37', '833', 21, 2, 1,
  // vlrproduto_virtual, 0, '', 0);
  // QuantProduzido := QuantProduzido + totprod_virtual;
  // ValorProduzido := ValorProduzido + vlrproduto_virtual;
  // Fino
  // totprod_virtual := 0;
  // vlrproduto_virtual := 0;
  with Fino do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Fino_lkQUANT := result.Fino_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Fino_lkVALOR := result.Fino_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Fino_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Fino_NolkQUANT := result.Fino_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Fino_noLkVALOR := result.Fino_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  // valor do bulk (ligados e nâo ligados)
  // PesqeGrave_receitas(TableProv, tset, tgleba, '37', ' 54', 21, 2, 1,
  // vlrproduto_virtual, 0, '', 0);
  // QuantProduzido := QuantProduzido + totprod_virtual;
  // ValorProduzido := ValorProduzido + vlrproduto_virtual;

  // Dalton
  // totprod_virtual := 0;
  // vlrproduto_virtual := 0;
  with Dalton do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin

      result.Dalton_lkQUANT := result.Dalton_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Dalton_lkVALOR := result.Dalton_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Dalton_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Dalton_NolkQUANT := result.Dalton_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Dalton_noLkVALOR := result.Dalton_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Po do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') and (GLEBA = ' +
      QuotedStr(tgleba) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Po_noLkQuant := result.Po_noLkQuant +
        FieldbyName('QuantVirtual').asFloat;
      next;
    end;
  end;

end;

function TApropPrecoCacau.PegueLnkSetor(tset: string): TCacauTipo;
begin
  result := TCacauTipo.create;
  with Bulk do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ')';
    Filtered := true;
    while not eof do
    begin
      result.Bulk_lkQUANT := result.Bulk_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Bulk_lkVALOR := result.Bulk_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Bulk_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';
    Filtered := true;
    while not eof do
    begin
      result.Bulk_NolkQUANT := result.Bulk_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Bulk_noLkVALOR := result.Bulk_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  // valor do bulk (ligados e nâo ligados)
  // PesqeGrave_receitas(TableProv, tset, tgleba, '37', '833', 21, 2, 1,
  // vlrproduto_virtual, 0, '', 0);
  // QuantProduzido := QuantProduzido + totprod_virtual;
  // ValorProduzido := ValorProduzido + vlrproduto_virtual;
  // Fino
  // totprod_virtual := 0;
  // vlrproduto_virtual := 0;
  with Fino do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';

    Filtered := true;
    while not eof do
    begin
      result.Fino_lkQUANT := result.Fino_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Fino_lkVALOR := result.Fino_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Fino_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';
    Filtered := true;
    while not eof do
    begin
      result.Fino_NolkQUANT := result.Fino_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Fino_noLkVALOR := result.Fino_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Dalton do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';
    Filtered := true;
    while not eof do
    begin

      result.Dalton_lkQUANT := result.Dalton_lkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Dalton_lkVALOR := result.Dalton_lkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Dalton_NO do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';
    Filtered := true;
    while not eof do
    begin
      result.Dalton_NolkQUANT := result.Dalton_NolkQUANT +
        FieldbyName('QuantVirtual').asFloat;
      result.Dalton_noLkVALOR := result.Dalton_noLkVALOR +
        FieldbyName('ValorVirtual').asFloat;
      next;
    end;
  end;
  with Po do
  begin
    Filter := '(SETOR=' + QuotedStr(tset) + ') ';
    Filtered := true;
    while not eof do
    begin
      result.Po_noLkQuant := result.Po_noLkQuant +
        FieldbyName('QuantVirtual').asFloat;
      next;
    end;
  end;

end;

function TApropPrecoCacau.Ponha_Preco(tipo: integer;
  oQuery: TAdoDataSet): boolean;
var
  precomediogeral: double;
begin

  oClassPrecos.TabPrecoporTipo.Filter := '(TIPOPROD = ' + inttostr(tipo) +
    ' ) and (CERTIF = -1)';
  oClassPrecos.TabPrecoporTipo.Filtered := true;
  if oClassPrecos.TabPrecoporTipo.recordCount = 0 then
    precomediogeral := TPrecoMedio(oClassPrecos.oListapreco.Objects[0]).Pmedio
  else
    precomediogeral := oClassPrecos.TabPrecoporTipo.FieldbyName
      ('PMedio').asFloat;
  oQuery.Sort := 'SETOR,QUA';
  oQuery.First;
  while not oQuery.eof do
  begin
    oQuery.Edit;
    oQuery.FieldbyName('PMedio').asFloat := precomediogeral;
    oQuery.FieldbyName('ValorVirtual').asFloat := oQuery.FieldbyName('PMedio')
      .asFloat * oQuery.FieldbyName('QuantVirtual').asFloat;
    oQuery.post;
    oQuery.next;
  end;

end;

function TApropPrecoCacau.Sql_Quant_Cacau_Tipo(tipo: integer;
  Alias: string): string;
begin
  result := '';
  // bulk
  if tipo = 0 then
  begin
    result := ' iif((' + Alias + '.tipoprod = 0)or(' + Alias +
      '.tipoprod=21) or (' + Alias + '.tipoprod=61)' + ' or (' + Alias +
      '.tipoprod = 62),' + Alias + '.quant_FR,00000.0000)' + ' + iif((' + Alias
      + '.tipoprod = 1)or (' + Alias + '.tipoprod=11),' + '((' + Alias +
      '.desaprove+' + Alias + '.peq) -(' + Alias + '.quant_Pa+' + Alias +
      '.quant_ri)),000000.0000) + ' + 'iif((' + Alias + '.tipoprod = 1)or(' +
      Alias + '.tipoprod=11),' + Alias + '.MOFO,000000.0000) ';
  end
  // fino
  else if tipo = 1 then
  begin
    result := ' iif((' + Alias + '.tipoprod = 1), (' + Alias + '.bom -' + Alias
      + '.mofo),0 ) + ' + ' iif((' + Alias + '.tipoprod = 1),iif((' + Alias +
      '.bom+' + Alias + '.peq+' + Alias + '.po) =0 ,' + Alias + '.aprove,' +
      'iif(((' + Alias + '.bom+' + Alias + '.peq+' + Alias + '.po) < ' + Alias +
      '.aprove ) and ' + Alias + '.aprove > 0,' + '(' + Alias + '.aprove - (' +
      Alias + '.bom+' + Alias + '.peq+' + Alias + '.po)),0 )),0 ) ';
  end
  else if tipo = 11 then
  begin
    result := '  iif((' + Alias + '.tipoprod = 11), (' + Alias + '.bom-' + Alias
      + '.mofo) ,0 ) + ' + '  iif((' + Alias + '.tipoprod = 11),iif((' + Alias +
      '.bom+' + Alias + '.peq+' + Alias + '.po) =0 ,' + Alias + '.aprove,' +
      'iif(((' + Alias + '.bom+' + Alias + '.peq+' + Alias + '.po) < ' + Alias +
      '.aprove ) and ' + Alias + '.aprove > 0,' + '(' + Alias + '.aprove - (' +
      Alias + '.bom+' + Alias + '.peq+' + Alias + '.po)),0 )),0 ) ';
  end;
end;

{ TCacauTipo }

constructor TCacauTipo.create;
begin
  Bulk_lkQUANT := 0;
  Bulk_lkVALOR := 0;
  Bulk_NolkQUANT := 0;
  Bulk_noLkVALOR := 0;
  Fino_lkQUANT := 0;
  Fino_lkVALOR := 0;
  Fino_NolkQUANT := 0;
  Fino_noLkVALOR := 0;
  Dalton_lkQUANT := 0;
  Dalton_lkVALOR := 0;
  Dalton_NolkQUANT := 0;
  Dalton_noLkVALOR := 0;
  Po_noLkQuant := 0;

end;

end.
