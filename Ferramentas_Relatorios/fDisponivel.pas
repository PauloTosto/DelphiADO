unit fDisponivel;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, Db, ADODB, Buttons, ComCtrls, ExtCtrls, Grids, DBGrids,
  // dbfuncoes,
  funcoes_Server, funcoes_conversao, ntableado, class_acessoapi, json;
// funcoes

type

  TObjSoma = class(TObject)
    sdoant_orig, vendasant, vendas: double;
    sdoant: double;
    entregas: double;
    fechas: double;
    sdoAtual: double;

    entradas: double;
    saidas: double;

    sdoantfino: double;
    fechasfino: double;
    vendasantfino, vendasfino: double;

    sdoantDalton: double;
    fechasDalton: double;
    vendasantDalton, vendasDalton: double;

    sdoantResiduo: double;
    fechasResiduo: double;
    vendasantResiduo, vendasResiduo: double;

    sdoantCatagem: double;
    fechasCatagem: double;
    // vendasantCatagem, vendasCatagem: double;

    sdoantCatagemDalton: double;
    fechasCatagemDalton: double;
    // vendasantCatagemDalton, vendasCatagemDalton: double;

  end;

  TFrmDisponivel = class(TForm)
    Panel1: TPanel;
    Label4: TLabel;
    dtData1: TDateTimePicker;
    Label8: TLabel;
    dtData2: TDateTimePicker;
    Panel2: TPanel;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    CbProduto: TComboBox;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    sgBalancoFis: TStringGrid;
    sbTotais: TStatusBar;
    TabSheet2: TTabSheet;
    sgSetores: TStringGrid;
    sbTotSetores: TStatusBar;

    TabSheet3: TTabSheet;
    sgParceiros: TStringGrid;
    sbTotalParc: TStatusBar;
    TabSheet4: TTabSheet;
    sgEmpresa: TStringGrid;
    sbTotEmpresa: TStatusBar;
    tsNovoDisponivel: TTabSheet;
    ScrollBox1: TScrollBox;
    DBGNovoDisp: TDBGrid;
    sbNovoDisp: TStatusBar;
    dsNovoDisp: TDataSource;
    procedure sbBotaoOkClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure TabSheet2Enter(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
   // procedure dsNovoDispDataChange(Sender: TObject; Field: TField);
  private
    QrSdoEntMlsa: TAdoDataSet;
    qrFirma: TAdoDataSet;
    QrEntMlsa: TAdoDataSet;
    qrVendas: TAdoDataSet;
    qrSdoSaiMlsa: TAdoDataSet;
    QrSaiMlsa: TAdoDataSet;
    qrSetores: TAdoDataSet;
    qrProducao: TAdoDataSet;
    QrSdoVenda: TAdoDataSet;
    QrSdoSaida: TAdoDataSet;
    QrEntregas: TAdoDataSet;
    QrFechaTodos: TAdoDataSet;
    QrFechaAnterior: TAdoDataSet;
    QrProducaoAnterior: TAdoDataSet;
    qrVendasAnt: TAdoDataSet;

    QrSegueFino: TAdoDataSet;
    QrSegueFinoSdoAnt: TAdoDataSet;
    QrSdoVendaFino: TAdoDataSet;
    QrVendasFino: TAdoDataSet;

    QrSegueDalton: TAdoDataSet;
    QrSegueDaltonSdoAnt: TAdoDataSet;
    QrSdoVendaDalton: TAdoDataSet;
    QrVendasDalton: TAdoDataSet;

    QrSdoVendaResiduo: TAdoDataSet;
    QrVendasResiduo: TAdoDataSet;

    QrSegueCatagem: TAdoDataSet;
    QrSegueCatagemSdoAnt: TAdoDataSet;
    // QrSdoVendaCatagem: TAdoDataSet;
    // QrVendasCatagem: TAdoDataSet;

    QrSegueCatagemDalton: TAdoDataSet;
    QrSegueCatagemSdoAntDalton: TAdoDataSet;
    // QrSdoVendaCatagemDalton: TAdoDataSet;
    // QrVendasCatagemDalton: TAdoDataSet;

    qrFecha: TAdoDataSet;

    QrSegueResiduo: TAdoDataSet;
    QrSegueResiduoSdoAnt: TAdoDataSet;

    odisponivel: TAdoFiltroEspecial;
    QrNovoDisp: TAdoDataSet;

    //Function PreenchaInfoSetores: TStrings;
   // Function PreenchaInfoFiscais: TStrings;
    procedure ProcesseDisp(ListaSetores: TStrings);
    procedure ProcesseParcDisp(ListaSetores: TStrings);
    procedure ProcesseEmpresaDisp(ListaSetores: TStrings; TotEmpresa: TObjSoma);

    procedure Crietabela_NovoDisp();
    Procedure Preencha_NovoDisp();
    // procedure CrieTabelaProvisoria;

    Function PreenchaInfoSetores_APIMODE: TStrings;
    Function PreenchaInfoFiscais_APIMODE: TStrings;

    { Private declarations }
  public
    // tdataUltSaldo : string;

    tdatault: TdateTime;

    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

  TSetores = class(TObject)
    Prod: double;

    ProdEmpresa: double;
    ProdParc: double;
    ProdRI: double;
    NFENT: double;
    NFENT_FORA: double;
    FechaMLSA: double;
    FechaGeral: double;
    ProducaoAnterior: double;
    FechaAnterior: double;
    ProdEmpresaAnt: double;
    SDOPRODPARC: double;
    SDOFECHAPARC: double;

    ProdFino: double;
    ProdFinoEmpresaAnt: double;
    FechaMLSAFino: double;

    ProdDalton: double;
    ProdDaltonEmpresaAnt: double;
    FechaMLSADalton: double;

    ProdResiduo: double;
    ProdResiduoEmpresaAnt: double;
    FechaMLSAResiduo: double;

    ProdCatagem: double;
    ProdCatagemEmpresaAnt: double;
    FechaMLSACatagem: double;

    ProdCatagemDalton: double;
    ProdCatagemEmpresaAntDalton: double;
    FechaMLSACatagemDalton: double;

  end;

var
  FrmDisponivel: TFrmDisponivel;

implementation

Uses u_dmAdofinan; // DmTrabalho, dmfinanc;
{$R *.DFM}

procedure TFrmDisponivel.FormCreate(Sender: TObject);
var
  ano, mes, dia: Word;
  guarde: NovoObj;
  adoQrCatProd: TAdoDataSet;
begin

  QrSdoEntMlsa := TAdoDataSet.Create(self);
  qrFirma := TAdoDataSet.Create(self);
  QrEntMlsa := TAdoDataSet.Create(self);
  qrVendas := TAdoDataSet.Create(self);
  qrSdoSaiMlsa := TAdoDataSet.Create(self);
  QrSaiMlsa := TAdoDataSet.Create(self);
  qrSetores := TAdoDataSet.Create(self);
  qrProducao := TAdoDataSet.Create(self);
  QrSdoVenda := TAdoDataSet.Create(self);
  QrSdoSaida := TAdoDataSet.Create(self);
  QrEntregas := TAdoDataSet.Create(self);
  QrFechaTodos := TAdoDataSet.Create(self);
  QrFechaAnterior := TAdoDataSet.Create(self);
  QrProducaoAnterior := TAdoDataSet.Create(self);
  qrVendasAnt := TAdoDataSet.Create(self);

  QrSegueFino := TAdoDataSet.Create(self);
  QrSegueFinoSdoAnt := TAdoDataSet.Create(self);
  QrSdoVendaFino := TAdoDataSet.Create(self);
  QrVendasFino := TAdoDataSet.Create(self);

  QrSegueDalton := TAdoDataSet.Create(self);
  QrSegueDaltonSdoAnt := TAdoDataSet.Create(self);
  QrSdoVendaDalton := TAdoDataSet.Create(self);
  QrVendasDalton := TAdoDataSet.Create(self);

  qrFecha := TAdoDataSet.Create(self);

  QrSegueResiduo := TAdoDataSet.Create(self);
  QrSegueResiduoSdoAnt := TAdoDataSet.Create(self);
  QrSdoVendaResiduo := TAdoDataSet.Create(self);
  QrVendasResiduo := TAdoDataSet.Create(self);

  QrSegueCatagem := TAdoDataSet.Create(self);
  QrSegueCatagemSdoAnt := TAdoDataSet.Create(self);
  // QrSdoVendaCatagem := TAdoDataSet.Create(self);
  // QrVendasCatagem := TAdoDataSet.Create(self);

  QrSegueCatagemDalton := TAdoDataSet.Create(self);
  QrSegueCatagemSdoAntDalton := TAdoDataSet.Create(self);
  // QrSdoVendaCatagemDalton := TAdoDataSet.Create(self);
  // QrVendasCatagemDalton := TAdoDataSet.Create(self);

  tdatault := 0;

  qrFirma := DevolveQuery
    ('Select Firmas.DESCRI as Descricao,CONTABIL,ESTABEL,SDO_FIS,ULT_ATUAL,SDO_SC,DATA_SC '
    + ' FROM FIRMA Firmas  order by CONTABIL', dmadofinan.PATH_ESCRITOR,
    '', qrFirma);

  tdatault := strtodate('31/03/1997');

  dtData1.DateTime := date;
  dtData2.DateTime := date;
  DecodeDate(date, ano, mes, dia);
  // inicio safra
  dia := 1;
  dtData1.DateTime := EncodeDate(ano, mes, dia);
  inc(mes, 1);
  if mes > 12 then
  begin
    inc(ano, 1);
    mes := 1;
  end;
  dtData2.DateTime := EncodeDate(ano, mes, dia) - 1;

  // Relatorio 2

  // fECHA DOS pARCEIROS PARA A mlsa (RI)

  qrSetores := DevolveQuery
    ('SELECT Setores.DESCRI as Descricao,COD FROM SETORES order BY cod',
    dmadofinan.PATH_CAMPO, '', qrSetores);

  CbProduto.Items.Clear;

  adoQrCatProd := TAdoDataSet.Create(self);

  adoQrCatProd := DevolveQuery('SELECT * FROM CATPROD',
    dmadofinan.PATH_TRABALHO, '', adoQrCatProd);
  // dmadofinan.AtualQuery('CATPROD');
  with adoQrCatProd do
  begin
    First;
    while not eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldbyName('COD').asString;
      CbProduto.Items.AddObject(FieldbyName('DESCRI').asString, guarde);
      Next;
    end;
    First;
  end;
  if CbProduto.Items.Count > 0 then
    CbProduto.ItemIndex := 0;

end;
{
Function TFrmDisponivel.PreenchaInfoFiscais: TStrings;
var
  tprod, str: string;
  sdoant, entregas, fechas, TotProducao, sdoDisp, sdoant_orig: double;
  entradas, saidas, sdoAtual: double;
  vendasant, vendas: double;

  vendasantfino, vendasfino, sdoantfino, fechasfino: double;
  vendasantDalton, vendasDalton, sdoantDalton, fechasDalton: double;

  vendasantResiduo, vendasResiduo, sdoantResiduo, fechasResiduo: double;
  sdoantCatagem, fechasCatagem: double;
  sdoantCatagemDalton, fechasCatagemDalton: double;

  ponto: Tpoint;
  TotFiscais: TObjSoma;

  i, ind1, colunas, linhas: integer;
  oquery: TAdoDataSet;
  acessoApi: AcessoAPiLista;
begin
  result := TStringList.Create;
  TStringList(result).sorted := true;

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  if (dmadofinan.UD_APIMODO) then
  begin
    acessoApi := AcessoAPiLista.Create;
  end;

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM  Vendas ' +
    'inner join  Firma  on (Vendas.Firma = firma.contabil) ' +
    ' where  (VENDAS.DATA > firma.ult_atual  AND VENDAS.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' ) ' + ' group by Vendas.Firma ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSdoVenda)
  else
    QrSdoVenda := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoVenda);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA > Firma.ult_atual  AND VENDAS.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' ) ' + ' and (VENDAS.PROD_TP = 1 ) ' +
    ' group by Vendas.Firma ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSdoVendaFino)
  else
    QrSdoVendaFino := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrSdoVendaFino);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA > Firma.ult_atual  AND VENDAS.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' ) ' + ' and (VENDAS.PROD_TP = 11 ) '
    + ' group by Vendas.Firma ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSdoVendaDalton)
  else
    QrSdoVendaDalton := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrSdoVendaDalton);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA > Firma.ult_atual  AND VENDAS.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (VENDAS.PROD = ''' + tprod + ''' ) ' + ' and (VENDAS.PROD_TP = 4 ) ' +
    ' group by Vendas.Firma ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSdoVendaResiduo)
  else
    QrSdoVendaResiduo := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrSdoVendaResiduo);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM  Vendas ' +
    'inner join  Firma  on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (VENDAS.PROD = ''' + tprod + ''' ) ' +
    ' group by Vendas.Firma ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, qrVendas)
  else
    qrVendas := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', qrVendas);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (VENDAS.PROD = ''' + tprod + ''' ) ' +
    ' and (VENDAS.PROD_TP = 1 )' + ' group by Vendas.Firma ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrVendasFino)
  else
    QrVendasFino := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrVendasFino);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (VENDAS.PROD = ''' + tprod + ''' ) ' +
    ' and (VENDAS.PROD_TP = 11 )' + ' group by Vendas.Firma ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrVendasDalton)
  else
    QrVendasDalton := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrVendasDalton);

  str := 'Select vendas.Firma , sum(Vendas.Quant) as VQuant  FROM Vendas ' +
    'inner join  Firma on (Vendas.Firma = Firma.contabil) ' +
    ' where  (VENDAS.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (VENDAS.PROD = ''' + tprod + ''' ) ' +
    ' and (VENDAS.PROD_TP = 4 )' + ' group by Vendas.Firma ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrVendasResiduo)
  else
    QrVendasResiduo := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrVendasResiduo);

  str := 'Select ItensFis.FORN_CLI, SUM(QUANT) as ItensSai FROM ItensFis  ' +
    'inner join  Firma  on (ItensFis.FORN_CLI = Firma.contabil) ' + 'where ' +
    '  (ItensFis.DATA  > Firma.ULT_ATUAL) and (ItensFis.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (ItensFis.CODIGOF LIKE ''5%'') ' + ' and ( ItensFis.PROD = ''' + tprod
    + ''' ) ' + ' group by ItensFis.FORN_CLI ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSdoSaida)
  else
    QrSdoSaida := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoSaida);

  oquery := TAdoDataSet.Create(self);

  str := 'Select it.FIRMA, SUM(QUANT_V) as ItensSai FROM NFE_VENDA It ' +
    'inner join  Firma on (alltrim(it.FIRMA) = alltrim(Firma.CONTABIL)) ' +
    'where ' + '  (it.DTA_EMI  > Firma.ULT_ATUAL) and (it.DTA_EMI < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (SERIE<> 9999999) ' + ' and ( IT.PROD = ''' + tprod + ''' ) ' +
    ' group by it.FIRMA ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, oquery)
  else
    oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Execute;

  while not oquery.eof do
  begin
    QrSdoSaida.Filter := 'FORN_CLI = ' +
      QUotedStr(oquery.FieldbyName('FIRMA').asString);
    QrSdoSaida.Filtered := true;
    if (QrSdoSaida.RecordCount > 0) then
    begin
      QrSdoSaida.Edit;
      QrSdoSaida.FieldbyName('Itenssai').AsFloat :=
        QrSdoSaida.FieldbyName('Itenssai').AsFloat +
        oquery.FieldbyName('Itenssai').AsFloat;
      QrSdoSaida.Post;
    end
    else
    begin
      QrSdoSaida.Insert;
      QrSdoSaida.FieldbyName('Forn_CLI').asString :=
        oquery.FieldbyName('FIRMA').asString;
      QrSdoSaida.FieldbyName('Itenssai').AsFloat :=
        oquery.FieldbyName('Itenssai').AsFloat;
      QrSdoSaida.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  QrSdoSaida.Filtered := false;


  // if (dmadofinan.UD_APIMODO) then
  // acessoApi := AcessoAPiLista.create;;

  str := 'Select ItensFis.FORN_CLI, SUM(QUANT) as ItensSai FROM ItensFis ' +
    'inner join  Firma on (ItensFis.FORN_CLI = Firma.contabil) ' + 'where ' +
    ' (ItensFis.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (ItensFis.CODIGOF LIKE ''5%'') ' +
    ' and ( ItensFis.PROD = ''' + tprod + ''' ) ' +
    ' group by ItensFis.FORN_CLI ';
  // if (dmadofinan.UD_APIMODO) then
  // acessoApi.Add(str,QrEntregas)
  // else

  QrEntregas := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrEntregas);

  oquery := TAdoDataSet.Create(self);
  str := 'Select it.FIRMA, SUM(QUANT_V) as ItensSai FROM NFE_VENDA It ' +
    'inner join  Firma on (alltrim(it.FIRMA) = alltrim(Firma.CONTABIL)) ' +
    'where ' + ' (it.DTA_EMI BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (SERIE<> 9999999) ' + ' and ( IT.PROD = '''
    + tprod + ''' ) ' + ' group by it.FIRMA ';

  oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  while not oquery.eof do
  begin
    QrEntregas.Filter := 'FORN_CLI = ' +
      QUotedStr(oquery.FieldbyName('FIRMA').asString);
    QrEntregas.Filtered := true;
    if (QrEntregas.RecordCount > 0) then
    begin
      QrEntregas.Edit;
      QrEntregas.FieldbyName('Itenssai').AsFloat :=
        QrEntregas.FieldbyName('Itenssai').AsFloat +
        oquery.FieldbyName('Itenssai').AsFloat;
      QrEntregas.Post;
    end
    else
    begin
      QrEntregas.Insert;
      QrEntregas.FieldbyName('Forn_CLI').asString :=
        oquery.FieldbyName('FIRMA').asString;
      QrEntregas.FieldbyName('Itenssai').AsFloat :=
        oquery.FieldbyName('Itenssai').AsFloat;
      QrEntregas.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  QrEntregas.Filtered := false;

  str := 'Select it.FORN_CLI, SUM(QUANT) as ItensMlsa FROM ItensFis It ' +
    'inner join  Firma on (alltrim(it.FORN_CLI) = alltrim(Firma.estabel)) ' +
    'where ' + '  (it.DATA  > Firma.ULT_ATUAL) and (it.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (IT.CODIGOF LIKE ''122'') ' + ' and ( IT.PROD = ''' + tprod + ''' ) '
    + ' group by it.FORN_CLI ';

  QrSdoEntMlsa := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoEntMlsa);

  // alteração pelo novo modelo
  oquery := TAdoDataSet.Create(self);
  str := 'Select FORN_CLI, SUM(KG) as ItensMlsa FROM NFE_LOTE It ' +
    'inner join  Firma on (alltrim(it.FORN_CLI) = alltrim(Firma.estabel)) ' +
    'where ' + '  (it.DTA_EMI  > Firma.ULT_ATUAL) and (it.DTA_EMI < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (NFISCAL <> 9999999) ' + ' and ( IT.PROD = ''' + tprod + ''' ) ' +
    ' group by it.FORN_CLI ';

  oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  while not oquery.eof do
  begin
    QrSdoEntMlsa.Filter := 'FORN_CLI = ' +
      QUotedStr(oquery.FieldbyName('FORN_CLI').asString);
    QrSdoEntMlsa.Filtered := true;
    if (QrSdoEntMlsa.RecordCount > 0) then
    begin
      QrSdoEntMlsa.Edit;
      QrSdoEntMlsa.FieldbyName('ItensMlsa').AsFloat :=
        QrSdoEntMlsa.FieldbyName('ItensMlsa').AsFloat +
        oquery.FieldbyName('ItensMlsa').AsFloat;
      QrSdoEntMlsa.Post;
    end
    else
    begin
      QrSdoEntMlsa.Insert;
      QrSdoEntMlsa.FieldbyName('Forn_CLI').asString :=
        oquery.FieldbyName('Forn_CLI').asString;
      QrSdoEntMlsa.FieldbyName('ItensMlsa').AsFloat :=
        oquery.FieldbyName('ItensMlsa').AsFloat;
      QrSdoEntMlsa.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  QrSdoEntMlsa.Filtered := false;

  str := 'Select it.E_ORIG, SUM(QUANT) as ItensMlsa FROM ItensFis It ' +
    'inner join  Firma on (alltrim(it.E_ORIG) = alltrim(Firma.Estabel)) ' +
    'where ' + '  (it.DATA  > Firma.ULT_ATUAL) and (it.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (IT.CODIGOF LIKE ''5%'') ' + ' and ( IT.PROD = ''' + tprod + ''' ) ' +
    ' group by it.E_ORIG ';

  qrSdoSaiMlsa := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', qrSdoSaiMlsa);

  oquery := TAdoDataSet.Create(self);
  str := 'Select it.E_ORIG, SUM(QUANT_V) as ItensMlsa FROM NFE_VENDA It ' +
    'inner join  Firma on (alltrim(it.E_ORIG) = alltrim(Firma.estabel)) ' +
    'where ' + '  (it.DTA_EMI  > Firma.ULT_ATUAL) and (it.DTA_EMI < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (SERIE<> 9999999) ' + ' and ( IT.PROD = ''' + tprod + ''' ) ' +
    ' group by it.E_ORIG ';

  oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  while not oquery.eof do
  begin
    qrSdoSaiMlsa.Filter := 'E_ORIG = ' +
      QUotedStr(oquery.FieldbyName('E_ORIG').asString);
    qrSdoSaiMlsa.Filtered := true;
    if (qrSdoSaiMlsa.RecordCount > 0) then
    begin
      qrSdoSaiMlsa.Edit;
      qrSdoSaiMlsa.FieldbyName('ItensMlsa').AsFloat :=
        qrSdoSaiMlsa.FieldbyName('ItensMlsa').AsFloat +
        oquery.FieldbyName('ItensMlsa').AsFloat;
      qrSdoSaiMlsa.Post;
    end
    else
    begin
      qrSdoSaiMlsa.Insert;
      qrSdoSaiMlsa.FieldbyName('E_ORIG').asString :=
        oquery.FieldbyName('E_ORIG').asString;
      qrSdoSaiMlsa.FieldbyName('ItensMlsa').AsFloat :=
        oquery.FieldbyName('ItensMlsa').AsFloat;
      qrSdoSaiMlsa.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  qrSdoSaiMlsa.Filtered := false;

  /// PArei Aqui

  str := 'Select it.FORN_CLI, SUM(QUANT) as EntMlsa FROM ItensFis It ' +
    'inner join  Firma on (alltrim(it.FORN_CLI) = alltrim(Firma.Estabel)) ' +
    'where ' + ' (it.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (IT.CODIGOF LIKE ''122'') ' +
    ' and ( IT.PROD = ''' + tprod + ''' ) ' + ' group by it.FORN_CLI ';

  QrEntMlsa := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrEntMlsa);

  oquery := TAdoDataSet.Create(self);
  str := 'Select  FORN_CLI, SUM(KG) as EntMlsa FROM NFE_LOTE It ' +
    'inner join  Firma on (alltrim(it.FORN_CLI) = alltrim(Firma.estabel)) ' +
    'where ' + ' (it.DTA_EMI BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and ( IT.PROD = ''' + tprod + ''' ) ' +
    ' and (NFISCAL <> 9999999) ' + ' group by it.FORN_CLI ';

  oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  while not oquery.eof do
  begin
    QrEntMlsa.Filter := 'FORN_CLI = ' + QUotedStr(oquery.FieldbyName('FORN_CLI')
      .asString);
    QrEntMlsa.Filtered := true;
    if (QrEntMlsa.RecordCount > 0) then
    begin
      QrEntMlsa.Edit;
      QrEntMlsa.FieldbyName('EntMlsa').AsFloat :=
        QrEntMlsa.FieldbyName('EntMlsa').AsFloat +
        oquery.FieldbyName('EntMlsa').AsFloat;
      QrEntMlsa.Post;
    end
    else
    begin
      QrEntMlsa.Insert;
      QrEntMlsa.FieldbyName('FORN_CLI').asString :=
        oquery.FieldbyName('FORN_CLI').asString;

      QrEntMlsa.FieldbyName('EntMlsa').AsFloat :=
        oquery.FieldbyName('EntMlsa').AsFloat;
      QrEntMlsa.Post;
    end;

    oquery.Next;
  end;

  oquery.Destroy;
  QrEntMlsa.Filtered := false;

  str := 'Select it.E_ORIG, SUM(QUANT) as SaiMlsa FROM ItensFis It ' +
    'inner join  Firma on (alltrim(it.E_ORIG) = alltrim(Firma.Estabel)) ' +
    'where ' + ' (it.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (IT.CODIGOF LIKE ''5%'') ' +
    ' and ( IT.PROD = ''' + tprod + ''' ) ' + ' group by it.E_ORIG ';

  QrSaiMlsa := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSaiMlsa);

  oquery := TAdoDataSet.Create(self);
  str := 'Select it.E_ORIG, SUM(QUANT_V) as SaiMlsa FROM NFE_VENDA It ' +
    'inner join  Firma on (alltrim(it.E_ORIG) = alltrim(Firma.estabel)) ' +
    'where ' + ' (it.DTA_EMI BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (SERIE <> 9999999) ' +
    ' and ( IT.PROD = ''' + tprod + ''' ) ' + ' group by it.E_ORIG ';

  oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  while not oquery.eof do
  begin
    QrSaiMlsa.Filter := 'E_ORIG = ' + QUotedStr(oquery.FieldbyName('E_ORIG')
      .asString);
    QrSaiMlsa.Filtered := true;
    if (QrSaiMlsa.RecordCount > 0) then
    begin
      QrSaiMlsa.Edit;
      QrSaiMlsa.FieldbyName('SaiMlsa').AsFloat :=
        QrSaiMlsa.FieldbyName('SaiMlsa').AsFloat +
        oquery.FieldbyName('SaiMlsa').AsFloat;
      QrSaiMlsa.Post;
    end
    else
    begin
      QrSaiMlsa.Insert;
      QrSaiMlsa.FieldbyName('E_ORIG').asString :=
        oquery.FieldbyName('E_ORIG').asString;
      QrSaiMlsa.FieldbyName('SaiMlsa').AsFloat :=
        oquery.FieldbyName('SaiMlsa').AsFloat;
      QrSaiMlsa.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  QrSaiMlsa.Filtered := false;

  qrFirma.First;
  while not(qrFirma.eof) do
  begin
    sdoant := qrFirma.FieldbyName('Sdo_Fis').AsFloat;
    sdoant_orig := qrFirma.FieldbyName('Sdo_Fis').AsFloat;

    vendasant := 0.000;
    vendas := 0.000;

    vendasantfino := 0.000;
    vendasfino := 0.000;
    sdoantfino := 0.000;
    fechasfino := 0.000;

    vendasantDalton := 0.000;
    vendasDalton := 0.000;
    sdoantDalton := 0.000;
    fechasDalton := 0.000;

    vendasantResiduo := 0.000;
    vendasResiduo := 0.000;
    sdoantResiduo := 0.000;
    fechasResiduo := 0.000;

    // vendasantCatagem := 0.000;
    // vendasCatagem := 0.000;
    sdoantCatagem := 0.000;
    fechasCatagem := 0.000;

    sdoantCatagemDalton := 0.000;
    fechasCatagemDalton := 0.000;

    fechas := 0.000;

    entregas := 0.000;
    entradas := 0.000;
    saidas := 0.000;
    sdoAtual := 0.000;
    if (not qrFirma.FieldbyName('Contabil').isNull) and
      qrFirma.FieldbyName('Estabel').isNull then
    begin
      with QrSdoVenda do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FIRMA').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            sdoant := sdoant - FieldbyName('VQuant').AsFloat;
            vendasant := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrSdoVendaFino do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FIRMA').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            vendasantfino := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrSdoVendaDalton do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FIRMA').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            vendasantDalton := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;

      with QrSdoVendaResiduo do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FIRMA').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin

            vendasantResiduo := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;

      with QrSdoSaida do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FORN_CLI').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            sdoant := sdoant + FieldbyName('ItensSai').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with qrVendas do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('Firma').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            fechas := FieldbyName('VQuant').AsFloat;
            vendas := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrVendasFino do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('Firma').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            fechasfino := FieldbyName('VQuant').AsFloat;
            vendasfino := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrVendasDalton do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('Firma').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            fechasDalton := FieldbyName('VQuant').AsFloat;
            vendasDalton := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;

      with QrVendasResiduo do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('Firma').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            fechasResiduo := FieldbyName('VQuant').AsFloat;
            vendasResiduo := FieldbyName('VQuant').AsFloat;
            break;
          end;
          Next;
        end;
      end;

      with QrEntregas do
      begin
        First;
        while not eof do
        begin
          if FieldbyName('FORN_CLI').asString = qrFirma.FieldbyName('Contabil').asString
          then
          begin
            entregas := FieldbyName('ItensSai').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      sdoAtual := sdoant - fechas + entregas;
    end;
    if (not qrFirma.FieldbyName('Estabel').isNull) then
    begin
      // TotSaldoAnterior := TotSaldoAnterior + sdoant;
      with QrSdoEntMlsa do
      begin
        First;
        while not eof do
        begin
          if trim(FieldbyName('FORN_CLI').asString)
            = trim(qrFirma.FieldbyName('Estabel').asString) then
          begin
            sdoant := sdoant + FieldbyName('ItensMLSA').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with qrSdoSaiMlsa do
      begin
        First;
        while not eof do
        begin
          if trim(FieldbyName('E_ORIG').asString)
            = trim(qrFirma.FieldbyName('Estabel').asString) then
          begin
            sdoant := sdoant - FieldbyName('ItensMLSA').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrEntMlsa do
      begin
        First;
        while not eof do
        begin
          if trim(FieldbyName('FORN_CLI').asString)
            = trim(qrFirma.FieldbyName('Estabel').asString) then
          begin
            entradas := FieldbyName('EntMlsa').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      with QrSaiMlsa do
      begin
        First;
        while not eof do
        begin
          if trim(FieldbyName('E_ORIG').asString)
            = trim(qrFirma.FieldbyName('Estabel').asString) then
          begin
            saidas := FieldbyName('SaiMlsa').AsFloat;
            break;
          end;
          Next;
        end;
      end;
      sdoAtual := sdoant + entradas - saidas;

    end;
    if (sdoant <> 0.00) or (entregas <> 0.00) or (fechas <> 0.00) or
      (entradas <> 0.00) or (saidas <> 0.00) or (vendasant <> 0.00) or
      (vendas <> 0) then
    begin
      TotFiscais := TObjSoma.Create;
      TotFiscais.sdoant := sdoant;
      TotFiscais.sdoant_orig := sdoant_orig;
      TotFiscais.vendas := vendas;
      TotFiscais.vendasant := vendasant;
      TotFiscais.entregas := entregas;
      TotFiscais.fechas := fechas;
      TotFiscais.entradas := entradas;
      TotFiscais.saidas := saidas;
      TotFiscais.sdoAtual := sdoAtual;

      TotFiscais.sdoantfino := sdoantfino;
      TotFiscais.vendasfino := vendasfino;
      TotFiscais.vendasantfino := vendasantfino;
      TotFiscais.fechasfino := fechasfino;

      TotFiscais.sdoantDalton := sdoantDalton;
      TotFiscais.vendasDalton := vendasDalton;
      TotFiscais.vendasantDalton := vendasantDalton;
      TotFiscais.fechasDalton := fechasDalton;

      TotFiscais.sdoantResiduo := sdoantResiduo;
      TotFiscais.vendasResiduo := vendasResiduo;
      TotFiscais.vendasantResiduo := vendasantResiduo;
      TotFiscais.fechasResiduo := fechasResiduo;

      TotFiscais.sdoantCatagem := sdoantCatagem;
      // TotFiscais.vendasCatagem := vendasCatagem;
      // TotFiscais.vendasantCatagem := vendasantCatagem;
      TotFiscais.fechasCatagem := fechasCatagem;

      TotFiscais.sdoantCatagemDalton := sdoantCatagemDalton;
      TotFiscais.fechasCatagemDalton := fechasCatagemDalton;

      result.AddObject(qrFirma.FieldbyName('Descricao').asString, TotFiscais);
    end;
    qrFirma.Next;
  end;
end;
 }

function TFrmDisponivel.PreenchaInfoFiscais_APIMODE: TStrings;
var
  oJson: TJsonArray;
  oquery: TAdoDataSet;
  TotProduto: TSetores;
  TotFiscais: TObjSoma;
begin
  //
   result := TStringList.Create;
  oJson := TJsonArray.Create;
  oJson.Add('Inicio=' + Formatdatetime('yyyy-mm-dd', dtData1.date));
  oJson.Add('Fim=' + Formatdatetime('yyyy-mm-dd', dtData2.date));
  oJson.Add('PROD=' + '  1');
  oJson.Add('sp_numero=213');
  oquery := TAdoDataSet.Create(self);
  oquery := Devolve_SP_SIMPLES(oJson, oquery);
  While not oquery.eof do
  Begin
    TotFiscais := TObjSoma.Create;
    TotFiscais.sdoant := oquery.FieldbyName('sdoant').AsFloat;
    TotFiscais.sdoant_orig := oquery.FieldbyName('sdoant_orig').AsFloat;
    TotFiscais.vendas := oquery.FieldbyName('vendas').AsFloat;
    TotFiscais.vendasant := oquery.FieldbyName('vendasant').AsFloat;
    TotFiscais.entregas := oquery.FieldbyName('entregas').AsFloat;
    TotFiscais.fechas := oquery.FieldbyName('fechas').AsFloat;
    TotFiscais.entradas := oquery.FieldbyName('entradas').AsFloat;
    TotFiscais.saidas := oquery.FieldbyName('saidas').AsFloat;
    TotFiscais.sdoAtual := oquery.FieldbyName('sdoAtual').AsFloat;

    TotFiscais.sdoantfino := oquery.FieldbyName('sdoantfino').AsFloat;
    TotFiscais.vendasfino := oquery.FieldbyName('vendasfino').AsFloat;
    TotFiscais.vendasantfino := oquery.FieldbyName('vendasantfino').AsFloat;
    TotFiscais.fechasfino := oquery.FieldbyName('fechasfino').AsFloat;

    TotFiscais.sdoantDalton := oquery.FieldbyName('sdoantDalton').AsFloat;
    TotFiscais.vendasDalton := oquery.FieldbyName('vendasDalton').AsFloat;
    TotFiscais.vendasantDalton := oquery.FieldbyName('vendasantDalton').AsFloat;
    TotFiscais.fechasDalton := oquery.FieldbyName('fechasDalton').AsFloat;



    TotFiscais.sdoantResiduo := oquery.FieldbyName('sdoantResiduo').AsFloat;
    TotFiscais.vendasResiduo := oquery.FieldbyName('vendasResiduo').AsFloat;
    TotFiscais.vendasantResiduo :=
      oquery.FieldbyName('vendasantResiduo').AsFloat;
    TotFiscais.fechasResiduo := oquery.FieldbyName('fechasResiduo').AsFloat;

    TotFiscais.sdoantCatagem := oquery.FieldbyName('sdoantCatagem').AsFloat;
    TotFiscais.fechasCatagem := oquery.FieldbyName('fechasCatagem').AsFloat;


    TotFiscais.sdoantCatagemDalton :=
      oquery.FieldbyName('sdoantCatagemDalton').AsFloat;
    TotFiscais.fechasCatagemDalton :=
      oquery.FieldbyName('fechasCatagemDalton').AsFloat;





    result.AddObject(oquery.FieldbyName('DESCRICAO').asString,  TotFiscais);
    oquery.Next;

  End;

end;

{
Function TFrmDisponivel.PreenchaInfoSetores: TStrings;
var
  str, tprod, tsetor, tsetorant: string;
  sdoant, entregas, fechas, TotProducao, sdoDisp: double;
  ponto: Tpoint;
  TotProduto: TSetores;

  i, ind1, colunas, linhas: integer;
  qrPARCSdoFecha, qrPARCSdoProd, qrParcFecha, qrPARCPRODUCAO,
    QrItensFis: TAdoDataSet;
  oquery: TAdoDataSet;
  tsetor_modificado: string;
  acessoApi: AcessoAPiLista;
begin
  result := TStringList.Create;

  qrPARCSdoFecha := TAdoDataSet.Create(self);
  qrPARCSdoProd := TAdoDataSet.Create(self);
  qrParcFecha := TAdoDataSet.Create(self);
  qrPARCPRODUCAO := TAdoDataSet.Create(self);
  QrItensFis := TAdoDataSet.Create(self);

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  if (dmadofinan.UD_APIMODO) then
  begin
    acessoApi := AcessoAPiLista.Create;
  end;

  str := 'SELECT  produto.SETOR, SUM(Produto.QUANT_FR) as totMLSA, SUM(Produto.QUANT_PA) as totParc, '
    + ' SUM(Produto.QUANT_RI) as totRI FROM Produto WHERE ' +
    ' (produto.DATAP BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (produto.PROD = ''' + tprod + ''') ' +
    ' group by produto.Setor ' + ' order by  produto.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, qrProducao)
  else
    qrProducao := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrProducao);

  str := 'SELECT  produto.SETOR, SUM(Produto.QUANT_FR) as totMLSA, SUM(Produto.QUANT_PA) as totParc, '
    + ' SUM(Produto.QUANT_RI) as totRI FROM Produto WHERE ' +
    ' (produto.DATAP > CTOD(''' + Formatdatetime('mm/dd/yyyy', tdatault) +
    ''') ) AND ' + ' (produto.DATAP < CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') ) ' + ' and (produto.PROD = ''' + tprod + ''') ' +
    ' group by produto.Setor ' + ' order by  produto.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrProducaoAnterior)
  else
    QrProducaoAnterior := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrProducaoAnterior);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
    + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData2.date) +
    ''') ) ' + ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and (Segue.tipoprod = 1)' + ' group by Segue.Setor ' +
    ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueFino)
  else
    QrSegueFino := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrSegueFino);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA > CTOD(''' + Formatdatetime('mm/dd/yyyy',
    strtodate('31/03/2001')) + ''') ) AND ' + ' (segue.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (segue.PROD = ''' + tprod + ''') ' + ' and (Segue.tipoprod = 1)' +
    ' group by Segue.Setor ' + ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueFinoSdoAnt)
  else
    QrSegueFinoSdoAnt := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueFinoSdoAnt);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
    + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData2.date) +
    ''') ) ' + ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and (Segue.tipoprod = 11)' + ' group by Segue.Setor ' +
    ' order by  Segue.Setor ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueDalton)
  else
    QrSegueDalton := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueDalton);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA > CTOD(''' + Formatdatetime('mm/dd/yyyy',
    strtodate('31/03/2001')) + ''') ) AND ' + ' (segue.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (segue.PROD = ''' + tprod + ''') ' + ' and (Segue.tipoprod = 11)' +
    ' group by Segue.Setor ' + ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueDaltonSdoAnt)
  else
    QrSegueDaltonSdoAnt := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueDaltonSdoAnt);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
    + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData2.date) +
    ''') ) ' + ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and ((Segue.tipoprod = 4) or (Segue.tipoprod = 24) or (Segue.tipoprod = 33) ) '
    + ' group by Segue.Setor ' + ' order by  Segue.Setor ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueResiduo)
  else
    QrSegueResiduo := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueResiduo);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA > CTOD(''' + Formatdatetime('mm/dd/yyyy',
    strtodate('31/03/2001')) + ''') ) AND ' + ' (segue.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and ((Segue.tipoprod = 4) or (Segue.tipoprod = 24) or (Segue.tipoprod = 33) )'
    + ' group by Segue.Setor ' + ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueResiduoSdoAnt)
  else
    QrSegueResiduoSdoAnt := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueResiduoSdoAnt);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
    + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData2.date) +
    ''') ) ' + ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and (Segue.tipoprod = 10)' + ' group by Segue.Setor ' +
    ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueCatagem)
  else
    QrSegueCatagem := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueCatagem);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA > CTOD(''' + Formatdatetime('mm/dd/yyyy',
    strtodate('31/03/2001')) + ''') ) AND ' + ' (segue.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (segue.PROD = ''' + tprod + ''') ' + ' and (Segue.tipoprod = 10)' +
    ' group by Segue.Setor ' + ' order by  Segue.Setor ';

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueCatagemSdoAnt)
  else
    QrSegueCatagemSdoAnt := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueCatagemSdoAnt);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
    + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData2.date) +
    ''') ) ' + ' and (segue.PROD = ''' + tprod + ''') ' +
    ' and (Segue.tipoprod = 20)' + ' group by Segue.Setor ' +
    ' order by  Segue.Setor ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueCatagemDalton)
  else
    QrSegueCatagemDalton := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QrSegueCatagemDalton);

  str := 'SELECT  Segue.SETOR, SUM(Segue.QUANT) as totMLSA  FROM Segue WHERE ' +
    ' (segue.DATA > CTOD(''' + Formatdatetime('mm/dd/yyyy',
    strtodate('31/03/2001')) + ''') ) AND ' + ' (segue.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (segue.PROD = ''' + tprod + ''') ' + ' and (Segue.tipoprod = 20)' +
    ' group by Segue.Setor ' + ' order by  Segue.Setor ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrSegueCatagemSdoAntDalton)
  else
    QrSegueCatagemSdoAntDalton := DevolveQuery(str, dmadofinan.PATH_TRABALHO,
      '', QrSegueCatagemSdoAntDalton);

  /// parei aqui

  str := 'Select itens.E_ORIG as Setor , FORN_CLI,SUM(Itens.QUANT) as EntSetor FROM ITENSFIS.DBF Itens WHERE '
    + ' (itens.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (ITENS.CODIGOF LIKE ''122'') ' +
    ' and (ITENS.PROD = ''' + tprod + ''') ' +
    ' and ( (alltrim(FORN_CLI) = ''20'') or (alltrim(FORN_CLI) = ''21'') ) ' +
    ' GROUP BY ITENS.e_orig,FORN_CLI ' + ' order by  itens.E_ORIG ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, QrItensFis)
  else
    QrItensFis := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrItensFis);

  oquery := TAdoDataSet.Create(self);
  str := 'Select  e_orig ,FORN_CLI, ' +
    'SUM(Itens.KG) as EntSetor FROM NFE_LOTE.DBF Itens WHERE ' +
    ' (itens.DTA_EMI BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (ITENS.PROD = ''' + tprod + ''') ' +
    ' and (NFISCAL <> 9999999) ' +
    ' and ( (alltrim(FORN_CLI) = ''20'') or (alltrim(FORN_CLI) = ''21'') ) ' +
    ' GROUP BY e_orig,FORN_CLI ' + ' order by  E_ORIG ';
  if (dmadofinan.UD_APIMODO) then
    acessoApi.Add(str, oquery)
  else
    oquery := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', oquery);

  if (dmadofinan.UD_APIMODO) then
    acessoApi.Execute;

  while not oquery.eof do
  begin
    tsetor_modificado := oquery.FieldbyName('E_ORIG').asString;
    QrItensFis.Filter := '(FORN_CLI = ' +
      QUotedStr(oquery.FieldbyName('FORN_CLI').asString) + ') and ' +
      '(SETOR = ' + QUotedStr(tsetor_modificado) + ')';
    QrItensFis.Filtered := true;

    if (QrItensFis.RecordCount > 0) then
    begin
      QrItensFis.Edit;
      QrItensFis.FieldbyName('EntSetor').AsFloat :=
        QrItensFis.FieldbyName('EntSetor').AsFloat +
        oquery.FieldbyName('EntSetor').AsFloat;
      QrItensFis.Post;
    end
    else
    begin
      QrItensFis.Insert;
      QrItensFis.FieldbyName('FORN_CLI').asString :=
        oquery.FieldbyName('FORN_CLI').asString;
      QrItensFis.FieldbyName('SETOR').asString := tsetor_modificado;
      QrItensFis.FieldbyName('EntSetor').AsFloat :=
        oquery.FieldbyName('EntSetor').AsFloat;
      QrItensFis.Post;
    end;
    oquery.Next;
  end;

  oquery.Destroy;
  QrItensFis.Filtered := false;

  str := 'SELECT  FECHA.SETOR , SUM(Fecha.QUANT) as ParcFecha FROM PFECHA.DBF Fecha WHERE '
    + ' (fecha.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (fecha.PROD = ''' + tprod + ''') ' +
    ' and (alltrim(fecha.FIRMA) = ''01'') ' + ' GROUP BY FECHA.SETOR ' +
    ' order by  FECHA.SETOR  ';

  qrFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrFecha);

  str := 'SELECT  FECHA.SETOR , SUM(Fecha.QUANT) as ParcFecha FROM PFECHA.DBF Fecha WHERE '
    + ' (fecha.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.date) + ''') ) ' + ' and (fecha.PROD = ''' + tprod + ''') ' +
    ' and (alltrim(fecha.FIRMA) <> ''01'') ' + ' GROUP BY FECHA.SETOR ' +
    ' order by  FECHA.SETOR  ';
  QrFechaTodos := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrFechaTodos);

  str := 'SELECT  FECHA.SETOR , SUM(Fecha.QUANT) as ParcFecha FROM PFECHA.DBF Fecha WHERE '
    + ' (fecha.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date) +
    ''') ) ' + ' and (fecha.PROD = ''' + tprod + ''') ' +
    ' GROUP BY FECHA.SETOR ' + ' order by  FECHA.SETOR  ';

  QrFechaAnterior := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    QrFechaAnterior);

  str := 'SELECT pfecha.SETOR,sum(pfecha.quant) as sdoQFecha, sum(pfecha.valor) as SdoVFecha FROM '
    + '  PFECHA   WHERE ' + '  (pfecha.data < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (pfecha.PROD = ''' + tprod + ''') ' + ' group by pfecha.setor';

  qrPARCSdoFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    qrPARCSdoFecha);

  str := 'Select  produto.setor,sum(produto.QUANT_PA) as sdoQPA,sum(produto.QUANT_RI) as sdoQRI, sum(produto.QUANT_FR) as sdoQ_FR from  '
    + '  PRODUTO   WHERE ' + '  (produto.DATAP < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (produto.PROD = ''' + tprod + ''') ' + ' group by produto.setor ' +
    ' HAVING  SUM(  produto.QUANT_RI + produto.QUANT_PA  ) <> 0 ';

  qrPARCSdoProd := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    qrPARCSdoProd);

  qrSetores.First;
  qrProducao.First;
  QrSegueFino.First;
  QrSegueDalton.First;

  while not(qrSetores.eof) do
  begin
    TotProduto := TSetores.Create;
    with TotProduto do
    begin
      Prod := 0.000;
      ProdEmpresa := 0.000;
      ProdParc := 0.000;
      ProdRI := 0.000;
      NFENT := 0.000;
      NFENT_FORA := 0.000;
      FechaMLSA := 0.000;
      FechaGeral := 0.000;
      ProducaoAnterior := 0.000;
      FechaAnterior := 0.000;
      ProdEmpresaAnt := 0.000;
      SDOPRODPARC := 0.000;
      SDOFECHAPARC := 0.000;

      ProdFino := 0.000;
      ProdFinoEmpresaAnt := 0.000;
      FechaMLSAFino := 0.000;

      ProdDalton := 0.000;
      ProdDaltonEmpresaAnt := 0.000;
      FechaMLSADalton := 0.000;

      ProdResiduo := 0.000;
      ProdResiduoEmpresaAnt := 0.000;
      FechaMLSAResiduo := 0.000;

      ProdCatagem := 0.000;
      ProdCatagemEmpresaAnt := 0.000;
      FechaMLSACatagem := 0.000;

    end;

    with qrProducao do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.Prod := FieldbyName('TotMlsa').AsFloat +
            FieldbyName('TotParc').AsFloat + FieldbyName('TotRI').AsFloat;
          TotProduto.ProdEmpresa := FieldbyName('TotMlsa').AsFloat;
          TotProduto.ProdParc := FieldbyName('TotParc').AsFloat +
            FieldbyName('TotRI').AsFloat;;
          TotProduto.ProdRI := 0;
        end;
        Next;
      end;
    end;

    with QrProducaoAnterior do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProducaoAnterior := FieldbyName('TotParc').AsFloat;
          // está incluido a RI
          TotProduto.ProdEmpresaAnt := FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;
    with QrSegueFino do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdFino := FieldbyName('TotMlsa').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueFinoSdoAnt do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdFinoEmpresaAnt := FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueDalton do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdDalton := FieldbyName('TotMlsa').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueDaltonSdoAnt do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdDaltonEmpresaAnt := FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueResiduo do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdResiduo := FieldbyName('TotMlsa').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueResiduoSdoAnt do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdResiduoEmpresaAnt := FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueCatagem do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdCatagem := FieldbyName('TotMlsa').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueCatagemSdoAnt do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdCatagemEmpresaAnt := FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueCatagemDalton do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdCatagemDalton := FieldbyName('TotMlsa').AsFloat;
        end;
        Next;
      end;
    end;

    with QrSegueCatagemSdoAntDalton do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.ProdCatagemEmpresaAntDalton :=
            FieldbyName('TotMLSA').AsFloat;
        end;
        Next;
      end;
    end;

    with qrPARCSdoProd do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.SDOPRODPARC := FieldbyName('sdoQPA').AsFloat +
            FieldbyName('sdoQRI').AsFloat; // está incluido a RI
        end;
        Next;
      end;
    end;

    with qrPARCSdoFecha do
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.SDOFECHAPARC := FieldbyName('sdoQFecha').AsFloat;
          // está incluido a RI
        end;
        Next;
      end;
    end;

    with qrFecha do
    // só os fechas dos parceiros transferidos p/ MLSA no período
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.FechaMLSA := qrFecha.FieldbyName('ParcFecha').AsFloat;
        end;
        Next;
      end;
    end;

    with QrFechaTodos do
    // todos os fechas dos parceiros excluindo os feitos à mlsa no Periodo
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.FechaGeral := QrFechaTodos.FieldbyName
            ('ParcFecha').AsFloat;
        end;
        Next;
      end;
    end;

    with QrFechaAnterior do
    // todos os fechas do parceino no passado (inclusive `a MLSA)
    begin
      while (not eof) and (FieldbyName('SETOR').asString <=
        qrSetores.FieldbyName('COD').asString) do
      begin
        if FieldbyName('SETOR').asString = qrSetores.FieldbyName('COD').asString
        then
        begin
          TotProduto.FechaAnterior := QrFechaAnterior.FieldbyName
            ('ParcFecha').AsFloat;

        end;
        Next;
      end;
    end;

    with QrItensFis do
    begin
      First;
      while (not eof) do
      begin
        tsetor := '';

        tsetorant := FieldbyName('SETOR').asString;
        if trim(copy(tsetorant, 5, 4)) <> '' then
          if trim(copy(tsetorant, 7, 2)) <> '' then
            tsetor := trim(copy(tsetorant, 7, 2))
          else
            tsetor := trim(copy(tsetorant, 5, 2))
        else
          tsetor := trim(copy(tsetorant, 1, 4));

        if tsetor = '' then
        begin
          Next;
          continue;
        end;
        if tsetor = '5' then
          tsetorant := tsetor;

        if strtoint(tsetor) <
          strtoint(trim(qrSetores.FieldbyName('COD').asString)) then
        begin
          Next;
          continue;
        end;
        if strtoint(tsetor) = strtoint
          (trim(qrSetores.FieldbyName('COD').asString)) then

        begin
          if trim(FieldbyName('FORN_CLI').asString) = '20' then
            TotProduto.NFENT := FieldbyName('EntSetor').AsFloat
          else
            TotProduto.NFENT_FORA := FieldbyName('EntSetor').AsFloat;
        end;
        Next;
      end;

    end;

    with TotProduto do
    begin
      if ((Prod = 0.000) and (ProdEmpresa = 0.000) and (ProdParc = 0.000) and
        (ProdRI = 0.000) and (NFENT = 0.000) and (NFENT_FORA = 0.000) and
        (FechaMLSA = 0.000) and (FechaGeral = 0.000) and
        (ProducaoAnterior = 0.000) and (FechaAnterior = 0.000) and
        (ProdEmpresa = 0.000) and (ProdEmpresaAnt = 0.000)) then
      begin
        Free;
        qrSetores.Next;
        continue;
      end;
    end;

    result.AddObject(qrSetores.FieldbyName('Descricao').asString, TotProduto);
    qrSetores.Next;
  end;

end;
 }
function TFrmDisponivel.PreenchaInfoSetores_APIMODE: TStrings;
var
  oJson: TJsonArray;
  oquery: TAdoDataSet;
  TotProduto: TSetores;
begin
  //  Pega os valores pelo segue
   result := TStringList.Create;
  oJson := TJsonArray.Create;
  oJson.Add('Inicio=' + Formatdatetime('yyyy-mm-dd', dtData1.date));
  oJson.Add('Fim=' + Formatdatetime('yyyy-mm-dd', dtData2.date));
  oJson.Add('PROD=' + '  1');
  oJson.Add('sp_numero=212'); //[dbo].[relatorio.sp_Disponivel_InfoSetores]
  oquery := TAdoDataSet.Create(self);
  oquery := Devolve_SP_SIMPLES(oJson, oquery);
  While not oquery.eof do
  Begin
    TotProduto := TSetores.Create;
    with TotProduto do
    begin
      Prod := oquery.FieldbyName('Prod').AsFloat;
      ProdEmpresa := oquery.FieldbyName('ProdEmpresa').AsFloat;
      ProdParc := oquery.FieldbyName('ProdParc').AsFloat;
      ProdRI := oquery.FieldbyName('ProdRI').AsFloat;
      NFENT := oquery.FieldbyName('NFENT').AsFloat;
      NFENT_FORA := oquery.FieldbyName('NFENT_FORA').AsFloat;
      FechaMLSA := oquery.FieldbyName('FechaMLSA').AsFloat;
      FechaGeral := oquery.FieldbyName('FechaGeral').AsFloat;
      ProducaoAnterior := oquery.FieldbyName('ProducaoAnterior').AsFloat;
      FechaAnterior := oquery.FieldbyName('FechaAnterior').AsFloat;
      ProdEmpresaAnt := oquery.FieldbyName('ProdEmpresaAnt').AsFloat;
      SDOPRODPARC := oquery.FieldbyName('SDOPRODPARC').AsFloat;
      SDOFECHAPARC := oquery.FieldbyName('SDOFECHAPARC').AsFloat;

      ProdFino := oquery.FieldbyName('ProdFino').AsFloat;
      ProdFinoEmpresaAnt := oquery.FieldbyName('ProdFinoEmpresaAnt').AsFloat;
      FechaMLSAFino := oquery.FieldbyName('FechaMLSAFino').AsFloat;

      ProdDalton := oquery.FieldbyName('ProdDalton').AsFloat;
      ProdDaltonEmpresaAnt := oquery.FieldbyName
        ('ProdDaltonEmpresaAnt').AsFloat;
      FechaMLSADalton := oquery.FieldbyName('FechaMLSADalton').AsFloat;

      ProdResiduo := oquery.FieldbyName('ProdResiduo').AsFloat;
      ProdResiduoEmpresaAnt := oquery.FieldbyName
        ('ProdResiduoEmpresaAnt').AsFloat;
      FechaMLSAResiduo := oquery.FieldbyName('FechaMLSAResiduo').AsFloat;

      ProdCatagem := oquery.FieldbyName('ProdCatagem').AsFloat;
      ProdCatagemEmpresaAnt := oquery.FieldbyName
        ('ProdCatagemEmpresaAnt').AsFloat;
      FechaMLSACatagem := oquery.FieldbyName('FechaMLSACatagem').AsFloat;

      ProdCatagemDalton := oquery.FieldbyName('ProdCatagemDalton').AsFloat;
      ProdCatagemEmpresaAntDalton := oquery.FieldbyName('ProdCatagemEmpresaAntDalton').AsFloat;





    end;
    result.AddObject(oquery.FieldbyName('DESCRICAO').asString, TotProduto);
    oquery.Next;

  end;

end;

procedure TFrmDisponivel.sbBotaoOkClick(Sender: TObject);
var
  testab, tprod: string;
  ponto: Tpoint;
  TotProduto: TObjSoma;
  // TotProdFino : TObjSoma;

  objSoma: TObjSoma;
  i, ind1, colunas, linhas: integer;
  velhoCursor: TCursor;

  guarde: NovoObj;
  ano, mes, dia: Word;
  ListaSetores, ListaFiscais: TStrings;

begin

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  if odisponivel <> nil then
    odisponivel.Destroy;
  odisponivel := TAdoFiltroEspecial.Create(self);

  Preencha_NovoDisp;

  odisponivel.oTable := QrNovoDisp;
  odisponivel.oTable.Name := 'NovoDisp';
  odisponivel.DbGrid := DBGNovoDisp;
  dsNovoDisp.DataSet := odisponivel.oTable;
  odisponivel.DbGrid.DataSource := dsNovoDisp;
  with odisponivel do
  begin
    Campos.AddValores('DESCRICAO', 'Descricao ', 25, false, 0);
    Campos.AddValores('SDOANT', 'Saldo Anterior', 12, true, 0);
    Campos.AddValores('ENTRADAS', 'ENTRADAS ', 12, true, 0);
    Campos.AddValores('SAIDAS', 'Saidas', 12, true, 0);
    Campos.AddValores('SDOATUAL', 'Saldo Atual ', 12, true, 0);

  end;
  odisponivel.sbTotal := sbNovoDisp;

  odisponivel.ConfigureDBGrid;

  with odisponivel do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  with odisponivel do
  begin
    oTable.First;
    while not oTable.eof do
    begin
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
          Campos.Total[i] := Campos.Total[i] + oTable.FieldbyName
            (Campos.Strings[i]).AsFloat;
      end;
      oTable.Next;
    end;
    oTable.First;
    odisponivel.ColocaTotal;

  end;

  try
    TotProduto := TObjSoma.Create;

    TotProduto.sdoant := 0.00;
    TotProduto.entregas := 0.00;
    TotProduto.fechas := 0.00;
    TotProduto.entradas := 0.00;
    TotProduto.saidas := 0.00;

    TotProduto.sdoAtual := 0.00;
    TotProduto.sdoant_orig := 0.00;

    TotProduto.sdoantfino := 0.00;
    TotProduto.fechasfino := 0.00;
    TotProduto.vendasant := 0.00;
    TotProduto.vendas := 0.00;
    TotProduto.vendasantfino := 0.00;
    TotProduto.vendasfino := 0.00;

    TotProduto.sdoantDalton := 0.00;
    TotProduto.fechasDalton := 0.00;
    TotProduto.vendasantDalton := 0.00;
    TotProduto.vendasDalton := 0.00;

    TotProduto.sdoantResiduo := 0.00;
    TotProduto.fechasResiduo := 0.00;
    TotProduto.vendasant := 0.00;
    TotProduto.vendas := 0.00;
    TotProduto.vendasantResiduo := 0.00;
    TotProduto.vendasResiduo := 0.00;

    TotProduto.sdoantCatagem := 0.00;
    TotProduto.fechasCatagem := 0.00;
    TotProduto.sdoantCatagemDalton := 0.00;
    TotProduto.fechasCatagemDalton := 0.00;

    // TotProduto.vendasantCatagem := 0.00;
    // TotProduto.vendasCatagem := 0.00;

    if dmadofinan.UD_APIMODO then
       ListaFiscais := PreenchaInfoFiscais_APIMODE;
    { 2024
    ELSE
        ListaFiscais := PreenchaInfoFiscais;
     }
    sgSetores.visible := false;
    sbTotSetores.visible := false;

    with sgBalancoFis do
    begin
      visible := false;
      Enabled := false;
      sbTotais.visible := false;
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := 4 + 2 + 2;
      // data ,produto, entrega, fecha,entradas,saidas, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      RowCount := 2;
      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;
      Cells[colunas, linhas] := 'Firma';
      ColWidths[colunas] := 25 * ponto.x;
      inc(colunas, 1);

      Cells[colunas, linhas] := '     Sdo Ant';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      Cells[colunas, linhas] := '      Fechas';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      Cells[colunas, linhas] := '    Entregas';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      Cells[colunas, linhas] := 'Ent. Fiscais';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      Cells[colunas, linhas] := 'Sai. Fiscais';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      Cells[colunas, linhas] := '   Sdo Atual';
      ColWidths[colunas] := 12 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      inc(colunas, 1);

      for i := 2 to (ColCount - 1) do
        Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
          ColWidths[i], false);

      linhas := FixedRows;
      colunas := FixedCols;

      for i := 0 to (ListaFiscais.Count - 1) do
      begin
        if (RowCount - 1) < linhas then
          RowCount := linhas + 1;
        objSoma := TObjSoma(ListaFiscais.Objects[i]);
        with objSoma do
        begin
          Cells[1, linhas] := ListaFiscais[i];
          Cells[2, linhas] := completestring(Canvas,
            floattostrf(sdoant, ffnumber, 12, 2), ColWidths[2], false);
          if fechas <> 0.00 then
            Cells[3, linhas] := completestring(Canvas,
              floattostrf(fechas, ffnumber, 12, 2), ColWidths[2], false);
          if entregas <> 0.00 then
            Cells[4, linhas] := completestring(Canvas,
              floattostrf(entregas, ffnumber, 12, 2), ColWidths[2], false);
          if entradas <> 0.00 then
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(entradas, ffnumber, 12, 2), ColWidths[2], false);
          if saidas <> 0.00 then
            Cells[6, linhas] := completestring(Canvas,
              floattostrf(saidas, ffnumber, 12, 2), ColWidths[2], false);
          Cells[7, linhas] := completestring(Canvas,
            floattostrf(sdoAtual, ffnumber, 12, 2), ColWidths[2], false);
        end;
        with TotProduto do
        begin
          sdoant_orig := sdoant_orig + objSoma.sdoant_orig;
          sdoant := sdoant + objSoma.sdoant;
          entregas := entregas + objSoma.entregas;
          fechas := fechas + objSoma.fechas;
          entradas := entradas + objSoma.entradas;
          saidas := saidas + objSoma.saidas;
          vendasant := vendasant + objSoma.vendasant;
          vendas := vendas + objSoma.vendas;

          vendasantfino := vendasantfino + objSoma.vendasantfino;
          vendasfino := vendasfino + objSoma.vendasfino;
          fechasfino := fechasfino + objSoma.fechasfino;
          sdoantfino := sdoantfino + objSoma.sdoantfino;

          vendasantDalton := vendasantDalton + objSoma.vendasantDalton;
          vendasDalton := vendasDalton + objSoma.vendasDalton;
          fechasDalton := fechasDalton + objSoma.fechasDalton;
          sdoantDalton := sdoantDalton + objSoma.sdoantDalton;

          vendasantResiduo := vendasantResiduo + objSoma.vendasantResiduo;
          vendasResiduo := vendasResiduo + objSoma.vendasResiduo;
          fechasResiduo := fechasResiduo + objSoma.fechasResiduo;
          sdoantResiduo := sdoantResiduo + objSoma.sdoantResiduo;

          // vendasantCatagem := vendasantCatagem + objSoma.vendasantCatagem;
          // vendasCatagem := vendasCatagem + objSoma.vendasCatagem;
          fechasCatagem := fechasCatagem + objSoma.fechasCatagem;
          sdoantCatagem := sdoantCatagem + objSoma.sdoantCatagem;

          fechasCatagemDalton := fechasCatagemDalton +
            objSoma.fechasCatagemDalton;
          sdoantCatagemDalton := sdoantCatagemDalton +
            objSoma.sdoantCatagemDalton;

          // sdoAtual := objSoma.sdoatual;
        end;
        objSoma.Free;
        inc(linhas, 1);
      end;

      if dmadofinan.UD_APIMODO then
         ListaSetores := PreenchaInfoSetores_APIMODE;
      //ELSE
         // ListaSetores := PreenchaInfoSetores;
      ProcesseDisp(ListaSetores);
      ProcesseParcDisp(ListaSetores);
      // colocar aqui os fechas dos parceiros (o cacau disponibilizado p/ MLSA)

      ProcesseEmpresaDisp(ListaSetores, TotProduto);

      Width := 20;
      sbTotais.Left := Left;
      for i := 0 to (ColCount - 1) do
      begin
        Width := Width + ColWidths[i] + 1;
        if i < 2 then
        begin
          sbTotais.Left := sbTotais.Left + ColWidths[i] + 1;
        end;
      end;
      sbTotais.Top := Top + Height + 5;
      sbTotais.Width := 0;
      for i := 0 to (sbTotais.Panels.Count - 1) do
      begin
        sbTotais.Width := sbTotais.Width + ColWidths[2 + i] + 1;
        sbTotais.Panels.Items[i].Width := ColWidths[2 + i] + 1;
      end;
      sbTotais.Panels.Items[0].text := completestring(Canvas,
        floattostrf(TotProduto.sdoant, ffnumber, 12, 2), ColWidths[2], false);

      sbTotais.Panels.Items[1].text := completestring(Canvas,
        floattostrf(TotProduto.fechas, ffnumber, 12, 2), ColWidths[4], false);
      sbTotais.Panels.Items[2].text := completestring(Canvas,
        floattostrf(TotProduto.entregas, ffnumber, 12, 2), ColWidths[4], false);
      sbTotais.Panels.Items[3].text := completestring(Canvas,
        floattostrf(TotProduto.entradas, ffnumber, 12, 2), ColWidths[4], false);
      sbTotais.Panels.Items[4].text := completestring(Canvas,
        floattostrf(TotProduto.saidas, ffnumber, 12, 2), ColWidths[4], false);
      TotProduto.sdoAtual :=
        ((TotProduto.sdoant + TotProduto.entregas + TotProduto.entradas) -
        (TotProduto.fechas + TotProduto.saidas));
      sbTotais.Panels.Items[5].text := completestring(Canvas,
        floattostrf(TotProduto.sdoAtual, ffnumber, 12, 2), ColWidths[4], false);

      Enabled := true;
      // sbTotais.visible := true;
    end;

    //
    sgBalancoFis.visible := true;
    sbTotais.visible := true;
    sgSetores.visible := true;
    sbTotSetores.visible := true;

  finally
    Screen.Cursor := velhoCursor;
    if ListaSetores <> nil then
      for i := 0 to ListaSetores.Count - 1 do
      begin
        if ListaSetores.Objects[i] <> nil then
          TSetores(ListaSetores.Objects[i]).Free;
      end;

  end;
  ListaSetores.Free;
  ListaFiscais.Free;

end;

procedure TFrmDisponivel.ProcesseDisp(ListaSetores: TStrings);
var
  tprod: string;

  ponto: Tpoint;
  TotProduto, sdoProduto, sdoAgora: TSetores;

  i, ind1, colunas, linhas: integer;

begin

  sdoProduto := TSetores.Create;
  with sdoProduto do
  begin
    Prod := 0.00;
    ProdEmpresa := 0.00;
    ProdParc := 0.00;
    ProdRI := 0.00;
    NFENT := 0.00;
    NFENT_FORA := 0.00;
    FechaMLSA := 0.00;
    FechaGeral := 0.00;
  end;

  with sgSetores do
  begin
    Enabled := false;
    visible := false;
    sbTotSetores.visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := 6 + 2; // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Setores';
    ColWidths[colunas] := 25 * ponto.x;
    inc(colunas, 1);

    Cells[colunas, linhas] := ' TOTAL Prod.';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '  Parceiros';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '    Empresa';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    { Cells[colunas,linhas] := 'Rem.Invest.';
      ColWidths[colunas] := 12* ponto.x;  // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(Colunas,1); }

    Cells[colunas, linhas] := ' NF Entrada';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '#NF Entrada';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := 'Credito Emp';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    for i := 2 to (ColCount - 1) do
      Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
        ColWidths[i], false);

    linhas := FixedRows;
    colunas := FixedCols;

    for i := 0 to ListaSetores.Count - 1 do
    begin
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      Cells[1, linhas] := ListaSetores[i];
      TotProduto := TSetores(ListaSetores.Objects[i]);
      Cells[2, linhas] := completestring(Canvas, floattostrf(TotProduto.Prod,
        ffnumber, 12, 2), ColWidths[2], false);
      Cells[3, linhas] := completestring(Canvas,
        floattostrf(TotProduto.ProdParc, ffnumber, 12, 2), ColWidths[3], false);
      // Cells[4,linhas] := CompleteString(Canvas,floattostrf(TotProduto.ProdRI,ffnumber,12,2),ColWidths[4],false);
      Cells[4, linhas] := completestring(Canvas,
        floattostrf(TotProduto.ProdEmpresa, ffnumber, 12, 2),
        ColWidths[4], false);
      Cells[5, linhas] := completestring(Canvas,
        floattostrf(TotProduto.NFENT + TotProduto.NFENT_FORA, ffnumber, 12, 2),
        ColWidths[5], false);
      Cells[6, linhas] := completestring(Canvas,
        floattostrf((TotProduto.ProdEmpresa - (TotProduto.NFENT +
        TotProduto.NFENT_FORA)), ffnumber, 12, 2), ColWidths[6], false);
      Cells[7, linhas] := completestring(Canvas,
        floattostrf(TotProduto.FechaMLSA, ffnumber, 12, 2),
        ColWidths[7], false);
      with sdoProduto do
      begin
        Prod := Prod + TotProduto.Prod;
        ProdEmpresa := ProdEmpresa + TotProduto.ProdEmpresa;
        ProdParc := ProdParc + TotProduto.ProdParc;
        ProdRI := ProdRI + TotProduto.ProdRI;
        NFENT := NFENT + TotProduto.NFENT;
        NFENT_FORA := NFENT_FORA + TotProduto.NFENT_FORA;
        FechaMLSA := FechaMLSA + TotProduto.FechaMLSA;
        FechaGeral := FechaGeral + TotProduto.FechaGeral;
      end;
      inc(linhas, 1);
    end;
    Width := 20;

    sbTotSetores.Left := Left;
    for i := 0 to (ColCount - 1) do
    begin

      Width := Width + ColWidths[i] + 1;
      if i < 2 then
      begin
        sbTotSetores.Left := sbTotSetores.Left + ColWidths[i] + 1;
      end;

    end;
    sbTotSetores.Top := Top + Height + 5;
    sbTotSetores.Width := 0;
    for i := 0 to (sbTotSetores.Panels.Count - 1) do
    begin
      sbTotSetores.Panels.Items[i].Width := ColWidths[2 + i] + 1;
      sbTotSetores.Width := sbTotSetores.Width + ColWidths[2 + i] + 1;
    end;
    sbTotSetores.Panels.Items[0].text :=
      completestring(Canvas, floattostrf(sdoProduto.Prod, ffnumber, 12, 2),
      ColWidths[2], false);
    sbTotSetores.Panels.Items[1].text :=
      completestring(Canvas, floattostrf(sdoProduto.ProdParc, ffnumber, 12, 2),
      ColWidths[2], false);
    sbTotSetores.Panels.Items[2].text :=
      completestring(Canvas, floattostrf(sdoProduto.ProdEmpresa, ffnumber, 12,
      2), ColWidths[2], false);
    // sbTotSetores.Panels.Items[3].text := CompleteString(Canvas,floattostrf(SdoProduto.ProdRI,ffnumber,12,2),ColWidths[2],false);
    sbTotSetores.Panels.Items[3].text :=
      completestring(Canvas,
      floattostrf(sdoProduto.NFENT + sdoProduto.NFENT_FORA, ffnumber, 12, 2),
      ColWidths[2], false);
    sbTotSetores.Panels.Items[4].text :=
      completestring(Canvas,
      floattostrf((sdoProduto.ProdEmpresa - (sdoProduto.NFENT +
      sdoProduto.NFENT_FORA)), ffnumber, 12, 2), ColWidths[2], false);
    sbTotSetores.Panels.Items[5].text :=
      completestring(Canvas, floattostrf(sdoProduto.FechaMLSA, ffnumber, 12, 2),
      ColWidths[2], false);

    Enabled := true;

  end;

end;

procedure TFrmDisponivel.ProcesseParcDisp(ListaSetores: TStrings);
var
  tprod: string;

  ponto: Tpoint;
  TotProduto, sdoProduto: TSetores;

  i, ind1, colunas, linhas: integer;

begin

  sdoProduto := TSetores.Create;

  with sdoProduto do
  begin
    Prod := 0.00;
    ProdEmpresa := 0.00;
    ProdParc := 0.00;
    ProdRI := 0.00;
    ProdEmpresaAnt := 0.000;
    NFENT := 0.00;
    NFENT_FORA := 0.00;
    FechaMLSA := 0.00;
    FechaGeral := 0.00;
    FechaAnterior := 0.00;
    ProducaoAnterior := 0.00;
  end;

  with sgParceiros do
  begin
    Enabled := false;
    visible := false;
    sbTotSetores.visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := 6 + 1; // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Setores';
    ColWidths[colunas] := 25 * ponto.x;
    inc(colunas, 1);

    Cells[colunas, linhas] := 'Sdo Anterior';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '    Entradas';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := 'Saida Vendas';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := 'SaidaEmpresa';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '   Sdo Atual';
    ColWidths[colunas] := 12 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    for i := 2 to (ColCount - 1) do
      Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
        ColWidths[i], false);

    linhas := FixedRows;
    colunas := FixedCols;

    for i := 0 to ListaSetores.Count - 1 do
    begin
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      Cells[1, linhas] := ListaSetores[i];
      TotProduto := TSetores(ListaSetores.Objects[i]);
      Cells[2, linhas] := completestring(Canvas,
        floattostrf((TotProduto.SDOPRODPARC - TotProduto.SDOFECHAPARC),
        ffnumber, 12, 2), ColWidths[2], false);
      Cells[3, linhas] := completestring(Canvas,
        floattostrf((TotProduto.ProdParc + TotProduto.ProdRI), ffnumber, 12, 2),
        ColWidths[3], false);
      Cells[4, linhas] := completestring(Canvas,
        floattostrf(TotProduto.FechaGeral, ffnumber, 12, 2),
        ColWidths[4], false);
      Cells[5, linhas] := completestring(Canvas,
        floattostrf(TotProduto.FechaMLSA, ffnumber, 12, 2),
        ColWidths[5], false);
      Cells[6, linhas] := completestring(Canvas,
        floattostrf(((TotProduto.SDOPRODPARC - TotProduto.SDOFECHAPARC) +
        (TotProduto.ProdParc + TotProduto.ProdRI) - (TotProduto.FechaGeral +
        TotProduto.FechaMLSA)), ffnumber, 12, 2), ColWidths[6], false);
      {
        CompleteString(Canvas,floattostrf( ((TotProduto.ProducaoAnterior-TotProduto.FechaAnterior) +
        (TotProduto.ProdParc + TotProduto.ProdRI) - (TotProduto.FechaGeral + totProduto.FechaMLSA) )
        ,ffnumber,12,2),ColWidths[6],false);
      }
      //
      with sdoProduto do
      begin
        Prod := Prod + TotProduto.Prod;
        ProdEmpresa := ProdEmpresa + TotProduto.ProdEmpresa;
        ProdParc := ProdParc + TotProduto.ProdParc;
        ProdRI := ProdRI + TotProduto.ProdRI;
        FechaMLSA := FechaMLSA + TotProduto.FechaMLSA;
        FechaGeral := FechaGeral + TotProduto.FechaGeral;
        // FechaAnterior := FechaAnterior + TotProduto.FechaAnterior;
        FechaAnterior := FechaAnterior + TotProduto.SDOFECHAPARC;
        // ProducaoAnterior := ProducaoAnterior + TotProduto.ProducaoAnterior;
        ProducaoAnterior := ProducaoAnterior + TotProduto.SDOPRODPARC;
      end;
      inc(linhas, 1);
    end;
    Width := 20;

    sbTotalParc.Left := Left;
    for i := 0 to (ColCount - 1) do
    begin

      Width := Width + ColWidths[i] + 1;
      if i < 2 then
      begin
        sbTotalParc.Left := sbTotalParc.Left + ColWidths[i] + 1;
      end;

    end;
    sbTotalParc.Top := Top + Height + 5;
    sbTotalParc.Width := 0;
    for i := 0 to (sbTotalParc.Panels.Count - 1) do
    begin
      sbTotalParc.Panels.Items[i].Width := ColWidths[2 + i] + 1;
      sbTotalParc.Width := sbTotalParc.Width + ColWidths[2 + i] + 1;

    end;
    sbTotalParc.Panels.Items[0].text :=
      completestring(Canvas,
      floattostrf((sdoProduto.ProducaoAnterior - sdoProduto.FechaAnterior),
      ffnumber, 12, 2), ColWidths[2], false);
    sbTotalParc.Panels.Items[1].text :=
      completestring(Canvas,
      floattostrf((sdoProduto.ProdParc + sdoProduto.ProdRI), ffnumber, 12, 2),
      ColWidths[3], false);
    sbTotalParc.Panels.Items[2].text :=
      completestring(Canvas, floattostrf(sdoProduto.FechaGeral, ffnumber, 12,
      2), ColWidths[4], false);
    sbTotalParc.Panels.Items[3].text :=
      completestring(Canvas, floattostrf(sdoProduto.FechaMLSA, ffnumber, 12, 2),
      ColWidths[5], false);
    sbTotalParc.Panels.Items[4].text :=
      completestring(Canvas,
      floattostrf(((sdoProduto.ProducaoAnterior - sdoProduto.FechaAnterior) +
      (sdoProduto.ProdParc + sdoProduto.ProdRI) - (sdoProduto.FechaGeral +
      sdoProduto.FechaMLSA)), ffnumber, 12, 2), ColWidths[6], false);

    sbTotalParc.visible := true;
    Enabled := true;
    visible := true;
  end;

end;

procedure TFrmDisponivel.ProcesseEmpresaDisp(ListaSetores: TStrings;
  TotEmpresa: TObjSoma);
var
  tprod: string;

  ponto: Tpoint;
  TotProduto, sdoProduto: TSetores;

  i, ind1, colunas, linhas: integer;
  sdoant, vendas, producao, sdoAtual: double;
  sdoantfino, vendasfino, producaofino, sdoatualfino: double;
  sdoantResiduo, vendasResiduo, producaoResiduo, sdoatualResiduo: double;

  sdoantCatagem, vendasCatagem, producaoCatagem, sdoatualCatagem: double;
  sdoantCatagemDalton, vendasCatagemDalton, producaoCatagemDalton,
    sdoatualCatagemDalton: double;

  sdoantDalton, vendasDalton, producaoDalton, sdoatualDalton: double;

  creditoparc, creditoparcant, fechasParcMlsaanterior: double;

  QrMLSAParcFechaAnt: TAdoDataSet;
  str: string;

  sdoantBulk, vendasBulk, producaoBulk, sdoatualBulk: double;

begin

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;
  QrMLSAParcFechaAnt := TAdoDataSet.Create(self);
  str := 'SELECT  SUM(Fecha.QUANT) as MLSAPARC ' +
    ' FROM PFECHA.DBF Fecha  where ' + ' (fecha.DATA < CTOD(''' +
    Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') ) ' +
    ' and (fecha.PROD = ''' + tprod + ''') ' +
    ' and (alltrim(fecha.FIRMA) = ''01'') ';
  QrMLSAParcFechaAnt := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    QrMLSAParcFechaAnt);

  fechasParcMlsaanterior :=
     QrMLSAParcFechaAnt.FieldbyName('MLSAPARC').AsFloat;



  // colocar aqui os fechas dos parceiros (o cacau disponibilizado p/ MLSA)
  // totProduto.sdoAtual := FechasAnterior;
  // ProcesseEmpresaDisp(ListaSetores,TotProduto);

  sdoProduto := TSetores.Create;
  with sdoProduto do
  begin
    Prod := 0.00;
    ProdEmpresa := 0.00;
    ProdParc := 0.00;
    ProdRI := 0.00;
    ProdEmpresaAnt := 0.000;
    NFENT := 0.00;
    NFENT_FORA := 0.00;
    FechaMLSA := 0.00;
    FechaGeral := 0.00;
    FechaAnterior := 0.00;
    ProducaoAnterior := 0.00;

    ProdFino := 0.00;
    ProdFinoEmpresaAnt := 0.00;
    FechaMLSAFino := 0.00;

    ProdDalton := 0.00;
    ProdDaltonEmpresaAnt := 0.00;
    FechaMLSADalton := 0.00;

    ProdResiduo := 0.00;
    ProdResiduoEmpresaAnt := 0.00;
    FechaMLSAResiduo := 0.00;

    ProdCatagem := 0.00;
    ProdCatagemEmpresaAnt := 0.00;
    FechaMLSACatagem := 0.00;

    ProdCatagemDalton := 0.00;
    ProdCatagemEmpresaAntDalton := 0.00;
    FechaMLSACatagemDalton := 0.00;

  end;

  for i := 0 to ListaSetores.Count - 1 do
  begin
    TotProduto := TSetores(ListaSetores.Objects[i]);
    with sdoProduto do
    begin
      Prod := Prod + TotProduto.Prod;
      ProdEmpresa := ProdEmpresa + TotProduto.ProdEmpresa;
      ProdEmpresaAnt := ProdEmpresaAnt + TotProduto.ProdEmpresaAnt;
      ProdParc := ProdParc + TotProduto.ProdParc;
      ProdRI := ProdRI + TotProduto.ProdRI;
      FechaMLSA := FechaMLSA + TotProduto.FechaMLSA;
      FechaGeral := FechaGeral + TotProduto.FechaGeral;
      FechaAnterior := FechaAnterior + TotProduto.FechaAnterior;

      ProducaoAnterior := ProducaoAnterior + TotProduto.ProducaoAnterior;

      ProdFino := ProdFino + TotProduto.ProdFino;
      ProdFinoEmpresaAnt := ProdFinoEmpresaAnt + TotProduto.ProdFinoEmpresaAnt;

      ProdDalton := ProdDalton + TotProduto.ProdDalton;
      ProdDaltonEmpresaAnt := ProdDaltonEmpresaAnt +
        TotProduto.ProdDaltonEmpresaAnt;

      ProdResiduo := ProdResiduo + TotProduto.ProdResiduo;
      ProdResiduoEmpresaAnt := ProdResiduoEmpresaAnt +
        TotProduto.ProdResiduoEmpresaAnt;

      ProdCatagem := ProdCatagem + TotProduto.ProdCatagem;
      ProdCatagemEmpresaAnt := ProdCatagemEmpresaAnt +
        TotProduto.ProdCatagemEmpresaAnt;

      ProdCatagemDalton := ProdCatagemDalton + TotProduto.ProdCatagemDalton;
      ProdCatagemEmpresaAntDalton := ProdCatagemEmpresaAntDalton +
        TotProduto.ProdCatagemEmpresaAntDalton;

    end;
  end;

  sdoant := (sdoProduto.ProdEmpresaAnt + TotEmpresa.sdoant_orig);
  // é o valor dos fechas transferidos dos parceiros
  creditoparcant := sdoProduto.ProducaoAnterior - sdoProduto.FechaAnterior;

  sdoant := sdoant - TotEmpresa.vendasant + fechasParcMlsaanterior;
  // + creditoparcant;  //é o valor dos fechas transferidos dos parceiros

  vendas := TotEmpresa.vendas;

  producao := sdoProduto.ProdEmpresa + sdoProduto.FechaMLSA;
  // + SdoProduto.FechaMLSA + creditoparc;

  sdoAtual := sdoant + producao - vendas;

  sdoantfino := sdoProduto.ProdFinoEmpresaAnt;

  sdoantfino := sdoantfino - TotEmpresa.vendasantfino;
  vendasfino := TotEmpresa.vendasfino;
  producaofino := sdoProduto.ProdFino + sdoProduto.FechaMLSAFino;
  sdoatualfino := sdoantfino + producaofino - vendasfino;

  sdoantDalton := sdoProduto.ProdDaltonEmpresaAnt;

  sdoantDalton := sdoantDalton - TotEmpresa.vendasantDalton;
  vendasDalton := TotEmpresa.vendasDalton;
  producaoDalton := sdoProduto.ProdDalton + sdoProduto.FechaMLSADalton;
  sdoatualDalton := sdoantDalton + producaoDalton - vendasDalton;

  sdoantResiduo := sdoProduto.ProdResiduoEmpresaAnt;

  sdoantResiduo := sdoantResiduo - TotEmpresa.vendasantResiduo;
  vendasResiduo := TotEmpresa.vendasResiduo;
  producaoResiduo := sdoProduto.ProdResiduo + sdoProduto.FechaMLSAResiduo;
  sdoatualResiduo := sdoantResiduo + producaoResiduo - vendasResiduo;

  //
  sdoantCatagem := sdoProduto.ProdCatagemEmpresaAnt;

  producaoCatagem := sdoProduto.ProdCatagem + sdoProduto.FechaMLSACatagem;
  sdoatualCatagem := sdoantCatagem + producaoCatagem; // - vendasCatagem;

  sdoantCatagemDalton := sdoProduto.ProdCatagemEmpresaAntDalton;

  producaoCatagemDalton := sdoProduto.ProdCatagemDalton +
    sdoProduto.FechaMLSACatagemDalton;
  sdoatualCatagemDalton := sdoantCatagemDalton + producaoCatagemDalton; //



  // sdoatual := sdoatual + sdoatualDalton+ sdoatualCatagemDalton;

  with sgEmpresa do
  begin
    Enabled := false;
    visible := false;
    sbTotSetores.visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := 6 + 1; // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2 + 1; // fino
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    Cells[colunas, linhas] := 'Descricao';
    ColWidths[colunas] := 25 * ponto.x;
    inc(colunas, 1);

    Cells[colunas, linhas] := 'Sdo Anterior';
    ColWidths[colunas] := 14 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '    Entradas';
    ColWidths[colunas] := 14 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '     Saidas';
    ColWidths[colunas] := 14 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    Cells[colunas, linhas] := '   Sdo Atual';
    ColWidths[colunas] := 14 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    inc(colunas, 1);

    for i := 2 to (ColCount - 1) do
      Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
        ColWidths[i], false);

    linhas := FixedRows;
    colunas := FixedCols;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Contratos Cacau Bulk ';

    sdoantBulk := sdoant - sdoantResiduo - sdoantfino - sdoantCatagem -
      sdoantDalton - sdoantCatagemDalton;
    producaoBulk := producao - producaoResiduo - producaofino - producaoCatagem
      - producaoDalton - producaoCatagemDalton;
    vendasBulk := vendas - vendasResiduo - vendasfino - vendasCatagem -
      vendasDalton - vendasCatagemDalton;
    sdoatualBulk := sdoAtual - sdoatualResiduo - sdoatualfino - sdoatualCatagem
      - sdoatualDalton - sdoatualCatagemDalton;

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantBulk, ffnumber,
      14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producaoBulk,
      ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasBulk, ffnumber,
      14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoatualBulk,
      ffnumber, 14, 2), ColWidths[5], false);

    linhas := linhas + 1;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Contratos Cacau Fino ';

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantfino, ffnumber,
      14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producaofino,
      ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasfino, ffnumber,
      14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoatualfino,
      ffnumber, 14, 2), ColWidths[5], false);
    linhas := linhas + 1;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Cacau Fino em Processo';

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantCatagem,
      ffnumber, 14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producaoCatagem,
      ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasCatagem,
      ffnumber, 14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoatualCatagem,
      ffnumber, 14, 2), ColWidths[5], false);
    linhas := linhas + 1;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Contratos Cacau Dalton ';

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantDalton,
      ffnumber, 14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producaoDalton,
      ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasDalton,
      ffnumber, 14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoatualDalton,
      ffnumber, 14, 2), ColWidths[5], false);
    linhas := linhas + 1;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Cacau Dalton em Processo';

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantCatagemDalton,
      ffnumber, 14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas,
      floattostrf(producaoCatagemDalton, ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasCatagemDalton,
      ffnumber, 14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas,
      floattostrf(sdoatualCatagemDalton, ffnumber, 14, 2), ColWidths[5], false);
    linhas := linhas + 1;

    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'Resíduos Cacau (Pó) ';

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoantResiduo,
      ffnumber, 14, 2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producaoResiduo,
      ffnumber, 14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendasResiduo,
      ffnumber, 14, 2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoatualResiduo,
      ffnumber, 14, 2), ColWidths[5], false);
    linhas := linhas + 1;
    if (RowCount - 1) < linhas then
      RowCount := linhas + 1;
    Cells[1, linhas] := 'TOTAIS da  Empresa ';

    // soma os agregados...
    { sdoant := sdoant + sdoantCatagemDalton + sdoantDalton;
      producao := producao + producaoDalton + producaoCatagemDalton;
      vendas := vendas + vendasDalton;

      sdoAtual := sdoant + producao - vendas; }

    Cells[2, linhas] := completestring(Canvas, floattostrf(sdoant, ffnumber, 14,
      2), ColWidths[2], false);
    Cells[3, linhas] := completestring(Canvas, floattostrf(producao, ffnumber,
      14, 2), ColWidths[3], false);
    Cells[4, linhas] := completestring(Canvas, floattostrf(vendas, ffnumber, 14,
      2), ColWidths[4], false);
    Cells[5, linhas] := completestring(Canvas, floattostrf(sdoAtual, ffnumber,
      14, 2), ColWidths[5], false);

    linhas := linhas + 1;

    Width := 20;

    for i := 0 to (ColCount - 1) do
    begin

      Width := Width + ColWidths[i] + 1;

    end;
    Enabled := true;
    visible := true;
  end;

end;

procedure TFrmDisponivel.TabSheet2Enter(Sender: TObject);
begin
  // if sgSetores.RowCount < 3 then

end;

procedure TFrmDisponivel.dtData2Change(Sender: TObject);
begin
  with Sender as TDateTimePicker do
    dtData1.MaxDate := DateTime;
end;


procedure TFrmDisponivel.dtData1Change(Sender: TObject);
begin
  with Sender as TDateTimePicker do
    dtData2.MinDate := DateTime;

end;

procedure TFrmDisponivel.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TFrmDisponivel.Crietabela_NovoDisp;
begin
  if (QrNovoDisp <> nil) then
    QrNovoDisp.Destroy;

  QrNovoDisp := TAdoDataSet.Create(self);
  with QrNovoDisp do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftString;
      size := 25;
    end;

    { with FieldDefs.AddFieldDef do
      begin
      Name := 'APRONTE';
      DataType := ftDate;
      end; }

    with FieldDefs.AddFieldDef do
    begin
      Name := 'SDOANT';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ENTRADAS';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'SAIDAS';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'SDOATUAL';
      DataType := ftFloat;
    end;
  end;

  QrNovoDisp.CreateDataSet;

end;

procedure TFrmDisponivel.Preencha_NovoDisp;
var
  oquery, qrFechaPArc, ovendaant, ovenda, ofirma: TAdoDataSet;
  tprod: string;
  str: string;
  oJson : TJsonArray;
begin
  if dmadofinan.UD_APIMODO then
  begin
    if (QrNovoDisp <> nil) then
        QrNovoDisp.Destroy;
     QrNovoDisp := TAdoDataSet.Create(self);
     oJson := TJsonArray.Create;
     oJson.Add('Inicio=' + Formatdatetime('yyyy-mm-dd', dtData1.date));
     oJson.Add('Fim=' + Formatdatetime('yyyy-mm-dd', dtData2.date));
     oJson.Add('PROD=' + '  1');
     oJson.Add('sp_numero=211');
     QrNovoDisp := Devolve_SP_SIMPLES(oJson, QrNovoDisp);

     exit;

  end;
  {
  Crietabela_NovoDisp();
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Contratos Cacau Bulk ';
  QrNovoDisp.Post;
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Contratos Cacau Fino ';
  QrNovoDisp.Post;
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Cacau Fino em Processo';
  QrNovoDisp.Post;
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Cacau Dalton';
  QrNovoDisp.Post;
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Cacau Dalton em Processo';
  QrNovoDisp.Post;
  QrNovoDisp.Insert;
  QrNovoDisp.FieldbyName('DESCRICAO').asString := 'Resíduos Cacau (Pó) ';
  QrNovoDisp.Post;

  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
  begin
    ShowMessage('Produto Não Selecionao');
    exit;
  end;

  try
    ovendaant := TAdoDataSet.Create(nil);
    ovenda := TAdoDataSet.Create(nil);
    ofirma := TAdoDataSet.Create(nil);
    ofirma := DevolveQuery('Select SUM(SDO_FIS) sdo_firma ' + ' FROM FIRMA ',
      dmadofinan.PATH_ESCRITOR, '', ofirma);

    str := 'SELECT SUM(iif(Vendas.PROD_TP =1,Vendas.quant,0 )) as Vendas_Fino,'
      + ' SUM(iif((Vendas.PROD_TP =0 ),' + 'Vendas.quant,0 )) as Vendas_BULK,' +
      'SUM(iif(Vendas.PROD_TP =11,Vendas.quant,0 )) as Vendas_DALTON,' +
      ' SUM(iif(Vendas.PROD_TP =4,Vendas.quant,0 )) as Vendas_PO' +
      ' FROM            Vendas, Firma ' +
      ' WHERE        Vendas.firma = Firma.contabil AND Vendas.data > Firma.ult_atual AND '
      + ' (VENDAS.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date) +
      ''') ) ' + ' and (VENDAS.PROD = ''' + tprod + ''' ) ';

    ovendaant := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ovendaant);

    str := 'SELECT      SUM(iif(Vendas.PROD_TP =1,Vendas.quant,0 )) as Vendas_Fino,'
      + ' SUM(iif(Vendas.PROD_TP =0,Vendas.quant,0 )) as Vendas_BULK,' +
      'SUM(iif(Vendas.PROD_TP =11,Vendas.quant,0 )) as Vendas_DALTON,' +
      ' SUM(iif(Vendas.PROD_TP =4,Vendas.quant,0 )) as Vendas_PO' +
      ' FROM  Vendas ' + ' where  (VENDAS.DATA BETWEEN  CTOD(''' +
      Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
      Formatdatetime('mm/dd/yyyy', dtData2.date) + ''') ) ' +
      ' and (VENDAS.PROD = ''' + tprod + ''' ) ';

    ovenda := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ovenda);

    // finally


    // end;

    // sdo anteriores entradas
    try
      oquery := TAdoDataSet.Create(nil);

      qrFechaPArc := TAdoDataSet.Create(nil);

      str := 'SELECT   SUM(Fecha.QUANT) as ParcFecha FROM PFECHA.DBF Fecha WHERE '
        + ' (fecha.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
        + ''') ) ' + ' and (fecha.PROD = ''' + tprod + ''') ' +
        ' and (alltrim(fecha.FIRMA) = ''01'') '; // + ' GROUP BY FECHA.SETOR ' +
      // ' order by  FECHA.SETOR  ';

      qrFechaPArc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        qrFechaPArc);

      str := ' SELECT SUM(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),quant_FR,0)) as bulk_kg,'
        + ' SUM(iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0)) as bulk_fino, '
        + ' SUM(iif((tipoprod = 1)or(tipoprod=11),MOFO,0)) as bulk_mofo, ' +

        ' SUM(iif((tipoprod = 1), (bom -mofo),0 )) as fino, ' +
        '  SUM(iif((tipoprod = 1),iif((bom+peq+po) =0 ,aprove,' +
        'iif(((bom+peq+po) < aprove ) and aprove > 0,' +
        '(aprove - (bom+peq+po)),0 )),0 ) ) as fn_catar , ' +

        ' SUM(iif((tipoprod = 1) or (tipoprod = 11), po ,0 )) as po, ' +
        '  SUM(iif((tipoprod = 11), (bom-mofo) ,0 )) as dalton,' +
        '  SUM(iif((tipoprod = 11),iif((bom+peq+po) =0 ,aprove,' +
        'iif(((bom+peq+po) < aprove ) and aprove > 0,' +
        '(aprove - (bom+peq+po)),0 )),0 ) ) as DLT_catar,  ' +
        ' SUM(iif((tipoprod = 0),PO,0)) as PO_BULK ' + ' FROM  produto WHERE ' +
        ' (produto.DATAP < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.date)
        + ''') ) ' + ' AND (produto.DATAP > CTOD(''' +
        Formatdatetime('mm/dd/yyyy', tdatault) + ''') ) ' +
        ' and (produto.PROD = ''' + tprod + ''') ';
      oquery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oquery);

     { QrNovoDisp.First;

      // //cacau bulk
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat := oquery.FieldbyName('BULK_KG')
        .AsFloat + oquery.FieldbyName('BULK_FINO').AsFloat +
        oquery.FieldbyName('BULK_MOFO').AsFloat - oquery.FieldbyName('PO_BULK')
        .AsFloat; // abati o pó do bulk

      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + qrFechaPArc.FieldbyName
        ('ParcFecha').AsFloat;

      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat - ovendaant.FieldbyName
        ('Vendas_Bulk').AsFloat;

      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat +
        ofirma.FieldbyName('SDO_FIRMA').AsFloat;

      QrNovoDisp.FieldbyName('SAIDAS').AsFloat :=
        ovenda.FieldbyName('Vendas_Bulk').AsFloat;

      QrNovoDisp.Post;
      // cacau fino
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        oquery.FieldbyName('FINO').AsFloat;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat - ovendaant.FieldbyName
        ('Vendas_Fino').AsFloat;
      QrNovoDisp.FieldbyName('SAIDAS').AsFloat :=
        ovenda.FieldbyName('Vendas_Fino').AsFloat;

      QrNovoDisp.Post;

      // cacau fino a catar
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        oquery.FieldbyName('FN_CATAR').AsFloat;
      QrNovoDisp.Post;

      // cacau dalton
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        oquery.FieldbyName('DALTON').AsFloat;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat - ovendaant.FieldbyName
        ('Vendas_Dalton').AsFloat;
      QrNovoDisp.FieldbyName('SAIDAS').AsFloat :=
        ovenda.FieldbyName('Vendas_Dalton').AsFloat;

      QrNovoDisp.Post;

      // cacau dalton a catar
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        oquery.FieldbyName('DLT_CATAR').AsFloat;
      QrNovoDisp.Post;

      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('SDOANT').AsFloat := oquery.FieldbyName('PO')
        .AsFloat + oquery.FieldbyName('PO_BULK').AsFloat;
      // acrescentei o pó do bulk
      QrNovoDisp.FieldbyName('SDOANT').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat - ovendaant.FieldbyName
        ('Vendas_Po').AsFloat;
      QrNovoDisp.FieldbyName('SAIDAS').AsFloat :=
        ovenda.FieldbyName('Vendas_Po').AsFloat;

      QrNovoDisp.Post;

      // end;

    finally
      qrFechaPArc.Destroy;
      oquery.Destroy;
    end;

    /// // entradas  e saldos
    try
      oquery := TAdoDataSet.Create(nil);

      qrFechaPArc := TAdoDataSet.Create(nil);

      str := 'SELECT   SUM(Fecha.QUANT) as ParcFecha FROM PFECHA.DBF Fecha WHERE '
        + ' (fecha.DATA BETWEEN  CTOD(''' + Formatdatetime('mm/dd/yyyy',
        dtData1.date) + ''') AND ' + ' CTOD(''' + Formatdatetime('mm/dd/yyyy',
        dtData2.date) + ''') ) ' + ' and (fecha.PROD = ''' + tprod + ''') ' +
        ' and (alltrim(fecha.FIRMA) = ''01'') '; // + ' GROUP BY FECHA.SETOR ' +
      // ' order by  FECHA.SETOR  ';

      qrFechaPArc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        qrFechaPArc);

      str := ' SELECT SUM(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),quant_FR,0)) as bulk_kg,'
        + ' SUM(iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0)) as bulk_fino, '
        + ' SUM(iif((tipoprod = 1)or(tipoprod=11),MOFO,0)) as bulk_mofo, ' +
        ' SUM(iif((tipoprod = 1), (bom-mofo) ,0 )) as fino,' +
        '  SUM(iif((tipoprod = 1),iif((bom+peq+po) =0 ,aprove,' +
        'iif(((bom+peq+po) < aprove ) and aprove > 0,' +
        '(aprove - (bom+peq+po)),0 )),0 ) ) as fn_catar , ' +
        ' SUM(iif((tipoprod = 1) or (tipoprod = 11), po ,0 )) as po, ' +
        '  SUM(iif((tipoprod = 11), (bom-mofo) ,0 )) as dalton,' +
        '  SUM(iif((tipoprod = 11),iif((bom+peq+po) =0 ,aprove,' +
        'iif(((bom+peq+po) < aprove ) and aprove > 0,' +
        '(aprove - (bom+peq+po)),0 )),0 ) ) as DLT_catar,  ' +
        ' SUM(iif((tipoprod = 0),PO,0)) as PO_BULK ' +
      // acrescentei o pó do bulk
        ' FROM  produto WHERE ' + ' (produto.DATAP BETWEEN  CTOD(''' +
        Formatdatetime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        Formatdatetime('mm/dd/yyyy', dtData2.date) + ''') ) ' +
        ' and (produto.PROD = ''' + tprod + ''') ';
      oquery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oquery);

     { QrNovoDisp.First;
      // //cacau bulk
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('BULK_KG').AsFloat + oquery.FieldbyName('BULK_FINO')
        .AsFloat + oquery.FieldbyName('BULK_MOFO').AsFloat -
        oquery.FieldbyName('PO_BULK').AsFloat;
      // as vendas do parceiro....
      // if (qrFechaPArc.RecordCount > 0) then
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        QrNovoDisp.FieldbyName('ENTRADAS').AsFloat + qrFechaPArc.FieldbyName
        ('ParcFecha').AsFloat;

      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;
      // cacau fino
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('FINO').AsFloat;

      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;

      // cacau fino a catar
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('FN_CATAR').AsFloat;
      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;

      // cacau dalton
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('DALTON').AsFloat;
      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;

      // cacau dalton a catar
      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('DLT_CATAR').AsFloat;
      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;

      QrNovoDisp.Next;
      QrNovoDisp.Edit;
      QrNovoDisp.FieldbyName('ENTRADAS').AsFloat :=
        oquery.FieldbyName('PO').AsFloat;
      QrNovoDisp.FieldbyName('SDOATUAL').AsFloat :=
        QrNovoDisp.FieldbyName('SDOANT').AsFloat + QrNovoDisp.FieldbyName
        ('ENTRADAS').AsFloat - QrNovoDisp.FieldbyName('SAIDAS').AsFloat;

      QrNovoDisp.Post;

      // end;

    finally
      qrFechaPArc.Destroy;
      oquery.Destroy;
    end;
  finally
    ofirma.Destroy;
    ovenda.Destroy;
    ovendaant.Destroy;
  end;}

end;

end.
