unit FVendasParceiro;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, Grids, DBGrids, StdCtrls, Mask, ExtCtrls, Buttons, funcoes_server,
  ComCtrls, ufuncoes, NumEdit, Menus, Data.Win.ADODB, funcoes_conversao;

// alterei o modelo a partir de out/2007

type
  TObjSoma = class(TObject)
    sdoant: double;
    debito: double;
    credito: double;
    sdoatual: double;
    sdoPassado: double;
    Producao: double;
    Vendas: double;
    Producao_Pa: double;
    Vendas_Pa: double;
    RI: double;
    Setor, Centro, codparc, ncontra: string;

  end;

  TfrmVendasParceiro = class(TForm)
    QrRECParc: TADODataSet;
    Panel1: TPanel;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
    qrProducao: TADODataSet;
    sbBotaoOk: TSpeedButton;
    QrFecha: TADODataSet;
    qrSdoProd: TADODataSet;
    qrSdoFecha: TADODataSet;
    dtData2: TDateTimePicker;
    Label4: TLabel;
    dtData1: TDateTimePicker;
    Label8: TLabel;
    qrSdoRECPARC: TADODataSet;
    qrSdoCCPARC: TADODataSet;
    QrCCPARC: TADODataSet;
    qrParc: TADODataSet;
    sbVendas: TSpeedButton;
    DsMestre: TDataSource;
    Panel2: TPanel;
    PageControl1: TPageControl;
    tsParc: TTabSheet;
    sbTotais: TStatusBar;
    SBCabecalho: TStatusBar;
    SpeedButton1: TSpeedButton;
    Label1: TLabel;
    cbProduto: TComboBox;
    QrTotContVend: TADODataSet;
    QrContratos: TADODataSet;
    qrPassadoFecha: TADODataSet;
    qrPassadoProd: TADODataSet;
    EditePreco: TEditNum;
    Label7: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    EditeContrato: TMaskEdit;
    EditeSafra: TMaskEdit;
    CbFirma: TComboBox;
    Label11: TLabel;
    QRPesqContrato: TADODataSet;
    sgParceiro: TStringGrid;
    EditEvENDAS: TEditNum;
    lbVendas: TLabel;
    Label3: TLabel;
    dtData3: TDateTimePicker;
    procedure cbSetoresChange(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure sgParceiroEnter(Sender: TObject);
    procedure sgParceiroExit(Sender: TObject);
    procedure sbImpClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbVendasClick(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure EditeContratoEnter(Sender: TObject);
    procedure sgParceiroGetEditText(Sender: TObject; ACol, ARow: Integer;
      var Value: String);
    procedure sgParceiroSetEditText(Sender: TObject; ACol, ARow: Integer;
      const Value: String);
    procedure sgParceiroGetEditMask(Sender: TObject; ACol, ARow: Integer;
      var Value: String);
    procedure sgParceiroSelectCell(Sender: TObject; ACol, ARow: Integer;
      var CanSelect: Boolean);
    procedure EditEvENDASExit(Sender: TObject);
    procedure dtData3Change(Sender: TObject);
    procedure CbFirmaChange(Sender: TObject);
    procedure Restrito1Click(Sender: TObject);

  private
    errodoquery: Boolean;
    ContratoVencimento: string;
    function TotaisProduto(tsetor, tcentro, tcodparc, ncontra: string;
      inicio, fim: TDate): TObjSoma;
    // function TotaisDinheiro(tsetor,tcentro:string;inicio,fim:TDate):TobjSoma;
    function PrecoProduto(tsafra, tprod, tcont: string): string;
    { Private declarations }
  public

    { Public declarations }
  end;

  TObjDoc = class(TObject)

    tDoc: string;
  end;

function ConvertaUnid(un_orig, un_dest: string; numero: double): double;

var
  frmVendasParceiro: TfrmVendasParceiro;

implementation

uses u_dmadofinan, fqrcc, fQrCCParc; // fQrCCParc;
{$R *.DFM}

procedure TfrmVendasParceiro.cbSetoresChange(Sender: TObject);
begin
  cbCentro.Text := '';
  cbCentro.Items.Clear;
end;

{
  qrRECPARC
  SELECT Pfecha.DATA, Pfecha.SAFRA, Pfecha.PROD, Pfecha.CONT, Pfecha.QUANT, Pfecha.VALOR, Pfecha.DOC, Pfecha.PRECO, Pfecha.FIRMA, Pfecha.GLEBA, Pfecha.SETOR, Contrato.DATA, Contrato.NCONTRA, Contrato.COD, Contrato.GLEBA, Contrato.INICIO, Contrato.FIM, Contrato.TIPO, Contrato.AREA, Contrato.CASAS
  FROM "PFECHA.DBF" Pfecha
  INNER JOIN ":DbCampo:CONTRATO.DBF" Contrato
  ON  (Contrato.GLEBA = Pfecha.GLEBA)
  WHERE   (Contrato.FIM >= Pfecha.DATA)
  AND  (Contrato.INICIO <= Pfecha.DATA)
  AND  (Contrato.INICIO > '01/01/2001')


  QRPARC
  SELECT Contrato.GLEBA, Glebas."DESC"
  FROM Glebas
  INNER JOIN "CONTRATO.DBF" Contrato
  ON  (Contrato.GLEBA = Glebas.COD)


  QRProducao
  SELECT Produto.SETOR, Produto.GLEBA, Produto.DATAE, SUM(  Produto.QUANT_RI + Produto.QUANT_PA  ), Catprod."DESC"
  FROM "PRODUTO.DBF" Produto
  INNER JOIN "CATPROD.DBF" Catprod
  ON  (Produto.PROD = Catprod.COD)
  GROUP BY Produto.SETOR, Produto.GLEBA, Produto.DATAE, Catprod."DESC"
  HAVING  SUM(  Produto.QUANT_PA + Produto.QUANT_RI  ) <> 0
  ORDER BY Produto.DATAE

}

procedure TfrmVendasParceiro.cbSetoresEnter(Sender: TObject);
var
  guarde: TObjDoc;
begin
  with cbSetores do
  begin
    if (Items.Count > 0) then
      EXIT;
    dmadofinan.AtualQuery('SETORES');
    with dmadofinan.QrSetores do
    begin
      first;
      while not eof do
      begin
        if (fieldbyName('DESC').isnull) then
        begin
          next;
          continue;
        end;
        guarde := TObjDoc.Create;
        guarde.tDoc := fieldbyName('COD').AsString;
        Items.AddObject(fieldbyName('COD').AsString + ' ' + fieldbyName('DESC')
          .AsString, guarde);
        next;
      end;
      close;
    end;
  end;

end;

procedure TfrmVendasParceiro.cbCentroEnter(Sender: TObject);
var
  guarde: TObjDoc;
  tsetor: string;
begin
  if cbSetores.ItemIndex = -1 then
  begin
    EXIT;
  end;

  with Sender as TComboBox do
  begin
    //if (Items.Count > 0) then
     // EXIT;
    Items.Clear;
    guarde := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]);
    tsetor := guarde.tDoc;
    dmadofinan.AtualQuery('GLEBAS');
    with dmadofinan.QrGlebas do
    begin
      Filter := 'SETOR = ''' + guarde.tDoc + '''';
      Filtered := true;
      while (not eof) and (fieldbyName('SETOR').AsString = tsetor) do
      begin
        if (fieldbyName('FIM').asDateTime > strtodate('01/01/1900')) then

        begin
          next;
          continue;
        end;
        guarde := TObjDoc.Create;
        guarde.tDoc := fieldbyName('COD').AsString;
        Items.AddObject(fieldbyName('COD').AsString + ' ' + fieldbyName('DESC')
          .AsString, guarde);
        next;
      end;
      Filtered := false;
    end;
  end;

end;

procedure TfrmVendasParceiro.sbBotaoOkClick(Sender: TObject);
var
  data1, data2: TDateTime;
  tsdo, tdeb, tcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;

  SomaParc: TObjSoma;
  TotProduto: TObjSoma;
  TotDinheiro: TObjSoma;
  TotResult: TObjSoma;

  tDoc, tsetor, tcentro, tproduto: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;

  str: string;

begin

  TotProduto := TObjSoma.Create;
  TotProduto.sdoant := 0.00;
  TotProduto.debito := 0.00;
  TotProduto.credito := 0.00;
  TotProduto.sdoatual := 0.00;

  TotDinheiro := TObjSoma.Create;
  TotDinheiro.sdoant := 0.00;
  TotDinheiro.debito := 0.00;
  TotDinheiro.credito := 0.00;
  TotDinheiro.sdoatual := 0.00;

  TotResult := TObjSoma.Create;
  TotResult.sdoant := 0.00;
  TotResult.debito := 0.00;
  TotResult.credito := 0.00;
  TotResult.sdoatual := 0.00;

  tsetor := '';
  if (cbSetores.ItemIndex > -1) then
    tsetor := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]).tDoc;

  tcentro := '';
  if (cbCentro.ItemIndex > -1) then
    tcentro := TObjDoc(cbCentro.Items.Objects[cbCentro.ItemIndex]).tDoc;

  tproduto := '';
  if (cbProduto.ItemIndex > -1) then
    tproduto := TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tDoc;

  lbVendas.Visible := false;
  EditEvENDAS.Visible := false;
  EditEvENDAS.NumVal := 0;

  tdeb := 0;
  tcre := 0;

  try

    ContratoVencimento := ' (CONTRATO.INICIO <=  CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.DateTime) + ''')  ) ' +
      ' and (CONTRATO.FIM >= CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''') ) ';
    str := 'SELECT CONTRATO.GLEBA, PARCEIRO.NOME,PARCEIRO.COD,GLEBAS.SETOR ,Contrato.INICIO,contrato.FIM,NCONTRA FROM CONTRATO'
      + ' INNER JOIN "PARCEIRO.DBF" PARCEIRO ON (CONTRATO.COD = PARCEIRO.COD)' +
      ' INNER JOIN "GLEBAS.DBF" GLEBAS ON (CONTRATO.GLEBA = GLEBAS.COD)' +
      ' WHERE ' + ContratoVencimento + ' and (CONTRATO.ncontra is not null )';
    if tsetor <> '' then
      str := str + ' and  (GLEBAS.SETOR = ''' + tsetor + ''')';
    if tcentro <> '' then
      str := str + ' and  (GLEBA = ''' + tcentro + ''')';
    str := str +
      ' order by GLEBAS.SETOR,CONTRATO.GLEBA,Parceiro.cod,COntrato.ncontra';

    qrParc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrParc);

    str := 'SELECT pfecha.SETOR, pfecha.GLEBA,pfecha.codparc,pfecha.ncontra,pfecha.Prod,sum(pfecha.quant) as sdoQFecha, sum(pfecha.valor) as SdoVFecha FROM CONTRATO  Con '
      + ' INNER JOIN PFECHA  ON (Con.GLEBA = PFecha.Gleba) and (Con.COD = PFecha.CODPARC) and (Con.NCONTRA = PFecha.NCONTRA) '
      + 'WHERE ' + ' (CON.INICIO <=  CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData2.DateTime) + ''')  ) ' + ' and (CON.FIM >= CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') ) ' +

      ' and (pfecha.data < CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''')) ' + ' and (CON.ncontra is not null )';

    if (tsetor <> '') then
      str := str + ' and pfecha.SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and pfecha.GLEBA = ''' + tcentro + '''';
    if (tproduto <> '') then
      str := str + ' and pfecha.PROD = ''' + tproduto + '''';

    str := str +
      ' group by pfecha.setor,pfecha.gleba,pfecha.prod,pfecha.codparc,pfecha.ncontra'
      + ' order by pfecha.setor,pfecha.gleba,pfecha.codparc,pfecha.ncontra';

    qrSdoFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSdoFecha);

    str := 'Select  pro.setor,pro.gleba,pro.CODPARC,pro.NCONTRA,pro.Prod,sum(pro.QUANT_PA) as sdoQPA,sum(pro.QUANT_RI) as sdoQRI, sum(pro.QUANT_FR) as sdoQ_FR from CONTRATO.DBF  Con'
      + ' INNER JOIN PRODUTO.DBF pro  ON (CON.GLEBA = Pro.Gleba)  and (Con.COD = Pro.CODPARC) and (Con.NCONTRA = Pro.NCONTRA) '
      + 'WHERE ' + ' (CON.INICIO <=  CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData2.DateTime) + ''')  ) ' + ' and (CON.FIM >= CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') ) ' +

      ' and (datap < CTOD(''' + formatdatetime('mm/dd/yyyy', dtData1.DateTime) +
      ''')) ' + ' and (CON.ncontra is not null )';

    if (tsetor <> '') then
      str := str + ' and pro.SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and pro.GLEBA = ''' + tcentro + '''';
    if (tproduto <> '') then
      str := str + ' and pro.PROD = ''' + tproduto + '''';
    str := str +
      ' group by pro.setor,pro.gleba,pro.prod,pro.CODPARC,pro.NCONTRA ' +
      ' HAVING  SUM(  QUANT_RI + QUANT_PA  ) <> 0 ' +
      ' order by pro.setor,pro.gleba,pro.CODPARC,pro.NCONTRA';
    qrSdoProd := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSdoProd);

    str := 'SELECT pfecha.*  FROM CONTRATO.DBF  Con ' +
      ' INNER JOIN PFECHA  ON (Con.GLEBA = PFecha.Gleba) and (Con.COD = PFecha.CODPARC) and (Con.NCONTRA = PFecha.NCONTRA) '
      +

      ' where pfecha.DATA >= CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''') ';

    if (tsetor <> '') then
      str := str + ' and pfecha.SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and pfecha.GLEBA = ''' + tcentro + '''';
    if (tproduto <> '') then
      str := str + ' and pfecha.PROD = ''' + tproduto + '''';

    str := str +
      ' order by pfecha.setor,pfecha.gleba,pfecha.codparc,pfecha.ncontra,pfecha.data';

    QrFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrFecha);

    str := 'SELECT Produto.SETOR, Produto.GLEBA,Produto.PROD,Produto.CODPARC,Produto.NCONTRA, Produto.DATAp,'
      + ' Produto.DATAE, Produto.QUANT_RI  totquant, Produto.QUANT_PA  TotQuantRI, Produto.QUANT_FR totquantFR , Catprod.DESC '
      + ' FROM CONTRATO  Con ' +
      ' INNER JOIN PRODUTO  ON (Con.GLEBA = Produto.Gleba) and (Con.COD = Produto.CODPARC) and (Con.NCONTRA = Produto.NCONTRA) '
      + ' INNER JOIN CATPROD ' + ' ON  (Produto.PROD = Catprod.COD)' +
      ' where produto.DATAp >= CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''') ' +
      ' and (produto.QUANT_PA + produto.QUANT_RI) <> 0 ';

    if (tsetor <> '') then
      str := str + ' and produto.SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and produto.GLEBA = ''' + tcentro + '''';
    if (tproduto <> '') then
      str := str + ' and produto.PROD = ''' + tproduto + '''';

    str := str +
      ' ORDER BY Produto.SETOR,Produto.GLEBA,Produto.CODPARC,Produto.NCONTRA,Produto.DATAE,Produto.DATAP';

    qrProducao := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrProducao);

    str := 'Select setor, centro, sum(valor) as sdoValor  from CUSPARC ' +
      ' INNER JOIN CONTRATO Contrato ON (CONTRATO.GLEBA = CusParc.Centro)' +
      ' WHERE ' + ' (CONTRATO.INICIO <=  CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''')  ) ' + ' and (CONTRATO.FIM >= CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') ) ' +
      ' and (CONTRATO.ncontra is not null )' + ' AND (CUSPARC.DATA <  CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''')  ) ' +
      '  and (CUSPARC.data >= CONTRATO.INICIO) ' +

      ' and PARC = ''P'' ';
    if (tsetor <> '') then
      str := str + ' and SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and CENTRO = ''' + tcentro + '''';
    str := str + ' group by setor,centro ' + ' order by setor,centro';

    qrSdoCCPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSdoCCPARC);

    str := 'Select setor,centro, sum(valor) as sdoValor  from RECPARC' +
      ' INNER JOIN CONTRATO Contrato ON (CONTRATO.GLEBA = RecParc.Centro)' +
      ' WHERE ' + ' (CONTRATO.INICIO <=  CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''')  ) ' + ' and (CONTRATO.FIM >= CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''') ) ' +
      ' and (CONTRATO.ncontra is not null )' + ' AND (RECPARC.DATA <  CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.DateTime) + ''')  ) ' +
      '  and (RECPARC.data >= CONTRATO.INICIO) ';
    if (tsetor <> '') then
      str := str + ' and SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and CENTRO = ''' + tcentro + '''';

    str := str + ' group by setor,centro' + ' order by setor,centro';

    qrSdoRECPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      qrSdoRECPARC);

    str := 'Select data,centro,Setor,Hist, valor  from CUSPARC' +
      ' where data BETWEEN ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''') and ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData2.DateTime) + ''') ' + ' and PARC = ''P'' ';

    if (tsetor <> '') then
      str := str + ' and SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and CENTRO = ''' + tcentro + '''';

    str := str + ' ORDER BY setor,centro,data';

    QrCCPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrCCPARC);

    str := 'Select data,centro,Setor,Hist, valor  from RECPARC' +
      ' where data BETWEEN ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.DateTime) + ''') and ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData2.DateTime) + ''') ' + ' and PARC = ''P'' ';

    if (tsetor <> '') then
      str := str + ' and SETOR = ''' + tsetor + '''';
    if (tcentro <> '') then
      str := str + ' and CENTRO = ''' + tcentro + '''';

    str := str + ' ORDER BY setor,centro,data';

    QrRECParc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrRECParc);

  except
    raise;
  end;

  sbVendas.Enabled := false;

  with sgParceiro do
  begin
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := 2 + 6 + 3 + 1; // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;
    // ponto.x := 6;
    RowCount := 2; // QrParc.RecordCount +2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;

    linhas := 0;
    Cells[colunas, linhas] := 'Set';
    ColWidths[colunas] := 5 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Gleba';
    ColWidths[colunas] := 5 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Parceiro';
    ColWidths[colunas] := 35 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Inicio';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Término';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Cntr.';
    ColWidths[colunas] := 5 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := '  Sdo Ant';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := '   Fechas';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := ' Entregas';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := ' Sdo Atual';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    Cells[colunas, linhas] := '  Venda';
    ColWidths[colunas] := 10 * ponto.x;
    // Canvas.TextWidth(Cells[colunas,linhas])+4;
    INC(colunas, 1);

    for i := 7 to (ColCount - 1) do
      Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
        ColWidths[i], false);

    // INC(Linhas,1);
    colunas := FixedCols;
    qrParc.first;
    while not(qrParc.eof) do
    begin
      SomaParc := TotaisProduto(qrParc.fieldbyName('Setor').AsString,
        qrParc.fieldbyName('Gleba').AsString, qrParc.fieldbyName('Cod')
        .AsString, qrParc.fieldbyName('NCONTRA').AsString,
        qrParc.fieldbyName('Inicio').asDateTime, qrParc.fieldbyName('Fim')
        .asDateTime);
      { if somaparc.sdoatual < 1 then
        begin
        QrParc.Next;
        continue;
        end; }
      SomaParc.codparc := qrParc.fieldbyName('Cod').AsString;
      SomaParc.ncontra := qrParc.fieldbyName('NCONTRA').AsString;
      INC(linhas, 1);
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      Cells[1, linhas] := qrParc.fieldbyName('Setor').AsString;
      Cells[2, linhas] := qrParc.fieldbyName('Gleba').AsString;
      Cells[3, linhas] := qrParc.fieldbyName('Nome').AsString;
      Cells[4, linhas] := qrParc.fieldbyName('Inicio').AsString;
      Cells[5, linhas] := qrParc.fieldbyName('Fim').AsString;
      Cells[6, linhas] := qrParc.fieldbyName('NCONTRA').AsString;
      SomaParc.Setor := qrParc.fieldbyName('Setor').AsString;
      SomaParc.Centro := qrParc.fieldbyName('Gleba').AsString;
      SomaParc.Vendas := int(SomaParc.sdoatual);

      Cells[7, linhas] := completestring(Canvas, floattostrf(SomaParc.sdoant,
        ffnumber, 11, 2), ColWidths[4], false);
      Cells[8, linhas] := completestring(Canvas, floattostrf(SomaParc.debito,
        ffnumber, 11, 2), ColWidths[4], false);
      Cells[9, linhas] := completestring(Canvas, floattostrf(SomaParc.credito,
        ffnumber, 11, 2), ColWidths[4], false);
      Cells[10, linhas] := completestring(Canvas, floattostrf(SomaParc.sdoatual,
        ffnumber, 11, 2), ColWidths[4], false);
      Cells[11, linhas] := completestring(Canvas, floattostrf(SomaParc.Vendas,
        ffnumber, 11, 2), ColWidths[4], false);
      Objects[1, linhas] := SomaParc;

      TotProduto.sdoant := TotProduto.sdoant + SomaParc.sdoant;
      TotProduto.debito := TotProduto.debito + SomaParc.debito;
      TotProduto.credito := TotProduto.credito + SomaParc.credito;

      if sbVendas.Enabled = false then
      begin
        sbVendas.Enabled := true;
      end;

      qrParc.next;

    end;
    qrParc.first;

    // Linha de Totais

    // Row := 0;
  end;
  if EditePreco.NumVal = 0 then
    sbVendas.Enabled := false;

  with sgParceiro do
  begin
    Width := 20;
    SBCabecalho.Width := 0;
    SBCabecalho.Panels.Items[0].Width := 0;

    sbTotais.Left := Left;
    SBCabecalho.Left := Left;
    for i := 0 to (ColCount - 1) do
    begin
      Width := Width + ColWidths[i] + 1;
      if i < 7 then
      begin
        sbTotais.Left := sbTotais.Left + ColWidths[i] + 1;
        SBCabecalho.Left := SBCabecalho.Left + ColWidths[i] + 1;
      end
      else
      begin
        SBCabecalho.Width := SBCabecalho.Width + ColWidths[i] + 1;
        SBCabecalho.Panels.Items[0].Width := SBCabecalho.Panels.Items[0].Width +
          ColWidths[i] + 1
      end;
    end;
    SBTotais.Width := 0;


    for i := 0 to (sbTotais.Panels.Count - 1) do
    begin
      sbTotais.Panels.Items[i].Width := ColWidths[7 + i] + 1;
      SBTotais.Width := SBTotais.Width +sbTotais.Panels.Items[i].Width;
    end;
    sbTotais.Panels.Items[0].Text := completestring(Canvas,
      floattostrf(TotProduto.sdoant, ffnumber, 11, 2), ColWidths[4], false);

    sbTotais.Panels.Items[1].Text := completestring(Canvas,
      floattostrf(TotProduto.debito, ffnumber, 11, 2), ColWidths[4], false);
    sbTotais.Panels.Items[2].Text := completestring(Canvas,
      floattostrf(TotProduto.credito, ffnumber, 11, 2), ColWidths[4], false);
    TotProduto.sdoatual := ((TotProduto.sdoant + TotProduto.credito) -
      TotProduto.debito);
    sbTotais.Panels.Items[3].Text := completestring(Canvas,
      floattostrf(TotProduto.sdoatual, ffnumber, 11, 2), ColWidths[4], false);

    { sbTotais.Panels.Items[4].text := CompleteString(Canvas,floattostrf(totDinheiro.sdoant,ffnumber,11,2),ColWidths[4],false);
      sbTotais.Panels.Items[5].text := CompleteString(Canvas,floattostrf(totDinheiro.Debito,ffnumber,11,2),ColWidths[4],false);
      sbTotais.Panels.Items[6].text := CompleteString(Canvas,floattostrf(totDinheiro.Credito,ffnumber,11,2),ColWidths[4],false); }
    // TotDinheiro.SdoAtual := ((TotDinheiro.SdoAnt+TotDinheiro.Credito)-TotDinheiro.Debito);

    // sbTotais.Panels.Items[7].text := CompleteString(Canvas,floattostrf(totDinheiro.sdoAtual,ffnumber,11,2),ColWidths[4],false);

    SBCabecalho.Panels.Items[0].Text := 'CACAU (Kgs)';
    SBCabecalho.Panels.Items[0].Alignment := taCenter;

    TotDinheiro.Free;
    TotProduto.Free;

  end;

  sgParceiro.SetFocus;
  lbVendas.Visible := true;
  EditEvENDAS.Visible := true;

  // ApronteProduto(sgParceiro.Row);
  // ApronteDinheiro(sgParceiro.Row);

  // sgProd.Visible := true;

end;

procedure TfrmVendasParceiro.FormActivate(Sender: TObject);
var
  ano, mes, dia: word;
  guarde: TObjDoc;
  statusFirma: Boolean;
begin

  CbFirma.Items.Clear;
  CbFirma.Text := '';

  dmadofinan.AtualQuery('FIRMA');
  with dmadofinan.qrFirmas do
  begin
    first;
    while not eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := fieldbyName('COD').AsString;
      CbFirma.Items.AddObject(fieldbyName('DESC').AsString, guarde);
      next;

    end;
    // Active := false;
  end;

  if CbFirma.Items.Count > 0 then
    CbFirma.ItemIndex := 0;

  DecodeDate(Date, ano, mes, dia);
  // inic sfr
  dia := 1;
  dtData1.DateTime := EncodeDate(ano, mes, dia);
  INC(mes, 1);
  if mes > 12 then
  begin
    INC(ano, 1);
    mes := 1;
  end;
  dtData2.DateTime := EncodeDate(ano, mes, dia) - 1;
  dtData3.DateTime := dtData2.DateTime;
  cbProduto.Items.Clear;

  dmadofinan.AtualQuery('CATPROD');

  with dmadofinan.QrCatProd do
  begin
    first;
    while not eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := fieldbyName('COD').AsString;
      cbProduto.Items.AddObject(fieldbyName('DESC').AsString + '(' +
        trim(fieldbyName('UNID_FISC').AsString) + ')', guarde);
      next;
    end;
    active := false;
  end;
  if cbProduto.Items.Count > 0 then
    cbProduto.ItemIndex := 0;

 
end;

function TfrmVendasParceiro.TotaisProduto(tsetor, tcentro, tcodparc,
  ncontra: string; inicio, fim: TDate): TObjSoma;
var
  i: Integer;
  tproduto: string;
begin
  result := TObjSoma.Create;
  result.sdoant := 0;
  result.debito := 0;
  result.credito := 0;
  result.sdoatual := 0;
  result.sdoPassado := 0;
  result.Producao := 0;
  result.Vendas := 0;
  result.Producao_Pa := 0;
  result.Vendas_Pa := 0;
  result.RI := 0;
  with qrSdoProd do
  begin
    while (not(bof = true)) and ((tsetor + tcentro + tcodparc + ncontra) <=
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      prior;
    while (not(eof = true)) and ((tsetor + tcentro + tcodparc + ncontra) >
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      next;
    if (tsetor + tcentro + tcodparc + ncontra)
      = (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString) then
    begin
      result.sdoant := (fieldbyName('SdoQPA').asFloat +
        fieldbyName('SdoQRI').asFloat);
      result.Producao_Pa :=
        (fieldbyName('SdoQPA').asFloat + fieldbyName('SdoQRI').asFloat);
      result.Producao := result.sdoant + fieldbyName('SdoQ_FR').asFloat;
      result.RI := fieldbyName('SdoQRI').asFloat;
    end;
  end;

  with qrSdoFecha do
  begin
    { while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Gleba').asString)) do
      prior;

      while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Gleba').asString)) do
      next;
      if (tsetor+tcentro) = (fieldbyName('Setor').asString + fieldbyName('Gleba').asString) then }
    while (not(bof = true)) and ((tsetor + tcentro + tcodparc + ncontra) <=
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      prior;
    while (not(eof = true)) and ((tsetor + tcentro + tcodparc + ncontra) >
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      next;
    if (tsetor + tcentro + tcodparc + ncontra)
      = (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString) then

    begin
      result.sdoant := result.sdoant - fieldbyName('SdoQFecha').asFloat;
      result.Vendas := result.Vendas + fieldbyName('SdoQFecha').asFloat;
    end;
  end;

  with qrProducao do
  begin
    while (not(bof = true)) and ((tsetor + tcentro + tcodparc + ncontra) <=
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      prior;
    while (not(eof = true)) and ((tsetor + tcentro + tcodparc + ncontra) >
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      next;

    // while (not (bof = true)) and ((tsetor+tcentro) <= (fieldbyName('Setor').asString + fieldbyName('Gleba').asString)) do
    // prior;

    // while (not (eof = true)) and ((tsetor+tcentro) > (fieldbyName('Setor').asString + fieldbyName('Gleba').asString)) do
    // next;
  end;

  with qrProducao do
  begin
    while not(eof) and ((tsetor + tcentro + tcodparc + ncontra)
      = (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
    begin
      if (fieldbyName('Datap').asDateTime >= inicio) then
      begin
        if not(dtData2.DateTime > fim) then // se o contrato não se encerrou
        begin
          if (fieldbyName('Datap').asDateTime <= dtData2.DateTime) then
          begin
            result.credito := result.credito +
              (fieldbyName('totQuant').asFloat +
              fieldbyName('totQuantRI').asFloat);
            result.Producao_Pa := result.Producao_Pa + fieldbyName('totQuant')
              .asFloat + fieldbyName('totQuantRI').asFloat;
            result.Producao := result.Producao + fieldbyName('totQuantFr')
              .asFloat + fieldbyName('totQuant').asFloat +
              fieldbyName('totQuantRI').asFloat;
            result.RI := result.RI + fieldbyName('totQuantRI').asFloat;
          end
        end
        else
        begin // caso em que o contrato termina no mes em curso

          result.credito := result.credito +
            (fieldbyName('totQuant').asFloat +
            fieldbyName('totQuantRI').asFloat);
          result.Producao_Pa := result.Producao_Pa + fieldbyName('totQuant')
            .asFloat + fieldbyName('totQuantRI').asFloat;
          result.Producao := result.Producao + fieldbyName('totQuantFr').asFloat
            + fieldbyName('totQuant').asFloat +
            fieldbyName('totQuantRI').asFloat;
          result.RI := result.RI + fieldbyName('totQuantRI').asFloat;

        end;

      end;
      next;
    end;
  end;

  with QrFecha do
  begin
    while (not(bof = true)) and ((tsetor + tcentro + tcodparc + ncontra) <=
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      prior;
    while (not(eof = true)) and ((tsetor + tcentro + tcodparc + ncontra) >
      (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
      next;

  end;

  // VERIFICAR PORQUE NÃO ESTÁ funcionando E
  // OLOCAR NOS FECHAS CODPARC E NCONTRA
  with QrFecha do
  begin
    while not(eof) and ((tsetor + tcentro + tcodparc + ncontra)
      = (fieldbyName('Setor').AsString + fieldbyName('Gleba').AsString +
      fieldbyName('CODPARC').AsString + fieldbyName('NCONTRA').AsString)) do
    begin
      if (fieldbyName('Data').asDateTime >= inicio) then
      begin
        if not(dtData2.DateTime > fim) then
        begin
          if (fieldbyName('Data').asDateTime <= dtData2.DateTime) then
          begin
            result.debito := result.debito + fieldbyName('Quant').asFloat;
            result.Vendas := result.Vendas + fieldbyName('Quant').asFloat;
          end
        end
        else
        begin // caso em que o contrato termina no mes em curso
          result.debito := result.debito + fieldbyName('Quant').asFloat;
          result.Vendas := result.Vendas + fieldbyName('Quant').asFloat;
        end;
      end;
      next;
    end;
    result.sdoatual := result.sdoant + result.credito - result.debito;
  end;

end;

procedure TfrmVendasParceiro.sgParceiroEnter(Sender: TObject);

var
  SomaParc: TObjSoma;
begin

  with Sender as TStringGrid do
  begin
    if Objects[1, Row] = nil then
      EXIT;
    SomaParc := TObjSoma(Objects[1, Row]);
    EditEvENDAS.NumVal := SomaParc.Vendas;
  end;

end;

procedure TfrmVendasParceiro.sgParceiroExit(Sender: TObject);
begin
  // with Sender as TStringGrid do
  // begin
  // color := clWindow;
  // end;
end;

procedure TfrmVendasParceiro.sbImpClick(Sender: TObject);
begin
  errodoquery := false;
{$IFNDEF QR}
  _OpenWindow(TfrmQrCc, frmQrCc);

  frmQrCc.QuickRep1.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataField := 'Nome';
  frmQrCc.QrDbGleba.DataSet := qrParc;
  frmQrCc.QrDbGleba.DataField := 'Gleba';

  frmQrCc.QRLabPeriodo.caption := 'Periodo:' + formatdatetime('dd/mm/yyyy',
    dtData1.DateTime) + '  a  ' + formatdatetime('dd/mm/yyyy',
    dtData2.DateTime);

  frmQrCc.QuickRep1.Preview;

  frmQrCc.close;
{$ENDIF}
end;

procedure TfrmVendasParceiro.SpeedButton1Click(Sender: TObject);
begin
{$IFNDEF QR}
  if qrParc.active = false then
    EXIT;
  _OpenWindow(TfrmQrCCParc, frmQrCCParc);
  errodoquery := false;
  frmQrCCParc.QuickRep1.DataSet := qrParc;
  frmQrCCParc.QrDbOutorgado.DataSet := qrParc;
  frmQrCCParc.QrDbOutorgado.DataField := 'Nome';
  frmQrCCParc.QrDbGleba.DataSet := qrParc;
  frmQrCCParc.QrDbGleba.DataField := 'Gleba';
  frmQrCCParc.QrDBContrato.DataSet := qrParc;
  frmQrCCParc.QrDBContrato.DataField := 'NCOntra';
  frmQrCCParc.QrDbInicio.DataSet := qrParc;
  frmQrCCParc.QrDbInicio.DataField := 'Inicio';
  frmQrCCParc.QrDbFim.DataSet := qrParc;
  frmQrCCParc.QrDbFim.DataField := 'Fim';
  frmQrCCParc.QRLabPeriodo.caption := 'Periodo:' + formatdatetime('dd/mm/yyyy',
    dtData1.DateTime) + '  a  ' + formatdatetime('dd/mm/yyyy',
    dtData2.DateTime);
  frmQrCCParc.QuickRep1.PreviewModal;
  frmQrCCParc.close;
{$ENDIF}
end;

procedure TfrmVendasParceiro.FormCreate(Sender: TObject);
begin
  errodoquery := true;
  ContratoVencimento :=
    ' (CONTRATO.INICIO <= :PDATA2) and (CONTRATO.FIM >= :PDATA1) ';
  // contratovencimento := ' (CONTRATO.FIM >= :PDATA1) and (CONTRATO.FIM <= :PDATA2) ';
end;

function TfrmVendasParceiro.PrecoProduto(tsafra, tprod, tcont: string): string;
var
  tpreco: double;
  tunid: string;
  str: string;
begin
  str := 'Select safra,prod,cont , SUM(QUANT) totQuant, SUM(VALOR) totVenda from PFECHA '
    + ' where SAFRA = ''' + tsafra + ''' ' + ' and PROD = ''' + tprod + ''' ' +
    ' and CONT = ''' + tcont + ''' ' + ' Group by prod,safra,cont';

  QrTotContVend := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    QrTotContVend);
  tpreco := QrTotContVend.fieldbyName('TotVenda').asFloat /
    QrTotContVend.fieldbyName('TotQuant').asFloat;
  if QrFecha.fieldbyName('Prod').AsString = '  1' then
  begin
    tpreco := (tpreco * 15);
    tunid := '@';
  end
  else
    tunid := 'Kg';
  result := '(R$' + trim(floattostrf(tpreco, ffnumber, 6, 2)) + '/' +
    tunid + ')';
end;

function ConvertaUnid(un_orig, un_dest: string; numero: double): double;
begin
  result := numero;
  if (POS('KG', UpperCase(un_orig)) <> 0) and
    (POS('ARR', UpperCase(un_dest)) <> 0) then
    // begin
    try
      result := strtofloat(floattostrf(numero / 15, ffFixed, 12, 3));
    except
      showMessage('Erro Conversão');
    end;
end;

procedure TfrmVendasParceiro.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CAFREE;

end;

procedure TfrmVendasParceiro.sbVendasClick(Sender: TObject);
var
  i: Integer;
  tvalor, tpreco, arr: double;

  tproduto, tcont, tsafra, tfirma: string;
  adoPFecha: TADODataSet;
begin
  tproduto := '';
  tfirma := '';
  if (cbProduto.ItemIndex > -1) then
    tproduto := TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tDoc;
  tproduto := cbProduto.Items[cbProduto.ItemIndex];
  if (CbFirma.ItemIndex > -1) then
    tfirma := TObjDoc(CbFirma.Items.Objects[CbFirma.ItemIndex]).tDoc;

  if tfirma = '' then
  begin
    CbFirma.SetFocus;
    EXIT;
  end;

  if EditeSafra.Text = '' then
  begin
    EditeSafra.SetFocus;
    EXIT;
  end;
  tsafra := EditeSafra.Text;
  if EditeContrato.Text = '' then
  begin
    EditeContrato.SetFocus;
    EXIT;
  end;
  tcont := EditeContrato.Text;
  tcont := complete(trim(tcont), 3);

  tpreco := EditePreco.NumVal;
  if tpreco = 0 then
  begin
    EditePreco.SetFocus;
    EXIT;
  end;
  adoPFecha := TADODataSet.Create(self);
  adoPFecha := DevolveQuery('SELECT * FROM PFECHA WHERE ID = 0',
    dmadofinan.PATH_TRABALHO, '', adoPFecha);

  with sgParceiro do
    for i := 1 to RowCount - 1 do
    begin
      if Objects[1, i] = nil then
        continue;

      if (TObjSoma(Objects[1, i]).Vendas > 0) then
      begin
        tvalor := ptRound(TObjSoma(Objects[1, i]).Vendas * tpreco, 2);
        adoPFecha.Append;
        adoPFecha.fieldbyName('DATA').asDateTime := dtData3.Date;
        adoPFecha.fieldbyName('SAFRA').AsString := tsafra;
        adoPFecha.fieldbyName('FIRMA').AsString := tfirma;
        adoPFecha.fieldbyName('PROD').AsString :=
          TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tDoc;
        adoPFecha.fieldbyName('CONT').AsString := tcont;
        adoPFecha.fieldbyName('DOC').AsString := 'OBJTRANSF';

        adoPFecha.fieldbyName('GLEBA').AsString :=
          TObjSoma(Objects[1, i]).Centro;
        adoPFecha.fieldbyName('SETOR').AsString :=
          TObjSoma(Objects[1, i]).Setor;

        adoPFecha.fieldbyName('CODPARC').AsString :=
          TObjSoma(Objects[1, i]).codparc;
        adoPFecha.fieldbyName('NCONTRA').AsString :=
          TObjSoma(Objects[1, i]).ncontra;

        adoPFecha.fieldbyName('QUANT').asFloat :=
          TObjSoma(Objects[1, i]).Vendas;
        adoPFecha.fieldbyName('VALOR').asFloat := tvalor;
        adoPFecha.fieldbyName('PRECO').asFloat := tpreco;

        GraveRegistro(adoPFecha, dmadofinan.PATH_TRABALHO, 'PFECHA');

        adoPFecha.Post;
      end;
    end;

  sbBotaoOk.Click;

end;

procedure TfrmVendasParceiro.dtData2Change(Sender: TObject);
var
  aa, mm, dd: word;
begin
  // if editesafra.Text = '' then
  begin
    with Sender as TDateTimePicker do
    begin
      DecodeDate(DateTime, aa, mm, dd);
      if mm < 4 then
        aa := aa + 1;
      EditeSafra.Text := inttostr(aa);
    end;
    dtData3.Date := dtData2.Date;
  end;
end;

procedure TfrmVendasParceiro.EditeContratoEnter(Sender: TObject);
var
  tfirma, tproduto, str: string;
begin
  if (CbFirma.ItemIndex > -1) then
    tfirma := TObjDoc(CbFirma.Items.Objects[CbFirma.ItemIndex]).tDoc;
  if (cbProduto.ItemIndex > -1) then
    tproduto := TObjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tDoc;
  if EditeSafra.Text = '' then
  begin
    showMessage('Edite safra');
    EditeSafra.SetFocus;
    EXIT;
  end;

  with Sender as TMaskEdit do
  begin
    // if Edittext = '' then
    // begin
    str := 'Select Cont, Safra,Data, Firma, Prod From PFecha ' +
      ' where  (Prod = ''' + tproduto + ''')' + ' and (Safra = ''' +
      EditeSafra.Text + ''' ) order by Safra,Cont';
    QRPesqContrato := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      QRPesqContrato);
    with QRPesqContrato do
    begin
      if (RecordCount = 0) then
      begin
        EditText := '  1'
      end
      else
      begin
        Last;
        EditText := fieldbyName('CONT').AsString;
        if (fieldbyName('DATA').asDateTime <> dtData3.DateTime) or
          (fieldbyName('FIRMA').AsString <> tfirma) then
        begin
          EditText := complete(inttostr((strtoint(EditText) + 1)), 3);
        end;
      end;
    end;
    // end;
  end;
end;

procedure TfrmVendasParceiro.sgParceiroGetEditText(Sender: TObject;
  ACol, ARow: Integer; var Value: String);
// var
// omaParc : TobjSoma;
begin
  { if acol <> 11 then exit;
    with Sender as TStringGrid do
    begin
    somaparc := TobjSoma(Objects[1,Arow]);
    value :=  CompleteString(Canvas,floattostrf(SomaParc.vendas,ffnumber,11,2),11,false);
    refresh;
    end; }
end;

procedure TfrmVendasParceiro.sgParceiroSetEditText(Sender: TObject;
  ACol, ARow: Integer; const Value: String);
// var
// SomaParc : TobjSoma;
begin
  { if acol <> 11 then exit;
    with Sender as TStringGrid do
    begin
    somaparc := TobjSoma(Objects[1,Arow]);
    if value > CompleteString(Canvas,floattostrf(SomaParc.sdoatual,ffnumber,11,2),ColWidths[4],false) then
    begin
    somaparc.vendas := SomaParc.sdoatual;
    Objects[1,Arow] := SomaParc;
    refresh;
    exit;
    end;
    somaparc.vendas := strtofloat(value);
    Objects[1,Arow] := SomaParc;
    refresh;
    end; }
end;

procedure TfrmVendasParceiro.sgParceiroGetEditMask(Sender: TObject;
  ACol, ARow: Integer; var Value: String);
begin
  { if acol <> 11 then exit;
    with Sender as TStringGrid do
    begin
    value := '####,##';
    end; }
end;

procedure TfrmVendasParceiro.sgParceiroSelectCell(Sender: TObject;
  ACol, ARow: Integer; var CanSelect: Boolean);
var
  SomaParc: TObjSoma;
begin

  with Sender as TStringGrid do
  begin
    if Objects[1, ARow] = nil then
      EXIT;
    SomaParc := TObjSoma(Objects[1, ARow]);
    EditEvENDAS.NumVal := SomaParc.Vendas;
  end;

end;

procedure TfrmVendasParceiro.EditEvENDASExit(Sender: TObject);
begin
  if sgParceiro.Objects[sgParceiro.Col, sgParceiro.Row] <> nil then
  begin
    if (TObjSoma(sgParceiro.Objects[1, sgParceiro.Row]).sdoatual <
      EditEvENDAS.NumVal) then
    begin
      EditEvENDAS.NumVal := TObjSoma(sgParceiro.Objects[1, sgParceiro.Row]
        ).sdoatual;
      showMessage('Venda > Saldo???');
    end;
    TObjSoma(sgParceiro.Objects[1, sgParceiro.Row]).Vendas :=
      EditEvENDAS.NumVal;
    sgParceiro.Cells[11, sgParceiro.Row] :=
      completestring(Canvas, floattostrf(EditEvENDAS.NumVal, ffnumber, 11, 2),
      sgParceiro.ColWidths[4], false);
  end;
  sgParceiro.SetFocus;
end;

procedure TfrmVendasParceiro.dtData3Change(Sender: TObject);
begin
  EditeContrato.Text := '';
end;

procedure TfrmVendasParceiro.CbFirmaChange(Sender: TObject);
begin
  EditeContrato.Text := '';
end;

procedure TfrmVendasParceiro.Restrito1Click(Sender: TObject);
begin
  with Sender as TMenuItem do
  begin
    if not checked then
      checked := true
    else
      checked := false;
  end;
end;

end.
