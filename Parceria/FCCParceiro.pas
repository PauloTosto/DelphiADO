unit FCCParceiro;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, Grids, DBGrids, StdCtrls, Mask, ExtCtrls, Buttons, // funcoes,
  ComCtrls, ufuncoes, ADODB, funcoes_server, funcoes_conversao; // Bde.DBTables;

// obs alterei o critério data datap para DAtAE  (entrega x apronte)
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
  end;

  TfrmCCPArceiro = class(TForm)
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
    sbImp: TSpeedButton;
    DsMestre: TDataSource;
    Panel2: TPanel;
    PageControl1: TPageControl;
    tsParc: TTabSheet;
    sgParceiro: TStringGrid;
    tsDetalhe: TTabSheet;
    Label2: TLabel;
    sgProd: TStringGrid;
    Label3: TLabel;
    sgDinheiro: TStringGrid;
    sbTotais: TStatusBar;
    SBCabecalho: TStatusBar;
    SpeedButton1: TSpeedButton;
    qrSetor: TADODataSet;
    Label1: TLabel;
    cbProduto: TComboBox;
    QrTotContVend: TADODataSet;
    QrContratos: TADODataSet;
    qrPassadoFecha: TADODataSet;
    qrPassadoProd: TADODataSet;
    tsResumo: TTabSheet;
    Label9: TLabel;
    SgResumo: TStringGrid;
    Label7: TLabel;
    sgResult: TStringGrid;
    procedure cbSetoresChange(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure sgParceiroSelectCell(Sender: TObject; ACol, ARow: Integer;
      var CanSelect: Boolean);
    procedure sgParceiroEnter(Sender: TObject);
    procedure sgParceiroExit(Sender: TObject);
    procedure sbImpClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    private
      errodoquery: Boolean;
      function TotaisProduto(tsetor, tcentro, tcodparc: string;
        inicio, fim: TDate): TObjSoma;
      function TotaisDinheiro(tsetor, tcentro: string; inicio, fim: TDate)
        : TObjSoma;
      function PrecoProduto(tsafra, tprod, tcont: string): string;
      { Private declarations }
    public

      procedure ApronteProduto(linhaParc: Integer);
      procedure ApronteDinheiro(linhaParc: Integer);
      procedure ApronteResultado(linhaParc: Integer);
      procedure ApronteResumo(linhaParc: Integer);

      { Public declarations }
  end;

  TObjDoc = class(TObject)
    // tcod : string;
    tDoc: string;
  end;

function ConvertaUnid(un_orig, un_dest: string; numero: double): double;

var
  frmCCPArceiro: TfrmCCPArceiro;

implementation

{$ifndef QR}
uses fqrcc, u_dmadoFinan, fQrCCParc;
{$endif}

{$ifdef QR}
uses  u_dmadoFinan;
{$endif}



{$R *.DFM}

procedure TfrmCCPArceiro.cbSetoresChange(Sender: TObject);
begin
  cbCentro.Text := '';
  cbCentro.Items.Clear;
end;

procedure TfrmCCPArceiro.cbSetoresEnter(Sender: TObject);

var
  guarde: TObjDoc;
  str: string;
begin
  with cbSetores do
    begin
      if (Items.Count > 0) then
        EXIT;

      str := 'SELECT DISTINCT COD, SETORES.DESCRI FROM SETORES ' +
        ' WHERE COD = any ' + '( SELECT GLEBAS.SETOR FROM  CONTRATO,' +
        ' GLEBAS WHERE (CONTRATO.GLEBA = GLEBAS.COD)' +
        ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
        dtData1.DateTime) + ''') ) and (CONTRATO.FIM >= CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) ) ' +
        ' order by COD';

      qrSetor:= DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSetor);
      //
      with qrSetor do
        begin
          first;
          while not eof do
            begin
              if (trim(fieldbyName('DESCRI').asString) = '') then
                begin
                  next;
                  continue;
                end;

              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').asString;
              Items.AddObject(fieldbyName('COD').asString + ' ' +
                fieldbyName('DESCRI').asString, guarde);
              next;
            end;
          first;
        end;
    end;

end;

procedure TfrmCCPArceiro.cbCentroEnter(Sender: TObject);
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
      if (Items.Count > 0) then
        EXIT;
      guarde := TObjDoc(cbSetores.Items.Objects[cbSetores.ItemIndex]);
      tsetor := guarde.tDoc;
      dmadofinan.AtualQuery('GLEBAS');
      dmadofinan.QrGlebas.Filter := 'SETOR = ''' + tsetor + '''';
      dmadofinan.QrGlebas.Filtered := true;
      with dmadofinan.QrGlebas do
        begin
          while not eof do
            begin
              if not(fieldbyName('FIM').asFloat = 0) then
                begin
                  next;
                  continue;
                end;
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').asString;
              Items.AddObject(fieldbyName('COD').asString + ' ' +
                fieldbyName('DESCRI').asString, guarde);
              next;
            end;
          Filtered := false;
        end;
    end;

end;

procedure TfrmCCPArceiro.sbBotaoOkClick(Sender: TObject);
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

  {
    with QrContratos do
    begin
    close;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    Params.CreateParam(ftString,'PCOD',ptunKnown);

    With SQL do
    begin
    Clear;
    Add('SELECT GLEBA, INICIO,FIM FROM CONTRATO');
    Add('WHERE (CONTRATO.FIM < :PDATA2)'); //(CONTRATO.INICIO <= :PDATA2) AND
    Add(' and  (COD = :PCOD)');
    Add(' order by INICIO');

    end;
    Prepare;

    end;

    with qrPassadoFecha do
    begin
    Close;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);
    Params.CreateParam(ftString,'PPROD',ptunKnown);

    With SQL do
    begin
    Clear;
    Add('Select setor,gleba,Prod,sum(quant) as sdoQFecha, sum(valor) as SdoVFecha from PFECHA');
    Add(' where (data >= :PDATA1) and (data <= :PDATA2)');
    Add(' and GLEBA = :PCENTRO');
    Add(' and PROD = :PPROD');
    Add(' group by setor,gleba,prod');
    Add(' order by setor,gleba');

    end;
    Prepare;
    end;

    with qrPassadoProd do
    begin
    Close;
    Params.Clear;
    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);
    // Params.CreateParam(ftString,'PSET',ptunKnown);
    Params.CreateParam(ftString,'PPROD',ptunKnown);

    With SQL do
    begin
    Clear;
    Add('Select setor,gleba,Prod,sum(QUANT_PA) as sdoQPA,sum(QUANT_RI) as sdoQRI from PRODUTO');
    Add(' where (datap >= :PDATA1) and (datap <= :PDATA2)');
    //  Add(' and SETOR = :PSET');
    Add(' and GLEBA = :PCENTRO');
    Add(' and PROD = :PPROD');
    Add(' group by setor,gleba,prod');
    Add (' HAVING  SUM(  QUANT_RI + QUANT_PA  ) <> 0 ');
    Add(' order by setor,gleba');
    end;
    Prepare;
    end;

  }







  // with QrParc do
  // begin
  { close;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    Params.CreateParam(ftString,'PSET',ptunKnown);
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);


    With SQL do
    begin
    Clear;
    Add('SELECT GLEBA, PARCEIRO.NOME,PARCEIRO.COD,GLEBAS.SETOR ,INICIO,FIM,NCONTRA FROM CONTRATO');
    Add(' INNER JOIN "PARCEIRO.DBF" PARCEIRO ON (CONTRATO.COD = PARCEIRO.COD)');
    Add(' INNER JOIN "GLEBAS.DBF" GLEBAS ON (CONTRATO.GLEBA = GLEBAS.COD)');
    Add('WHERE (CONTRATO.INICIO <= :PDATA2) and (CONTRATO.FIM >= :PDATA2)'); //(CONTRATO.INICIO <= :PDATA2) AND
    Add(' and (CONTRATO.ncontra is not null )'); //(CONTRATO.INICIO <= :PDATA2) AND
    if tsetor <> '' then
    Add(' and  (GLEBAS.SETOR = :PSET)');
    if tcentro <> '' then
    Add(' and  (GLEBA = :PCENTRO)');

    Add(' order by GLEBAS.SETOR,CONTRATO.GLEBA,COntrato.ncontra');

    end;
    prepare;
  }


  // end;

  { with qrSdoFecha do
    begin
    Close;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA1',ptunKnown);

    if tcentro <> '' then
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);

    if tsetor <> '' then
    Params.CreateParam(ftString,'PSET',ptunKnown);
    if tproduto <> '' then
    Params.CreateParam(ftString,'PPROD',ptunKnown);


    With SQL do
    begin
    Clear;

    Add('Select  setor,gleba,Prod,sum(quant) as sdoQFecha, sum(valor) as SdoVFecha from PFECHA');
    Add(' INNER JOIN ":DBCampo:CONTRATO.DBF" Contrato ON (CONTRATO.GLEBA = PFecha.Gleba)');
    Add('WHERE (CONTRATO.INICIO <= :PDATA2) and (CONTRATO.FIM >= :PDATA2)');
    Add(' and (CONTRATO.ncontra is not null )');
    Add(' and (data < :PDATA1) and (data >= CONTRATO.INICIO) and (data <= CONTRATO.FIM)');
    if (tsetor <> '') then
    Add(' and SETOR = :PSET');
    if (tcentro <> '') then
    Add(' and GLEBA = :PCENTRO');
    if (tproduto <> '') then
    Add(' and PROD = :PPROD');
    Add(' group by setor,gleba,prod');
    Add(' order by setor,gleba');

    end;
    Prepare;
    end;
  }

  { str := 'Select  setor,gleba,Prod,sum(quant) as sdoQFecha, sum(valor) as SdoVFecha from PFECHA,'+
    '  Contrato WHERE (CONTRATO.GLEBA = PFecha.Gleba)'+
    ' AND (CONTRATO.INICIO <= CTOD('+FormatDateTime('mm/dd/yyyy',dtData2.DateTime)+')) and '+
    '(CONTRATO.FIM >= CTOD('+FormatDateTime('mm/dd/yyyy',dtData2.DateTime)+'))'+
    ' and (CONTRATO.ncontra is not null )'+
    ' and (data < CTOD('+FormatDateTime('mm/dd/yyyy',dtData1.DateTime)+')) and (data >= CONTRATO.INICIO) and (data <= CONTRATO.FIM)';
    if (tsetor <> '') then
    str := str +  ' and SETOR = '''+tsetor+''' ';
    if (tcentro <> '') then
    str := str +  ' and GLEBA = '''+tcentro+''' ';
    if (tproduto <> '') then
    str := str +  ' and PROD = '''+tproduto+''' ';
    str := str + ' group by setor,gleba,prod';
    str := str +  ' order by setor,gleba';
  }
  { with qrSdoProd do
    begin
    Close;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA1',ptunKnown);
    Params.CreateParam(ftDate,'PDATA2',ptunKnown);

    if tcentro <> '' then
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);

    if tsetor <> '' then
    Params.CreateParam(ftString,'PSET',ptunKnown);

    if tproduto <> '' then
    Params.CreateParam(ftString,'PPROD',ptunKnown);


    With SQL do
    begin
    Clear;

    Add('Select  setor,gleba,Prod,sum(QUANT_PA) as sdoQPA,sum(QUANT_RI) as sdoQRI, sum(QUANT_FR) as sdoQ_FR from PRODUTO');
    Add(' INNER JOIN ":DBCampo:CONTRATO.DBF" Contrato ON (CONTRATO.GLEBA = Produto.Gleba)');
    Add('WHERE (CONTRATO.INICIO <= :PDATA2) and (CONTRATO.FIM >= :PDATA2)');
    Add(' and (CONTRATO.ncontra is not null )');
    Add(' and (dataP < :PDATA1) and (datap >= CONTRATO.INICIO) and (datap <= CONTRATO.FIM)');
    if (tsetor <> '') then
    Add(' and SETOR = :PSET');
    if (tcentro <> '') then
    Add(' and GLEBA = :PCENTRO');
    if (tproduto <> '') then
    Add(' and PROD = :PPROD');

    Add(' group by setor,gleba,prod');
    Add (' HAVING  SUM(  QUANT_RI + QUANT_PA  ) <> 0 ');
    Add(' order by setor,gleba');

    end;
    Prepare;
    end;
  }

  {
    with qrFecha do
    begin
    Close;
    // DataSource := DsMestre;
    Params.Clear;

    Params.CreateParam(ftDate,'PDATA1',ptunKnown);

    Params.CreateParam(ftDate,'PDATA2',ptunKnown);
    //
    if tcentro <> '' then
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);
    if tsetor <> '' then
    Params.CreateParam(ftString,'PSET',ptunKnown);
    if tproduto <> '' then
    Params.CreateParam(ftString,'PPROD',ptunKnown);

    //



    With SQL do
    begin
    Clear;
    Add('Select * from PFECHA');
    Add(' where PFECHA.data BETWEEN :PDATA1 and :PDATA2');
    if (tsetor <> '') then
    Add(' and SETOR = :PSET');
    if (tcentro <> '') then
    Add(' and GLEBA = :PCENTRO');
    if (tproduto <> '') then
    Add(' and PROD = :PPROD');
    Add(' order by setor,gleba,data');
    end;
    end;

  }

  tdeb := 0;
  tcre := 0;

  sgProd.Enabled := false;

  try

    with qrParc do
      begin

        str := 'SELECT CONTRATO.GLEBA, PARCEIRO.NOME,PARCEIRO.COD,GLEBAS.SETOR ,CONTRATO.INICIO,CONTRATO.FIM,NCONTRA FROM CONTRATO'
          + ' ,PARCEIRO,GLEBAS  WHERE (CONTRATO.COD = PARCEIRO.COD)  ' +
          '  AND  (CONTRATO.GLEBA = GLEBAS.COD) ' +
          ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
          dtData2.DateTime) + ''') ) and (CONTRATO.FIM >= CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + '''))' +
          ' and (CONTRATO.ncontra is not null )';
        if tsetor <> '' then
          str := str + ' and  (GLEBAS.SETOR = ''' + tsetor + ''')';
        if tcentro <> '' then
          str := str + ' and  (CONTRATO.GLEBA = ''' + tcentro + ''')';

        str := str + ' order by GLEBAS.SETOR,CONTRATO.GLEBA,COntrato.ncontra';
        qrParc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrParc);

      end;

    with qrSdoFecha do
      begin
        str := 'Select  setor,PFECHA.gleba,Prod,sum(quant) as sdoQFecha, sum(valor) as SdoVFecha from PFECHA,'
          + '  Contrato WHERE (CONTRATO.GLEBA = PFecha.Gleba)' +
          ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
          dtData2.DateTime) + ''')) and ' + '(CONTRATO.FIM >= CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + '''))' +
          ' and (CONTRATO.ncontra is not null )' + ' and (Pfecha.data < CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData1.DateTime) +
          ''')) and (PFecha.data >= CONTRATO.INICIO) and (PFecha.data <= CONTRATO.FIM)';
        if (tsetor <> '') then
          str := str + ' and SETOR = ''' + tsetor + ''' ';
        if (tcentro <> '') then
          str := str + ' and PFECHA.GLEBA = ''' + tcentro + ''' ';
        if (tproduto <> '') then
          str := str + ' and PROD = ''' + tproduto + ''' ';
        str := str + ' group by setor,PFECHA.gleba,prod';
        str := str + ' order by setor,PFECHA.gleba';
        qrSdoFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          qrSdoFecha);
      end;

    with qrSdoProd do
      begin
        str := 'Select  setor,Produto.gleba,Prod,sum(QUANT_PA) as sdoQPA,sum(QUANT_RI) as sdoQRI, sum(QUANT_FR) as sdoQ_FR from PRODUTO,'
          + '  Contrato WHERE (CONTRATO.GLEBA = Produto.Gleba)' +
          ' AND (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
          dtData2.DateTime) + ''')) and ' + '(CONTRATO.FIM >= CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + '''))' +
          ' and (CONTRATO.ncontra is not null )' + ' and (dataP < CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData1.DateTime) +
          ''')) and (datap >= CONTRATO.INICIO) and (datap <= CONTRATO.FIM)';
        if (tsetor <> '') then
          str := str + ' and SETOR = ''' + tsetor + ''' ';
        if (tcentro <> '') then
          str := str + ' and Produto.GLEBA = ''' + tcentro + ''' ';
        if (tproduto <> '') then
          str := str + ' and PROD = ''' + tproduto + ''' ';
        str := str + ' group by setor,Produto.gleba,prod';
        str := str + ' HAVING  SUM(  QUANT_RI + QUANT_PA  ) <> 0 ';
        str := str + ' order by setor,Produto.gleba';
        qrSdoProd := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSdoProd);
      end;

    with QrFecha do
      begin
        str := 'Select * from PFECHA' + ' where PFECHA.data BETWEEN CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''') and ' + ' CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + ''') ';
        if (tsetor <> '') then
          str := str + ' and SETOR = ''' + tsetor + ''' ';
        if (tcentro <> '') then
          str := str + ' and GLEBA = ''' + tcentro + ''' ';
        if (tproduto <> '') then
          str := str + ' and PROD = ''' + tproduto + ''' ';
        str := str + ' order by setor,gleba,data';
        QrFecha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrFecha);
      end;

    str := 'SELECT Produto.SETOR, Produto.GLEBA,Produto.PROD, Produto.DATAp,' +
      ' SUM(  Produto.QUANT_RI ) as totquant, SUM(Produto.QUANT_PA) as TotQuantRI, '+
      'SUM( Produto.QUANT_FR) as totquantFR , Catprod.DESCRI '
      + ' FROM Produto,' + ' Catprod ' +
      ' WHERE  (Produto.PROD = Catprod.COD)' +
      ' and produto.DATAp BETWEEN CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''') and ' + ' CTOD(''' +
          FormatDateTime('mm/dd/yyyy', dtData2.DateTime) + ''') '+
      ' and produto.QUANT_PA <> 0';
    //
    if (tsetor <> '') then
      str := str + ' and produto.SETOR = ''' + tsetor + ''' ';
    if (tcentro <> '') then
      str := str + ' and produto.GLEBA = ''' + tcentro + ''' ';
    if (tproduto <> '') then
      str := str + ' and produto.PROD = ''' + tproduto + ''' ';

    str := str +
      '  GROUP BY Produto.SETOR, Produto.GLEBA,Produto.Prod, Produto.DATAp, Catprod.DESCRI'+
   //   + ' HAVING  SUM(  Produto.QUANT_RI + Produto.QUANT_PA  ) <> 0 ' +
      ' ORDER BY Produto.SETOR,Produto.GLEBA,Produto.DATAp';

    qrProducao := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrProducao);

    str := 'Select setor, centro, sum(valor) as sdoValor  from CUSPARC,' +
      ' CONTRATO WHERE (CONTRATO.GLEBA = CusParc.Centro)' +
      ' and (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.DateTime) + ''') ) and ' + ' (CONTRATO.FIM >= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) ' +
      ' and (CONTRATO.ncontra is not null )' + ' and (CUSPARC.data < CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) and ' +
      ' (CUSPARC.data >= CONTRATO.INICIO) ' + ' and PARC = ''P''';
    if (tsetor <> '') then
      str := str + ' and (SETOR = ''' + tsetor + ''') ';
    if (tcentro <> '') then
      str := str + ' and (CENTRO = ''' + tcentro + ''') ';
    str := str + ' group by setor,centro' + ' order by setor,centro';

    qrSdoCCPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrSdoCCPARC);

    str := 'Select setor,centro, sum(valor) as sdoValor  from RECPARC,' +
      ' CONTRATO WHERE  (CONTRATO.GLEBA = RecParc.Centro)' +
      ' and (CONTRATO.INICIO <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.DateTime) + ''') ) and ' + '(CONTRATO.FIM >= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) ' +
      ' and (CONTRATO.ncontra is not null )' + ' and (RECPARC.data < CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.DateTime) + ''')) and ' +
      ' (RECPARC.data >= CONTRATO.INICIO) ';
    if (tsetor <> '') then
      str := str + ' and (SETOR = ''' + tsetor + ''') ';
    if (tcentro <> '') then
      str := str + ' and (CENTRO = ''' + tcentro + ''') ';
    str := str + ' group by setor,centro' + ' order by setor,centro';

    qrSdoRECPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      qrSdoRECPARC);

    str := 'Select data,centro,Setor,Hist, valor  from CUSPARC' +
      ' where data BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.DateTime) + ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.DateTime) + ''') ' + ' and PARC = ''P''';
    if (tsetor <> '') then
      str := str + ' and (SETOR = ''' + tsetor + ''') ';
    if (tcentro <> '') then
      str := str + ' and (CENTRO = ''' + tcentro + ''') ';

    str := str + ' ORDER BY setor,centro,data';

    QrCCPARC := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrCCPARC);

    str := 'Select data,centro,Setor,Hist, valor  from RECPARC' +
      ' where data BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.DateTime) + ''') and ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.DateTime) + ''') ' + ' and PARC = ''P''';
    if (tsetor <> '') then
      str := str + ' and (SETOR = ''' + tsetor + ''') ';
    if (tcentro <> '') then
      str := str + ' and (CENTRO = ''' + tcentro + ''') ';

    str := str + ' ORDER BY setor,centro,data';

    QrRECParc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrRECParc);

  except
    raise;
  end;

  sgProd.Enabled := true;

  with sgParceiro do
    begin
      ponto := GetAveCharSize(Canvas);
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      ColCount := 4 + 2 + 6 + 3; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      RowCount := qrParc.RecordCount + 2;
      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;

      linhas := 0;
      Cells[colunas, linhas] := 'Set';
      ColWidths[colunas] := 5 * ponto.x;
      INC(colunas, 1);

      linhas := 0;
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

      Cells[colunas, linhas] := '   Sdo Ant';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := '    Debito';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := '   Credito';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      Cells[colunas, linhas] := ' Sdo Atual';
      ColWidths[colunas] := 10 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      for i := 7 to (ColCount - 1) do
        Cells[i, linhas] := completestring(Canvas, Cells[i, 0],
          ColWidths[i], false);

      linhas := FixedRows;
      colunas := FixedCols;
      qrParc.first;
      while not(qrParc.eof) do
        begin
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;
          Cells[1, linhas] := qrParc.fieldbyName('Setor').asString;
          Cells[2, linhas] := qrParc.fieldbyName('Gleba').asString;
          Cells[3, linhas] := qrParc.fieldbyName('Nome').asString;
          Cells[4, linhas] := qrParc.fieldbyName('Inicio').asString;
          Cells[5, linhas] := qrParc.fieldbyName('Fim').asString;
          Cells[6, linhas] := qrParc.fieldbyName('NCONTRA').asString;
          SomaParc := TotaisProduto(qrParc.fieldbyName('Setor').asString,
            qrParc.fieldbyName('Gleba').asString, qrParc.fieldbyName('Cod')
            .asString, qrParc.fieldbyName('Inicio').AsDateTime,
            qrParc.fieldbyName('Fim').AsDateTime);
          Cells[7, linhas] := completestring(Canvas,
            floattostrf(SomaParc.sdoant, ffnumber, 11, 2), ColWidths[4], false);
          Cells[8, linhas] := completestring(Canvas,
            floattostrf(SomaParc.debito, ffnumber, 11, 2), ColWidths[4], false);
          Cells[9, linhas] := completestring(Canvas,
            floattostrf(SomaParc.credito, ffnumber, 11, 2),
            ColWidths[4], false);
          Cells[10, linhas] := completestring(Canvas,
            floattostrf(SomaParc.sdoatual, ffnumber, 11, 2),
            ColWidths[4], false);
          Objects[1, linhas] := SomaParc;

          TotProduto.sdoant := TotProduto.sdoant + SomaParc.sdoant;
          TotProduto.debito := TotProduto.debito + SomaParc.debito;
          TotProduto.credito := TotProduto.credito + SomaParc.credito;
          SomaParc := TotaisDinheiro(qrParc.fieldbyName('Setor').asString,
            qrParc.fieldbyName('Gleba').asString, qrParc.fieldbyName('Inicio')
            .AsDateTime, qrParc.fieldbyName('Fim').AsDateTime);
          Cells[11, linhas] := completestring(Canvas,
            floattostrf(SomaParc.sdoant, ffnumber, 11, 2), ColWidths[4], false);
          Cells[12, linhas] := completestring(Canvas,
            floattostrf(SomaParc.debito, ffnumber, 11, 2), ColWidths[4], false);
          Cells[13, linhas] := completestring(Canvas,
            floattostrf(SomaParc.credito, ffnumber, 11, 2),
            ColWidths[4], false);
          Cells[14, linhas] := completestring(Canvas,
            floattostrf(SomaParc.sdoatual, ffnumber, 11, 2),
            ColWidths[4], false);

          // Cells[5,linhas] :=  CompleteString(Canvas,floattostrf(SomaParc.sdoatual,ffnumber,11,2),ColWidths[5],false);
          TotDinheiro.sdoant := TotDinheiro.sdoant + SomaParc.sdoant;
          TotDinheiro.debito := TotDinheiro.debito + SomaParc.debito;
          TotDinheiro.credito := TotDinheiro.credito + SomaParc.credito;
          qrParc.next;
          INC(linhas, 1);
        end;

      qrParc.first;

      // Linha de Totais

      // Row := 0;
    end;

  with sgParceiro do
    begin
      Width := 20;
      SBCabecalho.Width := 0;
      SBCabecalho.Panels.Items[0].Width := 0;
      SBCabecalho.Panels.Items[1].Width := 0;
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
              if (i < 11) then
                SBCabecalho.Panels.Items[0].Width := SBCabecalho.Panels.Items[0]
                  .Width + ColWidths[i] + 1
              else
                SBCabecalho.Panels.Items[1].Width := SBCabecalho.Panels.Items[1]
                  .Width + ColWidths[i] + 1;
            end;
        end;
      for i := 0 to (sbTotais.Panels.Count - 1) do
        begin
          sbTotais.Panels.Items[i].Width := ColWidths[7 + i] + 1;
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

      sbTotais.Panels.Items[4].Text := completestring(Canvas,
        floattostrf(TotDinheiro.sdoant, ffnumber, 11, 2), ColWidths[4], false);
      sbTotais.Panels.Items[5].Text := completestring(Canvas,
        floattostrf(TotDinheiro.debito, ffnumber, 11, 2), ColWidths[4], false);
      sbTotais.Panels.Items[6].Text := completestring(Canvas,
        floattostrf(TotDinheiro.credito, ffnumber, 11, 2), ColWidths[4], false);
      TotDinheiro.sdoatual := ((TotDinheiro.sdoant + TotDinheiro.credito) -
        TotDinheiro.debito);

      sbTotais.Panels.Items[7].Text := completestring(Canvas,
        floattostrf(TotDinheiro.sdoatual, ffnumber, 11, 2),
        ColWidths[4], false);

      SBCabecalho.Panels.Items[0].Text := 'CACAU (Kgs)';
      SBCabecalho.Panels.Items[0].Alignment := taCenter;
      SBCabecalho.Panels.Items[1].Text := 'CONTA-CORRENTE (R$)';
      SBCabecalho.Panels.Items[1].Alignment := taCenter;

      TotDinheiro.Free;
      TotProduto.Free;

    end;

  ApronteProduto(sgParceiro.Row);
  ApronteDinheiro(sgParceiro.Row);
  ApronteResultado(sgParceiro.Row);
  ApronteResumo(sgParceiro.Row);

  sgProd.Visible := true;

end;

procedure TfrmCCPArceiro.FormActivate(Sender: TObject);
var
  ano, mes, dia: word;
  guarde: TObjDoc;

begin

  if errodoquery = true then
    begin

      DecodeDate(Date, ano, mes, dia);
      // inicio safra
      dia := 1;
      dtData1.DateTime := EncodeDate(ano, mes, dia);
      INC(mes, 1);
      if mes > 12 then
        begin
          INC(ano, 1);
          mes := 1;
        end;
      dtData2.DateTime := EncodeDate(ano, mes, dia) - 1;

      cbProduto.Items.Clear;
      dmadofinan.AtualQuery('CATPROD');
      with dmadofinan.QrCatProd do
        begin
          first;
          while not eof do
            begin
              guarde := TObjDoc.Create;
              guarde.tDoc := fieldbyName('COD').asString;
              cbProduto.Items.AddObject(fieldbyName('DESCRI').asString, guarde);
              next;
            end;
          first;
        end;
      if cbProduto.Items.Count > 0 then
        cbProduto.ItemIndex := 0;



    end
  else
    errodoquery := true;

end;

procedure TfrmCCPArceiro.ApronteProduto(linhaParc: Integer);
var
  tsdo, totdeb, totcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;

  inicio, fim: TDateTime;
  tsetor, tcentro, tprecounid: string;
  i, ind1, colunas, linhas: Integer;
begin
  tprecounid := '';
  if linhaParc <> -1 then
    begin
      tsetor := sgParceiro.Cells[1, linhaParc];
      tcentro := sgParceiro.Cells[2, linhaParc];
      inicio := strtodate(sgParceiro.Cells[4, linhaParc]);
      fim := strtodate(sgParceiro.Cells[5, linhaParc]);
    end
  else
    begin
      inicio := dtData1.DateTime;
      fim := dtData2.DateTime;
      tcentro := qrParc.fieldbyName('Gleba').asString;
      tsetor := qrParc.fieldbyName('Setor').asString;
    end;
  tsdo := 0;


  with qrSdoProd do
    begin
     { while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;
      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString) then}
      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(GLEBA = '''+ tcentro +''')';
     Filtered := true;

      if RecordCount > 0 then
        tsdo := (fieldbyName('SdoQPA').asFloat + fieldbyName('SdoQRI').asFloat);
    end;


  with qrSdoFecha do
    begin
     { while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString) then}
      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(GLEBA = '''+ tcentro +''')';
      Filtered := true;

      if RecordCount > 0 then

        tsdo := tsdo - fieldbyName('SdoQFecha').asFloat;
    end;

  with qrProducao do
    begin
      {while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;}
       Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(GLEBA = '''+ tcentro +''')';
      Filtered := true;

    end;

  with QrFecha do
    begin
     { while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;}
       Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(GLEBA = '''+ tcentro +''')';
      Filtered := true;

    end;

  PrecoProduto(QrFecha.fieldbyName('Safra').asString,
                      QrFecha.fieldbyName('PROD').asString,
                      QrFecha.fieldbyName('CONT').asString);


  sgProd.Enabled := true;

  with sgProd do
    begin
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      RowCount := 2;
      ColCount := 2; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;

    end;

  if (tsdo <> 0) or ((tsetor + tcentro) = (qrProducao.fieldbyName('Setor')
    .asString + qrProducao.fieldbyName('Gleba').asString)) or
    ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
    QrFecha.fieldbyName('Gleba').asString)) then

    with sgProd do
      begin
        ponto := GetAveCharSize(Canvas);
        ColCount := 6; // data ,produto, entrega, fecha, saldo
        FixedRows := 1;
        FixedCols := 1;
        // ponto.x := 6;
        RowCount := 3;
        // if RowCount = 1 then
        // RowCount := ROwCount + 1;

        // tam da coluna fixa
        ColWidths[0] := ponto.x;
        // Montagem do cabecário de 2 linhas
        // ind2
        colunas := 1;
        linhas := 0;
        Cells[colunas, linhas] := 'Data';
        ColWidths[colunas] := 10 * ponto.x;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Historico ';
        ColWidths[colunas] := 40 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := '   Entrega';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := '     Fecha';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := '     Saldo';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;

        { for i := 1 to 2 do
          Cells[i,linhas] := completestring(Canvas,Cells[i,linhas],ColWidths[i],true);
          for i := 3 to 5 do
          Cells[i,linhas] := completestring(Canvas,Cells[i,linhas],ColWidths[i],false); }

        linhas := FixedRows;
        colunas := FixedCols;

        if tsdo <> 0 then
          begin
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              (dtData1.DateTime - 1));
            Cells[2, linhas] := 'Transporte Sdo Anterior';
            Cells[3, linhas] := ' ';
            Cells[4, linhas] := ' ';
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            INC(linhas, 1);
          end;

        // QrProducao.First;
        // QrFecha.First;
        while (not(qrProducao.eof) and not(QrFecha.eof)) and
          ((tsetor + tcentro) = (qrProducao.fieldbyName('Setor').asString +
          qrProducao.fieldbyName('Gleba').asString)) and
          ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
          QrFecha.fieldbyName('Gleba').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if qrProducao.fieldbyName('DATAp').AsDateTime <=
              QrFecha.fieldbyName('Data').AsDateTime then
              begin
                if (qrProducao.fieldbyName('Datap').AsDateTime < inicio) or
                  (qrProducao.fieldbyName('Datap').AsDateTime > fim) then
                  begin
                    qrProducao.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  qrProducao.fieldbyName('DATAp').AsDateTime);
                Cells[2, linhas] := 'Sua Entrega n/Data';
                Cells[3, linhas] := completestring(Canvas,
                  floattostrf(qrProducao.fieldbyName('totQuant').asFloat +
                  qrProducao.fieldbyName('totQuantRI').asFloat, ffnumber, 11,
                  2), ColWidths[3], false);
                tsdo := tsdo + (qrProducao.fieldbyName('totQuant').asFloat +
                  qrProducao.fieldbyName('totQuantRI').asFloat);
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                qrProducao.next;
              end
            else
              begin
                if (QrFecha.fieldbyName('Data').AsDateTime < inicio) or
                  (QrFecha.fieldbyName('Data').AsDateTime > fim) then
                  begin
                    QrFecha.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  QrFecha.fieldbyName('Data').AsDateTime);
                Cells[4, linhas] := completestring(Canvas,
                  floattostrf(QrFecha.fieldbyName('Quant').asFloat, ffnumber,
                  11, 2), ColWidths[4], false);
                if (QrTotContVend.FieldbyName('SAFRA').asString <>
                  QrFecha.fieldbyName('Safra').asString) or
                  (QrTotContVend.FieldbyName('PROD').asString <>
                  QrFecha.fieldbyName('Prod').asString) or
                  (QrTotContVend.FieldbyName('CONT').asString <>
                  QrFecha.fieldbyName('Cont').asString) then
                  begin
                    tprecounid :=
                      PrecoProduto(QrFecha.fieldbyName('Safra').asString,
                      QrFecha.fieldbyName('PROD').asString,
                      QrFecha.fieldbyName('CONT').asString);
                  end;
                if copy(QrFecha.fieldbyName('Firma').asString, 1, 2) <> '01'
                then
                  Cells[2, linhas] := 'Venda n/Data ' + tprecounid
                else
                  Cells[2, linhas] := 'Venda p/Crédito C/Corrente' + tprecounid;

                tsdo := tsdo - QrFecha.fieldbyName('Quant').asFloat;
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                QrFecha.next;
              end;
            INC(linhas, 1);
          end;
        while not(qrProducao.eof) and
          ((tsetor + tcentro) = (qrProducao.fieldbyName('Setor').asString +
          qrProducao.fieldbyName('Gleba').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (qrProducao.fieldbyName('Datap').AsDateTime < inicio) or
              (qrProducao.fieldbyName('Datap').AsDateTime > fim) then
              begin
                qrProducao.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              qrProducao.fieldbyName('DATAp').AsDateTime);
            // Cells[2,linhas] := '';
            Cells[2, linhas] := 'Sua Entrega n/Data';
            Cells[3, linhas] := completestring(Canvas,
              floattostrf(qrProducao.fieldbyName('totQuant').asFloat +
              qrProducao.fieldbyName('totQuantRI').asFloat, ffnumber, 11, 2),
              ColWidths[3], false);
            tsdo := tsdo + (qrProducao.fieldbyName('totQuant').asFloat +
              qrProducao.fieldbyName('totQuantRI').asFloat);
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            qrProducao.next;
            INC(linhas, 1);
          end;
        while not(QrFecha.eof) and
          ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
          QrFecha.fieldbyName('Gleba').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrFecha.fieldbyName('Data').AsDateTime < inicio) or
              (QrFecha.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrFecha.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              QrFecha.fieldbyName('Data').AsDateTime);
            // Cells[2,linhas] := '';
            Cells[4, linhas] := completestring(Canvas,
              floattostrf(QrFecha.fieldbyName('Quant').asFloat, ffnumber, 11,
              2), ColWidths[4], false);
            if (QrTotContVend.FieldbyName('SAFRA').asString <>
              QrFecha.fieldbyName('Safra').asString) or
              (QrTotContVend.FieldbyName('PROD').asString <>
              QrFecha.fieldbyName('Prod').asString) or
              (QrTotContVend.FieldbyName('CONT').asString <>
              QrFecha.fieldbyName('Cont').asString) then
              begin
                tprecounid := PrecoProduto(QrFecha.fieldbyName('Safra')
                  .asString, QrFecha.fieldbyName('PROD').asString,
                  QrFecha.fieldbyName('CONT').asString);
              end;
            if copy(QrFecha.fieldbyName('Firma').asString, 1, 2) <> '01' then
              Cells[2, linhas] := 'Venda n/Data ' + tprecounid
            else
              Cells[2, linhas] := 'Venda p/Crédito C/Corrente' + tprecounid;

            // Cells[2,linhas] := 'Seu Fechamento n/Data';
            tsdo := tsdo - QrFecha.fieldbyName('Quant').asFloat;
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            QrFecha.next;
            INC(linhas, 1);
          end;
        // Linha de Totais
        // Row := 0;
      end;





  // tsdo := (QrSdoCCPARC.FieldByName('SdoValor').asFloat - QrSdoRECPARC.FieldByName('SdoValor').asFloat);

  sgProd.Visible := true;


  // fim

  with sgProd do
    begin
      Width := 22;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i];
    end;

end;

procedure TfrmCCPArceiro.ApronteDinheiro(linhaParc: Integer);
var
  tsdo, totdeb, totcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;

  inicio, fim: TDateTime;
  tsetor, tcentro: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;
begin

  { if linhaParc < 0 then
    begin
    with SgDinheiro do
    begin
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
    Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
    Cols[ind1].Clear;
    RowCount := 2;
    ColCount := 2;  // data ,produto, entrega, fecha, saldo
    FixedRows := 1;
    FixedCols := 1;


    end;


    exit;
    end;

    tsetor := sgPArceiro.Cells[1,LinhaParc];
    tcentro := sgPArceiro.Cells[2,LinhaParc]; }

  if linhaParc <> -1 then
    begin
      tsetor := sgParceiro.Cells[1, linhaParc];
      tcentro := sgParceiro.Cells[2, linhaParc];
      inicio := strtodate(sgParceiro.Cells[4, linhaParc]);
      fim := strtodate(sgParceiro.Cells[5, linhaParc]);
    end
  else
    begin
      inicio := dtData1.DateTime;
      fim := dtData2.DateTime;
      tcentro := qrParc.fieldbyName('Gleba').asString;
      tsetor := qrParc.fieldbyName('Setor').asString;
    end;
  tsdo := 0;

  tsdo := 0;
  with qrSdoRECPARC do
    begin


      {while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;
      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString) then}

      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(CENTRO = '''+ tcentro +''')';
       Filtered := true;

       if RecordCount > 0 then
          tsdo := fieldbyName('SdoValor').asFloat;
    end;

  with qrSdoCCPARC do
    begin
     { while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString) then}


      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(CENTRO = '''+ tcentro +''')';
       Filtered := true;

        tsdo := tsdo - fieldbyName('SdoValor').asFloat;
    end;

  with QrRECParc do
    begin

      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(CENTRO = '''+ tcentro +''')';
       Filtered := true;

   {   while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next; }
    end;

  with QrCCPARC do
    begin

      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(CENTRO = '''+ tcentro +''')';
       Filtered := true;

      {while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;}
    end;

  sgDinheiro.Enabled := true;

  with sgDinheiro do
    begin

      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      ColCount := 2; // data ,produto, entrega, fecha, saldo
      RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

    end;

  if (tsdo <> 0) or ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor')
    .asString + QrCCPARC.fieldbyName('Centro').asString)) or
    ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
    QrRECParc.fieldbyName('Centro').asString)) then

    with sgDinheiro do
      begin
        ColCount := 6; // data ,produto, entrega, fecha, saldo
        FixedRows := 1;
        FixedCols := 1;
        // ponto.x := 6;
        ponto := GetAveCharSize(Canvas);
        RowCount := 3;
        // if RowCount = 1 then
        // RowCount := RowCount+1;

        // tam da coluna fixa
        ColWidths[0] := ponto.x;
        // Montagem do cabecário de 2 linhas
        // ind2
        colunas := 1;
        linhas := 0;

        ColWidths[colunas] := 10 * ponto.x;
        Cells[colunas, linhas] := 'Data';
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Historico  ';
        ColWidths[colunas] := 40 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Debito';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Credito';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Saldo';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;

        for i := 1 to 2 do
          Cells[i, linhas] := completestring(Canvas, Cells[i, linhas],
            ColWidths[i], true);
        for i := 3 to 5 do
          Cells[i, linhas] := completestring(Canvas, Cells[i, linhas],
            ColWidths[i], false);

        linhas := FixedRows;
        colunas := FixedCols;

        if tsdo <> 0 then
          begin
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              (dtData1.DateTime - 1));
            Cells[2, linhas] := 'Transporte Sdo Anterior';
            Cells[3, linhas] := ' ';
            Cells[4, linhas] := ' ';

            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            INC(linhas, 1);
          end;

        while (not(QrCCPARC.eof) and not(QrRECParc.eof)) and
          ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').asString +
          QrCCPARC.fieldbyName('Centro').asString)) and
          ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
          QrRECParc.fieldbyName('Centro').asString)) do

          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if QrCCPARC.fieldbyName('Data').AsDateTime <=
              QrRECParc.fieldbyName('Data').AsDateTime then
              begin
                if (QrCCPARC.fieldbyName('Data').AsDateTime < inicio) or
                  (QrCCPARC.fieldbyName('Data').AsDateTime > fim) then
                  begin
                    QrCCPARC.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  QrCCPARC.fieldbyName('Data').AsDateTime);
                Cells[2, linhas] := QrCCPARC.fieldbyName('Hist').asString;
                Cells[3, linhas] := completestring(Canvas,
                  floattostrf(QrCCPARC.fieldbyName('Valor').asFloat, ffnumber,
                  11, 2), ColWidths[3], false);
                tsdo := tsdo - QrCCPARC.fieldbyName('Valor').asFloat;
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                QrCCPARC.next;
              end
            else
              begin
                if (QrRECParc.fieldbyName('Data').AsDateTime < inicio) or
                  (QrRECParc.fieldbyName('Data').AsDateTime > fim) then
                  begin
                    QrRECParc.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  QrRECParc.fieldbyName('Data').AsDateTime);
                Cells[4, linhas] := completestring(Canvas,
                  floattostrf(QrRECParc.fieldbyName('Valor').asFloat, ffnumber,
                  11, 2), ColWidths[4], false);
                Cells[2, linhas] := QrRECParc.fieldbyName('Hist').asString;
                tsdo := tsdo + QrRECParc.fieldbyName('Valor').asFloat;
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                QrRECParc.next;
              end;
            INC(linhas, 1);
          end;
        while not(QrCCPARC.eof) and
          ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').asString +
          QrCCPARC.fieldbyName('Centro').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrCCPARC.fieldbyName('Data').AsDateTime < inicio) or
              (QrCCPARC.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrCCPARC.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              QrCCPARC.fieldbyName('Data').AsDateTime);
            Cells[2, linhas] := QrCCPARC.fieldbyName('Hist').asString;
            Cells[3, linhas] := completestring(Canvas,
              floattostrf(QrCCPARC.fieldbyName('Valor').asFloat, ffnumber, 11,
              2), ColWidths[3], false);
            tsdo := tsdo - QrCCPARC.fieldbyName('Valor').asFloat;
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            QrCCPARC.next;
            INC(linhas, 1);
          end;
        while not(QrRECParc.eof) and
          ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
          QrRECParc.fieldbyName('Centro').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrRECParc.fieldbyName('Data').AsDateTime < inicio) or
              (QrRECParc.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrRECParc.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              QrRECParc.fieldbyName('Data').AsDateTime);
            Cells[4, linhas] := completestring(Canvas,
              floattostrf(QrRECParc.fieldbyName('Valor').asFloat, ffnumber, 11,
              2), ColWidths[4], false);
            Cells[2, linhas] := QrRECParc.fieldbyName('Hist').asString;
            tsdo := tsdo + QrRECParc.fieldbyName('Valor').asFloat;
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            QrRECParc.next;
            INC(linhas, 1);
          end;
        // Linha de Totais

      end;


  // tsdo := (QrSdoCCPARC.FieldByName('SdoValor').asFloat - QrSdoRECPARC.FieldByName('SdoValor').asFloat);

  sgDinheiro.Visible := true;

  with sgDinheiro do
    begin
      Width := 22;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i];
    end;

end;

function TfrmCCPArceiro.TotaisProduto(tsetor, tcentro, tcodparc: string;
  inicio, fim: TDate): TObjSoma;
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
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;
      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString) then
        begin
          result.sdoant :=
            (fieldbyName('SdoQPA').asFloat + fieldbyName('SdoQRI').asFloat);
          result.Producao_Pa :=
            (fieldbyName('SdoQPA').asFloat + fieldbyName('SdoQRI').asFloat);
          result.Producao := result.sdoant + fieldbyName('SdoQ_FR').asFloat;
          result.RI := fieldbyName('SdoQRI').asFloat;
        end;
    end;

  with qrSdoFecha do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString) then
        begin
          result.sdoant := result.sdoant - fieldbyName('SdoQFecha').asFloat;
          result.Vendas := result.Vendas + fieldbyName('SdoQFecha').asFloat;
        end;
    end;

  with qrProducao do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
    end;

  with QrFecha do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;
    end;

  while not(qrProducao.eof) and
    ((tsetor + tcentro) = (qrProducao.fieldbyName('Setor').asString +
    qrProducao.fieldbyName('Gleba').asString)) do
    begin
      if (qrProducao.fieldbyName('Datap').AsDateTime >= inicio) and
        (qrProducao.fieldbyName('Datap').AsDateTime <= fim) then
        begin
          result.credito := result.credito +
            (qrProducao.fieldbyName('totQuant').asFloat + qrProducao.fieldbyName
            ('totQuantRI').asFloat);
          result.Producao_Pa := result.Producao_Pa + qrProducao.fieldbyName
            ('totQuant').asFloat + qrProducao.fieldbyName('totQuantRI').asFloat;
          result.Producao := result.Producao + qrProducao.fieldbyName
            ('totQuantFr').asFloat + qrProducao.fieldbyName('totQuant').asFloat
            + qrProducao.fieldbyName('totQuantRI').asFloat;
          result.RI := result.RI + qrProducao.fieldbyName('totQuantRI').asFloat;
        end;
      qrProducao.next;
    end;
  while not(QrFecha.eof) and
    ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
    QrFecha.fieldbyName('Gleba').asString)) do
    begin
      if (QrFecha.fieldbyName('Data').AsDateTime >= inicio) and
        (QrFecha.fieldbyName('Data').AsDateTime <= fim) then
        begin
          result.debito := result.debito + QrFecha.fieldbyName('Quant').asFloat;
          result.Vendas := result.Vendas + QrFecha.fieldbyName('Quant').asFloat;
        end;
      QrFecha.next;
    end;
  result.sdoatual := result.sdoant + result.credito - result.debito;

  // Possibilidade de investigar e somar saldos de produtos de contratos passados
  { tproduto := '';
    if (cbProduto.ItemIndex > - 1)  then
    tproduto := TobjDoc(cbProduto.Items.Objects[cbProduto.ItemIndex]).tdoc;

    if tproduto = '' then exit;

    with QrContratos do
    begin
    Close;
    ParambyName('PData2').AsDateTime := Inicio;
    ParambyName('PCOD').AsString := tcodparc;

    Open;
    end;

    while not QrContratos.eof do
    begin
    qrPassadoProd.ParambyName('PData2').AsDateTime := QrContratos.FieldbyName('FIM').asDateTime;
    qrPassadoProd.ParambyName('PData1').AsDateTime := QrContratos.FieldbyName('INICIO').asDateTime;
    qrPassadoProd.ParambyName('PCENTRO').AsString  := QrContratos.FieldbyName('Gleba').asString;

    qrPassadoProd.ParambyName('PPROD').AsString := tproduto;       //QrContratos.FieldbyName('Prod').asString;
    qrPassadoProd.Open;
    result.sdopassado := result.sdopassado + (qrPassadoProd.FieldByName('SdoQPA').asFloat+qrPassadoProd.FieldByName('SdoQRI').asFloat);
    qrPassadoProd.Close;

    qrPassadoFecha.ParambyName('PData2').AsDateTime := QrContratos.FieldbyName('FIM').asDateTime;
    qrPassadoFecha.ParambyName('PData1').AsDateTime := QrContratos.FieldbyName('INICIO').asDateTime;
    qrPassadoFecha.ParambyName('PCENTRO').AsString  := QrContratos.FieldbyName('Gleba').asString;

    qrPassadoFecha.ParambyName('PPROD').AsString := tproduto;       //QrContratos.FieldbyName('Prod').asString;
    qrPassadoFecha.Open;
    result.sdopassado := result.sdopassado - qrPassadoFecha.FieldByName('SdoQFecha').asFloat;
    qrPassadoFecha.Close;

    QrContratos.Next;

    end;
    QrContratos.close;
    result.sdoant := result.sdoant + result.sdoPassado;
    result.sdoatual := result.sdoant + result.credito - result.debito; }

end;

function TfrmCCPArceiro.TotaisDinheiro(tsetor, tcentro: string;
  inicio, fim: TDate): TObjSoma;
var
  i: Integer;
begin
  result := TObjSoma.Create;
  result.sdoant := 0.00;
  result.debito := 0.00;
  result.credito := 0.00;
  result.sdoatual := 0.00;
  if tcentro = ' 907' then
    begin
      result.sdoatual := 0.00;
    end;
  with qrSdoRECPARC do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;
      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString) then
        result.sdoant := fieldbyName('SdoValor').asFloat;
    end;

  with qrSdoCCPARC do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
      if (tsetor + tcentro) = (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString) then
        result.sdoant := result.sdoant - fieldbyName('SdoValor').asFloat;
    end;

  with QrRECParc do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
    end;

  with QrCCPARC do
    begin
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;
    end;

  while not(QrCCPARC.eof) and
    ((tsetor + tcentro) = (QrCCPARC.fieldbyName('Setor').asString +
    QrCCPARC.fieldbyName('Centro').asString)) do
    begin
      if (QrCCPARC.fieldbyName('Data').AsDateTime >= inicio) and
        (QrCCPARC.fieldbyName('Data').AsDateTime <= fim) then
        result.debito := result.debito + QrCCPARC.fieldbyName('Valor').asFloat;
      QrCCPARC.next;
    end;

  while not(QrRECParc.eof) and
    ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
    QrRECParc.fieldbyName('Centro').asString)) do
    begin
      if (QrRECParc.fieldbyName('Data').AsDateTime >= inicio) and
        (QrRECParc.fieldbyName('Data').AsDateTime <= fim) then
        result.credito := result.credito + QrRECParc.fieldbyName
          ('Valor').asFloat;
      QrRECParc.next;
    end;

  result.sdoatual := result.sdoant + result.credito - result.debito;

end;

procedure TfrmCCPArceiro.sgParceiroSelectCell(Sender: TObject;
  ACol, ARow: Integer; var CanSelect: Boolean);
begin
  ApronteProduto(ARow);
  ApronteDinheiro(ARow);
  ApronteResultado(ARow);
  ApronteResumo(sgParceiro.Row);
end;

procedure TfrmCCPArceiro.sgParceiroEnter(Sender: TObject);
begin
  // with Sender as TStringGrid do
  // begin
  // color := clBackGround;
  // end;
end;

procedure TfrmCCPArceiro.sgParceiroExit(Sender: TObject);
begin
  // with Sender as TStringGrid do
  // begin
  // color := clWindow;
  // end;
end;

procedure TfrmCCPArceiro.sbImpClick(Sender: TObject);
begin
  errodoquery := false;
 {$ifndef QR}


  _OpenWindow(TfrmQrCc, frmQrCc);

  frmQrCc.QuickRep1.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataSet := qrParc;
  frmQrCc.QrDbOutorgado.DataField := 'Nome';
  frmQrCc.QrDbGleba.DataSet := qrParc;
  frmQrCc.QrDbGleba.DataField := 'Gleba';

  frmQrCc.QRLabPeriodo.caption := 'Periodo:' + FormatDateTime('dd/mm/yyyy',
    dtData1.DateTime) + '  a  ' + FormatDateTime('dd/mm/yyyy',
    dtData2.DateTime);

  frmQrCc.QuickRep1.Preview;

  frmQrCc.Close;
{$endif}
end;

procedure TfrmCCPArceiro.ApronteResultado(linhaParc: Integer);
var
  tsdo, totdeb, totcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;
  inicio, fim: TDateTime;

  tsetor, tcentro, tprecounid: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;
begin

  if linhaParc <> -1 then
    begin
      tsetor := sgParceiro.Cells[1, linhaParc];
      tcentro := sgParceiro.Cells[2, linhaParc];
      inicio := strtodate(sgParceiro.Cells[4, linhaParc]);
      fim := strtodate(sgParceiro.Cells[5, linhaParc]);
    end
  else
    begin
      inicio := dtData1.DateTime;
      fim := dtData2.DateTime;
      tcentro := qrParc.fieldbyName('Gleba').asString;
      tsetor := qrParc.fieldbyName('Setor').asString;
    end;
  tsdo := 0;
  tprecounid := '';

  with QrRECParc do
    begin

      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(CENTRO = '''+ tcentro +''')';
       Filtered := true;

      {while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Centro').asString)) do
        next;}
    end;

  with QrFecha do
    begin

      Filter := '(SETOR = '''+ tsetor +''')  AND '+
        '(GLEBA = '''+ tcentro +''')';
       Filtered := true;
{
      while (not(bof = true)) and
        ((tsetor + tcentro) <= (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        prior;

      while (not(eof = true)) and
        ((tsetor + tcentro) > (fieldbyName('Setor').asString +
        fieldbyName('Gleba').asString)) do
        next;}
    end;

  sgResult.Enabled := true;

  with sgResult do
    begin

      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      ColCount := 2; // data ,produto, entrega, fecha, saldo
      RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

    end;

  if (tsdo <> 0) or ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString
    + QrFecha.fieldbyName('Gleba').asString)) or
    ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
    QrRECParc.fieldbyName('Centro').asString)) then

    with sgResult do
      begin
        ColCount := 6; // data ,produto, entrega, fecha, saldo
        FixedRows := 1;
        FixedCols := 1;
        // ponto.x := 6;
        ponto := GetAveCharSize(Canvas);
        RowCount := 3;
        // if RowCount = 1 then
        // RowCount := RowCount+1;

        // tam da coluna fixa
        ColWidths[0] := ponto.x;
        // Montagem do cabecário de 2 linhas
        // ind2
        colunas := 1;
        linhas := 0;

        ColWidths[colunas] := 10 * ponto.x;
        Cells[colunas, linhas] := 'Data';
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Historico  ';
        ColWidths[colunas] := 40 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Fechas    ';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Pagamentos';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;
        INC(colunas, 1);

        Cells[colunas, linhas] := 'Saldo';
        ColWidths[colunas] := 11 * ponto.x;
        // Canvas.TextWidth(Cells[colunas,linhas])+4;

        for i := 1 to 2 do
          Cells[i, linhas] := completestring(Canvas, Cells[i, linhas],
            ColWidths[i], true);
        for i := 3 to 5 do
          Cells[i, linhas] := completestring(Canvas, Cells[i, linhas],
            ColWidths[i], false);

        linhas := FixedRows;
        colunas := FixedCols;

        if tsdo <> 0 then
          begin
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              (dtData1.DateTime - 1));
            Cells[2, linhas] := 'Transporte Sdo Anterior';
            Cells[3, linhas] := ' ';
            Cells[4, linhas] := ' ';

            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            INC(linhas, 1);
          end;

        while (not(QrFecha.eof) and not(QrRECParc.eof)) {and
          ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
          QrFecha.fieldbyName('Gleba').asString)) and
          ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
          QrRECParc.fieldbyName('Centro').asString))} do

          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if QrFecha.fieldbyName('Data').AsDateTime <=
              QrRECParc.fieldbyName('Data').AsDateTime then
              begin
                if (QrFecha.fieldbyName('Data').AsDateTime < inicio) or
                  (QrFecha.fieldbyName('Data').AsDateTime > fim) then
                  begin
                    QrFecha.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  QrFecha.fieldbyName('Data').AsDateTime);
                if (QrTotContVend.FieldbyName('SAFRA').asString <>
                  QrFecha.fieldbyName('Safra').asString) or
                  (QrTotContVend.FieldbyName('PROD').asString <>
                  QrFecha.fieldbyName('Prod').asString) or
                  (QrTotContVend.FieldbyName('CONT').asString <>
                  QrFecha.fieldbyName('Cont').asString) then
                  begin
                    tprecounid :=
                      PrecoProduto(QrFecha.fieldbyName('Safra').asString,
                      QrFecha.fieldbyName('PROD').asString,
                      QrFecha.fieldbyName('CONT').asString);
                  end;
                if copy(QrFecha.fieldbyName('Firma').asString, 1, 2) <> '01'
                then
                  Cells[2, linhas] := 'Venda n/Data ' + tprecounid
                else
                  Cells[2, linhas] := 'Venda p/Crédito C/Corrente' + tprecounid;

                Cells[3, linhas] := completestring(Canvas,
                  floattostrf(QrFecha.fieldbyName('Valor').asFloat, ffnumber,
                  11, 2), ColWidths[3], false);
                tsdo := tsdo + QrFecha.fieldbyName('Valor').asFloat;
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                QrFecha.next;
              end
            else
              begin
                if (QrRECParc.fieldbyName('Data').AsDateTime < inicio) or
                  (QrRECParc.fieldbyName('Data').AsDateTime > fim) then
                  begin
                    QrRECParc.next;
                    continue;
                  end;
                Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
                  QrRECParc.fieldbyName('Data').AsDateTime);
                Cells[4, linhas] := completestring(Canvas,
                  floattostrf(QrRECParc.fieldbyName('Valor').asFloat, ffnumber,
                  11, 2), ColWidths[4], false);
                Cells[2, linhas] := QrRECParc.fieldbyName('Hist').asString;
                tsdo := tsdo - QrRECParc.fieldbyName('Valor').asFloat;
                Cells[5, linhas] := completestring(Canvas,
                  floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
                QrRECParc.next;
              end;
            INC(linhas, 1);
          end;
        while not(QrFecha.eof) and
          ((tsetor + tcentro) = (QrFecha.fieldbyName('Setor').asString +
          QrFecha.fieldbyName('Gleba').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrFecha.fieldbyName('Data').AsDateTime < inicio) or
              (QrFecha.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrFecha.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              QrFecha.fieldbyName('Data').AsDateTime);
            if (QrTotContVend.FieldbyName('SAFRA').asString <>
              QrFecha.fieldbyName('Safra').asString) or
              (QrTotContVend.FieldbyName('PROD').asString <>
              QrFecha.fieldbyName('Prod').asString) or
              (QrTotContVend.FieldbyName('CONT').asString <>
              QrFecha.fieldbyName('Cont').asString) then
              begin
                tprecounid := PrecoProduto(QrFecha.fieldbyName('Safra')
                  .asString, QrFecha.fieldbyName('PROD').asString,
                  QrFecha.fieldbyName('CONT').asString);
              end;
            if copy(QrFecha.fieldbyName('Firma').asString, 1, 2) <> '01' then
              Cells[2, linhas] := 'Venda n/Data ' + tprecounid
            else
              Cells[2, linhas] := 'Venda p/Crédito C/Corrente' + tprecounid;

            Cells[3, linhas] := completestring(Canvas,
              floattostrf(QrFecha.fieldbyName('Valor').asFloat, ffnumber, 11,
              2), ColWidths[3], false);
            tsdo := tsdo + QrFecha.fieldbyName('Valor').asFloat;
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            QrFecha.next;
            INC(linhas, 1);
          end;
        while not(QrRECParc.eof) and
          ((tsetor + tcentro) = (QrRECParc.fieldbyName('Setor').asString +
          QrRECParc.fieldbyName('Centro').asString)) do
          begin
            if (RowCount - 1) < linhas then
              RowCount := linhas + 1;
            if (QrRECParc.fieldbyName('Data').AsDateTime < inicio) or
              (QrRECParc.fieldbyName('Data').AsDateTime > fim) then
              begin
                QrRECParc.next;
                continue;
              end;
            Cells[1, linhas] := FormatDateTime('dd/mm/yyyy',
              QrRECParc.fieldbyName('Data').AsDateTime);
            Cells[4, linhas] := completestring(Canvas,
              floattostrf(QrRECParc.fieldbyName('Valor').asFloat, ffnumber, 11,
              2), ColWidths[4], false);
            Cells[2, linhas] := QrRECParc.fieldbyName('Hist').asString;
            tsdo := tsdo - QrRECParc.fieldbyName('Valor').asFloat;
            Cells[5, linhas] := completestring(Canvas,
              floattostrf(tsdo, ffnumber, 11, 2), ColWidths[5], false);
            QrRECParc.next;
            INC(linhas, 1);
          end;
      end;

  sgResult.Visible := true;

  with sgResult do
    begin
      Width := 22;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i];
    end;

end;

procedure TfrmCCPArceiro.ApronteResumo(linhaParc: Integer);
var
  tsdo, totdeb, totcre: double;
  // guarde : TObjDoc;
  ponto: Tpoint;
  inicio, fim: TDateTime;

  tsetor, tcentro, tproduto, tprecounid: string;
  // dia,mes,ano:word;
  i, ind1, colunas, linhas: Integer;
  somaprod: TObjSoma;
begin
  somaprod := TObjSoma.Create;
  somaprod.Producao := 0;
  somaprod.Vendas := 0;

  if linhaParc <> -1 then
    begin
      tsetor := sgParceiro.Cells[1, linhaParc];
      tcentro := sgParceiro.Cells[2, linhaParc];
      inicio := strtodate(sgParceiro.Cells[4, linhaParc]);
      fim := strtodate(sgParceiro.Cells[5, linhaParc]);
      if sgParceiro.Objects[1, linhaParc] <> nil then
        somaprod := TObjSoma(sgParceiro.Objects[1, linhaParc]);
    end
  else
    begin
      inicio := dtData1.DateTime;
      fim := dtData2.DateTime;
      tcentro := qrParc.fieldbyName('Gleba').asString;
      tsetor := qrParc.fieldbyName('Setor').asString;

    end;
  tsdo := 0;
  tprecounid := '';

  with SgResumo do
    begin

      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;
      ColCount := 2;
      RowCount := 2;
      FixedRows := 1;
      FixedCols := 1;

    end;

  { if (tsdo <> 0) or ((tsetor+tcentro) = (QrFecha.fieldbyName('Setor').asString + QrFecha.fieldbyName('Gleba').asString))
    or ((tsetor+tcentro) = (QrRecParc.fieldbyName('Setor').asString + QrrecPArc.fieldbyName('Centro').asString))
    then }
  tproduto := '';
  if (cbProduto.ItemIndex > -1) then
    tproduto := trim(cbProduto.Items.Strings[cbProduto.ItemIndex]);

  if tproduto = '' then
    EXIT;

  with SgResumo do
    begin
      ColCount := 6; // data ,produto, entrega, fecha, saldo
      FixedRows := 1;
      FixedCols := 1;
      // ponto.x := 6;
      ponto := GetAveCharSize(Canvas);
      RowCount := 3;
      // if RowCount = 1 then
      // RowCount := RowCount+1;

      // tam da coluna fixa
      ColWidths[0] := ponto.x;
      // Montagem do cabecário de 2 linhas
      // ind2

      linhas := 0;
      linhas := FixedRows;

      colunas := 1;

      Cells[colunas, linhas] := 'TOTAL ' + tproduto +
        ' Produzido No Periodo do Contrato';
      ColWidths[colunas] := 45 * ponto.x;
      // Canvas.TextWidth(Cells[colunas,linhas])+4;
      INC(colunas, 1);

      ColWidths[colunas] := 15 * ponto.x;
      Cells[colunas, linhas] := completestring(Canvas,
        trim(floattostrf(somaprod.Producao, ffnumber, 11, 2)) + ' Kgs',
        ColWidths[colunas], false);
      INC(colunas, 1);

      if tproduto = 'CACAU' then
        begin
          ColWidths[colunas] := 15 * ponto.x;
          Cells[colunas, linhas] := completestring(Canvas,
            trim(floattostrf(ConvertaUnid('KG', 'ARR', somaprod.Producao),
            ffnumber, 11, 2)) + ' @', ColWidths[colunas], false);
          INC(colunas, 1);
        end;

      INC(linhas, 1);
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      Cells[1, linhas] := 'PARTILHA DO PARCEIRO OUTORGADO';
      Cells[2, linhas] := completestring(Canvas,
        trim(floattostrf(somaprod.Producao_Pa, ffnumber, 11, 2)) + ' Kgs',
        ColWidths[2], false);
      if tproduto = 'CACAU' then
        begin
          Cells[3, linhas] := completestring(Canvas,
            trim(floattostrf(ConvertaUnid('KG', 'ARR', somaprod.Producao_Pa),
            ffnumber, 11, 2)) + ' @', ColWidths[3], false);
        end;

      INC(linhas, 1);
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      Cells[1, linhas] := '(-)PAGAMENTOS FEITOS PELO PARCEIRO OUTORGADO:';

      INC(linhas, 1);
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      Cells[1, linhas] := ' Remuneração de Investimento';
      Cells[2, linhas] := completestring(Canvas,
        trim(floattostrf(somaprod.RI, ffnumber, 11, 2)) + ' Kgs',
        ColWidths[2], false);
      if tproduto = 'CACAU' then
        begin
          Cells[3, linhas] := completestring(Canvas,
            trim(floattostrf(ConvertaUnid('KG', 'ARR', somaprod.RI), ffnumber,
            11, 2)) + ' @', ColWidths[3], false);
        end;

      { INC(Linhas,1);
        if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
        Cells[1,linhas] := ' Beneficiamento';
        Cells[2,linhas] := CompleteString(Canvas,trim(floattostrf(SomaProd.RI,ffnumber,11,2)) +' Kgs',ColWidths[2],false);
        if tproduto = 'CACAU' then
        begin
        Cells[3,linhas] :=  CompleteString(Canvas,trim(floattostrf(ConvertaUnid('KG','ARR',SomaProd.RI),ffnumber,11,2)) +' @',ColWidths[3],false);
        end;

        INC(Linhas,1);
        if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
        Cells[1,linhas] := ' Transporte';
        Cells[2,linhas] := CompleteString(Canvas,trim(floattostrf(SomaProd.RI,ffnumber,11,2)) +' Kgs',ColWidths[2],false);
        if tproduto = 'CACAU' then
        begin
        Cells[3,linhas] :=  CompleteString(Canvas,trim(floattostrf(ConvertaUnid('KG','ARR',SomaProd.RI),ffnumber,11,2)) +' @',ColWidths[3],false);
        end;
        INC(Linhas,1);

        if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
        Cells[1,linhas] := '=SALDO LÍQUIDO PARCEIRO OUTORGADO';
        Cells[2,linhas] := CompleteString(Canvas,trim(floattostrf(SomaProd.RI,ffnumber,11,2)) +' Kgs',ColWidths[2],false);
        if tproduto = 'CACAU' then
        begin
        Cells[3,linhas] :=  CompleteString(Canvas,trim(floattostrf(ConvertaUnid('KG','ARR',SomaProd.RI),ffnumber,11,2)) +' @',ColWidths[3],false);
        end;

        if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
        Cells[1,linhas] := 'VENDAS DO PACEIRO NO PERIODO';
        Cells[2,linhas] := CompleteString(Canvas,trim(floattostrf(SomaProd.RI,ffnumber,11,2)) +' Kgs',ColWidths[2],false);
        if tproduto = 'CACAU' then
        begin
        Cells[3,linhas] :=  CompleteString(Canvas,trim(floattostrf(ConvertaUnid('KG','ARR',SomaProd.RI),ffnumber,11,2)) +' @',ColWidths[3],false);
        end;

        if (RowCount-1) < linhas then
        RowCount := Linhas + 1 ;
        Cells[1,linhas] := 'SALDO LIQUIDO EM PRODUTO';
        Cells[2,linhas] := CompleteString(Canvas,trim(floattostrf(SomaProd.RI,ffnumber,11,2)) +' Kgs',ColWidths[2],false);
        if tproduto = 'CACAU' then
        begin
        Cells[3,linhas] :=  CompleteString(Canvas,trim(floattostrf(ConvertaUnid('KG','ARR',SomaProd.RI),ffnumber,11,2)) +' @',ColWidths[3],false);
        end; }

    end;

  SgResumo.Visible := true;

  with SgResumo do
    begin
      Width := 22;
      for i := 0 to (ColCount - 1) do
        Width := Width + ColWidths[i];
    end;

end;

procedure TfrmCCPArceiro.SpeedButton1Click(Sender: TObject);
begin
  if qrParc.active = false then
    EXIT;
{$ifndef QR}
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

  frmQrCCParc.QRLabPeriodo.caption := 'Periodo:' + FormatDateTime('dd/mm/yyyy',
    dtData1.DateTime) + '  a  ' + FormatDateTime('dd/mm/yyyy',
    dtData2.DateTime);

  frmQrCCParc.QuickRep1.PreviewModal;
  frmQrCCParc.Close;
 {$endif}
end;

procedure TfrmCCPArceiro.FormCreate(Sender: TObject);

begin

  errodoquery := true;
end;

function TfrmCCPArceiro.PrecoProduto(tsafra, tprod, tcont: string): string;
var
  tpreco: double;
  tunid: string;
  str : string;
begin

   str :=     'Select safra,prod,cont , SUM(QUANT) totQuant, SUM(VALOR) totVenda from PFECHA'+
              ' where SAFRA = '''+tsafra+'''   '+
              ' and PROD = '''+tprod+''' '+
              ' and CONT = '''+tcont + ''' '+
              ' Group by prod,safra,cont';

  QrTotContVend := DevolveQuery(str,dmadofinan.PATH_TRABALHO,'',qrtotcontvend);

  tpreco := QrTotContVend.fieldbyName('TotVenda').asFloat /
    QrTotContVend.fieldbyName('TotQuant').asFloat;
  if QrFecha.fieldbyName('Prod').asString = '  1' then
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
  if (POS('KG', UpperCase(un_orig)) <> 0) and
    (POS('ARR', UpperCase(un_dest)) <> 0) then
    // begin
    try
      result := strtofloat(floattostrf(numero / 15, ffFixed, 12, 3));
    except
      showMessage('Erro Conversão');
    end;
end;

procedure TfrmCCPArceiro.FormClose(Sender: TObject; var Action: TCloseAction);
begin
{$ifndef QR}
  If ExisteForm(TfrmQrCCParc, frmQrCCParc) then
    begin
      try
        frmQrCCParc.Close;
      except
        abort;
        EXIT;
      end;
    end
  else
    begin
      if qrParc.active then
        qrParc.Close;
      if QrFecha.active then
        QrFecha.Close;
      if qrProducao.active then
        qrProducao.Close;
      if qrSdoFecha.active then
        qrSdoFecha.Close;
      if qrSdoProd.active then
        qrSdoProd.Close;

    end;
  {$endif}
  Action := CAFREE;

end;

end.
