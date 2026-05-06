unit fRelDeposito;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, Grids, StdCtrls, Spin, Buttons, ExtCtrls, Db, // DBTables, funcoes,
  QuickRpt, QrCtrls, ntableado,
  Printers, funcoes_estoque, AdoDb, funcoes_server, DBXJSON,
  // funcoes_conversao,
  System.JSON, funcoes_excel, ExcelXP, funcoes_uti, funcoes_conversao,
  estoque_atualiza, Vcl.DBGrids, System.Actions, Vcl.ActnList, Math;

type
  TFrmRelDeposito = class(TForm)
    Panel1: TPanel;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    Label2: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    CbItens: TComboBox;
    Label5: TLabel;
    cbDeposito: TComboBox;
    dsItens: TDataSource;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    TabSheet2: TTabSheet;
    sbTeste: TSpeedButton;
    sbImpDetalhe: TSpeedButton;
    btnAtual: TButton;
    dsMestre: TDataSource;
    dbGridMestre: TDBGrid;
    dsDetalhe: TDataSource;
    DBGDetalhe: TDBGrid;
    SaveDialog1: TSaveDialog;
    ActionList1: TActionList;
    Action1: TAction;
    AcNecessita_Atualizar: TAction;
    procedure sbBotaoOkClick(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure sbImpDetalheClick(Sender: TObject);

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    // procedure btnAtualClick(Sender: TObject);

    procedure sbTesteClick(Sender: TObject);
    procedure Action1Update(Sender: TObject);
    procedure AcNecessita_AtualizarUpdate(Sender: TObject);
    procedure AcNecessita_AtualizarExecute(Sender: TObject);
    procedure rbCheckItemClick(Sender: TObject);
    // procedure RBCodigoClick(Sender: TObject);
    // procedure rbAlfaClick(Sender: TObject);

  private
    { Private declarations }
    AdoMestre, adoDetalhe, QrItensEntrada, QrItensSaida, QrSdoEnt,
      QrSdoSai: TadoDataset;
    QrMovEst: TadoDataset;
    oFiltro, ofiltroDetalhe: TAdoFiltroEspecial;
    ExcelApplication1: TExcelApplication;
    pesquisaAtiva: Boolean;
    dataref: Tdate;
    necessita_atualizar: Boolean;

    ultinicio, ultfim: Tdatetime;
    ultdeposito: string;

    procedure Montegrids(tipo: Boolean);
    procedure MontegridDetalhe(ListaDep: TStrings);
    function CrieTabelaDetalhe(ListaDep: TStrings): TadoDataset;

  public
    procedure ApronteDetalhe(); // geral
    // procedure ApronteDetalheDeposito(); //especifico
  end;

  TImpInfo = class(TObject)
    sgMestre: TStringGrid;
    sgDetalhe: TStringGrid;
    SBCabecalho: TStatusBar;
    sbTotais: TStatusBar;
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

  { TQRBandType = (rbTitle, rbPageHeader, rbDetail, rbPageFooter, rbSummary,
    rbGroupHeader, rbGroupFooter, rbSubDetail, rbColumnHeader,
    rbOverlay, rbChild); }
function Prepare_MestreDetalhe_String(ObjInfo: TImpInfo): Boolean;

var
  FrmRelDeposito: TFrmRelDeposito;
  Col_Fixas: integer = 0;

implementation

uses fQRComparaQuadras, fQRQuadras, fqr1, u_dmadofinan; // dmtrabalho,
{$R *.DFM}

procedure TFrmRelDeposito.sbBotaoOkClick(Sender: TObject);

var
  tdir, tcod, TDeposito: string;
  i, ind1, colunas, linhas, j, num: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  str, datastring: string;
  data1, data2, inicio, fim: Tdatetime;
  Ano, Mes, Dia: word;
  tsdo: single;
  tarea, totarea, tquant: double;
  // AdoMestrefiltro : TAdoDataset;
  adoTRansferidos: TadoDataset;
  listTable: TList;
  oJson: TJsonArray;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e

  // AdoMestrefiltro := TAdoDataset.Create(self);
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  PageControl1.TabIndex := 0;
  pesquisaAtiva := false;
  necessita_atualizar := false;

 {}
  TDeposito := '';
  if (cbDeposito.ItemIndex > -1) then
    TDeposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
  tcod := '';
  CbItens.ItemIndex := CbItens.Items.IndexOf(CbItens.Text);
  if (CbItens.ItemIndex > -1) then
      tcod := NovoObj(CbItens.Items.Objects[CbItens.ItemIndex]).cod;


  IF (dmadofinan.UD_APIMODO) or (dmadofinan.ApiDBF = 1) then
  BEGIN

      IF ((ultdeposito <> TDeposito) or (dtData1.Date <> ultinicio) or
        (dtData2.Date <> ultfim)) then
      BEGIN
        if (AdoMestre <> nil) then
           AdoMestre.Destroy;
        AdoMestre := TAdoDataSet.Create(self);
        ultdeposito := TDeposito;
        ultinicio := dtData1.Date;
        ultfim := dtData2.Date;
        listTable := TList.Create;
        listTable.Add(AdoMestre); // Vendas
        listTable.Add(QrMovEst);
        oJson := TJsonArray.Create;
        oJson.Add('Inicio=' + FormatDateTime('yyyy-mm-dd', dtData1.Date));
        oJson.Add('Fim=' + FormatDateTime('yyyy-mm-dd', dtData2.Date));
        oJson.Add('deposito=' + TDeposito);
        oJson.Add('sp_numero=215');
        listTable := Devolve_SP_MULTI(oJson, listTable);
        AdoMestre := TadoDataset(listTable[0]);
        QrMovEst := TadoDataset(listTable[1]);
      END;
      if tcod <> '' then
      BEGIN
         AdoMestre.Filter := 'COD = '''+tcod+'''';
         AdoMestre.Filtered := true;
      END
      ELSE
      BEGIN
         AdoMestre.Filter := '';
         AdoMestre.Filtered := false;
      END;
      AdoMestre.Sort := 'COD';


  END
  ELSE
  BEGIN
    if (dmadofinan.ApiDBf <> 1) then
        exit();

    datastring := '';
    if TDeposito <> '' then
      datastring := ' and (DEPOSITO = ''' + TDeposito + ''') ';
    if tcod <> '' then
      datastring := datastring + ' and (CADEST.COD = ''' + tcod + ''') ';


    str := 'Select cadest.Cod,cadest.DESC as Descr ,Cadest.UNID, sum(movest.Quant) as tot,sum(movest.VALOR) as totValor '
      + ' FROM Cadest, ' + ' Movest WHERE (cadest.cod = movest.cod) AND ' +
      ' ( MOVEST.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') ' + ' and CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''') ) ' + ' and (TIPO = ''E'') ';
    if (TDeposito = '') then
      str := str + ' and (TIPO2 <> ''T'') ';
    str := str + datastring +
      ' group by cadest.cod,cadest.DESC,Cadest.UNID order by cadest.cod';

    QrItensEntrada := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrItensEntrada);

    str := 'Select cadest.Cod,cadest.DESC as Descr, Cadest.UNID,sum(movest.Quant) as tot ,sum(movest.VALOR) as totValor FROM Cadest, '
      + 'Movest WHERE (cadest.cod = movest.cod) AND ' +
      ' ( MOVEST.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') ' + ' and CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''') ) ' + ' and (TIPO = ''S'') ';
    if (TDeposito = '') then
      str := str + ' and (TIPO2 <> ''T'') ';
    str := str + datastring +

      ' group by cadest.cod,cadest.DESC,Cadest.UNID order by cadest.cod';

    QrItensSaida := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      QrItensSaida);

    str := 'Select cadest.Cod,cadest.DESC as Descr ,Cadest.UNID,sum(movest.Quant) as tot,sum(movest.Valor) as totValor, '
      + ' SUM(iif((tipo2<>''T''),movest.QUANT,0.0000)) as ant_QUANTENT, ' +
      ' SUM(iif((tipo2<>''T'') ,movest.VALOR,0.00)) as ant_VALORENT ' +
      ' FROM Cadest as Cadest ' +
      'LEFT OUTER JOIN  Movest ON (cadest.cod = movest.cod) WHERE ' +
      ' ( MOVEST.DATA < CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData1.Date) +
      ''')) ' + 'AND (MOVEST.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ')) ' +
      ' and (TIPO = ''E'') ';
    if (TDeposito = '') then
      str := str + ' and (TIPO2 <> ''T'') ';
    str := str + datastring +
      ' group by cadest.cod,cadest.DESC,Cadest.UNID order by cadest.cod';

    QrSdoEnt := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoEnt);

    str := 'Select cadest.Cod,cadest.DESC as Descr, Cadest.UNID,sum(movest.Quant) as tot, sum(movest.Valor) as totvalor, '
      + ' SUM(iif((tipo2<>''T''),movest.QUANT,0.0000)) as ant_QUANTSAI, ' +
      ' SUM(iif((tipo2<>''T'') ,movest.VALOR,0.00)) as ant_VALORSAI ' +
      ' FROM Cadest as Cadest ' +
      'LEFT OUTER JOIN  Movest ON (cadest.cod = movest.cod) WHERE ' +
      ' ( MOVEST.DATA < CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData1.Date) +
      ''')) ' + 'AND (MOVEST.DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ')) ' +
      ' and (TIPO = ''S'') ';
    if (TDeposito = '') then
      str := str + ' and (TIPO2 <> ''T'') ';
    str := str + datastring +
      ' group by cadest.cod,cadest.DESC,Cadest.UNID order by cadest.cod';

    QrSdoSai := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoSai);

    with AdoMestre do
    begin
      Sort := 'COD';

    end;

    while (not QrItensEntrada.Eof) and (not QrItensSaida.Eof) do
    begin
      if QrItensEntrada.FieldByName('COD').asString = QrItensSaida.FieldByName
        ('COD').asString then
      begin
        if (QrItensEntrada.FieldByName('TOT').asFloat = 0) and
          (QrItensSaida.FieldByName('TOT').asFloat = 0) then
        begin
          QrItensSaida.Next;
          QrItensEntrada.Next;
          continue;
        end;
        with AdoMestre do
        begin
          append;
          FieldByName('COD').asString := QrItensEntrada.FieldByName
            ('COD').asString;
          FieldByName('DESCR').asString := QrItensEntrada.FieldByName
            ('DESCR').asString;
          FieldByName('UNID').asString := QrItensEntrada.FieldByName
            ('UNID').asString;

          FieldByName('ENTRADA').asFloat := QrItensEntrada.FieldByName
            ('TOT').asFloat;
          FieldByName('SAIDA').asFloat := QrItensSaida.FieldByName
            ('TOT').asFloat;
          FieldByName('VLRENTRADA').asFloat :=
            QrItensEntrada.FieldByName('TOTVALOR').asFloat;
          FieldByName('VLRSAIDA').asFloat :=
            QrItensSaida.FieldByName('TOTVALOR').asFloat;

          POST;
        end;
        QrItensSaida.Next;
        QrItensEntrada.Next;
      end
      else if (QrItensEntrada.FieldByName('COD').asString <
        QrItensSaida.FieldByName('COD').asString) then
      begin
        with AdoMestre do
        begin
          append;
          FieldByName('COD').asString := QrItensEntrada.FieldByName
            ('COD').asString;
          FieldByName('DESCR').asString := QrItensEntrada.FieldByName
            ('DESCR').asString;
          FieldByName('UNID').asString := QrItensEntrada.FieldByName
            ('UNID').asString;

          FieldByName('ENTRADA').asFloat := QrItensEntrada.FieldByName
            ('TOT').asFloat;
          FieldByName('VLRENTRADA').asFloat :=
            QrItensEntrada.FieldByName('TOTVALOR').asFloat;
          POST;
        end;
        QrItensEntrada.Next;
      end
      else
      begin
        with AdoMestre do
        begin
          append;
          FieldByName('COD').asString := QrItensSaida.FieldByName
            ('COD').asString;
          FieldByName('DESCR').asString :=
            QrItensSaida.FieldByName('DESCR').asString;
          FieldByName('UNID').asString := QrItensSaida.FieldByName
            ('UNID').asString;

          FieldByName('Saida').asFloat := QrItensSaida.FieldByName
            ('TOT').asFloat;
          FieldByName('VLRSaida').asFloat :=
            QrItensSaida.FieldByName('TOTVALOR').asFloat;
          POST;
        end;
        QrItensSaida.Next;
      end;
    end;

    while (not QrItensEntrada.Eof) do
    begin
      with AdoMestre do
      begin
        append;
        FieldByName('COD').asString := QrItensEntrada.FieldByName
          ('COD').asString;
        FieldByName('DESCR').asString := QrItensEntrada.FieldByName
          ('DESCR').asString;
        FieldByName('UNID').asString := QrItensEntrada.FieldByName
          ('UNID').asString;

        FieldByName('ENTRADA').asFloat := QrItensEntrada.FieldByName
          ('TOT').asFloat;
        FieldByName('VLRENTRADA').asFloat := QrItensEntrada.FieldByName
          ('TOTVALOR').asFloat;
        POST;
      end;
      QrItensEntrada.Next;
    end;
    while (not QrItensSaida.Eof) do
    begin
      with AdoMestre do
      begin
        append;
        FieldByName('COD').asString := QrItensSaida.FieldByName('COD').asString;
        FieldByName('DESCR').asString := QrItensSaida.FieldByName
          ('DESCR').asString;
        FieldByName('UNID').asString := QrItensSaida.FieldByName
          ('UNID').asString;

        FieldByName('Saida').asFloat := QrItensSaida.FieldByName('TOT').asFloat;
        FieldByName('VLRSaida').asFloat :=
          QrItensSaida.FieldByName('TOTVALOR').asFloat;
        POST;
      end;
      QrItensSaida.Next;
    end;

    while (not QrSdoEnt.Eof) and (not QrSdoSai.Eof) do
    begin
      if QrSdoEnt.FieldByName('COD').asString = QrSdoSai.FieldByName('COD').asString
      then
      begin
        if (QrSdoEnt.FieldByName('TOT').asFloat = 0) and
          (QrSdoSai.FieldByName('TOT').asFloat = 0) then
        begin
          QrSdoEnt.Next;
          QrSdoSai.Next;
          continue;
        end;
        // procura na table
        AdoMestre.Filter := 'COD =''' + QrSdoEnt.FieldByName('COD')
          .asString + '''';
        AdoMestre.Filtered := true;
        with AdoMestre do
        begin
          if (AdoMestre.RecordCount = 0) then
          begin
            append;
            FieldByName('COD').asString := QrSdoEnt.FieldByName('COD').asString;
            FieldByName('DESCR').asString :=
              QrSdoEnt.FieldByName('DESCR').asString;
            FieldByName('UNID').asString :=
              QrSdoEnt.FieldByName('UNID').asString;

            FieldByName('ANT_QUANTENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_QUANTENT').asFloat;
            FieldByName('ANT_VALORENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_VALORENT').asFloat;
            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            FieldByName('SDOANT').asFloat :=
              ptRound(QrSdoEnt.FieldByName('TOT').asFloat -
              QrSdoSai.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(QrSdoEnt.FieldByName('TOTVALOR').asFloat -
              QrSdoSai.FieldByName('TOTVALOR').asFloat, 2);
            POST;
          end
          ELSE
          begin
            EDIT;
            FieldByName('SDOANT').asFloat :=
              ptRound(QrSdoEnt.FieldByName('TOT').asFloat -
              QrSdoSai.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(QrSdoEnt.FieldByName('TOTVALOR').asFloat -
              QrSdoSai.FieldByName('TOTVALOR').asFloat, 2);
            FieldByName('ANT_QUANTENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_QUANTENT').asFloat;
            FieldByName('ANT_VALORENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_VALORENT').asFloat;
            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            POST;
          end;
        end;
        QrSdoEnt.Next;
        QrSdoSai.Next;
      end
      else if QrSdoEnt.FieldByName('COD').asString < QrSdoSai.FieldByName('COD')
        .asString then
      begin
        if (QrSdoEnt.FieldByName('TOT').asFloat = 0) then
        begin
          QrSdoEnt.Next;
          continue;
        end;
        AdoMestre.Filter := 'COD =''' + QrSdoEnt.FieldByName('COD')
          .asString + '''';
        AdoMestre.Filtered := true;
        with AdoMestre do
        begin
          if (AdoMestre.RecordCount = 0) then
          begin
            append;
            FieldByName('COD').asString := QrSdoEnt.FieldByName('COD').asString;
            FieldByName('DESCR').asString :=
              QrSdoEnt.FieldByName('DESCR').asString;
            FieldByName('UNID').asString :=
              QrSdoEnt.FieldByName('UNID').asString;

            FieldByName('ANT_QUANTENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_QUANTENT').asFloat;
            FieldByName('ANT_VALORENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_VALORENT').asFloat;
            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            FieldByName('SDOANT').asFloat :=
              ptRound(FieldByName('SDOANT').asFloat +
              QrSdoEnt.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(FieldByName('VLRSDOANT').asFloat +
              QrSdoEnt.FieldByName('TOTVALOR').asFloat, 2);

            POST;
          end
          ELSE
          begin
            EDIT;
            FieldByName('SDOANT').asFloat :=
              ptRound(FieldByName('SDOANT').asFloat +
              QrSdoEnt.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(FieldByName('VLRSDOANT').asFloat +
              QrSdoEnt.FieldByName('TOTVALOR').asFloat, 2);
            FieldByName('ANT_QUANTENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_QUANTENT').asFloat;
            FieldByName('ANT_VALORENT').asFloat :=
              QrSdoEnt.FieldByName('ANT_VALORENT').asFloat;
            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            POST;
          end;
        end;
        QrSdoEnt.Next;
      end
      else
      begin
        if (QrSdoSai.FieldByName('TOT').asFloat = 0) then
        begin
          QrSdoSai.Next;
          continue;
        end;
        AdoMestre.Filter := 'COD =''' + QrSdoSai.FieldByName('COD')
          .asString + '''';
        AdoMestre.Filtered := true;
        with AdoMestre do
        begin
          if (AdoMestre.RecordCount = 0) then
          begin
            append;
            FieldByName('COD').asString := QrSdoSai.FieldByName('COD').asString;
            FieldByName('DESCR').asString :=
              QrSdoSai.FieldByName('DESCR').asString;
            FieldByName('UNID').asString :=
              QrSdoSai.FieldByName('UNID').asString;

            FieldByName('SDOANT').asFloat :=
              ptRound(FieldByName('SDOANT').asFloat -
              QrSdoSai.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(FieldByName('VLRSDOANT').asFloat -
              QrSdoSai.FieldByName('TOTVALOR').asFloat, 2);

            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            POST;
          end
          ELSE
          begin
            EDIT;
            FieldByName('SDOANT').asFloat :=
              ptRound(FieldByName('SDOANT').asFloat -
              QrSdoSai.FieldByName('TOT').asFloat, 2);
            FieldByName('VLRSDOANT').asFloat :=
              ptRound(FieldByName('VLRSDOANT').asFloat -
              QrSdoSai.FieldByName('TOTVALOR').asFloat, 2);
            FieldByName('ANT_QUANTSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
            FieldByName('ANT_VALORSAI').asFloat :=
              QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

            POST;
          end;
        end;
        QrSdoSai.Next;
      end;
    end;

    while (not QrSdoEnt.Eof) do
    begin
      if (QrSdoEnt.FieldByName('TOT').asFloat = 0) then
      begin
        QrSdoEnt.Next;
        continue;
      end;
      AdoMestre.Filter := 'COD =''' + QrSdoEnt.FieldByName('COD')
        .asString + '''';
      AdoMestre.Filtered := true;
      with AdoMestre do
      begin
        if AdoMestre.RecordCount = 0 then
        begin
          append;
          FieldByName('COD').asString := QrSdoEnt.FieldByName('COD').asString;
          FieldByName('DESCR').asString :=
            QrSdoEnt.FieldByName('DESCR').asString;
          FieldByName('UNID').asString := QrSdoEnt.FieldByName('UNID').asString;
        end
        ELSE
          EDIT;
        FieldByName('SDOANT').asFloat :=
          ptRound(FieldByName('SDOANT').asFloat + QrSdoEnt.FieldByName('TOT')
          .asFloat, 2);
        FieldByName('VLRSDOANT').asFloat :=
          ptRound(FieldByName('VLRSDOANT').asFloat + QrSdoEnt.FieldByName
          ('TOTVALOR').asFloat, 2);
        FieldByName('ANT_QUANTENT').asFloat :=
          QrSdoEnt.FieldByName('ANT_QUANTENT').asFloat;
        FieldByName('ANT_VALORENT').asFloat :=
          QrSdoEnt.FieldByName('ANT_VALORENT').asFloat;

        POST;
      end;
      QrSdoEnt.Next;
    end;

    while (not QrSdoSai.Eof) do
    begin
      if (QrSdoSai.FieldByName('TOT').asFloat = 0) then
      begin
        QrSdoSai.Next;
        continue;
      end;
      AdoMestre.Filter := 'COD =''' + QrSdoSai.FieldByName('COD')
        .asString + '''';
      AdoMestre.Filtered := true;
      with AdoMestre do
      begin
        if AdoMestre.RecordCount = 0 then
        begin
          append;
          FieldByName('COD').asString := QrSdoSai.FieldByName('COD').asString;
          FieldByName('DESCR').asString :=
            QrSdoSai.FieldByName('DESCR').asString;
          FieldByName('UNID').asString := QrSdoSai.FieldByName('UNID').asString;
        end
        ELSE
          EDIT;
        FieldByName('SDOANT').asFloat :=
          ptRound(FieldByName('SDOANT').asFloat - QrSdoSai.FieldByName('TOT')
          .asFloat, 2);
        FieldByName('VLRSDOANT').asFloat :=
          ptRound(FieldByName('VLRSDOANT').asFloat - QrSdoSai.FieldByName
          ('TOTVALOR').asFloat, 2);
        FieldByName('ANT_QUANTSAI').asFloat :=
          QrSdoSai.FieldByName('ANT_QUANTSAI').asFloat;
        FieldByName('ANT_VALORSAI').asFloat :=
          QrSdoSai.FieldByName('ANT_VALORSAI').asFloat;

        POST;
      end;
      QrSdoSai.Next;
    end;

    adoTRansferidos := TadoDataset.Create(self);

    str := ' SELECT COD, SUM(IIF((TIPO=''E''),QUANT,QUANT*-1) )   as transf ' +
      ' FROM   movest     WHERE TIPO2 = ''T''   and (data >= ctod(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ') ) AND ' +
      '(data <= ctod(' + QuotedStr(FormatDateTime('mm/dd/yyyy', dtData2.Date)) +
      ') ) ' + ' group by cod ';
    adoTRansferidos := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      adoTRansferidos);

    AdoMestre.Filtered := false;
    AdoMestre.First;
    with AdoMestre do
    begin
      while not Eof do
      begin

        tsdo := ptRound(FieldByName('SDOANT').asFloat + FieldByName('ENTRADA')
          .asFloat - FieldByName('SAIDA').asFloat, 2);
        if (tsdo = 0.0) then
        begin
          delete;
          continue;
        end;
        EDIT;

        FieldByName('SDOATUAL').asFloat := tsdo;

        FieldByName('VLRSDOATUAL').asFloat := FieldByName('VLRSDOANT').asFloat +
          FieldByName('VLRENTRADA').asFloat - FieldByName('VLRSAIDA').asFloat;

        adoTRansferidos.Filtered := false;
        adoTRansferidos.Filter := 'COD = ' +
          QuotedStr(FieldByName('COD').asString);
        adoTRansferidos.Filtered := true;
        if (adoTRansferidos.RecordCount > 0) then
        begin
          FieldByName('TRANSF').asFloat := adoTRansferidos.FieldByName
            ('TRANSF').asFloat;
        end;
        POST;
        Next
      end;

    end;
    adoTRansferidos.Destroy;

  END;


  AdoMestre.First;

  if (oFiltro <> nil) then
    oFiltro.Destroy;

  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    otable := AdoMestre;
    dsMestre.DataSet := otable;
  end;

  Montegrids(false);
  oFiltro.DbGrid := dbGridMestre;

  oFiltro.DbGrid.DataSource := dsMestre;
  dbGridMestre.DataSource := dsMestre;

  oFiltro.ConfigureDBGrid;
  dbGridMestre.Visible := true;

  TBCDField(AdoMestre.FieldByName('SDOANT')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SDOANT')).DisplayFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SDOATUAL')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SDOATUAL')).DisplayFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('ENTRADA')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('ENTRADA')).DisplayFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SAIDA')).EditFormat := '#,###,##0.000';
  TBCDField(AdoMestre.FieldByName('SAIDA')).DisplayFormat := '#,###,##0.000';

  // Guia.Free;

  // query aberto para agilizar detalhes
 IF not(dmadofinan.UD_APIMODO) then
  QrMovEst := DevolveQuery('SELECT * FROM MOVEST WHERE ' + ' (DATA >= CTOD(' +
    QuotedStr(FormatDateTime('mm/dd/yyyy', dtData1.Date)) + ')) ' +
    'ORDER BY DATA,TIPO ', dmadofinan.PATH_ESCRITOR, '', QrMovEst);

  Screen.Cursor := velhoCursor;
  pesquisaAtiva := true;
end;

procedure TFrmRelDeposito.PageControl1Change(Sender: TObject);
var
  i: integer;
begin

  with Sender as TPageControl do
    if ActivePage.PageIndex = 1 then
    begin
      DBGDetalhe.Columns.Clear;
      DBGDetalhe.Visible := true;
      DBGDetalhe.Show;
      ApronteDetalhe();
    end
    else
      necessita_atualizar := false;

end;

procedure TFrmRelDeposito.rbCheckItemClick(Sender: TObject);
begin
  { if (sender as TradioButton).Checked then
    (sender as TradioButton).Checked := false
    else
    (sender as TradioButton).Checked := true; }
end;

procedure TFrmRelDeposito.AcNecessita_AtualizarExecute(Sender: TObject);
var
  oAtualEstoque: TAtualizaEstoque;
  tcod: string;
  oatual: TAtualizaEstoqueServer;
  velhoCursor: TCursor;
  oestoqueatual: TAtualizaEstoqueServer;
begin
  // local
  { try
    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
    // exit;

    // para testar localmente....
    // oatual := TAtualizaEstoqueServer.Create(self);
    // oatual.AtualizeTodosSim(dtData1.DateTime,dtData2.DateTime,dmadofinan.UD_SERVER+'\'+dmadofinan.PATH_BASICO);
    // Screen.Cursor :=  velhocursor;
    // exit;

    // Recompilar no servidor
    // remoto

    if oFiltro.otable.RecordCount < 1 then
    exit;

    // dataref :=   strtodate('01/01/2000');

    tcod := oFiltro.otable.Fieldbyname('COD').asString;

    oestoqueatual := TAtualizaEstoqueServer.Create(self);
    try

    oestoqueatual.Jato_AtualizeItem(tcod, dtData1.DateTime, dtData2.DateTime,
    dmadofinan.UD_MAPCLIENTE); //
    except

    end;
    exit; }

  try
    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
    oAtualEstoque := TAtualizaEstoque.Create(self);
    oAtualEstoque.AtualizePeriodo(dtData1.DateTime, dtData2.DateTime);
    oAtualEstoque.Destroy;
  finally
    Screen.Cursor := velhoCursor;
  end;
end;

procedure TFrmRelDeposito.AcNecessita_AtualizarUpdate(Sender: TObject);
begin
  (Sender as TAction).Enabled := necessita_atualizar;
  // (Sender as TAction).Visible := necessita_atualizar;
  // btnAtual.Visible := necessita_atualizar;
  // := necessita_atualizar;
  if (necessita_atualizar = false) then
  begin
    btnAtual.Enabled := false;

  end
  else if (btnAtual.Enabled = false) then // só na primeira vez que
  begin
    btnAtual.Enabled := true;
  end;

end;

procedure TFrmRelDeposito.Action1Update(Sender: TObject);
begin
  //

  (Sender as TAction).Enabled := pesquisaAtiva;
  if (pesquisaAtiva = false) then
  begin
    sbTeste.Enabled := false;

  end
  else if (sbTeste.Enabled = false) then // só na primeira vez que
  begin
    sbTeste.Enabled := true;
  end;

end;

procedure TFrmRelDeposito.ApronteDetalhe();
var
  ponto: Tpoint;
  tcod: string;
  j, i, ind1, colunas, linhas, ind_dep: integer;
  tvalor, tquant, tcust_me: double;
  tdata_ini, inicio, fim, tdata_cus: Tdatetime;
  // Ano,MEs,Dia : Word;
  ListaDep: TStrings;
  // oDeposito: TDeposito;
  oJson: TJsonArray;
  // qrMovest : TAdoDataSet;
  deposito, str: string;
  tsdoanterior: double;
  adodeposito, adodetalhetot: TadoDataset;
  tcampodep: string;
  // dataref:Tdate;
  velhoCursor: TCursor;
  adoTRansferidos: TadoDataset;
  calcvalor, calcvalor2, dif, valorent, valorsai, quantent, quantsai,
    novocustme: double;
  oroundmode: TRoundingMode;
  datainicio: Tdate;
  AdoSomaDeposito: TadoDataset;
  sdo, sdovalor: double;
begin

  try
    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
    ListaDep := TStringList.Create;
    necessita_atualizar := false;
    if oFiltro.otable.RecordCount < 1 then
      exit;

    // dataref :=   strtodate('01/01/2000');

    tcod := oFiltro.otable.FieldByName('COD').asString;
    IF (dmadofinan.UD_APIMODO) then
    BEGIN
       tdata_ini  :=oFiltro.otable.FieldByName('DATA_CAD').asDateTime;
    END
    ELSE
    BEGIN
       oJson := GenericoPesquisaCampo
      ('SELECT COD , DATA_CAD FROM CADEST WHERE COD =''' + tcod + '''',
      dmadofinan.PATH_ESCRITOR);
       if (oJson.Size = 0) then
        exit;
       tdata_ini := strtodate(oJson.Get(1).value);

    END;
    tquant := 0;
    tvalor := 0;

    tcust_me := 0; // ptROUND(tVALOR/tQUANT,4);
    sdo := 0;
    sdovalor := 0;
    ListaDep := TStringList.Create;

    deposito := '';
    if cbDeposito.ItemIndex > -1 then
    begin
      deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
      ListaDep.Add(trim(deposito));
    end
    else
    begin
      adodeposito := TadoDataset.Create(self);
      adodeposito := DevolveQuery
        ('SELECT DISTINCT DEPOSITO FROM MOVEST WHERE (COD = ' + QuotedStr(tcod)
        + ') AND (DEPOSITO <> '''') ORDER BY DEPOSITO ',
        dmadofinan.PATH_ESCRITOR, '', adodeposito);
      if (adodeposito.RecordCount > 0) then
      begin
        while not adodeposito.Eof do
        begin
          ListaDep.Add(trim(adodeposito.FieldByName('DEPOSITO').asString));
          adodeposito.Next;
        end;
      end;
      adodeposito.Destroy;
    end;

    if (adoDetalhe <> nil) then
      adoDetalhe.Destroy;

    adoDetalhe := CrieTabelaDetalhe(ListaDep);
    adodetalhetot := CrieTabelaDetalhe(ListaDep);

    adodetalhetot.append;
    adodetalhetot.FieldByName('DATA').AsDateTime := Date();
    adodetalhetot.FieldByName('TIPO').asString := 'Totais=>';
    adodetalhetot.POST;
    adoDetalhe.append;
    adoDetalhe.FieldByName('TIPO').asString := 'Sdo Ant';
    adoDetalhe.POST;

    // if cbCheckItem.Checked then
    // datainicio := dataref
    // else
    datainicio := dtData1.Date;
    // Saldo depositos anteriores

    AdoSomaDeposito := TadoDataset.Create(self);

    str := 'SELECT deposito, SUM(iif(tipo=''E'',QUANT,QUANT*-1)) as totquant FROM MOVEST WHERE COD = '
      + QuotedStr(tcod) + ' AND (DATA >= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ')) ' +
      ' AND (DATA < CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      dtData1.Date)) + ')) ';
    if (deposito <> '') then
      str := str + ' AND (DEPOSITO = ''' + deposito + ''') ';
    str := str + ' GROUP BY DEPOSITO ORDER BY DEPOSITO';
    AdoSomaDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      AdoSomaDeposito);
    if AdoSomaDeposito.RecordCount > 0 then
    begin
      with AdoSomaDeposito do
      begin
        First;
        while not Eof do
        begin
          adoDetalhe.EDIT;
          tcampodep := 'QUANT' + trim(FieldByName('DEPOSITO').asString);
          adoDetalhe.FieldByName(tcampodep).asFloat :=
            FieldByName('totQUANT').asFloat;
          adoDetalhe.POST;
          Next;
        end;
      end;
    end;
    AdoSomaDeposito.Destroy;

    // saldo anterior, valor e cust_medio
    tquant := oFiltro.otable.FieldByName('ANT_QUANTENT').asFloat -
      oFiltro.otable.FieldByName('ANT_QUANTSAI').asFloat;
    tvalor := oFiltro.otable.FieldByName('ANT_VALORENT').asFloat -
      oFiltro.otable.FieldByName('ANT_VALORSAI').asFloat;
    if (tquant <> 0) and (tvalor <> 0) then
      tcust_me := ptRoundUp(tvalor / tquant, 4);

    adoDetalhe.EDIT;
    if (deposito <> '') then
    begin
      // o saldo quando for um deposito se´ra
      sdo := adoDetalhe.FieldByName(tcampodep).asFloat;
      sdovalor := ptRound(sdo * tcust_me, 2);
      adoDetalhe.FieldByName('SDO').asFloat := sdo;
      adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
      adoDetalhe.FieldByName('SDOVALOR').asFloat := sdovalor;

    end
    else
    begin
      adoDetalhe.FieldByName('SDO').asFloat := tquant;
      adoDetalhe.FieldByName('SDOVALOR').asFloat := tvalor;
      adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
    end;
    adoDetalhe.POST;
    // end;

    adodetalhetot.EDIT;
    for i := 0 to adoDetalhe.FieldCount - 1 do
    begin

      if (adoDetalhe.FieldDefs[i].DataType = ftFloat) then
      begin
        if (adoDetalhe.Fields[i].DisplayName = 'QUANT') or
          (adoDetalhe.Fields[i].DisplayName = 'VALOR') or
          (adoDetalhe.Fields[i].DisplayName = 'PUNIT') then
          continue;

        adodetalhetot.FieldByName(adoDetalhe.Fields[i].DisplayName).asFloat :=
          adoDetalhe.Fields[i].asFloat;
      end;

    end;
    adodetalhetot.POST;

    adoTRansferidos := TadoDataset.Create(self);

    str := ' SELECT COD, SUM(IIF((TIPO=''E''),QUANT,QUANT*-1) )   as transf ' +
      ' FROM   movest     WHERE (TIPO2 = ''T'')   and (data >= ctod(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) + ')) ' +
      ' and (data < ctod(' + QuotedStr(FormatDateTime('mm/dd/yyyy',
      dtData1.Date)) + ')) ' + ' AND (COD = ' + QuotedStr(tcod) + ') ';
    if (deposito <> '') then
      str := str + ' AND (DEPOSITO = ' + QuotedStr(deposito) + ') ';
    str := str + ' group by cod ';
    adoTRansferidos := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
      adoTRansferidos);
    if adoTRansferidos.RecordCount > 0 then
    begin
      if (deposito = '') then
      begin
        adoDetalhe.EDIT;
        adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
          adoTRansferidos.FieldByName('TRANSF').asFloat;
        adoDetalhe.POST;
        adodetalhetot.EDIT;
        adodetalhetot.FieldByName('QUANTTRANSF').asFloat :=
          adoTRansferidos.FieldByName('TRANSF').asFloat;
        adodetalhetot.POST;
      end;

    end;
    adoTRansferidos.Destroy;
    // linhas := linhas + 1;

    QrMovEst.Filtered := false;
    // deposito := '';
    // if cbDeposito.ItemIndex > -1 then
    // begin
    // deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
    // end;
    if (deposito <> '') then
    begin
      QrMovEst.Filter := '(COD = ' + QuotedStr(tcod) + ') AND ' +
        '(DEPOSITO = ''' + deposito + ''') AND ' + ' ( DATA >= #' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + '#) AND ' + '  (DATA <= #'
        + FormatDateTime('mm/dd/yyyy', dtData2.Date) + '# ) ';
    end
    else
      QrMovEst.Filter := '(COD = ' + QuotedStr(tcod) + ') AND ' + ' ( DATA >= #'
        + FormatDateTime('mm/dd/yyyy', dtData1.Date) + '#) AND ' +
        '  (DATA <= #' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + '# ) ';

    QrMovEst.Filtered := true;

    QrMovEst.Sort := 'DATA,TIPO';
    QrMovEst.First;
    with QrMovEst do
    begin
      while (not QrMovEst.Eof) do
      begin
        adoDetalhe.append;
        adodetalhetot.EDIT;

        adoDetalhe.FieldByName('DATA').AsDateTime := FieldByName('DATA')
          .AsDateTime;
        if FieldByName('TIPO2').asString <> 'T' then
        begin
          adoDetalhe.FieldByName('TIPO').asString :=
            FieldByName('TIPO').asString;
          if FieldByName('TIPO').asString = 'E' then
          begin
            if (FieldByName('VALOR').asFloat <> 0) then
            begin
              tvalor := tvalor + FieldByName('VALOR').asFloat;
              // sdovalor := sdovalor + FieldByName('VALOR').asFloat;

            end
            else
            begin
              tvalor := tvalor + ptRoundUp(tcust_me * FieldByName('QUANT')
                .asFloat, 2);
            end;
            // caso de uma devolucao de entrada que seja nao uma compra e sim uma devolucao de mercadoria

            tquant := tquant + FieldByName('QUANT').asFloat;
            if (deposito <> '') then
              sdo := sdo + FieldByName('QUANT').asFloat;

            if (tquant <> 0) and (tvalor <> 0) then
            begin
              tcust_me := ptRoundUp(tvalor / tquant, 4);
              tdata_cus := FieldByName('DATA').AsDateTime;
            end;

            adoDetalhe.FieldByName('QUANTENT').asFloat :=
              FieldByName('QUANT').asFloat;
            adoDetalhe.FieldByName('VALORENT').asFloat :=
              FieldByName('VALOR').asFloat;
            adoDetalhe.FieldByName('PUNIT').asFloat :=
              ptRoundUp(FieldByName('VALOR').asFloat / FieldByName('QUANT')
              .asFloat, 2);

            adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;

            adodetalhetot.FieldByName('QUANTENT').asFloat :=
              adodetalhetot.FieldByName('QUANTENT').asFloat +
              FieldByName('QUANT').asFloat;
            adodetalhetot.FieldByName('VALORENT').asFloat :=
              adodetalhetot.FieldByName('VALORENT').asFloat +
              FieldByName('VALOR').asFloat;

          end
          else if FieldByName('TIPO').asString = 'S' then
          begin
            tvalor := tvalor - ptRoundUp(tcust_me * FieldByName('QUANT')
              .asFloat, 2);
            tquant := tquant - FieldByName('QUANT').asFloat;
            if (deposito <> '') then
              sdo := sdo - FieldByName('QUANT').asFloat;

            adoDetalhe.FieldByName('QUANTSAI').asFloat :=
              FieldByName('QUANT').asFloat;
            adoDetalhe.FieldByName('VALORSAI').asFloat :=
              FieldByName('VALOR').asFloat;
            adoDetalhe.FieldByName('PUNIT').asFloat :=
              FieldByName('PUNIT').asFloat;

            adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;

            if (adoDetalhe.FieldByName('PUNIT_CALC').asFloat <>
              adoDetalhe.FieldByName('PUNIT').asFloat) then
              necessita_atualizar := true;

            adodetalhetot.FieldByName('QUANTSAI').asFloat :=
              adodetalhetot.FieldByName('QUANTSAI').asFloat +
              FieldByName('QUANT').asFloat;
            adodetalhetot.FieldByName('VALORSAI').asFloat :=
              adodetalhetot.FieldByName('VALORSAI').asFloat +
              FieldByName('VALOR').asFloat;

          end;
          if (deposito = '') then
          begin
            adoDetalhe.FieldByName('SDO').asFloat := tquant;
            adoDetalhe.FieldByName('SDOVALOR').asFloat := tvalor;
          end;
        end
        else
        begin
          adoDetalhe.FieldByName('TIPO').asString :=
            FieldByName('TIPO2').asString;

          if FieldByName('TIPO').asString = 'E' then
          begin
            adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
              FieldByName('QUANT').asFloat;
            if (deposito <> '') then
              sdo := sdo + FieldByName('QUANT').asFloat;
          end
          ELSE
          begin
            adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
              FieldByName('QUANT').asFloat * -1;
            if (deposito <> '') then
              sdo := sdo - FieldByName('QUANT').asFloat;
          end;

          adodetalhetot.FieldByName('QUANTTRANSF').asFloat :=
            adodetalhetot.FieldByName('QUANTTRANSF').asFloat +
            adoDetalhe.FieldByName('QUANTTRANSF').asFloat;

          // adoDetalhe.Fieldbyname('VALOR').asFloat := Fieldbyname('VALOR').asFloat;

        end;
        if (deposito <> '') then
        begin
          adoDetalhe.FieldByName('SDO').asFloat := sdo;
          sdovalor := ptRound(sdo * tcust_me, 2);
          adoDetalhe.FieldByName('SDOVALOR').asFloat := sdovalor;

        end;

        if FieldByName('DEPOSITO').asString <> '' then
        begin
          tcampodep := 'QUANT' + trim(FieldByName('DEPOSITO').asString);
          if FieldByName('TIPO').asString = 'E' then
          begin
            adoDetalhe.FieldByName(tcampodep).asFloat :=
              FieldByName('QUANT').asFloat;
          end
          else
          begin
            adoDetalhe.FieldByName(tcampodep).asFloat := FieldByName('QUANT')
              .asFloat * -1;

          end;

          // tquant := tquant + adoDetalhe.FieldByName(tcampodep).asFloat;
          // tvalor := tvalor + ptRoundUp(tcust_me * adoDetalhe.FieldByName(tcampodep)
          // .asFloat, 2);

          // adoDetalhe.FieldByName('SDO').asFloat := tquant;
          // adoDetalhe.FieldByName('SDOVALOR').asFloat :=tvalor;
          // adoDetalhe.FieldByName('PUNIT').asFloat := tcust_me;

          adodetalhetot.FieldByName(tcampodep).asFloat :=
            adodetalhetot.FieldByName(tcampodep).asFloat +
            adoDetalhe.FieldByName(tcampodep).asFloat;

        end;
        adoDetalhe.POST;
        adodetalhetot.POST;
        QrMovEst.Next;
      end;
    end;

    adodetalhetot.EDIT;
    if (deposito <> '') then
    begin
      adodetalhetot.FieldByName('SDO').asFloat := sdo;
      adodetalhetot.FieldByName('SDOVALOR').asFloat := sdovalor;
      if (adodetalhetot.FieldByName('QUANTENT').asFloat <> 0) then
        adodetalhetot.FieldByName('PUNIT').asFloat :=
          ptRoundUp(adodetalhetot.FieldByName('VALORENT').asFloat /
          adodetalhetot.FieldByName('QUANTENT').asFloat, 2);

      adodetalhetot.FieldByName('PUNIT_CALC').asFloat := tcust_me;

    end
    else
    begin
      adodetalhetot.FieldByName('SDO').asFloat := tquant;
      adodetalhetot.FieldByName('SDOVALOR').asFloat := tvalor;
      if (adodetalhetot.FieldByName('QUANTENT').asFloat <> 0) then
        adodetalhetot.FieldByName('PUNIT').asFloat :=
          ptRoundUp(adodetalhetot.FieldByName('VALORENT').asFloat /
          adodetalhetot.FieldByName('QUANTENT').asFloat, 2);

      adodetalhetot.FieldByName('PUNIT_CALC').asFloat := tcust_me;

    end;
    adodetalhetot.POST;

    adoDetalhe.append;
    for i := 0 to adodetalhetot.FieldCount - 1 do
    begin

      if (adodetalhetot.FieldDefs[i].DataType = ftFloat) then
      begin
        adoDetalhe.FieldByName(adodetalhetot.Fields[i].DisplayName).asFloat :=
          adodetalhetot.Fields[i].asFloat;
      end
      else
        adoDetalhe.FieldByName(adodetalhetot.Fields[i].DisplayName).value :=
          adodetalhetot.Fields[i].value;

    end;
    adoDetalhe.POST;

    adodetalhetot.Destroy;

    adoDetalhe.First;

    DBGDetalhe.Visible := false;
    if (ofiltroDetalhe <> nil) then
      ofiltroDetalhe.Destroy;

    ofiltroDetalhe := TAdoFiltroEspecial.Create(self);
    with ofiltroDetalhe do
    begin
      otable := adoDetalhe;
      dsDetalhe.DataSet := otable;
    end;

    MontegridDetalhe(ListaDep);

    // DBGDetalhe.Options := DBGDetalhe.Options - [dgTitleClick];
    ofiltroDetalhe.DbGrid := DBGDetalhe;

    ofiltroDetalhe.DbGrid.DataSource := dsDetalhe;

    ofiltroDetalhe.ConfigureDBGrid;

    ofiltroDetalhe.DbGrid.OnTitleClick := nil;

    DBGDetalhe.Visible := true;

    // Guia.Free;
    // Screen.Cursor := velhoCursor;

    ListaDep.Free;

  finally
    Screen.Cursor := velhoCursor;
  end;

end;

{ procedure TFrmRelDeposito.ApronteDetalheDeposito();
  var
  ponto: Tpoint;
  tcod: string;
  j, i, ind1, colunas, linhas, ind_dep: integer;
  tvalor, tquant, tcust_me: double;
  tdata_ini, inicio, fim, tdata_cus: TDateTime;
  // Ano,MEs,Dia : Word;
  ListaDep: TStrings;
  // oDeposito: TDeposito;
  ojson: TJSONARRAY;
  // qrMovest : TAdoDataSet;
  deposito, str: string;
  tsdoanterior: double;
  adodeposito,  adodetalhetot: TadoDataset;
  tcampodep: string;
  // dataref:Tdate;
  velhoCursor: TCursor;
  adoTRansferidos: TadoDataset;
  calcvalor, calcvalor2, dif, valorent, valorsai, quantent, quantsai,
  novocustme: double;
  oroundmode: TRoundingMode;
  datainicio: Tdate;
  AdoSomaDeposito: TadoDataset;
  begin

  try
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  ListaDep := TStringList.Create;
  necessita_atualizar := false;
  if oFiltro.otable.RecordCount < 1 then
  exit;


  tcod := oFiltro.otable.FieldByName('COD').asString;
  ojson := GenericoPesquisaCampo
  ('SELECT COD , DATA_CAD FROM CADEST WHERE COD =''' + tcod + '''',
  dmadofinan.PATH_ESCRITOR);
  if (ojson.Size = 0) then
  exit;
  tdata_ini := strtodate(ojson.Get(1).value);

  tquant := 0;
  tvalor := 0;

  tcust_me := 0; // ptROUND(tVALOR/tQUANT,4);

  ListaDep := TStringList.Create;

  //Pega os depositos
  deposito := '';
  if cbDeposito.ItemIndex > -1 then
  begin
  deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
  ListaDep.Add(trim(deposito));
  end
  else
  begin
  adodeposito := TadoDataset.Create(self);
  adodeposito := DevolveQuery
  ('SELECT DISTINCT DEPOSITO FROM MOVEST WHERE (COD = ' + QuotedStr(tcod)
  + ') AND (DEPOSITO <> '''') ORDER BY DEPOSITO ',
  dmadofinan.PATH_ESCRITOR, '', adodeposito);
  if (adodeposito.RecordCount > 0) then
  begin
  while not adodeposito.Eof do
  begin
  ListaDep.Add(trim(adodeposito.FieldByName('DEPOSITO').asString));
  adodeposito.Next;
  end;
  end;
  adodeposito.Destroy;
  end;
  if (adoDetalhe <> nil) then
  adoDetalhe.Destroy;



  // tabelas virtuais de movimento e totais
  adoDetalhe := CrieTabelaDetalhe(ListaDep);
  adodetalhetot := CrieTabelaDetalhe(ListaDep);

  qrMovest := TadoDataset.Create(self);

  adodetalhetot.append;
  adodetalhetot.FieldByName('DATA').AsDateTime := Date();
  adodetalhetot.FieldByName('TIPO').asString := 'Totais=>';
  adodetalhetot.POST;

  adoDetalhe.append;
  adoDetalhe.FieldByName('TIPO').asString := 'Sdo Ant';
  adoDetalhe.POST;


  if cbCheckItem.Checked then
  datainicio := dataref
  else
  datainicio := dtData1.Date;

  // pega o movimento do estoque pela pesquisa
  qrMovest := DevolveQuery('SELECT * FROM MOVEST WHERE COD = ' +
  QuotedStr(tcod) + ' AND (DATA >= CTOD(' +
  QuotedStr(Formatdatetime('mm/dd/yyyy', datainicio)) + ')) ' +
  'ORDER BY DATA,TIPO ', dmadofinan.PATH_ESCRITOR, '', qrMovest);

  if cbCheckItem.Checked then
  begin

  qrMovest.Filtered := false;

  if (deposito <> '') then
  begin
  qrMovest.Filter := '(DEPOSITO = ''' + deposito + ''') AND ' +
  ' ( DATA <#' + Formatdatetime('dd/mm/yyyy', dtData1.Date) + '#)  ';
  end
  else
  qrMovest.Filter := ' ( DATA <#' + Formatdatetime('dd/mm/yyyy',
  dtData1.Date) + '#)  ';

  qrMovest.Filtered := true;
  qrMovest.Sort := 'DATA,TIPO';
  // pegue os saldos alteriores...

  if (qrMovest.RecordCount > 0) then
  begin
  valorent := 0;
  valorsai := 0;
  quantent := 0;
  quantsai := 0;
  adoDetalhe.EDIT;
  adoDetalhe.FieldByName('DATA').AsDateTime :=
  qrMovest.FieldByName('DATA').AsDateTime;
  adoDetalhe.POST;
  with qrMovest do
  begin
  while (not Eof) do
  begin
  if FieldByName('TIPO2').asString <> 'T' then
  begin
  if FieldByName('TIPO').asString = 'E' then
  begin
  if (FieldByName('VALOR').asFloat <> 0) then
  tvalor := tvalor + FieldByName('VALOR').asFloat
  else
  begin
  tvalor := ptRoundUp(tcust_me * FieldByName('QUANT')
  .asFloat, 2);
  end;
  valorent := valorent + FieldByName('VALOR').asFloat;

  quantent := quantent + FieldByName('QUANT').asFloat;
  // caso de uma devolucao de entrada que seja nao uma compra e sim uma devolucao de mercadoria

  tquant := tquant + FieldByName('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptRoundUp(tvalor / tquant, 4);
  tdata_cus := FieldByName('DATA').AsDateTime;
  end;

  end
  else if FieldByName('TIPO').asString = 'S' then
  begin
  valorsai := valorsai + FieldByName('VALOR').asFloat;
  quantsai := quantsai + FieldByName('QUANT').asFloat;
  calcvalor2 := tcust_me * FieldByName('QUANT').asFloat;
  calcvalor := ptRoundUp(calcvalor2, 2);
  tvalor := tvalor - calcvalor; // Fieldbyname('VALOR').asFloat;
  tquant := tquant - FieldByName('QUANT').asFloat;

  end;

  end;
  // ind_dep := ListaDep.IndexOf(Fieldbyname('Deposito').asString);
  adoDetalhe.EDIT;
  tcampodep := 'QUANT' + trim(FieldByName('DEPOSITO').asString);
  if FieldByName('TIPO').asString = 'E' then
  begin
  adoDetalhe.FieldByName(tcampodep).asFloat :=
  adoDetalhe.FieldByName(tcampodep).asFloat +
  FieldByName('QUANT').asFloat;
  end
  else
  begin
  adoDetalhe.FieldByName(tcampodep).asFloat :=
  adoDetalhe.FieldByName(tcampodep).asFloat -
  FieldByName('QUANT').asFloat;
  end;
  adoDetalhe.POST;
  Next;
  end;
  end;

  if (tquant <> 0) and (tvalor <> 0) then
  tcust_me := ptRoundUp(tvalor / tquant, 4);

  novocustme := ptRoundUp((valorent - valorsai) /
  (quantent - quantsai), 4);

  if not SameValue(tcust_me, novocustme) then
  begin
  necessita_atualizar := true;
  end;

  adoDetalhe.EDIT;
  if (deposito <> '') then
  begin
  adoDetalhe.FieldByName('SDO').asFloat := adoDetalhe.FieldByName(tcampodep).asFloat;
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
  adoDetalhe.FieldByName('SDOVALOR').asFloat := ptRound(adoDetalhe.FieldByName('SDO').asFloat*
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat,2);
  end
  else
  begin
  adoDetalhe.FieldByName('SDO').asFloat := tquant;
  adoDetalhe.FieldByName('SDOVALOR').asFloat := tvalor;
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
  end;
  adoDetalhe.POST;

  end;

  end
  else
  begin
  // Saldo depositos anteriores
  AdoSomaDeposito := TadoDataset.Create(self);

  str := 'SELECT deposito, SUM(iif(tipo=''E'',QUANT,QUANT*-1)) as totquant FROM MOVEST WHERE COD = '
  + QuotedStr(tcod) + ' AND (DATA >= CTOD(' +
  QuotedStr(Formatdatetime('mm/dd/yyyy', dataref)) + ')) ' +
  ' AND (DATA < CTOD(' + QuotedStr(Formatdatetime('mm/dd/yyyy',
  dtData1.Date)) + ')) ';
  if (deposito <> '') then
  str := str + ' AND (DEPOSITO = ''' + deposito + ''') ';
  str := str + ' GROUP BY DEPOSITO ORDER BY DEPOSITO';
  AdoSomaDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
  AdoSomaDeposito);
  if AdoSomaDeposito.RecordCount > 0 then
  begin
  with AdoSomaDeposito do
  begin
  First;
  while not Eof do
  begin
  adoDetalhe.EDIT;
  tcampodep := 'QUANT' + trim(FieldByName('DEPOSITO').asString);
  adoDetalhe.FieldByName(tcampodep).asFloat :=
  FieldByName('totQUANT').asFloat;
  adoDetalhe.POST;
  Next;
  end;
  end;
  end;
  AdoSomaDeposito.Destroy;

  tquant := oFiltro.otable.FieldByName('ANT_QUANTENT').asFloat -
  oFiltro.otable.FieldByName('ANT_QUANTSAI').asFloat;
  tvalor := oFiltro.otable.FieldByName('ANT_VALORENT').asFloat -
  oFiltro.otable.FieldByName('ANT_VALORSAI').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  tcust_me := ptRoundUp(tvalor / tquant, 4);

  adoDetalhe.EDIT;
  if (deposito <> '') then
  begin

  // tcampodep := 'QUANT' + trim(adoDetalhe.FieldByName('DEPOSITO').asString);
  adoDetalhe.FieldByName('SDO').asFloat := adoDetalhe.FieldByName(tcampodep).asFloat;
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
  adoDetalhe.FieldByName('SDOVALOR').asFloat := ptRound(adoDetalhe.FieldByName('SDO').asFloat*
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat,2);
  tquant := adoDetalhe.FieldByName('SDO').asFloat;
  tvalor := adoDetalhe.FieldByName('SDOVALOR').asFloat;


  end
  else
  begin
  adoDetalhe.FieldByName('SDO').asFloat := tquant;
  adoDetalhe.FieldByName('SDOVALOR').asFloat := tvalor;
  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;
  end;
  adoDetalhe.POST;

  end;

  adodetalhetot.EDIT;
  for i := 0 to adoDetalhe.FieldCount - 1 do
  begin

  if (adoDetalhe.FieldDefs[i].DataType = ftFloat) then
  begin
  if (adoDetalhe.Fields[i].DisplayName = 'QUANT') or
  (adoDetalhe.Fields[i].DisplayName = 'VALOR') or
  (adoDetalhe.Fields[i].DisplayName = 'PUNIT') then
  continue;

  adodetalhetot.FieldByName(adoDetalhe.Fields[i].DisplayName).asFloat :=
  adoDetalhe.Fields[i].asFloat;
  end;

  end;
  adodetalhetot.POST;

  adoTRansferidos := TadoDataset.Create(self);

  str := ' SELECT COD, SUM(IIF((TIPO=''E''),QUANT,QUANT*-1) )   as transf ' +
  ' FROM   movest     WHERE (TIPO2 = ''T'')   and (data >= ctod(''01/01/2000'')) '
  + ' and (data < ctod(' + QuotedStr(Formatdatetime('dd/mm/yyyy',
  dtData1.Date)) + ')) ' + ' AND (COD = ' + QuotedStr(tcod) + ') ';
  if (deposito <> '') then
  str := str + ' AND (DEPOSITO = ' + QuotedStr(deposito) + ') ';
  str := str + ' group by cod ';
  adoTRansferidos := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
  adoTRansferidos);
  if adoTRansferidos.RecordCount > 0 then
  begin
  adoDetalhe.EDIT;
  adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
  adoTRansferidos.FieldByName('TRANSF').asFloat;
  adoDetalhe.POST;
  adodetalhetot.EDIT;
  adodetalhetot.FieldByName('QUANTTRANSF').asFloat :=
  adoTRansferidos.FieldByName('TRANSF').asFloat;
  adodetalhetot.POST;

  end;
  adoTRansferidos.Destroy;
  // linhas := linhas + 1;

  qrMovest.Filtered := false;
  deposito := '';
  if cbDeposito.ItemIndex > -1 then
  begin
  deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
  end;
  if (deposito <> '') then
  begin
  qrMovest.Filter := '(DEPOSITO = ''' + deposito + ''') AND ' +
  ' ( DATA >= #' + Formatdatetime('dd/mm/yyyy', dtData1.Date) + '#) AND '
  + '  (DATA <= #' + Formatdatetime('dd/mm/yyyy', dtData2.Date) + '# ) ';
  end
  else
  qrMovest.Filter := ' ( DATA >= #' + Formatdatetime('dd/mm/yyyy',
  dtData1.Date) + '#) AND ' + '  (DATA <= #' +
  Formatdatetime('dd/mm/yyyy', dtData2.Date) + '# ) ';

  qrMovest.Filtered := true;

  qrMovest.Sort := 'DATA,TIPO';
  qrMovest.First;
  with qrMovest do
  begin
  while (not qrMovest.Eof) do
  begin
  adoDetalhe.append;
  adodetalhetot.EDIT;

  adoDetalhe.FieldByName('DATA').AsDateTime := FieldByName('DATA')
  .AsDateTime;
  if FieldByName('TIPO2').asString <> 'T' then
  begin
  adoDetalhe.FieldByName('TIPO').asString :=
  FieldByName('TIPO').asString;
  if FieldByName('TIPO').asString = 'E' then
  begin
  if (FieldByName('VALOR').asFloat <> 0) then
  tvalor := tvalor + FieldByName('VALOR').asFloat
  else
  tvalor := ptRoundUp(tcust_me * FieldByName('QUANT').asFloat, 2);
  // caso de uma devolucao de entrada que seja nao uma compra e sim uma devolucao de mercadoria

  tquant := tquant + FieldByName('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptRoundUp(tvalor / tquant, 4);
  tdata_cus := FieldByName('DATA').AsDateTime;
  end;

  adoDetalhe.FieldByName('QUANTENT').asFloat :=
  FieldByName('QUANT').asFloat;
  adoDetalhe.FieldByName('VALORENT').asFloat :=
  FieldByName('VALOR').asFloat;
  adoDetalhe.FieldByName('PUNIT').asFloat :=
  ptRoundUp(FieldByName('VALOR').asFloat / FieldByName('QUANT')
  .asFloat, 2);

  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;

  adodetalhetot.FieldByName('QUANTENT').asFloat :=
  adodetalhetot.FieldByName('QUANTENT').asFloat +
  FieldByName('QUANT').asFloat;
  adodetalhetot.FieldByName('VALORENT').asFloat :=
  adodetalhetot.FieldByName('VALORENT').asFloat +
  FieldByName('VALOR').asFloat;

  end
  else if FieldByName('TIPO').asString = 'S' then
  begin
  tvalor := tvalor - ptRoundUp(tcust_me * FieldByName('QUANT')
  .asFloat, 2);
  tquant := tquant - FieldByName('QUANT').asFloat;

  adoDetalhe.FieldByName('QUANTSAI').asFloat :=
  FieldByName('QUANT').asFloat;
  adoDetalhe.FieldByName('VALORSAI').asFloat :=
  FieldByName('VALOR').asFloat;
  adoDetalhe.FieldByName('PUNIT').asFloat :=
  FieldByName('PUNIT').asFloat;

  adoDetalhe.FieldByName('PUNIT_CALC').asFloat := tcust_me;

  if (adoDetalhe.FieldByName('PUNIT_CALC').asFloat <>
  adoDetalhe.FieldByName('PUNIT').asFloat) then
  necessita_atualizar := true;

  adodetalhetot.FieldByName('QUANTSAI').asFloat :=
  adodetalhetot.FieldByName('QUANTSAI').asFloat +
  FieldByName('QUANT').asFloat;
  adodetalhetot.FieldByName('VALORSAI').asFloat :=
  adodetalhetot.FieldByName('VALORSAI').asFloat +
  FieldByName('VALOR').asFloat;

  end;
  adoDetalhe.FieldByName('SDO').asFloat := tquant;
  adoDetalhe.FieldByName('SDOVALOR').asFloat := tvalor;

  end
  else
  begin
  adoDetalhe.FieldByName('TIPO').asString :=
  FieldByName('TIPO2').asString;

  if FieldByName('TIPO').asString = 'E' then
  adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
  FieldByName('QUANT').asFloat
  ELSE
  adoDetalhe.FieldByName('QUANTTRANSF').asFloat :=
  FieldByName('QUANT').asFloat * -1;

  adodetalhetot.FieldByName('QUANTTRANSF').asFloat :=
  adodetalhetot.FieldByName('QUANTTRANSF').asFloat +
  adoDetalhe.FieldByName('QUANTTRANSF').asFloat;

  // adoDetalhe.Fieldbyname('VALOR').asFloat := Fieldbyname('VALOR').asFloat;

  end;

  if FieldByName('DEPOSITO').asString <> '' then
  begin
  tcampodep := 'QUANT' + trim(FieldByName('DEPOSITO').asString);
  if FieldByName('TIPO').asString = 'E' then
  begin
  adoDetalhe.FieldByName(tcampodep).asFloat :=
  FieldByName('QUANT').asFloat;
  end
  else
  begin
  adoDetalhe.FieldByName(tcampodep).asFloat := FieldByName('QUANT')
  .asFloat * -1;

  end;

  // tquant := tquant + adoDetalhe.FieldByName(tcampodep).asFloat;
  // tvalor := tvalor + ptRoundUp(tcust_me * adoDetalhe.FieldByName(tcampodep)
  //    .asFloat, 2);

  //  adoDetalhe.FieldByName('SDO').asFloat := tquant;
  // adoDetalhe.FieldByName('SDOVALOR').asFloat :=tvalor;
  //adoDetalhe.FieldByName('PUNIT').asFloat := tcust_me;

  adodetalhetot.FieldByName(tcampodep).asFloat :=
  adodetalhetot.FieldByName(tcampodep).asFloat +
  adoDetalhe.FieldByName(tcampodep).asFloat;

  end;
  adoDetalhe.POST;
  adodetalhetot.POST;
  qrMovest.Next;
  end;
  end;

  adodetalhetot.EDIT;
  adodetalhetot.FieldByName('SDO').asFloat := tquant;
  adodetalhetot.FieldByName('SDOVALOR').asFloat := tvalor;
  if (adodetalhetot.FieldByName('QUANTENT').asFloat <> 0) then
  adodetalhetot.FieldByName('PUNIT').asFloat :=
  ptRoundUp(adodetalhetot.FieldByName('VALORENT').asFloat /
  adodetalhetot.FieldByName('QUANTENT').asFloat, 2);

  adodetalhetot.FieldByName('PUNIT_CALC').asFloat := tcust_me;

  adodetalhetot.POST;

  adoDetalhe.append;
  for i := 0 to adodetalhetot.FieldCount - 1 do
  begin

  if (adodetalhetot.FieldDefs[i].DataType = ftFloat) then
  begin
  adoDetalhe.FieldByName(adodetalhetot.Fields[i].DisplayName).asFloat :=
  adodetalhetot.Fields[i].asFloat;
  end
  else
  adoDetalhe.FieldByName(adodetalhetot.Fields[i].DisplayName).value :=
  adodetalhetot.Fields[i].value;

  end;
  adoDetalhe.POST;

  adodetalhetot.Destroy;

  qrMovest.Destroy;

  adoDetalhe.First;

  DBGDetalhe.Visible := false;
  if (ofiltroDetalhe <> nil) then
  ofiltroDetalhe.Destroy;

  ofiltroDetalhe := TAdoFiltroEspecial.Create(self);
  with ofiltroDetalhe do
  begin
  otable := adoDetalhe;
  dsDetalhe.DataSet := otable;
  end;

  MontegridDetalhe(ListaDep);

  // DBGDetalhe.Options := DBGDetalhe.Options - [dgTitleClick];
  ofiltroDetalhe.DbGrid := DBGDetalhe;

  ofiltroDetalhe.DbGrid.DataSource := dsDetalhe;

  ofiltroDetalhe.ConfigureDBGrid;

  ofiltroDetalhe.DbGrid.OnTitleClick := nil;

  DBGDetalhe.Visible := true;

  // Guia.Free;
  // Screen.Cursor := velhoCursor;

  ListaDep.Free;

  finally
  Screen.Cursor := velhoCursor;
  end;

  end;

}

procedure TFrmRelDeposito.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;
  guarde: NovoObj;
begin
  ultinicio := strtodate('01/01/1999');
  ultfim := ultinicio;
  ultdeposito := '-1';

  necessita_atualizar := false;
  dataref := strtodate('01/01/2000');
  // datareferencia inicio de dados válidos do almox

  ExcelApplication1 := TExcelApplication.Create(self);

  QrMovEst := TadoDataset.Create(self);
  QrItensEntrada := TadoDataset.Create(self);
  QrItensSaida := TadoDataset.Create(self);
  QrSdoEnt := TadoDataset.Create(self);
  QrSdoSai := TadoDataset.Create(self);
  // QrMovEst := TAdoDataSet.Create(self);

 {  if (AdoMestre <> nil) then
    AdoMestre.Destroy;
  }
  AdoMestre := TadoDataset.Create(self);
  with AdoMestre do
  begin
    // Name := 'TP';

    with FieldDefs do
    begin
      Clear;
      Add('COD', ftString, 4, false);
      if dmadofinan.UD_APIMODO then
        add('DATA_CAD',ftDateTime,0,false);
      Add('DESCR', ftString, 35, false);
      Add('UNID', ftString, 4, false);
      Add('ANT_QUANTENT', ftFloat, 0, false);
      Add('ANT_VALORENT', ftFloat, 0, false);
      Add('ANT_QUANTSAI', ftFloat, 0, false);
      Add('ANT_VALORSAI', ftFloat, 0, false);

      Add('SDOANT', ftFloat, 0, false);
      Add('ENTRADA', ftFloat, 0, false);
      Add('SAIDA', ftFloat, 0, false);
      Add('SDOATUAL', ftFloat, 0, false);
      Add('VLRSDOANT', ftFloat, 0, false);
      Add('VLRENTRADA', ftFloat, 0, false);
      Add('VLRSAIDA', ftFloat, 0, false);
      Add('VLRSDOATUAL', ftFloat, 0, false);
      Add('TRANSF', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao criar Tabela Temporaria');
      Destroy;
      exit;
    end;
  end;
  AdoMestre.FieldByName('SDOATUAL').EditMask := '###.##9,999;1; ';



  PageControl1.TabIndex := 0;
  // QrMovest := DevolveQuery('SELECT * FROM MOVEST  ORDER BY DATA,TIPO ',
  // dmadofinan.PATH_ESCRITOR,'',QrMovest);

{$IFNDEF QR}
  Application.CreateForm(TFrmQr1, FrmQr1);
{$ENDIF}
  AdoMestre := nil;
  DecodeDate(Date, Ano, Mes, Dia);
  // inicio safra
  Dia := 1;

  dtData1.DateTime := EncodeDate(Ano, Mes, Dia);
  dtData2.DateTime := Date;
  CbItens.Items.Clear;
  dmadofinan.AtualQuery('CADEST');

  with dmadofinan.qrCadMat do
  begin
    Filtered := false;
    dmadofinan.qrCadMat.Sort := 'DESCR';
    First;
    while not Eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldByName('COD').asString;
      CbItens.Items.AddObject(FieldByName('DESCR').asString, guarde);
      Next;
    end;
    dmadofinan.qrCadMat.Sort := '';
    First;
    // active := false;
  end;
  if CbItens.Items.Count > 0 then
    CbItens.ItemIndex := -1;

  cbDeposito.Items.Clear;
  dmadofinan.AtualQuery('ARMAZEM');
  with dmadofinan.QrDeposito do
  begin
    // if active = false then active := true;
    First;
    while not Eof do
    begin
      guarde := NovoObj.Create;
      guarde.cod := FieldByName('COD').asString;
      cbDeposito.Items.AddObject(FieldByName('NOME_DEP').asString, guarde);
      Next;
    end;
    First;
  end;
  if cbDeposito.Items.Count > 0 then
    cbDeposito.ItemIndex := -1;

end;

procedure TFrmRelDeposito.FormDestroy(Sender: TObject);
begin
  // ListPer.Free;
  { if AdoMestre <> nil then
    with AdoMestre do
    begin
    Destroy;
    end; }
  ExcelApplication1.Destroy;
  QrItensEntrada.Destroy;
  QrItensSaida.Destroy;
  QrSdoEnt.Destroy;
  QrSdoSai.Destroy;
  QrMovEst.Destroy;
{$IFNDEF QR}
  FrmQr1.Destroy;
{$ENDIF}
end;

procedure TFrmRelDeposito.Montegrids(tipo: Boolean);
begin
  with oFiltro do
  begin
    Campos.Clear;

    Campos.AddValores('COD', 'Codigo', 8, false, 0);
    Campos.AddValores('DESCR', 'Descricao', 40, false, 0);
    Campos.AddValores('UNID', 'Unid', 4, false, 0);
    Campos.AddValores('SDOANT', 'Sdo Ant', 12, true, 0);
    Campos.AddValores('ENTRADA', 'Entradas', 12, true, 0);
    Campos.AddValores('SAIDA', 'Saidas', 12, true, 0);
    Campos.AddValores('SDOATUAL', 'Saldo', 12, true, 0);
    Campos.AddValores('TRANSF', 'Transf', 8, true, 0);
  end;

end;

procedure TFrmRelDeposito.MontegridDetalhe(ListaDep: TStrings);
var
  i: integer;
begin
  with ofiltroDetalhe do
  begin
    Campos.Clear;
    Campos.AddValores('DATA', ' Data ', 10, false, 0);
    Campos.AddValores('TIPO', 'Tipo', 7, false, 0);
    Campos.AddValores('QuantEnt', 'Ent.(Un)', 8, true, 0);
    Campos.AddValores('ValorEnt', 'Ent.(R$)', 10, true, 0);
    Campos.AddValores('QuantSai', 'Saida(Un)', 8, true, 0);
    Campos.AddValores('ValorSai', 'Saida(R$)', 10, true, 0);
    Campos.AddValores('PUnit', 'Vlr Unid(R$)', 8, true, 0);
    Campos.AddValores('PUnit_calc', 'C.Médio (R$)', 8, true, 0);
    Campos.AddValores('Sdo', 'Saldo', 10, true, 0);
    Campos.AddValores('SdoValor', 'Saldo(R$)', 12, true, 0);
    Campos.AddValores('QuantTransf', 'Transf(Un)', 8, true, 0);

    if ListaDep.Count > 0 then
      for i := 0 to ListaDep.Count - 1 do
      begin
        Campos.AddValores('QUANT' + ListaDep[i], 'Dep.' + ListaDep[i],
          8, true, 0);
      end;
  end;

end;

function TFrmRelDeposito.CrieTabelaDetalhe(ListaDep: TStrings): TadoDataset;
var
  i: integer;
begin
  //
  result := TadoDataset.Create(self);
  with result do
  begin
    // Name := 'tabDetalhe';

    with FieldDefs do
    begin
      Clear;
      Add('DATA', ftDate, 0, false);
      Add('TIPO', ftString, 8, false);
      Add('QUANTENT', ftFloat, 0, false);
      Add('VALORENT', ftFloat, 0, false);
      Add('QUANTSAI', ftFloat, 0, false);
      Add('QUANTTRANSF', ftFloat, 0, false);
      Add('VALORSAI', ftFloat, 0, false);
      Add('SDO', ftFloat, 0, false);
      Add('SDOVALOR', ftFloat, 0, false);
      Add('PUNIT', ftFloat, 0, false);
      Add('PUNIT_CALC', ftFloat, 0, false);
      if ListaDep.Count > 0 then
        for i := 0 to ListaDep.Count - 1 do
        begin
          Add('QUANT' + ListaDep[i], ftFloat, 0, false);
        end;

    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao criar Tabela Detalhe');
      Destroy;
      exit;
    end;
  end;

end;

{
  Cells[colunas, linhas] := ' Data ';
  ColWidths[colunas] := 14 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Tipo';
  ColWidths[colunas] := 6 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Quant';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Valor(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Saldo';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Saldo(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'C.Médio(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);



}

{
  procedure TFrmRelDeposito.rbAlfaClick(Sender: TObject);
  begin
  if (AdoMestre <> nil) then
  begin
  if (sender as TRadioButton).Checked then
  AdoMestre.Sort := 'COD';
  end;

  end;

  procedure TFrmRelDeposito.RBCodigoClick(Sender: TObject);
  begin
  if (AdoMestre <> nil) then
  begin
  if (sender as TRadioButton).Checked then
  AdoMestre.Sort := 'DESC';

  end;
  end;
}
procedure TFrmRelDeposito.sbImpDetalheClick(Sender: TObject);
var
  i, j, z, g, y: integer;
  tlinha, tcampo: string;
  posicao, incremento, tamanholabel, posicao_inicial, tamanho: integer;
  ObjInfo: TImpInfo;
begin
  ObjInfo := TImpInfo.Create;

  // ObjInfo.sgMestre := sgCompara;
  // ObjInfo.sgDetalhe := SGMeses;
  // ObjInfo.SBCabecalho := sbCabMeses;
  // ObjInfo.sbTotais := sbTotMeses;
  if Prepare_MestreDetalhe_String(ObjInfo) = false then
  begin
    ObjInfo.Free;
    exit;
  end;
  ObjInfo.Free;

end;

procedure TFrmRelDeposito.sbTesteClick(Sender: TObject);
var
  LCID: integer;
  pFileName: OleVAriant;
  // oaux : TExcel_RelatorioGerencial;
  NumCOl: integer;
  tperiodo: string;
  tsetor: string;
  ListaTotal: TStrings;
  // objvalor: TObjValor;
  i: integer;
begin
  //
  if oFiltro.otable.RecordCount < 1 then
    exit;
  tperiodo := DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);
  ListaTotal := TStringList.Create;
  if PageControl1.TabIndex = 0 then
  begin

    NovoGenericoExportaExcel('Almoxarifado Geral ', tperiodo, oFiltro.otable,
      oFiltro.DbGrid, SaveDialog1, ExcelApplication1, ListaTotal);
  end
  else
  begin
    if ofiltroDetalhe.otable.RecordCount < 1 then
      exit;
    NovoGenericoExportaExcel(oFiltro.otable.FieldByName('COD').asString + ' ' +
      trim(oFiltro.otable.FieldByName('DESCR').asString), tperiodo,
      ofiltroDetalhe.otable, ofiltroDetalhe.DbGrid, SaveDialog1,
      ExcelApplication1, ListaTotal);

  end

  // oaux := TExcel_RelatorioGerencial.Create(ExcelApplication1);

end;

function Prepare_MestreDetalhe_String(ObjInfo: TImpInfo): Boolean;
var
  i, j, z, g, y: integer;
  tlinha, tcampo: string;
  posicao, incremento, tamanholabel, posicao_inicial, tamanho: integer;
begin
  result := true;
  // o default está vertical
  incremento := 5;
  posicao := 0;
{$IFNDEF QR}
  with FrmQr1 do
  begin
    i := 0;
    with QrPrincipal do
      while i < ControlCount do
      begin
        if (copy(Controls[i].Name, 1, 4) = 'Shap') then
          TQRShape(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Expr') then
          TQRExpr(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Labe') then
          TQRLabel(Controls[i]).Free
        else
          INC(i, 1);
      end;

    i := 0;
    with QrDetalhe do
      while i < ControlCount do
      begin
        if (copy(Controls[i].Name, 1, 4) = 'Shap') then
          TQRShape(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Expr') then
          TQRExpr(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Labe') then
          TQRLabel(Controls[i]).Free
        else
          INC(i, 1);
      end;

    i := 0;
    with QrCabecalho do
      while i < ControlCount do
      begin
        if (copy(Controls[i].Name, 1, 4) = 'Shap') then
          TQRShape(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Expr') then
          TQRExpr(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Labe') then
          TQRLabel(Controls[i]).Free
        else
          INC(i, 1);
      end;

    i := 0;
    with ChildBand1 do
      while i < ControlCount do
      begin
        if (copy(Controls[i].Name, 1, 4) = 'Shap') then
          TQRShape(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Expr') then
          TQRExpr(Controls[i]).Free
        else if (copy(Controls[i].Name, 1, 4) = 'Labe') then
          TQRLabel(Controls[i]).Free
        else
          INC(i, 1);

      end;

    i := 0;
    while i < QRBand1.ControlCount do
    begin
      if (copy(QRBand1.Controls[i].Name, 1, 5) = 'PtLab') then
        TQRLabel(QRBand1.Controls[i]).Free
      else
        INC(i, 1);
    end;

    // carrega lista
    QrPrincipal.Items.Clear;
    // a carga do principal
    for i := 1 to ObjInfo.sgMestre.RowCount - 1 do
    begin
      tlinha := '';
      for j := 1 to ObjInfo.sgMestre.ColCount - 1 do
      begin
        tcampo := '';
        if i = 0 then
          tcampo := ObjInfo.sgMestre.Cells[j, i]
        else
        begin
          if (j = 1) and (ObjInfo.sgMestre.Cells[j, i] = '') then
            break;
          tcampo := ObjInfo.sgMestre.Cells[j, i];
        end;
        tcampo := trim(tcampo);
        if j < 2 then
          while (length(tcampo) < (ObjInfo.sgMestre.ColWidths[j] div 6)) do
            tcampo := tcampo + ' '
        else
          while (length(tcampo) < (ObjInfo.sgMestre.ColWidths[j] div 6)) do
            tcampo := ' ' + tcampo;

        tlinha := tlinha + tcampo;
      end;

      if tlinha <> '' then
      begin
        QrPrincipal.Items.Add(tlinha);
      end;
    end;

    { QrSubDetalhe.OnNeedData := QRSubDetalheNeedData;




      if F_CompQuadras.rbGlebas.Checked = true then
      F_CompQuadras.ApronteQuadras(-1)
      else
      F_CompQuadras.ApronteDetalhe(-1);
    }

    i := 1;
    for j := 1 to 1 do
    begin
      posicao := posicao + incremento;
      with TQRExpr.Create(FrmQr1) do
      begin
        name := 'Expr_Cab' + inttostr(j);
        left := posicao;
        Top := 0;
        Height := QrCabecalho.Height - 1;
        Width := ObjInfo.sgDetalhe.ColWidths[j];
        Expression := 'copy(QRPrincipal,' + inttostr(i) + ',' +
          inttostr(ObjInfo.sgMestre.ColWidths[j] div 6) + ')';
        i := i + (ObjInfo.sgMestre.ColWidths[j] div 6);
        parent := QrCabecalho;
      end;
      posicao := posicao + ObjInfo.sgMestre.ColWidths[j];
    end;

    posicao := 0;
    for j := 1 to ObjInfo.sgDetalhe.ColCount - 1 do
    begin
      posicao := posicao + incremento;
      posicao := posicao + ObjInfo.sgDetalhe.ColWidths[j];
      // + (incremento div 2);
    end;
    posicao := posicao + 1;

    // criação do sobrecabecalho de Impressao
    // linha de baixo
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Cab' + inttostr(0);
      left := 0;
      Top := QrCabecalho.Height - 1;
      Height := 1;
      Width := posicao;
      parent := QrCabecalho;
    end;

    posicao := 0;
    for j := 1 to 2 do // numero de colunas antes do inicio do sobre-cab
    begin
      posicao := posicao + incremento;
      posicao := posicao + ObjInfo.sgDetalhe.ColWidths[j];
      // + (incremento div 2);
    end;
    posicao_inicial := posicao;
    // posicao := posicao + 1;

    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Cab' + inttostr(1); // já existe
      left := posicao;
      Top := 0;
      Height := QrCabecalho.Height - 1;
      Width := 1;
      parent := QrCabecalho;
    end;
    z := 2;
    tamanho := posicao;
    posicao := posicao + incremento;
    for j := 0 to ObjInfo.SBCabecalho.Panels.Count - 1 do
    begin
      with TQRLabel.Create(FrmQr1) do
      begin
        name := 'Labe_Cab' + inttostr(j);
        left := posicao;
        Top := 0;
        Height := QrCabecalho.Height - 1;
        Width := ObjInfo.SBCabecalho.Panels.Items[j].Width;
        Caption := ObjInfo.SBCabecalho.Panels.Items[j].Text;
        Alignment := taCenter;
        parent := QrCabecalho;
      end;
      posicao := posicao + ObjInfo.SBCabecalho.Panels.Items[j].Width - 1;

      while (z < ObjInfo.sgDetalhe.ColCount) and (tamanho < posicao) do
      begin
        INC(z, 1);
        tamanho := tamanho + ObjInfo.sgDetalhe.ColWidths[z] + incremento;
      end;
      if tamanho > posicao then
        posicao := tamanho;
      with TQRShape.Create(FrmQr1) do
      begin
        name := 'Shap_Cab' + inttostr(j + 2);
        left := posicao;
        Top := 0;
        Height := QrCabecalho.Height - 1;
        Width := 1;
        parent := QrCabecalho;
      end;
    end;
    // posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Cab' + inttostr(j + 2 + 1);
      left := posicao_inicial;
      Top := 0;
      Height := 1;
      Width := (posicao - posicao_inicial) + 1;
      parent := QrCabecalho;
    end;



    // Banda de Continuidade

    ChildBand1.Enabled := false;
    ChildBand1.Top := QrCabecalho.Top;
    ChildBand1.Height := QrCabecalho.Height;
    posicao := 0;
    i := 1;
    j := 1;
    posicao := posicao + incremento;
    with TQRLabel.Create(FrmQr1) do
    begin
      name := 'Labe_Child' + inttostr(0);
      left := posicao;
      Top := 0;
      Height := ChildBand1.Height - 1;
      Width := ObjInfo.sgDetalhe.ColWidths[j];
      Caption := '(cont.) ';
      parent := ChildBand1;
    end;
    posicao := posicao + incremento + 40;
    with TQRExpr.Create(FrmQr1) do
    begin
      name := 'Expr_Child' + inttostr(j);
      left := posicao;
      Top := 0;
      Height := ChildBand1.Height - 1;
      Width := ObjInfo.sgDetalhe.ColWidths[j];
      Expression := 'copy(QRPrincipal,' + inttostr(i) + ',' +
        inttostr(ObjInfo.sgMestre.ColWidths[j] div 6) + ')';
      // i := i + (objInfo.sgMestre.ColWidths[j] div 6);
      parent := ChildBand1;
    end;

    posicao := 0;
    for j := 1 to ObjInfo.sgDetalhe.ColCount - 1 do
    begin
      posicao := posicao + incremento;
      posicao := posicao + ObjInfo.sgDetalhe.ColWidths[j];
      // + (incremento div 2);
    end;
    posicao := posicao + 1;

    // criação do sobrecabecalho de Impressao
    // linha de baixo
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Child' + inttostr(0);
      left := 0;
      Top := ChildBand1.Height - 1;
      Height := 1;
      Width := posicao;
      parent := ChildBand1;
    end;

    posicao := 0;
    for j := 1 to 2 do // numero de colunas antes do inicio do sobre-cab
    begin
      posicao := posicao + incremento;
      posicao := posicao + ObjInfo.sgDetalhe.ColWidths[j];
      // + (incremento div 2);
    end;
    posicao_inicial := posicao;
    // posicao := posicao + 1;

    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Child' + inttostr(1);
      left := posicao;
      Top := 0;
      Height := ChildBand1.Height - 1;
      Width := 1;
      parent := ChildBand1;
    end;

    z := 2;
    tamanho := posicao;
    posicao := posicao + incremento;
    for j := 0 to ObjInfo.SBCabecalho.Panels.Count - 1 do
    begin
      // tcampo := trim(objInfo.sbCabecalho.Panels.Items[j].text);

      with TQRLabel.Create(FrmQr1) do
      begin
        name := 'Labe_Child' + inttostr(1 + j);
        left := posicao;
        Top := 0;
        Height := ChildBand1.Height - 1;
        Width := ObjInfo.SBCabecalho.Panels.Items[j].Width;
        Caption := ObjInfo.SBCabecalho.Panels.Items[j].Text;
        Alignment := taCenter;
        parent := ChildBand1;
      end;

      posicao := posicao + ObjInfo.SBCabecalho.Panels.Items[j].Width - 1;

      while (z < ObjInfo.sgDetalhe.ColCount) and (tamanho < posicao) do
      begin
        INC(z, 1);
        tamanho := tamanho + ObjInfo.sgDetalhe.ColWidths[z] + incremento;
      end;

      if tamanho > posicao then
        posicao := tamanho;

      with TQRShape.Create(FrmQr1) do
      begin
        name := 'Shap_Child' + inttostr(j + 2);
        left := posicao;
        Top := 0;
        Height := ChildBand1.Height - 1;
        Width := 1;
        parent := ChildBand1;
      end;
    end;
    // posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Child' + inttostr(j + 2 + 1);
      left := posicao_inicial;
      Top := 0;
      Height := 1;
      Width := (posicao - posicao_inicial) + 1;
      parent := ChildBand1;
    end;

    posicao := 0;
    j := 0;
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Detal' + inttostr(1);
      left := posicao;
      Top := 0;
      Height := QrDetalhe.Height - 1;
      Width := 1;
      parent := QrDetalhe;
    end;

    i := 1;
    for j := 1 to ObjInfo.sgDetalhe.ColCount - 1 do
    begin
      posicao := posicao + incremento;
      with TQRExpr.Create(FrmQr1) do
      begin
        name := 'Expr_Detal' + inttostr(j);
        left := posicao;
        Top := 0;
        Height := QrDetalhe.Height - 1;
        Width := ObjInfo.sgDetalhe.ColWidths[j];
        Expression := 'copy(QRDetalhe,' + inttostr(i) + ',' +
          inttostr(ObjInfo.sgDetalhe.ColWidths[j] div 6) + ')';
        i := i + (ObjInfo.sgDetalhe.ColWidths[j] div 6);
        parent := QrDetalhe;
      end;
      posicao := posicao + ObjInfo.sgDetalhe.ColWidths[j];
      with TQRShape.Create(FrmQr1) do
      begin
        name := 'Shap_Detal' + inttostr(2 + j);
        left := posicao;
        Top := 0;
        Height := QrDetalhe.Height - 1;
        Width := 1;
        parent := QrDetalhe;
      end;
    end;
    posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQr1) do
    begin
      name := 'Shap_Detal' + inttostr(j + 2 + 1);
      left := 0;
      Top := QrDetalhe.Height - 1;
      Height := 1;
      Width := posicao;
      parent := QrDetalhe;
    end;

  end;

{$ENDIF}
end;

procedure TFrmRelDeposito.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

end.

{
  procedure TFrmRelDeposito.ApronteDetalhe();
  var
  ponto: Tpoint;
  tcod: string;
  j, i, ind1, colunas, linhas, ind_dep: integer;
  tvalor, tquant, tcust_me: double;
  tdata_ini, inicio, fim, tdata_cus: TDateTime;
  // Ano,MEs,Dia : Word;
  ListaDep: TStrings;
  oDeposito: TDeposito;
  ojson: TJSONARRAY;
  // qrMovest : TAdoDataSet;
  deposito: string;
  tsdoanterior: double;
  begin

  ListaDep := TStringList.Create;

  if adoMestre.RecordCount < 1 then exit;

  tcod := adoMestre.FieldByName('COD').asString;
  ojson := GenericoPesquisaCampo
  ('SELECT COD , DATA_CAD FROM CADEST WHERE COD =''' + tcod + '''',
  dmadofinan.PATH_ESCRITOR);
  if (ojson.Size = 0) then
  exit;
  tdata_ini := strtodate(ojson.Get(1).value);


  tquant := 0;
  tvalor := 0;

  tquant := tsdoanterior;

  tcust_me := 0; // ptROUND(tVALOR/tQUANT,4);

  with SGMeses do
  begin
  enabled := false;
  visible := false;
  Width := 20;
  sbTotMeses.Top := (TabSheet1.Height - sbTotMeses.Height - 12);
  sbTotMeses.visible := false;
  ponto := GetAveCharSize(Canvas);
  for ind1 := 0 to RowCount - 1 do
  Rows[ind1].Clear;
  for ind1 := 0 to ColCount - 1 do
  Cols[ind1].Clear;

  ColCount := 1 + 4 + 3; // data,tipo,quant,valor ,...(depositos)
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

  Cells[colunas, linhas] := ' Data ';
  ColWidths[colunas] := 14 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Tipo';
  ColWidths[colunas] := 6 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Quant';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Valor(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Saldo';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'Saldo(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  Cells[colunas, linhas] := 'C.Médio(R$)';
  ColWidths[colunas] := 12 * ponto.x;
  INC(colunas, 1);

  colunas := FixedCols;

  linhas := FixedRows;

  QrMovEst := DevolveQuery('SELECT * FROM MOVEST WHERE COD = '+QuotedStr(tcod) +
  ' ORDER BY DATA,TIPO ', dmadofinan.PATH_ESCRITOR, '', QrMovEst);
  QrMovEst.Filtered := false;

  deposito := '';
  if cbDeposito.ItemIndex > -1 then
  begin
  deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
  end;
  if (deposito <> '') then
  begin
  QrMovEst.Filter := '(DEPOSITO = ''' + deposito + ''') AND ' + ' ( DATA <#'
  + Formatdatetime('dd/mm/yyyy', dtData1.Date) + '#)  ';
  end
  else
  QrMovEst.Filter := ' ( DATA <#' + Formatdatetime('dd/mm/yyyy',
  dtData1.Date) + '#)  ';

  QrMovEst.Filtered := true;
  // pegue os saldos alteriores...

  with QrMovEst do
  begin
  while (not Eof) do
  begin
  if Fieldbyname('TIPO2').asString <> 'T' then
  begin
  if Fieldbyname('TIPO').asString = 'E' then
  begin
  if (Fieldbyname('VALOR').asFloat <> 0) then
  tvalor := tvalor + Fieldbyname('VALOR').asFloat
  else
  tvalor := ptROUND(tcust_me * Fieldbyname('QUANT').asFloat, 2);
  // caso de uma devolucao de entrada que seja nao uma compra e sim uma devolucao de mercadoria

  tquant := tquant + Fieldbyname('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptROUND(tvalor / tquant, 4);
  tdata_cus := Fieldbyname('DATA').asDateTime;
  end;

  end
  else if Fieldbyname('TIPO').asString = 'S' then
  begin
  tvalor := tvalor - ptROUND(tcust_me * Fieldbyname('QUANT')
  .asFloat, 2);
  tquant := tquant - Fieldbyname('QUANT').asFloat;
  end;

  end
  else
  begin

  end;
  ind_dep := ListaDep.IndexOf(Fieldbyname('Deposito').asString);
  if ind_dep = -1 then
  begin
  ColCount := ColCount + 1;
  oDeposito := TDeposito.Create;
  oDeposito.Coluna := ColCount - 1;
  oDeposito.Total := 0;
  Cells[oDeposito.Coluna, 0] := 'Dep.' +
  Fieldbyname('Deposito').asString;
  ColWidths[oDeposito.Coluna] := 12 * ponto.x;
  ListaDep.AddObject(Fieldbyname('Deposito').asString, oDeposito);
  ind_dep := ListaDep.Count - 1;
  end
  else
  oDeposito := TDeposito(ListaDep.Objects[ind_dep]);

  if Fieldbyname('TIPO').asString = 'E' then
  begin
  oDeposito.Total := oDeposito.Total + Fieldbyname('QUANT').asFloat;
  end
  else
  begin
  oDeposito.Total := oDeposito.Total - Fieldbyname('QUANT').asFloat;
  end;
  ListaDep.Objects[ind_dep] := oDeposito;
  Next;
  end;
  end;
  // linhas := linhas + 1;
  if (tquant <> 0) and (tvalor <> 0) then
  tcust_me := ptROUND(tvalor / tquant, 4);
  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;

  Cells[1, linhas] := datetostr(tdata_ini);
  Cells[2, linhas] := '';
  Cells[3, linhas] := 'Sdo';
  // CompleteString(tquant,ffnumber,12,2),ColWidths[3],false);
  Cells[4, linhas] := '';;
  // CompleteString(Canvas,tvalor,ffnumber,12,2),ColWidths[4],false)
  Cells[5, linhas] := CompleteString(Canvas, floattostrf(tquant, ffnumber, 12,
  2), ColWidths[5], false);
  Cells[6, linhas] := CompleteString(Canvas, floattostrf(tvalor, ffnumber, 12,
  2), ColWidths[6], false);
  Cells[7, linhas] := CompleteString(Canvas, floattostrf(tcust_me, ffnumber,
  12, 2), ColWidths[7], false);
  for ind_dep := 0 to ListaDep.Count - 1 do
  begin
  oDeposito := TDeposito(ListaDep.Objects[ind_dep]);
  Cells[oDeposito.Coluna, linhas] :=
  CompleteString(Canvas, floattostrf(oDeposito.Total, ffnumber, 12, 2),
  ColWidths[oDeposito.Coluna], false);
  end;

  INC(linhas, 1);

  tcust_me := 0;
  QrMovEst.Filtered := false;
  deposito := '';
  if cbDeposito.ItemIndex > -1 then
  begin
  deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
  end;
  if (deposito <> '') then
  begin
  QrMovEst.Filter := '(DEPOSITO = ''' + deposito + ''') AND ' +
  ' ( DATA >= #' + Formatdatetime('dd/mm/yyyy', dtData1.Date) + '#) AND '
  + '  (DATA <= #' + Formatdatetime('dd/mm/yyyy', dtData2.Date) + '# ) ';
  end
  else
  QrMovEst.Filter := ' ( DATA >= #' + Formatdatetime('dd/mm/yyyy',
  dtData1.Date) + '#) AND ' + '  (DATA <= #' +
  Formatdatetime('dd/mm/yyyy', dtData2.Date) + '# ) ';

  QrMovEst.Filtered := true;
  with QrMovEst do
  begin
  while (not Eof) do
  begin
  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;

  if Fieldbyname('TIPO2').asString <> 'T' then
  begin
  if Fieldbyname('TIPO').asString = 'E' then
  begin
  if (Fieldbyname('VALOR').asFloat <> 0) then
  tvalor := tvalor + Fieldbyname('VALOR').asFloat
  else
  tvalor := ptROUND(tcust_me * Fieldbyname('QUANT').asFloat, 2);
  // caso de uma devolucao de entrada que seja nao uma compra e sim uma devolucao de mercadoria

  tquant := tquant + Fieldbyname('QUANT').asFloat;
  if (tquant <> 0) and (tvalor <> 0) then
  begin
  tcust_me := ptROUND(tvalor / tquant, 4);
  tdata_cus := Fieldbyname('DATA').asDateTime;
  end;

  end
  else if Fieldbyname('TIPO').asString = 'S' then
  begin
  tvalor := tvalor - ptROUND(tcust_me * Fieldbyname('QUANT')
  .asFloat, 2);
  tquant := tquant - Fieldbyname('QUANT').asFloat;
  end;
  Cells[1, linhas] := datetostr(Fieldbyname('DATA').asDateTime);
  Cells[2, linhas] := Fieldbyname('TIPO').asString;
  Cells[3, linhas] := CompleteString(Canvas,
  floattostrf(Fieldbyname('QUANT').asFloat, ffnumber, 12, 2),
  ColWidths[3], false);
  if Fieldbyname('TIPO').asString = 'E' then
  begin
  if Fieldbyname('VALOR').asFloat <> 0 then
  Cells[4, linhas] := CompleteString(Canvas,
  floattostrf(Fieldbyname('VALOR').asFloat, ffnumber, 12, 2),
  ColWidths[4], false)
  else
  Cells[4, linhas] := CompleteString(Canvas,
  floattostrf(ptROUND(tcust_me * Fieldbyname('QUANT').asFloat, 2),
  ffnumber, 12, 2), ColWidths[4], false);
  end
  else
  Cells[4, linhas] := CompleteString(Canvas,
  floattostrf(ptROUND(tcust_me * Fieldbyname('QUANT').asFloat, 2),
  ffnumber, 12, 2), ColWidths[4], false);
  end
  else
  begin
  Cells[1, linhas] := datetostr(Fieldbyname('DATA').asDateTime);
  Cells[2, linhas] := Fieldbyname('TIPO2').asString;
  Cells[3, linhas] := CompleteString(Canvas,
  floattostrf(Fieldbyname('QUANT').asFloat, ffnumber, 12, 2),
  ColWidths[3], false);
  Cells[4, linhas] := CompleteString(Canvas,
  floattostrf(Fieldbyname('VALOR').asFloat, ffnumber, 12, 2),
  ColWidths[4], false)
  end;
  Cells[5, linhas] := CompleteString(Canvas, floattostrf(tquant, ffnumber,
  12, 2), ColWidths[5], false);
  Cells[6, linhas] := CompleteString(Canvas, floattostrf(tvalor, ffnumber,
  12, 2), ColWidths[6], false);
  Cells[7, linhas] := CompleteString(Canvas,
  floattostrf(tcust_me, ffnumber, 12, 2), ColWidths[7], false);
  ind_dep := ListaDep.IndexOf(Fieldbyname('Deposito').asString);
  if ind_dep = -1 then
  begin
  ColCount := ColCount + 1;
  oDeposito := TDeposito.Create;
  oDeposito.Coluna := ColCount - 1;
  oDeposito.Total := 0;
  Cells[oDeposito.Coluna, 0] := 'Dep.' +
  Fieldbyname('Deposito').asString;
  ColWidths[oDeposito.Coluna] := 12 * ponto.x;
  ListaDep.AddObject(Fieldbyname('Deposito').asString, oDeposito);
  ind_dep := ListaDep.Count - 1;
  end
  else
  oDeposito := TDeposito(ListaDep.Objects[ind_dep]);

  if Fieldbyname('TIPO').asString = 'E' then
  begin
  oDeposito.Total := oDeposito.Total + Fieldbyname('QUANT').asFloat;
  Cells[oDeposito.Coluna, linhas] :=
  CompleteString(Canvas, floattostrf(Fieldbyname('QUANT').asFloat,
  ffnumber, 12, 2), ColWidths[oDeposito.Coluna], false);
  end
  else
  begin
  oDeposito.Total := oDeposito.Total - Fieldbyname('QUANT').asFloat;
  Cells[oDeposito.Coluna, linhas] :=
  CompleteString(Canvas, floattostrf(Fieldbyname('QUANT').asFloat *
  -1, ffnumber, 12, 2), ColWidths[oDeposito.Coluna], false);
  end;
  ListaDep.Objects[ind_dep] := oDeposito;
  Next;
  INC(linhas, 1);
  end;
  end;
  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;
  Cells[1, linhas] := 'Totais =>';
  for i := 0 to ListaDep.Count - 1 do
  begin
  oDeposito := TDeposito(ListaDep.Objects[i]);
  Cells[oDeposito.Coluna, linhas] :=
  CompleteString(Canvas, floattostrf(oDeposito.Total, ffnumber, 12, 2),
  ColWidths[oDeposito.Coluna], false);
  end;

  Width := 20;
  Height := DefaultRowHeight * (RowCount + 1);

  i := 0;
  while (Top + Height) > sbTotMeses.Top do
  begin
  INC(i, 1);
  Height := DefaultRowHeight * (RowCount - i);
  end;
  for i := 0 to (ColCount - 1) do
  begin
  Width := Width + ColWidths[i] + 1;
  end;
  if Width > (TabSheet2.Width - 30) then
  Width := (TabSheet2.Width - 30);
  enabled := true;
  visible := true;
  end;

  ListaDep.Free;
  // QrMovest.Destroy;

  end;

}
