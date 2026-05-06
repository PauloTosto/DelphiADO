unit fRelDeposito_Old;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, Grids, StdCtrls, Spin, Buttons, ExtCtrls, Db, // DBTables, funcoes,
  QuickRpt, QrCtrls,
  Printers, funcoes_estoque, AdoDb, funcoes_server, DBXJSON, funcoes_conversao,
  System.JSON,
  estoque_atualiza;

type
  TFrmRelDeposito_old = class(TForm)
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
    GroupBox1: TGroupBox;
    rbAlfa: TRadioButton;
    RBCodigo: TRadioButton;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    TabSheet2: TTabSheet;
    sbTotais: TStatusBar;
    sgCompara: TStringGrid;
    sbTeste: TSpeedButton;
    sbCabMeses: TStatusBar;
    SGMeses: TStringGrid;
    sbTotMeses: TStatusBar;
    sbImpDetalhe: TSpeedButton;
    btnAtual: TButton;
    procedure sbBotaoOkClick(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
    procedure sbTesteClick(Sender: TObject);
    procedure sbImpDetalheClick(Sender: TObject);

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure btnAtualClick(Sender: TObject);
    // procedure RBCodigoClick(Sender: TObject);
    // procedure rbAlfaClick(Sender: TObject);

  private
    { Private declarations }
    TabProv, QrItensEntrada, QrItensSaida, QrSdoEnt, QrSdoSai,
      QrMovEst: TAdoDataSet;
  public
    procedure ApronteDetalhe(linhaGeral: integer);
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

  TDeposito = class(TObject)
    Total: double;
    Coluna: integer;
  end;

  { TQRBandType = (rbTitle, rbPageHeader, rbDetail, rbPageFooter, rbSummary,
    rbGroupHeader, rbGroupFooter, rbSubDetail, rbColumnHeader,
    rbOverlay, rbChild); }
function Prepare_MestreDetalhe_String(ObjInfo: TImpInfo): boolean;

var
  FrmRelDeposito_old: TFrmRelDeposito_old;
  Col_Fixas: integer = 0;

implementation

uses fQRComparaQuadras, fQRQuadras, fqr1, u_dmadofinan; // dmtrabalho,
{$R *.DFM}

procedure TFrmRelDeposito_old.sbBotaoOkClick(Sender: TObject);
{ function TenteExcluir(oTable:TTable):Boolean;
  begin
  result := true;
  if not oTable.Exists then exit;
  oTable.Active := false;
  try
  oTable.DeleteTable;
  except
  result := false;
  exit;
  end;
  end;
}
var
  tdir, tcod, TDeposito: string;
  i, ind1, colunas, linhas, j, num: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  str, datastring: string;
  data1, data2, inicio, fim: TDateTime;
  Ano, Mes, Dia: word;
  tsdo: double;
  tarea, totarea, tquant: double;
  // tabprovfiltro : TAdoDataset;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e

  // tabprovfiltro := TAdoDataset.Create(self);
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  if (TabProv <> nil) then
    TabProv.Destroy;

  TabProv := TAdoDataSet.Create(self);
  with TabProv do
  begin
    Name := 'TPESQ1';

    with FieldDefs do
    begin
      Clear;
      Add('COD', ftString, 4, false);
      Add('DESCR', ftString, 35, false);
      Add('SDOANT', ftFloat, 0, false);
      Add('ENTRADA', ftFloat, 0, false);
      Add('SAIDA', ftFloat, 0, false);
    //  Add('VLRSDOANT', ftFloat, 0, false);
    end;
    try
      CreateDataSet;
    except
      ShowMessage('Erro ao criar Tabela Temporaria');
      Destroy;
      exit;
    end;
  end;

  TDeposito := '';
  if (cbDeposito.ItemIndex > -1) then
    TDeposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;

  tcod := '';
  CbItens.ItemIndex := CbItens.Items.IndexOf(CbItens.Text);
  if (CbItens.ItemIndex > -1) then
    tcod := NovoObj(CbItens.Items.Objects[CbItens.ItemIndex]).cod;

  datastring := '';
  if TDeposito <> '' then
    datastring := ' and (DEPOSITO = ''' + TDeposito + ''') ';
  if tcod <> '' then
    datastring := datastring + ' and (CADEST.COD = ''' + tcod + ''') ';

  str := 'Select cadest.Cod,cadest.Desc as Descr ,sum(movest.Quant) as tot  FROM Cadest, '
    + ' Movest WHERE (cadest.cod = movest.cod) AND ' +
    ' ( MOVEST.DATA BETWEEN CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.Date) + ''') ' + ' and CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.Date) + ''') ) ' + ' and (TIPO = ''E'') ' + datastring +
    ' group by cadest.cod,cadest.Desc order by cadest.cod';

  QrItensEntrada := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    QrItensEntrada);

  str := 'Select cadest.Cod,cadest.Desc as Descr ,sum(movest.Quant) as tot  FROM Cadest, '
    + 'Movest WHERE (cadest.cod = movest.cod) AND ' +
    ' ( MOVEST.DATA BETWEEN CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.Date) + ''') ' + ' and CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData2.Date) + ''') ) ' + ' and (TIPO = ''S'') ' + datastring +
    ' group by cadest.cod,cadest.Desc order by cadest.cod';

  QrItensSaida := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrItensSaida);

  str := 'Select cadest.Cod,cadest.Desc as Descr ,sum(movest.Quant) as tot FROM Cadest as Cadest '
    + 'LEFT OUTER JOIN  Movest ON (cadest.cod = movest.cod) WHERE ' +
    ' ( MOVEST.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.Date) +
    ''')) ' + ' and (TIPO = ''E'') ' + datastring +
    ' group by cadest.cod,cadest.Desc order by cadest.cod';

  QrSdoEnt := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoEnt);

  str := 'Select cadest.Cod,cadest.Desc as Descr ,sum(movest.Quant) as tot FROM Cadest as Cadest '
    + 'LEFT OUTER JOIN  Movest ON (cadest.cod = movest.cod) WHERE ' +
    ' ( MOVEST.DATA < CTOD(''' + Formatdatetime('mm/dd/yyyy', dtData1.Date) +
    ''')) ' + ' and (TIPO = ''S'') ' + datastring +
    ' group by cadest.cod,cadest.Desc order by cadest.cod';

  QrSdoSai := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', QrSdoSai);
  with TabProv do
  begin
    Sort := 'COD';

  end;

  while (not QrItensEntrada.Eof) and (not QrItensSaida.Eof) do
  begin
    if QrItensEntrada.Fieldbyname('COD').asString = QrItensSaida.Fieldbyname
      ('COD').asString then
    begin
      if (QrItensEntrada.Fieldbyname('TOT').asFloat = 0) and
        (QrItensSaida.Fieldbyname('TOT').asFloat = 0) then
      begin
        QrItensSaida.Next;
        QrItensEntrada.Next;
        continue;
      end;
      with TabProv do
      begin
        append;
        Fieldbyname('COD').asString := QrItensEntrada.Fieldbyname
          ('COD').asString;
        Fieldbyname('DESCR').asString := QrItensEntrada.Fieldbyname
          ('DESCR').asString;
        Fieldbyname('ENTRADA').asFloat := QrItensEntrada.Fieldbyname
          ('TOT').asFloat;
        Fieldbyname('SAIDA').asFloat := QrItensSaida.Fieldbyname('TOT').asFloat;
        POST;
      end;
      QrItensSaida.Next;
      QrItensEntrada.Next;
    end
    else if (QrItensEntrada.Fieldbyname('COD').asString <
      QrItensSaida.Fieldbyname('COD').asString) then
    begin
      with TabProv do
      begin
        append;
        Fieldbyname('COD').asString := QrItensEntrada.Fieldbyname
          ('COD').asString;
        Fieldbyname('DESCR').asString := QrItensEntrada.Fieldbyname
          ('DESCR').asString;
        Fieldbyname('ENTRADA').asFloat := QrItensEntrada.Fieldbyname
          ('TOT').asFloat;
        POST;
      end;
      QrItensEntrada.Next;
    end
    else
    begin
      with TabProv do
      begin
        append;
        Fieldbyname('COD').asString := QrItensSaida.Fieldbyname('COD').asString;
        Fieldbyname('DESCR').asString := QrItensSaida.Fieldbyname
          ('DESCR').asString;
        Fieldbyname('Saida').asFloat := QrItensSaida.Fieldbyname('TOT').asFloat;
        POST;
      end;
      QrItensSaida.Next;
    end;
  end;

  while (not QrItensEntrada.Eof) do
  begin
    with TabProv do
    begin
      append;
      Fieldbyname('COD').asString := QrItensEntrada.Fieldbyname('COD').asString;
      Fieldbyname('DESCR').asString := QrItensEntrada.Fieldbyname
        ('DESCR').asString;
      Fieldbyname('ENTRADA').asFloat := QrItensEntrada.Fieldbyname
        ('TOT').asFloat;
      POST;
    end;
    QrItensEntrada.Next;
  end;
  while (not QrItensSaida.Eof) do
  begin
    with TabProv do
    begin
      append;
      Fieldbyname('COD').asString := QrItensSaida.Fieldbyname('COD').asString;
      Fieldbyname('DESCR').asString := QrItensSaida.Fieldbyname
        ('DESCR').asString;
      Fieldbyname('Saida').asFloat := QrItensSaida.Fieldbyname('TOT').asFloat;
      POST;
    end;
    QrItensSaida.Next;
  end;

  while (not QrSdoEnt.Eof) and (not QrSdoSai.Eof) do
  begin
    if QrSdoEnt.Fieldbyname('COD').asString = QrSdoSai.Fieldbyname('COD').asString
    then
    begin
      if (QrSdoEnt.Fieldbyname('TOT').isnull) and
        (QrSdoSai.Fieldbyname('TOT').isnull) then
      begin
        QrSdoEnt.Next;
        QrSdoSai.Next;
        continue;
      end;
      // procura na table
      TabProv.Filter := 'COD =''' + QrSdoEnt.Fieldbyname('COD').asString + '''';
      TabProv.Filtered := true;
      with TabProv do
      begin
        if (TabProv.RecordCount = 0) then
        begin
          append;
          Fieldbyname('COD').asString := QrSdoEnt.Fieldbyname('COD').asString;
          Fieldbyname('DESCR').asString :=
            QrSdoEnt.Fieldbyname('DESCR').asString;
          Fieldbyname('SDOANT').asFloat := QrSdoEnt.Fieldbyname('TOT').asFloat -
            QrSdoSai.Fieldbyname('TOT').asFloat;
      //    Fieldbyname('VLRSDOANT').asFloat := QrSdoEnt.Fieldbyname('TOTVALOR')
        //    .asFloat - QrSdoSai.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end
        ELSE
        begin
          EDIT;
          Fieldbyname('SDOANT').asFloat := QrSdoEnt.Fieldbyname('TOT').asFloat -
            QrSdoSai.Fieldbyname('TOT').asFloat;
         // Fieldbyname('VLRSDOANT').asFloat := QrSdoEnt.Fieldbyname('TOTVALOR')
           // .asFloat - QrSdoSai.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end;
      end;
      QrSdoEnt.Next;
      QrSdoSai.Next;
    end
    else if QrSdoEnt.Fieldbyname('COD').asString < QrSdoSai.Fieldbyname('COD').asString
    then
    begin
      if (QrSdoEnt.Fieldbyname('TOT').asFloat = 0) then
      begin
        QrSdoEnt.Next;
        continue;
      end;
      TabProv.Filter := 'COD =''' + QrSdoEnt.Fieldbyname('COD').asString + '''';
      TabProv.Filtered := true;
      with TabProv do
      begin
        if (TabProv.RecordCount = 0) then
        begin
          append;
          Fieldbyname('COD').asString := QrSdoEnt.Fieldbyname('COD').asString;
          Fieldbyname('DESCR').asString :=
            QrSdoEnt.Fieldbyname('DESCR').asString;
          Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat +
            QrSdoEnt.Fieldbyname('TOT').asFloat;
          //Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT')
           // .asFloat + QrSdoEnt.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end
        ELSE
        begin
          EDIT;
          Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat +
            QrSdoEnt.Fieldbyname('TOT').asFloat;
         // Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT')
          //  .asFloat + QrSdoEnt.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end;
      end;
      QrSdoEnt.Next;
    end
    else
    begin
      if (QrSdoSai.Fieldbyname('TOT').asFloat = 0) then
      begin
        QrSdoSai.Next;
        continue;
      end;
      TabProv.Filter := 'COD =''' + QrSdoSai.Fieldbyname('COD').asString + '''';
      TabProv.Filtered := true;
      with TabProv do
      begin
        if (TabProv.RecordCount = 0) then
        begin
          append;
          Fieldbyname('COD').asString := QrSdoSai.Fieldbyname('COD').asString;
          Fieldbyname('DESCR').asString :=
            QrSdoSai.Fieldbyname('DESCR').asString;
          Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat -
            QrSdoSai.Fieldbyname('TOT').asFloat;
         // Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT')
           // .asFloat - QrSdoSai.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end
        ELSE
        begin
          EDIT;
          Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat -
            QrSdoSai.Fieldbyname('TOT').asFloat;
         // Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT')
          //  .asFloat - QrSdoSai.Fieldbyname('TOTVALOR').asFloat;
          POST;
        end;
      end;
      QrSdoSai.Next;
    end;
  end;

  while (not QrSdoEnt.Eof) do
  begin
    if (QrSdoEnt.Fieldbyname('TOT').asFloat = 0) then
    begin
      QrSdoEnt.Next;
      continue;
    end;
    TabProv.Filter := 'COD =''' + QrSdoEnt.Fieldbyname('COD').asString + '''';
    TabProv.Filtered := true;
    with TabProv do
    begin
      if TabProv.RecordCount = 0 then
      begin
        append;
        Fieldbyname('COD').asString := QrSdoEnt.Fieldbyname('COD').asString;
        Fieldbyname('DESCR').asString := QrSdoEnt.Fieldbyname('DESCR').asString;
      end
      ELSE
        EDIT;
      Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat +
        QrSdoEnt.Fieldbyname('TOT').asFloat;
    //  Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT').asFloat +
      //  QrSdoEnt.Fieldbyname('TOTVALOR').asFloat;
      POST;
    end;
    QrSdoEnt.Next;
  end;

  while (not QrSdoSai.Eof) do
  begin
    if (QrSdoSai.Fieldbyname('TOT').asFloat = 0) then
    begin
      QrSdoSai.Next;
      continue;
    end;
    TabProv.Filter := 'COD =''' + QrSdoSai.Fieldbyname('COD').asString + '''';
    TabProv.Filtered := true;
    with TabProv do
    begin
      if TabProv.RecordCount = 0 then
      begin
        append;
        Fieldbyname('COD').asString := QrSdoSai.Fieldbyname('COD').asString;
        Fieldbyname('DESCR').asString := QrSdoSai.Fieldbyname('DESCR').asString;
      end
      ELSE
        EDIT;
      Fieldbyname('SDOANT').asFloat := Fieldbyname('SDOANT').asFloat -
        QrSdoSai.Fieldbyname('TOT').asFloat;
   //   Fieldbyname('VALORSDOANT').asFloat := Fieldbyname('VALORSDOANT').asFloat -
     //   QrSdoSai.Fieldbyname('TOTVALOR').asFloat;
      POST;
    end;
    QrSdoSai.Next;
  end;

  TabProv.Filtered := false;

  if rbAlfa.Checked = true then
  begin
    TabProv.Sort := 'DESCR';
  end;
  TabProv.First;

  with sgCompara do
  begin
    totarea := 0;
    enabled := false;
    visible := false;
    Width := 20;
    sbTotais.Top := (TabSheet1.Height - sbTotais.Height - 12);
    sbTotais.visible := false;
    ponto := GetAveCharSize(Canvas);
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;

    ColCount := 6 + 1;

    FixedRows := 1;
    FixedCols := 1;

    RowCount := 2;
    // tam da coluna fixa
    ColWidths[0] := ponto.x;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;

    Cells[colunas, linhas] := 'Codigo';
    ColWidths[colunas] := 8 * ponto.x;
    INC(colunas, 1);

    Cells[colunas, linhas] := 'Descricao';
    ColWidths[colunas] := 40 * ponto.x;
    INC(colunas, 1);

    ColWidths[colunas] := 15 * ponto.x;
    Cells[colunas, linhas] := '       Sdo Ant';
    // completestring(Canvas,'Sdo Ant',ColWidths[colunas],false);
    INC(colunas, 1);

    ColWidths[colunas] := 15 * ponto.x;
    Cells[colunas, linhas] := '      Entradas';
    // completestring(Canvas,'Entrada',ColWidths[colunas],false);
    INC(colunas, 1);

    ColWidths[colunas] := 15 * ponto.x;
    Cells[colunas, linhas] := '        Saidas';
    // completestring(Canvas,'  Saida',ColWidths[colunas],false);
    INC(colunas, 1);

    ColWidths[colunas] := 15 * ponto.x;
    Cells[colunas, linhas] := '         Saldo';
    // completestring(Canvas,'  Saldo',ColWidths[colunas],false);
    INC(colunas, 1);

    linhas := FixedRows;
    while not TabProv.Eof do
    begin
      tsdo := TabProv.Fieldbyname('SDOANT').asFloat +
        TabProv.Fieldbyname('ENTRADA').asFloat - TabProv.Fieldbyname
        ('SAIDA').asFloat;
      if tsdo = 0 then
      begin
        TabProv.Next;
        continue;
      end;
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;
      Cells[1, linhas] := TabProv.Fieldbyname('COD').asString;
      Cells[2, linhas] := TabProv.Fieldbyname('DESCR').asString;
      Cells[3, linhas] := CompleteString(Canvas,
        floattostrf(TabProv.Fieldbyname('SDOANT').asFloat, ffnumber, 15, 2),
        ColWidths[3], false);
      Cells[4, linhas] := CompleteString(Canvas,
        floattostrf(TabProv.Fieldbyname('ENTRADA').asFloat, ffnumber, 15, 2),
        ColWidths[3], false);
      Cells[5, linhas] := CompleteString(Canvas,
        floattostrf(TabProv.Fieldbyname('SAIDA').asFloat, ffnumber, 15, 2),
        ColWidths[3], false);
      tsdo := TabProv.Fieldbyname('SDOANT').asFloat +
        TabProv.Fieldbyname('ENTRADA').asFloat - TabProv.Fieldbyname
        ('SAIDA').asFloat;
      Cells[6, linhas] := CompleteString(Canvas, floattostrf(tsdo, ffnumber, 15,
        2), ColWidths[3], false);
      TabProv.Next;

      INC(linhas, 1);
    end;
    Width := 20;
    for i := 0 to (ColCount - 1) do
    begin
      Width := Width + ColWidths[i] + 1;

    end;

    enabled := true;
    visible := true;
    // sbTotais.Visible := true;

  end;
  { qrItensEntrada.Active := false;
    qrItensSaida.Active := false;
    qrSdoEnt.Active := false;
    qrSdoSai.Active := false;
  }
  // TabProv.Active := false;

  // Guia.Free;
  Screen.Cursor := velhoCursor;

end;

procedure TFrmRelDeposito_old.PageControl1Change(Sender: TObject);
var
  i: integer;
begin

  with Sender as TPageControl do
    if ActivePage.Name = 'TabSheet2' then
    begin
      ApronteDetalhe(sgCompara.Row);
    end;

end;

procedure TFrmRelDeposito_old.ApronteDetalhe(linhaGeral: integer);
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

  if linhaGeral = -1 then
    linhaGeral := sgCompara.Row;

  if linhaGeral = -1 then
    exit;

  tcod := sgCompara.Cells[1, linhaGeral];
  { try
    //tsdoanterior :=  strtofloat(sgCompara.Cells[3,LinhaGeral]);
    except
    tsdoanterior := 0;
    end;
  }
  ojson := GenericoPesquisaCampo
    ('SELECT COD , DATA_CAD FROM CADEST WHERE COD =''' + tcod + '''',
    dmadofinan.PATH_ESCRITOR);
  if (ojson.Size = 0) then
    exit;
  tdata_ini := strtodate(ojson.Get(1).value);
  // fieldbyName('DATA_CAD').asDateTime;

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

    QrMovEst := DevolveQuery('SELECT * FROM MOVEST WHERE COD = ''' + tcod +
      ' ORDER BY DATA,TIPO ', dmadofinan.PATH_ESCRITOR, '', QrMovEst);
    QrMovEst.Filtered := false;

     deposito := '';
    if cbDeposito.ItemIndex > -1 then
    begin
      deposito := NovoObj(cbDeposito.Items.Objects[cbDeposito.ItemIndex]).cod;
    end;
    if (deposito <> '') then
    begin
      QrMovEst.Filter := '(DEPOSITO = ''' + deposito + ''') AND ' +
      ' ( DATA <#' + Formatdatetime('dd/mm/yyyy',
      dtData1.Date) + '#)  ';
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
//    linhas := linhas + 1;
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
    for ind_dep := 0 to ListaDep.Count-1 do
    begin
      oDeposito := TDeposito(ListaDep.Objects[ind_dep]);
      Cells[oDeposito.Coluna, linhas] :=
            CompleteString(Canvas, floattostrf(odeposito.Total,
            ffnumber, 12, 2), ColWidths[oDeposito.Coluna], false);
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

procedure TFrmRelDeposito_old.sbTesteClick(Sender: TObject);
var
  i, j, z, g, y: integer;
  tlinha, tcampo: string;
  posicao, incremento, tamanholabel, posicao_inicial, tamanho: integer;
begin
end;

procedure TFrmRelDeposito_old.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;
  guarde: NovoObj;
begin
  QrItensEntrada := TAdoDataSet.Create(self);
  QrItensSaida := TAdoDataSet.Create(self);
  QrSdoEnt := TAdoDataSet.Create(self);
  QrSdoSai := TAdoDataSet.Create(self);
  QrMovEst := TAdoDataSet.Create(self);


  // QrMovest := DevolveQuery('SELECT * FROM MOVEST  ORDER BY DATA,TIPO ',
  // dmadofinan.PATH_ESCRITOR,'',QrMovest);

{$IFNDEF QR}
  Application.CreateForm(TFrmQr1, FrmQr1);
{$ENDIF}
  TabProv := nil;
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
      guarde.cod := Fieldbyname('COD').asString;
      CbItens.Items.AddObject(Fieldbyname('DESCR').asString, guarde);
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
      guarde.cod := Fieldbyname('COD').asString;
      cbDeposito.Items.AddObject(Fieldbyname('NOME_DEP').asString, guarde);
      Next;
    end;
    First;
  end;
  if cbDeposito.Items.Count > 0 then
    cbDeposito.ItemIndex := -1;

end;

procedure TFrmRelDeposito_old.FormDestroy(Sender: TObject);
begin
  // ListPer.Free;
  if TabProv <> nil then
    with TabProv do
    begin
      Destroy;
    end;

  QrItensEntrada.Destroy;
  QrItensSaida.Destroy;
  QrSdoEnt.Destroy;
  QrSdoSai.Destroy;
  QrMovEst.Destroy;
{$IFNDEF QR}
  FrmQr1.Destroy;
{$ENDIF}
end;

{
  procedure TFrmRelDeposito.rbAlfaClick(Sender: TObject);
  begin
  if (tabprov <> nil) then
  begin
  if (sender as TRadioButton).Checked then
  tabprov.Sort := 'COD';
  end;

  end;

  procedure TFrmRelDeposito.RBCodigoClick(Sender: TObject);
  begin
  if (tabprov <> nil) then
  begin
  if (sender as TRadioButton).Checked then
  tabprov.Sort := 'DESC';

  end;
  end;
}
procedure TFrmRelDeposito_old.sbImpDetalheClick(Sender: TObject);
var
  i, j, z, g, y: integer;
  tlinha, tcampo: string;
  posicao, incremento, tamanholabel, posicao_inicial, tamanho: integer;
  ObjInfo: TImpInfo;
begin
  ObjInfo := TImpInfo.Create;

  ObjInfo.sgMestre := sgCompara;
  ObjInfo.sgDetalhe := SGMeses;
  ObjInfo.SBCabecalho := sbCabMeses;
  ObjInfo.sbTotais := sbTotMeses;
  if Prepare_MestreDetalhe_String(ObjInfo) = false then
  begin
    ObjInfo.Free;
    exit;
  end;
  ObjInfo.Free;

end;

function Prepare_MestreDetalhe_String(ObjInfo: TImpInfo): boolean;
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

    ChildBand1.enabled := false;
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

procedure TFrmRelDeposito_old.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TFrmRelDeposito_old.btnAtualClick(Sender: TObject);
var
  oAtualEstoque: TAtualizaEstoque;

  oatual: TAtualizaEstoqueServer;
  velhoCursor: TCursor;
  oestoqueatual: TAtualizaEstoqueServer;
begin
  // local
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  //exit;
  {
    // para testar localmente....
    oatual := TAtualizaEstoqueServer.Create(self);
    oatual.AtualizeTodosSim(dtData1.DateTime,dtData2.DateTime,dmadofinan.UD_SERVER+'\'+dmadofinan.PATH_BASICO);
    Screen.Cursor :=  velhocursor;
    exit; }

  // Recompilar no servidor
  // remoto

  oestoqueatual := TAtualizaEstoqueServer.Create(self);
  try
    oestoqueatual.Jato_AtualizeTodosSim(dtData1.DateTime, dtData2.DateTime,
      dmadofinan.UD_MAPCLIENTE); //
  except

  end;
  exit;

  oAtualEstoque := TAtualizaEstoque.Create(self);
  oAtualEstoque.AtualizeTodos(dtData1.DateTime, dtData2.DateTime);
  oAtualEstoque.Destroy;
  Screen.Cursor := velhoCursor;
end;

end.
