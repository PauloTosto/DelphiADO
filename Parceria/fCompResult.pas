unit fCompResult;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  ComCtrls, Grids, StdCtrls, Spin, Buttons, ExtCtrls, Db, // DBTables, funcoes,
  //QuickRpt, QrCtrls,
  Printers, dateutils,
  funcoes_obj, funcoes_check, funcoes_aprop, DBGrids, Data.Win.ADODB,
  funcoes_server, funcoes_conversao, funcoes_parceria, funcoes_linq;

type
  TF_CompResult = class(TForm)
    Panel1: TPanel;
    sbBotaoOk: TSpeedButton;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    CbProduto: TComboBox;
    cbUnidade: TComboBox;
    QrAreas: TADODataSet;
    Label5: TLabel;
    cbSetores: TComboBox;
    Label6: TLabel;
    cbCentro: TComboBox;
    dsGlebas: TDataSource;
    sbImpDetalhe: TSpeedButton;
    QrPLantio: TADODataSet;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    ScrollBox1: TScrollBox;
    RELGLEBA: TADODataSet;
    QrRealizado: TADODataSet;
    DBGCompara: TDBGrid;
    DataSource1: TDataSource;
    DataSource2: TDataSource;
    QrRealTotal: TADODataSet;
    TabSheet3: TTabSheet;
    ScrollBox2: TScrollBox;
    DBGSetores: TDBGrid;
    QrRealSetor: TADODataSet;
    DataSource3: TDataSource;
    Label7: TLabel;
    DBGTotal: TDBGrid;
    Label4: TLabel;
    QrProcesso: TADODataSet;
    RELSETOR: TADODataSet;
    procedure FormActivate(Sender: TObject);
    procedure sbBotaoOkClick(Sender: TObject);
    procedure cbSetoresEnter(Sender: TObject);
    procedure cbCentroEnter(Sender: TObject);
    procedure cbUnidadeChange(Sender: TObject);

    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure seAnosChange(Sender: TObject);
    procedure CbProdutoChange(Sender: TObject);
    procedure GroupBox1Click(Sender: TObject);
    procedure QrRealTotalCalcFields(DataSet: TDataSet);
    procedure QrRealizadoCalcFields(DataSet: TDataSet);
    procedure sbImpDetalheClick(Sender: TObject);

    private
      { Private declarations }
      PrimeiraData1, PrimeiraData2: Tdate;
      function CrieTabProvisoria: boolean;
      Function CrieTabSetorProv: boolean;
    public
      ListPer: TStrings;
      LinhasImp: Integer;
      oRelGerencial: TGerencialRelat;

      { Public declarations }

  end;

  TImpInfo = class(TObject)
    sgMestre: TStringGrid;
    sgDetalhe: TStringGrid;
    SBCabecalho: TStatusBar;
    sbTotais: TStatusBar;
    Col_fixas: Integer;
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

  TPeriodos = class(TObject)
    data1: TDateTime;
    data2: TDateTime;
    total: double;
    totGleba: double;
  end;

  TMeses = class(TObject)
    ano, mes: word;
    valormes: double;
    Percmes: double;
  end;

  TObjGleba = class(TObject)
    // tcod : string;
    Quant_FR: double;
    Quant_PA: double;
    Quant_RI: double;
    setor: string;
    gleba: string;
    bloco: string;
  end;

  TValores = record
    valor, QUANT: double;
    dolar, cacau: double;
    ratvalor, ratQUANT: double;
    ratdolar, ratcacau: double;
  end;

  TobjCusto = class
    valor: array of TValores;
  end;






  // function ExameTransf(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;

  // function Prepare_MestreDetalhe_String(ObjInfo : TImpInfo): boolean;

var
  F_CompResult: TF_CompResult;
  Col_fixas: Integer = 0;

implementation

uses fQRComparaQuadras, fQRQuadras, fteste,
  fqr1, fMenu, u_dmadofinan;//, SelPar; // RaveMain;
{$R *.DFM}

procedure TF_CompResult.FormActivate(Sender: TObject);
var
  guarde: NovoObj;
  ano, mes, Dia: word;
begin
  CbProduto.Items.Clear;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatProd do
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
  DecodeDate(Date, ano, mes, Dia);

  // inicio safra
  if mes < 4 then
    DEC(ano, 1);
  mes := 4;
  Dia := 1;
  dtData1.DateTime := EncodeDate(ano, mes, Dia);
  dtData2.DateTime := Date;

end;

procedure TF_CompResult.sbBotaoOkClick(Sender: TObject);
var
  tdir, tprod, tsetor, tqua, tgleba: string;
  i, ind1, colunas, linhas, j: Integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  contador, contsetor: Integer;
  data1, data2, inicio, fim: TDateTime;
  ano, mes, Dia: word;
  objperiodo: TPeriodos;
  // Guia : TStringList;
  tarea, totarea, tplantas, totplantas, tquant: double;
  tabelaRelatorio, ttipo, tprodmodelo: string;
  QrOSaldo, QrORedito, QrOProdutiv: TADODataSet;
  str: string;
  // oQuery, QrMov: TADODataSet;

  oLinq: TLinq;
begin
  // pegue o sdo disponivel nas firmas pela ultima atualizacao
  // e
  PageControl1.Visible := true;
  DBGCompara.Visible := false;
  DBGTotal.Visible := false;
  DBGSetores.Visible := false;
  RELGLEBA.DisableControls;
  QrRealizado.DisableControls;
  QrRealTotal.DisableControls;
  QrRealSetor.DisableControls;

  ListPer.Clear;

  // Guia    := TStringList.Create;
  { ind1 := seAnos.Value;
    if ind1 = 0 then exit;
    DEC(ind1,1); }
  ind1 := 1;

  while ind1 > 0 do
    begin
      objperiodo := TPeriodos.Create;
      DecodeDate(dtData1.DateTime, ano, mes, Dia);
      ano := ano - ind1;
      objperiodo.data1 := EncodeDate(ano, mes, Dia);
      DecodeDate(dtData2.DateTime, ano, mes, Dia);
      ano := ano - ind1;
      objperiodo.data2 := EncodeDate(ano, mes, Dia);
      objperiodo.total := 0.00;
      objperiodo.totGleba := 0.00;
      ListPer.AddObject(formatDateTime('yyyy', objperiodo.data1), objperiodo);
      DEC(ind1, 1);
    end;
  objperiodo := TPeriodos.Create;
  objperiodo.data1 := dtData1.DateTime;
  objperiodo.data2 := dtData2.DateTime;
  objperiodo.total := 0.00;
  objperiodo.totGleba := 0.00;

  ListPer.AddObject(formatDateTime('yyyy', objperiodo.data1), objperiodo);

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  tsetor := '';
  { if (cbSetores.ItemIndex > - 1)  then
    tsetor := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]).cod; }
  tprod := '';
  if (CbProduto.ItemIndex > -1) then
    tprod := NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod
  else
    begin
      ShowMessage('Produto Não Selecionao');
      Screen.Cursor := velhoCursor;
      exit;
    end;

  if ((PrimeiraData1 < dtData1.Date) or (PrimeiraData2 > dtData2.Date)) or
    (PrimeiraData1 = 0) then
    begin
      try
        //
        oRelGerencial.Data1Fin := dtData1.Date;
        oRelGerencial.Data2Fin := dtData2.Date;
        oRelGerencial.NaoPegPrev := true;
        //velhoCursor := Screen.Cursor;
        Screen.Cursor := crHourGlass;

        oRelGerencial.AbrePrevRealRelatorio;

        Screen.Cursor := velhoCursor;
        // oRelGerencial.AbreGerencialRelatorio;
      except
        ShowMessage('Erro Pesquisa');
        exit;
      end;
    end;

  tabelaRelatorio := 'PREVREAL'; // dbescritor

  // tabelas de totalizaçao  // agregados
  { QrProcesso.Recordset := nil;
    QrProcesso.Fields.Clear;
    with QrProcesso.FieldDefs do
    begin
    Clear;
    Add('NUM_MOD', ftString, 3, false);
    Add('PROD', ftString, 3, false); // coorresponde à CULT no modelo.dbf
    Add('ICODSER', ftiNTEGER, 0, false); // insumo, m.o.

    Add('TOT', ftFloat, 0, false);
    Add('TOTARR', ftFloat, 0, false);

    Add('TOTPARC', ftFloat, 0, false);

    end;
    QrProcesso.CreateDataSet;
  }
  QrOSaldo := TADODataSet.Create(self);
  QrOSaldo.Recordset := nil;
  QrOSaldo.Fields.Clear;
  with QrOSaldo.FieldDefs do
    begin
      Clear;
      { Add('SETOR', ftString, 2, false);
        Add('CENTRO', ftString, 4, false); // coorresponde à CULT no modelo.dbf

        Add('TOTEMP', ftFloat, 0, false); // insumo, m.o.

        Add('TOT', ftFloat, 0, false);
        Add('TOTAREA', ftFloat, 0, false); }

      Add('TOT', ftFloat, 0, false);
      Add('PRODUTIV', ftFloat, 0, false);

    end;

  // QrOSaldo.CreateDataSet;
  {
    with QrAreas do
    begin
    Close;
    params.Clear;
    Params.CreateParam(ftString,'PQUA',ptunKnown);
    with SQL do
    begin
    Clear;
    Add('SELECT QUA,HA,AIR,CENT FROM AREAS');
    Add(' where (QUA = :PQUA)');
    end;
    prepare;
    end;

    with QrPLantio do
    begin
    Close;
    params.Clear;
    Params.CreateParam(ftString,'PQUA',ptunKnown);
    Params.CreateParam(ftString,'PCULTURA',ptunKnown);
    with SQL do
    begin
    Clear;
    Add('SELECT QUA,CULTURA,QUANT,TIPOMOV FROM PLANTIO');
    Add(' where (QUA = :PQUA) and (CULTURA = :PCULTURA)');
    end;
    prepare;
    end;


  }

  objperiodo := TPeriodos(ListPer.Objects[0]);

  if not CrieTabProvisoria then
    begin
      ShowMessage('Problemas na criação da tab provisória');
      exit;
    end;
  if not CrieTabSetorProv then
    begin
      ShowMessage('Problemas na criação da tab provisória');
      exit;
    end;

  oLinq := TLinq.Create;
  oLinq.Destino := QrOSaldo;
  oLinq.oRigem := oRelGerencial.TableProv;
  oLinq.Condicao := '(PROD = ''' + tprod + ''') AND ' + ' (ICODSER = 8) AND ' +
    ' ANOMES >= ''' + formatDateTime('yyyymm', TPeriodos(ListPer.Objects[0])
    .data1) + ''' AND ' + ' ANOMES <= ''' + formatDateTime('yyyymm',
    TPeriodos(ListPer.Objects[ListPer.Count - 1]).data2) + ''' ';
  oLinq.CamposGroup.Add('SETOR');
  oLinq.CamposGroup.Add('CENTRO');

  oLinq.Agregados.Add('SUM(VLRR_AC) as TOTEMP');
  oLinq.Agregados.Add('SUM(QUANTR_AC) as TOTPARC');
  oLinq.Agregados.Add('SUM(AREA) as TOTAREA');
  oLinq.Groupby();
  oLinq.Free;

  with QrOSaldo do
    begin
      QrOSaldo.First;
      while not Eof do
        begin
          QrOSaldo.Edit;
          QrOSaldo.FieldbyName('TOT').AsFloat := QrOSaldo.FieldbyName('TOTPARC')
            .AsFloat + QrOSaldo.FieldbyName('TOTEMP').AsFloat;
          if (QrOSaldo.FieldbyName('TOTAREA').AsFloat > 0) then
            QrOSaldo.FieldbyName('PRODUTIV').AsFloat :=
              QrOSaldo.FieldbyName('TOT').AsFloat / QrOSaldo.FieldbyName
              ('TOTAREA').AsFloat;
          QrOSaldo.Post;
          QrOSaldo.Next;

        end;
    end;

  { oRelGerencial.TableProv.Filter := '(PROD = ''' + tprod + ''') AND ' +
    ' (ICODSER = 8) AND ' + ' ANOMES >= ''' + formatDateTime('yyyymm',
    TPeriodos(ListPer.Objects[0]).data1) + ''' AND ' + ' ANOMES <= ''' +
    formatDateTime('yyyymm', TPeriodos(ListPer.Objects[ListPer.Count - 1])
    .data2) + ''' ';
    oRelGerencial.TableProv.Sort := 'SETOR,CENTRO';
    oRelGerencial.TableProv.Filtered := true;
    with oRelGerencial.TableProv do
    while not eof do
    begin
    QrOSaldo.Insert;
    QrOSaldo.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
    QrOSaldo.FieldbyName('CENTRO').asString :=
    FieldbyName('CENTRO').asString;
    while not eof and
    (QrOSaldo.FieldbyName('SETOR').asString = FieldbyName('SETOR')
    .asString) and (QrOSaldo.FieldbyName('CENTRO').asString = FieldbyName
    ('CENTRO').asString) do
    begin
    QrOSaldo.FieldbyName('TOTEMP').AsFloat :=
    QrOSaldo.FieldbyName('TOTEMP').AsFloat +
    FieldbyName('vlrr_ac').AsFloat;
    QrOSaldo.FieldbyName('TOTPARC').AsFloat :=
    QrOSaldo.FieldbyName('TOTPARC').AsFloat +
    FieldbyName('quantr_ac').AsFloat;
    QrOSaldo.FieldbyName('TOTAREA').AsFloat :=
    QrOSaldo.FieldbyName('TOTAREA').AsFloat +
    FieldbyName('AREA').AsFloat;
    Next;
    end;
    QrOSaldo.FieldbyName('TOT').AsFloat := QrOSaldo.FieldbyName('TOTPARC')
    .AsFloat + QrOSaldo.FieldbyName('TOTEMP').AsFloat;
    if (QrOSaldo.FieldbyName('TOTAREA').AsFloat > 0) then
    QrOSaldo.FieldbyName('PRODUTIV').AsFloat := QrOSaldo.FieldbyName('TOT')
    .AsFloat / QrOSaldo.FieldbyName('TOTAREA').AsFloat;
    QrOSaldo.Post;
    end;

    oRelGerencial.TableProv.Filtered := false;
  }

  QrOSaldo.First;
  while not QrOSaldo.eof do
    begin

      with RELGLEBA do // tableprov
        begin
          append;
          FieldbyName('SETOR').asString :=
            QrOSaldo.FieldbyName('SETOR').asString;
          FieldbyName('CENTRO').asString :=
            QrOSaldo.FieldbyName('CENTRO').asString;
          FieldbyName('PROD_TOT').AsFloat :=
            QrOSaldo.FieldbyName('TOT').AsFloat;
          FieldbyName('PRODUTIV').AsFloat :=
            QrOSaldo.FieldbyName('PRODUTIV').AsFloat;
          FieldbyName('AREA').AsFloat :=
            QrOSaldo.FieldbyName('TOTAREA').AsFloat;
          FieldbyName('PARC_MOB').AsFloat :=
            QrOSaldo.FieldbyName('TOTPARC').AsFloat;

        end;
      QrProcesso.RecordSet := nil;
      QrProcesso.FieldDefs.Clear;
      QrProcesso.Fields.Clear;
      oLinq := TLinq.Create;
      oLinq.Destino := QrProcesso;
      oLinq.oRigem := oRelGerencial.TableProv;
      oLinq.Condicao := ' (CENTRO = ''' + QrOSaldo.FieldbyName('CENTRO')
        .asString + ''') AND ' + ' (ICODSER <> 8) AND ' + ' (ANOMES >= ''' +
        formatDateTime('yyyymm', TPeriodos(ListPer.Objects[0]).data1) +
        ''') AND ' + ' (ANOMES <= ''' + formatDateTime('yyyymm',
        TPeriodos(ListPer.Objects[ListPer.Count - 1]).data2) + ''')';

      oLinq.CamposGroup.Add('ICODSER');
      oLinq.CamposGroup.Add('NUM_MOD');
      oLinq.CamposGroup.Add('PROD');

      oLinq.Agregados.Add('SUM(VLR_CAC_AC) as TOTARR');
      oLinq.Agregados.Add('SUM(QUANTR_AC) as TOTPARC');
      oLinq.Agregados.Add('SUM(VLRR_AC) as TOT');
      oLinq.Groupby();
      oLinq.Free;

      //
      { oRelGerencial.TableProv.Filter := ' (CENTRO = ''' +
        QrOSaldo.FieldbyName('CENTRO').asString + ''') AND ' +
        ' (ICODSER <> 8) AND ' + ' (ANOMES >= ''' + formatDateTime('yyyymm',
        TPeriodos(ListPer.Objects[0]).data1) + ''') AND ' + ' (ANOMES <= ''' +
        formatDateTime('yyyymm', TPeriodos(ListPer.Objects[ListPer.Count - 1])
        .data2) + ''')';
        oRelGerencial.TableProv.Sort := 'ICODSER,NUM_MOD,PROD';
        oRelGerencial.TableProv.Filtered := true;
        with oRelGerencial.TableProv do
        while not eof do
        begin
        QrProcesso.Insert;
        QrProcesso.FieldbyName('ICODSER').asInteger :=
        FieldbyName('ICODSER').asInteger;
        QrProcesso.FieldbyName('NUM_MOD').asString :=
        FieldbyName('NUM_MOD').asString;
        QrProcesso.FieldbyName('PROD').asString :=
        FieldbyName('PROD').asString;
        while not eof and
        (QrProcesso.FieldbyName('ICODSER').asInteger = FieldbyName
        ('ICODSER').asInteger) and
        (QrProcesso.FieldbyName('NUM_MOD').asString = FieldbyName
        ('NUM_MOD').asString) and
        (QrProcesso.FieldbyName('PROD').asString = FieldbyName('PROD')
        .asString) do
        begin
        QrProcesso.FieldbyName('TOTARR').AsFloat :=
        QrProcesso.FieldbyName('TOTARR').AsFloat +
        FieldbyName('vlr_cac_ac').AsFloat;
        QrProcesso.FieldbyName('TOTPARC').AsFloat :=
        QrProcesso.FieldbyName('TOTPARC').AsFloat +
        FieldbyName('quantr_ac').AsFloat;
        QrProcesso.FieldbyName('TOT').AsFloat :=
        QrProcesso.FieldbyName('TOT').AsFloat +
        FieldbyName('VLRR_AC').AsFloat;
        Next;
        end;
        QrProcesso.Post;
        end;

        oRelGerencial.TableProv.Filtered := false; }

      with QrProcesso do
        begin
          First;
          while not eof do
            begin
              ttipo := ModeloNatureza(FieldbyName('NUM_MOD').asString);

              tprodmodelo := ModeloProduto(FieldbyName('NUM_MOD').asString);
              if (tprodmodelo <> '') and (tprodmodelo <> tprod) then
                begin
                  Next;
                  continue;
                end;
              if (ttipo <> '') and (copy(ttipo, 1, 1) = 'I') then
                begin
                  RELGLEBA.FieldbyName('INVEST').AsFloat :=
                    RELGLEBA.FieldbyName('INVEST').AsFloat +
                    FieldbyName('TOTARR').AsFloat;
                end
              else
                begin
                  if (FieldbyName('ICODSER').asInteger = 1) then
                    RELGLEBA.FieldbyName('CUSTOMOB').AsFloat :=
                      (RELGLEBA.FieldbyName('CUSTOMOB').AsFloat +
                      FieldbyName('TOTARR').AsFloat)
                  else if ((FieldbyName('ICODSER').asInteger > 1) and
                    (FieldbyName('ICODSER').asInteger < 4)) then
                    RELGLEBA.FieldbyName('CUSTOINS').AsFloat :=
                      (RELGLEBA.FieldbyName('CUSTOINS').AsFloat +
                      FieldbyName('TOTARR').AsFloat)
                  else if ((FieldbyName('ICODSER').asInteger > 3) and
                    (FieldbyName('ICODSER').asInteger < 6)) // terceiros
                  then
                    RELGLEBA.FieldbyName('CUSTOOUT').AsFloat :=
                      (RELGLEBA.FieldbyName('CUSTOOUT').AsFloat +
                      FieldbyName('TOTARR').AsFloat)
                  else if (FieldbyName('ICODSER').asInteger = 11) // rateios
                  then
                    RELGLEBA.FieldbyName('CUSTOOUT').AsFloat :=
                      (RELGLEBA.FieldbyName('CUSTOOUT').AsFloat +
                      FieldbyName('TOTARR').AsFloat);

                end;
              Next;
            end;
        end;
      with RELGLEBA do
        begin
          FieldbyName('SALDO').AsFloat := FieldbyName('PROD_TOT').AsFloat -
            (FieldbyName('PARC_MOB').AsFloat + FieldbyName('CUSTOMOB').AsFloat +
            FieldbyName('CUSTOINS').AsFloat + FieldbyName('CUSTOOUT').AsFloat);
          FieldbyName('REDITO').AsFloat := FieldbyName('SALDO').AsFloat -
            FieldbyName('INVEST').AsFloat;

          if FieldbyName('area').AsFloat <> 0 then
            begin
              FieldbyName('SALDOTIV').AsFloat :=
                ptRound(FieldbyName('SALDO').AsFloat / FieldbyName('area')
                .AsFloat, 5);
              FieldbyName('REDITIV').AsFloat :=
                ptRound(FieldbyName('REDITO').AsFloat / FieldbyName('area')
                .AsFloat, 5);
            end;
          Post;
        end;
      QrOSaldo.Next;
    end;

  QrOSaldo.Destroy;
  QrOSaldo := TADODataSet.Create(self);
  with QrOSaldo.FieldDefs do
    begin

      Add('PRODUTIV', ftFloat, 0, false);

    end;

  oLinq := TLinq.Create;
  oLinq.Destino := QrOSaldo;
  oLinq.oRigem := RELGLEBA;
  oLinq.Condicao := '';
  oLinq.CamposGroup.Add('SETOR');

  oLinq.Agregados.Add('sum(Prod_TOT) as tprod_tot');
  oLinq.Agregados.Add('sum(PARC_MOB) as TPARC_MOB');
  oLinq.Agregados.Add('SUM(CUSTOMOB) as TCUSTOMOB');

  oLinq.Agregados.Add('SUM(CUSTOINS) as TCUSTOINS');
  oLinq.Agregados.Add('SUM(CUSTOOUT) as TCUSTOOUT');
  oLinq.Agregados.Add('SUM(INVEST) as TINVEST');
  oLinq.Agregados.Add('SUM(AREA) as TAREA');
  oLinq.Agregados.Add('SUM(PLANTAS) as TPLANTAS');

  // oLinq.Agregados.Add('(SUM(PROD_TOT) / SUM(AREA)) as PRODUTIV');

  oLinq.Groupby();
  oLinq.Free;
  //
  with QrOSaldo do
    begin
      QrOSaldo.First;
      while not eof  do
        begin
          QrOSaldo.Edit;
          if (QrOSaldo.FieldbyName('TAREA').AsFloat > 0) then
            QrOSaldo.FieldbyName('PRODUTIV').AsFloat :=
              QrOSaldo.FieldbyName('TPROD_TOT').AsFloat /
              QrOSaldo.FieldbyName('TAREA').AsFloat;
          QrOSaldo.Post;
          QrOSaldo.Next;

        end;
    end;



  //
  //
  // cria nova estrutura para o qrosaldo
  {

    add('SELECT SETOR, sum(Prod_TOT) tprod_tot,sum(PARC_MOB) TPARC_MOB,');
    Add(' SUM(CUSTOMOB) TCUSTOMOB, SUM(CUSTOINS) TCUSTOINS,SUM(CUSTOOUT) TCUSTOOUT,');
    Add('SUM(INVEST) TINVEST, SUM(AREA) TAREA, SUM(PLANTAS) as TPLANTAS,
    (SUM(PROD_TOT) / SUM(AREA)) as PRODUTIV ');
    Add(' FROM "RELGLEB.DBF" RelGLEBA ');
    Add('group by setor order by PRODUTIV desc');

    QrOSaldo.Recordset := nil;
    QrOSaldo.Fields.Clear;
    with QrOSaldo.FieldDefs do
    begin
    Clear;

    Add('SETOR', ftString, 3, false);

    Add('PRODUTIV', ftFloat, 0, false);

    Add('TPROD_TOT', ftFloat, 0, false);
    // produção pelo outro sistema (chegar).
    Add('TPARC_MOB', ftFloat, 0, false);
    Add('TCUSTOMOB', ftFloat, 0, false);
    Add('TCUSTOINS', ftFloat, 0, false);
    Add('TCUSTOOUT', ftFloat, 0, false);
    Add('TINVEST', ftFloat, 0, false);
    Add('TAREA', ftFloat, 0, false);
    Add('TPLANTAS', ftFloat, 0, false);

    end;
    QrOSaldo.CreateDataSet;






    RELGLEBA.Sort := 'SETOR';
    RELGLEBA.First;

    with RELGLEBA do
    begin
    while not eof do
    begin
    QrOSaldo.Insert;
    QrOSaldo.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
    while not eof and
    (QrOSaldo.FieldbyName('SETOR').asString = FieldbyName('SETOR')
    .asString)  do
    begin
    QrOSaldo.FieldbyName('TPROD_TOT').AsFloat :=
    QrOSaldo.FieldbyName('TPROD_TOT').AsFloat +
    FieldbyName('PROD_TOT').AsFloat;
    QrOSaldo.FieldbyName('TPARC_MOB').AsFloat :=
    QrOSaldo.FieldbyName('TPARC_MOB').AsFloat +
    FieldbyName('PARC_MOB').AsFloat;
    QrOSaldo.FieldbyName('TCUSTOMOB').AsFloat :=
    QrOSaldo.FieldbyName('TCUSTOMOB').AsFloat +
    FieldbyName('CUSTOMOB').AsFloat;
    QrOSaldo.FieldbyName('TCUSTOINS').AsFloat :=
    QrOSaldo.FieldbyName('TCUSTOINS').AsFloat +
    FieldbyName('CUSTOINS').AsFloat;
    QrOSaldo.FieldbyName('TCUSTOOUT').AsFloat :=
    QrOSaldo.FieldbyName('TCUSTOOUT').AsFloat +
    FieldbyName('CUSTOOUT').AsFloat;
    QrOSaldo.FieldbyName('TINVEST').AsFloat :=
    QrOSaldo.FieldbyName('TINVEST').AsFloat +
    FieldbyName('INVEST').AsFloat;
    QrOSaldo.FieldbyName('TAREA').AsFloat :=
    QrOSaldo.FieldbyName('TAREA').AsFloat +
    FieldbyName('AREA').AsFloat;
    QrOSaldo.FieldbyName('TPLANTAS').AsFloat :=
    QrOSaldo.FieldbyName('TPLANTAS').AsFloat +
    FieldbyName('PLANTAS').AsFloat;

    Next;
    end;
    QrOSaldo.FieldbyName('PRODUTIV').AsFloat := QrOSaldo.FieldbyName('TPROD_TOT')
    .AsFloat / QrOSaldo.FieldbyName('TAREA').AsFloat;
    QrOSaldo.Post;
    end;
    Filtered := false;
    end;

  }

  QrOSaldo.Sort := 'PRODUTIV DESC';

  QrOSaldo.First;
  contador := 0;
  while not QrOSaldo.eof do
    begin
      with RELSETOR do
        begin
          append;
          FieldbyName('SETOR').asString :=
            QrOSaldo.FieldbyName('SETOR').asString;
          FieldbyName('PROD_TOT').AsFloat :=
            QrOSaldo.FieldbyName('TPROD_TOT').AsFloat;
          FieldbyName('PRODUTIV').AsFloat :=
            QrOSaldo.FieldbyName('PRODUTIV').AsFloat;
          FieldbyName('AREA').AsFloat := QrOSaldo.FieldbyName('TAREA').AsFloat;
          FieldbyName('PARC_MOB').AsFloat :=
            QrOSaldo.FieldbyName('TPARC_MOB').AsFloat;
          FieldbyName('CUSTOMOB').AsFloat :=
            QrOSaldo.FieldbyName('TCUSTOMOB').AsFloat;
          FieldbyName('CUSTOINS').AsFloat :=
            QrOSaldo.FieldbyName('TCUSTOINS').AsFloat;
          FieldbyName('CUSTOOUT').AsFloat :=
            QrOSaldo.FieldbyName('TCUSTOOUT').AsFloat;
          FieldbyName('INVEST').AsFloat :=
            QrOSaldo.FieldbyName('TINVEST').AsFloat;
          FieldbyName('AREA').AsFloat := QrOSaldo.FieldbyName('TAREA').AsFloat;
          FieldbyName('PLANTAS').AsFloat :=
            QrOSaldo.FieldbyName('TPLANTAS').AsFloat;
          FieldbyName('PRODUTIV').AsFloat :=
            QrOSaldo.FieldbyName('PRODUTIV').AsFloat;
          FieldbyName('SALDO').AsFloat := FieldbyName('PROD_TOT').AsFloat -
            (FieldbyName('PARC_MOB').AsFloat + FieldbyName('CUSTOMOB').AsFloat +
            FieldbyName('CUSTOINS').AsFloat + FieldbyName('CUSTOOUT').AsFloat);
          FieldbyName('REDITO').AsFloat := FieldbyName('SALDO').AsFloat -
            FieldbyName('INVEST').AsFloat;
          if FieldbyName('area').AsFloat <> 0 then
            begin
              FieldbyName('SALDOTIV').AsFloat :=
                ptRound(FieldbyName('SALDO').AsFloat / FieldbyName('area')
                .AsFloat, 5);
              FieldbyName('REDITIV').AsFloat :=
                ptRound(FieldbyName('REDITO').AsFloat / FieldbyName('area')
                .AsFloat, 5);
            end;

          inc(contador, 1);
          FieldbyName('O_PRODUT').asInteger := contador;
          Post;
        end;
      QrOSaldo.Next;
    end;

  // cria nova estrutura para o qrosaldo
  QrOSaldo.Recordset := nil;
  QrOSaldo.Fields.Clear;
  with QrOSaldo.FieldDefs do
    begin
      Clear;

      Add('SETOR', ftString, 3, false);

      Add('SDO', ftFloat, 0, false);

    end;
  QrOSaldo.CreateDataSet;

  RELSETOR.Sort := 'SETOR';
  RELSETOR.First;

  with RELSETOR do
    while not eof do
      begin
        QrOSaldo.Insert;
        QrOSaldo.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
        while not eof and
          (QrOSaldo.FieldbyName('SETOR').asString = FieldbyName('SETOR')
          .asString) do
          begin
            QrOSaldo.FieldbyName('SDO').AsFloat :=

              FieldbyName('SALDO').AsFloat / FieldbyName('AREA').AsFloat;

            Next;
          end;
        QrOSaldo.Post;
        RELSETOR.Next;
      end;

  QrOSaldo.Sort := 'SDO DESC';

  QrORedito := TADODataSet.Create(self);
  QrORedito.Recordset := nil;
  QrORedito.Fields.Clear;
  with QrORedito.FieldDefs do
    begin
      Clear;

      Add('SETOR', ftString, 3, false);

      Add('SDO', ftFloat, 0, false);

    end;
  QrORedito.CreateDataSet;

  RELSETOR.Sort := 'SETOR';
  RELSETOR.First;

  with RELSETOR do
    while not eof do
      begin
        QrORedito.Insert;
        QrORedito.FieldbyName('SETOR').asString := FieldbyName('SETOR')
          .asString;
        while not eof and (QrORedito.FieldbyName('SETOR').asString = FieldbyName
          ('SETOR').asString) do
          begin
            QrORedito.FieldbyName('SDO').AsFloat :=

              FieldbyName('REDITO').AsFloat / FieldbyName('AREA').AsFloat;

            Next;
          end;
        QrORedito.Post;
        RELSETOR.Next;
      end;

  QrORedito.Sort := 'SDO DESC';

  with RELSETOR do
    begin
      First;
      while not eof do
        begin
          contador := 1;
          with QrOSaldo do
            begin
              First;
              while not eof do
                begin
                  if (FieldbyName('Setor').asString = RELSETOR.FieldbyName
                    ('Setor').asString) then
                    break;
                  inc(contador, 1);
                  Next;
                end;
            end;
          Edit;
          FieldbyName('O_SALDO').asInteger := contador;
          contador := 1;
          with QrORedito do
            begin
              First;
              while not eof do
                begin
                  if (FieldbyName('Setor').asString = RELSETOR.FieldbyName
                    ('Setor').asString) then
                    break;
                  inc(contador, 1);
                  Next;
                end;
            end;
          FieldbyName('O_REDITO').asInteger := contador;

          if NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod = '  1'
          then
            begin
              FieldbyName('produtiv').AsFloat :=
                ptRound(FieldbyName('produtiv').AsFloat / 15, 5);
              FieldbyName('prod_tot').AsFloat :=
                ptRound(FieldbyName('prod_tot').AsFloat / 15, 5);
              FieldbyName('parc_mob').AsFloat :=
                ptRound(FieldbyName('parc_mob').AsFloat / 15, 5);
              FieldbyName('customob').AsFloat :=
                ptRound(FieldbyName('customob').AsFloat / 15, 5);
              FieldbyName('custoins').AsFloat :=
                ptRound(FieldbyName('custoins').AsFloat / 15, 5);
              FieldbyName('custoout').AsFloat :=
                ptRound(FieldbyName('custoout').AsFloat / 15, 5);
              FieldbyName('invest').AsFloat :=
                ptRound(FieldbyName('invest').AsFloat / 15, 5);
              FieldbyName('saldo').AsFloat :=
                ptRound(FieldbyName('saldo').AsFloat / 15, 5);
              FieldbyName('redito').AsFloat :=
                ptRound(FieldbyName('redito').AsFloat / 15, 5);
              FieldbyName('saldotiv').AsFloat :=
                ptRound(FieldbyName('saldotiv').AsFloat / 15, 5);
              FieldbyName('reditiv').AsFloat :=
                ptRound(FieldbyName('reditiv').AsFloat / 15, 5);
            end;

          Post;

          Next;
        end;
      // close;
    end;

  QrORedito.Recordset := nil;
  QrORedito.Fields.Clear;
  with QrORedito.FieldDefs do
    begin
      Clear;

      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('SDO', ftFloat, 0, false);

    end;
  QrORedito.CreateDataSet;

  QrOSaldo.Recordset := nil;
  QrOSaldo.Fields.Clear;
  with QrOSaldo.FieldDefs do
    begin
      Clear;

      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('SDO', ftFloat, 0, false);

    end;
  QrOSaldo.CreateDataSet;

  RELGLEBA.Sort := 'SETOR';
  RELGLEBA.First;

  with RELGLEBA do
    while not eof do
      begin
        QrOSaldo.Insert;
        QrOSaldo.FieldbyName('SETOR').asString := FieldbyName('SETOR').asString;
        QrOSaldo.FieldbyName('CENTRO').asString :=
          FieldbyName('CENTRO').asString;
        while not eof and
          (QrOSaldo.FieldbyName('SETOR').asString = FieldbyName('SETOR')
          .asString) and (QrOSaldo.FieldbyName('CENTRO').asString = FieldbyName
          ('CENTRO').asString) do
          begin
            if FieldbyName('AREA').AsFloat <> 0  then
              QrOSaldo.FieldbyName('SDO').AsFloat :=
                    FieldbyName('SALDO').AsFloat / FieldbyName('AREA').AsFloat;

            Next;
          end;
        QrOSaldo.Post;
        RELGLEBA.Next;
      end;

  QrOSaldo.Sort := 'SDO DESC';

  RELGLEBA.Sort := 'SETOR';
  RELGLEBA.First;

  with RELGLEBA do
    while not eof do
      begin
        QrORedito.Insert;
        QrORedito.FieldbyName('SETOR').asString := FieldbyName('SETOR')
          .asString;
        QrORedito.FieldbyName('CENTRO').asString :=
          FieldbyName('CENTRO').asString;
        while not eof and (QrORedito.FieldbyName('SETOR').asString = FieldbyName
          ('SETOR').asString) and
          (QrORedito.FieldbyName('CENTRO').asString = FieldbyName('CENTRO')
          .asString) do
          begin
            if FieldbyName('AREA').AsFloat <> 0 then
            QrORedito.FieldbyName('SDO').AsFloat :=

              FieldbyName('REDITO').AsFloat / FieldbyName('AREA').AsFloat;

            Next;
          end;
        QrORedito.Post;
        RELGLEBA.Next;
      end;

  QrORedito.Sort := 'SDO DESC';

  QrOProdutiv := TADODataSet.Create(self);
  QrOProdutiv.Recordset := nil;
  QrOProdutiv.Fields.Clear;
  with QrOProdutiv.FieldDefs do
    begin
      Clear;

      Add('SETOR', ftString, 2, false);
      Add('CENTRO', ftString, 4, false);
      Add('SDO', ftFloat, 0, false);

    end;
  QrOProdutiv.CreateDataSet;

  RELGLEBA.Sort := 'SETOR';
  RELGLEBA.First;

  with RELGLEBA do
    while not eof do
      begin
        QrOProdutiv.Insert;
        QrOProdutiv.FieldbyName('SETOR').asString :=
          FieldbyName('SETOR').asString;
        QrOProdutiv.FieldbyName('CENTRO').asString :=
          FieldbyName('CENTRO').asString;
        while not eof and (QrOProdutiv.FieldbyName('SETOR')
          .asString = FieldbyName('SETOR').asString) and
          (QrOProdutiv.FieldbyName('CENTRO').asString = FieldbyName('CENTRO')
          .asString) do
          begin
            QrOProdutiv.FieldbyName('SDO').AsFloat :=

              FieldbyName('PRODUTIV').AsFloat;

            Next;
          end;
        QrOProdutiv.Post;
        RELGLEBA.Next;
      end;

  QrOProdutiv.Sort := 'SDO DESC';

  with RELGLEBA do
    begin
      First;
      while not eof do
        begin
          tsetor := FieldbyName('SETOR').asString;
          contador := 1;
          contsetor := 1;
          with QrOSaldo do
            begin
              First;
              while not eof do
                begin
                  if (FieldbyName('centro').asString = RELGLEBA.FieldbyName
                    ('centro').asString) then
                    break;
                  inc(contador, 1);
                  if (FieldbyName('SETOR').asString = RELGLEBA.FieldbyName
                    ('SETOR').asString) then
                    begin
                      inc(contsetor, 1);
                    end;
                  Next;
                end;
            end;
          Edit;
          FieldbyName('O_SALDO').asInteger := contador;
          FieldbyName('R_SALDO').asInteger := contsetor;
          contador := 1;
          contsetor := 1;
          with QrORedito do
            begin
              First;
              while not eof do
                begin
                  if (FieldbyName('centro').asString = RELGLEBA.FieldbyName
                    ('centro').asString) then
                    break;
                  inc(contador, 1);
                  if (FieldbyName('SETOR').asString = RELGLEBA.FieldbyName
                    ('SETOR').asString) then
                    begin
                      inc(contsetor, 1);
                    end;

                  Next;
                end;
            end;
          FieldbyName('O_REDITO').asInteger := contador;
          FieldbyName('R_REDITO').asInteger := contsetor;

          contsetor := 1;

          contador := 1;
          with QrOProdutiv do
            begin
              First;
              while not eof do
                begin
                  if (FieldbyName('centro').asString = RELGLEBA.FieldbyName
                    ('centro').asString) then
                    break;
                  inc(contador, 1);
                  if (FieldbyName('SETOR').asString = RELGLEBA.FieldbyName
                    ('SETOR').asString) then
                    begin
                      inc(contsetor, 1);
                    end;

                  Next;
                end;
            end;
          FieldbyName('O_PRODUT').asInteger := contador;
          FieldbyName('R_PRODUT').asInteger := contsetor;

          if NovoObj(CbProduto.Items.Objects[CbProduto.ItemIndex]).cod = '  1'
          then
            begin
              FieldbyName('produtiv').AsFloat :=
                ptRound(FieldbyName('produtiv').AsFloat / 15, 5);
              FieldbyName('prod_tot').AsFloat :=
                ptRound(FieldbyName('prod_tot').AsFloat / 15, 5);
              FieldbyName('parc_mob').AsFloat :=
                ptRound(FieldbyName('parc_mob').AsFloat / 15, 5);
              FieldbyName('customob').AsFloat :=
                ptRound(FieldbyName('customob').AsFloat / 15, 5);
              FieldbyName('custoins').AsFloat :=
                ptRound(FieldbyName('custoins').AsFloat / 15, 5);
              FieldbyName('custoout').AsFloat :=
                ptRound(FieldbyName('custoout').AsFloat / 15, 5);
              FieldbyName('invest').AsFloat :=
                ptRound(FieldbyName('invest').AsFloat / 15, 5);
              FieldbyName('saldo').AsFloat :=
                ptRound(FieldbyName('saldo').AsFloat / 15, 5);
              FieldbyName('redito').AsFloat :=
                ptRound(FieldbyName('redito').AsFloat / 15, 5);
              FieldbyName('saldotiv').AsFloat :=
                ptRound(FieldbyName('saldotiv').AsFloat / 15, 5);
              FieldbyName('reditiv').AsFloat :=
                ptRound(FieldbyName('reditiv').AsFloat / 15, 5);
            end;

          Post;

          Next;
        end;

    end;
  QrRealSetor.RecordSet := nil;
  QrRealizado.RecordSet := nil;
  QrRealSetor.Clone(RELSETOR);
  QrRealizado.Clone(RELGLEBA);

  QrRealTotal.FieldDefs.Clear;

  oLinq := TLinq.Create;
  oLinq.Destino := QrRealTotal;
  oLinq.oRigem := RELGLEBA;
  oLinq.Condicao := '';

  oLinq.Agregados.Add('SUM(Prod_TOT) as TPROD_TOT');
  oLinq.Agregados.Add('SUM(PARC_MOB) as TPARC_MOB');
  oLinq.Agregados.Add('SUM(CUSTOMOB) as TCUSTOMOB');
  oLinq.Agregados.Add('SUM(CUSTOINS) as TCUSTOINS');
  oLinq.Agregados.Add('SUM(CUSTOOUT) as TCUSTOOUT');
  oLinq.Agregados.Add('SUM(INVEST) AS TINVEST');
  oLinq.Agregados.Add('SUM(Saldo) as TSALDO');
  oLinq.Agregados.Add('SUM(Redito) AS TREDITO');
  oLinq.Agregados.Add('SUM(AREA) AS TAREA');
  oLinq.Agregados.Add('SUM(PLANTAS) as TPLANTAS');
  oLinq.Groupby();
  oLinq.Free;

 {for i := 0 to QrRealSetor.FieldDefs.Count - 1 do
 begin
     if QrRealSetor.FieldDefs[i].DaTatype in [ftFloat,ftBCD] then
     begin
        (QrRealSetor.Fields.FindField(QrRealSetor.FieldDefs[i].Name) as TBCDField).DisplayFormat :=  '#,##0.00';
     end;
 end;
 for i := 0 to QrRealizado.FieldDefs.Count - 1 do
 begin
     if QrRealizado.FieldDefs[i].DaTatype in [ftFloat,ftBCD] then
     begin
        (QrRealizado.Fields.FindField(QrRealizado.FieldDefs[i].Name) as TBCDField).DisplayFormat :=  '#,##0.00';
     end;
 end;
  }

 //QrRealSetor.Sort := 'PRODUTIV desc';
 //QrRealizado.Sort := 'PRODUTIV desc';

  {
    QRREALTOTAL
    SELECT  SUM(Prod_TOT) as TPROD_TOT,
    SUM(PARC_MOB) as TPARC_MOB,  SUM(CUSTOMOB) as TCUSTOMOB, SUM(CUSTOINS) as TCUSTOINS,
    SUM(CUSTOOUT) as TCUSTOOUT,  SUM(INVEST) AS TINVEST,
    SUM(Saldo) as TSALDO,  SUM(Redito) AS TREDITO, SUM(AREA) AS TAREA, SUM(PLANTAS) as TPLANTAS
    FROM "RELGLEB.DBF" Relgleb

  }

  { := TadoDataSet.Create(self);
    QrRealSETOR.Recordset := nil;
    QrRealSETOR.Fields.Clear;
    with QrRealSETOR.FieldDefs do
    begin
    Clear;

    Add('SETOR', ftString, 2, false);
    Add('PRODUTIV', ftString, 4, false);
    Add('SALDOATI', ftFloat, 0, false);

    end;
    QrRealSETOR.CreateDataSet;
  }

  // QrRealSETOR
  { SELECT SETOR,  PRODUTIV,SALDOTIV,REDITIV, O_PRODUT, Prod_TOT,
    PARC_MOB,  CUSTOMOB,  CUSTOINS,
    CUSTOOUT,  INVEST,  Saldo,  Redito, AREA, PLANTAS, O_PRODTOT, O_SALDO, O_REDITO
    FROM "RELSETOR.DBF" RelSETOR
    ORDER BY PRODUTIV desc
  }

  // QrRealizado
  {
    DisplayFormat := #,##0.00
    nomeparceiro
    SELECT SETOR, CENTRO, PRODUTIV,SALDOTIV,REDITIV, O_PRODUT, Prod_TOT,
    PARC_MOB,  CUSTOMOB,  CUSTOINS,
    CUSTOOUT,  INVEST,  Saldo,  Redito, AREA, PLANTAS, O_PRODTOT, O_SALDO, O_REDITO,
    R_PRODUT, R_PRODTOT, R_SALDO, R_REDITO
    FROM "RELGLEB.DBF" Relgleb
    ORDER BY PRODUTIV desc

  }

  { with QrRealizado do
    begin
    active := false;
    active := true;
    end;
  }

  DataSource3.DataSet := QrRealSetor;
  DataSource1.DataSet := QrRealizado;
  DataSource2.DataSet := QrRealTotal;

  QrRealizado.EnableControls;

  QrRealTotal.EnableControls;

  QrRealSetor.EnableControls;

  with DBGCompara do
    begin
      enabled := true;
      Visible := true;
    end;

  with DBGTotal do
    begin
      enabled := true;
      Visible := true;
    end;

  with DBGSetores do
    begin
      enabled := true;
      Visible := true;
    end;

  // Guia.Free;
  Screen.Cursor := velhoCursor;

end;

procedure TF_CompResult.cbSetoresEnter(Sender: TObject);
var
  guarde: NovoObj;
begin
  with Sender as TComboBox do
    begin
      if (Items.Count > 0) then
        exit;
      dmadofinan.AtualQuery('SETORES');
      with dmadofinan.qrsetores do
        begin
          First;
          while not eof do
            begin
              if not(FieldbyName('FIM').AsFloat = 0) then
                begin
                  Next;
                  continue;
                end;
              guarde := NovoObj.Create;
              guarde.cod := FieldbyName('COD').asString;
              Items.AddObject(FieldbyName('COD').asString + ' ' +
                FieldbyName('DESCRI').asString, guarde);
              Next;
            end;
        end;
    end;

end;

procedure TF_CompResult.cbCentroEnter(Sender: TObject);
var
  guarde: NovoObj;
  tsetor: string;
begin
  if cbSetores.ItemIndex = -1 then
    begin
      exit;
    end;

  with Sender as TComboBox do
    begin
      if (Items.Count > 0) then
        exit;
      guarde := NovoObj(cbSetores.Items.Objects[cbSetores.ItemIndex]);
      tsetor := guarde.cod;
      dmadofinan.AtualQuery('GLEBAS');
      dmadofinan.QrGlebas.Filter := 'SETOR = ''' + tsetor + '''';
      dmadofinan.QrGlebas.Filtered := true;
      with dmadofinan.QrGlebas do
        begin
          while not eof do
            begin
              if not(FieldbyName('FIM').AsFloat = 0) then
                begin
                  Next;
                  continue;
                end;

              guarde := NovoObj.Create;
              guarde.cod := FieldbyName('COD').asString;
              Items.AddObject(FieldbyName('COD').asString + ' ' +
                FieldbyName('DESCRI').asString, guarde);
              Next;
            end;
        end;
    end;
end;

procedure TF_CompResult.cbUnidadeChange(Sender: TObject);
var
  ParaArroba: boolean;
  lin, colun: Integer;
begin
  ParaArroba := false;
  { if (sgCompara.Visible = true) then
    begin
    with Sender as TComboBox do if itemindex = 1 then ParaArroba := true;
    with sgCompara do
    begin
    Visible := false;
    for lin := 1 to RowCount-1 do
    begin
    for colun := Col_Fixas to ColCount-1 do
    begin
    if Cells[colun,lin] <> '' then
    Cells[colun,lin] :=
    completestring(Canvas,floattostrf(transfUnid(checkstrtofloat(Cells[colun,lin]),ParaArroba),ffnumber,12,2),ColWidths[Colun],false);
    end;
    end;

    end;
    end; }
end;

procedure TF_CompResult.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CAFREE;
end;

procedure TF_CompResult.seAnosChange(Sender: TObject);
begin
  PageControl1.Visible := false;
end;

procedure TF_CompResult.CbProdutoChange(Sender: TObject);
begin
  PageControl1.Visible := false;
end;

procedure TF_CompResult.GroupBox1Click(Sender: TObject);
begin
  PageControl1.Visible := false;
end;

Function TF_CompResult.CrieTabProvisoria: boolean;
begin
  result := false;
  with RELGLEBA do
    begin
      { close;
        active := false;
        DataBaseName := 'DBTRABALHO';
        TABLEName := 'RELGLEB.DBF';
        TableType := ttFoxPro;
        close;
        active := false;
        if exists then
        DeleteTable;
      }
      Recordset := nil;
      Fields.Clear;

      // Name := 'RELGLEBA';
      with FieldDefs do
        begin
          Clear;
          Add('NEGOCIO', ftSmallInt, 0, false);
          Add('SETOR', ftString, 2, false);
          Add('CENTRO', ftString, 4, false);
          Add('NOMEPARCEIRO', ftString, 40, false);

          Add('PRODUTIV', ftFloat, 0, false);
          Add('SALDOTIV', ftFloat, 0, false);
          Add('REDITIV', ftFloat, 0, false);

          Add('PROD_TOT', ftFloat, 0, false);
          Add('TOTPROD8', ftFloat, 0, false);
          // produção pelo outro sistema (chegar).
          Add('PARC_MOB', ftFloat, 0, false);
          Add('CUSTOMOB', ftFloat, 0, false);
          Add('CUSTOINS', ftFloat, 0, false);
          Add('CUSTOOUT', ftFloat, 0, false);
          Add('INVEST', ftFloat, 0, false);
          Add('SALDO', ftFloat, 0, false);
          Add('REDITO', ftFloat, 0, false);
          Add('AREA', ftFloat, 0, false);
          Add('PLANTAS', ftFloat, 0, false);
          Add('O_PRODTOT', ftiNTEGER, 0, false);
          Add('O_PRODUT', ftFloat, 0, false);
          Add('O_SALDO', ftFloat, 0, false);
          Add('O_REDITO', ftFloat, 0, false);
          Add('R_PRODTOT', ftiNTEGER, 0, false);
          Add('R_PRODUT', ftFloat, 0, false);
          Add('R_SALDO', ftFloat, 0, false);
          Add('R_REDITO', ftFloat, 0, false);
        end;
      try
        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela ' + Name);
        exit;
      end;
      // active := true;

    end;

  result := true;
end;

Function TF_CompResult.CrieTabSetorProv: boolean;
begin
  result := false;
  with RELSETOR do
    begin
      Recordset := nil;
      Fields.Clear;
      // NAME := 'RELSETOR';

      { close;
        active := false;
        DataBaseName := 'DBTRABALHO';
        TABLEName := 'RELSETOR.DBF';
        TableType := ttFoxPro;
        close;
        active := false;
        if exists then
        DeleteTable;
      }
      with FieldDefs do
        begin
          Clear;
          Add('NEGOCIO', ftSmallInt, 0, false);
          Add('SETOR', ftString, 3, false);

          Add('PRODUTIV', ftFloat, 0, false);
          Add('SALDOTIV', ftFloat, 0, false);
          Add('REDITIV', ftFloat, 0, false);

          Add('PROD_TOT', ftFloat, 0, false);
          Add('TOTPROD8', ftFloat, 0, false);
          // produção pelo outro sistema (chegar).
          Add('PARC_MOB', ftFloat, 0, false);
          Add('CUSTOMOB', ftFloat, 0, false);
          Add('CUSTOINS', ftFloat, 0, false);
          Add('CUSTOOUT', ftFloat, 0, false);
          Add('INVEST', ftFloat, 0, false);
          Add('SALDO', ftFloat, 0, false);
          Add('REDITO', ftFloat, 0, false);
          Add('AREA', ftFloat, 0, false);
          Add('PLANTAS', ftFloat, 0, false);
          Add('O_PRODTOT', ftiNTEGER, 0, false);
          Add('O_PRODUT', ftFloat, 0, false);
          Add('O_SALDO', ftFloat, 0, false);
          Add('O_REDITO', ftFloat, 0, false);
        end;
      try
        CreateDataSet;
      except
        ShowMessage('Erro ao Criar Tabela ' + Name);
        exit;
      end;

      { with IndexDefs do
        begin
        Clear;
        end;

        if exists then
        DeleteTable;
        try

        CreateTable
        except
        ShowMessage('Erro ao Criar Tabela' + TABLEName);
        exit;
        end;
        active := true;
      }
    end;

  result := true;
end;

procedure TF_CompResult.FormCreate(Sender: TObject);
var
  ano, mes, Dia: word;
begin
{$ifndef QR}
  Application.CreateForm(TFrmQr1, FrmQr1);
  {$endif}
  ListPer := TStringList.Create;
  DecodeDate(Date, ano, mes, Dia);
  // inicio safra
  Dia := 1;
  mes := 1;

{$IFDEF MLSA}
  mes := 4;
{$ENDIF}
  dtData1.DateTime := EncodeDate(ano, mes, Dia);
  dtData2.DateTime := Date;
  oRelGerencial := TGerencialRelat.Create(self);
  PrimeiraData1 := 0;
  PrimeiraData2 := 0;
end;

procedure TF_CompResult.FormDestroy(Sender: TObject);
begin
  ListPer.Free;
  {$ifndef QR}
  FrmQr1.Destroy;
  {$endif}
  oRelGerencial.Destroy;
end;

procedure TF_CompResult.QrRealTotalCalcFields(DataSet: TDataSet);
begin
  with DataSet do
    begin
      if FieldbyName('TAREA').AsFloat <> 0 then
        begin
          FieldbyName('MeProdutiv').asCurrency :=
            ptRound(FieldbyName('TPROD_TOT').AsFloat / FieldbyName('TAREA')
            .AsFloat, 2);
          FieldbyName('MeSaldo').asCurrency :=
            ptRound(FieldbyName('TSALDO').AsFloat / FieldbyName('TAREA')
            .AsFloat, 2);
          FieldbyName('Meredito').asCurrency :=
            ptRound(FieldbyName('TRedito').AsFloat / FieldbyName('TAREA')
            .AsFloat, 2);
        end;

    end;

end;

procedure TF_CompResult.QrRealizadoCalcFields(DataSet: TDataSet);
begin
  with DataSet do
    begin
      if FieldbyName('PARC_MOB').AsFloat <> 0 then
        begin
          FieldbyName('NomedoParceiro').asString :=
            ParceiroPelaGleba(FieldbyName('CENTRO').asString, dtData2.Date);
        end;

    end;
end;

procedure TF_CompResult.sbImpDetalheClick(Sender: TObject);
begin
  // _OpenWindow(TfrmRaveMain, frmRaveMain);
end;

end.

{ //Irei tentar aqui chamar o Financeiro

  // pedaço de código testa para chamar o filtro do financeiro


  with QrBancos do
  begin
  Close;
  Params.Clear;
  With SQL do
  begin
  Clear;
  Add('Select NBANCO, NOME_BANCO, DESC2  FROM Bancos');
  end;
  Prepare;
  end;

  with dmfinan do
  begin
  if oPesqFin <> nil then
  begin
  ShowMessage('o Financeiro precisa estar fechado');
  exit;
  end;
  try
  oPesqFin := TPesquisa.Create(self);
  oPesqFin.Parent := self;
  oPesqFin.TabOrder := 0;
  oPesqFin.Left := 0;
  oPesqFin.Top  := Panel1.top + Panel1.Height+1;
  oPesqFin.width  := Self.Width - 2;
  oPesqFin.Height  := self.Height - oPesqFin.Top - 2;

  oPesqFin.Linhas.Add('DEBITO/CREDITO');
  oPesqFin.Linhas.Funcao[oPesqFin.Linhas.Count-1,0] := @ExameTransf;

  oPesqFin.NovaPagina('Geral');
  oPesqFin.Pagina['Geral'].Variavel[0,0] := '-';//true;
  oPesqFin.ActivePageIndex := 0;

  oReceber.oTable.DisableControls;
  oPagar.oTable.DisableControls;

  if OReceber.Otable.Active = true then   OReceber.Otable.Active := false;
  if OPagar.Otable.Active = true then OPagar.Otable.Active := false;

  dsFinPG.DataSet.active := true;
  dsFinRC.DataSet.active := true;

  FiltroFinan(DtData1.Date,DtData2.Date);

  finally
  oPesqFin.Destroy;
  end;

  end;


}

{
  function ExameTransf(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):Boolean;
  var
  tdeb, tcre : string;
  begin
  result := true;
  with Pagina_Pesq do
  begin
  if variavel[linha,0] = '' then exit;
  if copy(variavel[linha,0],1,1) = '*' then exit;
  result := false;

  tcre := TTable(DataSet).FieldbyName('CREDITO').asString;
  tdeb := TTable(DataSet).FieldbyName('DEBITO').asString;
  if TTable(DataSet).FieldbyName('DOC').asString = 'SIST_RURAL' then
  result := false;
  if copy(tcre,1,1) = '*' then  delete(tcre,1,1);
  if copy(tdeb,1,1) = '*' then  delete(tdeb,1,1);


  with F_CompResult.QrBancos do
  begin
  if active = false then active := true;
  First;
  while not eof and (result = false) do
  begin
  if ((tdeb <> '') and (tdeb = FieldbyName('DESC2').asString))
  or ( (tcre <> '') and (tcre = FieldbyName('DESC2').asString)) then
  begin
  result := true;
  break;
  end;
  next;
  end;
  end;
  if (copy(variavel[linha,0],1,1) = '-')   then
  begin
  if result = true then
  result := false
  else
  result := true;
  end;

  end;
  end;
}
