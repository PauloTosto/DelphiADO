unit fRelCLT;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, DB, ADODB, funcoes_server,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  Printers, ActnList, fqrCLT, funcoes_conversao,
  OleServer, ExcelXP, variants, clipbrd, WordXP, Word2000,
  funcoes_trab_cliente, funcoes_trab_servidor, funcoes_uti, DBXJSON,
  QuickRpt, QRCtrls, QRextra,
  MetodoExposto, ntableado, Json;

// dbfuncoes,
type
  TRegCOD = Class(TObject)
    BVALOR: double;
    VALOR: double;
    ListaNumMod: TStringList;

    COD: string;
  end;

  TRegNumMod = Class(TObject)
    BVALOR: double; //
    VALOR: double; //
    ListaCodSer: TStringList; //
    NUMMOD: string;
  end;

  TRegCodSer = Class(TObject)
    BVALOR: double; //
    VALOR: double; //
    QUANT: double; //
    CODSER: string;
  end;

  TRegistroFin = class(TObject)
    data: string;
    forn: string;
    VALOR: double;
    hist: string;
    doc: string;
    doc_fisc: string;
    ctafinan: string;
    ListBMark: TList;
    impcheque: char;
  end;

  TObjAux = class(TObject)
    VALOR: double;
    SALMED: double;
    ADIANT: double;
    IndList: TList;
    SETOR, Descricao: string;
    DEBITO: String;
    CREDITO: string;
    TipoLancamento: string;
    dtaDebito, dtaCredito: TDateTime;
    Demi, Admi: TDateTime;
    TipoDemi, TRAB: string;
    NoAltera: Boolean;
    FERIAS_PGRC, DECIMO_PGRC: double;

  end;

  { TobjCLTINFO = class(TObject)

    Demi: TDateTime;
    justa: Boolean;
    tsetor: string;
    tcentro: string;
    mensalista: Boolean;
    end;


    TobjSepareDOM_FER = class(TObject)
    vlr_dom:double;
    horas_dom :double;
    vlr_fer : double;
    horas_fer : double;
    end;
  }

  TRegRelatorio = Class(TObject) // objeto do frelclt
    COD: string;
    SALARIO: double; //
    GRATIF: double; //
    INSS: double; //
    IRFONTE: double; //
    SALFAM: double; //
    EDUC: double; //
    TERC: double; //
    FGTS: double; //
    DECIMO: double; // + fgts_dec
    FERIAS: double; // + fgts_fe
    VLR_HXA: double; //
    HX: double; //
    VLR_HXN: double; //
    HXA: double; //
    HXN: double; //
    VLR_HXS: double; // mlsa
    ISIND: double; // mlsa
    NOME: string;
    ADIANT: double;
    CATEGORIA: string;
    CBO: string;
    data: TDateTime;
    SALBASE: double;
    Ponto1: array [1 .. 16] of string;
    ponto2: array [1 .. 16] of string;
    hist1, hist2: string;
    SALCONTRIB: double;
    BASEIRF: double;
    SALLIQ: double;
    TXINSS: double;
    CONTABANCO, BANCO1, AGENCIA1: string;
    CPF, END_RUA, END_CID, END_CEP, END_UF: string;
    mensalista: Boolean;
  end;

  TFrmRelCLT = class(TForm)
    Panel1: TPanel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    rbRelatorio: TRadioGroup;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    PnPesquisa: TPanel;
    rbOrdem: TRadioGroup;
    cbImposto: TCheckBox;
    lbCheque: TLabel;
    sbExportaBB: TSpeedButton;
    SaveDialog1: TSaveDialog;
    dtCheque: TDateTimePicker;
    rbMensalistas: TRadioGroup;
    sbDigital: TSpeedButton;
    sbExcel: TSpeedButton;
    sbImprime: TSpeedButton;
    SBExporta: TSpeedButton;
    sbRecibo: TSpeedButton;
    SBcheque: TSpeedButton;
    PageControl1: TPageControl;
    tsFolha: TTabSheet;
    pnString: TPanel;
    SBCabecalho: TStatusBar;
    sgRelatorio: TStringGrid;
    TabSheet1: TTabSheet;
    Panel2: TPanel;
    sbTotais: TStatusBar;
    DBGBanco: TDBGrid;
    dsBanco: TDataSource;
    rgConta: TRadioGroup;
    sbFinan: TSpeedButton;
    procedure dtData1Enter(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure sbRecalculaClick(Sender: TObject);
    procedure sbImprimeClick(Sender: TObject);
    procedure rbRelatorioClick(Sender: TObject);
    // procedure dtData1Change(Sender: TObject);
    // procedure SBchequeClick(Sender: TObject);
    // procedure sbReciboClick(Sender: TObject);
    procedure sgRelatorioEnter(Sender: TObject);
    procedure sgRelatorioExit(Sender: TObject);
    // procedure Datatar2Change(Sender: TObject);
    // procedure cbImprimeFolhaClick(Sender: TObject);

    procedure sbDigitalClick(Sender: TObject);
    // procedure sbmatricialClick(Sender: TObject);
    procedure SBExportaClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    // procedure sbTransfereClick(Sender: TObject);
    procedure sbExportaBBClick(Sender: TObject);
    procedure rbOrdemClick(Sender: TObject);
    procedure rbMensalistasClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure SaidoFiltro(Sender: TObject);
    procedure sbFinanClick(Sender: TObject);

  private
    dataUltAtual: TDateTime;
    tipoUltAtual: string;
    SimbolosFolha: TStrings;
    LimiteTrab: double;

    NDIAS_CLT, TOTSAL_CLT, TOTHORAS_CLT, SALBRUTO_CLT, SALFAM_CLT, INSS_CLT,
      ADIANT_CLT, GRATIF_CLT: integer;
    LIQUIDO_CLT, ASSINATURA: integer;

    // qrCltFolha: TAdoDAtaSet;
    adocltfolha: TAdoDAtaSet;
    adocltadian: TAdoDAtaSet;
    adocltcad, adocltcadPadrao: TAdoDAtaSet;
    folhavirtual: TAdoDAtaSet;
    datastring: string;
    oBanco: TadoFiltroEspecial;

    ExcelApplication1: TExcelApplication;
    WordApplication1: TWordApplication;
    procedure MonteStringGrid;
    procedure MonteGrids;

    function VlrAdiant(tcod: string; tdata: TDateTime): double;
    procedure ImprimeCompactFolhaAdiant;
    procedure ImprimeCompactFolhaCLT;
    function PesquisadeAdiantamentos: Boolean;

    function PesqAdiantDemitido(tcodcad: string): double;
    { Private declarations }

    function ConstruaFolhaVirtual(DataSet: TDataSet): TAdoDAtaSet;

  public
    inicio, fim: TDateTime;
    oPesquisa: TPesquisa;
    // oTab: TObjTabCoop;
    Recalcula: Boolean;
    ListaServico: TStrings;
    ListaTRansf: TStrings;
    ListaRescisao: TStrings;
    oRegTotais: TRegRelatorio;
    oAtualFolha: TAtualizaFolha_Cliente;
    eCheque: Boolean;
    procedure FiltroAdiant;
    procedure FiltroMensal;
    procedure ImprimeReciboExcel;
    procedure APIFiltroMensal;

  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): Boolean;

const

  _CLT = ' 61';

  // Folha
  Nome_A = 1;
  Cod_A = 2;
  DIAS_A = 3;
  Salario_A = 4;
  HE50_A = 5;
  HE100_A = 6;
  GRATIF_A = 7;
  SBRUTO_A = 7 + 1;
  INSS_A = 8 + 1;
  SALFAM_A = 9 + 1;
  ADIANT_A = 10 + 1;
  SALLIQ_A = 11 + 1;
  FGTS_A = 12 + 1;
  EDUC_A = 13 + 1;
  TERC_A = 14 + 1;
  PROV_A = 15 + 1;
  CUSTOTOT_A = 16 + 1;

  NUMMOD_B = 1;
  CODSER_B = 2;
  SALARIO_B = 3;
  FGTS_B = 4;
  FERIAS_B = 5;
  DECIMO_B = 6;
  EDUC_B = 7;
  TERC_B = 8;
  CUSTOTOT_B = 9;
  QUANT_B = 10;

  // adiant

  PONTO1_ADIANT = 3;

  // ASSOC -
  Desc_ASS = 1;
  Serv_ASS = 2;
  BValor_ASS = 3;
  Valor_ASS = 4;
  Quant_ASS = 5;
  PUnit_ASS = 6;
  VLIq_ASS = 7;

  // Folha_CLT

  NOME_CLT = 1;
  COD_CLT = 1;
  PONTO_CLT = 2;

  NOME_TAR = 1;
  COD_TAR = 1;
  HIST_TAR = 2;
  TOTSAL_TAR = 3;
  ASSINATURA_TAR = 4;

  // Encargos
  Nome_F = 1;
  Cod_F = 2;
  DIAS_F = 3;
  SBRUTO_F = 4;
  FERIAS_F = 5;
  SALCONTRIB_F = 6; // (4 e 5)
  DECIMO_F = 7;
  INSS_F = 8;
  SALFAM_F = 9;
  FGTS_F = 10;
  EDUC_F = 11;
  TERC_F = 12;
  INSSPG_F = 13;
  SALLIQ_F = 14;



  // if (Sender as TCheckBox).Checked then
  // begin
  { NDIAS_CLT := 2 + 16;
    TOTSAL_CLT := 3 + 16;
    TOTHORAS_CLT := 4 + 16;
    GRATIF_CLT := 5 + 16;
    SALBRUTO_CLT := 5 + 16 + 1;
    SALFAM_CLT := 6 + 16 + 1;
    INSS_CLT := 7 + 16 + 1;
    ADIANT_CLT := 8 + 16 + 1;
    LIQUIDO_CLT := 9 + 16 + 1;
    ASSINATURA := 10 + 16 + 1;
    end
    else
    begin

    NDIAS_CLT := 2 + 16;
    TOTSAL_CLT := 3 + 16;
    TOTHORAS_CLT := 4 + 16;
    GRATIF_CLT := 5 + 16;
    SALBRUTO_CLT := 5 + 16 + 1;
    SALFAM_CLT := 6 + 16 + 1;
    INSS_CLT := 7 + 16 + 1;
    ADIANT_CLT := 8 + 16 + 1;
    LIQUIDO_CLT := 9 + 16 + 1;
    ASSINATURA := 10 + 16 + 1;

    end;
  }

var
  FrmRelCLT: TFrmRelCLT;

implementation

uses fqrGeral, fEscolhaBco, fImpRecibo, // fqrTarefa,  fQrAdiant,
  fFiltroPgrc, ffiltrofinan, fQRCLTCompact, fQRCLTAssina,
   fSdoExporta, U_dmadoFinan;
  //
{$R *.DFM}

procedure TFrmRelCLT.dtData1Change(Sender: TObject);
begin
  sgRelatorio.Visible := false;
  sbExportaBB.Visible := false;
  sbDigital.Visible := false;
  sbImprime.Visible := false;
  sbExcel.Visible := false;
  sbFinan.Visible := false;
end;

procedure TFrmRelCLT.dtData1Enter(Sender: TObject);
begin
  // with sender as TDAteTimePicker do
  // Date := UltimodiaMes(date);
end;

procedure TFrmRelCLT.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin

  ExcelApplication1 := TExcelApplication.Create(self);
  WordApplication1 := TWordApplication.Create(self);

  NDIAS_CLT := 2 + 16;
  TOTSAL_CLT := 3 + 16;
  TOTHORAS_CLT := 4 + 16;
  GRATIF_CLT := 5 + 16;
  SALBRUTO_CLT := 5 + 16 + 1;
  SALFAM_CLT := 6 + 16 + 1;
  INSS_CLT := 7 + 16 + 1;
  ADIANT_CLT := 8 + 16 + 1;
  LIQUIDO_CLT := 9 + 16 + 1;
  ASSINATURA := 10 + 16 + 1;

  sbExportaBB.Visible := false;
  sbDigital.Visible := false;
  sbImprime.Visible := false;
  sbExcel.Visible := false;
  sbFinan.Visible := false;

  adocltfolha := TAdoDAtaSet.Create(self);
  adocltadian := TAdoDAtaSet.Create(self);
  adocltcad := TAdoDAtaSet.Create(self);
  adocltcadPadrao := TAdoDAtaSet.Create(self);
  adocltcadPadrao := DevolveQuery
    ('SElect CODCAD as COD ,NOMECAD as Nome,SETOR,glecad AS centro,CATEGORIA,CBO,'
    + 'MENSALISTA,conta1,banco1,agencia1,cpf,end_rua,end_cid,end_uf,end_cep,SALBASE   from cltcad where id = 0',
    dmadofinan.PATH_TRABALHO, '', adocltcadPadrao);

  folhavirtual := ConstruaFolhaVirtual(adocltcadPadrao);

  oBanco := TadoFiltroEspecial.Create(self);

  with oBanco do
  begin
    otable := folhavirtual;
    dsBanco.DataSet := otable;
    dbGrid := DBGBanco;

  end;
  oBanco.sbTotal := sbTotais;
  DBGBanco.DataSource := dsBanco;
  MonteGrids;
  oBanco.ConfigureDBGrid;

  dataUltAtual := 0;
  tipoUltAtual := '-1';

  oRegTotais := TRegRelatorio.Create;

  ListaServico := TStringList.Create;
  ListaTRansf := TStringList.Create;
  ListaRescisao := TStringList.Create;

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  dtCheque.Date := dtData1.Date;

  DecodeDate(Date, Ano, Mes, Dia);

  // datatar1.Date := EncodeDate(Ano, Mes, 01);
  // Datatar2.Date := dtData1.Date;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  NDIAS_CLT := 2 + 16;
  TOTSAL_CLT := 3 + 16;
  TOTHORAS_CLT := 4 + 16;
  GRATIF_CLT := 5 + 16;
  SALBRUTO_CLT := 5 + 16 + 1;
  SALFAM_CLT := 6 + 16 + 1;
  INSS_CLT := 7 + 16 + 1;
  ADIANT_CLT := 8 + 16 + 1;
  LIQUIDO_CLT := 9 + 16 + 1;
  ASSINATURA := 10 + 16 + 1;

  if (not dmadofinan.UD_APIMODO) then
  begin
    oAtualFolha := TAtualizaFolha_Cliente.Create(self);
    oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
    // dmadofinan.UD_SERVER+dmadofinan.PATH_BASICO;
    oAtualFolha.Gera_Arquivo();
    oAtualFolha.Enche_TabCodigo;
  end;

  SimbolosFolha := TStringList.Create;

end;

procedure TFrmRelCLT.FormDestroy(Sender: TObject);
begin
  oRegTotais.Free;
  ListaServico.Destroy;
  ListaTRansf.Destroy;
  ListaRescisao.Destroy;
  oPesquisa.Destroy;
  if (not dmadofinan.UD_APIMODO) then
    oAtualFolha.Destroy;

  SimbolosFolha.Destroy;
end;

procedure TFrmRelCLT.FiltroMensal;
var
  i, j, ind, z: integer;
  tret: Boolean;
  tultatual: TDateTime;
  oReg: TRegRelatorio;
  totliq, totbruto, tvlrBruto, tbbValor, totinss, tinss: double;
  BMark: TBookMark;
  tindexName: string;
  tactive: Boolean;
  BMark2: TBookMark;
  tindexName2: string;
  tactive2: Boolean;
  oFerias: TFerias;
  adocltreaj: TAdoDAtaSet;
  strgroup, sqlstring, str, strreaj: string;
  adocltfolhaponto, adocltadiantamento: TAdoDAtaSet;
  fator, tsalbase: double;
begin

  with oRegTotais do
  begin
    SALARIO := 0; //
    GRATIF := 0;
    INSS := 0; //
    IRFONTE := 0; //
    SALFAM := 0; //
    EDUC := 0; //
    TERC := 0; //
    FGTS := 0; //
    DECIMO := 0; // + fgts_dec
    FERIAS := 0; // + fgts_fe
    VLR_HXA := 0; //
    HX := 0; //
    VLR_HXN := 0; //
    HXA := 0; //
    HXN := 0; //
    VLR_HXS := 0; // mlsa
    ADIANT := 0;
    ISIND := 0;
    SALLIQ := 0;
    mensalista := false;
  end;

  adocltadiantamento := TAdoDAtaSet.Create(self);
  { if cbImposto.Checked then
    begin
    adocltreaj := TAdoDAtaSet.Create(self);
    strreaj :=
    'SELECT        CLTREAJ.trab, CLTREAJ.reaj, CLTREAJ.data, cltcad.ult_atual, cltcad.salbase '
    + ' FROM            CLTREAJ, cltcad ' +
    ' WHERE        CLTREAJ.trab = cltcad.codcad AND (CLTREAJ.trab <> '''') AND '
    + ' (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 6) => ''' + formatdatetime('yyyymm',
    inicio) + ''')) and ' + ' (CLTREAJ.data <=  CTOD(''' +
    formatdatetime('mm/dd/yyyy', fim) + ''')) ' +
    ' ORDER BY CLTREAJ.trab, CLTREAJ.data ';
    adocltreaj := DevolveQuery(strreaj, dmadofinan.PATH_TRABALHO, '',
    adocltreaj);

    end
    else }

  str := 'SELECT   CLTFOLHA.trab, CLTCAD.GLECAD ,' +
    ' CLTCAD.nomecad, CLTCAD.SALBASE, CLTCAD.ADMI,CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,'
    + ' CLTCAD.MENSALISTA,CLTCAD.SETOR,' +
    'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP,'
    + 'SUM(CLTFOLHA.salario) AS salario, SUM(ROUND(CLTFOLHA.gratif,2)) AS gratif, ' +
    ' SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM    NOVACLTFOLHA as CLTFOLHA, CLTCAD ' +
    ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')';

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup :=
    ' GROUP BY CLTFOLHA.trab, glecad,CLTCAD.nomecad, CLTCAD.ADMI,CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE,CLTCAD.SETOR,'
    + 'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP';

  { if rbOrdem.itemindex = 0 then
    strgroup := strgroup + ' ORDER BY CLTCAD.TRAB' //
    else if rbOrdem.itemindex = 1 then
    strgroup := strgroup + ' ORDER BY CLTCAD.SETOR,CLTCAD.NOMECAD' //
    else if rbOrdem.itemindex = 2 then
    strgroup := strgroup + ' ORDER BY NOMECAD '; //
  }
  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := '';
  { datastring := oPesquisa.Criterio['Geral'].dump;
    if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  }
  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  str := 'SELECT   CLTFOLHA.trab, CLTFOLHA.ponto ' + ' FROM  NOVACLTFOLHA as CLTFOLHA ' +
    ' WHERE    (alltrim(CLTFOLHA.ponto) <> '''') ' +
    ' AND (substr(dtos(CLTFOLHA.data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''') '; // +

  strgroup := ' ORDER BY CLTFOLHA.trab ';

  str := str + strgroup;

  adocltfolhaponto := TAdoDAtaSet.Create(self);
  adocltfolhaponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltfolhaponto);

  str := 'SELECT TRAB, SUM(ADIANT) as adiant FROM CLTADIAN WHERE (SUBSTR(DTOS(DATA),1,6) = '''
    + formatdatetime('yyyymm', fim) + ''') GROUP BY TRAB';
  adocltadiantamento := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltadiantamento);
  folhavirtual.Destroy;

  folhavirtual := ConstruaFolhaVirtual(adocltcadPadrao);
  with adocltfolha do
  begin
    first;
    while not Eof do
    begin
      if cbImposto.Checked then
      begin
        tsalbase := oAtualFolha.CalcSalbase(FieldbyName('TRAB').asString,
          FieldbyName('SALBASE').asFloat, FieldbyName('ADMI').asDateTime, fim);
      end;

      { tsalbase := oAtualFolha.CalcSalbase(FieldbyName('TRAB').asString,
        FieldbyName('SALBASE').asFloat,
        FieldbyName('ADMI').asDateTime, fim);
      }

      folhavirtual.Filter := 'COD = ''' + FieldbyName('TRAB').asString + '''';
      folhavirtual.Filtered := true;
      if folhavirtual.RecordCount = 0 then
      begin
        folhavirtual.Insert;

        folhavirtual.FieldbyName('SALBASE').asFloat :=
          FieldbyName('SALBASE').asFloat;
        folhavirtual.FieldbyName('ADMI').asDateTime := FieldbyName('ADMI')
          .asDateTime;
        folhavirtual.FieldbyName('NOME').asString :=
          FieldbyName('NOMECAD').asString;

        folhavirtual.FieldbyName('CBO').asFloat := FieldbyName('CBO').asFloat;

        folhavirtual.FieldbyName('CATEGORIA').asString :=
          FieldbyName('CATEGORIA').asString;

        folhavirtual.FieldbyName('COD').asString := FieldbyName('TRAB')
          .asString;
        folhavirtual.FieldbyName('setor').asString :=
          FieldbyName('setor').asString;
        folhavirtual.FieldbyName('centro').asString :=
          FieldbyName('glecad').asString;

        folhavirtual.FieldbyName('CONTA1').asString :=
          FieldbyName('CONTA1').asString;
        folhavirtual.FieldbyName('BANCO1').asString :=
          FieldbyName('BANCO1').asString;
        folhavirtual.FieldbyName('AGENCIA1').asString :=
          FieldbyName('AGENCIA1').asString;
        folhavirtual.FieldbyName('CPF').asString := FieldbyName('CPF').asString;
        folhavirtual.FieldbyName('END_RUA').asString :=
          FieldbyName('END_RUA').asString;
        folhavirtual.FieldbyName('END_CID').asString :=
          FieldbyName('END_CID').asString;
        folhavirtual.FieldbyName('END_UF').asString :=
          FieldbyName('END_UF').asString;
        folhavirtual.FieldbyName('END_CEP').asString :=
          FieldbyName('END_CEP').asString;
        folhavirtual.FieldbyName('MENSALISTA').asString :=
          FieldbyName('MENSALISTA').asString;
        adocltadiantamento.Filter := 'TRAB = ''' + FieldbyName('TRAB')
          .asString + '''';
        adocltadiantamento.Filtered := true;
        if (adocltadiantamento.RecordCount > 0) then
          folhavirtual.FieldbyName('ADIANT').asFloat :=
            adocltadiantamento.FieldbyName('ADIANT').asFloat;
        folhavirtual.FieldbyName('SALARIO').asFloat := FieldbyName('SALARIO')
          .asFloat; //
        folhavirtual.FieldbyName('GRATIF').asFloat :=
          FieldbyName('GRATIF').asFloat;
        folhavirtual.FieldbyName('INSS').asFloat := FieldbyName('INSS').asFloat;
        folhavirtual.FieldbyName('IRFONTE').asFloat :=
          FieldbyName('IRFONTE').asFloat;
        folhavirtual.FieldbyName('SALFAM').asFloat :=
          FieldbyName('SALFAM').asFloat;
        folhavirtual.FieldbyName('EDUC').asFloat := FieldbyName('EDUC').asFloat;
        folhavirtual.FieldbyName('TERC').asFloat := FieldbyName('TERC').asFloat;
        folhavirtual.FieldbyName('FGTS').asFloat := FieldbyName('FGTS').asFloat;
        folhavirtual.FieldbyName('DECIMO').asFloat :=
          FieldbyName('DECIMO').asFloat;
        folhavirtual.FieldbyName('FERIAS').asFloat :=
          FieldbyName('FERIAS').asFloat;
        folhavirtual.FieldbyName('VLR_HXA').asFloat := FieldbyName('VLR_HXA')
          .asFloat; //
        folhavirtual.FieldbyName('HX').asFloat := FieldbyName('HX').asFloat; //
        folhavirtual.FieldbyName('VLR_HXN').asFloat := FieldbyName('VLR_HXN')
          .asFloat; //
        folhavirtual.FieldbyName('HXA').asFloat := FieldbyName('HXA').asFloat;
        //
        folhavirtual.FieldbyName('HXN').asFloat := FieldbyName('HXN').asFloat;
        //
        folhavirtual.FieldbyName('VLR_HXS').asFloat :=
          FieldbyName('VLR_HXS').asFloat;

        folhavirtual.FieldbyName('DATA').asDateTime := dtCheque.Date;
        folhavirtual.FieldbyName('SALLIQ').asFloat := FieldbyName('SALARIO')
          .asFloat + FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA')
          .asFloat + FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS')
          .asFloat + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat
          - folhavirtual.FieldbyName('ADIANT').asFloat -
          folhavirtual.FieldbyName('IRFONTE').asFloat;

        if cbImposto.Checked then
        begin

          folhavirtual.FieldbyName('ISIND').asFloat :=
            ptround(tsalbase / 30, 2);

          if (folhavirtual.FieldbyName('SALLIQ').asFloat <
            folhavirtual.FieldbyName('ISIND').asFloat) then
          begin

            folhavirtual.FieldbyName('ISIND').asFloat := 0;

          end;
        end;

        adocltfolhaponto.Filter := ' (TRAB = ''' + FieldbyName('TRAB')
          .asString + ''')';

        adocltfolhaponto.Filtered := true;
        if adocltfolhaponto.RecordCount > 0 then
        begin
          folhavirtual.FieldbyName('PONTO').asString :=
            adocltfolhaponto.FieldbyName('PONTO').asString;
        end;

        folhavirtual.Post;
      end;
      next;
    end;
  end;
  folhavirtual.Filtered := false;
  datastring := oPesquisa.Criterio['Geral'].dumpAdoFilter;
end;

procedure TFrmRelCLT.APIFiltroMensal;
var
  i, j, ind, z: integer;
  tret: Boolean;
  tultatual: TDateTime;
  oReg: TRegRelatorio;
  totliq, totbruto, tvlrBruto, tbbValor, totinss, tinss: double;
  adocltfolhaponto,adoDiferenca: TAdoDAtaSet;
  fator, tsalbase: double;
  // listtable: TList;
  oJson: TJsonArray;
begin

  with oRegTotais do
  begin
    SALARIO := 0; //
    GRATIF := 0;
    INSS := 0; //
    IRFONTE := 0; //
    SALFAM := 0; //
    EDUC := 0; //
    TERC := 0; //
    FGTS := 0; //
    DECIMO := 0; // + fgts_dec
    FERIAS := 0; // + fgts_fe
    VLR_HXA := 0; //
    HX := 0; //
    VLR_HXN := 0; //
    HXA := 0; //
    HXN := 0; //
    VLR_HXS := 0; // mlsa
    ADIANT := 0;
    ISIND := 0;
    SALLIQ := 0;
    mensalista := false;
  end;

  {
  }

 // listtable := TList.Create;

 // adoDiferenca := TAdoDAtaSet.Create(self);

  // listtable.Add(adoDiferenca);
 // listtable.Add(adocltfolha);

  oJson := TJsonArray.Create;
  oJson.Add('Inicio=' + formatdatetime('yyyy-mm-dd', inicio));
  oJson.Add('Fim=' + formatdatetime('yyyy-mm-dd', fim));
  oJson.Add('naograve=' + inttostr(1));
  oJson.Add('sp_numero=222'); //[dbo].[FolhaClt_SoLeitura]
  adocltfolha := Devolve_SP_SIMPLES(oJson,adoCLtFOlha);
 // listtable := Devolve_SP_MULTI(oJson, listtable);
 // adoDiferenca := TAdoDAtaSet(listtable[0]);
 // adocltfolha := TAdoDAtaSet(listtable[1]);

  folhavirtual.Destroy;

  folhavirtual := ConstruaFolhaVirtual(adocltcadPadrao);
  with adocltfolha do
  begin
    first;
    while not Eof do
    begin
      if cbImposto.Checked then
      begin
        tsalbase := FieldbyName('SALARIOATUAL').asFloat;

        { oAtualFolha.CalcSalbase(FieldbyName('TRAB').asString,
          FieldbyName('SALBASE').asFloat,
          FieldbyName('ADMI').asDateTime, fim); }
      end;

      // folhavirtual.Filter := 'COD = ''' + FieldbyName('COD').asString + '''';
      // folhavirtual.Filtered := true;
      // if folhavirtual.RecordCount = 0 then
      // begin
      folhavirtual.Insert;

      folhavirtual.FieldbyName('SALBASE').asFloat :=
        FieldbyName('SALBASE').asFloat;
      folhavirtual.FieldbyName('ADMI').asDateTime := FieldbyName('ADMI')
        .asDateTime;
      folhavirtual.FieldbyName('NOME').asString := FieldbyName('NOME').asString;

      folhavirtual.FieldbyName('CBO').asFloat := FieldbyName('CBO').asFloat;

      folhavirtual.FieldbyName('CATEGORIA').asString :=
        FieldbyName('CATEGORIA').asString;

      folhavirtual.FieldbyName('COD').asString := FieldbyName('COD').asString;
      folhavirtual.FieldbyName('setor').asString :=
        FieldbyName('setor').asString;
      folhavirtual.FieldbyName('centro').asString :=
        FieldbyName('CENTRO').asString;

      folhavirtual.FieldbyName('CONTA1').asString :=
        FieldbyName('CONTA1').asString;
      folhavirtual.FieldbyName('BANCO1').asString :=
        FieldbyName('BANCO1').asString;
      folhavirtual.FieldbyName('AGENCIA1').asString :=
        FieldbyName('AGENCIA1').asString;
      folhavirtual.FieldbyName('CPF').asString := FieldbyName('CPF').asString;
      folhavirtual.FieldbyName('END_RUA').asString :=
        FieldbyName('END_RUA').asString;
      folhavirtual.FieldbyName('END_CID').asString :=
        FieldbyName('END_CID').asString;
      folhavirtual.FieldbyName('END_UF').asString :=
        FieldbyName('END_UF').asString;
      folhavirtual.FieldbyName('END_CEP').asString :=
        FieldbyName('END_CEP').asString;
      folhavirtual.FieldbyName('MENSALISTA').asString :=
        FieldbyName('MENSALISTA').asString;
      folhavirtual.FieldbyName('SALARIO').asFloat := FieldbyName('SALARIO')
        .asFloat; //
      folhavirtual.FieldbyName('GRATIF').asFloat :=
        FieldbyName('GRATIF').asFloat;
      folhavirtual.FieldbyName('INSS').asFloat := FieldbyName('INSS').asFloat;
      folhavirtual.FieldbyName('IRFONTE').asFloat :=
        FieldbyName('IRFONTE').asFloat;
      folhavirtual.FieldbyName('SALFAM').asFloat :=
        FieldbyName('SALFAM').asFloat;
      folhavirtual.FieldbyName('EDUC').asFloat := FieldbyName('EDUC').asFloat;
      folhavirtual.FieldbyName('TERC').asFloat := FieldbyName('TERC').asFloat;
      folhavirtual.FieldbyName('FGTS').asFloat := FieldbyName('FGTS').asFloat;
      folhavirtual.FieldbyName('DECIMO').asFloat :=
        FieldbyName('DECIMO').asFloat;
      folhavirtual.FieldbyName('FERIAS').asFloat :=
        FieldbyName('FERIAS').asFloat;
      folhavirtual.FieldbyName('VLR_HXA').asFloat := FieldbyName('VLR_HXA')
        .asFloat; //
      folhavirtual.FieldbyName('HX').asFloat := FieldbyName('HX').asFloat; //
      folhavirtual.FieldbyName('VLR_HXN').asFloat := FieldbyName('VLR_HXN')
        .asFloat; //
      folhavirtual.FieldbyName('HXA').asFloat := FieldbyName('HXA').asFloat;
      //
      folhavirtual.FieldbyName('HXN').asFloat := FieldbyName('HXN').asFloat;
      //
      folhavirtual.FieldbyName('VLR_HXS').asFloat :=
        FieldbyName('VLR_HXS').asFloat;
      folhavirtual.FieldbyName('PERCCONF').asFloat :=
        FieldbyName('PERCCONF').asFloat;

      folhavirtual.FieldbyName('HORAS_DOM').asFloat :=
        FieldbyName('HORAS_DOM').asFloat;

      folhavirtual.FieldbyName('HORAS_FER').asFloat :=
        FieldbyName('HORAS_FER').asFloat;

      folhavirtual.FieldbyName('VLR_DOM').asFloat :=
        FieldbyName('VLR_DOM').asFloat;

      folhavirtual.FieldbyName('VLR_FER').asFloat :=
        FieldbyName('VLR_FER').asFloat;

      folhavirtual.FieldbyName('TXINSS').asFloat :=
        FieldbyName('TXINSS').asFloat;

      folhavirtual.FieldbyName('BASEIRF').asFloat :=
        (FieldbyName('SALARIO').asFloat + FieldbyName('VLR_HXA').asFloat +
        FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat) -
        FieldbyName('INSS').asFloat;
      folhavirtual.FieldbyName('BASEIRF').asFloat := FieldbyName('BASEIRF')
        .asFloat - FieldbyName('IRFONTE').asFloat;
      if folhavirtual.FieldbyName('BASEIRF').asFloat < 0 then
        folhavirtual.FieldbyName('BASEIRF').asFloat := 0;

      folhavirtual.FieldbyName('SALARIOATUAL').asFloat :=
        FieldbyName('SALARIOATUAL').asFloat;

      folhavirtual.FieldbyName('DATA').asDateTime := dtCheque.Date;
      folhavirtual.FieldbyName('SALLIQ').asFloat := FieldbyName('SALARIO')
        .asFloat + FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA')
        .asFloat + FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS')
        .asFloat + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
        folhavirtual.FieldbyName('ADIANT').asFloat - folhavirtual.FieldbyName
        ('IRFONTE').asFloat;

      if cbImposto.Checked then
      begin

        folhavirtual.FieldbyName('ISIND').asFloat := ptround(tsalbase / 30, 2);

        if (folhavirtual.FieldbyName('SALLIQ').asFloat <
          folhavirtual.FieldbyName('ISIND').asFloat) then
        begin

          folhavirtual.FieldbyName('ISIND').asFloat := 0;

        end;
      end;
      folhavirtual.FieldbyName('PONTO').asString :=
        FieldbyName('PONTO').asString;
      folhavirtual.Post;
      // end;
      next;
    end;
  end;
  folhavirtual.Filtered := false;
  datastring := oPesquisa.Criterio['Geral'].dumpAdoFilter;
end;

procedure TFrmRelCLT.FiltroAdiant;
var
  i, j, ind, z: integer;
  tret: Boolean;
  tultatual: TDateTime;
  oReg: TRegRelatorio;
  totliq, totbruto, tvlrBruto, tbbValor, totinss, tinss: double;
  BMark: TBookMark;
  tindexName: string;
  tactive: Boolean;
  BMark2: TBookMark;
  tindexName2: string;
  tactive2: Boolean;

  sqlstring, str, strgroup: string;
  adocltfolhaponto: TAdoDAtaSet;
begin

  with oRegTotais do
  begin
    SALARIO := 0; //
    GRATIF := 0;
    INSS := 0; //
    SALFAM := 0; //
    EDUC := 0; //
    TERC := 0; //
    FGTS := 0; //
    DECIMO := 0; // + fgts_dec
    FERIAS := 0; // + fgts_fe
    VLR_HXA := 0; //
    HX := 0; //
    VLR_HXN := 0; //
    HXA := 0; //
    HXN := 0; //
    VLR_HXS := 0; // mlsa
    ADIANT := 0;
  end;
  ListaServico.Clear;

  str := 'SELECT   CLTADIAN.trab, CLTCAD.GLECAD, CLTCAD.nomecad, ' +
    'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP,'
    + 'CLTCAD.SALBASE, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria, CLTCAD.MENSALISTA,CLTCAD.SETOR, '
    + 'SUM(CLTADIAN.Adiant) AS Adiant ' + ' FROM            CLTADIAN, CLTCAD ' +
    ' WHERE        CLTADIAN.trab = CLTCAD.codcad AND (substr(dtos(CLTADIAN.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')' +
    ' AND  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI < CTOD(''' + formatdatetime('mm/dd/yyyy', fim) + ''') ) ';

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup :=
    ' GROUP BY CLTADIAN.trab, CLTCAD.glecad,CLTCAD.nomecad, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE,CLTCAD.SETOR, '
    + 'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP';

  // if rbOrdem.itemindex = 1 then
  // strgroup := strgroup + ' ORDER BY CLTCAD.SETOR,CLTCAD.NOMECAD ' //
  // else if rbOrdem.itemindex = 2 then
  // strgroup := strgroup + ' ORDER BY NOMECAD '; //

  sqlstring := ' AND (TIPO = ''D'') ';
  datastring := '';
  { datastring := oPesquisa.Criterio['Geral'].dump;
    if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring; }

  str := str + sqlstring + strgroup;

  adocltadian := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltadian);

  str := 'SELECT   CLTADIAN.trab, CLTADIAN.ponto ' +
    ' FROM    CLTADIAN, CLTCAD ' +
    ' WHERE    CLTADIAN.trab = CLTCAD.codcad  AND (alltrim(CLTADIAN.ponto) <> '''') '
    + ' AND (substr(dtos(CLTADIAN.data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''')' +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  // strgroup :=' ORDER BY glecad1,CLTADIAN.trab ';
  str := str + sqlstring;

  adocltfolhaponto := TAdoDAtaSet.Create(self);
  adocltfolhaponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltfolhaponto);
  folhavirtual.Destroy;
  folhavirtual := ConstruaFolhaVirtual(adocltcadPadrao);

  with adocltadian do
  begin
    first;

    while not Eof do
    begin

      if FieldbyName('ADIANT').asFloat = 0 then
      begin
        next;
        continue;
      end;
      // colocar o filtro aqui

      folhavirtual.Filter := 'COD = ''' + FieldbyName('TRAB').asString + '''';
      folhavirtual.Filtered := true;
      if folhavirtual.RecordCount = 0 then
      begin
        folhavirtual.Insert;
        folhavirtual.FieldbyName('NOME').asString :=
          FieldbyName('NOMECAD').asString;
        folhavirtual.FieldbyName('COD').asString := FieldbyName('TRAB')
          .asString;
        folhavirtual.FieldbyName('setor').asString :=
          FieldbyName('setor').asString;
        folhavirtual.FieldbyName('centro').asString :=
          FieldbyName('glecad').asString;
        folhavirtual.FieldbyName('CBO').asFloat := FieldbyName('CBO').asFloat;

        folhavirtual.FieldbyName('CATEGORIA').asString :=
          FieldbyName('CATEGORIA').asString;

        folhavirtual.FieldbyName('CONTA1').asString :=
          FieldbyName('CONTA1').asString;
        folhavirtual.FieldbyName('BANCO1').asString :=
          FieldbyName('BANCO1').asString;
        folhavirtual.FieldbyName('AGENCIA1').asString :=
          FieldbyName('AGENCIA1').asString;
        folhavirtual.FieldbyName('CPF').asString := FieldbyName('CPF').asString;
        folhavirtual.FieldbyName('END_RUA').asString :=
          FieldbyName('END_RUA').asString;
        folhavirtual.FieldbyName('END_CID').asString :=
          FieldbyName('END_CID').asString;
        folhavirtual.FieldbyName('END_UF').asString :=
          FieldbyName('END_UF').asString;
        folhavirtual.FieldbyName('END_CEP').asString :=
          FieldbyName('END_CEP').asString;
        folhavirtual.FieldbyName('MENSALISTA').asString :=
          FieldbyName('MENSALISTA').asString;
        folhavirtual.FieldbyName('SALARIO').asFloat :=
          FieldbyName('ADIANT').asFloat;
        folhavirtual.FieldbyName('SALLIQ').asFloat :=
          FieldbyName('ADIANT').asFloat;

        folhavirtual.FieldbyName('DATA').asDateTime := dtCheque.Date;
        adocltfolhaponto.Filter := ' (TRAB = ''' + FieldbyName('TRAB')
          .asString + ''')';

        adocltfolhaponto.Filtered := true;
        if adocltfolhaponto.RecordCount > 0 then
        begin
          folhavirtual.FieldbyName('PONTO').asString :=
            adocltfolhaponto.FieldbyName('PONTO').asString;
        end;

        folhavirtual.Post;
      end;

      next;
    end;

  end;
  folhavirtual.Filtered := false;
  datastring := oPesquisa.Criterio['Geral'].dumpAdoFilter;
end;

procedure TFrmRelCLT.sbConsultaClick(Sender: TObject);
var

  vCursor: TCursor;

  Ano, Mes, Dia: word;
  // ofolhaatualserver : TAtualizaFolha;
  // ClassTeste : TServerMethods1Client;
  // resultado :  TJSONArray;
  i: integer;
begin
  oBanco.otable.DisableControls;
  eCheque := false;
  ListaServico.Clear;
  vCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;
  DecodeDate(dtData1.DateTime, Ano, Mes, Dia);

  inicio := EncodeDate(Ano, Mes, 1);
  fim := UltimodiaMes(dtData1.DateTime);

  if (not dmadofinan.UD_APIMODO) then
  begin

    if (rbRelatorio.itemindex = 1) then
      oAtualFolha.Tipo := 'A'
    else
      oAtualFolha.Tipo := ''; // para adiantamento 'A';

    if (dataUltAtual = 0) or (trunc(dataUltAtual) <> trunc(dtData1.DateTime)) or
      (tipoUltAtual <> oAtualFolha.Tipo) then
    begin
      oAtualFolha.inicio := EncodeDate(Ano, Mes, 1);
      oAtualFolha.fim := UltimodiaMes(dtData1.DateTime);
      inicio := EncodeDate(Ano, Mes, 1);
      fim := UltimodiaMes(dtData1.DateTime);
      oAtualFolha.DataDigitada := dtData1.DateTime;

      oAtualFolha.salmin := oAtualFolha.Valor_SalMin(fim);
      oAtualFolha.FGTS := oAtualFolha.Valor_TaxaFGts(fim);

    end;
  end;
  // 7
  if dmadofinan.UD_APIMODO then
  begin
    if (rbRelatorio.itemindex = 0) then
      APIFiltroMensal
    else if (rbRelatorio.itemindex = 1) then
      ShowMessage('Não Implementado para Banco SQL SERVER')
    else
      exit;
  end
  else
  begin
    if (rbRelatorio.itemindex = 0) then
      FiltroMensal
    else if (rbRelatorio.itemindex = 1) then
      FiltroAdiant
    else
      exit;

  end;
  Screen.cursor := vCursor;

  // if (ListaServico.Count > 0) then

  if folhavirtual.RecordCount > 0 then

  begin
    MonteStringGrid;

    sgRelatorio.SetFocus;
  end
  else
  begin
    sgRelatorio.RowCount := 0;
    ShowMessage('Sem Lançamentos! Atualize!');
  end;
  oBanco.otable.EnableControls;
end;

procedure TFrmRelCLT.MonteGrids;
begin
  //
  with oBanco do
  begin

    Campos.Clear;
    Campos.AddValores('COD', 'Codigo', 6, false, 0);
    Campos.AddValores('NOME', 'Nome Trabalhador', 55, false, 0);
    Campos.AddValores('SETOR', 'Peq.Emp.', 6, false, 0);
    Campos.AddValores('CENTRO', 'C.R.', 6, false, 0);

    Campos.Add('');
    Campos.Campo[Campos.Count - 1] := 'BANCO1';
    Campos.Cabecalho[Campos.Count - 1] := 'BCO';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('');
    Campos.Campo[Campos.Count - 1] := 'AGENCIA1';
    Campos.Cabecalho[Campos.Count - 1] := 'AGENCIA';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('');
    Campos.Campo[Campos.Count - 1] := 'CONTA1';
    Campos.Cabecalho[Campos.Count - 1] := 'C/C.';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.AddValores('SALLIQ', 'Salario Liq.', 12, true, 0);

  end;

end;

procedure TFrmRelCLT.MonteStringGrid;
var
  i, ind, ind1, colunas, linhas, j: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  col_fixas: integer;
  oReg: TRegRelatorio;

  oCOD: TRegCOD;
  oNumMod: TRegNumMod;
  oCodSer: TRegCodSer;
  // oServ: TREgServico;
  indnum, indser: integer;
  totais: array [1 .. 7] of double;
  Dia, Mes, Ano: word;
  ntrab, salario_adiant: integer;
  Ponto1: array [1 .. 16] of string;
  ponto2: array [1 .. 16] of string;
  z: integer;
begin

  LimiteTrab := 16;

  pnString.Visible := true;

  col_fixas := 1;

  if (rbRelatorio.itemindex = 1) then
  begin
    DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
    salario_adiant := Cod_A + Dia + 1;
  end;

  if (rbRelatorio.itemindex = 1) then
  begin
    DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
  end;

  with sgRelatorio do
  begin
    enabled := false;
    Visible := false;
    Width := 20;
    SBCabecalho.Visible := false;
    SBCabecalho.Width := 0;
    SBCabecalho.Panels.Items[0].Width := 0;

    SBCabecalho.Panels.Items[1].Width := 0;

    SBCabecalho.Left := Left;

    sbTotais.Top := (pnString.Height - sbTotais.Height - 12);
    sbTotais.Visible := false;
    ponto := GetAveCharSize(Canvas);
    ponto.X := ponto.X + 1;
    // + 3;  // fica melhor para imprimir e pior para visualizar
    for ind1 := 0 to RowCount - 1 do
      Rows[ind1].Clear;
    for ind1 := 0 to ColCount - 1 do
      Cols[ind1].Clear;
    RowCount := 2;
    FixedRows := 1;
    FixedCols := 1;

    // tam da coluna fixa
    ColWidths[0] := ponto.X + 5;
    // Montagem do cabecário de 2 linhas
    // ind2
    colunas := 1;
    linhas := 0;
    folhavirtual.Filtered := false;
    folhavirtual.Filter := '';

    if (rbMensalistas.itemindex = 1) then
      folhavirtual.Filter := ' (MENSALISTA = ''X'') '
    else if (rbMensalistas.itemindex = 0) then
      folhavirtual.Filter := ' (MENSALISTA <> ''X'') ';

    if (rgConta.itemindex = 1) then
    begin
      if (folhavirtual.Filter <> '') then
        folhavirtual.Filter := folhavirtual.Filter + ' AND  (CONTA1 = '''') '
      else
        folhavirtual.Filter := ' (CONTA1 = '''') ';

    end
    else if (rgConta.itemindex = 0) then
    begin
      if (folhavirtual.Filter <> '') then
        folhavirtual.Filter := folhavirtual.Filter + ' AND  (CONTA1 <> '''') '
      else
        folhavirtual.Filter := ' (CONTA1 <> '''') ';

    end;
    datastring := oPesquisa.Criterio['Geral'].dumpAdoFilter;
    if datastring <> '' then
    begin
      if (folhavirtual.Filter <> '') then
        folhavirtual.Filter := oPesquisa.Criterio['Geral']
          .Rever_Or(folhavirtual.Filter, datastring);
      // else
      // folhavirtual.Filter := datastring;
    end;
    if folhavirtual.Filter <> '' then
      folhavirtual.Filtered := true;

    if rbOrdem.itemindex = 0 then
      folhavirtual.Sort := 'COD'
    else if rbOrdem.itemindex = 1 then
      folhavirtual.Sort := 'SETOR,NOME'
    else if rbOrdem.itemindex = 2 then
      folhavirtual.Sort := 'NOME';

    if (rbRelatorio.itemindex = 1) then
    begin
      ColCount := col_fixas + NOME_CLT + Dia + 2;

      Cells[colunas, linhas] := 'Nome ';
      ColWidths[colunas] := 40 * ponto.X;
      INC(colunas, 1);

      for j := 1 to Dia do
      begin
        Cells[colunas, linhas] := complete(inttostr(j), 2);
        ColWidths[colunas] := (2 * ponto.X);
        INC(colunas, 1);
      end;

      Cells[colunas, linhas] := completestring(Canvas, 'Vlr. Adiant.',
        ColWidths[colunas], false);
      ColWidths[colunas] := 10 * ponto.X;
      INC(colunas, 1);

      Cells[colunas, linhas] := completestring(Canvas, 'ASSINATURAS',
        ColWidths[colunas], false);
      ColWidths[colunas] := 80 * ponto.X;
      INC(colunas, 1);

      linhas := FixedRows;
      ntrab := 0;
      oRegTotais.SALARIO := 0;
      with folhavirtual do
      begin
        while not Eof do

        // for ind := 0 to ListaServico.Count - 1 do
        begin
          // oReg := TRegRelatorio(ListaServico.Objects[ind]);
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          // with oReg do
          // begin
          INC(ntrab, 1);
          if ntrab > 16 then
            ntrab := 1;

          Cells[NOME_CLT, linhas] := complete(inttostr(ntrab), 2) + '   ' +
            FieldbyName('NOME').asString;
          for i := 1 to 16 do
          begin
            Ponto1[i] := '  ';
            ponto2[i] := '  ';
          end;
          z := 0;
          j := 1;

          while z < length(folhavirtual.FieldbyName('PONTO').asString) do
          begin
            if z < 30 then
              Ponto1[j] := copy(folhavirtual.FieldbyName('PONTO').asString,
                (z + 1), 2)
            else
              ponto2[j] := copy(folhavirtual.FieldbyName('PONTO').asString,
                (z + 1), 2);
            INC(z, 2);
            if z = 30 then
              j := 1
            else
              INC(j, 1);
          end;

          for j := 1 to Dia do
          begin
            Cells[NOME_CLT + j, linhas] := Ponto1[j];
          end;
          Cells[NOME_CLT + Dia + 1, linhas] :=
            completestring(Canvas, floattostrf(FieldbyName('SALLIQ').asFloat,
            ffnumber, 10, 2), ColWidths[NOME_CLT + Dia + 1], false);

          oRegTotais.SALARIO := oRegTotais.SALARIO +
            FieldbyName('SALLIQ').asFloat;
          INC(linhas, 1);

          next;
        end;
      end;
      // coloca totais
      if (RowCount - 1) < linhas then
        RowCount := linhas + 1;

      with oRegTotais do
      begin
        Cells[Nome_A, linhas] := 'T O T A I S';

        Cells[NOME_CLT + Dia + 1, linhas] :=
          completestring(Canvas, floattostrf(SALARIO, ffnumber, 10, 2),
          ColWidths[NOME_CLT + Dia + 1], false);

      end;

      if ListaServico.Count > 0 then
        eCheque := true;
    end
    else if (rbRelatorio.itemindex = 0) then
    begin

      with oRegTotais do
      begin
        SALARIO := 0;
        VLR_HXA := 0;
        VLR_HXN := 0;
        VLR_HXS := 0;
        GRATIF := 0;
        SALFAM := 0;
        INSS := 0;
        IRFONTE := 0;
        ADIANT := 0;
        ISIND := 0;

      end;




      // if not cbImprimeFolha.Checked then

      ColCount := col_fixas + LIQUIDO_CLT + 1;
      if cbImposto.Checked then
        ColCount := ColCount + 1;

      if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
        ColCount := ColCount + 1;

      Cells[colunas, linhas] := 'N. Nome Trabalhador';
      // if not cbImprimeFolha.Checked then
      ColWidths[colunas] := 40 * ponto.X;
      // else
      // ColWidths[colunas] := 41 * ponto.x;
      INC(colunas, 1);

      // if not cbImprimeFolha.Checked then
      for j := 1 to 16 do
      begin
        ColWidths[colunas] := (3 * ponto.X) - 3;
        Cells[colunas, linhas] := complete(trim(inttostr(j)), 2);

        INC(colunas, 1);
      end;

      ColWidths[colunas] := 4 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Dias',
        ColWidths[colunas], true);

      INC(colunas, 1);

      ColWidths[colunas] := 10 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Total Salario',
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 8 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'H.Ext.',
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 8 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Gratf',
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 10 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Sal.Bruto',
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 8 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Sal.Fam.',
        ColWidths[colunas], false);
      INC(colunas, 1);

      ColWidths[colunas] := 8 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'INSS',
        ColWidths[colunas], false);
      INC(colunas, 1);

      if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
      begin
        ColWidths[colunas] := 8 * ponto.X;
        Cells[colunas, linhas] := completestring(Canvas, 'IRFONTE',
          ColWidths[colunas], false);
        INC(colunas, 1);
      end;

      ColWidths[colunas] := 10 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Adiantamento',
        ColWidths[colunas], false);
      INC(colunas, 1);

      if cbImposto.Checked then
      begin
        ColWidths[colunas] := 8 * ponto.X;
        Cells[colunas, linhas] := completestring(Canvas, 'I.Sind.',
          ColWidths[colunas], false);

        INC(colunas, 1);
      end;

      ColWidths[colunas] := 10 * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'Sal.Liquido',
        ColWidths[colunas], false);

      INC(colunas, 1);

      ColWidths[colunas] := (75 + 8) * ponto.X;
      Cells[colunas, linhas] := completestring(Canvas, 'ASSINATURAS',
        ColWidths[colunas], false);
      // if not cbImprimeFolha.Checked then

      // else
      // ColWidths[colunas] := 42* ponto.x;
      INC(colunas, 1);

      linhas := FixedRows;
      ntrab := 0;

      with folhavirtual do
      begin
        while not Eof do
        begin
          // oReg := TRegRelatorio(ListaServico.Objects[ind]);

          with oRegTotais do
          begin
            SALARIO := SALARIO + FieldbyName('SALARIO').asFloat;
            VLR_HXA := VLR_HXA + FieldbyName('VLR_HXA').asFloat;
            VLR_HXN := VLR_HXN + FieldbyName('VLR_HXN').asFloat;
            VLR_HXS := VLR_HXS + FieldbyName('VLR_HXS').asFloat;
            GRATIF := GRATIF + FieldbyName('GRATIF').asFloat;
            SALFAM := SALFAM + FieldbyName('SALFAM').asFloat;
            INSS := INSS + FieldbyName('INSS').asFloat;
            IRFONTE := IRFONTE + FieldbyName('IRFONTE').asFloat;
            ADIANT := ADIANT + FieldbyName('ADIANT').asFloat;
            // ISIND := ISIND + FieldbyName('ISIND').asFloat;

          end;

          if (RowCount) < linhas then
            RowCount := linhas + 1 + 1;

          INC(ntrab, 1);
          if ntrab > LimiteTrab then
            ntrab := 1;
          Cells[NOME_CLT, linhas] := complete(inttostr(ntrab), 2) + ' ' +
            FieldbyName('NOME').asString;
          Cells[COD_CLT, linhas + 1] := '     Cod.:' +
            FieldbyName('COD').asString;
          for i := 1 to 16 do
          begin
            Ponto1[i] := '  ';
            ponto2[i] := '  ';
          end;
          z := 0;
          j := 1;

          while z < length(folhavirtual.FieldbyName('PONTO').asString) do
          begin
            if z < 30 then
              Ponto1[j] := copy(folhavirtual.FieldbyName('PONTO').asString,
                (z + 1), 2)
            else
              ponto2[j] := copy(folhavirtual.FieldbyName('PONTO').asString,
                (z + 1), 2);
            INC(z, 2);
            if z = 30 then
              j := 1
            else
              INC(j, 1);
          end;

          for j := 1 to 16 do
          begin
            Cells[COD_CLT + j, linhas] := Ponto1[j];
            if SimbolosFolha.IndexOf(Ponto1[j]) <> -1 then
            begin
              SimbolosFolha.Add(Ponto1[j]);
            end;
          end;
          for j := 1 to 16 do
          begin
            Cells[COD_CLT + j, linhas + 1] := ponto2[j];
            if SimbolosFolha.IndexOf(ponto2[j]) <> -1 then
            begin
              SimbolosFolha.Add(ponto2[j]);
            end;
          end;

          Cells[NDIAS_CLT, linhas + 1] :=
            completestring(Canvas,
            floattostrf(ptround((FieldbyName('HX').asFloat / 8), 2), ffnumber,
            5, 1), ColWidths[NDIAS_CLT], false);

          Cells[TOTSAL_CLT, linhas + 1] :=
            completestring(Canvas, floattostrf(FieldbyName('SALARIO').asFloat,
            ffnumber, 10, 2), ColWidths[TOTSAL_CLT], false);
          Cells[TOTHORAS_CLT, linhas + 1] :=
            completestring(Canvas,
            floattostrf((FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
            .asFloat + FieldbyName('VLR_HXS').asFloat), ffnumber, 8, 2),
            ColWidths[TOTHORAS_CLT], false);
          Cells[GRATIF_CLT, linhas + 1] :=
            completestring(Canvas, floattostrf(FieldbyName('GRATIF').asFloat,
            ffnumber, 8, 2), ColWidths[GRATIF_CLT], false);
          Cells[SALBRUTO_CLT, linhas + 1] :=
            completestring(Canvas,
            floattostrf((FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF')
            .asFloat + FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
            .asFloat + FieldbyName('VLR_HXS').asFloat), ffnumber, 10, 2),
            ColWidths[SALBRUTO_CLT], false);

          Cells[SALFAM_CLT, linhas + 1] :=
            completestring(Canvas, floattostrf(FieldbyName('SALFAM').asFloat,
            ffnumber, 8, 2), ColWidths[SALFAM_CLT], false);
          Cells[INSS_CLT, linhas + 1] :=
            completestring(Canvas, floattostrf(FieldbyName('INSS').asFloat,
            ffnumber, 8, 2), ColWidths[INSS_CLT], false);
          // mensalistas ou todos
          if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
          begin
            Cells[INSS_CLT + 1, linhas + 1] :=
              completestring(Canvas, floattostrf(FieldbyName('IRFONTE').asFloat,
              ffnumber, 8, 2), ColWidths[INSS_CLT + 1], false);
            Cells[ADIANT_CLT + 1, linhas + 1] :=
              completestring(Canvas, floattostrf(FieldbyName('ADIANT').asFloat,
              ffnumber, 10, 2), ColWidths[ADIANT_CLT + 1], false);
            if cbImposto.Checked then
            begin
              if ((FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF')
                .asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('ADIANT').asFloat - FieldbyName('IRFONTE').asFloat)
                < FieldbyName('ISIND').asFloat) then
              begin
                edit;
                FieldbyName('ISIND').asFloat := 0;
                Post;
              end;
              Cells[ADIANT_CLT + 2, linhas + 1] :=
                completestring(Canvas, floattostrf(FieldbyName('ISIND').asFloat,
                ffnumber, 8, 2), ColWidths[ADIANT_CLT + 2], false);

              Cells[LIQUIDO_CLT + 2, linhas + 1] :=
                completestring(Canvas,
                floattostrf((FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('IRFONTE').asFloat - FieldbyName('ADIANT').asFloat -
                FieldbyName('ISIND').asFloat), ffnumber, 10, 2),
                ColWidths[LIQUIDO_CLT + 2], false);

              with oRegTotais do
                ISIND := ISIND + FieldbyName('ISIND').asFloat;
            end
            else
              Cells[LIQUIDO_CLT + 1, linhas + 1] :=
                completestring(Canvas,
                floattostrf((FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('IRFONTE').asFloat - FieldbyName('ADIANT').asFloat),
                ffnumber, 10, 2), ColWidths[LIQUIDO_CLT + 1], false);

          end
          else if (rbMensalistas.itemindex = 0) then
          begin
            Cells[ADIANT_CLT, linhas + 1] :=
              completestring(Canvas, floattostrf(FieldbyName('ADIANT').asFloat,
              ffnumber, 10, 2), ColWidths[ADIANT_CLT], false);
            if cbImposto.Checked then
            begin
              if ((FieldbyName('SALARIO').asFloat + FieldbyName('GRATIF')
                .asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('ADIANT').asFloat) < FieldbyName('ISIND').asFloat)
              then
              begin
                edit;
                FieldbyName('ISIND').asFloat := 0;
                Post;
              end;

              Cells[ADIANT_CLT + 1, linhas + 1] :=
                completestring(Canvas, floattostrf(FieldbyName('ISIND').asFloat,
                ffnumber, 8, 2), ColWidths[ADIANT_CLT + 1], false);

              Cells[LIQUIDO_CLT + 1, linhas + 1] :=
                completestring(Canvas,
                floattostrf((FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('ADIANT').asFloat - FieldbyName('ISIND').asFloat),
                ffnumber, 10, 2), ColWidths[LIQUIDO_CLT + 1], false);

              with oRegTotais do
                ISIND := ISIND + FieldbyName('ISIND').asFloat;
            end
            else
              Cells[LIQUIDO_CLT, linhas + 1] :=
                completestring(Canvas,
                floattostrf((FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat
                + FieldbyName('SALFAM').asFloat - FieldbyName('INSS').asFloat -
                FieldbyName('ADIANT').asFloat), ffnumber, 10, 2),
                ColWidths[LIQUIDO_CLT], false);
          end;

          INC(linhas, 2);
          next;
        end;

      end;
      // coloca totais

      if (RowCount - 1) < linhas then
        RowCount := linhas + 2;

      INC(linhas, 1);
      with oRegTotais do
      begin
        Cells[Nome_A, linhas] := 'T O T A I S';
        Cells[TOTSAL_CLT, linhas] := completestring(Canvas,
          floattostrf(SALARIO, ffnumber, 10, 2), ColWidths[TOTSAL_CLT], false);
        Cells[TOTHORAS_CLT, linhas] := completestring(Canvas,
          floattostrf((VLR_HXA + VLR_HXN + VLR_HXS), ffnumber, 8, 2),
          ColWidths[TOTHORAS_CLT], false);
        Cells[GRATIF_CLT, linhas] := completestring(Canvas,
          floattostrf((GRATIF), ffnumber, 8, 2), ColWidths[GRATIF_CLT], false);

        Cells[SALFAM_CLT, linhas] := completestring(Canvas,
          floattostrf(SALFAM, ffnumber, 8, 2), ColWidths[SALFAM_CLT], false);
        Cells[SALBRUTO_CLT, linhas] := completestring(Canvas,
          floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS),
          ffnumber, 10, 2), ColWidths[SALBRUTO_CLT], false);

        Cells[INSS_CLT, linhas] := completestring(Canvas,
          floattostrf(INSS, ffnumber, 8, 2), ColWidths[INSS_CLT], false);
        if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
        begin
          Cells[INSS_CLT + 1, linhas] :=
            completestring(Canvas, floattostrf(IRFONTE, ffnumber, 8, 2),
            ColWidths[INSS_CLT + 1], false);
          Cells[ADIANT_CLT + 1, linhas] :=
            completestring(Canvas, floattostrf(ADIANT, ffnumber, 10, 2),
            ColWidths[ADIANT_CLT + 1], false);
          if cbImposto.Checked then
          begin
            Cells[ADIANT_CLT + 2, linhas] :=
              completestring(Canvas, floattostrf(ISIND, ffnumber, 8, 2),
              ColWidths[ADIANT_CLT + 2], false);

            Cells[LIQUIDO_CLT + 2, linhas] :=
              completestring(Canvas,
              floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
              SALFAM - INSS - IRFONTE - ADIANT - ISIND), ffnumber, 10, 2),
              ColWidths[LIQUIDO_CLT + 2], false);

            // with oRegTotais do
            // ISIND := ISIND + ;

          end
          else
            Cells[LIQUIDO_CLT + 1, linhas] :=
              completestring(Canvas,
              floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
              SALFAM - INSS - IRFONTE - ADIANT), ffnumber, 10, 2),
              ColWidths[LIQUIDO_CLT + 1], false);
        end
        else
        begin

          Cells[ADIANT_CLT, linhas] := completestring(Canvas,
            floattostrf(ADIANT, ffnumber, 10, 2), ColWidths[ADIANT_CLT], false);

          if cbImposto.Checked then
          begin
            Cells[ADIANT_CLT + 1, linhas] :=
              completestring(Canvas, floattostrf(ISIND, ffnumber, 8, 2),
              ColWidths[ADIANT_CLT + 1], false);
            Cells[LIQUIDO_CLT + 1, linhas] :=
              completestring(Canvas,
              floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
              SALFAM - INSS - ADIANT - ISIND), ffnumber, 10, 2),
              ColWidths[LIQUIDO_CLT + 1], false);
          end
          else
          begin
            Cells[LIQUIDO_CLT, linhas] :=
              completestring(Canvas,
              floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
              SALFAM - INSS - ADIANT), ffnumber, 10, 2),
              ColWidths[LIQUIDO_CLT], false);
          end;
        end;
      end;
      // if ListaServico.Count > 0 then
      // eCheque := true;
    end;

    Width := 20;
    Height := DefaultRowHeight * RowCount;

    for i := 0 to (ColCount - 1) do
    begin
      Width := Width + ColWidths[i] + 1;
    end;
    enabled := true;
    Visible := true;

  end;

  oBanco.Campos.Total[0] := oRegTotais.SALLIQ;
  oBanco.otable := folhavirtual;
  dsBanco.DataSet := oBanco.otable;
  oBanco.dbGrid.DataSource := dsBanco;
  DBGBanco.DataSource := dsBanco;
  oBanco.ConfigureDBGrid;

  oBanco.otable.EnableControls;
  oBanco.ColocaTotal;
  sbExportaBB.Visible := true;
  sbDigital.Visible := true;
  sbImprime.Visible := true;
  if (rbRelatorio.itemindex = 0) then
    sbExcel.Visible := true;
  sbFinan.Visible := true;
  Screen.cursor := velhoCursor;
end;

function TFrmRelCLT.VlrAdiant(tcod: string; tdata: TDateTime): double;
var
  str, sqlstring: string;
  adocltadian: TAdoDAtaSet;
begin
  adocltadian := TAdoDAtaSet.Create(self);
  result := 0;
  sqlstring := '(TRAB = ''' + tcod + ''')' + 'AND (TIPO = ''D'')' +
    ' AND   substr(dtos(data), 1, 6) = ''' + formatdatetime('yyyymm',
    tdata) + '''';
  str := 'Select * from CLTADIAN where ' + sqlstring + '';

  adocltadian := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltadian);

  with adocltadian do
  begin
    if active = false then
      active := true;
    first;
    while not Eof do
    begin
      result := result + FieldbyName('ADIANT').asFloat;
      next;
    end;
  end;
  adocltadian.Destroy;

end;

procedure TFrmRelCLT.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Geral'] = nil then
    exit;

  with oPesquisa.Pagina['Geral'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).Parent := self;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TFrmRelCLT.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin
  // sgRelatorio.Visible := false;
  sbLimpaFiltro.Click;
  oPesquisa.LimpaPaginas;
  cbTransferencia.itemindex := -1;

  // if rbRelatorio.itemindex = 0 then
  // begin
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  MaskEdit1.OnExit := SaidoFiltro;

  oPesquisa.linhas.Add('NOME');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Nome TRabalhador:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;
  // MaskEdit2.OnExit := SaidoFiltro;

  oPesquisa.linhas.Add('COD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Trabalhador:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  // MaskEdit3.OnExit := SaidoFiltro;
  { end
    else
    begin
    oPesquisa.linhas.Add('SETOR');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

    oPesquisa.linhas.Add('CENTRO');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

    oPesquisa.linhas.Add('TRAB');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Trabalhador:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

    end;
  }
  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;
  oPesquisa.OnExit := SaidoFiltro;

end;

procedure TFrmRelCLT.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmRelCLT.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  Action := caFree;

end;

procedure TFrmRelCLT.sbRecalculaClick(Sender: TObject);

begin
  Recalcula := true;
  sbConsulta.Click;
end;

procedure TFrmRelCLT.sbImprimeClick(Sender: TObject);

  function ColunaValida(A: array of integer; numero: integer): Boolean;
  var
    i: integer;
  begin
    result := false;
    for i := 0 to High(A) do
      if A[i] = numero then
      begin
        result := true;
        break;
      end;

  end;

var

  ColunasDouble: Array [0 .. 12] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, Tamanho: integer;
  ponto: Tpoint;

begin
{$IFNDEF QR}
  if rbRelatorio.itemindex = 0 then
  begin

    ImprimeCompactFolhaCLT;
    exit;
  end;

  if rbRelatorio.itemindex = 1 then
  begin
    ImprimeCompactFolhaAdiant;
    exit;
  end;

  tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
{$IFNDEF MLSA}
  tempresa := '';
{$ENDIF}
  for i := 0 to 12 do
    ColunasDouble[i] := -2;

  if rbRelatorio.itemindex = 0 then
  begin
    for i := 2 to 11 do
      ColunasDouble[i] := i;
  end
  else
  begin
    ColunasDouble[0] := 3;
    ColunasDouble[1] := 4;
    ColunasDouble[2] := 7;
  end;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;

  Application.CreateForm(TFrmQrGeral, FrmQrGeral);

  with FrmQrGeral do
  begin
    qrLbEmpresa.Caption := tempresa;

    try
      QrLbRelatorio.Caption := 'RELATORIO PAGAMENTOS TRABALHADORES' +
        '(Regime CLT) em ' + DataExtendida(dtData1.Date);
    except
      raise;
    end;

    ponto := GetAveCharSize(sgRelatorio.Canvas);
    QuickRep1.Font.Assign(sgRelatorio.Font);
    for z := 1 TO sgRelatorio.ColCount - 1 do
      posicao_inicial := (posicao_inicial + sgRelatorio.ColWidths[z] + 1);

    i := 0;
    while i < QRStrings.ControlCount do
    begin
      if ((copy(QRStrings.Controls[i].Name, 1, 3) = 'Exp') or
        (copy(QRStrings.Controls[i].Name, 1, 3) = 'Lab') or
        (copy(QRStrings.Controls[i].Name, 1, 5) = 'SVert')) then
        TQRExpr(QRStrings.Controls[i]).Free
      else
        INC(i, 1);
    end;
    i := 0;
    while i < QRColuna.ControlCount do
    begin
      if ((copy(QRColuna.Controls[i].Name, 1, 4) = 'CExp') or
        (copy(QRColuna.Controls[i].Name, 1, 4) = 'CLab') or
        (copy(QRColuna.Controls[i].Name, 1, 3) = 'Cab') or
        (copy(QRColuna.Controls[i].Name, 1, 5) = 'CVert')) then
        TQRExpr(QRColuna.Controls[i]).Free
      else
        INC(i, 1);
    end;

    tamanholabel := 17;

    //
    QRColuna.Height := (tamanholabel * 2) + 3;

    i := 1;
    posicao := 0;
    // shape
    j := 0;
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j);
      Left := posicao;
      Top := 2 + tamanholabel;
      Height := tamanholabel;
      Width := 1;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRLabel.Create(FrmQrGeral) do
      begin
        name := 'CLab' + inttostr(j);
        Left := posicao;
        Top := 2 + tamanholabel;
        Height := tamanholabel;
        Width := sgRelatorio.ColWidths[j];
        Parent := QRColuna;
        Caption := trim(sgRelatorio.Cells[j, 0]);
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // sgRelatorio.ColWidths[j]; // + (incremento div 2);
      with TQRShape.Create(FrmQrGeral) do
      begin
        name := 'CVert' + inttostr(j);
        Left := posicao;
        Top := 2 + tamanholabel;
        Height := tamanholabel;
        Width := 1;
        Parent := QRColuna;
        Pen.Style := psDot;
      end;
    end;

    posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j + 1);
      Left := 0;
      Top := QRColuna.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;
    // traço vertical de cima
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'CVert' + inttostr(j + 2);
      Left := 0;
      Top := 1 + tamanholabel;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    i := 1;
    posicao := 0;
    j := 0;
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'SVert' + inttostr(j);
      Left := posicao;
      Top := 0;
      Height := QRStrings.Height - 1;
      Width := 1;
      Parent := QRStrings;
      Pen.Style := psDot;
    end;

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRExpr.Create(FrmQrGeral) do
      begin
        name := 'Expr' + inttostr(j);
        Left := posicao;
        Top := 0;
        Height := QRStrings.Height - 1;
        Width := sgRelatorio.ColWidths[j];
        Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
          inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';
        // QrCabecalho.Expression := 'copy(QRStrings,'+inttostr(i)+','+inttostr(sgRelatorio.ColWidths[j] div 6)+ ')';
        i := i + (sgRelatorio.ColWidths[j] div ponto.X);
        Parent := QRStrings;
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // + (incremento div 2);
      with TQRShape.Create(FrmQrGeral) do
      begin
        name := 'SVert' + inttostr(j);
        Left := posicao;
        Top := 0;
        Height := QRStrings.Height - 1;
        Width := 1;
        Parent := QRStrings;
        Pen.Style := psDot;
      end;
    end;

    posicao := posicao + 1;

    // horizontal
    with TQRShape.Create(FrmQrGeral) do
    begin
      name := 'SVert' + inttostr(j + 1);
      Left := 0;
      Top := QRStrings.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRStrings;
      Pen.Style := psDot;
    end;

    // carrega lista
    QRStrings.Items.Clear;

    for i := 1 to sgRelatorio.RowCount - 1 do
    begin
      tlinha := '';
      for j := 1 to sgRelatorio.ColCount - 1 do
      begin
        tcampo := trim(sgRelatorio.Cells[j, i]);
        if not ColunaValida(ColunasDouble, j) then // valores numéricos
        begin
          if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X)) then
            tcampo := copy(tcampo, 1, (sgRelatorio.ColWidths[j] div ponto.X))
          else
            while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.X)) do
              tcampo := tcampo + ' ';
        end
        else
          while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.X)) do
            tcampo := ' ' + tcampo;
        tlinha := tlinha + tcampo;
      end;
      if tlinha <> '' then
        QRStrings.Items.Add(tlinha);
    end;
    QuickRep1.Page.Orientation := poLandsCAPE;
    QuickRep1.Preview;
  end;

  FrmQrGeral.Destroy;
{$ENDIF}
end;

procedure TFrmRelCLT.rbMensalistasClick(Sender: TObject);
begin
  if sgRelatorio.Visible and
    (folhavirtual.Filtered or (folhavirtual.RecordCount > 0)) then
    MonteStringGrid;

end;

procedure TFrmRelCLT.rbOrdemClick(Sender: TObject);
begin
  if sgRelatorio.Visible and
    (folhavirtual.Filtered or (folhavirtual.RecordCount > 0)) then
    MonteStringGrid;

end;

procedure TFrmRelCLT.rbRelatorioClick(Sender: TObject);
var
  aa, mm, dd: word;
begin
  sgRelatorio.Visible := false;

  sbExportaBB.Visible := false;
  sbDigital.Visible := false;
  sbImprime.Visible := false;
  sbExcel.Visible := false;
  sbFinan.Visible := false;
  // cbImposto.Visible := true;
  with Sender as TRadioGroup do
  begin
    if (itemindex = 0) then
    begin
      // sbExcel.Visible := true;
      // rbOrdem.Visible := true;
      cbImposto.Visible := true;
    end
    else
    begin
      cbImposto.Visible := false;
      // sbExcel.Visible := false;
    end;

    // chekMensalista.Visible := true;
    // ckTodos.Visible := true;
    // cbImposto.Visible := true;

  end;
end;

procedure TFrmRelCLT.SaidoFiltro(Sender: TObject);
var
  ostring: string;
begin
  if not sgRelatorio.Visible then
    exit;

  ostring := oPesquisa.Criterio['Geral'].dumpAdoFilter;

  if datastring <> ostring then
  begin
    datastring := ostring;
    MonteStringGrid;
  end;

end;

{ procedure TFrmRelCLT.SBchequeClick(Sender: TObject);
  begin
  Application.CreateForm(TFrmEscolhaBco, FrmEscolhaBco);
  if (rbRelatorio.itemindex = 0) then
  FrmEscolhaBco.par := true
  else
  FrmEscolhaBco.par := false;
  FrmEscolhaBco.sgCheque := sgRelatorio;
  FrmEscolhaBco.ShowModal;
  FrmEscolhaBco.Refresh;
  FrmEscolhaBco.Destroy;
  end;

  procedure TFrmRelCLT.sbReciboClick(Sender: TObject);
  begin
  Application.CreateForm(TfrmImpRecibo, frmImpRecibo);
  frmImpRecibo.SgRecibo := sgRelatorio;
  frmImpRecibo.TipoRecibo := 2;
  frmImpRecibo.CbTipo.Visible := false;
  frmImpRecibo.ShowModal;
  frmImpRecibo.CbTipo.Visible := true;
  frmImpRecibo.Destroy;

  end;
}
procedure TFrmRelCLT.sgRelatorioEnter(Sender: TObject);
begin
  if eCheque then
  begin
    // SBcheque.Visible := true;
    // sbRecibo.Visible := true;
    // sbImprime.enabled := true;
    // SBExporta.Visible := true;
    // sbDigital.Visible := true;
    { if cbImprimeFolha.Checked then
      begin
      //
      // sbExcel.Visible := false;
      end
      else
      begin
      // sbDigital.Visible := false;
      // sbExcel.Visible := true;
      end;
    }
    { if (rbRelatorio.ItemIndex = 3) or (rbRelatorio.ItemIndex = 4) then
      begin
      cbImprimeFolha.Visible := true;
      //      cbImprimeFolha.Checked := true;
      end
      else
      cbImprimeFolha.Visible := false; }
  end;

end;

procedure TFrmRelCLT.sgRelatorioExit(Sender: TObject);
begin
  // sbDigital.Visible := false;
  {
    SBcheque.Visible := false;
    sbRecibo.Visible := false;
    sbImprime.enabled := false;

    SBExporta.Visible := false;
    sbExcel.Visible := false; }

end;

procedure TFrmRelCLT.ImprimeCompactFolhaCLT;
var

  ColunasDouble: Array [18 .. 27] of integer;
  ColunasTamanho: Array [1 .. 30] of integer;
  ColunasDigito: Array [1 .. 30] of integer;

  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa, tfazenda: string;

  posicao, tamanholabel, posicao_inicial, Tamanho: integer;
  ponto: Tpoint;
  Dia: integer;
  ultimodia: integer;
  aa, mm, dd: word;
  multi, TampageOrig: double;
  inicio: TDate;
begin
  for i := 18 to 27 do
    ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tfazenda := 'Geral';

  tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
    begin
      if NumLinhas > 0 then
        if Checked[0] and (variavel[0, 0] <> '') then
        begin
          tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
          tfazenda := SetorDesc(copy(variavel[0, 0], 1, 2));
        end;

    end;


  // tempresa :='M.Libânio Agrícola S.A.';
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
{$IFNDEF MLSA}
  tempresa := '';

{$ENDIF}
  if rbRelatorio.itemindex = 0 then
  begin
    for i := 18 to (25 + 1) do
      ColunasDouble[i] := i;
    if cbImposto.Checked then
      ColunasDouble[26 + 1] := 26 + 1;

  end
  else if cbImposto.Checked then
    ColunasDouble[26] := 26;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;

{$IFNDEF QR}
  Application.CreateForm(TFrmQrCLTCOMPACT, FrmQrCLTCOMPACT);
  // FrmQrCLTCOMPACT.QuickRep1.Margins.Left := 3;

  with FrmQrCLTCOMPACT do
  begin

    qrLbEmpresa.Caption := tempresa;

    QRFazenda.Caption := tfazenda;

    QrLbRelatorio.Caption := 'FOLHA DE PAGAMENTO de ' +
      formatdatetime('dd/mm/yyyy', inicio) + ' a ' +
      formatdatetime('dd/mm/yyyy', dtData1.Date);

    ponto := GetAveCharSize(sgRelatorio.Canvas);

    for z := 1 TO sgRelatorio.ColCount - 1 do
    begin
      ColunasDigito[z] := (sgRelatorio.ColWidths[z] div ponto.X);
      if (z = 1) then
        ColunasTamanho[z] := ColunasDigito[z] * 5
      else if (z > 1) and (z <= 17) then
        ColunasTamanho[z] := (ColunasDigito[z] * 4) + 1 // 1 = 2
      else if z = (sgRelatorio.ColCount - 1) then
        ColunasTamanho[z] := (ColunasDigito[z] * 3)
      else
        ColunasTamanho[z] := (ColunasDigito[z] * 5); // 5 = 6
    end;
    ponto.X := 2;

    for z := 1 TO sgRelatorio.ColCount - 1 do
      posicao_inicial := (posicao_inicial + ColunasTamanho[z] + 1);
    // )//sgRelatorio.ColWidths[z] + 1);

    TampageOrig := QuickRep1.Page.Width;
    multi := (QuickRep1.Width / QuickRep1.Page.Width);
    if ((posicao_inicial / multi) > QuickRep1.Page.Width) then
    begin
      QuickRep1.Page.Width := (posicao_inicial / multi) +
        QuickRep1.Page.LeftMargin + QuickRep1.Page.RightMargin;
      QuickRep1.Width := posicao_inicial + 60; //
    end;

    tamanholabel := 16;

    //
    QRColuna.Height := 2 * (tamanholabel) + 3;

    i := 1;
    posicao := 0;
    // shape
    j := 0;
    // cabeçalho
    // primeira linha cabeçalho
    Dia := 1;
    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRLabel.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptLabCLab' + inttostr(j);
        Left := posicao;
        Top := 1; // 2 + tamanholabel;
        Height := tamanholabel;
        Width := ColunasTamanho[j]; // sgRelatorio.ColWidths[j];
        autosize := false;
        Parent := QRColuna;
        // font.Size := QuickRep1.Font.size - 1;
        if (j > 1) and (j <= 16) then
        begin
          Font.Size := QRColuna.Font.Size - 2;
          if Dia <= ultimodia then
            Caption := complete(trim(inttostr(Dia)), 2)
          else
            Caption := '  ';
          INC(Dia, 1);
        end
        else
        begin
          Caption := '';
          if j = TOTSAL_CLT then
            Caption := 'Total';
          if j = TOTHORAS_CLT then
            Caption := 'Vlr.H.';
          if j = SALBRUTO_CLT then
            Caption := 'Salario';
          if j = SALFAM_CLT then
            Caption := 'Salario';
          if j = ADIANT_CLT then
            Caption := 'I.Renda';
          if cbImposto.Checked then
          begin
            if j = LIQUIDO_CLT + 1 then
              Caption := 'Salario';
          end
          else if j = LIQUIDO_CLT then
            Caption := 'Salario';

        end;

        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
      end;
      posicao := posicao + ColunasTamanho[j];
      if (j <> sgRelatorio.ColCount - 1) then
        with TQRShape.Create(FrmQrCLTCOMPACT) do
        begin
          name := 'ptShaCVert' + inttostr(j);
          Left := posicao;
          Top := 1; // 2+ tamanholabel;
          Height := tamanholabel;
          Width := 1;
          Pen.Style := psDot;
          Parent := QRColuna;
        end;
    end;

    posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaCVert' + inttostr(j + 1);
      Left := 0;
      Top := QRColuna.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    // 2. Linha cabecalho
    posicao := 0;
    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRLabel.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptLab2CLab' + inttostr(j);
        Left := posicao;
        Top := 2 + tamanholabel;
        Height := tamanholabel;
        autosize := false;
        Width := ColunasTamanho[j]; // sgRelatorio.ColWidths[j];
        Parent := QRColuna;
        // font.Size := QuickRep1.Font.size - 1;
        if (j > 1) and (j <= 17) then
        begin
          Font.Size := QRColuna.Font.Size - 2;
          if (Dia <= ultimodia) then
            Caption := complete(trim(inttostr(Dia)), 2)
          else
            Caption := '  ';

          INC(Dia, 1);
        end
        else
        begin
          Caption := trim(sgRelatorio.Cells[j, 0]);
          if j = TOTSAL_CLT then
            Caption := 'Salario';
          if j = TOTHORAS_CLT then
            Caption := 'Extras';
          if j = SALBRUTO_CLT then
            Caption := ' Bruto';
          if j = SALFAM_CLT then
            Caption := 'Família';
          if j = ADIANT_CLT then
            Caption := ' Fonte';

          if cbImposto.Checked then
          begin
            if j = ADIANT_CLT + 1 then
              Caption := 'I.Sind.';
            if j = LIQUIDO_CLT + 1 then
              Caption := 'Liquido';
          end
          else if j = LIQUIDO_CLT then
            Caption := 'Líquido';
        end;
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
      end;
      posicao := posicao + ColunasTamanho[j];
      // sgRelatorio.ColWidths[j];     //sgRelatorio.ColWidths[j]; // + (incremento div 2);
      if (j <> sgRelatorio.ColCount - 1) then
        with TQRShape.Create(FrmQrCLTCOMPACT) do
        begin
          name := 'ptSha2CVert' + inttostr(j);
          Left := posicao;
          Top := 2 + tamanholabel;
          Height := tamanholabel;
          Width := 1;
          Parent := QRColuna;
          Pen.Style := psDot;
        end;
    end;

    posicao := posicao + 1;
    // shape  -

    // traço vertical de cima
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaCVert' + inttostr(j + 2);
      Left := 0;
      Top := 1; // 1+tamanholabel;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    QRStrings.Height := (tamanholabel * 2) + 6;
    QrTotal.Height := tamanholabel + 6;
    // Strings
    i := 1;
    posicao := 0;
    j := 0;

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      if j >= TOTSAL_CLT then
      begin
        posicao := posicao + ponto.X + ColunasTamanho[j];
        // sgRelatorio.ColWidths[j]; // + (incremento div 2);
        if (j <> sgRelatorio.ColCount - 1) then
        begin
          with TQRShape.Create(FrmQrCLTCOMPACT) do
          begin
            name := 'ptShaSVert' + inttostr(j);
            Left := posicao;
            Top := 1;
            Height := tamanholabel + 2; // QRStrings.Height - 1;
            Width := 1;
            Parent := QRStrings;
            Pen.Style := psDot;
          end;

        end;
        continue;
      end;
      posicao := posicao + ponto.X;

      with TQRExpr.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptExpr' + inttostr(j);
        Left := posicao;
        Top := 2;
        Height := tamanholabel; // QRStrings.Height - 1;
        Width := ColunasTamanho[j]; // sgRelatorio.ColWidths[j];
        autosize := false;
        Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
          inttostr(ColunasDigito[j]) + ')';
        i := i + ColunasDigito[j];
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
        Parent := QRStrings;
        if (j > 1) and (j <= 17) then
          Font.Size := Font.Size - 3;
        if (j = 1) then
          Font.Size := Font.Size - 1;

      end;

      posicao := posicao + ColunasTamanho[j];
      // sgRelatorio.ColWidths[j]; // + (incremento div 2);
      if (j <> sgRelatorio.ColCount - 1) then
      begin
        with TQRShape.Create(FrmQrCLTCOMPACT) do
        begin
          name := 'ptShaSVert' + inttostr(j);
          Left := posicao;
          Top := 1;
          Height := tamanholabel + 2; // QRStrings.Height - 1;
          Width := 1;
          Parent := QRStrings;
          Pen.Style := psDot;
        end;

      end;
    end;

    posicao := 0;
    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;

      with TQRExpr.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptExpLIN2Expr' + inttostr(j);
        Left := posicao;
        Top := tamanholabel + 3;
        Height := tamanholabel; // QRStrings.Height - 1;
        Width := ColunasTamanho[j]; // sgRelatorio.ColWidths[j];
        Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
          inttostr(ColunasDigito[j]) + ')';
        i := i + ColunasDigito[j];
        autosize := false;
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
        Parent := QRStrings;
        if (j > 1) and (j <= 17) then
          Font.Size := Font.Size - 3;
        if (j = 1) then
          Font.Size := Font.Size - 1;
      end;
      posicao := posicao + ColunasTamanho[j]; // + (incremento div 2);
      if (j <> sgRelatorio.ColCount - 1) then
        with TQRShape.Create(FrmQrCLTCOMPACT) do
        begin
          name := 'ptShaLIN2SVert' + inttostr(j);
          Left := posicao;
          Top := tamanholabel + 3;
          Height := tamanholabel + 3; // QRStrings.Height - 1;
          Width := 1;
          Parent := QRStrings;
          Pen.Style := psDot;
        end;
    end;

    posicao := posicao + 1;

    // horizontal
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaSVert' + inttostr(j + 1);
      Left := 0;
      Top := QRStrings.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRStrings;
      Pen.Style := psDot;
    end;

    /// Linha de total
    i := 1;
    posicao := 0;

    posicao := 0;
    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      if (j > 1) and (j <= 17) then
      begin
        posicao := posicao + ColunasTamanho[j]; // + (incremento div 2);
        continue;
      end;
      with TQRLabel.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'pttotLIN2Expr' + inttostr(j);
        Left := posicao;
        Top := 3; // TamanhoLabel + 3+3+2 ;
        Height := tamanholabel; // QRStrings.Height - 1;
        Width := ColunasTamanho[j]; // sgRelatorio.ColWidths[j];
        Caption := sgRelatorio.Cells[j, sgRelatorio.RowCount - 1];
        // 'copy(QRStrings,'+inttostr(i)+','+inttostr(ColunasDigito[j])+ ')';
        autosize := false;
        if ColunaValida(ColunasDouble, j) then
          alignment := taRightJustify
        else
          alignment := taLeftJustify;
        Parent := QrTotal;
        if (j = 1) then
          Font.Size := Font.Size - 1
        else
          Font.Size := Font.Size - 2;
      end;
      posicao := posicao + ColunasTamanho[j]; // + (incremento div 2);
      if (j <> sgRelatorio.ColCount - 1) then
        with TQRShape.Create(FrmQrCLTCOMPACT) do
        begin
          name := 'ptTOTShaLIN2SVert' + inttostr(j);
          Left := posicao;
          Top := 1; // TamanhoLabel + 3;
          Height := tamanholabel + 3; // QRStrings.Height - 1;
          Width := 1;
          Parent := QrTotal;
          Pen.Style := psDot;
        end;
    end;

    posicao := posicao + 1;

    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'TOTptShaSVert' + inttostr(j + 1);
      Left := 0;
      Top := QrTotal.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QrTotal;
      Pen.Style := psDot;
    end;

    // carrega lista
    QRStrings.Items.Clear;

    tlinha := '';
    tcampo := '';
    for i := 1 to sgRelatorio.RowCount - 2 do
    begin

      if frac(i / 2) <> 0 then
        tlinha := '';
      for j := 1 to sgRelatorio.ColCount - 2 do
      begin
        if (frac(i / 2) <> 0) and (j >= TOTSAL_CLT) then
          break;
        tcampo := sgRelatorio.Cells[j, i];
        if not ColunaValida(ColunasDouble, j) then // valores numéricos
        begin

          tcampo := trim(tcampo);
          if (length(tcampo) > (ColunasDigito[j])) then
            tcampo := copy(tcampo, 1, (ColunasDigito[j]))
          else
            while (length(tcampo) < (ColunasDigito[j])) do
              tcampo := tcampo + ' ';
        end
        else
        begin
          tcampo := trim(tcampo);
          while (length(tcampo) < (ColunasDigito[j])) do
            tcampo := ' ' + tcampo;
        end;
        tlinha := tlinha + tcampo;
      end;
      if (frac(i / 2) = 0) and (tlinha <> '') then
        QRStrings.Items.Add(tlinha);

    end;

    /// Linha de total com outro formato

    QuickRep1.Preview;
  end;
  FrmQrCLTCOMPACT.Destroy;
{$ENDIF}
end;

{ procedure TFrmRelCLT.cbImprimeFolhaClick(Sender: TObject);
  begin
  if (Sender as TCheckBox).Checked then
  begin
  NDIAS_CLT := 2 + 16;
  TOTSAL_CLT := 3 + 16;
  TOTHORAS_CLT := 4 + 16;
  GRATIF_CLT := 5 + 16;
  SALBRUTO_CLT := 5 + 16 + 1;
  SALFAM_CLT := 6 + 16 + 1;
  INSS_CLT := 7 + 16 + 1;
  ADIANT_CLT := 8 + 16 + 1;
  LIQUIDO_CLT := 9 + 16 + 1;
  ASSINATURA := 10 + 16 + 1;
  end
  else
  begin

  NDIAS_CLT := 2 + 16;
  TOTSAL_CLT := 3 + 16;
  TOTHORAS_CLT := 4 + 16;
  GRATIF_CLT := 5 + 16;
  SALBRUTO_CLT := 5 + 16 + 1;
  SALFAM_CLT := 6 + 16 + 1;
  INSS_CLT := 7 + 16 + 1;
  ADIANT_CLT := 8 + 16 + 1;
  LIQUIDO_CLT := 9 + 16 + 1;
  ASSINATURA := 10 + 16 + 1;

  end;
  end;
}
procedure TFrmRelCLT.ImprimeCompactFolhaAdiant;

var

  ColunasDouble: Array [1 .. 25] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa, tfazenda: string;

  posicao, tamanholabel, posicao_inicial, Tamanho: integer;
  ponto: Tpoint;
  Dia: integer;
  ultimodia: integer;
  aa, mm, dd: word;
  multi, TampageOrig: double;
  inicio: TDate;
begin

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tfazenda := 'Geral';

  tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
    begin
      if NumLinhas > 0 then
        if Checked[0] and (variavel[0, 0] <> '') then
        begin
          tempresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libânio Agrícola S.A.';
          tfazenda := SetorDesc(copy(variavel[0, 0], 1, 2));
        end;

    end;

{$IFNDEF MLSA}
  tempresa := '';

{$ENDIF}
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
  for i := 1 to 25 do
    ColunasDouble[i] := -2;

  if Cod_A + dd > 20 then
    exit;
  ColunasDouble[Cod_A + dd] := Cod_A + dd;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;

{$IFNDEF QR}  //

  Application.CreateForm(TFrmQrCLTCOMPACT, FrmQrCLTCOMPACT);

  with FrmQrCLTCOMPACT do
  begin

    qrLbEmpresa.Caption := tempresa;

    QRFazenda.Caption := tfazenda;
    // QrLabelAviso.Caption := 'AVISO ';

    QrLbRelatorio.Caption := 'Adiantamento Quinzenal  ' +
      formatdatetime('dd/mm/yyyy', inicio) + ' a ' +
      formatdatetime('dd/mm/yyyy', dtData1.Date);

    ponto := GetAveCharSize(sgRelatorio.Canvas);
    // QuickRep1.Font.Assign(sgRelatorio.Font);

    for z := 1 TO sgRelatorio.ColCount - 1 do
      posicao_inicial := (posicao_inicial + sgRelatorio.ColWidths[z] + 1);

    TampageOrig := QuickRep1.Page.Width;
    multi := (QuickRep1.Width / QuickRep1.Page.Width);
    if ((posicao_inicial / multi) > QuickRep1.Page.Width) then
    begin
      // QuickRep1.Page.Orientation := poLandScape;
      QuickRep1.Page.Width := (posicao_inicial / multi) +
        QuickRep1.Page.LeftMargin + QuickRep1.Page.RightMargin;
      QuickRep1.Width := posicao_inicial + 60;
    end;


    // QuickRep1.Page.Length := Posicao_inicial + 30;

    tamanholabel := 31;

    //
    QRColuna.Height := (tamanholabel) + 3;

    i := 1;
    posicao := 0;
    // shape
    j := 0;
    // cabeçalho
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'PtShaCVert' + inttostr(j);
      Left := posicao;
      Top := 1;
      Height := tamanholabel;
      Width := 1;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    // primeira linha cabeçalho

    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRLabel.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptLabCLab' + inttostr(j);
        Left := posicao;
        Top := 2; // 2 + tamanholabel;
        Height := tamanholabel;
        Width := sgRelatorio.ColWidths[j];
        Parent := QRColuna;
        Caption := trim(sgRelatorio.Cells[j, 0]);
        { if colunaValida(ColunasDouble,j) then
          alignment := taRightJustify
          else
          alignment := taLeftJustify; }
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // sgRelatorio.ColWidths[j]; // + (incremento div 2);
      with TQRShape.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptShaCVert' + inttostr(j);
        Left := posicao;
        Top := 2; // 2+ tamanholabel;
        Height := tamanholabel;
        Width := 1;
        Parent := QRColuna;
        Pen.Style := psDot;
      end;
    end;

    posicao := posicao + 1;
    // shape  -
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaCVert' + inttostr(j + 1);
      Left := 0;
      Top := QRColuna.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    // traço vertical de cima
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaCVert' + inttostr(j + 2);
      Left := 0;
      Top := 1; // 1+tamanholabel;
      Height := 1;
      Width := posicao;
      Parent := QRColuna;
      Pen.Style := psDot;
    end;

    QRStrings.Height := (tamanholabel) + 6;
    // Strings
    i := 1;
    posicao := 0;
    j := 0;
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaSVert' + inttostr(j);
      Left := posicao;
      Top := 0;
      Height := QRStrings.Height - 1;
      Width := 1;
      Parent := QRStrings;
      Pen.Style := psDot;
    end;

    posicao := 0;
    for j := 1 to sgRelatorio.ColCount - 1 do
    begin
      posicao := posicao + ponto.X;
      with TQRExpr.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptExpLIN2Expr' + inttostr(j);
        Left := posicao;
        Top := 10;
        if j = Cod_A + dd then
          Top := 20;
        Height := tamanholabel; // QRStrings.Height - 1;
        Width := sgRelatorio.ColWidths[j];
        Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
          inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';
        i := i + (sgRelatorio.ColWidths[j] div ponto.X);
        Parent := QRStrings;
      end;
      posicao := posicao + sgRelatorio.ColWidths[j];
      // + (incremento div 2);
      with TQRShape.Create(FrmQrCLTCOMPACT) do
      begin
        name := 'ptShaLIN2SVert' + inttostr(j);
        Left := posicao;
        Top := 3;
        Height := tamanholabel + 3; // QRStrings.Height - 1;
        Width := 1;
        Parent := QRStrings;
        Pen.Style := psDot;
      end;
    end;

    posicao := posicao + 1;

    // horizontal
    with TQRShape.Create(FrmQrCLTCOMPACT) do
    begin
      name := 'ptShaSVert' + inttostr(j + 1);
      Left := 0;
      Top := QRStrings.Height - 1;
      Height := 1;
      Width := posicao;
      Parent := QRStrings;
      Pen.Style := psDot;
    end;

    // carrega lista
    QRStrings.Items.Clear;

    tlinha := '';
    tcampo := '';
    for i := 1 to sgRelatorio.RowCount - 1 do
    begin
      tlinha := '';
      for j := 1 to sgRelatorio.ColCount - 2 do
      begin
        tcampo := sgRelatorio.Cells[j, i];
        if not ColunaValida(ColunasDouble, j) then // valores numéricos
        begin

          if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X)) then
            tcampo := copy(tcampo, 1, (sgRelatorio.ColWidths[j] div ponto.X))
          else
            while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.X)) do
              tcampo := tcampo + ' ';
        end
        else
        begin
          tcampo := trim(tcampo);
          while (length(tcampo) < (sgRelatorio.ColWidths[j] div ponto.X)) do
            tcampo := ' ' + tcampo;
        end;
        tlinha := tlinha + tcampo;
      end;
      if (tlinha <> '') then
        QRStrings.Items.Add(tlinha);
    end;

    QuickRep1.Preview;
  end;
{$ENDIF}
end;

procedure TFrmRelCLT.sbDigitalClick(Sender: TObject);
var
  nlinhas, i: integer;

begin
{$IFNDEF QR}
  if (rbRelatorio.itemindex = 0) or (rbRelatorio.itemindex = 1) then
  // or (rbRelatorio.ItemIndex = 5) then
  begin
    Application.CreateForm(TFrmQRCLTAssina, FrmQRCLTAssina);
    with FrmQRCLTAssina do

    begin
      nlinhas := sgRelatorio.RowCount - 1;
      nlinhas := round(nlinhas div 32);
      for i := 0 to nlinhas do
        QRStringsBand1.Items.Add('');
      QuickRep1.Preview;

    end;

  end;
{$ENDIF}
end;

function TFrmRelCLT.PesqAdiantDemitido(tcodcad: string): double;
var
  tdataPadrao: TDateTime;
  tadiant: double;
  tsetor: string;
  encontro: Boolean;
  str: string;
  adoAdiantDemitidos: TAdoDAtaSet;
  adoMovFin: TAdoDAtaSet;
begin

  if (not dmadofinan.UD_APIMODO) then
  begin
    adoAdiantDemitidos := TAdoDAtaSet.Create(self);
    str := 'select  sum(adiant) tadiant from cltadian WHERE DATA BETWEEN ' +
      ' CTOD(''' + formatdatetime('mm/dd/yyyy', oAtualFolha.inicio) +
      ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      UltimodiaMes(dtData1.Date)) + ''') AND  ' + ' (TRAB = ''' +
      tcodcad + ''')';
    // trab, data,
    adoAdiantDemitidos := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      adoAdiantDemitidos);
    result := 0;
    tdataPadrao := 0;
    tadiant := 0;
    if not adoAdiantDemitidos.Eof then
    begin
      // if //(not adoAdiantDemitidos.FieldbyName('DATA').isnull) and
      // not(adoAdiantDemitidos.FieldbyName('tadiant').isnull) then
      // begin
      // tdataPadrao := adoAdiantDemitidos.FieldbyName('DATA').Value;
      tadiant := adoAdiantDemitidos.FieldbyName('tAdiant').Value;
      result := tadiant;
      // end;
    end;

  end;
end;

function TFrmRelCLT.PesquisadeAdiantamentos: Boolean;
var

  i, ind: integer;

  totvalor: double;
  objAux: TObjAux;
  // oServ: TREgServico;
  indnum, indser: integer;
  totaisadiant, TotalFin: double;
  tsetor, tsetorpuro: string;
  dataAdiant: TDateTime;
begin
end;

procedure TFrmRelCLT.SBExportaClick(Sender: TObject);
begin
  Application.CreateForm(TFrmSdoExporta, FrmSdoExporta);
  if (rbRelatorio.itemindex = 0) then
    // or (rbRelatorio.itemindex = 5) then // or
    // (rbRelatorio.itemindex = 6) then
    FrmSdoExporta.par := true
  else
    FrmSdoExporta.par := false;
  FrmSdoExporta.sgCheque := sgRelatorio;
  FrmSdoExporta.ShowModal;
  FrmSdoExporta.Refresh;
  FrmSdoExporta.Destroy;
end;

procedure TFrmRelCLT.ImprimeReciboExcel;

var
  FileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Name_, type_: OleVAriant;
  { After, LookIn, LookAt_,  SearchOrder, SearchDirection :OleVariant;
    MatchCase, SearchFormat,MatchByte,Replacement
    :Olevariant; }

  RePlace, Before: OleVAriant;
  Clipboard: OleVAriant;
  DiretorioAtual, DiretorioNovo, tdoc: string;
  i, col, nlinhas: integer;
  velhoCursor: TCursor;
  tliteral, tdesc: string;
  modelo2por1: Boolean;
  tdepend: integer;
  totbruto: double;
  tdescfaz, tdescnome: string;
  LCID, ind: integer;
  // oReg: TRegRelatorio;
  linha, via1, via2, tiponum: integer;
  letra: string;
  tsalbase: double;
  ovlrdom_fer: TObjSepareDom_fer;
  tinicio: TDate;
  tpercconf, salconf, SALARIO, CalcSalbase: double;
begin
  // Modelo2por1 := false;
  // if Application.MessageBox('Usa Dois Recibos por Página','Decida',MB_YESNO) = IDYES then
  // Modelo2por1 := true;
  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  DiretorioAtual := ExtractFilePAth(ParamStr(0));

  DiretorioNovo := PegDiretorio('InfoFile.txt', 'FOLHAMENSALISTAS');

  // if diretorioNovo = '' then
  // diretorioNovo := dmtrab.DbTrabalho.Directory;

  tdoc := DiretorioNovo + 'Recibo de Pagamento de Salario' + ' ' +
    formatdatetime('mmmm_yyyy', dtData1.Date) + '.xls';
  if FileExists(tdoc) = true then
    DeleteFile(tdoc);

  LCID := GetUserDefaultLCID;
  try
    CopiaArquivos(DiretorioAtual +
      'Modelo Recibo de Pagamento de Salario.xls', tdoc);
  except
    Screen.cursor := velhoCursor;
    ShowMessage('Feche o DocumentoExcel Primeiro');
    exit;
  end;

  begin

    with ExcelApplication1 do
    begin
      connect;
      try

        // visible := false;
        FileName := tdoc;
        { ConfirmConversions := false;
          ReadOnly:=false;
          AddToRecentFiles:=False;
          PasswordDocument:='';
          PasswordTemplate:='';
          Revert:=False;
          WritePasswordDocument:='';
          WritePasswordTemplate:=''; }

        try

          WorkBooks.Open(FileName, emptyParam, false, emptyParam, '', '',
            emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
            emptyParam, true, emptyParam, emptyParam, LCID);
          { WorkBooks.Open(FileName, emptyParam, false, emptyParam, '', '',
            emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
            emptyParam, true,EmptyParam,EmptyParam, LCID);
          }
          // Sheets.Add(emptyparam,before,ListaServico.Count - 2,emptyparam,lcid);

          with folhavirtual do
          begin
            first;
            ind := 1;
            while not Eof do

            // for ind := 1 to ListaServico.Count - 1 do
            // ListaServico.Count - 1 do
            begin
              Before := Sheets[ind];
              with Sheets[1] as _worksheet do
                copy(emptyParam, Before, LCID);
              INC(ind);
              next;
            end;
            first;
            ind := 0;
            While not Eof do
            // ListaServico.Count - 1 do
            begin
              with Sheets[ind + 1] as _worksheet do
              begin
                linha := 0;
                via1 := 0;
                via2 := 39;
                name := system.copy(FieldbyName('NOME').asString, 1, 15);

                tiponum := 11; // nome
                letra := 'C';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('NOME').asString;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('NOME').asString;

                tiponum := 6; // Data
                letra := 'J';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := formatdatetime('mmmm/yyyy', dtData1.Date);
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := formatdatetime('mmmm/yyyy', dtData1.Date);

                tiponum := 11; // CBO
                letra := 'H';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := trunc(FieldbyName('CBO').asFloat / 1);
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := trunc(FieldbyName('CBO').asFloat / 1);

                tiponum := 11; // FUNCAO
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('CATEGORIA').asString;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('CATEGORIA').asString;

                tiponum := 16; // salario
                letra := 'H';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := trunc(FieldbyName('HX').asFloat / 8);
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := trunc(FieldbyName('HX').asFloat / 8);

                salconf := 0;
                CalcSalbase := 0;
                SALARIO := FieldbyName('SALARIO').asFloat;

                if (not dmadofinan.UD_APIMODO) then
                begin
                  tpercconf := oAtualFolha.PercConfSalbase
                    (FieldbyName('COD').asString, FieldbyName('SALBASE')
                    .asFloat, FieldbyName('ADMI').asDateTime, dtData1.Date);
                end
                else
                  tpercconf := FieldbyName('PERCCONF').asFloat;

                if (tpercconf <> 0) then
                begin
                  CalcSalbase := ptround(SALARIO / (1 + (tpercconf / 100)), 2);
                  // salario base
                  // salconf := ptRound((tpercConf/100)*salario,2);
                  salconf := SALARIO - CalcSalbase;
                  SALARIO := CalcSalbase;
                end;

                tiponum := 16; // salario
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := SALARIO;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := SALARIO;

                tiponum := 17; // HORA_EXTRA
                letra := 'H';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('HXA').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('HXA').asFloat;

                tiponum := 17; // HORA_EXTRA
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('VLR_HXA').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('VLR_HXA').asFloat;
                ovlrdom_fer := TObjSepareDom_fer.Create;
                if (FieldbyName('VLR_HXS').asFloat > 0) then
                begin
                  if (dmadofinan.UD_APIMODO) then
                  begin
                    ovlrdom_fer.vlr_dom := FieldbyName('VLR_DOM').asFloat;
                    ovlrdom_fer.vlr_fer := FieldbyName('VLR_FER').asFloat;
                    ovlrdom_fer.horas_dom := FieldbyName('HORAS_DOM').asFloat;
                    ovlrdom_fer.horas_fer := FieldbyName('HORAS_FER').asFloat;
                  end
                  else
                  begin
                    tinicio := PrimeirodiaMes(dtData1.Date);
                    if FieldbyName('ADMI').asDateTime > tinicio then
                      tinicio := FieldbyName('ADMI').asDateTime;

                    ovlrdom_fer := oAtualFolha.SepareDomFer
                      (FieldbyName('VLR_HXS').asFloat,
                      FieldbyName('COD').asString, tinicio,
                      UltimodiaMes(dtData1.Date));
                  end;
                end;

                tiponum := 18; // DOMINGOS horas
                letra := 'H';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.horas_dom;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.horas_dom;

                tiponum := 19; // FERIADOS  horas
                letra := 'H';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.horas_fer;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.horas_fer;

                tiponum := 18; // DOMINGOS
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.vlr_dom;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.vlr_dom;

                tiponum := 19; // FERIADOS
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.vlr_fer;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := ovlrdom_fer.vlr_fer;

                tiponum := 20; // ADICIONAL NOTURNO
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('VLR_HXN').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('VLR_HXN').asFloat;

                tiponum := 21; // SALARIO FAMILIA
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALFAM').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALFAM').asFloat;

                tiponum := 22; // Desconto taxa INSS Literal
                letra := 'C';
                via1 := linha + tiponum;
                if (not dmadofinan.UD_APIMODO) then
                begin
                  edit;
                  FieldbyName('TXINSS').asFloat :=
                    oAtualFolha.taxainss(FieldbyName('data').asDateTime,
                    FieldbyName('SALARIO').asFloat + +FieldbyName('VLR_HXA')
                    .asFloat + FieldbyName('VLR_HXN').asFloat +
                    FieldbyName('VLR_HXS').asFloat);
                  Post;
                end;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := 'Desconto INSS(' +
                  trim(checkfloattostr(FieldbyName('TXINSS').asFloat)) + ')';
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := 'Desconto INSS(' +
                  trim(checkfloattostr(FieldbyName('TXINSS').asFloat)) + ')';

                tiponum := 22; // Desconto INSS
                letra := 'J';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('INSS').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('INSS').asFloat;

                tiponum := 23; // IRRF
                letra := 'J';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('IRFONTE').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('IRFONTE').asFloat;

                tiponum := 24; // ADIANT
                letra := 'J';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('ADIANT').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('ADIANT').asFloat;

                tiponum := 25; // IMPOSTO SINDICAL
                letra := 'J';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('ISIND').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('ISIND').asFloat;

                tiponum := 26; // Adicional cargo de confiança
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := salconf;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := salconf;
                if (not dmadofinan.UD_APIMODO) then
                begin
                  tsalbase := oAtualFolha.CalcSalbase
                    (FieldbyName('COD').asString, FieldbyName('SALBASE')
                    .asFloat, FieldbyName('ADMI').asDateTime, dtData1.Date);
                end
                else
                begin
                  tsalbase := FieldbyName('SALARIOATUAL').asFloat;
                end;
                tiponum := 37; // SALBASE
                letra := 'B';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := tsalbase;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := tsalbase;

                tiponum := 37; // SALTETO salcontribuicao inss
                letra := 'D';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALARIO').asFloat +
                  FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
                  .asFloat + FieldbyName('VLR_HXS').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALARIO').asFloat +
                  FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
                  .asFloat + FieldbyName('VLR_HXS').asFloat;

                tiponum := 37; // SALBRUTO
                letra := 'E';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALARIO').asFloat +
                  FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
                  .asFloat + FieldbyName('VLR_HXS').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('SALARIO').asFloat +
                  FieldbyName('VLR_HXA').asFloat + FieldbyName('VLR_HXN')
                  .asFloat + FieldbyName('VLR_HXS').asFloat;

                tiponum := 37; // FGTS
                letra := 'G';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('FGTS').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('FGTS').asFloat;

                if (not dmadofinan.UD_APIMODO) then
                begin
                  edit;
                  FieldbyName('BASEIRF').asFloat :=
                    (FieldbyName('SALARIO').asFloat + FieldbyName('VLR_HXA')
                    .asFloat + FieldbyName('VLR_HXN').asFloat +
                    FieldbyName('VLR_HXS').asFloat) -
                    FieldbyName('INSS').asFloat;

                  FieldbyName('BASEIRF').asFloat := FieldbyName('BASEIRF')
                    .asFloat - oAtualFolha.PesqDeduzIR
                    (FieldbyName('COD').asString,
                    FieldbyName('data').asDateTime);
                  if FieldbyName('BASEIRF').asFloat < 0 then
                    FieldbyName('BASEIRF').asFloat := 0;

                  Post;
                end;
                tiponum := 37; // BASE_IRRF
                letra := 'I';
                via1 := linha + tiponum;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('BASEIRF').asFloat;
                via1 := linha + tiponum + via2;
                Range[letra + trim(inttostr(via1)), letra + trim(inttostr(via1))
                  ].FormulaR1C1 := FieldbyName('BASEIRF').asFloat;

                // SALARIO + VLR_HXA + VLR_HXN+ VLR_HXS
                // linha := linha + 78;
              end;
              next;
              INC(ind);
            end;
          end;
        except
          ShowMessage('Não Consegui Abrir ' + string(FileName));

          WorkBooks.Close(LCID);
          disconnect;

          raise;
        end;

        ActiveWorkbook.Save(LCID);
        // SaveChanges := true;
        WorkBooks.Close(LCID);
        // Close;

        Quit;
        // sbtnWord.Enabled := true;
      finally;

        disconnect;
        Screen.cursor := velhoCursor;

      end;
    end;
  end;

end;

procedure TFrmRelCLT.sbExcelClick(Sender: TObject);
var
  BMark: TBytes;
begin
  //
  if (folhavirtual.RecordCount > 0) then
  begin
    BMark := folhavirtual.GetBookmark;
    folhavirtual.DisableControls;
    ImprimeReciboExcel;
    folhavirtual.GotoBookMark(BMark);
    folhavirtual.EnableControls;
  end;

end;

procedure TFrmRelCLT.sbFinanClick(Sender: TObject);
var
  BMark: TBytes;
  adoMovFin: TAdoDAtaSet;
  str: string;
begin
  //
  if folhavirtual.RecordCount < 1 then
  begin
    exit;
  end;
  if Application.MessageBox('Envia Lançamentos para o Financeiro?', 'Decida',
    MB_YESNO) = IDNO then
    exit;

  // Screen.Cursor := crHourGlass;

  adoMovFin := TAdoDAtaSet.Create(self);

  str := 'SELECT * FROM MOV_FIN WHERE (ID = 0)';
  adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);

  BMark := folhavirtual.GetBookmark;
  folhavirtual.DisableControls;

  folhavirtual.first;
  with folhavirtual do
  begin
    while not Eof do
    begin
      if (trim(FieldbyName('CONTA1').asString) <> '') then
      begin
        next;
        continue;
      end;
      if FieldbyName('SALLIQ').asFloat <= 0 then
      begin
        next;
        continue;
      end;

      adoMovFin.Insert;
      adoMovFin.FieldbyName('DATA').asDateTime := dtCheque.Date;
      adoMovFin.FieldbyName('FORN').asString := FieldbyName('Nome').asString;

      if rbRelatorio.itemindex = 0 then
        adoMovFin.FieldbyName('HIST').asString := 'SALDO SALARIO ' +
          formatdatetime('mm/yyyy', dtCheque.Date) + ' [' +
          CompleteZeros(trim(FieldbyName('SETOR').asString), 2) + ']'
      else
        adoMovFin.FieldbyName('HIST').asString := 'ADIANTAMENTO QUINZENAL ' +
          formatdatetime('mm/yyyy', dtCheque.Date) + ' [' +
          CompleteZeros(trim(FieldbyName('SETOR').asString), 2) + ']';

      if (FieldbyName('ISIND').asFloat) <> 0 then
        adoMovFin.FieldbyName('VALOR').asFloat := FieldbyName('SALLIQ').asFloat
          - FieldbyName('ISIND').asFloat
      else
        adoMovFin.FieldbyName('VALOR').asFloat := FieldbyName('SALLIQ').asFloat;

      adoMovFin.FieldbyName('DEBITO').asString := 'PROV # FOLHA';
      adoMovFin.FieldbyName('CREDITO').asString := '00';
      adoMovFin.FieldbyName('TP_FIN').AsBoolean := true;
      adoMovFin.FieldbyName('TIPO').asString := 'P';
      // adoMovFin.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';

      adoMovFin.FieldbyName('DATA_EMI').asDateTime :=
        adoMovFin.FieldbyName('DATA').asDateTime;
      adoMovFin.FieldbyName('VENC').asDateTime := adoMovFin.FieldbyName('DATA')
        .asDateTime;

      adoMovFin.FieldbyName('MOV_ID').asInteger := MaxCampo('MOV_ID', 'MOV_FIN',
        dmadofinan.PATH_ESCRITOR);

      GraveRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR, 'MOV_FIN');
      adoMovFin.Post;
      next;
    end;

  end;
  folhavirtual.GotoBookMark(BMark);
  folhavirtual.EnableControls;
  adoMovFin.Destroy;
end;

procedure TFrmRelCLT.sbExportaBBClick(Sender: TObject);
var
  tarquivo: string;
  Writer: TStreamWriter; // TFileStream;

  Buffer: system.RawByteString;
  escritos, i: int64;
  // streamleitura: TStringStream;
  ind: integer;
  oReg: TRegRelatorio;
  olinha: string;
  j: integer;
  // oLista: TStrings;
  BMark: TBytes;
  vlr: string;
begin

  if rbRelatorio.itemindex = 0 then
    SaveDialog1.FileName := 'FolhaBB_' + formatdatetime('yyyy_MM',
      dtData1.DateTime)
  else if rbRelatorio.itemindex = 1 then
    SaveDialog1.FileName := 'AdiantBB_' + formatdatetime('yyyy_MM',
      dtData1.DateTime)
  else
    exit;

  SaveDialog1.DefaultExt := 'txt';
  SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
  begin
    tarquivo := SaveDialog1.FileName;
  end
  else
    exit;

  if (trim(tarquivo) = '') then
    exit;
  // := File.CreateText(tarquivo);
  Writer := TStreamWriter.Create(TFileStream.Create(tarquivo, fmCreate),
    TEncoding.ANSI);
  // Do not flush after each writing, it is done automatically.
  Writer.AutoFlush := false;

  // oLista := TStringList.Create;
  // Set the custom new-line to be Unix-compatible.
  // Writer.NewLine := #$0A;

  if folhavirtual.RecordCount < 1 then
    exit;

  BMark := folhavirtual.GetBookmark;
  folhavirtual.DisableControls;

  folhavirtual.first;
  with folhavirtual do
  begin
    while not Eof do
    begin
      if (cbImposto.Checked) then
        vlr := FormateReaisBB
          (checkfloattostr(ptround(FieldbyName('SALLIQ').asFloat -
          FieldbyName('ISIND').asFloat, 2)))
      else
        // vlr := round(ptround((FieldbyName('SALLIQ').asFloat * 100), 1));
        vlr := FormateReaisBB
          (checkfloattostr(ptround(FieldbyName('SALLIQ').asFloat, 2)));

      if (Strtofloat(vlr) <= 0) then
      begin
        next;
        continue;
      end;

      if (trim(FieldbyName('CONTA1').asString) = '') then
      begin
        next;
        continue;
      end;

      olinha := '';
      // Nome do favorecido
      olinha := PreencheEspaco(FieldbyName('NOME').asString, 30);
      // tipo inscricao
      olinha := olinha + '1';
      // inscriçao cpf
      olinha := olinha + PreencheEspaco
        (tireHifen(FieldbyName('Cpf').asString), 14);
      // dia pagamento

      olinha := olinha + CompleteZeros(formatdatetime('dd',
        dtCheque.DateTime), 2);
      // linha += TDataControlReduzido.FormatNumero(datapg.Value.Day, 2);
      // mes pagamento
      olinha := olinha + CompleteZeros(formatdatetime('mm',
        dtCheque.DateTime), 2);
      // linha += TDataControlReduzido.FormatNumero(datapg.Value.Month, 2);
      // ano pagamento
      olinha := olinha + CompleteZeros(formatdatetime('yyyy',
        dtCheque.DateTime), 4);
      // linha += TDataControlReduzid o.FormatNumero(datapg.Value.Year, 4);
      // valor pag
      // Int32 vlr = 0;

      olinha := olinha + CompleteZeros(vlr, 15);

      // seu numero
      olinha := olinha + PreencheEspaco(' ', 20);

      // forma de pagamento
      olinha := olinha + '01';
      // finalidade do pagamento
      olinha := olinha + '  ';
      // linha += "  ";
      olinha := olinha + '30';
      // banco favoreciddo
      olinha := olinha + FieldbyName('BANCO1').asString;

      // agencia favoreciddo
      olinha := olinha + trim(FieldbyName('AGENCIA1').asString);

      // conta favorecida
      olinha := olinha + PreencheEspaco
        (tireHifen(FieldbyName('CONTA1').asString), 12);

      // indicador de emissão de aviso de cred
      olinha := olinha + '1';
      olinha := olinha + PreencheEspaco(FieldbyName('END_RUA').asString, 30);
      olinha := olinha + PreencheEspaco(FieldbyName('END_CID').asString, 20);
      olinha := olinha + PreencheEspaco
        (SoNumericoBB(FieldbyName('END_CEP').asString), 8);
      olinha := olinha + PreencheEspaco(FieldbyName('END_UF').asString, 2);
      olinha := olinha + '1';
      olinha := olinha + CHR($D) + CHR($A);
      for j := 1 to length(olinha) do
        Writer.Write(olinha[j]);

      next;
    end;
  end;
  folhavirtual.Filtered := false;
  folhavirtual.GotoBookMark(BMark);
  folhavirtual.EnableControls;

  { for ind := 0 to ListaServico.Count - 1 do
    begin
    oReg := TRegRelatorio(ListaServico.Objects[ind]);
    if (oReg.SALLIQ <= 0) then
    continue;
    if (trim(oReg.CONTABANCO) = '') then
    continue;

    olinha := '';
    // Nome do favorecido
    olinha := PreencheEspaco(oReg.NOME, 30);
    // tipo inscricao
    olinha := olinha + '1';
    // inscriçao cpf
    olinha := olinha + PreencheEspaco(SoNumericoBB(oReg.CPF), 14);

    // linha += TDataControlReduzido.preenchaespaco(TDataControlReduzido.SoNumerico(Convert.ToString(linexc["CPF"])), 14);
    // dia pagamento
    olinha := olinha + CompleteZeros(formatdatetime('dd',
    dtCheque.DateTime), 2);
    // linha += TDataControlReduzido.FormatNumero(datapg.Value.Day, 2);
    // mes pagamento
    olinha := olinha + CompleteZeros(formatdatetime('mm',
    dtCheque.DateTime), 2);
    // linha += TDataControlReduzido.FormatNumero(datapg.Value.Month, 2);
    // ano pagamento
    olinha := olinha + CompleteZeros(formatdatetime('yyyy',
    dtCheque.DateTime), 4);
    // linha += TDataControlReduzid o.FormatNumero(datapg.Value.Year, 4);
    // valor pag
    // Int32 vlr = 0;
    if (cbImposto.Checked) then
    vlr := round(ptround(((oReg.SALLIQ - oReg.ISIND) * 100), 1))
    else
    vlr := round(ptround((oReg.SALLIQ * 100), 1));

    olinha := olinha + CompleteZeros(inttostr(vlr), 15);

    // linha += TDataControlReduzido.FormatNumero(vlr, 15);
    // seu numero
    olinha := olinha + PreencheEspaco(' ', 20);
    // linha += TDataControlReduzido.preenchaespaco(" ", 20);

    // forma de pagamento
    olinha := olinha + '01';
    // linha += "01";   // credito em conta
    // finalidade do pagamento
    olinha := olinha + '  ';
    // linha += "  ";
    // tipo de pagamento
    olinha := olinha + '30';
    // linha += "30"; // (pag de salarios)
    // banco favoreciddo
    olinha := olinha + oReg.BANCO1;
    // linha += Convert.ToString(linexc["BANCO"]); //BB

    // agencia favoreciddo
    olinha := olinha + trim(oReg.AGENCIA1);
    // linha += Convert.ToString(linexc["AGENCIA"]).Trim(); //BB

    // conta favorecida
    olinha := olinha + PreencheEspaco(SoNumericoBB(oReg.CONTABANCO), 12);
    // linha += TDataControlReduzido.preenchaespaco(TDataControlReduzido.SoNumerico(Convert.ToString(linexc["CONTABCO"])), 12); //BB

    // indicador de emissão de aviso de cred
    olinha := olinha + '0';
    // linha += "0";

    // endereço
    olinha := olinha + PreencheEspaco(oReg.END_RUA, 30);
    // linha += TDataControlReduzido.preenchaespaco(Convert.ToString(linexc["END"]), 30);
    // Cidade
    olinha := olinha + PreencheEspaco(oReg.END_CID, 20);
    // linha += TDataControlReduzido.preenchaespaco(Convert.ToString(linexc["CIDADE"]), 20);

    // CEP
    olinha := olinha + PreencheEspaco(SoNumericoBB(oReg.END_CEP), 8);
    // linha += TDataControlReduzido.preenchaespaco(TDataControlReduzido.SoNumerico(Convert.ToString(linexc["CEP"])), 8);

    // UF
    olinha := olinha + PreencheEspaco(oReg.END_UF, 2);
    // linha += TDataControlReduzido.preenchaespaco(Convert.ToString(linexc["UF"]), 2);
    // indicador de conferencia de insc
    olinha := olinha + '1';
    olinha := olinha + CHR($D) + CHR($A); // + CHR($D)

    // oLista.Add(oLinha+ CHR($D) + CHR($A));

    for j := 1 to length(olinha) do
    Writer.Write(olinha[j]);

    // Writer.WriteLine();
    end; }
  Writer.Flush();
  Writer.Close();
  Writer.BaseStream.Free;
  Writer.Free;
  // WriteLista(oLista,tarquivo);

end;

function TFrmRelCLT.ConstruaFolhaVirtual(DataSet: TDataSet): TAdoDAtaSet;
var
  // adopesq:TAdoDataSet;
  i: integer;
begin
  folhavirtual := TAdoDAtaSet.Create(self);
  for i := 0 to DataSet.FieldDefs.Count - 1 do
  begin
    folhavirtual.FieldDefs.Add(DataSet.FieldDefs[i].Name,
      DataSet.FieldDefs[i].DataType, DataSet.FieldDefs[i].Size);
  end;
  // acrescentei ID para permitir a exclusao...
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIO';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'DATA';
    DataType := ftDate;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'ADMI';
    DataType := ftDate;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'INSS';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'TXINSS';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'BASEIRF';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'IRFONTE';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'SALFAM';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'EDUC';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'TERC';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'DECIMO';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'FERIAS';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'VLR_HXA';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'HX';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'VLR_HXN';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'HXA';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'HXN';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'VLR_HXS';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'SALLIQ';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'GRATIF';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'ISIND';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'ADIANT';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'PERCCONF';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS_DOM';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS_FER';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'VLR_DOM';
    DataType := ftBCD;
  end;
  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'VLR_FER';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIOATUAL';
    DataType := ftBCD;
  end;

  with folhavirtual.FieldDefs.AddFieldDef do
  begin
    Name := 'PONTO';
    DataType := ftString;
    Size := 62;
  end;

  folhavirtual.CreateDataSet;
  result := folhavirtual;
end;

end.

{

  procedure TFrmRelCLT.sbmatricialClick(Sender: TObject);
  var

  ColunasDouble: Array [18 .. 26] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  Dia: integer;
  ultimodia: integer;
  aa, mm, dd: word;
  multi, TampageOrig: double;
  inicio: TDate;
  begin


  for i := 18 to 26 do
  ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tempresa := 'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
  with oPesquisa.Pagina['Geral'] do
  begin
  if NumLinhas > 0 then
  if Checked[0] and (variavel[0, 0] <> '') then
  tempresa := 'M.Libânio Agrícola S.A. - ' +
  SetorDesc(copy(variavel[0, 0], 1, 2))
  else

  end;

  {$IFNDEF MLSA]
  tempresa := '';
  {$ENDIF]
  if rbRelatorio.itemindex = 0 then
  begin
  for i := 18 to 25 do
  ColunasDouble[i] := i;
  end;
  if cbImposto.Checked then
  ColunasDouble[26] := 26;

  Application.CreateForm(TFrmImpMatrizFolha, FrmImpMatrizFolha);
  FrmImpMatrizFolha.sgImp := sgRelatorio;
  FrmImpMatrizFolha.empresa := tempresa;
  FrmImpMatrizFolha.inicio := inicio;
  FrmImpMatrizFolha.fim := dtData1.Date;

  FrmImpMatrizFolha.SobreCabecalho.Append(' ');
  for i := 1 to 15 do
  FrmImpMatrizFolha.SobreCabecalho.Append(complete(trim(inttostr(i)), 2));

  FrmImpMatrizFolha.SobreCabecalho.Append(' ');
  FrmImpMatrizFolha.SobreCabecalho.Append(' ');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Total');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Vlr.H.');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Salario');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Salario');
  FrmImpMatrizFolha.SobreCabecalho.Append(' ');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Adianta');
  if cbImposto.Checked then
  FrmImpMatrizFolha.SobreCabecalho.Append(' ');
  FrmImpMatrizFolha.SobreCabecalho.Append(' Salario');
  FrmImpMatrizFolha.SobreCabecalho.Append(' ');

  FrmImpMatrizFolha.Cabecalho.Append('N.Nome Trabalhador');
  for i := 16 to ultimodia do
  FrmImpMatrizFolha.Cabecalho.Append(complete(trim(inttostr(i)), 2));

  while FrmImpMatrizFolha.Cabecalho.Count < 17 do
  FrmImpMatrizFolha.Cabecalho.Append(' ');

  FrmImpMatrizFolha.Cabecalho.Append(' Dias');
  FrmImpMatrizFolha.Cabecalho.Append(' sSalario');
  FrmImpMatrizFolha.Cabecalho.Append(' Extras');
  FrmImpMatrizFolha.Cabecalho.Append(' Bruto');
  FrmImpMatrizFolha.Cabecalho.Append(' Família');
  FrmImpMatrizFolha.Cabecalho.Append('   INSS');
  FrmImpMatrizFolha.Cabecalho.Append(' mento');
  if cbImposto.Checked then
  FrmImpMatrizFolha.Cabecalho.Append(' I.Sind.');
  FrmImpMatrizFolha.Cabecalho.Append('Líquido');

  FrmImpMatrizFolha.Cabecalho.Append('A S S I N A T U R A S');

  FrmImpMatrizFolha.ColunasNumericas(ColunasDouble);
  FrmImpMatrizFolha.ShowModal;
  //
  end;

}

{ procedure TFrmRelCLT.MonteStringGrid;
  var
  i, ind, ind1, colunas, linhas, j: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  col_fixas: integer;
  oReg: TRegRelatorio;

  oCOD: TRegCOD;
  oNumMod: TRegNumMod;
  oCodSer: TRegCodSer;
  // oServ: TREgServico;
  indnum, indser: integer;
  totais: array [1 .. 7] of double;
  Dia, Mes, Ano: word;
  oCheque: TRegistroFin;
  ntrab, salario_adiant: integer;

  begin

  LimiteTrab := 16;

  pnString.Visible := true;

  col_fixas := 1;

  if (rbRelatorio.itemindex = 1) then
  begin
  DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
  salario_adiant := Cod_A + Dia + 1;
  end;

  if (rbRelatorio.itemindex = 1) then
  begin
  DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
  end;

  with sgRelatorio do
  begin
  enabled := false;
  Visible := false;
  Width := 20;
  SBCabecalho.Visible := false;
  SBCabecalho.Width := 0;
  SBCabecalho.Panels.Items[0].Width := 0;

  SBCabecalho.Panels.Items[1].Width := 0;

  SBCabecalho.Left := Left;

  sbTotais.Top := (pnString.Height - sbTotais.Height - 12);
  sbTotais.Visible := false;
  ponto := GetAveCharSize(Canvas);
  ponto.X := ponto.X + 1;
  // + 3;  // fica melhor para imprimir e pior para visualizar
  for ind1 := 0 to RowCount - 1 do
  Rows[ind1].Clear;
  for ind1 := 0 to ColCount - 1 do
  Cols[ind1].Clear;
  RowCount := 2;
  FixedRows := 1;
  FixedCols := 1;

  // tam da coluna fixa
  ColWidths[0] := ponto.X + 5;
  // Montagem do cabecário de 2 linhas
  // ind2
  colunas := 1;
  linhas := 0;

  if (rbRelatorio.itemindex = 1) then
  begin
  ColCount := col_fixas + NOME_CLT + Dia + 2;

  Cells[colunas, linhas] := 'Nome ';
  ColWidths[colunas] := 55 * ponto.X;
  INC(colunas, 1);

  for j := 1 to Dia do
  begin
  Cells[colunas, linhas] := complete(inttostr(j), 2);
  ColWidths[colunas] := (2 * ponto.X);
  INC(colunas, 1);
  end;

  Cells[colunas, linhas] := completestring(Canvas, 'Vlr. Adiant.',
  ColWidths[colunas], false);
  ColWidths[colunas] := 10 * ponto.X;
  INC(colunas, 1);

  Cells[colunas, linhas] := completestring(Canvas, 'ASSINATURAS',
  ColWidths[colunas], false);
  ColWidths[colunas] := 80 * ponto.X;
  INC(colunas, 1);

  linhas := FixedRows;
  ntrab := 0;

  for ind := 0 to ListaServico.Count - 1 do
  begin
  oReg := TRegRelatorio(ListaServico.Objects[ind]);
  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;

  with oReg do
  begin
  INC(ntrab, 1);
  if ntrab > 16 then
  ntrab := 1;

  Cells[NOME_CLT, linhas] := complete(inttostr(ntrab), 2) +
  '   ' + NOME;

  for j := 1 to Dia do
  begin
  Cells[NOME_CLT + j, linhas] := oReg.Ponto1[j];
  end;
  Cells[NOME_CLT + Dia + 1, linhas] :=
  completestring(Canvas, floattostrf(SALARIO, ffnumber, 10,
  2), ColWidths[NOME_CLT + Dia + 1], false);

  end;

  INC(linhas, 1);

  end;
  // coloca totais
  if (RowCount - 1) < linhas then
  RowCount := linhas + 1;

  with oRegTotais do
  begin
  Cells[Nome_A, linhas] := 'T O T A I S';

  Cells[NOME_CLT + Dia + 1, linhas] :=
  completestring(Canvas, floattostrf(SALARIO, ffnumber, 10, 2),
  ColWidths[NOME_CLT + Dia + 1], false);

  end;

  if ListaServico.Count > 0 then
  eCheque := true;
  end
  else if (rbRelatorio.itemindex = 0) then
  begin

  // if not cbImprimeFolha.Checked then

  ColCount := col_fixas + LIQUIDO_CLT + 1;
  if cbImposto.Checked then
  ColCount := ColCount + 1;

  if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
  ColCount := ColCount + 1;

  Cells[colunas, linhas] := 'N. Nome Trabalhador';
  // if not cbImprimeFolha.Checked then
  ColWidths[colunas] := 45 * ponto.X;
  // else
  // ColWidths[colunas] := 41 * ponto.x;
  INC(colunas, 1);

  // if not cbImprimeFolha.Checked then
  for j := 1 to 16 do
  begin
  ColWidths[colunas] := (3 * ponto.X) - 3;
  Cells[colunas, linhas] := complete(trim(inttostr(j)), 2);

  INC(colunas, 1);
  end;

  ColWidths[colunas] := 5 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Dias',
  ColWidths[colunas], true);

  INC(colunas, 1);

  ColWidths[colunas] := 10 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Total Salario',
  ColWidths[colunas], false);
  INC(colunas, 1);

  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'H.Ext.',
  ColWidths[colunas], false);
  INC(colunas, 1);

  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Gratf',
  ColWidths[colunas], false);
  INC(colunas, 1);

  ColWidths[colunas] := 10 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Sal.Bruto',
  ColWidths[colunas], false);
  INC(colunas, 1);

  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Sal.Fam.',
  ColWidths[colunas], false);
  INC(colunas, 1);

  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'INSS',
  ColWidths[colunas], false);
  INC(colunas, 1);

  if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2) then
  begin
  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'IRFONTE',
  ColWidths[colunas], false);
  INC(colunas, 1);
  end;

  ColWidths[colunas] := 10 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Adiantamento',
  ColWidths[colunas], false);
  INC(colunas, 1);

  if cbImposto.Checked then
  begin
  ColWidths[colunas] := 8 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'I.Sind.',
  ColWidths[colunas], false);

  INC(colunas, 1);
  end;

  ColWidths[colunas] := 10 * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'Sal.Liquido',
  ColWidths[colunas], false);

  INC(colunas, 1);

  ColWidths[colunas] := (75 + 10) * ponto.X;
  Cells[colunas, linhas] := completestring(Canvas, 'ASSINATURAS',
  ColWidths[colunas], false);
  // if not cbImprimeFolha.Checked then

  // else
  // ColWidths[colunas] := 42* ponto.x;
  INC(colunas, 1);

  linhas := FixedRows;
  ntrab := 0;
  for ind := 0 to ListaServico.Count - 1 do
  begin
  oReg := TRegRelatorio(ListaServico.Objects[ind]);
  if (RowCount) < linhas then
  RowCount := linhas + 1 + 1;

  with oReg do
  begin
  INC(ntrab, 1);
  if ntrab > LimiteTrab then
  ntrab := 1;
  Cells[NOME_CLT, linhas] := complete(inttostr(ntrab), 2) +
  ' ' + NOME;
  Cells[COD_CLT, linhas + 1] := '     Cod.:' + oReg.COD;
  for j := 1 to 16 do
  begin
  Cells[COD_CLT + j, linhas] := oReg.Ponto1[j];
  if SimbolosFolha.IndexOf(oReg.Ponto1[j]) <> -1 then
  begin
  SimbolosFolha.Add(oReg.Ponto1[j]);
  end;
  end;
  for j := 1 to 16 do
  begin
  Cells[COD_CLT + j, linhas + 1] := oReg.ponto2[j];
  if SimbolosFolha.IndexOf(oReg.ponto2[j]) <> -1 then
  begin
  SimbolosFolha.Add(oReg.ponto2[j]);
  end;
  end;

  Cells[NDIAS_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf(ptRound((HX / 8), 2),
  ffnumber, 5, 1), ColWidths[NDIAS_CLT], false);

  Cells[TOTSAL_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf(SALARIO, ffnumber, 10,
  2), ColWidths[TOTSAL_CLT], false);
  Cells[TOTHORAS_CLT, linhas + 1] :=
  completestring(Canvas,
  floattostrf((VLR_HXA + VLR_HXN + VLR_HXS), ffnumber, 8, 2),
  ColWidths[TOTHORAS_CLT], false);
  Cells[GRATIF_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf((GRATIF), ffnumber, 8,
  2), ColWidths[GRATIF_CLT], false);
  Cells[SALBRUTO_CLT, linhas + 1] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS), ffnumber, 10, 2), ColWidths[SALBRUTO_CLT], false);

  Cells[SALFAM_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf(SALFAM, ffnumber, 8, 2),
  ColWidths[SALFAM_CLT], false);
  Cells[INSS_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf(INSS, ffnumber, 8, 2),
  ColWidths[INSS_CLT], false);
  // mensalistas ou todos
  if (rbMensalistas.itemindex = 1) or
  (rbMensalistas.itemindex = 2) then
  begin
  Cells[INSS_CLT + 1, linhas + 1] :=
  completestring(Canvas, floattostrf(IRFONTE, ffnumber, 8,
  2), ColWidths[INSS_CLT + 1], false);
  Cells[ADIANT_CLT + 1, linhas + 1] :=
  completestring(Canvas, floattostrf(ADIANT, ffnumber, 10,
  2), ColWidths[ADIANT_CLT + 1], false);
  if cbImposto.Checked then
  begin
  if ((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
  SALFAM - INSS - ADIANT - IRFONTE) < ISIND) then
  ISIND := 0;

  Cells[ADIANT_CLT + 2, linhas + 1] :=
  completestring(Canvas, floattostrf(ISIND, ffnumber,
  8, 2), ColWidths[ADIANT_CLT + 2], false);

  Cells[LIQUIDO_CLT + 2, linhas + 1] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - IRFONTE - ADIANT - ISIND),
  ffnumber, 10, 2),
  ColWidths[LIQUIDO_CLT + 2], false);

  with oRegTotais do
  ISIND := ISIND + oReg.ISIND;
  end
  else
  Cells[LIQUIDO_CLT + 1, linhas + 1] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - IRFONTE - ADIANT), ffnumber,
  10, 2), ColWidths[LIQUIDO_CLT + 1], false);

  end
  else if (rbMensalistas.itemindex = 0) then
  begin
  Cells[ADIANT_CLT, linhas + 1] :=
  completestring(Canvas, floattostrf(ADIANT, ffnumber, 10,
  2), ColWidths[ADIANT_CLT], false);
  if cbImposto.Checked then
  begin
  if ((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
  SALFAM - INSS - ADIANT) < ISIND) then
  ISIND := 0;

  Cells[ADIANT_CLT + 1, linhas + 1] :=
  completestring(Canvas, floattostrf(ISIND, ffnumber,
  8, 2), ColWidths[ADIANT_CLT + 1], false);

  Cells[LIQUIDO_CLT + 1, linhas + 1] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - ADIANT - ISIND), ffnumber,
  10, 2), ColWidths[LIQUIDO_CLT + 1], false);

  with oRegTotais do
  ISIND := ISIND + oReg.ISIND;
  end
  else
  Cells[LIQUIDO_CLT, linhas + 1] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - ADIANT), ffnumber, 10, 2),
  ColWidths[LIQUIDO_CLT], false);
  end;
  end;

  INC(linhas, 2);

  end;
  // coloca totais

  if (RowCount - 1) < linhas then
  RowCount := linhas + 2;

  INC(linhas, 1);
  with oRegTotais do
  begin
  Cells[Nome_A, linhas] := 'T O T A I S';
  Cells[TOTSAL_CLT, linhas] :=
  completestring(Canvas, floattostrf(SALARIO, ffnumber, 10, 2),
  ColWidths[TOTSAL_CLT], false);
  Cells[TOTHORAS_CLT, linhas] :=
  completestring(Canvas,
  floattostrf((VLR_HXA + VLR_HXN + VLR_HXS), ffnumber, 8, 2),
  ColWidths[TOTHORAS_CLT], false);
  Cells[GRATIF_CLT, linhas] :=
  completestring(Canvas, floattostrf((GRATIF), ffnumber, 8, 2),
  ColWidths[GRATIF_CLT], false);

  Cells[SALFAM_CLT, linhas] :=
  completestring(Canvas, floattostrf(SALFAM, ffnumber, 8, 2),
  ColWidths[SALFAM_CLT], false);
  Cells[SALBRUTO_CLT, linhas] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS),
  ffnumber, 10, 2), ColWidths[SALBRUTO_CLT], false);

  Cells[INSS_CLT, linhas] :=
  completestring(Canvas, floattostrf(INSS, ffnumber, 8, 2),
  ColWidths[INSS_CLT], false);
  if (rbMensalistas.itemindex = 1) or (rbMensalistas.itemindex = 2)
  then
  begin
  Cells[INSS_CLT + 1, linhas] :=
  completestring(Canvas, floattostrf(IRFONTE, ffnumber, 8, 2),
  ColWidths[INSS_CLT + 1], false);
  Cells[ADIANT_CLT + 1, linhas] :=
  completestring(Canvas, floattostrf(ADIANT, ffnumber, 10, 2),
  ColWidths[ADIANT_CLT + 1], false);
  if cbImposto.Checked then
  begin
  Cells[ADIANT_CLT + 2, linhas] :=
  completestring(Canvas, floattostrf(ISIND, ffnumber, 8,
  2), ColWidths[ADIANT_CLT + 2], false);

  Cells[LIQUIDO_CLT + 2, linhas] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - IRFONTE - ADIANT - ISIND),
  ffnumber, 10, 2), ColWidths[LIQUIDO_CLT + 2], false);

  with oRegTotais do
  ISIND := ISIND + oReg.ISIND;
  end
  else
  Cells[LIQUIDO_CLT + 1, linhas] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - IRFONTE - ADIANT), ffnumber, 10,
  2), ColWidths[LIQUIDO_CLT + 1], false);
  end
  else
  begin

  Cells[ADIANT_CLT, linhas] :=
  completestring(Canvas, floattostrf(ADIANT, ffnumber, 10, 2),
  ColWidths[ADIANT_CLT], false);

  if cbImposto.Checked then
  begin
  Cells[ADIANT_CLT + 1, linhas] :=
  completestring(Canvas, floattostrf(ISIND, ffnumber, 8,
  2), ColWidths[ADIANT_CLT + 1], false);
  Cells[LIQUIDO_CLT + 1, linhas] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - ADIANT - ISIND), ffnumber, 10,
  2), ColWidths[LIQUIDO_CLT + 1], false);
  end
  else
  begin
  Cells[LIQUIDO_CLT, linhas] :=
  completestring(Canvas,
  floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
  VLR_HXS + SALFAM - INSS - ADIANT), ffnumber, 10, 2),
  ColWidths[LIQUIDO_CLT], false);
  end;
  end;
  end;
  if ListaServico.Count > 0 then
  eCheque := true;
  end;

  Width := 20;
  Height := DefaultRowHeight * RowCount;

  for i := 0 to (ColCount - 1) do
  begin
  Width := Width + ColWidths[i] + 1;
  end;
  enabled := true;
  Visible := true;

  end;
  Screen.cursor := velhoCursor;
  end;
}
