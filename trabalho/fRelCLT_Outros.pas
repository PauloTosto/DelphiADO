unit fRelCLT_Outros;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, DB, ADODB, funcoes_server,
  funcoesfiltro, funcoes_check,  ufuncoes, funcoes_hist, fPadraoOk,
  QuickRpt, QRCtrls, QRextra,
  Printers, ActnList, fqrCLT, funcoes_conversao,
  OleServer, ExcelXP, variants, clipbrd, WordXP,
  funcoes_trab_cliente, funcoes_trab_servidor, funcoes_uti, System.JSON,
  MetodoExposto; // Clipbrd unit
// funcoes_trab,                       //dbfuncoes,                  //, funcoes_aux

type
  TObjRescisao = class(TObject)
    NOME, COD, SETOR: string;

    SALBASE: double;
    SALMED: double;

    SALARIO: double;
    GRATIF: double;
    DIAS: double;
    ADIANT: double;
    SALFAM: double;
    HORAS: double;
    VLRHORAS: double;
    DOMINGOS: double;
    VLRDOMINGOS: double;

    FGTS: double; // entra

    AFAST: string;

    MULTAFGTS: double;

    FGTSMESANTERIOR: double;
    FERIAS: double;
    FERIASPROP: double;
    FERIASTERC: double;
    MMFERIASPROP: integer;

    DECIMO: double;
    NPERDEC: double;
    ADIANTDEC: double;
    AVISODEC: double;
    INSS_DEC: double;

    IRFONTE: double;

    NFILHOS: integer;
    DIASDEMI: integer;

    INSS: double;

    AVISOINDZ: double;
    SALCONTRIB: double;
    ISIND: double;

    ANOSINDZ: integer;
    VL_INDEN: double;

    Demi, Admi, Aviso, OPCAO, NASC: TDateTime;
    TipoDemi, PIS, CTPS, SERIE, CPF, MAE, CBO, CATEGORIA: string;
  end;

  TObjTabCoop = Class(TObject)
    INSS_EMP: double;
    INSS_REMP: double;
    IRFONTE: double;
    taxaCalc: double;
    taxainss: double;
    IC: double;
    FUNDO: double;
    TXADM: double;
    CARNE: double;
  end;

  TREgServico = class(TObject)
    SETOR: string;
    TRAB: string;
    CENTRO: string;
    QUADRA: string;
    NUMMOD: string;
    CODSER: string;
    CONTABANCO: string;
    SALARIO: double;
    GRATIF: double;
    FGTS: double;
    FERIAS: double;
    DECIMO: double;
    EDUC: double;
    TERC: double;
    ADIANT: double;
    SALFAM: double;
    INSS: double;
    CUSTOTOT: double;
    SALCONTRIB: double;
    QUANT: double;
    SALMEDIO: double;
    Demi, Admi, DataLanc: TDateTime;
    TipoDemi: string;
    Adiantamento: Boolean;

  end;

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

  TobjCLTINFO = class(TObject)

    Demi: TDateTime;
    justa: Boolean;
    tsetor: string;
    tcentro: string;
    mensalista: Boolean;
  end;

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

  TFrmRelOutros = class(TForm)
    Panel1: TPanel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbImprime: TSpeedButton;
    dtData1: TDateTimePicker;
    rbRelatorio: TRadioGroup;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    PnPesquisa: TPanel;
    pnString: TPanel;
    SBCabecalho: TStatusBar;
    sgRelatorio: TStringGrid;
    sbTotais: TStatusBar;
    SBcheque: TSpeedButton;
    sbRecibo: TSpeedButton;
    rbOrdem: TRadioGroup;
    datatar1: TDateTimePicker;
    Datatar2: TDateTimePicker;
    cbImposto: TCheckBox;
    dtCheque: TDateTimePicker;
    lbCheque: TLabel;
    chekMensalista: TCheckBox;
    sbTransfere: TSpeedButton;
    // sbmatricial: TSpeedButton;
    sbDigital: TSpeedButton;
    SBExporta: TSpeedButton;
    sbExcel: TSpeedButton;
    ExcelApplication1: TExcelApplication;
    WordApplication1: TWordApplication;
    cbImprimeFolha: TCheckBox;
    sbExportaBB: TSpeedButton;
    SaveDialog1: TSaveDialog;
    ckTodos: TCheckBox;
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
    procedure dtData1Change(Sender: TObject);
    procedure SBchequeClick(Sender: TObject);
    procedure sbReciboClick(Sender: TObject);
    procedure sgRelatorioEnter(Sender: TObject);
    procedure sgRelatorioExit(Sender: TObject);
    procedure Datatar2Change(Sender: TObject);
    procedure cbImprimeFolhaClick(Sender: TObject);

    procedure sbDigitalClick(Sender: TObject);
    procedure sbmatricialClick(Sender: TObject);
    procedure SBExportaClick(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure sbTransfereClick(Sender: TObject);
    procedure sbExportaBBClick(Sender: TObject);
    procedure ckTodosClick(Sender: TObject);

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
      adocltcad: TAdoDAtaSet;
      adoavulso: TAdoDAtaSet;
      folhavirtual: TAdoDAtaSet;
      procedure MonteStringGrid;

      function VlrAdiant(tcod: string; tdata: TDateTime): double;
      procedure ImprimeFolhaCLT;
      procedure ImprimeFolhaTarefeiro;
      procedure ImprimeFolhaAdiant;
      procedure ImprimeCompactFolhaAdiant;
      procedure ImprimeCompactFolhaCLT;
      procedure ImprimeCompactFolhaTarefeiro;

      // procedure ImprimeRescisao;

      // function sbTransfereDemi: Boolean;
      function PesquisadeAdiantamentos: Boolean;

      function Trig_INC_PgRC(DataSet: TDataSet): Boolean;
      function Pre_Inc_Det1(DataSet: TDataSet): Boolean;
      function Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
      procedure tblMovFinBeforePost(DataSet: TDataSet);
      procedure tblCtaCentroBeforePost(DataSet: TDataSet);

      function PesqAdiantDemitido(tcodcad: string): double;
      { Private declarations }


     function ConstruaFolhaVirtual(DataSet: TDataSet): TAdoDataSet;

    public
      inicio, fim: TDateTime;
      oPesquisa: TPesquisa;
      oTab: TObjTabCoop;
      Recalcula: Boolean;
      ListaServico: TStrings;
      ListaTRansf: TStrings;
      ListaRescisao: TStrings;
      oRegTotais: TRegRelatorio;
      oAtualFolha: TAtualizaFolha_Cliente;
      eCheque: Boolean;
      procedure Filtro;
      procedure Filtro_Gleba;
      procedure Filtro_Servico;
      procedure FiltroAdiant;
      procedure FiltroMensal;
      procedure Sefip;
      procedure MonteTransferencia;
      Procedure SimulaPassivo;
      procedure ImprimeReciboExcel;

  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): Boolean;

  // function PesquisaIgualdade(tsubvalor, tcampo: string): Boolean;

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

var
  FrmRelOutros: TFrmRelOutros;

implementation

{$ifndef QR}
uses fqrGeral, fEscolhaBco, fImpRecibo, //fqrTarefa,
  fQrAdiant, fFiltroPgrc, ffiltrofinan, fQRCLTCompact,
  fQRCLTAssina, fImpMatrizFolha, fSdoExporta, U_dmadoFinan;
{$else}
uses  fEscolhaBco, fImpRecibo,
   fFiltroPgrc, ffiltrofinan,
   fImpMatrizFolha, fSdoExporta, U_dmadoFinan;

{$endif}

{$R *.DFM}

procedure TFrmRelOutros.dtData1Enter(Sender: TObject);
begin
  // with sender as TDAteTimePicker do
  // Date := UltimodiaMes(date);
end;

procedure TFrmRelOutros.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin
  // rbrelatorio.items.add('Folha  CLT(diaristas)');
  // rbrelatorio.items.add('Adiantamento CLT');
  // rbrelatorio.items.add('Transf.Rescisões ');
  // rbrelatorio.items.add('Passivo Trab.');

  // rbrelatorio.items.add('SEFIP');

  adocltfolha := TAdoDAtaSet.Create(self);
  adocltadian := TAdoDAtaSet.Create(self);
  adocltcad := TAdoDAtaSet.Create(self);
  adoavulso := TAdoDAtaSet.Create(self);

    adocltcad := DevolveQuery
    ('SElect CODCAD as TRAB ,NOMECAD as Nome,SETOR,' +
    'MENSALISTA,conta1,banco1,agencia1,cpf,end_rua,end_cid,end_uf,end_cep   from cltcad where id = 0', dmadofinan.PATH_TRABALHO, '',
    adocltcad);

  folhavirtual := ConstruaFolhaVirtual(adocltcad);


  dataUltAtual := 0;
  tipoUltAtual := '-1';

  oRegTotais := TRegRelatorio.Create;

  ListaServico := TStringList.Create;
  ListaTRansf := TStringList.Create;
  ListaRescisao := TStringList.Create;

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  dtCheque.Date := dtData1.Date;

  DecodeDate(Date, Ano, Mes, Dia);

  datatar1.Date := EncodeDate(Ano, Mes, 01);
  Datatar2.Date := dtData1.Date;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  sbImprime.enabled := false;
  sbDigital.Visible := false;
  sbExcel.Visible := false;
  // cbImprimeFolha.Visible := false;
  cbImprimeFolha.Checked := true;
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

  oAtualFolha := TAtualizaFolha_Cliente.Create(self);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  // dmadofinan.UD_SERVER+dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

  SimbolosFolha := TStringList.Create;

end;

procedure TFrmRelOutros.FormDestroy(Sender: TObject);
begin
  oRegTotais.Free;
  ListaServico.Destroy;
  ListaTRansf.Destroy;
  ListaRescisao.Destroy;
  oPesquisa.Destroy;
  oAtualFolha.Destroy;
  SimbolosFolha.Destroy;
end;

procedure TFrmRelOutros.Filtro_Servico;
var
  i, j, ind, indnum, indser, z: integer;
  tret: Boolean;
  oServ: TREgServico;
  tindexName, tindexName2: string;
  tactive, tactive2: Boolean;
  inicio: TDateTime;
  Ano, Mes, Dia: word;
  adocltfolha: TAdoDAtaSet;
  sqlstring, datastring, str, strgroup: string;

begin
  ListaServico.Clear;
  adocltfolha := TAdoDAtaSet.Create(self);
  str := 'SELECT   CLTFOLHA.num_mod, CLTFOLHA.CODSER,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    + ' SUM(CLTFOLHA.QUANT) AS QUANT,SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM            CLTFOLHA ' +
    ' WHERE       (substr(dtos(CLTFOLHA.data), 1, 6) = ''' +
    formatdatetime('yyyymm', fim) + ''') AND ' + ' CLTFOLHA.num_mod <> '''' ';

  strgroup := ' GROUP BY CLTFOLHA.num_mod, CLTFOLHA.CODSER ';

  strgroup := strgroup + ' ORDER BY CLTFOLHA.num_mod, CLTFOLHA.CODSER'; //

  // trocar setor por substr(centro,1,2)...
  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  with adocltfolha do
    begin
      first;
      while not(Eof = true) do
        begin

          ind := ListaServico.IndexOf(FieldbyName('NUM_MOD').asString +
            FieldbyName('CODSER').asString);
          if ind = -1 then
            begin
              oServ := TREgServico.Create;
              with oServ do
                begin
                  NUMMOD := FieldbyName('NUM_MOD').asString;
                  CODSER := FieldbyName('CODSER').asString;
                  SALARIO := 0;
                  FGTS := 0;
                  FERIAS := 0;
                  DECIMO := 0;
                  EDUC := 0;
                  TERC := 0;
                  CUSTOTOT := 0;
                  QUANT := 0;
                end;
              ListaServico.AddObject(FieldbyName('NUM_MOD').asString +
                FieldbyName('CODSER').asString, oServ);
              ind := ListaServico.IndexOf(FieldbyName('NUM_MOD').asString +
                FieldbyName('CODSER').asString);
            end
          else
            oServ := TREgServico(ListaServico.Objects[ind]);

          with oServ do
            begin
              //
              EDUC := EDUC + FieldbyName('EDUC').asFloat; //
              TERC := TERC + FieldbyName('TERC').asFloat; //
              FGTS := FGTS + FieldbyName('FGTS').asFloat; //
              DECIMO := DECIMO + FieldbyName('DECIMO').asFloat; // + fgts_dec
              FERIAS := FERIAS + FieldbyName('FERIAS').asFloat; // + fgts_fe

              SALARIO := SALARIO + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('VLR_HXS').asFloat;

              QUANT := QUANT + FieldbyName('QUANT').asFloat;
              CUSTOTOT := (SALARIO + FGTS + FERIAS + DECIMO + EDUC + TERC);
            end;

          ListaServico.Objects[ind] := oServ;
          next;

        end;
    end;
  adocltfolha.Destroy;
END;

procedure TFrmRelOutros.Filtro_Gleba;
var
  i, j, ind, indnum, indser, z: integer;
  tret: Boolean;
  oCOD: TRegCOD;
  oNumMod: TRegNumMod;
  oCodSer: TRegCodSer;
  tindexName, tindexName2: string;
  tactive, tactive2: Boolean;
  inicio: TDateTime;
  Ano, Mes, Dia: word;
  sqlstring, datastring, str, strgroup: string;

begin
  ListaServico.Clear;

  str := 'SELECT   CLTFOLHA.trab, CLTFOLHA.num_MOD,CLTFOLHA.CODSER,CLTCAD.nomecad,  CLTCAD.MENSALISTA,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    + ' SUM(CLTFOLHA.QUANT) AS QUANT,SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM            CLTFOLHA, CLTCAD ' +
    ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')';

  strgroup :=
    ' GROUP BY  CLTFOLHA.trab, CLTFOLHA.num_MOD,CLTFOLHA.CODSER,CLTCAD.nomecad,  CLTCAD.MENSALISTA ';

  strgroup := strgroup + ' ORDER BY CLTCAD.nomecad '; //

  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);
  with adocltfolha do
    begin
      first;
      while not(Eof = true) do
        begin

          ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
          if ind = -1 then
            begin
              oCOD := TRegCOD.Create;
              with oCOD do
                begin
                  BVALOR := 0;
                  VALOR := 0; // 3 liquido
                  ListaNumMod := TStringList.Create; // 11
                  COD := FieldbyName('NOMECAD').asString;
                end;
              ListaServico.AddObject(FieldbyName('TRAB').asString, oCOD);
              ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
            end
          else
            oCOD := TRegCOD(ListaServico.Objects[ind]);

          with oCOD do
            begin
              VALOR := VALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat;
              BVALOR := BVALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('FERIAS').asFloat +
                FieldbyName('FGTS').asFloat +
              // FieldbyName('FGTS_DEC').asFloat + FieldbyName('FGTS_FE').asFloat +
                FieldbyName('DECIMO').asFloat + FieldbyName('EDUC').asFloat +
                FieldbyName('TERC').asFloat;
            end;

          indnum := oCOD.ListaNumMod.IndexOf(FieldbyName('NUM_MOD').asString);
          if indnum = -1 then
            begin
              oNumMod := TRegNumMod.Create;
              with oNumMod do
                begin
                  ListaCodSer := TStringList.Create;
                  BVALOR := 0; // 2 bruto
                  VALOR := 0; // 3 liquido
                  NUMMOD := FieldbyName('NUM_MOD').asString;
                  // aqui entra a funcao de adiantamento
                end;
              oCOD.ListaNumMod.AddObject(FieldbyName('NUM_MOD')
                .asString, oNumMod);
              indnum := oCOD.ListaNumMod.IndexOf(FieldbyName('NUM_MOD')
                .asString);
            end
          else
            oNumMod := TRegNumMod(oCOD.ListaNumMod.Objects[indnum]);

          with oNumMod do
            begin
              VALOR := VALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat;
              BVALOR := BVALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('FERIAS').asFloat +
                FieldbyName('FGTS').asFloat + FieldbyName('DECIMO').asFloat +
                FieldbyName('EDUC').asFloat + FieldbyName('TERC').asFloat;
            end;

          indser := oNumMod.ListaCodSer.IndexOf(FieldbyName('CODSER').asString);
          if indser = -1 then
            begin
              oCodSer := TRegCodSer.Create;
              with oCodSer do
                begin
                  BVALOR := 0;
                  VALOR := 0;
                  QUANT := 0;
                  CODSER := FieldbyName('CODSER').asString;
                end;
              oNumMod.ListaCodSer.AddObject(FieldbyName('CODSER')
                .asString, oCodSer);
              indser := oNumMod.ListaCodSer.IndexOf(FieldbyName('CODSER')
                .asString);
            end
          else
            oCodSer := TRegCodSer(oNumMod.ListaCodSer.Objects[indser]);

          with oCodSer do
            begin
              VALOR := VALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat;

              BVALOR := BVALOR + FieldbyName('SALARIO').asFloat +
                FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA').asFloat +
                FieldbyName('VLR_HXN').asFloat + FieldbyName('FERIAS').asFloat +
                FieldbyName('FGTS').asFloat +
              // FieldbyName('FGTS_DEC').asFloat + FieldbyName('FGTS_FE').asFloat +
                FieldbyName('DECIMO').asFloat + FieldbyName('EDUC').asFloat +
                FieldbyName('TERC').asFloat;
              QUANT := QUANT + FieldbyName('QUANT').asFloat;
            end;
          oNumMod.ListaCodSer.Objects[indser] := oCodSer;
          oCOD.ListaNumMod.Objects[indnum] := oNumMod;
          ListaServico.Objects[ind] := oCOD;
          next;
        end;
    end;

end;

procedure TFrmRelOutros.Filtro;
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
  strgroup, sqlstring, datastring, str, strreaj: string;
  adocltfolhaponto: TAdoDAtaSet;
  fator, tsalbase: double;
begin
  ListaServico.Clear;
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

  str := 'SELECT   CLTFOLHA.trab, substr(CLTCAD.GLECAD,1,2) as glecad1, CLTCAD.nomecad, CLTCAD.SALBASE, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria, CLTCAD.MENSALISTA,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    + ' SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM            CLTFOLHA, CLTCAD ' +
    ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')';

  if cbImposto.Checked then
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
    end;
  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup :=
    ' GROUP BY CLTFOLHA.trab, glecad1,CLTCAD.nomecad, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE ';

  if rbOrdem.itemindex = 1 then
    strgroup := strgroup + ' ORDER BY glecad1,CLTFOLHA.trab' //
  else if rbOrdem.itemindex = 2 then
    strgroup := strgroup + ' ORDER BY NOMECAD '; //

  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  str := 'SELECT   CLTFOLHA.trab,substr(CLTCAD.GLECAD,1,2) as glecad1, CLTFOLHA.ponto '
    + ' FROM    CLTFOLHA, CLTCAD ' +
    ' WHERE    CLTFOLHA.trab = CLTCAD.codcad  AND (alltrim(CLTFOLHA.ponto) <> '''') '
    + ' AND (substr(dtos(CLTFOLHA.data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''')' +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup := ' ORDER BY glecad1,CLTFOLHA.trab ';

  str := str + sqlstring + strgroup;

  adocltfolhaponto := TAdoDAtaSet.Create(self);
  adocltfolhaponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltfolhaponto);
  // adocltfolhaponto.first;
  with adocltfolha do
    begin
      // if active = false then
      // active := true;
      first;
      while not Eof do
        begin
          if chekMensalista.Checked then
            begin
              if (FieldbyName('MENSALISTA').asString <> 'X') then
                begin
                  next;
                  continue;
                end;
            end
          else
            begin
              if (FieldbyName('MENSALISTA').asString = 'X') then
                begin
                  next;
                  continue;
                end;
            end;

          if cbImposto.Checked then
            begin
              fator := FieldbyName('SALBASE').asFloat;

              if fator = 0 then
                fator := 1;
              if (adocltreaj.FieldbyName('TRAB').asString <
                FieldbyName('CODCAD').asString) then
                begin
                  while not adocltreaj.Eof and
                    (adocltreaj.FieldbyName('TRAB').asString <
                    FieldbyName('CODCAD').asString) do
                    adocltreaj.next;
                end;
              while not adocltreaj.Eof and
                (adocltreaj.FieldbyName('TRAB').asString = FieldbyName('CODCAD')
                .asString) do
                begin
                  fator := ptRound
                    (fator * (1 + (adocltreaj.FieldbyName('REAJ').asFloat /
                    100)), 4);
                  adocltreaj.next;
                end;
              tsalbase := ptRound(fator * oAtualFolha.salmin, 2);
            end;

          // colocar o filtro aqui
          ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
          if ind = -1 then
            begin
              oReg := TRegRelatorio.Create;
              with oReg do
                begin
                  SALARIO := 0; //
                  INSS := 0; //
                  TXINSS := 0;
                  BASEIRF := 0;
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
                  SALLIQ := 0;
                  NOME := FieldbyName('NOMECAD').asString;
                  COD := FieldbyName('TRAB').asString;
                  CONTABANCO := FieldbyName('CONTA1').asString;
                  ADIANT := VlrAdiant(COD, inicio);
                  CBO := FieldbyName('CBO').asString;
                  CATEGORIA := FieldbyName('CATEGORIA').asString;
                  data := fim;
                  if cbImposto.Checked then
                    ISIND := ptRound(tsalbase / 30, 2);
                  for i := 1 to 16 do
                    begin
                      Ponto1[i] := '  ';
                      ponto2[i] := '  ';
                    end;
                  mensalista := chekMensalista.Checked;
                end;
              ListaServico.AddObject(FieldbyName('TRAB').asString, oReg);
              ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
            end
          else
            oReg := TRegRelatorio(ListaServico.Objects[ind]);

          with oReg do
            begin
              SALARIO := FieldbyName('SALARIO').asFloat; //
              GRATIF := FieldbyName('GRATIF').asFloat;
              INSS := FieldbyName('INSS').asFloat; //
              IRFONTE := FieldbyName('IRFONTE').asFloat; //
              SALFAM := FieldbyName('SALFAM').asFloat; //
              EDUC := FieldbyName('EDUC').asFloat; //
              TERC := FieldbyName('TERC').asFloat; //
              FGTS := FieldbyName('FGTS').asFloat; //
              DECIMO := FieldbyName('DECIMO').asFloat;
              FERIAS := FieldbyName('FERIAS').asFloat;
              VLR_HXA := FieldbyName('VLR_HXA').asFloat; //
              HX := FieldbyName('HX').asFloat; //
              VLR_HXN := FieldbyName('VLR_HXN').asFloat; //
              HXA := FieldbyName('HXA').asFloat; //
              HXN := FieldbyName('HXN').asFloat; //
              VLR_HXS := FieldbyName('VLR_HXS').asFloat; // mlsa
              SALLIQ := SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
                SALFAM - INSS;
              adocltfolhaponto.Filter := '(Glecad1 = ''' +
                FieldbyName('glecad1').asString + ''') AND ' + ' (TRAB = ''' +
                FieldbyName('TRAB').asString + ''')';
              adocltfolhaponto.Filtered := true;

              while (not adocltfolhaponto.Eof) do
                begin
                  z := 0;
                  j := 1;
                  while z < length(adocltfolhaponto.FieldbyName('PONTO')
                    .asString) do
                    begin
                      if z < 30 then
                        Ponto1[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2)
                      else
                        ponto2[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2);
                      INC(z, 2);
                      if z = 30 then
                        j := 1
                      else
                        INC(j, 1);
                    end;
                  adocltfolhaponto.next;
                end;
              // end;
            end;
          ListaServico.Objects[ind] := oReg;
          if oReg <> nil then
            begin
              with oRegTotais do
                begin
                  SALARIO := SALARIO + oReg.SALARIO;
                  GRATIF := GRATIF + oReg.GRATIF;
                  INSS := INSS + oReg.INSS; //
                  IRFONTE := IRFONTE + oReg.IRFONTE; //
                  SALFAM := SALFAM + oReg.SALFAM; //
                  EDUC := EDUC + oReg.EDUC; //
                  TERC := TERC + oReg.TERC; //
                  FGTS := FGTS + oReg.FGTS; //
                  DECIMO := DECIMO + oReg.DECIMO; // + fgts_dec
                  FERIAS := FERIAS + oReg.FERIAS; // + fgts_fe
                  VLR_HXA := VLR_HXA + oReg.VLR_HXA; //
                  HX := HX + oReg.HX; //
                  VLR_HXN := VLR_HXN + oReg.VLR_HXN; //
                  HXA := HXA + oReg.HXA; //
                  HXN := HXN + oReg.HXN; //
                  VLR_HXS := VLR_HXS + oReg.VLR_HXS; // mlsa
                  ADIANT := ADIANT + oReg.ADIANT;
                  SALLIQ := SALLIQ + oReg.SALLIQ;
                  mensalista := oReg.mensalista;
                end;
            end;
          next;
        end;
    end;

end;

procedure TFrmRelOutros.FiltroMensal;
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
  strgroup, sqlstring, datastring, str, strreaj: string;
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
  if cbImposto.Checked then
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
    end;

  str := 'SELECT   CLTFOLHA.trab, CLTCAD.GLECAD ,' +
    ' CLTCAD.nomecad, CLTCAD.SALBASE, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,'
    + ' CLTCAD.MENSALISTA,CLTCAD.SETOR,' +
    'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP,'
    + 'SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, ' +
    ' SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM            CLTFOLHA, CLTCAD ' +
    ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')';

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup :=
    ' GROUP BY CLTFOLHA.trab, glecad,CLTCAD.nomecad, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE,CLTCAD.SETOR,'
    + 'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP';

  if rbOrdem.itemindex = 1 then
    strgroup := strgroup + ' ORDER BY CLTCAD.SETOR,CLTCAD.NOMECAD' //
  else if rbOrdem.itemindex = 2 then
    strgroup := strgroup + ' ORDER BY NOMECAD '; //

  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;

  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  { str := 'SELECT   CLTFOLHA.trab,substr(CLTCAD.GLECAD,1,2) as glecad1, CLTFOLHA.ponto '
    + ' FROM    CLTFOLHA, CLTCAD ' +
    ' WHERE    CLTFOLHA.trab = CLTCAD.codcad  AND (alltrim(CLTFOLHA.ponto) <> '''') '
    + ' AND (substr(dtos(CLTFOLHA.data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''')' +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

    strgroup := ' ORDER BY glecad1,CLTFOLHA.trab ';
  }

  str := 'SELECT   CLTFOLHA.trab, CLTFOLHA.ponto ' + ' FROM    CLTFOLHA ' +
    ' WHERE    (alltrim(CLTFOLHA.ponto) <> '''') ' +
    ' AND (substr(dtos(CLTFOLHA.data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''') '; // +
  // ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
  // + formatdatetime('yyyymm', fim) + '''))';

  strgroup := ' ORDER BY CLTFOLHA.trab ';

  str := str + strgroup;

  adocltfolhaponto := TAdoDAtaSet.Create(self);
  adocltfolhaponto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltfolhaponto);

  str := 'SELECT TRAB, SUM(ADIANT) as adiant FROM CLTADIAN WHERE (SUBSTR(DTOS(DATA),1,6) = '''
    + formatdatetime('yyyymm', fim) + ''') GROUP BY TRAB';
  adocltadiantamento := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    adocltadiantamento);

  // adocltfolhaponto.first;
  with adocltfolha do
    begin
      first;
      while not Eof do
        begin
          if not ckTodos.Checked then
          begin
          if chekMensalista.Checked then
            begin
              if (FieldbyName('MENSALISTA').asString <> 'X') then
                begin
                  next;
                  continue;
                end;
            end
          else
            begin
              if (FieldbyName('MENSALISTA').asString = 'X') then
                begin
                  next;
                  continue;
                end;
            end;
          end;
          if cbImposto.Checked then
            begin
              fator := FieldbyName('SALBASE').asFloat;
              if fator = 0 then
                fator := 1;
              if (adocltreaj.FieldbyName('TRAB').asString <
                FieldbyName('CODCAD').asString) then
                begin
                  while not adocltreaj.Eof and
                    (adocltreaj.FieldbyName('TRAB').asString <
                    FieldbyName('CODCAD').asString) do
                    adocltreaj.next;
                end;
              while not adocltreaj.Eof and
                (adocltreaj.FieldbyName('TRAB').asString = FieldbyName('CODCAD')
                .asString) do
                begin
                  fator := ptRound
                    (fator * (1 + (adocltreaj.FieldbyName('REAJ').asFloat /
                    100)), 4);
                  adocltreaj.next;
                end;
              tsalbase := ptRound(fator * oAtualFolha.salmin, 2);
            end;

          // colocar o filtro aqui
          ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
          if ind = -1 then
            begin
              oReg := TRegRelatorio.Create;
              with oReg do
                begin
                  SALARIO := 0; //
                  INSS := 0; //
                  TXINSS := 0;
                  BASEIRF := 0;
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
                  SALLIQ := 0;
                  NOME := FieldbyName('NOMECAD').asString;
                  COD := FieldbyName('TRAB').asString;
                  CONTABANCO := FieldbyName('CONTA1').asString;
                  BANCO1 := FieldbyName('BANCO1').asString;
                  AGENCIA1 := FieldbyName('AGENCIA1').asString;
                  CPF := FieldbyName('CPF').asString;
                  END_RUA := FieldbyName('END_RUA').asString;
                  END_CID := FieldbyName('END_CID').asString;
                  END_UF := FieldbyName('END_UF').asString;
                  END_CEP := FieldbyName('END_CEP').asString;
                  adocltadiantamento.Filter := 'TRAB = ''' + COD + '''';
                  adocltadiantamento.Filtered := true;
                  if (adocltadiantamento.RecordCount > 0) then
                    ADIANT := adocltadiantamento.FieldbyName('ADIANT').asFloat;
                  // VlrAdiant(COD, inicio);
                  CBO := FieldbyName('CBO').asString;
                  CATEGORIA := FieldbyName('CATEGORIA').asString;
                  data := fim;
                  if cbImposto.Checked then
                    ISIND := ptRound(tsalbase / 30, 2);
                  for i := 1 to 16 do
                    begin
                      Ponto1[i] := '  ';
                      ponto2[i] := '  ';
                    end;
                  mensalista := chekMensalista.Checked;
                end;
              ListaServico.AddObject(FieldbyName('TRAB').asString, oReg);
              ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
            end
          else
            oReg := TRegRelatorio(ListaServico.Objects[ind]);

          with oReg do
            begin
              SALARIO := FieldbyName('SALARIO').asFloat; //
              GRATIF := FieldbyName('GRATIF').asFloat;
              INSS := FieldbyName('INSS').asFloat; //
              IRFONTE := FieldbyName('IRFONTE').asFloat; //
              SALFAM := FieldbyName('SALFAM').asFloat; //
              EDUC := FieldbyName('EDUC').asFloat; //
              TERC := FieldbyName('TERC').asFloat; //
              FGTS := FieldbyName('FGTS').asFloat; //
              DECIMO := FieldbyName('DECIMO').asFloat;
              FERIAS := FieldbyName('FERIAS').asFloat;
              VLR_HXA := FieldbyName('VLR_HXA').asFloat; //
              HX := FieldbyName('HX').asFloat; //
              VLR_HXN := FieldbyName('VLR_HXN').asFloat; //
              HXA := FieldbyName('HXA').asFloat; //
              HXN := FieldbyName('HXN').asFloat; //
              VLR_HXS := FieldbyName('VLR_HXS').asFloat; // mlsa
              SALLIQ := SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
                SALFAM - INSS;
              { adocltfolhaponto.Filter := '(Glecad1 = ''' +
                FieldbyName('glecad1').asString + ''') AND ' + ' (TRAB = ''' +
                FieldbyName('TRAB').asString + ''')'; }
              adocltfolhaponto.Filter := ' (TRAB = ''' + FieldbyName('TRAB')
                .asString + ''')';

              adocltfolhaponto.Filtered := true;

              while (not adocltfolhaponto.Eof) do
                begin
                  z := 0;
                  j := 1;
                  while z < length(adocltfolhaponto.FieldbyName('PONTO')
                    .asString) do
                    begin
                      if z < 30 then
                        Ponto1[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2)
                      else
                        ponto2[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2);
                      INC(z, 2);
                      if z = 30 then
                        j := 1
                      else
                        INC(j, 1);
                    end;
                  adocltfolhaponto.next;
                end;
              // end;
            end;
          ListaServico.Objects[ind] := oReg;
          if oReg <> nil then
            begin
              with oRegTotais do
                begin
                  SALARIO := SALARIO + oReg.SALARIO;
                  GRATIF := GRATIF + oReg.GRATIF;
                  INSS := INSS + oReg.INSS; //
                  IRFONTE := IRFONTE + oReg.IRFONTE; //
                  SALFAM := SALFAM + oReg.SALFAM; //
                  EDUC := EDUC + oReg.EDUC; //
                  TERC := TERC + oReg.TERC; //
                  FGTS := FGTS + oReg.FGTS; //
                  DECIMO := DECIMO + oReg.DECIMO; // + fgts_dec
                  FERIAS := FERIAS + oReg.FERIAS; // + fgts_fe
                  VLR_HXA := VLR_HXA + oReg.VLR_HXA; //
                  HX := HX + oReg.HX; //
                  VLR_HXN := VLR_HXN + oReg.VLR_HXN; //
                  HXA := HXA + oReg.HXA; //
                  HXN := HXN + oReg.HXN; //
                  VLR_HXS := VLR_HXS + oReg.VLR_HXS; // mlsa
                  ADIANT := ADIANT + oReg.ADIANT;
                  SALLIQ := SALLIQ + oReg.SALLIQ;
                  mensalista := oReg.mensalista;
                end;
            end;
          next;
        end;
    end;

end;

procedure TFrmRelOutros.FiltroAdiant;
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

  sqlstring, datastring, str, strgroup: string;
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
     'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP,'+
    'CLTCAD.SALBASE, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria, CLTCAD.MENSALISTA,CLTCAD.SETOR, '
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
    ' GROUP BY CLTADIAN.trab, CLTCAD.glecad,CLTCAD.nomecad, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE,CLTCAD.SETOR, '+
       'CLTCAD.BANCO1,CLTCAD.AGENCIA1,CLTCAD.CPF,CLTCAD.END_RUA,CLTCAD.END_CID,CLTCAD.END_UF,CLTCAD.END_CEP';

  if rbOrdem.itemindex = 1 then
    strgroup := strgroup + ' ORDER BY CLTCAD.SETOR,CLTCAD.NOMECAD ' //
  else if rbOrdem.itemindex = 2 then
    strgroup := strgroup + ' ORDER BY NOMECAD '; //

  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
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

  with adocltadian do
    begin
      if active = false then
        active := true;
      first;

      while not Eof do
        begin

          if FieldbyName('ADIANT').asFloat = 0 then
            begin
              next;
              continue;
            end;
          if not ckTodos.Checked then
          begin
          if chekMensalista.Checked then
            begin
              if (FieldbyName('MENSALISTA').asString <> 'X') then
                // (pos('RURAL',adocltcad.FieldbyName('CATEGORIA').asString) <> 0) or
                begin
                  next;
                  continue;
                end;
            end
          else
            begin
              if (FieldbyName('MENSALISTA').asString = 'X') then
                begin
                  next;
                  continue;
                end;
            end;

          end;
          // colocar o filtro aqui
          ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
          if ind = -1 then
            begin
              oReg := TRegRelatorio.Create;
              with oReg do
                begin
                  SALARIO := 0; //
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
                  NOME := FieldbyName('NOMECAD').asString;
                  COD := FieldbyName('TRAB').asString;
                  CONTABANCO := FieldbyName('CONTA1').asString;
                  BANCO1 := FieldbyName('BANCO1').asString;
                  AGENCIA1 := FieldbyName('AGENCIA1').asString;
                  CPF := FieldbyName('CPF').asString;
                  END_RUA := FieldbyName('END_RUA').asString;
                  END_CID := FieldbyName('END_CID').asString;
                  END_UF := FieldbyName('END_UF').asString;
                  END_CEP := FieldbyName('END_CEP').asString;
                  SALLIQ := 0;

                  data := oAtualFolha.fim;
                  for i := 1 to 16 do
                    begin
                      Ponto1[i] := '  ';
                      ponto2[i] := '  ';
                    end;

                end;
              ListaServico.AddObject(FieldbyName('TRAB').asString, oReg);
              ind := ListaServico.IndexOf(FieldbyName('TRAB').asString);
            end
          else
            oReg := TRegRelatorio(ListaServico.Objects[ind]);

          adocltfolhaponto.Filter := ' (TRAB = ''' + FieldbyName('TRAB')
            .asString + ''')';
          adocltfolhaponto.Filtered := true;
          // adocltfolhaponto.FieldByName('glecad1').AsString+adocltfolhaponto.FieldByName('TRAB').AsString = FieldByName('glecad1').AsString+FieldByName('TRAB').AsString )

          with oReg do
            begin
              SALARIO := SALARIO + FieldbyName('ADIANT').asFloat; //
              SALLIQ := SALARIO;
              while (not adocltfolhaponto.Eof) do
                begin
                  z := 0;
                  j := 1;
                  while z < length(adocltfolhaponto.FieldbyName('PONTO')
                    .asString) do
                    begin
                      if z < 30 then
                        Ponto1[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2)
                      else
                        ponto2[j] :=
                          copy(adocltfolhaponto.FieldbyName('PONTO').asString,
                          (z + 1), 2);
                      INC(z, 2);
                      if z = 30 then
                        j := 1
                      else
                        INC(j, 1);
                    end;
                  adocltfolhaponto.next;
                end;
            end;
          ListaServico.Objects[ind] := oReg;
          if oReg <> nil then
            with oRegTotais do
            begin
              SALARIO := SALARIO + oReg.SALARIO;

            end;
          next;
        end;

    end;
end;

procedure TFrmRelOutros.sbConsultaClick(Sender: TObject);
var

  vCursor: TCursor;

  Ano, Mes, Dia: word;
  // ofolhaatualserver : TAtualizaFolha;
  // ClassTeste : TServerMethods1Client;
  // resultado :  TJSONArray;
  i: integer;
begin
  eCheque := false;
  ListaServico.Clear;
  if (rbRelatorio.itemindex = 4) then
    oAtualFolha.Tipo := 'A'
  else
    oAtualFolha.Tipo := ''; // para adiantamento 'A';

  vCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  if (dataUltAtual = 0) or (trunc(dataUltAtual) <> trunc(dtData1.DateTime)) or
    (tipoUltAtual <> oAtualFolha.Tipo) then
    begin
      DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
      oAtualFolha.inicio := EncodeDate(Ano, Mes, 1);
      oAtualFolha.fim := UltimodiaMes(dtData1.DateTime);
      inicio := EncodeDate(Ano, Mes, 1);
      fim := UltimodiaMes(dtData1.DateTime);
      oAtualFolha.DataDigitada := dtData1.DateTime;

      oAtualFolha.salmin := oAtualFolha.Valor_SalMin(fim);
      oAtualFolha.FGTS := oAtualFolha.Valor_TaxaFGts(fim);

    end;
  // 7
  if (rbRelatorio.itemindex = 0) then
    Filtro
  else if (rbRelatorio.itemindex = 3) then
    FiltroMensal
  else if (rbRelatorio.itemindex = 2) then
    Filtro_Gleba
  else if (rbRelatorio.itemindex = 1) then
    Filtro_Servico
  else if (rbRelatorio.itemindex = 4) then
    FiltroAdiant
    // else if (rbRelatorio.itemindex = 5) then // 9
    // TransfDemitidos

  else if (rbRelatorio.itemindex = 5) then // 6// 10
    SimulaPassivo // TRansfDemitidos
  else if (rbRelatorio.itemindex = 6) then // 7
    Sefip // TRansfDemitidos
  else
    exit;

  Screen.cursor := vCursor;

  if (ListaServico.Count > 0) then
    begin
      // if (rbRelatorio.ItemIndex = 8) then
      // MonteTRansferencia
      // else
      if (rbRelatorio.itemindex = 5) then // or (rbRelatorio.itemindex = 6) then
        ShowMessage('MonteSimula nao Disponivel') // MonteDemitidoTransf
      else
        MonteStringGrid;

      sgRelatorio.SetFocus;
    end
  else
    begin
      sgRelatorio.RowCount := 0;
      ShowMessage('Sem Lançamentos! Atualize!');
    end;

  // oAtualFOlha.Destroy;
end;

procedure TFrmRelOutros.MonteStringGrid;
var
  i, ind, ind1, colunas, linhas, j: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  col_fixas: integer;
  oReg: TRegRelatorio;

  oCOD: TRegCOD;
  oNumMod: TRegNumMod;
  oCodSer: TRegCodSer;
  oServ: TREgServico;
  indnum, indser: integer;
  totais: array [1 .. 7] of double;
  Dia, Mes, Ano: word;
  oCheque: TRegistroFin;
  ntrab, salario_adiant: integer;

begin

  LimiteTrab := 16;

  pnString.Visible := true;
  if (rbRelatorio.itemindex = 0) or (rbRelatorio.itemindex = 3)
  // or (rbRelatorio.ItemIndex = 5)
  then
    col_fixas := 1
  else if rbRelatorio.itemindex = 2 then
    col_fixas := 1
  else
    col_fixas := 1;

  if (rbRelatorio.itemindex = 4) then
    begin
      DecodeDate(dtData1.DateTime, Ano, Mes, Dia);
      salario_adiant := Cod_A + Dia + 1;
    end;

  if (rbRelatorio.itemindex = 4) then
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

      if (rbRelatorio.itemindex = 0) then
        begin
          ColCount := col_fixas + CUSTOTOT_A;
          Cells[colunas, linhas] := 'Nome ';
          ColWidths[colunas] := 45 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Codigo';
          ColWidths[colunas] := 6 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Dias',
            ColWidths[colunas], false);
          ColWidths[colunas] := 8 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Salario',
            ColWidths[colunas], false);
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'H.E.50%',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'H.E.100%',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Gratif',
            ColWidths[colunas], false);
          ColWidths[colunas] := 8 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'S.BRUTO',
            ColWidths[colunas], false);
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'INSS',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Sal.Fam.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Adiant.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Sal.Liquido',
            ColWidths[colunas], false);
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, ' FGTS',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Sal.Educ.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, ' Terc.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Prov Fer.& Dec.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Custo Total',
            ColWidths[colunas], false);
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          linhas := FixedRows;

          for ind := 0 to ListaServico.Count - 1 do
            begin
              oReg := TRegRelatorio(ListaServico.Objects[ind]);
              if (RowCount - 1) < linhas then
                RowCount := linhas + 1;

              with oReg do
                begin
                  Cells[Nome_A, linhas] := NOME;
                  Cells[Cod_A, linhas] := oReg.COD;
                  Cells[DIAS_A, linhas] :=
                    completestring(Canvas, floattostrf(ptRound((HX / 8), 2),
                    ffnumber, 8, 2), ColWidths[DIAS_A], false);

                  Cells[Salario_A, linhas] :=
                    completestring(Canvas, floattostrf(SALARIO, ffnumber, 10,
                    2), ColWidths[Salario_A], false);

                  Cells[HE50_A, linhas] :=
                    completestring(Canvas, floattostrf(VLR_HXA + VLR_HXS,
                    ffnumber, 9, 2), ColWidths[HE50_A], false);
                  Cells[HE100_A, linhas] :=
                    completestring(Canvas, floattostrf(VLR_HXN, ffnumber, 9, 2),
                    ColWidths[HE100_A], false);

                  Cells[GRATIF_A, linhas] :=
                    completestring(Canvas, floattostrf(GRATIF, ffnumber, 9, 2),
                    ColWidths[GRATIF_A], false);

                  Cells[SBRUTO_A, linhas] :=
                    completestring(Canvas,
                    floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN +
                    VLR_HXS), ffnumber, 10, 2), ColWidths[SBRUTO_A], false);

                  Cells[INSS_A, linhas] :=
                    completestring(Canvas, floattostrf(INSS, ffnumber, 9, 2),
                    ColWidths[INSS_A], false);
                  Cells[SALFAM_A, linhas] :=
                    completestring(Canvas, floattostrf(SALFAM, ffnumber, 9, 2),
                    ColWidths[SALFAM_A], false);
                  Cells[ADIANT_A, linhas] :=
                    completestring(Canvas, floattostrf(ADIANT, ffnumber, 9, 2),
                    ColWidths[ADIANT_A], false);

                  Cells[SALLIQ_A, linhas] :=
                    completestring(Canvas,
                    floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS
                    + SALFAM - INSS - ADIANT), ffnumber, 10, 2),
                    ColWidths[SALLIQ_A], false);

                  Cells[FGTS_A, linhas] :=
                    completestring(Canvas, floattostrf(FGTS, ffnumber, 9, 2),
                    ColWidths[FGTS_A], false);

                  Cells[EDUC_A, linhas] :=
                    completestring(Canvas, floattostrf(EDUC, ffnumber, 9, 2),
                    ColWidths[EDUC_A], false);

                  Cells[TERC_A, linhas] :=
                    completestring(Canvas, floattostrf(TERC, ffnumber, 9, 2),
                    ColWidths[TERC_A], false);

                  Cells[PROV_A, linhas] :=
                    completestring(Canvas, floattostrf((DECIMO + FERIAS),
                    ffnumber, 9, 2), ColWidths[PROV_A], false);

                  Cells[CUSTOTOT_A, linhas] :=
                    completestring(Canvas,
                    floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS
                    + FGTS + DECIMO + FERIAS + EDUC + TERC), ffnumber, 10, 2),
                    ColWidths[CUSTOTOT_A], false);
                  oCheque := TRegistroFin.Create;
                  oCheque.data := datetostr(dtCheque.Date);
                  oCheque.forn := NOME;
                  oCheque.VALOR :=
                    (SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS + SALFAM -
                    INSS - ADIANT);
                  oCheque.ctafinan := CONTABANCO;
                  oCheque.ListBMark := TList.Create;
                  oCheque.ListBMark.Add(oReg);

                  Objects[1, linhas] := oCheque;
                end;

              INC(linhas, 1);

            end;
          // coloca totais
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          with oRegTotais do
            begin
              Cells[Nome_A, linhas] := 'T O T A I S';

              Cells[Salario_A, linhas] :=
                completestring(Canvas, floattostrf(SALARIO, ffnumber, 10, 2),
                ColWidths[Salario_A], false);

              Cells[HE50_A, linhas] := completestring(Canvas,
                floattostrf(VLR_HXA + VLR_HXS, ffnumber, 9, 2),
                ColWidths[HE50_A], false);
              Cells[HE100_A, linhas] :=
                completestring(Canvas, floattostrf(VLR_HXN, ffnumber, 9, 2),
                ColWidths[HE100_A], false);

              Cells[GRATIF_A, linhas] :=
                completestring(Canvas, floattostrf(GRATIF, ffnumber, 8, 2),
                ColWidths[GRATIF_A], false);

              Cells[SBRUTO_A, linhas] :=
                completestring(Canvas,
                floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS),
                ffnumber, 10, 2), ColWidths[SBRUTO_A], false);
              Cells[INSS_A, linhas] := completestring(Canvas,
                floattostrf(INSS, ffnumber, 9, 2), ColWidths[INSS_A], false);
              Cells[SALFAM_A, linhas] :=
                completestring(Canvas, floattostrf(SALFAM, ffnumber, 9, 2),
                ColWidths[SALFAM_A], false);
              Cells[ADIANT_A, linhas] :=
                completestring(Canvas, floattostrf(ADIANT, ffnumber, 9, 2),
                ColWidths[ADIANT_A], false);
              Cells[SALLIQ_A, linhas] :=
                completestring(Canvas,
                floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
                SALFAM - INSS - ADIANT), ffnumber, 10, 2),
                ColWidths[SALLIQ_A], false);
              Cells[FGTS_A, linhas] := completestring(Canvas,
                floattostrf(FGTS, ffnumber, 9, 2), ColWidths[FGTS_A], false);
              Cells[EDUC_A, linhas] := completestring(Canvas,
                floattostrf(EDUC, ffnumber, 9, 2), ColWidths[EDUC_A], false);
              Cells[TERC_A, linhas] := completestring(Canvas,
                floattostrf(TERC, ffnumber, 9, 2), ColWidths[TERC_A], false);
              Cells[PROV_A, linhas] := completestring(Canvas,
                floattostrf((DECIMO + FERIAS), ffnumber, 9, 2),
                ColWidths[PROV_A], false);

              Cells[CUSTOTOT_A, linhas] :=
                completestring(Canvas,
                floattostrf((SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS +
                FGTS + DECIMO + FERIAS + EDUC + TERC), ffnumber, 10, 2),
                ColWidths[CUSTOTOT_A], false);
            end;

          if ListaServico.Count > 0 then
            eCheque := true;
        end
        { else
          if (rbRelatorio.ItemIndex = 5)  then
          begin
          ColCount := Col_Fixas + SALLIQ_F;
          Cells[colunas,linhas] :=  'Nome ';
          ColWidths[colunas] := 45 * ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] :=  'Codigo';
          ColWidths[colunas] := 6 * ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Dias',ColWidths[Colunas],false);
          ColWidths[colunas] := 5* ponto.x;
          INC(Colunas,1);


          Cells[colunas,linhas] := completestring(Canvas,'S.BRUTO',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'FERIAS',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'SAL.CONTRIB.',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);



          Cells[colunas,linhas] := completestring(Canvas,'DECIMO',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);



          Cells[colunas,linhas] := completestring(Canvas,'INSS ',ColWidths[Colunas],false);
          ColWidths[colunas] := 8 * ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Sal.Fam.',ColWidths[Colunas],false);
          ColWidths[colunas] := 8* ponto.x;
          INC(Colunas,1);


          Cells[colunas,linhas] := completestring(Canvas,' FGTS',ColWidths[Colunas],false);
          ColWidths[colunas] := 9* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Sal.Educ.',ColWidths[Colunas],false);
          ColWidths[colunas] := 9* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,' Terc.',ColWidths[Colunas],false);
          ColWidths[colunas] := 9* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Inss a Pagar*',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Folha Liq.',ColWidths[Colunas],false);
          ColWidths[colunas] := 10* ponto.x;
          INC(Colunas,1);


          linhas := FixedRows;

          for ind := 0 to ListaServico.Count - 1 do
          begin
          oReg := TRegRelatorio(ListaServico.Objects[ind]);
          if (RowCount-1) < linhas then
          RowCount := Linhas + 1 ;

          with oREg do begin
          Cells[Nome_F,linhas] := Nome;
          Cells[Cod_F,linhas] := oreg.cod;
          Cells[DIAS_F,linhas] :=
          CompleteString(Canvas,floattostrf(ptRound((HX/8),2),ffnumber,8,2),ColWidths[DIAS_F],false);

          Cells[SBRUTO_F,linhas] :=
          CompleteString(Canvas,floattostrf((SALARIO + GRATIF+ VLR_HXA + VLR_HXN+ VLR_HXS),ffnumber,10,2),ColWidths[SBRUTO_F],false);

          Cells[FERIAS_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALCONTRIB,ffnumber,10,2),ColWidths[FERIAS_F],false);

          Cells[SALCONTRIB_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALCONTRIB + (SALARIO + GRATIF+VLR_HXA + VLR_HXN+ VLR_HXS),ffnumber,10,2),ColWidths[SALCONTRIB_F],false);

          Cells[INSS_F,linhas] :=
          CompleteString(Canvas,floattostrf(INSS,ffnumber,9,2),ColWidths[INSS_F],false);
          Cells[SALFAM_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALFAM,ffnumber,9,2),ColWidths[SALFAM_F],false);


          Cells[FGTS_F,linhas] :=
          CompleteString(Canvas,floattostrf(FGTS,ffnumber,9,2),ColWidths[FGTS_F],false);

          Cells[EDUC_F,linhas] :=
          CompleteString(Canvas,floattostrf(EDUC,ffnumber,9,2),ColWidths[EDUC_F],false);

          Cells[TERC_F,linhas] :=
          CompleteString(Canvas,floattostrf(TERC,ffnumber,9,2),ColWidths[TERC_F],false);

          Cells[INSSPG_F,linhas] :=
          CompleteString(Canvas,floattostrf(INSS-SALFAM+TERC,ffnumber,10,2),ColWidths[INSSPG_F],false);
          Cells[SALLIQ_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALLIQ,ffnumber,10,2),ColWidths[SALLIQ_F],false);



          end;

          INC(linhas,1);

          end;
          // coloca totais
          if (RowCount-1) < linhas then
          RowCount := Linhas + 1 ;

          with oREgTotais do begin
          Cells[nOME_F,linhas] := 'T O T A I S';


          Cells[SBRUTO_F,linhas] :=
          CompleteString(Canvas,floattostrf((SALARIO+GRATIF + VLR_HXA + VLR_HXN+VLR_HXS),ffnumber,10,2),ColWidths[SBRUTO_F],false);
          Cells[FERIAS_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALCONTRIB,ffnumber,10,2),ColWidths[FERIAS_F],false);

          Cells[SALCONTRIB_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALCONTRIB + (SALARIO +GRATIF+ VLR_HXA + VLR_HXN+ VLR_HXS),ffnumber,10,2),ColWidths[SALCONTRIB_F],false);

          Cells[INSS_F,linhas] :=
          CompleteString(Canvas,floattostrf(INSS,ffnumber,9,2),ColWidths[INSS_F],false);
          Cells[SALFAM_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALFAM,ffnumber,9,2),ColWidths[SALFAM_F],false);

          Cells[FGTS_F,linhas] :=
          CompleteString(Canvas,floattostrf(FGTS,ffnumber,9,2),ColWidths[FGTS_F],false);

          Cells[EDUC_F,linhas] :=
          CompleteString(Canvas,floattostrf(EDUC,ffnumber,9,2),ColWidths[EDUC_F],false);

          Cells[TERC_F,linhas] :=
          CompleteString(Canvas,floattostrf(TERC,ffnumber,9,2),ColWidths[TERC_F],false);
          Cells[INSSPG_F,linhas] :=
          CompleteString(Canvas,floattostrf(INSS-SALFAM+TERC,ffnumber,10,2),ColWidths[INSSPG_F],false);

          Cells[SALLIQ_F,linhas] :=
          CompleteString(Canvas,floattostrf(SALLIQ,ffnumber,10,2),ColWidths[SALLIQ_F],false);

          end;
          end }
      else if rbRelatorio.itemindex = 2 then
        begin

          for i := 1 to 4 do
            totais[i] := 0;
          ColCount := col_fixas + VLIq_ASS;

          Cells[colunas, linhas] := 'Descricao C.R.';
          ColWidths[colunas] := 45 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Servicos';
          ColWidths[colunas] := 25 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Vlr Bruto',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Vlr Liquid',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Quant.',
            ColWidths[colunas], false); // 999,999.99
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'P.Unit.(VLiq./Qt)',
            ColWidths[colunas], false); // 9999,999.99999
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'VLiq.',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          linhas := FixedRows - 1;
          for ind := 0 to ListaServico.Count - 1 do
            begin
              oCOD := TRegCOD(ListaServico.Objects[ind]);
              if oCOD.BVALOR = 0 then
                continue;
              if oCOD.ListaNumMod.Count = 0 then
                continue;
              INC(linhas, 1);
              if (RowCount - 1) < linhas then
                RowCount := linhas + 1;
              Cells[Desc_ASS, linhas] := oCOD.COD;

              Cells[VLIq_ASS, linhas] :=
                completestring(Canvas, floattostrf(oCOD.VALOR, ffnumber, 10, 2),
                ColWidths[VLIq_ASS], false);
              INC(linhas, 1);
              totais[3] := totais[3] + oCOD.VALOR;
              if (RowCount - 1) < linhas then
                RowCount := linhas + 1;
              for indnum := 0 to oCOD.ListaNumMod.Count - 1 do
                begin
                  if indnum <> 0 then
                    begin
                      INC(linhas, 1);
                      if (RowCount - 1) < linhas then
                        RowCount := linhas + 1;
                    end;
                  oNumMod := TRegNumMod(oCOD.ListaNumMod.Objects[indnum]);
                  Cells[Desc_ASS, linhas] := '   -' +
                    ModeloDesc(oNumMod.NUMMOD);

                  for indser := 0 to oNumMod.ListaCodSer.Count - 1 do
                    begin
                      if indser <> 0 then
                        begin
                          INC(linhas, 1);
                          if (RowCount - 1) < linhas then
                            RowCount := linhas + 1;
                        end;
                      oCodSer :=
                        TRegCodSer(oNumMod.ListaCodSer.Objects[indser]);
                      Cells[Serv_ASS, linhas] := '   -' +
                        ServicoDesc(oCodSer.CODSER);

                      Cells[BValor_ASS, linhas] :=
                        completestring(Canvas, floattostrf(oCodSer.BVALOR,
                        ffnumber, 10, 2), ColWidths[BValor_ASS], false);
                      Cells[Valor_ASS, linhas] :=
                        completestring(Canvas, floattostrf(oCodSer.VALOR,
                        ffnumber, 10, 2), ColWidths[Valor_ASS], false);
                      Cells[Quant_ASS, linhas] :=
                        completestring(Canvas, floattostrf(oCodSer.QUANT,
                        ffnumber, 10, 2), ColWidths[Quant_ASS], false);
                      if oCodSer.QUANT <> 0 then
                        Cells[PUnit_ASS, linhas] :=
                          completestring(Canvas,
                          floattostrf(ptRound((oCodSer.VALOR / oCodSer.QUANT),
                          4), ffnumber, 10, 4), ColWidths[PUnit_ASS], false)
                      else
                        Cells[PUnit_ASS, linhas] :=
                          completestring(Canvas, floattostrf(0, ffnumber, 10,
                          4), ColWidths[PUnit_ASS], false);
                      totais[1] := totais[1] + oCodSer.BVALOR;
                      totais[2] := totais[2] + oCodSer.VALOR;
                    end;

                end;
            end;

          INC(linhas, 1);
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;
          Cells[Desc_ASS, linhas] := 'T O T A I S';
          Cells[BValor_ASS, linhas] := completestring(Canvas,
            floattostrf(totais[1], ffnumber, 10, 2),
            ColWidths[BValor_ASS], false);
          Cells[Valor_ASS, linhas] := completestring(Canvas,
            floattostrf(totais[2], ffnumber, 10, 2),
            ColWidths[Valor_ASS], false);
          Cells[VLIq_ASS, linhas] := completestring(Canvas,
            floattostrf(totais[3], ffnumber, 10, 2),
            ColWidths[VLIq_ASS], false);
        end
      else if (rbRelatorio.itemindex = 4) then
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

                  oCheque := TRegistroFin.Create;
                  oCheque.data := datetostr(dtCheque.DateTime);
                  oCheque.forn := NOME;
                  oCheque.VALOR := SALARIO;
                  oCheque.ctafinan := CONTABANCO;
                  oCheque.ListBMark := TList.Create;
                  oCheque.ListBMark.Add(oReg);

                  Objects[1, linhas] := oCheque;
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
      else if (rbRelatorio.itemindex = 3) then
        begin

          // if not cbImprimeFolha.Checked then

          ColCount := col_fixas + LIQUIDO_CLT + 1;
          if cbImposto.Checked then
            ColCount := ColCount + 1;

          if chekMensalista.Checked and (not cktodos.Checked) then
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

          if chekMensalista.Checked and (not cktodos.Checked) then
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
                  if chekMensalista.Checked and (not cktodos.Checked) then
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
                  else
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
                  oCheque := TRegistroFin.Create;
                  oCheque.data := datetostr(dtCheque.Date);
                  oCheque.forn := NOME;
                  oCheque.ctafinan := CONTABANCO;
                  if cbImposto.Checked then
                    oCheque.VALOR :=
                      (SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS + SALFAM -
                      INSS - ADIANT - IRFONTE - ISIND)
                  else
                    oCheque.VALOR :=
                      (SALARIO + GRATIF + VLR_HXA + VLR_HXN + VLR_HXS + SALFAM -
                      INSS - IRFONTE - ADIANT);
                  oCheque.ListBMark := TList.Create;
                  oCheque.ListBMark.Add(oReg);

                  Objects[1, linhas + 1] := oCheque;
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
              if chekMensalista.Checked and (not cktodos.Checked) then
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
        end
        { else
          if (rbRelatorio.ItemIndex = 5) or (rbRelatorio.ItemIndex = 6) then
          begin
          ColCount := Col_Fixas + TOTSAL_TAR + 1;

          Cells[colunas,linhas] :=  'Nome ';
          ColWidths[colunas] := 45 * ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'Atividades',ColWidths[Colunas],true);
          ColWidths[colunas] := 75* ponto.x;
          INC(Colunas,1);



          Cells[colunas,linhas] := completestring(Canvas,'Valor Tarefa',ColWidths[Colunas],false);
          ColWidths[colunas] := 12* ponto.x;
          INC(Colunas,1);

          Cells[colunas,linhas] := completestring(Canvas,'ASSINATURAS',ColWidths[Colunas],false);
          ColWidths[colunas] := 55* ponto.x;
          INC(Colunas,1);


          linhas := FixedRows;
          NTRAB := 0;
          for ind := 0 to ListaServico.Count - 1 do
          begin
          oReg := TRegRelatorio(ListaServico.Objects[ind]);
          if (RowCount) < linhas then
          RowCount := Linhas + 1 + 1 ;

          with oREg do begin
          INC(ntrab,1);
          if ntrab > 16 then
          ntrab := 1;

          Cells[Nome_CLT,linhas] := complete(inttoStr(ntrab),2) + '   '+ Nome;
          Cells[Cod_CLT,linhas+1] := '     Cod.:'+oreg.cod;

          Cells[HIST_TAR,linhas] := copy(oreg.Hist1,1,60);
          Cells[HIST_TAR,linhas+1] := copy(oreg.Hist2,1,60);

          Cells[TOTSAL_TAR,linhas+1] :=
          CompleteString(Canvas,floattostrf(SALARIO,ffnumber,10,2),ColWidths[TOTSAL_CLT],false);
          oCheque := TRegistroFin.Create;
          ocheque.data := datetostr(dtCheque.DateTime);
          oCheque.forn := NOME;
          ocheque.ctafinan := CONTABANCO;
          oCheque.valor := SALARIO;
          oCheque.ListBMark := TList.Create;
          oCheque.ListBMark.Add(oReg);
          oBjects[1,linhas+1] := oCheque;
          end;

          INC(linhas,2);

          end;
          // coloca totais

          if (RowCount-1) < linhas then
          RowCount := Linhas + 2 ;

          INC(linhas,1);


          with oREgTotais do begin
          Cells[nOME_TAR,linhas] := 'T O T A I S';
          Cells[TOTSAL_TAR,linhas] :=
          CompleteString(Canvas,floattostrf(SALARIO,ffnumber,10,2),ColWidths[TOTSAL_CLT],false);

          end;
          if listaServico.Count > 0 then
          Echeque := true;
          end }
      else
        begin
          for i := 1 to 7 do
            totais[i] := 0;

          ColCount := col_fixas + QUANT_B;

          Cells[colunas, linhas] := 'Modelo';
          ColWidths[colunas] := 25 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := 'Servicos';
          ColWidths[colunas] := 25 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Salarios+Horas+G',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGts',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'P.Ferias',
            ColWidths[colunas], false); // 999,999.99
          ColWidths[colunas] := 9 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'P.Decimo',
            ColWidths[colunas], false); // 9999,999.99999
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Sal.Educ.',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Terc.',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Total CLT',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Quant.',
            ColWidths[colunas], false); // soma
          ColWidths[colunas] := 10 * ponto.X;

          linhas := FixedRows;
          for ind := 0 to ListaServico.Count - 1 do
            begin

              oServ := TREgServico(ListaServico.Objects[ind]);

              if (RowCount - 1) < linhas then
                RowCount := linhas + 1;
              with oServ do
                begin
                  Cells[NUMMOD_B, linhas] := ModeloDesc(NUMMOD);
                  Cells[CODSER_B, linhas] := ServicoDesc(CODSER);

                  Cells[SALARIO_B, linhas] :=
                    completestring(Canvas, floattostrf(SALARIO, ffnumber, 10,
                    2), ColWidths[SALARIO_B], false);
                  Cells[FGTS_B, linhas] :=
                    completestring(Canvas, floattostrf(FGTS, ffnumber, 10, 2),
                    ColWidths[FGTS_B], false);
                  Cells[DECIMO_B, linhas] :=
                    completestring(Canvas, floattostrf(DECIMO, ffnumber, 10, 2),
                    ColWidths[DECIMO_B], false);
                  Cells[EDUC_B, linhas] :=
                    completestring(Canvas, floattostrf(EDUC, ffnumber, 10, 2),
                    ColWidths[EDUC_B], false);

                  Cells[TERC_B, linhas] :=
                    completestring(Canvas, floattostrf(TERC, ffnumber, 10, 2),
                    ColWidths[TERC_B], false);
                  Cells[CUSTOTOT_B, linhas] :=
                    completestring(Canvas, floattostrf(CUSTOTOT, ffnumber, 10,
                    2), ColWidths[CUSTOTOT_B], false);
                  Cells[QUANT_B, linhas] :=
                    completestring(Canvas, floattostrf(QUANT, ffnumber, 10, 2),
                    ColWidths[QUANT_B], false);

                  totais[1] := totais[1] + SALARIO;
                  totais[2] := totais[2] + FGTS;
                  totais[3] := totais[3] + DECIMO;
                  totais[4] := totais[4] + EDUC;
                  totais[5] := totais[5] + TERC;
                  totais[6] := totais[6] + CUSTOTOT;
                  totais[7] := totais[7] + QUANT;

                  INC(linhas, 1);

                end;
            end;
          // coloca totais

          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;
          Cells[Desc_ASS, linhas] := 'T O T A I S';
          Cells[SALARIO_B, linhas] := completestring(Canvas,
            floattostrf(totais[1], ffnumber, 10, 2),
            ColWidths[SALARIO_B], false);
          Cells[FGTS_B, linhas] := completestring(Canvas,
            floattostrf(totais[2], ffnumber, 10, 2), ColWidths[FGTS_B], false);
          Cells[DECIMO_B, linhas] := completestring(Canvas,
            floattostrf(totais[3], ffnumber, 10, 2),
            ColWidths[DECIMO_B], false);
          Cells[EDUC_B, linhas] := completestring(Canvas,
            floattostrf(totais[4], ffnumber, 10, 2), ColWidths[EDUC_B], false);

          Cells[TERC_B, linhas] := completestring(Canvas,
            floattostrf(totais[5], ffnumber, 10, 2), ColWidths[TERC_B], false);
          Cells[CUSTOTOT_B, linhas] := completestring(Canvas,
            floattostrf(totais[6], ffnumber, 10, 2),
            ColWidths[CUSTOTOT_B], false);
          Cells[QUANT_B, linhas] := completestring(Canvas,
            floattostrf(totais[7], ffnumber, 10, 2), ColWidths[QUANT_B], false);

        end;

      Width := 20;
      Height := DefaultRowHeight * RowCount;

      { i := 0;
        while (Top + Height ) > sbTotais.Top  do
        begin
        INC(i,1);
        Height := DefaultRowHeight * (RowCount-i);
        end;

        sbTotais.Panels.clear;
        for i := 1 to (ColCount - Col_Fixas ) do
        sbTotais.Panels.Add;

        sbTotais.Left := Left; }
      for i := 0 to (ColCount - 1) do
        begin
          Width := Width + ColWidths[i] + 1;
          { if i < (Col_Fixas + 1) then
            begin
            sbTotais.Left := sbTotais.Left + ColWidths[i]+1;
            end; }
        end;
      enabled := true;
      Visible := true;

    end;

  // Guia.Free;
  Screen.cursor := velhoCursor;
end;

function TFrmRelOutros.VlrAdiant(tcod: string; tdata: TDateTime): double;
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

procedure TFrmRelOutros.sbLimpaFiltroClick(Sender: TObject);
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

procedure TFrmRelOutros.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin
  sgRelatorio.Visible := false;
  sbLimpaFiltro.Click;
  oPesquisa.LimpaPaginas;
  cbTransferencia.itemindex := -1;
  { if rbRelatorio.itemindex = 5 then
    begin
    oPesquisa.linhas.Add('SETOR');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

    oPesquisa.linhas.Add('');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Tipo Lançamento:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbTransferencia;
    // oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] :=  @SempreVerdade;

    oPesquisa.linhas.Add('CODCAD');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Trabalhador:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

    end

    else }

  if rbRelatorio.itemindex = 3 then
    begin
      oPesquisa.linhas.Add('CLTCAD.SETOR');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Peq.Empresa:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

      oPesquisa.linhas.Add('GLECAD');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Centro Resultado:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

      oPesquisa.linhas.Add('TRAB');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Trabalhador:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;
    end
  else if rbRelatorio.itemindex > 2 then
    begin
      oPesquisa.linhas.Add('CLTCAD.SETOR');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Peq.Empresa:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

      oPesquisa.linhas.Add('GLECAD');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Centro Resultado:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

      oPesquisa.linhas.Add('CODCAD');
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Trabalhador:';
      oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;
    end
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

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;

end;

procedure TFrmRelOutros.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmRelOutros.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  Action := caFree;

end;

procedure TFrmRelOutros.sbRecalculaClick(Sender: TObject);

begin
  Recalcula := true;
  sbConsulta.Click;
end;

procedure TFrmRelOutros.sbImprimeClick(Sender: TObject);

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

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;

begin
  if rbRelatorio.itemindex = 3 then
    begin

      if chekMensalista.Checked and (not cktodos.Checked) then
        ImprimeReciboExcel;

      if (not cbImprimeFolha.Checked) then
        ImprimeFolhaCLT
      else
        ImprimeCompactFolhaCLT;
      exit;
    end;

  { if (rbRelatorio.ItemIndex = 5) or (rbRelatorio.ItemIndex = 6) then
    begin
    if (not cbImprimeFolha.Checked)  then
    ImprimeFolhaTarefeiro
    else
    ImprimeCompactFolhaTarefeiro;
    exit;
    end; }
  if rbRelatorio.itemindex = 4 then
    begin
      if (not cbImprimeFolha.Checked) then
        ImprimeFolhaAdiant
      else
        ImprimeCompactFolhaAdiant;
      exit;
    end;

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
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
{$ifndef QR}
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
                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                while (length(tcampo) <
                  (sgRelatorio.ColWidths[j] div ponto.X)) do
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
  {$endif}
end;

procedure TFrmRelOutros.rbRelatorioClick(Sender: TObject);
var
  aa, mm, dd: word;
begin
  sgRelatorio.Visible := false;
  with Sender as TRadioGroup do
    begin
      sbTransfere.Visible := false;
      sbExportaBB.Visible := false;
      if (itemindex = 5) then // or (itemindex = 5) or (itemindex = 8) then
        begin
          datatar1.Visible := true;
          Datatar2.Visible := true;
          DecodeDate(dtData1.Date, aa, mm, dd);
          datatar1.Date := EncodeDate(aa, mm, 01);
          Datatar2.Date := dtData1.Date;

        end
      else
        begin
          datatar1.Visible := false;
          Datatar2.Visible := false;
        end;

      if (itemindex = 5) or (itemindex = 6) then
        begin
          if (itemindex <> 6) then
             sbTransfere.Visible := true;
          sbExcel.Visible := false;
          cbImposto.Visible := false;
          chekMensalista.Visible := false;
          rbOrdem.Visible := false;
          chekMensalista.Visible := false;
          cktodos.Visible := false;
          cbImposto.Visible := false;
          sbExcel.Visible := false;
          exit;
        end;

      if (itemindex > 2) or (itemindex = 0) then
        begin
          rbOrdem.Visible := true;
          if (itemindex = 3) or (itemindex = 4) then
            begin
              sbExportabb.Visible := true;
            end;
          if (itemindex = 3) then
            begin
              sbExcel.Visible := true;
              cbImposto.Visible := true;
              chekMensalista.Visible := true;
              cktodos.Visible := true;
              rbOrdem.Visible := true;
              cbImposto.Visible := true;
            end
          else
            begin
              sbExcel.Visible := false;
            end;

          chekMensalista.Visible := true;
          cktodos.Visible := true;
          if (itemindex <> 0) then
            begin
              cbImposto.Visible := true;
            end;

        end
      else
        begin
          rbOrdem.Visible := false;
          chekMensalista.Visible := false;
          cktodos.Visible := false;
          cbImposto.Visible := false;
          sbExcel.Visible := false;
        end;

    end;
end;

procedure TFrmRelOutros.dtData1Change(Sender: TObject);
begin
  // sgRelatorio.Visible := false;

  datatar1.Date := PrimeiroDiaMes((Sender as TDateTimePicker).DateTime);
  Datatar2.Date := UltimodiaMes((Sender as TDateTimePicker).DateTime);

end;

procedure TFrmRelOutros.SBchequeClick(Sender: TObject);
begin
  Application.CreateForm(TFrmEscolhaBco, FrmEscolhaBco);
  if (rbRelatorio.itemindex = 3) then
    FrmEscolhaBco.par := true
  else
    FrmEscolhaBco.par := false;
  FrmEscolhaBco.sgCheque := sgRelatorio;
  FrmEscolhaBco.ShowModal;
  FrmEscolhaBco.Refresh;
  FrmEscolhaBco.Destroy;
end;

procedure TFrmRelOutros.sbReciboClick(Sender: TObject);
begin
  Application.CreateForm(TfrmImpRecibo, frmImpRecibo);
  frmImpRecibo.SgRecibo := sgRelatorio;
  frmImpRecibo.TipoRecibo := 2;
  frmImpRecibo.CbTipo.Visible := false;
  frmImpRecibo.ShowModal;
  frmImpRecibo.CbTipo.Visible := true;
  frmImpRecibo.Destroy;

end;

procedure TFrmRelOutros.sgRelatorioEnter(Sender: TObject);
begin
  if eCheque then
    begin
      SBcheque.Visible := true;
      sbRecibo.Visible := true;
      sbImprime.enabled := true;
      SBExporta.Visible := true;
      sbDigital.Visible := true;
      if cbImprimeFolha.Checked then
        begin
          //
          // sbExcel.Visible := false;
        end
      else
        begin
          // sbDigital.Visible := false;
          // sbExcel.Visible := true;
        end;

      { if (rbRelatorio.ItemIndex = 3) or (rbRelatorio.ItemIndex = 4) then
        begin
        cbImprimeFolha.Visible := true;
        //      cbImprimeFolha.Checked := true;
        end
        else
        cbImprimeFolha.Visible := false; }
    end;

end;

procedure TFrmRelOutros.sgRelatorioExit(Sender: TObject);
begin
  sbDigital.Visible := false;
  {
    SBcheque.Visible := false;
    sbRecibo.Visible := false;
    sbImprime.enabled := false;

    SBExporta.Visible := false;
    sbExcel.Visible := false; }

end;

procedure TFrmRelOutros.ImprimeFolhaCLT;
var

  ColunasDouble: Array [18 .. 26 + 1] of integer;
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
  for i := 18 to 26 + 1 do
    ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';

  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            tempresa := dmadofinan.UD_NOMEFIRMA + ' - '+//'M.Libânio Agrícola S.A. - ' +
              SetorDesc(copy(variavel[0, 0], 1, 2))
          else

      end;
  // tempresa := 'M.Libânio Agrícola S.A.';
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
{$IFNDEF MLSA}
  tempresa := '';

{$ENDIF}
  if rbRelatorio.itemindex = 3 then
    begin
      for i := 18 to 25 + 1 do
        ColunasDouble[i] := i;

      if cbImposto.Checked then
        ColunasDouble[26 + 1] := 26 + 1;

    end
  else if cbImposto.Checked then
    ColunasDouble[26] := 26;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;
{$ifndef QR}
  Application.CreateForm(TFrmQRCLT, FrmQRCLT);

  with FrmQRCLT do
    begin

      qrLbEmpresa.Caption := tempresa;

      QrLbRelatorio.Caption := 'FOLHA DE PAGAMENTO de ' +
        formatdatetime('dd/mm/yyyy', inicio) + ' a ' +
        formatdatetime('dd/mm/yyyy', dtData1.Date);

      ponto := GetAveCharSize(sgRelatorio.Canvas);
      // QuickRep1.Font.Assign(sgRelatorio.Font);
      // QuickRep1.Page.Orientation := poLandScape;
      for z := 1 TO sgRelatorio.ColCount - 1 do
        posicao_inicial := (posicao_inicial + sgRelatorio.ColWidths[z] + 1);
      // QuickRep1.Page.Orientation := poLandScape;
      TampageOrig := QuickRep1.Page.Width;
      multi := (QuickRep1.Width / QuickRep1.Page.Width);
      if ((posicao_inicial / multi) > QuickRep1.Page.Width) then
        begin
          //
          QuickRep1.Page.Width := (posicao_inicial / multi) +
            QuickRep1.Page.LeftMargin + QuickRep1.Page.RightMargin;
          QuickRep1.Width := posicao_inicial + 60;
        end;


      // QuickRep1.Page.Length := Posicao_inicial + 30;

      tamanholabel := 17;

      //
      QRColuna.Height := 2 * (tamanholabel) + 3;

      i := 1;
      posicao := 0;
      // shape
      j := 0;
      // cabeçalho
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'PtShaCVert' + inttostr(j);
          Left := posicao;
          Top := 1; // 2 + tamanholabel;
          Height := tamanholabel;
          Width := 1;
          Parent := QRColuna;
          Pen.Style := psDot;
        end;
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'PtShaC2Vert' + inttostr(j);
          Left := posicao;
          Top := 2 + tamanholabel;
          Height := tamanholabel;
          Width := 1;
          Parent := QRColuna;
          Pen.Style := psDot;
        end;

      // primeira linha cabeçalho
      Dia := 1;
      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          posicao := posicao + ponto.X;
          with TQRLabel.Create(FrmQRCLT) do
            begin
              name := 'ptLabCLab' + inttostr(j);
              Left := posicao;
              Top := 2; // 2 + tamanholabel;
              Height := tamanholabel;
              Width := sgRelatorio.ColWidths[j];
              Parent := QRColuna;
              // font.Size := QuickRep1.Font.size - 1;
              if (j > 1) and (j <= 16) then
                begin
                  Font.Size := QuickRep1.Font.Size - 1;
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
                    Caption := 'Adianta';
                  if cbImposto.Checked then
                    begin
                      if j = LIQUIDO_CLT + 1 then
                        Caption := 'Salario';
                    end
                  else if j = LIQUIDO_CLT then
                    Caption := 'Salario';

                  // trim(sgRelatorio.Cells[j,0]);
                end;

              if ColunaValida(ColunasDouble, j) then
                alignment := taRightJustify
              else
                alignment := taLeftJustify;
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // sgRelatorio.ColWidths[j]; // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
            begin
              name := 'ptShaCVert' + inttostr(j);
              Left := posicao;
              Top := 2; // 2+ tamanholabel;
              Height := tamanholabel;
              Width := 1;
              Pen.Style := psDot;
              Parent := QRColuna;
            end;
        end;

      posicao := posicao + 1;
      // shape  -
      with TQRShape.Create(FrmQRCLT) do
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
          with TQRLabel.Create(FrmQRCLT) do
            begin
              name := 'ptLab2CLab' + inttostr(j);
              Left := posicao;
              Top := 2 + tamanholabel;
              Height := tamanholabel;
              Width := sgRelatorio.ColWidths[j];
              Parent := QRColuna;
              // font.Size := QuickRep1.Font.size - 1;
              if (j > 1) and (j <= 17) then
                begin
                  Font.Size := QuickRep1.Font.Size - 1;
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
                    Caption := ' mento';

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
          posicao := posicao + sgRelatorio.ColWidths[j];
          // sgRelatorio.ColWidths[j]; // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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
      // Strings
      i := 1;
      posicao := 0;
      j := 0;
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'ptShaSVert' + inttostr(j);
          Left := posicao;
          Top := 0;
          Height := QRStrings.Height - 1;
          Width := 1;
          Parent := QRStrings;
          Pen.Style := psDot;
        end;

      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          if j >= TOTSAL_CLT then
            begin
              posicao := posicao + ponto.X + sgRelatorio.ColWidths[j];
              // + (incremento div 2);
              with TQRShape.Create(FrmQRCLT) do
                begin
                  name := 'ptShaSVert' + inttostr(j);
                  Left := posicao;
                  Top := 0;
                  Height := tamanholabel + 3; // QRStrings.Height - 1;
                  Width := 1;
                  Parent := QRStrings;
                  Pen.Style := psDot;
                end;
              continue;
            end;
          posicao := posicao + ponto.X;
          with TQRExpr.Create(FrmQRCLT) do
            begin
              name := 'ptExpr' + inttostr(j);
              Left := posicao;
              Top := 1;
              Height := tamanholabel; // QRStrings.Height - 1;
              Width := sgRelatorio.ColWidths[j];

              Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';
              i := i + (sgRelatorio.ColWidths[j] div ponto.X);
              // font.Size := QuickRep1.Font.size - 3;
              if (j > 1) and (j <= 17) then
                Font.Size := QuickRep1.Font.Size - 3;

              { if colunaValida(ColunasDouble,j) then
                alignment := taRightJustify
                else
                alignment := taLeftJustify; }

              Parent := QRStrings;
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
            begin
              name := 'ptShaSVert' + inttostr(j);
              Left := posicao;
              Top := 0;
              Height := tamanholabel + 3; // QRStrings.Height - 1;
              Width := 1;
              Parent := QRStrings;
              Pen.Style := psDot;
            end;
        end;

      posicao := 0;
      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          posicao := posicao + ponto.X;
          with TQRExpr.Create(FrmQRCLT) do
            begin
              name := 'ptExpLIN2Expr' + inttostr(j);
              Left := posicao;
              Top := tamanholabel + 3;
              Height := tamanholabel; // QRStrings.Height - 1;
              Width := sgRelatorio.ColWidths[j];
              Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';

              if (j > 1) and (j <= 17) then
                Font.Size := QuickRep1.Font.Size - 3;

              i := i + (sgRelatorio.ColWidths[j] div ponto.X);

              Parent := QRStrings;
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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

          if frac(i / 2) <> 0 then
            tlinha := '';
          for j := 1 to sgRelatorio.ColCount - 2 do
            begin
              if (frac(i / 2) <> 0) and (j >= TOTSAL_CLT) then
                break;
              tcampo := sgRelatorio.Cells[j, i];
              if not ColunaValida(ColunasDouble, j) then // valores numéricos
                begin

                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                begin
                  tcampo := trim(tcampo);
                  while (length(tcampo) <
                    (sgRelatorio.ColWidths[j] div ponto.X)) do
                    tcampo := ' ' + tcampo;
                end;
              tlinha := tlinha + tcampo;
            end;
          if (frac(i / 2) = 0) and (tlinha <> '') then
            QRStrings.Items.Add(tlinha);

        end;

      QuickRep1.Preview;
    end;
{$endif}
end;

procedure TFrmRelOutros.ImprimeCompactFolhaCLT;
var

  ColunasDouble: Array [18 .. 27] of integer;
  ColunasTamanho: Array [1 .. 30] of integer;
  ColunasDigito: Array [1 .. 30] of integer;

  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa, tfazenda: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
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

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            begin
              tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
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
  if rbRelatorio.itemindex = 3 then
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
{$ifndef QR}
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
                    Caption := 'Adianta';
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
                    Caption := ' mento';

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
    {$endif}
end;

{ procedure TFrmRelCLT.QRCLTCOMPACTBeforePrint(Sender: TCustomQuickRep;
  var PrintReport: Boolean);
  begin
  with Sender as TCustomQuickRep do
  begin
  if
  end;


  end;
}

procedure TFrmRelOutros.ImprimeFolhaTarefeiro;
var

  ColunasDouble: Array [3 .. 3] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  Dia: integer;
  ultimodia: integer;
  aa, mm, dd: word;
  multi, TampageOrig: double;
begin
  for i := 3 to 3 do
    ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            tempresa := dmadofinan.UD_NOMEFIRMA+' - ' +//'M.Libânio Agrícola S.A. - ' +
              SetorDesc(copy(variavel[0, 0], 1, 2))
          else

      end;

{$IFNDEF MLSA}
  tempresa := '';

{$ENDIF}
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
  if rbRelatorio.itemindex = 3 then
    begin
      for i := 3 to 3 do
        ColunasDouble[i] := i;
    end;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;
  {$ifndef QR}
  Application.CreateForm(TFrmQRCLT, FrmQRCLT);

  with FrmQRCLT do
    begin

      qrLbEmpresa.Caption := tempresa;

      QrLbRelatorio.Caption := 'FOLHA DE Tarefeiros de ' +
        formatdatetime('dd/mm/yyyy', datatar1.Date) + ' a ' +
        formatdatetime('dd/mm/yyyy', Datatar2.Date);
      ponto := GetAveCharSize(sgRelatorio.Canvas);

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

      tamanholabel := 18;

      //
      QRColuna.Height := (tamanholabel) + 3;

      i := 1;
      posicao := 0;
      // shape
      j := 0;
      // cabeçalho
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'PtShaCVert' + inttostr(j);
          Left := posicao;
          Top := 1; // 2 + tamanholabel;
          Height := tamanholabel;
          Width := 1;
          Parent := QRColuna;
          Pen.Style := psDot;
        end;

      // primeira linha cabeçalho

      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          posicao := posicao + ponto.X;
          with TQRLabel.Create(FrmQRCLT) do
            begin
              name := 'ptLabCLab' + inttostr(j);
              Left := posicao;
              Top := 2; // 2 + tamanholabel;
              Height := tamanholabel;
              Width := sgRelatorio.ColWidths[j];
              Parent := QRColuna;
              autosize := false;
              Caption := 'Nome Tarefeiro';
              if j = HIST_TAR then
                Caption := 'Tarefa Realizada';

              if j = TOTSAL_TAR then
                Caption := 'Valor Tarefa';
              if j = ASSINATURA_TAR then
                Caption := 'Assinaturas';

              if ColunaValida(ColunasDouble, j) then
                alignment := taRightJustify
              else
                alignment := taLeftJustify;
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // sgRelatorio.ColWidths[j]; // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'ptShaCVert' + inttostr(j + 1);
          Left := 0;
          Top := QRColuna.Height - 1;
          Height := 1;
          Width := posicao;
          Parent := QRColuna;
          Pen.Style := psDot;
        end;

      posicao := posicao + 1;

      // traço vertical de cima
      with TQRShape.Create(FrmQRCLT) do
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
      // Strings
      i := 1;
      posicao := 0;
      j := 0;
      with TQRShape.Create(FrmQRCLT) do
        begin
          name := 'ptShaSVert' + inttostr(j);
          Left := posicao;
          Top := 0;
          Height := QRStrings.Height - 1;
          Width := 1;
          Parent := QRStrings;
          Pen.Style := psDot;
        end;

      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          if j >= TOTSAL_TAR then
            begin
              posicao := posicao + ponto.X + sgRelatorio.ColWidths[j];
              // + (incremento div 2);
              with TQRShape.Create(FrmQRCLT) do
                begin
                  name := 'ptShaSVert' + inttostr(j);
                  Left := posicao;
                  Top := 0;
                  Height := tamanholabel + 3; // QRStrings.Height - 1;
                  Width := 1;
                  Parent := QRStrings;
                  Pen.Style := psDot;
                end;
              continue;
            end;
          posicao := posicao + ponto.X;
          with TQRExpr.Create(FrmQRCLT) do
            begin
              name := 'ptExpr' + inttostr(j);
              Left := posicao;
              Top := 1;
              Height := tamanholabel; // QRStrings.Height - 1;
              Width := sgRelatorio.ColWidths[j];

              Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';
              i := i + (sgRelatorio.ColWidths[j] div ponto.X);
              Parent := QRStrings;
              // autosize := false;
              { if colunaValida(ColunasDouble,j) then
                alignment := taRightJustify
                else
                alignment := taLeftJustify; }
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
            begin
              name := 'ptShaSVert' + inttostr(j);
              Left := posicao;
              Top := 0;
              Height := tamanholabel + 3; // QRStrings.Height - 1;
              Width := 1;
              Parent := QRStrings;
              Pen.Style := psDot;
            end;
        end;

      posicao := 0;
      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          posicao := posicao + ponto.X;
          with TQRExpr.Create(FrmQRCLT) do
            begin
              name := 'ptExpLIN2Expr' + inttostr(j);
              Left := posicao;
              Top := tamanholabel + 3;
              Height := tamanholabel; // QRStrings.Height - 1;
              Width := sgRelatorio.ColWidths[j];
              Expression := 'copy(QRStrings,' + inttostr(i) + ',' +
                inttostr(sgRelatorio.ColWidths[j] div ponto.X) + ')';
              i := i + (sgRelatorio.ColWidths[j] div ponto.X);

              Parent := QRStrings;
              autosize := false;
              if ColunaValida(ColunasDouble, j) then
                alignment := taRightJustify
              else
                alignment := taLeftJustify;
            end;
          posicao := posicao + sgRelatorio.ColWidths[j];
          // + (incremento div 2);
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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

          if frac(i / 2) <> 0 then
            tlinha := '';
          for j := 1 to sgRelatorio.ColCount - 2 do
            begin

              if (frac(i / 2) <> 0) and (j >= TOTSAL_TAR) then
                break;
              tcampo := sgRelatorio.Cells[j, i];
              if not ColunaValida(ColunasDouble, j) then // valores numéricos
                begin
                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                begin
                  tcampo := trim(tcampo);
                  while (length(tcampo) <
                    (sgRelatorio.ColWidths[j] div ponto.X)) do
                    tcampo := ' ' + tcampo;
                end;
              tlinha := tlinha + tcampo;
            end;
          if (frac(i / 2) = 0) and (tlinha <> '') then
            QRStrings.Items.Add(tlinha);
          // if (i =  (sgRelatorio.RowCount - 1) ) then  QRStrings.Items.add(tlinha);
        end;

      QuickRep1.Preview;
    end;
   {$endif}
end;

procedure TFrmRelOutros.ImprimeFolhaAdiant;
var

  ColunasDouble: Array [1 .. 25] of integer;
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

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            tempresa := dmadofinan.UD_NOMEFIRMA+ ' - '+//;//'M.Libânio Agrícola S.A. - ' +
              SetorDesc(copy(variavel[0, 0], 1, 2))
          else

      end;

{$IFNDEF MLSA}
  tempresa := '';
  { IFDEF RENATO
    tempresa := 'RENATO JOSÉ BAIARDI';
    {$endif }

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
{$ifndef QR}
  Application.CreateForm(TFrmQRCLT, FrmQRCLT);

  with FrmQRCLT do
    begin

      qrLbEmpresa.Caption := tempresa;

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

      tamanholabel := 34;

      //
      QRColuna.Height := (tamanholabel) + 3;

      i := 1;
      posicao := 0;
      // shape
      j := 0;
      // cabeçalho
      with TQRShape.Create(FrmQRCLT) do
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
          with TQRLabel.Create(FrmQRCLT) do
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
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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
          with TQRExpr.Create(FrmQRCLT) do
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
          with TQRShape.Create(FrmQRCLT) do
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
      with TQRShape.Create(FrmQRCLT) do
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

                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                begin
                  tcampo := trim(tcampo);
                  while (length(tcampo) <
                    (sgRelatorio.ColWidths[j] div ponto.X)) do
                    tcampo := ' ' + tcampo;
                end;
              tlinha := tlinha + tcampo;
            end;
          if (tlinha <> '') then
            QRStrings.Items.Add(tlinha);
        end;

      QuickRep1.Preview;
    end;
    {$endif}
end;

procedure TFrmRelOutros.cbImprimeFolhaClick(Sender: TObject);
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

procedure TFrmRelOutros.ImprimeCompactFolhaAdiant;

var

  ColunasDouble: Array [1 .. 25] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa, tfazenda: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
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

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            begin
              tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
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


  //
  {$ifndef QR}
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

                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                begin
                  tcampo := trim(tcampo);
                  while (length(tcampo) <
                    (sgRelatorio.ColWidths[j] div ponto.X)) do
                    tcampo := ' ' + tcampo;
                end;
              tlinha := tlinha + tcampo;
            end;
          if (tlinha <> '') then
            QRStrings.Items.Add(tlinha);
        end;

      QuickRep1.Preview;
    end;
    {$endif}
end;

procedure TFrmRelOutros.sbDigitalClick(Sender: TObject);
var
  nlinhas, i: integer;

begin
  if (rbRelatorio.itemindex = 3) or (rbRelatorio.itemindex = 4) then
    // or (rbRelatorio.ItemIndex = 5) then
    begin
    {$ifndef QR}
      Application.CreateForm(TFrmQRCLTAssina, FrmQRCLTAssina);
      with FrmQRCLTAssina do

        begin
          nlinhas := sgRelatorio.RowCount - 1;
          nlinhas := round(nlinhas div 32);
          for i := 0 to nlinhas do
            QRStringsBand1.Items.Add('');
          QuickRep1.Preview;

        end;
     {$endif}
    end;
end;

procedure TFrmRelOutros.ImprimeCompactFolhaTarefeiro;
var

  ColunasDouble: Array [3 .. 3] of integer;
  i, j, z, g, y: integer;
  tlinha, tcampo, tempresa, tfazenda: string;

  posicao, tamanholabel, posicao_inicial, tamanho: integer;
  ponto: Tpoint;
  Dia: integer;
  ultimodia: integer;
  aa, mm, dd: word;
  multi, TampageOrig: double;
begin
  for i := 3 to 3 do
    ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);

  tfazenda := 'Geral';

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            begin
              tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
              tfazenda := SetorDesc(copy(variavel[0, 0], 1, 2));
            end;

      end;

{$IFNDEF MLSA}
  tempresa := '';

{$ENDIF}
{$IFDEF DLS}
  tempresa := 'DJALMA LISBOA DA SILVA';
{$ENDIF}
  if rbRelatorio.itemindex = 3 then
    begin
      for i := 3 to 3 do
        ColunasDouble[i] := i;
    end;

  posicao := 0;
  posicao_inicial := sgRelatorio.Left + 1;
  {$ifndef QR}
  Application.CreateForm(TFrmQrCLTCOMPACT, FrmQrCLTCOMPACT);

  with FrmQrCLTCOMPACT do
    begin

      qrLbEmpresa.Caption := tempresa;
      QRFazenda.Caption := tfazenda;

      QrLbRelatorio.Caption := 'FOLHA DE Tarefeiros de ' +
        formatdatetime('dd/mm/yyyy', datatar1.Date) + ' a ' +
        formatdatetime('dd/mm/yyyy', Datatar2.Date);
      ponto := GetAveCharSize(sgRelatorio.Canvas);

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

      tamanholabel := 16;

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
          Top := 1; // 2 + tamanholabel;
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

              Caption := 'Nome Tarefeiro';
              if j = HIST_TAR then
                Caption := 'Tarefa Realizada ';

              if j = TOTSAL_TAR then
                Caption := 'Valor Tarefa';
              if j = ASSINATURA_TAR then
                Caption := 'Assinaturas';

              if ColunaValida(ColunasDouble, j) then
                alignment := taRightJustify
              else
                alignment := taLeftJustify;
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

      posicao := posicao + 1;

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

      for j := 1 to sgRelatorio.ColCount - 1 do
        begin
          if j >= TOTSAL_TAR then
            begin
              posicao := posicao + ponto.X + sgRelatorio.ColWidths[j];
              // + (incremento div 2);
              with TQRShape.Create(FrmQrCLTCOMPACT) do
                begin
                  name := 'ptShaSVert' + inttostr(j);
                  Left := posicao;
                  Top := 0;
                  Height := tamanholabel + 3; // QRStrings.Height - 1;
                  Width := 1;
                  Parent := QRStrings;
                  Pen.Style := psDot;
                end;
              continue;
            end;
          posicao := posicao + ponto.X;
          with TQRExpr.Create(FrmQrCLTCOMPACT) do
            begin
              name := 'ptExpr' + inttostr(j);
              Left := posicao;
              Top := 1;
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
              name := 'ptShaSVert' + inttostr(j);
              Left := posicao;
              Top := 0;
              Height := tamanholabel + 3; // QRStrings.Height - 1;
              Width := 1;
              Parent := QRStrings;
              Pen.Style := psDot;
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

      // carrega lista
      QRStrings.Items.Clear;

      tlinha := '';
      tcampo := '';
      for i := 1 to sgRelatorio.RowCount - 1 do
        begin

          if frac(i / 2) <> 0 then
            tlinha := '';
          for j := 1 to sgRelatorio.ColCount - 2 do
            begin

              if (frac(i / 2) <> 0) and (j >= TOTSAL_TAR) then
                break;
              tcampo := sgRelatorio.Cells[j, i];
              if not ColunaValida(ColunasDouble, j) then // valores numéricos
                begin
                  // not( ( j > 1) and (j <= 17) )
                  if (length(tcampo) > (sgRelatorio.ColWidths[j] div ponto.X))
                  then
                    tcampo := copy(tcampo, 1,
                      (sgRelatorio.ColWidths[j] div ponto.X))
                  else
                    while (length(tcampo) <
                      (sgRelatorio.ColWidths[j] div ponto.X)) do
                      tcampo := tcampo + ' ';
                end
              else
                begin
                  tcampo := trim(tcampo);
                  while (length(tcampo) <
                    (sgRelatorio.ColWidths[j] div ponto.X)) do
                    tcampo := ' ' + tcampo;
                end;
              tlinha := tlinha + tcampo;
            end;
          if (frac(i / 2) = 0) and (tlinha <> '') then
            QRStrings.Items.Add(tlinha);
          // if (i =  (sgRelatorio.RowCount - 1) ) then  QRStrings.Items.add(tlinha);
        end;

      QuickRep1.Preview;
    end;
    {$endif}
end;

/// /aqui comeca
procedure TFrmRelOutros.MonteTransferencia;

var

  i, ind, ind1, colunas, linhas, linhapura, contlinha, j, indcoluna: integer;
  velhoCursor: TCursor;
  ponto: Tpoint;
  col_fixas: integer;

  totvalor: double;
  objAux: TObjAux;
  oServ: TREgServico;
  indnum, indser: integer;
  totais: array [1 .. 9] of double;
  totaisDemi: array [1 .. 9] of double;

  Dia, Mes, Ano: word;

  tsetor, tsetorpuro: string;
  ntrab, salario_adiant: integer;

begin

  ListaTRansf.Clear;
  // a)Tipos do Financeiro
  // 1 - Folha Diaristas salario líquido (salario - inss + salfam)  por Setor  => PROV # FOLHA
  // 2 - Folha Tarefeiros valor por setor   => *PROV # FOLHA
  // 3 - Folha Avulso valor por Setor     => *PROV # FOLHA
  // 4 - Fgts pago Folha diaristas (data correta) => IMP # FGTS
  // 5 - Inss Pago Ref. Recolhimento Diaristas ( INSS - SALFAM) + TERC => IMP # INSS
  // 6 - FERIAS pagas no Mes  => CTA_PG # FERIAS
  // 7 - Fgts pago FeriasGozadas no Mes  => IMP # FGTS
  // 8 - Inss Pago FeriasGozadas no Mes ( INSS - SALFAM) + TERC => IMP # INSS
  // 9 - DECIMO pago no Mes  => PROV # DECIMO
  // 10 - Fgts pago DECIMO no Mes  => IMP # FGTS
  // 11 - Inss Pago Decimo no Mes ( INSS - SALFAM) + TERC => IMP # INSS


  // b) Tipos do Economico
  // 1 -  Valor salario Bruto da Folha  (*)  -> pelo financeiro
  // 2 - FGTS     -> pelo financeiro
  // 3 -  Prov Ferias,Prov FGTS_FE,Prov Decimo,Prov FGTS_Decimo
  // 4 - INSS sobre a Folha recolhimento da Empresa ( TERCEIROS e SAL.EDUCAÇÃO (?))(*) -> pelo financeiro

  for ind := 0 to ListaServico.Count - 1 do
    begin
      if (copy(ListaServico.Strings[ind], 1, 1) = 'D') or
        (copy(ListaServico.Strings[ind], 1, 1) = 'M') or
        (copy(ListaServico.Strings[ind], 1, 1) = 'W') then
        begin
          // se é um adiantamento
          if not TREgServico(ListaServico.Objects[ind]).Adiantamento then
            begin
              tsetor := copy(ListaServico.Strings[ind], 2, 2) + 'A1' +
                copy(ListaServico.Strings[ind], 4, 4);
              i := ListaTRansf.IndexOf(tsetor);
              if (i = -1) then
                begin
                  objAux := TObjAux.Create;
                  with objAux do
                    begin
                      IndList := TList.Create;
                      VALOR := 0;
                      ADIANT := 0;
                      TRAB := copy(ListaServico.Strings[ind], 4, 4);
                      SETOR := copy(tsetor, 1, 2);
                      if (copy(ListaServico.Strings[ind], 1, 1) = 'D') then
                        Descricao := SetorDesc(copy(tsetor, 1, 2))
                      else if (copy(ListaServico.Strings[ind], 1, 1) = 'M') then
                        Descricao := ' Mens.:' + CLTCadNome(copy(tsetor, 5, 4))
                      else if (copy(ListaServico.Strings[ind], 1, 1) = 'W') then
                        begin
                          Descricao := ' Demi:' +
                            CLTCadNome(copy(tsetor, 5, 4));
                          Demi := TREgServico(ListaServico.Objects[ind]).Demi;
                        end;
                      DEBITO := 'PROV # FOLHA';
                      CREDITO := 'PROV # FOLHA';
                      if (copy(ListaServico.Strings[ind], 1, 1) = 'W') then
                        begin
                          dtaDebito :=
                            TREgServico(ListaServico.Objects[ind]).Demi;
                          dtaCredito :=
                            TREgServico(ListaServico.Objects[ind]).Demi;
                          TipoLancamento := 'SALDO SALARIO DEMITIDO ' + '[' +
                            copy(tsetor, 5, 4) + ']';
                        end
                      else
                        begin
                          dtaDebito := dtCheque.Date;
                          dtaCredito := UltimodiaMes(dtData1.Date);
                          if (copy(ListaServico.Strings[ind], 1, 1) = 'D') then
                            TipoLancamento := 'FOLHA C.L.T. FAZ.' + '[' +
                              copy(tsetor, 1, 2) + ']'
                          else
                            TipoLancamento := 'FOLHA C.L.T. MENSALISTA ' + '[' +
                              copy(tsetor, 5, 4) + ']';
                        end;
                    end;
                  ListaTRansf.AddObject(tsetor, objAux);
                  i := ListaTRansf.IndexOf(tsetor);
                end
              else
                objAux := TObjAux(ListaTRansf.Objects[i]);
              with objAux do
                begin
                  IndList.Add(pointer(ind));
                  VALOR := VALOR + TREgServico(ListaServico.Objects[ind])
                    .SALARIO + TREgServico(ListaServico.Objects[ind]).SALFAM -
                    TREgServico(ListaServico.Objects[ind]).INSS;
                end;
              ListaTRansf.Objects[i] := objAux;
            end
          else
            begin
              tsetor := copy(ListaServico.Strings[ind], 2, 2) + 'A1' +
                copy(ListaServico.Strings[ind], 4, 4);
              i := ListaTRansf.IndexOf(tsetor);
              if (i = -1) then
                begin
                  objAux := TObjAux.Create;
                  with objAux do
                    begin
                      IndList := TList.Create;
                      VALOR := 0;
                      ADIANT := 0;
                      TRAB := copy(ListaServico.Strings[ind], 4, 4);
                      SETOR := copy(tsetor, 1, 2);
                      if (copy(ListaServico.Strings[ind], 1, 1) = 'D') then
                        Descricao := SetorDesc(copy(tsetor, 1, 2))
                      else if (copy(ListaServico.Strings[ind], 1, 1) = 'M') then
                        Descricao := ' Mens.:' + CLTCadNome(copy(tsetor, 5, 4))
                      else if (copy(ListaServico.Strings[ind], 1, 1) = 'W') then
                        begin
                          Descricao := ' Demi:' +
                            CLTCadNome(copy(tsetor, 5, 4));
                          Demi := TREgServico(ListaServico.Objects[ind]).Demi;
                        end;
                      TRAB := copy(tsetor, 5, 4);
                      DEBITO := 'PROV # FOLHA';
                      CREDITO := 'PROV # FOLHA';
                      dtaCredito := dtData1.Date;
                      if dtData1.Date = UltimodiaMes(dtData1.Date) then
                        dtaDebito := TREgServico(ListaServico.Objects[ind]
                          ).DataLanc
                      else
                        dtaDebito := dtCheque.Date;

                      if (copy(ListaServico.Strings[ind], 1, 1) <> 'M') then
                        TipoLancamento := 'ADIANT FOLHA C.L.T. ' + '[' +
                          copy(tsetor, 5, 4) + ']'
                      else
                        TipoLancamento := 'ADIANT FOLHA C.L.T. FAZ.' + '[' +
                          copy(tsetor, 1, 2) + ']';

                    end;
                  ListaTRansf.AddObject(tsetor, objAux);
                  i := ListaTRansf.IndexOf(tsetor);
                end
              else
                objAux := TObjAux(ListaTRansf.Objects[i]);
              with objAux do
                begin
                  IndList.Add(pointer(ind));
                  ADIANT := ADIANT +
                    TREgServico(ListaServico.Objects[ind]).ADIANT;
                end;
              ListaTRansf.Objects[i] := objAux;
              continue;
            end;

          if (copy(ListaServico.Strings[ind], 1, 1) = 'W') then
            continue;

          tsetor := '99' + 'A2' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := 'GERAL ';
                  DEBITO := 'IMP # INSS'; // Pesquisar a data de pagamento
                  CREDITO := 'IMP # INSS';
                  TipoLancamento := 'INSS sobre a FOLHA e FERIAS';
                  dtaDebito := dataPgInss(dtData1.Date);
                  dtaCredito := UltimodiaMes(dtData1.Date);
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + TREgServico(ListaServico.Objects[ind]).INSS -
                TREgServico(ListaServico.Objects[ind]).SALFAM +
                TREgServico(ListaServico.Objects[ind]).TERC;
              // nào estamos pagando o sal.educação
            end;
          ListaTRansf.Objects[i] := objAux;

          tsetor := '99' + 'A3' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := 'GERAL ';
                  DEBITO := 'IMP # FGTS'; // Pesquisar a data de pagamento
                  CREDITO := 'IMP # FGTS';
                  TipoLancamento := 'FGTS Sobre a FOLHA';
                  dtaDebito := dataPgFgts(dtData1.Date);
                  dtaCredito := UltimodiaMes(dtData1.Date);
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + TREgServico(ListaServico.Objects[ind]).FGTS;
            end;
          ListaTRansf.Objects[i] := objAux;
        end
      else if copy(ListaServico.Strings[ind], 1, 1) = 'T' then
        begin
          tsetor := copy(ListaServico.Strings[ind], 2, 2) + 'A4' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := SetorDesc(copy(tsetor, 1, 2));
                  DEBITO := '*PROV # FOLHA';
                  CREDITO := '*PROV # FOLHA';
                  dtaDebito := dtCheque.Date;
                  dtaCredito := dtData1.Date;

                  TipoLancamento := 'FOLHA TAREFEIROS';
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + TREgServico(ListaServico.Objects[ind]).SALARIO;
            end;
          ListaTRansf.Objects[i] := objAux;
        end
      else if copy(ListaServico.Strings[ind], 1, 1) = 'A' then
        begin
          tsetor := copy(ListaServico.Strings[ind], 2, 2) + 'A5' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := SetorDesc(copy(tsetor, 1, 2));
                  DEBITO := '*PROV # FOLHA';
                  CREDITO := '*PROV # FOLHA';
                  dtaDebito := dtCheque.Date;
                  dtaCredito := dtData1.Date;
                  TipoLancamento := 'Folha de Avulsos';
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + TREgServico(ListaServico.Objects[ind]).SALARIO;
            end;
          ListaTRansf.Objects[i] := objAux;
        end;
      if copy(ListaServico.Strings[ind], 1, 1) = 'X' then
        // inss sobre ferias gozadas
        begin
          tsetor := '99' + 'A2' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := 'GERAL ';
                  DEBITO := 'IMP # INSS'; // Pesquisar a data de pagamento
                  CREDITO := 'IMP # INSS';
                  TipoLancamento := 'INSS s/ FOLHA E FERIAS';
                  dtaDebito := dataPgInss(dtData1.Date);
                  dtaCredito := UltimodiaMes(dtData1.Date);
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + (TREgServico(ListaServico.Objects[ind]).INSS -
                TREgServico(ListaServico.Objects[ind]).SALFAM +
                TREgServico(ListaServico.Objects[ind]).TERC);
              // nào estamos pagando o sal.educação
            end;
          ListaTRansf.Objects[i] := objAux;
        end;
      if copy(ListaServico.Strings[ind], 1, 1) = 'Z' then
        // fgts sobre ferias gozadas
        begin
          tsetor := '99' + 'A6' + '    ';
          i := ListaTRansf.IndexOf(tsetor);
          if (i = -1) then
            begin
              objAux := TObjAux.Create;
              with objAux do
                begin
                  IndList := TList.Create;
                  VALOR := 0;
                  Descricao := 'GERAL ';
                  DEBITO := 'IMP # FGTS'; // Pesquisar a data de pagamento
                  CREDITO := 'IMP # FGTS';
                  TipoLancamento := 'FGTS Sobre a FERIAS GOZADAS';
                  dtaDebito := dataPgFgts(dtData1.Date);
                  dtaCredito := UltimodiaMes(dtData1.Date);
                end;
              ListaTRansf.AddObject(tsetor, objAux);
              i := ListaTRansf.IndexOf(tsetor);
            end
          else
            objAux := TObjAux(ListaTRansf.Objects[i]);
          with objAux do
            begin
              IndList.Add(pointer(ind));
              VALOR := VALOR + TREgServico(ListaServico.Objects[ind]).FGTS;
            end;
          ListaTRansf.Objects[i] := objAux;
        end;

    end;

  TStringList(ListaTRansf).sorted := true;

  {
    // verifica se os lançamentos de adiantamentos precisam de Ser Informados
  }

  if not PesquisadeAdiantamentos then
    ShowMessage('Adiantamentos Não Batem com os Lançamentos do Financeiro!!!!');

  pnString.Visible := true;
  // if (rbRelatorio.itemindex = 5) then
  // col_fixas := 1
  // else
  if rbRelatorio.itemindex = 2 then
    col_fixas := 1
  else
    col_fixas := 1;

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
      for ind1 := 0 to RowCount - 1 do
        Rows[ind1].Clear;
      for ind1 := 0 to ColCount - 1 do
        Cols[ind1].Clear;

      FixedRows := 1;
      FixedCols := 1;

      RowCount := 2;

      // tam da coluna fixa
      ColWidths[0] := ponto.X + 5;
      // Montagem do cabecário de 2 linhas
      // ind2
      colunas := 1;
      linhas := 0;

      if (rbRelatorio.itemindex = 7) then
        begin
          ColCount := col_fixas + 9;

          Cells[colunas, linhas] := 'Titular ';
          // folha diaristas, folha tarefeiros , folha avulsos
          ColWidths[colunas] := 40 * ponto.X;
          // inss folha, fgts folha, ferias pagas, inss e fgts ferias pagas,
          // prov. decimo e ferias (economico)
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Folha Liq.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Adiantamento',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, '(Folha-Adiant)',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'INSS Folha&Fe.',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGTS Folha',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Tarefeiros',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'Avulsos',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          Cells[colunas, linhas] := completestring(Canvas, 'FGTS s/Ferias',
            ColWidths[colunas], false);
          ColWidths[colunas] := 12 * ponto.X;
          INC(colunas, 1);

          totvalor := 0;

          linhas := FixedRows;
          ind := 0;

          for i := 1 to 9 do
            totais[i] := 0;
          for i := 1 to 9 do
            totaisDemi[i] := 0;

          tsetor := copy(ListaTRansf.Strings[ind], 1, 2) +
            copy(ListaTRansf.Strings[ind], 5, 4);
          tsetorpuro := copy(ListaTRansf.Strings[ind], 1, 2);
          linhapura := linhas;
          for ind := 0 to ListaTRansf.Count - 1 do
            begin
              objAux := TObjAux(ListaTRansf.Objects[ind]);
              if (objAux.VALOR = 0) and (objAux.ADIANT = 0) then
                continue;

              if trim(copy(ListaTRansf.Strings[ind], 5, 4)) <> '' then
                begin
                  if copy(ListaTRansf.Strings[ind], 1, 2) +
                    copy(ListaTRansf.Strings[ind], 5, 4) <> tsetor then
                    begin
                      INC(linhas, 1);
                      tsetor := copy(ListaTRansf.Strings[ind], 1, 2) +
                        copy(ListaTRansf.Strings[ind], 5, 4);
                      tsetorpuro := copy(ListaTRansf.Strings[ind], 1, 2);
                    end;
                  contlinha := linhas;
                end
              else
                begin
                  if copy(ListaTRansf.Strings[ind], 1, 2) <> tsetorpuro then
                    begin
                      INC(linhas, 1);
                      linhapura := linhas;
                      tsetorpuro := copy(ListaTRansf.Strings[ind], 1, 2);
                      tsetor := copy(ListaTRansf.Strings[ind], 1, 2) +
                        copy(ListaTRansf.Strings[ind], 5, 4);
                    end;
                  contlinha := linhapura;
                end;

              if (RowCount - 1) < contlinha then
                RowCount := contlinha + 1;

              if strtoint(copy(ListaTRansf.Strings[ind], 4, 1)) <> 1 then
                indcoluna := 3
              else
                indcoluna := 1;

              with objAux do
                begin
                  if Cells[1, contlinha] = '' then
                    Cells[1, contlinha] := Descricao;
                  Cells[indcoluna + strtoint(copy(ListaTRansf.Strings[ind], 4,
                    1)), contlinha] := completestring(Canvas,
                    floattostrf(VALOR, ffnumber, 10, 2), ColWidths[3], false);
                  totais[(indcoluna - 1) +
                    strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                    totais[(indcoluna - 1) +
                    strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] + VALOR;
                  if indcoluna = 1 then
                    begin
                      //
                      Cells[1 + indcoluna +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1)),
                        contlinha] := completestring(Canvas,
                        floattostrf(ADIANT, ffnumber, 10, 2),
                        ColWidths[3], false);
                      totais[1 + (indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                        totais[1 + (indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))]
                        + ADIANT;
                      if VALOR >= ADIANT then
                        begin
                          Cells[2 + indcoluna +
                            strtoint(copy(ListaTRansf.Strings[ind], 4, 1)),
                            contlinha] :=
                            completestring(Canvas, floattostrf(VALOR - ADIANT,
                            ffnumber, 10, 2), ColWidths[3], false);
                          totais[2 + (indcoluna - 1) +
                            strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                            totais[2 + (indcoluna - 1) +
                            strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] +
                            (VALOR - ADIANT);
                        end;
                    end;
                  if (indcoluna = 1) and (Demi <> 0) then
                    begin
                      totaisDemi
                        [(indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                        totaisDemi
                        [(indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] + VALOR;
                      totaisDemi
                        [1 + (indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                        totaisDemi
                        [1 + (indcoluna - 1) +
                        strtoint(copy(ListaTRansf.Strings[ind], 4, 1))]
                        + ADIANT;
                      if VALOR >= ADIANT then
                        begin
                          totaisDemi
                            [2 + (indcoluna - 1) +
                            strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] :=
                            totaisDemi
                            [2 + (indcoluna - 1) +
                            strtoint(copy(ListaTRansf.Strings[ind], 4, 1))] +
                            (VALOR - ADIANT);
                        end;

                    end;
                end;
            end;
          // coloca totais
          INC(linhas, 1);
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          Cells[1, linhas] := 'TOTAIS GERAIS';
          for i := 1 to 9 do
            begin
              Cells[1 + i, linhas] := completestring(Canvas,
                floattostrf(totais[i], ffnumber, 10, 2), ColWidths[3], false);
            end;

          for i := 1 to 3 do
            begin
              totais[i] := totais[i] - totaisDemi[i];
            end;
          INC(linhas, 1);
          if (RowCount - 1) < linhas then
            RowCount := linhas + 1;

          Cells[1, linhas] := '(TOTAIS - Demitidos)';
          for i := 1 to 3 do
            begin
              Cells[1 + i, linhas] := completestring(Canvas,
                floattostrf(totais[i], ffnumber, 10, 2), ColWidths[3], false);
            end;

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
  sbTransfere.enabled := true;

  // Guia.Free;
  Screen.cursor := velhoCursor;
end;

function TFrmRelOutros.PesqAdiantDemitido(tcodcad: string): double;
var
  tdataPadrao: TDateTime;
  tadiant: double;
  tsetor: string;
  encontro: Boolean;
  str: string;
  adoAdiantDemitidos: TAdoDAtaSet;
  adoMovFin: TAdoDAtaSet;
begin
  adoAdiantDemitidos := TAdoDAtaSet.Create(self);
  str := 'select  sum(adiant) tadiant from cltadian WHERE DATA BETWEEN ' +
    ' CTOD(''' + formatdatetime('mm/dd/yyyy', oAtualFolha.inicio) + ''') AND  '
    + 'CTOD(''' + formatdatetime('mm/dd/yyyy', UltimodiaMes(dtData1.Date)) +
    ''') AND  ' + ' (TRAB = ''' + tcodcad + ''')';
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

  // Inserir a Questão do Adiantamento a demitidos
  { if tadiant <> 0 then
    begin
    str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', tdataPadrao) + ''') ' +
    ' AND (DOC_FISC LIKE ''' + 'SIST_RESC' + ''') ORDER BY DATA';
    adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
    adoMovFin.BeforePost := tblMovFinBeforePost;
    adoMovFin.Name := 'MOV_FIN';

    with adoMovFin do
    begin
    tsetor := trim(objAux.Descricao);
    encontro := false;
    while (FieldbyName('DATA').AsDateTime < (tdataPadrao + 3)) and
    (result < tadiant) and (not Eof) do
    begin
    // verifica primeiro se o registro dos demitidos está
    if (FieldbyName('DOC_FISC').asString <> 'SIST_RESC') then
    begin
    next;
    continue;
    end;
    if (pos('[' + objAux.TRAB + ']', FieldbyName('HIST').asString) <>
    0) and (FieldbyName('DEBITO').asString = objAux.CREDITO) then
    begin
    encontro := true;
    if (FieldbyName('VALOR').asFloat <> tadiant) and
    (not FieldbyName('CREDITO').isnull) and
    (copy(FieldbyName('CREDITO').asString, 1, 2) <> '00') then
    begin
    result := -1;
    ShowMessage('Operação Abortada para ' + objAux.Descricao +
    ' Vlr Adiant. já Lançado Difere do Encontrado');
    break;
    end;
    if (FieldbyName('VALOR').asFloat <> tadiant) then
    begin
    if MessageDlg(objAux.Descricao +
    ' Vlr Adiant Difere do Encontrado. Altera' + '?',
    mtConfirmation, [mbYes, mbNo], 0) = mrNo then
    begin
    edit;
    FieldbyName('OUTRO_ID').asInteger := mestre_mov_id;
    result := FieldbyName('VALOR').asFloat;
    post;
    break;
    end
    else
    begin
    edit;
    FieldbyName('OUTRO_ID').asInteger := mestre_mov_id;
    FieldbyName('VALOR').asFloat := tadiant;
    result := FieldbyName('VALOR').asFloat;
    post;
    break;
    end;
    end;
    edit;
    FieldbyName('OUTRO_ID').asInteger := mestre_mov_id;
    result := FieldbyName('VALOR').asFloat;
    post;
    break;
    end;
    next;
    end;
    if not encontro then
    begin

    end;
    end;
    end;
  }
end;

function TFrmRelOutros.PesquisadeAdiantamentos: Boolean;
var

  i, ind: integer;

  totvalor: double;
  objAux: TObjAux;
  oServ: TREgServico;
  indnum, indser: integer;
  totaisadiant, TotalFin: double;
  tsetor, tsetorpuro: string;
  dataAdiant: TDateTime;
begin
  { totaisadiant := 0;
    DataAdiant := 0;
    for ind := 0 to ListaTRansf.Count - 1 do
    begin
    if strtoint(copy(ListaTransf.Strings[ind],4,1)) <> 1 then continue;
    objAux := TObjAux(ListaTRansf.Objects[ind]);
    if  (objAux.Valor = 0) and (objAux.Adiant = 0) then continue;
    totaisadiant := TotaisAdiant + objAux.adiant;
    if dataAdiant = 0 then
    dataAdiant := ObjAux.DtaDebito;
    end;

    TotalFin := 0;
    with dmTRab.tblMov_fin  do
    begin
    active := false;
    indexName := 'IFIN1';
    active := true;
    IndexDefs.UpDate;
    setKey;
    FieldbyName('DATA').asDateTime := DataAdiant;
    GotoNearest;
    while not eof and  (FieldbyName('DATA').asDateTime <= (dataAdiant + 6)) do
    begin
    if (Trim(FieldbyName('DEBITO').asString) = 'PROV # FOLHA')  and
    ( Pos('QUINZENAL',FieldbyName('HIST').asString) <> 0) then
    TotalFin := totalFin +FieldByName('VALOR').value;
    next;
    end;
    active := false;
    end;
    result := false;
    if (ptRound(TotalFin,2) = ptRound(TotaisAdiant,2)) then
    Result := true;

  }
end;

{ function PesquisaIgualdade(tsubvalor, tcampo: string): Boolean;
  var
  vetSub: TStrings;
  ind, i: integer;
  begin
  result := false;

  vetSub := TStringList.Create;

  ind := pos('/', tsubvalor);
  while (ind <> 0) do
  begin
  vetSub.Add(copy(tsubvalor, 1, (ind - 1)));
  delete(tsubvalor, 1, ind);
  ind := pos('/', tsubvalor);
  end;
  if tsubvalor <> '' then
  vetSub.Add(tsubvalor);

  for ind := 0 to (vetSub.Count - 1) do
  begin
  if (vetSub[ind] = tcampo) then
  begin
  result := true;
  break;
  end;
  end;
  vetSub.Free;

  end;
}
procedure TFrmRelOutros.sbTransfereClick(Sender: TObject);
// fazer as transferencias

var
  tativo, tativo_DetalheCentro, tativo_Detalhe1, tret: Boolean;
  ttipo: integer;
  i, ind, ind1, j, ind2: integer;
  velhoCursor: TCursor;
  objAux: TObjAux;
  oServ: TREgServico;
  tdataPadrao: TDateTime;
  TMOV_ID, z: integer;
  oldBeforePGRC, oldBeforeFIN, oldBeforeCentro: TDataSetNotifyEvent;
  totadiant, tadiant: double;
  str, tsetor, ttrab: string;
  mselecao: TGridRect;
  adoMov_PgRc: TAdoDAtaSet;
  adoMovFin: TAdoDAtaSet;
  adoctacentro, adoAdiant: TAdoDAtaSet;
begin

  adoMovFin := TAdoDAtaSet.Create(self);
  adoctacentro := TAdoDAtaSet.Create(self);
  adoMov_PgRc := TAdoDAtaSet.Create(self);
  adoAdiant := TAdoDAtaSet.Create(self);

  if ListaServico.Count < 1 then
    exit;
  if ListaTRansf.Count < 1 then
    exit;
  // if (rbRelatorio.itemindex = 5) then
  // begin
  // sbTransfereDemi;
  // exit;
  // end;

  Screen.cursor := CRHourGlass;

  try
    begin
      if cbTransferencia.itemindex = 1 then
        tdataPadrao := dtData1.DateTime
      else
        begin
          if not(dtData1.Date + 5 < UltimodiaMes(dtData1.Date)) then
            tdataPadrao := UltimodiaMes(dtData1.DateTime)
          else
            tdataPadrao := dtData1.DateTime;
          for ind := 0 to ListaTRansf.Count - 1 do
            begin
              objAux := TObjAux(ListaTRansf.Objects[ind]);
              with objAux do
                begin
                  if (ADIANT <> 0) and
                    (not(dtData1.Date + 5 < UltimodiaMes(dtData1.Date))) then
                    continue; // isola o
                  if (copy(ListaTRansf.Strings[ind], 3, 2) = 'A1') or
                    (copy(ListaTRansf.Strings[ind], 3, 2) = 'A4') or
                    (copy(ListaTRansf.Strings[ind], 3, 2) = 'A5') then
                    begin
                      tdataPadrao := dtaCredito;
                      break;
                    end;
                end;
            end;
        end;
      str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
        formatdatetime('yyyymmdd', tdataPadrao) + ''') ' +
        ' AND (DOC_FISC LIKE ''' + 'SIST_RURAL' + ''') ';
      adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
        adoMov_PgRc);

      with adoMov_PgRc do
        begin
          while (not Eof) do
            begin

              TMOV_ID := FieldbyName('MOV_ID').asInteger;
              str := 'SELECT * FROM MOV_FIN WHERE OUTRO_ID = ' +
                inttostr(TMOV_ID);
              adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
                adoMovFin);
              adoMovFin.BeforePost := tblMovFinBeforePost;
              adoMovFin.Name := 'MOV_FIN';
              with adoMovFin do
                begin
                  while (not Eof) do
                    begin
                      if (not FieldbyName('CREDITO').isnull) and
                        ((copy(FieldbyName('CREDITO').asString, 1, 2) <> '00'))
                      then
                        begin
                          edit;
                          FieldbyName('OUTRO_ID').asInteger := 0;
                          post;
                          next;
                          continue;
                        end;
                      str := ConstruaDelete((adoMovFin as TCustomADODataSet),
                        'MOV_FIN', 'ID');
                      if str <> '' then
                        begin
                          if not GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR)
                          then
                            ShowMessage
                              ('Problemas na Exclusao da tabela:MOV_FIN');
                        end;
                      next;
                    end;
                end;
              str := 'DELETE FROM CTACENTR WHERE MOV_ID = ' + inttostr(TMOV_ID);
              if not GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR) then
                ShowMessage('Problemas na Exclusao da tabela:CTACENTR');

              str := ConstruaDelete((adoMov_PgRc as TCustomADODataSet),
                'MOV_PGRC', 'ID');
              if str <> '' then
                begin
                  if not GenericoAdoEdite(str, dmadofinan.PATH_ESCRITOR) then
                    ShowMessage('Problemas na Exclusao da tabela:MOV_PGRC');
                end;
              next;
            end;
        end;

    end;
  except
    ShowMessage('Erro Deletar');
    Screen.cursor := velhoCursor;
    exit;

  end;

  try
    begin

      str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
        formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
      adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
        adoMov_PgRc);

      str := 'SELECT * FROM MOV_FIN WHERE ' + '(dtos(data) >= ''' +
        formatdatetime('yyyymmdd', tdataPadrao) + ''') ' +
        'AND (dtos(data) <= ''' + formatdatetime('yyyymmdd', tdataPadrao + 3) +
        ''') ' + ' AND (DOC_FISC LIKE ''' + 'SIST_RURAL' + ''') ';

      adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
      str := 'SELECT * FROM CTACENTR WHERE ' + '(dtos(data) = ''' +
        formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
      adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
        adoctacentro);

      adoMov_PgRc.BeforePost := tblMovFinBeforePost;
      adoMovFin.BeforePost := tblMovFinBeforePost;
      adoctacentro.BeforePost := tblCtaCentroBeforePost;
      adoMov_PgRc.Name := 'MOV_PGRC';
      adoMovFin.Name := 'MOV_FIN';
      adoctacentro.Name := 'CTACENTR';

      for ind := 0 to ListaTRansf.Count - 1 do
        begin
          objAux := TObjAux(ListaTRansf.Objects[ind]);
          with objAux do
            begin
              if VALOR = 0 then
                continue;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A1' then
                begin // folhas de pag. clt
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString := 'PROV.PAG FOLHAS';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;

                  str := 'select data, sum(adiant) tadiant from cltadian WHERE DATA BETWEEN '
                    + ' CTOD(''' + formatdatetime('mm/dd/yyyy',
                    oAtualFolha.inicio) + ''') AND  ' + 'CTOD(''' +
                    formatdatetime('mm/dd/yyyy', UltimodiaMes(dtData1.Date)) +
                    ''') AND  ' + ' (TRAB = ''' + objAux.TRAB + ''')';

                  adoAdiant := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
                    adoAdiant);
                  tdataPadrao := 0;
                  tadiant := 0;
                  if not adoAdiant.Eof then
                    begin
                      if (not adoAdiant.FieldbyName('DATA').isnull) and
                        not(adoAdiant.FieldbyName('tadiant').isnull) then
                        begin
                          tdataPadrao := adoAdiant.FieldbyName('DATA').Value;
                          tadiant := adoAdiant.FieldbyName('tAdiant').Value;
                        end;
                    end;
                  with adoMovFin do
                    begin
                      first;
                      totadiant := 0;
                      if tadiant <> 0 then
                        begin

                          tsetor := trim(SETOR);
                          if length(tsetor) = 1 then
                            tsetor := '0' + tsetor;
                          while (FieldbyName('DATA').AsDateTime <
                            (tdataPadrao + 3)) and (totadiant < tadiant) and
                            (not Eof) do
                            begin

                              if ((pos('[' + SETOR + ']',
                                FieldbyName('HIST').asString) <> 0) or
                                (pos('[' + tsetor + ']',
                                FieldbyName('HIST').asString) <> 0)) and
                                (FieldbyName('DEBITO').asString = CREDITO) then
                                begin
                                  edit;
                                  FieldbyName('OUTRO_ID').asInteger :=
                                    adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                                  totadiant := totadiant +
                                    FieldbyName('VALOR').asFloat;
                                  post;
                                  break;
                                end;
                              next;
                            end;
                        end;
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      if totadiant > VALOR then
                        FieldbyName('VALOR').Value := 0
                      else
                        FieldbyName('VALOR').Value := (VALOR - totadiant);
                      FieldbyName('FORN').asString := Descricao;
                      FieldbyName('HIST').asString := 'PG FOLHA CLT ' +
                        Descricao;
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;

                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if (oServ.SALARIO - oServ.INSS + oServ.SALFAM) = 0 then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.SALARIO -
                            oServ.INSS + oServ.SALFAM;
                          FieldbyName('ICODSER').asInteger := 4;
                          FieldbyName('HISTORICO').asString :=
                            'PG FOLHA RURAL CLT';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A4' then
                begin
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString :=
                    'PROV.PAG FOLHA TAREFEIROS';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;

                  with adoMovFin do
                    begin
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      FieldbyName('VALOR').Value := VALOR;
                      FieldbyName('FORN').asString := Descricao;
                      FieldbyName('HIST').asString := 'PG FOLHA TAREFEIRO ' +
                        Descricao;
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;

                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if (oServ.SALARIO = 0) then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.SALARIO;
                          FieldbyName('ICODSER').asInteger := 4;
                          FieldbyName('HISTORICO').asString :=
                            'PG FOLHA RURAL TAREFEIRO';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A5' then
                begin // folhas Avulsos
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString :=
                    'PROV.PAG FOLHA AVULSOS';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;

                  with adoMovFin do
                    begin
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      FieldbyName('VALOR').Value := VALOR;
                      FieldbyName('FORN').asString := Descricao;
                      FieldbyName('HIST').asString := 'PG FOLHA AVULSO ' +
                        Descricao;
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;

                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if (oServ.SALARIO = 0) then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.SALARIO;
                          FieldbyName('ICODSER').asInteger := 4;
                          FieldbyName('HISTORICO').asString :=
                            'PG FOLHA RURAL AVULSOS';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A2' then
                begin //
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString :=
                    'PROV.PAG INSS FOLHA';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;

                  with adoMovFin do
                    begin
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      FieldbyName('VALOR').Value := VALOR;
                      FieldbyName('FORN').asString :=
                        'INSS - INSTITUTO NACIONAL DO SEGURO SOCIAL';
                      FieldbyName('HIST').asString := 'PAG INSS SOBRE A FOLHA';
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;

                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if (oServ.INSS - oServ.SALFAM + oServ.TERC) = 0 then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.INSS -
                            oServ.SALFAM + oServ.TERC;
                          FieldbyName('ICODSER').asInteger := 5;
                          FieldbyName('HISTORICO').asString :=
                            'ENCARGOS PAGOS INSS SOBRE FOLHA e FERIAS';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A3' then
                begin //
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString :=
                    'PROV.PAG FGTS FOLHA';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;
                  with adoMovFin do
                    begin
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      FieldbyName('VALOR').Value := VALOR;
                      FieldbyName('FORN').asString :=
                        'CAIXA ECONOMICA FEDERAL ';
                      FieldbyName('HIST').asString := 'PAG FGTS FOLHA';
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;

                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if oServ.FGTS = 0 then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.FGTS;
                          FieldbyName('ICODSER').asInteger := 5;
                          FieldbyName('HISTORICO').asString :=
                            'FGTS PAGOS SOBRE FOLHA';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
              if copy(ListaTRansf.Strings[ind], 3, 2) = 'A6' then
                begin //
                  adoMov_PgRc.Insert;
                  adoMov_PgRc.FieldbyName('DATA').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('DATA_EMI').Value := dtaCredito;
                  adoMov_PgRc.FieldbyName('VALOR').Value := VALOR;
                  adoMov_PgRc.FieldbyName('CREDITO').asString := CREDITO;
                  adoMov_PgRc.FieldbyName('HIST').asString :=
                    'PROV.PAG FGTS FERIAS';
                  adoMov_PgRc.FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                  adoMov_PgRc.post;

                  with adoMovFin do
                    begin
                      Insert;
                      FieldbyName('DATA').Value := dtaDebito;
                      FieldbyName('DATA_EMI').Value := dtaDebito;
                      FieldbyName('VALOR').Value := VALOR;
                      FieldbyName('FORN').asString :=
                        'CAIXA ECONOMICA FEDERAL ';
                      FieldbyName('HIST').asString := 'PAG FGTS FOLHA';
                      FieldbyName('DOC_FISC').asString := 'SIST_RURAL';
                      FieldbyName('DEBITO').asString :=
                        adoMov_PgRc.FieldbyName('CREDITO').asString;
                      FieldbyName('EMISSOR').asString :=
                        adoMov_PgRc.FieldbyName('EMISSOR').asString;
                      FieldbyName('OUTRO_ID').asInteger :=
                        adoMov_PgRc.FieldbyName('MOV_ID').asInteger;;
                      post;
                    end;
                  for ind1 := 0 to IndList.Count - 1 do
                    begin
                      oServ := TREgServico
                        (ListaServico.Objects[integer(IndList[ind1])]);
                      if oServ.FGTS = 0 then
                        continue;
                      with adoctacentro do
                        begin
                          Insert;
                          FieldbyName('DATA').Value := dtaDebito;
                          FieldbyName('NUM_MOD').Value := oServ.NUMMOD;
                          FieldbyName('CODSER').Value := oServ.CODSER;
                          FieldbyName('SETOR').Value := oServ.SETOR;
                          FieldbyName('GLEBA').Value := oServ.CENTRO;
                          FieldbyName('QUADRA').Value := oServ.QUADRA;
                          FieldbyName('VALOR').Value := oServ.FGTS;
                          FieldbyName('ICODSER').asInteger := 5;
                          FieldbyName('HISTORICO').asString :=
                            'FGTS PAGOS SOBRE FERIAS';
                          FieldbyName('DOC').asString := 'SIST_RURAL';
                          FieldbyName('MOV_ID').asInteger :=
                            adoMov_PgRc.FieldbyName('MOV_ID').asInteger;
                          post;
                        end;
                    end;
                end;
            end;
          objAux.IndList.Free;
          objAux.Free;
        end;

    end;
  finally
    adoMovFin.Destroy;
    adoctacentro.Destroy;
    adoMov_PgRc.Destroy;
    adoAdiant.Destroy;

    // CrieIndexDBTrabalho(tblCentro);
    sbTransfere.enabled := false;
    Screen.cursor := velhoCursor;
  end;

end;

procedure TFrmRelOutros.Sefip;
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
  strgroup, sqlstring, datastring, str, strreaj, strferias: string;
  adocltferias: TAdoDAtaSet;
  fator, tsalbase: double;
  adoTempo: TAdoDAtaSet;
begin
  ListaServico.Clear;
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

  // Criar uma tabela temporária...
  adoTempo := TAdoDAtaSet.Create(self);

  str := 'SELECT   CLTFOLHA.trab, substr(CLTCAD.GLECAD,1,2) as glecad1, CLTCAD.nomecad, CLTCAD.SALBASE, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria, CLTCAD.MENSALISTA,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    +
  // ' SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '+
  // ' SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, '+
    'SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.vlr_hxn) ' +
    ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM            CLTFOLHA, CLTCAD ' +
    ' WHERE        CLTFOLHA.trab = CLTCAD.codcad AND (substr(dtos(CLTFOLHA.data), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + ''')';

  strferias :=
    'SELECT  cod ,salbase as salbasefer , media , diasabono, (vlr +tercvlr+ vlrabono) as VlrFerias '
    + ' FROM            ferias ' +
    '  WHERE        (substr(dtos(data), 1, 6) = ''' + formatdatetime('yyyymm',
    fim) + ''')';

  if cbImposto.Checked then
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
    end;

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) > '''
    + formatdatetime('yyyymm', fim) + '''))';

  strgroup :=
    ' GROUP BY CLTFOLHA.trab, glecad1,CLTCAD.nomecad, CLTCAD.conta1, CLTCAD.cbo, CLTCAD.categoria,CLTCAD.MENSALISTA,CLTCAD.SALBASE ';

  if rbOrdem.itemindex = 1 then
    strgroup := strgroup + ' ORDER BY glecad1,CLTFOLHA.trab' //
  else if rbOrdem.itemindex = 2 then
    strgroup := strgroup + ' ORDER BY NOMECAD '; //

  sqlstring := ' AND (TIPO = ''D'') ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  str := str + sqlstring + strgroup;

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  adocltferias := TAdoDAtaSet.Create(self);
  adocltferias := DevolveQuery(strferias, dmadofinan.PATH_TRABALHO, '',
    adocltferias);

  adoTempo.Recordset := nil;

  // crie os campos

  for i := 0 to adocltfolha.FieldDefs.Count - 1 do
    begin
      adoTempo.FieldDefs.Add(
          adocltfolha.FieldDefs[i].Name,
          adocltfolha.FieldDefs[i].DataType,
          adocltfolha.FieldDefs[i].Size);

    end;

  for i := 0 to adocltferias.FieldDefs.Count - 1 do
    begin
      if (uppercase(adocltferias.FieldDefs[i].Name) <> 'COD') then
        adoTempo.FieldDefs.Add(
            adocltferias.FieldDefs[i].Name,
            adocltferias.FieldDefs[i].DataType,
            adocltferias.FieldDefs[i].Size);

    end;

  adoTempo.CreateDataSet;

  // preencha os dados

  while not adocltfolha.Eof do
    begin
      try
        adoTempo.Insert;
        for i := 0 to adocltfolha.FieldCount - 1 do
          begin
            if (adocltfolha.Fields[i].FieldKind = fkdata) then
              adoTempo.FieldbyName(adocltfolha.Fields[i].DisplayName).Value :=
                adocltfolha.Fields[i].Value;
          end;
        adoTempo.post;
      except
        ShowMessage('Erro Linha 9280 frelcltprod');
      end;
      adocltfolha.next;
    end;
  // ponha os valores de ferias
  while not adocltferias.Eof do
    begin
      try
        adoTempo.Filter := 'TRAB = ''' + adocltferias.FieldbyName('COD')
          .asString + '''';
        adoTempo.Filtered := true;
        if adoTempo.RecordCount > 0 then
          begin
            adoTempo.edit;

            for i := 0 to adocltferias.FieldCount - 1 do
              begin
                if (adoTempo.FieldDefs.IndexOf(adocltferias.Fields[i]
                  .DisplayName) < 0) then
                  continue;
                if (adocltferias.Fields[i].FieldKind = fkdata) then
                  adoTempo.FieldbyName(adocltferias.Fields[i].DisplayName).Value
                    := adocltferias.Fields[i].Value;
              end;
            adoTempo.post;
          end;
      except
        ShowMessage('Erro Linha 9280 frelcltprod');
      end;
      adocltferias.next;
    end;

  adoTempo.Filtered := false;
  adoTempo.first;

end;

procedure TFrmRelOutros.tblMovFinBeforePost(DataSet: TDataSet);
var
  AdoCommand: TAdoCommand;
  serverclass: TServerMethods1Client;
  str: string;
  arayvalue: TJsonValue;
begin
  if not Trig_INC_PgRC(DataSet) then
    abort;
  if (DataSet as TDataSet).Name = 'MOV_PGRC' then
    if not Pre_Inc_Mestre(DataSet) then
      abort;
  if (DataSet as TDataSet).Name = 'MOV_FIN' then
    if not Pre_Inc_Det1(DataSet) then
      abort;

  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, (DataSet as TDataSet).Name);
  // nao cria
end;

function TFrmRelOutros.Trig_INC_PgRC(DataSet: TDataSet): Boolean;
var
  tid, TMOV_ID: integer;
  ClassTeste: TServerMethods1Client;
  arrayjson: TJSONArray;
  str: string;
  nometabela: string;
begin
  result := true;
  if DataSet.State in [dsInsert] then
    begin
      try
        nometabela := copy(uppercase(DataSet.Name), 1);
        if uppercase(DataSet.Name) = 'MOV_PGRC' then
          nometabela := 'MOV_PGRC.DBF'
        else if uppercase(DataSet.Name) = 'MOV_FIN' then
          nometabela := 'MOV_FIN.DBF'
        else
          begin
            result := false;
            exit;
          end;
        // tid := 1;
        TMOV_ID := 1;
        if (not dmadofinan.SqlConnection1.Connected) then
          dmadofinan.SqlConnection1.Connected := true;
        ClassTeste := TServerMethods1Client.Create
          (dmadofinan.SqlConnection1.DBXConnection);
        str := 'Select MAX(MOV_ID)  from ' + nometabela;
        arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
          dmadofinan.PATH_ESCRITOR, str, '');
        if (arrayjson.Size > 0) then
          begin
            TMOV_ID := strtoint(arrayjson.Get(0).Value) + 1;
          end;
        if TMOV_ID <> 0 then
          with DataSet do
            FieldbyName('MOV_ID').asInteger := TMOV_ID;

      except
        result := false;
      end;
    end;

end;

function TFrmRelOutros.Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
var
  temissor: string;
begin
  result := true;
  if not DataSet.Modified then
    exit;
  if not(DataSet.State in [dsEdit, dsInsert]) then
    exit;
  temissor := Ache_Emissor(DataSet.FieldbyName('CREDITO').asString);
  DataSet.FieldbyName('EMISSOR').asString := temissor;
  if (DataSet.State in [dsInsert]) then
    begin
      DataSet.FieldbyName('TIPO').asString := 'P'
    end;

end;

function TFrmRelOutros.Pre_Inc_Det1(DataSet: TDataSet): Boolean;
var
  tmestre: integer;
begin
  result := true;
  // irá funcionar como no pós
  with DataSet do
    begin
      FieldbyName('TP_FIN').asBoolean := true;
      FieldbyName('TIPO').asString := 'P';
      if FieldbyName('HIST').asString = '' then
        FieldbyName('HIST').asString := 'PAGAMENTO';
      FieldbyName('VENC').AsDateTime := FieldbyName('DATA').AsDateTime;

    end;

end;

procedure TFrmRelOutros.tblCtaCentroBeforePost(DataSet: TDataSet);
var
  serverclass: TServerMethods1Client;
  jsonarray: TJSONArray;
  str: string;
begin
  if DataSet.State in [dsInsert] then
    with DataSet do
      begin
        FieldbyName('DBCR').asString := 'D';
        GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'CTACENTR');
      end;
end;

procedure TFrmRelOutros.ckTodosClick(Sender: TObject);
begin
   chekmensalista.Checked := false;
end;

procedure TFrmRelOutros.Datatar2Change(Sender: TObject);
begin
  if cbTransferencia.itemindex <> 1 then
    exit;
  if (Sender as TDateTimePicker).Date < dtData1.Date then
    dtData1.Date := (Sender as TDateTimePicker).Date;
end;

procedure TFrmRelOutros.sbmatricialClick(Sender: TObject);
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

  { if rbRelatorio.itemindex = 5 then
    begin
    ImprimeRescisao;
    exit;
    end;
  }
  for i := 18 to 26 do
    ColunasDouble[i] := -2;

  DecodeDate(dtData1.DateTime, aa, mm, dd);
  ultimodia := integer(dd);
  inicio := EncodeDate(aa, mm, 01);

  tempresa := dmadofinan.UD_NOMEFIRMA;//'M.Libânio Agrícola S.A.';
  if oPesquisa.Pagina['Geral'] <> nil then
    with oPesquisa.Pagina['Geral'] do
      begin
        if NumLinhas > 0 then
          if Checked[0] and (variavel[0, 0] <> '') then
            tempresa := dmadofinan.UD_NOMEFIRMA+' - '+//'M.Libânio Agrícola S.A. - ' +
              SetorDesc(copy(variavel[0, 0], 1, 2))
          else

      end;

{$IFNDEF MLSA}
  tempresa := '';
{$ENDIF}
  if rbRelatorio.itemindex = 3 then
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

procedure TFrmRelOutros.SBExportaClick(Sender: TObject);
begin
  Application.CreateForm(TFrmSdoExporta, FrmSdoExporta);
  if (rbRelatorio.itemindex = 3) or (rbRelatorio.itemindex = 5) then // or
    // (rbRelatorio.itemindex = 6) then
    FrmSdoExporta.par := true
  else
    FrmSdoExporta.par := false;
  FrmSdoExporta.sgCheque := sgRelatorio;
  FrmSdoExporta.ShowModal;
  FrmSdoExporta.Refresh;
  FrmSdoExporta.Destroy;
end;

procedure TFrmRelOutros.SimulaPassivo;
var
  i, j, ind, indnum, indser, z, depende: integer;
  tret: Boolean;
  oServ: TREgServico;
  // totliq, totbruto, tvlrBruto, tbbValor : double;
  BMark, BMark2: TBookMark;
  tindexName, tindexName2, ttipoDemi: string;
  tactive, tactive2: Boolean;
  inicio, tfim: TDateTime;
  Ano, Mes, Dia, ano2, mes2, dia2: word;
  nper: integer;
  tcentro, tsetor, tnum, tcodser, tcod, tsetorfolha, ttrab: string;
  tinss, tsal, tsalbase, totdecimo, tadiant: double;
  oFerias: TFerias;
  oInfoCAD: TobjCLTINFO;
  TotFerias, FERIASPROP, TercFerias, tsalmed, TotMulta, DecimoAviso: double;
  // ListaFerias : TList:
  tnovadata, tinicioAquis, tDemi, tadmi, tinicioano: TDateTime;
  contferias: integer;
  contaviso: integer;
  sqlstring, datastring, str: string;
begin

  ListaServico.Clear;
  DecodeDate(dtData1.Date, Ano, Mes, Dia);
  inicio := EncodeDate(Ano, Mes, 01);

  str := 'SELECT * FROM CLTCAD WHERE ' +
    ' ( (alltrim(dtos(demi)) = '''') OR  ' +
  // demitidos só os do mes..
    '(substr(dtos(demi), 1, 6) = '''' ' + formatdatetime('yyyymm',
    oAtualFolha.inicio) + ''')) AND ' + '  (alltrim(dtos(prazo)) = '''') AND ' +
    '  ((alltrim(dtos(admi)) <> '''') AND ' +
  // admitidos antes do fim do periodo
    '( ADMI < CTOD(''' + formatdatetime('mm/dd/yyyy', oAtualFolha.fim) +
    ''') ) )  ' + ' ORDER BY NOMECAD';

  adocltcad := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltcad);
  with adocltcad do
    begin
      if active = false then
        active := true;
      first;
      while not Eof do
        begin

          tsetorfolha := SetorAtual(FieldbyName('GLECAD').asString);
          tcentro := FieldbyName('GLECAD').asString;
          ttrab := FieldbyName('CODCAD').asString;
          tDemi := oAtualFolha.fim; // FieldbyName('DEMI').asDateTime;
          tinicioano := UmAnoaMenos(tDemi) + 1;
          tadmi := FieldbyName('ADMI').AsDateTime;
          ttipoDemi := FieldbyName('TIPODEMI').asString;
          tsetor := tsetorfolha;

          {
            'RESCISÃO C/JUSTA CAUSA,INICIATIVA EMPREGADOR'  := 'H';
            'RESCISÃO S/JUSTA CAUSA,INICIATIVA EMPREGADOR'  := 'A';
            'RESCISÃO POR CULPA RECÍPROCA OU FORÇA MAIOR '  := 'B';
            'RESCISÃO POR TERMINO DE CONTRATO A TERMO    '  := 'C';
            'RESCISÃO POR INICIATIVA DO EMPREGADO        '  := 'J';
            'OUTROS MOTIVOS                              '  := 'L';
          }

          if FieldbyName('SALRESC').asFloat <> 0 then
            begin
              tsalbase := FieldbyName('SALRESC').asFloat;
              tsalmed := tsalbase;
            end
          else
            begin
              tsalbase :=
                ptRound(oAtualFolha.CalcSalBase(FieldbyName('CODCAD').asString,
                FieldbyName('SALBASE').asFloat, FieldbyName('ADMI').AsDateTime,
                tDemi), 2);
              tsalmed := oAtualFolha.CalcSalMedio(FieldbyName('CODCAD')
                .asString, UmAnoaMenos(tDemi) + 1, tDemi, tsalbase) + tsalbase;
            end;
          tinicioAquis := FieldbyName('ADMI').AsDateTime;

          tnovadata := oAtualFolha.NovaDataAquis(FieldbyName('CODCAD').asString,
            FieldbyName('ADMI').AsDateTime, oAtualFolha.fim);
          TotFerias := 0;
          FERIASPROP := 0;
          TercFerias := 0;
          contferias := 0;
          TotMulta := 0;
          DecimoAviso := 0;
          if FieldbyName('AVISO').asString = 'X' then
            contaviso := 1
          else
            contaviso := 0;

          if (not FieldbyName('VLRFGTS').isnull) then
            TotMulta := ptTruncRound(FieldbyName('VLRFGTS').asFloat / 2, 2);

          if (ttipoDemi <> 'I1') then
            TotMulta := 0;

          if (tnovadata > tDemi) and (tadmi < tinicioano) then
            begin
              tnovadata := UmAnoaMenos(tnovadata);
            end;

          while (tnovadata <= tDemi) do
            begin
              if contferias > 0 then
                TotFerias := TotFerias + (2 * tsalmed)
              else
                TotFerias := TotFerias + tsalmed;
              tinicioAquis := tnovadata + 1;
              tnovadata := UmAnoaMais(tinicioAquis) - 1;
            end;

          if (tnovadata > tDemi) or (contaviso > 0) then
            begin
              DecodeDate(tDemi, Ano, Mes, Dia);
              DecodeDate(tinicioAquis, ano2, mes2, dia2);
              nper := contaviso + ((Ano - ano2) * 12);
              nper := nper + (Mes - mes2);
              if (Dia < dia2) then
                begin
                  if (Dia - dia2) < -15 then
                    nper := nper - 1;
                end
              else if ((Dia - dia2) >= 15) then
                nper := nper + 1;
              FERIASPROP := ptRound((tsalmed * nper) / 12, 2);
            end;
          TercFerias := ptRound((TotFerias + FERIASPROP) / 3, 2);

          // Lança Férias, (Férias, Pro

          if TotFerias > 0 then
            begin // Ferias vencidas pagas na rescisao
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('A' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('A' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('A' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + TotFerias;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          if FERIASPROP > 0 then
            begin // Ferias Proporcionais
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('B' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi; // FieldbyName('DEMI').asDateTime;
                      TipoDemi := ''; // FieldbyName('TIPODEMI').asString;
                      Admi := tadmi;
                    end;
                  ListaServico.AddObject('B' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('B' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + FERIASPROP;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          if TercFerias > 0 then
            begin // Terc Sobre Ferias  pagas na rescisao
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('FERIAS');
              ind := ListaServico.IndexOf('C' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('C' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('C' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + TercFerias;
                  CUSTOTOT := SALARIO;
                end;
              ListaServico.Objects[ind] := oServ;
            end;

          // Calculo de Decimo Terceiro
          totdecimo := 0;

          nper := oAtualFolha.NPeridoDecimo(FieldbyName('ADMI').AsDateTime,
            tDemi, FieldbyName('CODCAD').asString);
          // nper := nper + ContAviso;
          if nper > 0 then
            begin
              DecodeDate(tDemi, Ano, Mes, Dia);
              tadiant := oAtualFolha.VlrAdiantDecimo(EncodeDate(Ano, 01, 01),
                tDemi, FieldbyName('CODCAD').asString);
              totdecimo := ptRound(((nper * tsalmed) / 12), 2);
              if contaviso > 0 then
                begin
                  DecimoAviso := ptRound((tsalmed / 12), 2);
                end;
              if tadiant > 0 then
                totdecimo := totdecimo - tadiant;
              if totdecimo < 0 then
                totdecimo := 0;
            end;
          if (ttipoDemi = 'H ') then
            begin
              totdecimo := 0;
              DecimoAviso := 0;
            end;

          if totdecimo > 0 then
            begin // Decimo Pago na Rescisão
              tnum := ModeloCod('PAGTO ENCARGOS');
              tcodser := ServicoCod('DECIMO');
              ind := ListaServico.IndexOf('E' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;

                    end;
                  ListaServico.AddObject('E' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('E' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + totdecimo;
                  FGTS := FGTS + ptTruncRound
                    (((oAtualFolha.Valor_TaxaFGts(tDemi) / 100) *
                    totdecimo), 2);
                  INSS := INSS + oAtualFolha.CalcInss(tDemi, totdecimo);
                  TERC := TERC + ptTruncRound(totdecimo * 0.002, 2);
                  CUSTOTOT := SALARIO;
                end;
            end;
          if DecimoAviso > 0 then
            begin // DecimodoAviso Pago na Rescisão
              tnum := ModeloCod('ENCARGOS SOCIAIS');
              tcodser := ServicoCod('AVISO PREVIO');
              ind := ListaServico.IndexOf('H' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;

                    end;
                  ListaServico.AddObject('H' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('H' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + DecimoAviso;
                  FGTS := FGTS + ptTruncRound
                    (((oAtualFolha.Valor_TaxaFGts(tDemi) / 100) *
                    DecimoAviso), 2);
                  CUSTOTOT := SALARIO;
                end;
            end;

          if contaviso > 0 then
            begin // Aviso Indenizadoo
              tnum := ModeloCod('ENCARGOS SOCIAIS');
              tcodser := ServicoCod('AVISO PREVIO');
              ind := ListaServico.IndexOf('F' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('F' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('F' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + tsalmed;
                  FGTS := FGTS + ptTruncRound
                    (((oAtualFolha.Valor_TaxaFGts(tDemi) / 100) * tsalmed), 2);
                  CUSTOTOT := SALARIO;
                end;
            end;
          // Multa FGTS
          if TotMulta > 0 then
            begin // Aviso Indenizadoo
              tnum := ModeloCod('ENCARGOS SOCIAIS');
              tcodser := ServicoCod('MULTA RESC.');
              ind := ListaServico.IndexOf('G' + tsetorfolha + ttrab + tcentro +
                '   ' + tnum + tcodser);
              if ind = -1 then
                begin
                  oServ := TREgServico.Create;
                  with oServ do
                    begin
                      SETOR := tsetor;
                      CENTRO := tcentro;
                      QUADRA := '';
                      NUMMOD := tnum;
                      CODSER := tcodser;
                      SALARIO := 0;
                      INSS := 0;
                      TERC := 0;
                      SALFAM := 0;
                      CUSTOTOT := 0;
                      QUANT := 0;
                      Demi := tDemi;
                      TipoDemi := ttipoDemi;
                      Admi := tadmi;

                    end;
                  ListaServico.AddObject('G' + tsetorfolha + ttrab + tcentro +
                    '   ' + tnum + tcodser, oServ);
                  ind := ListaServico.IndexOf('G' + tsetorfolha + ttrab +
                    tcentro + '   ' + tnum + tcodser);
                end
              else
                oServ := TREgServico(ListaServico.Objects[ind]);

              with oServ do
                begin
                  SALARIO := SALARIO + TotMulta;
                  CUSTOTOT := SALARIO;
                end;
            end;

          sqlstring := '(TRAB = ''' + FieldbyName('CODCAD').asString + ''')' +
            ' AND   substr(dtos(data), 1, 6) = ''' + formatdatetime('yyyymm',
            inicio) + '''' + 'AND (TIPO = ''D'')';

          str := 'SElect * from CLTFOLHA where ' + sqlstring +
            ' order by trab,data';

          adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, 'ICLOF2',
            adocltfolha);

          with adocltfolha do
            begin
              if active = false then
                active := true;
              first;
              tinss := 0;
              tsal := 0;
              while not(Eof = true) and
                (formatdatetime('yyyymm', FieldbyName('DATA').AsDateTime)
                = formatdatetime('yyyymm', inicio)) and
                (FieldbyName('TRAB').asString = adocltcad.FieldbyName('CODCAD')
                .asString) do
                begin

                  ind := ListaServico.IndexOf('D' + tsetorfolha +
                    FieldbyName('TRAB').asString + FieldbyName('SETOR').asString
                    + FieldbyName('CENTRO').asString + FieldbyName('QUADRA')
                    .asString + FieldbyName('NUM_MOD').asString +
                    FieldbyName('CODSER').asString);
                  if ind = -1 then
                    begin
                      oServ := TREgServico.Create;
                      with oServ do
                        begin
                          SETOR := FieldbyName('SETOR').asString;
                          CENTRO := FieldbyName('CENTRO').asString;
                          QUADRA := FieldbyName('QUADRA').asString;
                          NUMMOD := FieldbyName('NUM_MOD').asString;
                          CODSER := FieldbyName('CODSER').asString;
                          SALARIO := 0;
                          FGTS := 0;
                          FERIAS := 0;
                          DECIMO := 0;
                          EDUC := 0;
                          TERC := 0;
                          CUSTOTOT := 0;
                          QUANT := 0;
                          Demi := tDemi;
                          TipoDemi := ttipoDemi;
                          Admi := tadmi;

                        end;
                      ListaServico.AddObject('D' + tsetorfolha +
                        FieldbyName('TRAB').asString + FieldbyName('SETOR')
                        .asString + FieldbyName('CENTRO').asString +
                        FieldbyName('QUADRA').asString + FieldbyName('NUM_MOD')
                        .asString + FieldbyName('CODSER').asString, oServ);
                      ind := ListaServico.IndexOf
                        ('D' + tsetorfolha + FieldbyName('TRAB').asString +
                        FieldbyName('SETOR').asString + FieldbyName('CENTRO')
                        .asString + FieldbyName('QUADRA').asString +
                        FieldbyName('NUM_MOD').asString + FieldbyName('CODSER')
                        .asString);
                    end
                  else
                    oServ := TREgServico(ListaServico.Objects[ind]);

                  with oServ do
                    begin
                      //
                      EDUC := EDUC + FieldbyName('EDUC').asFloat; //
                      TERC := TERC + FieldbyName('TERC').asFloat; //
                      FGTS := FGTS + FieldbyName('FGTS').asFloat; //
                      SALFAM := SALFAM + FieldbyName('SALFAM').asFloat; //
                      INSS := INSS + FieldbyName('INSS').asFloat; //
                      DECIMO := DECIMO + FieldbyName('DECIMO').asFloat +
                        FieldbyName('FGTS_DEC').asFloat; // + fgts_dec
                      FERIAS := FERIAS + FieldbyName('FERIAS').asFloat +
                        FieldbyName('FGTS_FE').asFloat; // + fgts_fe
                      SALARIO := SALARIO + FieldbyName('SALARIO').asFloat +
                        FieldbyName('GRATIF').asFloat + FieldbyName('VLR_HXA')
                        .asFloat + FieldbyName('VLR_HXN').asFloat +
                        FieldbyName('VLR_HXS').asFloat;

                      QUANT := QUANT + FieldbyName('QUANT').asFloat;

                      CUSTOTOT :=
                        (SALARIO + FGTS + FERIAS + DECIMO + EDUC + TERC);
                    end;

                  ListaServico.Objects[ind] := oServ;
                  next;
                end;
            end;
          next;
        end;
    end;

  // Desdobramento do Relatorio (deve ser comum para as 3 oriens de Mao de Obra

  //
end;

procedure TFrmRelOutros.ImprimeReciboExcel;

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
  BMark: TBookMark;
  tliteral, tdesc: string;
  modelo2por1: Boolean;
  tdepend: integer;
  totbruto: double;
  tdescfaz, tdescnome: string;
  LCID, ind: integer;
  oReg: TRegRelatorio;
  linha, via1, via2, tiponum: integer;
  letra: string;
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
    ShowMessage('Feche o Documento no Word Primeiro');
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

            { WorkBooks.Open(FileName,emptyParam,false,emptyparam,'',
              '',emptyParam,emptyParam,emptyParam,emptyParam,emptyParam,
              emptyparam,true,EmptyParam,EmptyParam,lcid); }
            WorkBooks.Open(FileName, emptyParam, false, emptyParam, '', '',
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, true,EmptyParam,EmptyParam, LCID);

            // Sheets.Add(emptyparam,before,ListaServico.Count - 2,emptyparam,lcid);
            for ind := 1 to ListaServico.Count - 1 do
              // ListaServico.Count - 1 do
              begin
                Before := Sheets[ind];
                with Sheets[1] as _worksheet do
                  copy(emptyParam, Before, LCID);

              end;
            for ind := 0 to ListaServico.Count - 1 do
              // ListaServico.Count - 1 do
              begin
                with Sheets[ind + 1] as _worksheet do
                  begin
                    linha := 0;
                    via1 := 0;
                    via2 := 39;
                    oReg := TRegRelatorio(ListaServico.Objects[ind]);
                    name := system.copy(oReg.NOME, 1, 15);

                    tiponum := 11; // nome
                    letra := 'C';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.NOME;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.NOME;

                    tiponum := 6; // Data
                    letra := 'J';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      formatdatetime('mmmm/yyyy', oReg.data);
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      formatdatetime('mmmm/yyyy', oReg.data);

                    tiponum := 11; // CBO
                    letra := 'H';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.CBO;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.CBO;

                    tiponum := 11; // FUNCAO
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      oReg.CATEGORIA;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      oReg.CATEGORIA;

                    tiponum := 16; // salario
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO;

                    tiponum := 17; // HORA_EXTRA
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXA;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXA;

                    tiponum := 18; // DOMINGOS
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := 0;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := 0;

                    tiponum := 19; // FERIADOS
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXS;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXS;

                    tiponum := 20; // ADICIONAL NOTURNO
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXN;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.VLR_HXN;

                    tiponum := 21; // SALARIO FAMILIA
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALFAM;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALFAM;

                    tiponum := 22; // Desconto taxa INSS Literal
                    letra := 'C';
                    via1 := linha + tiponum;
                    oReg.TXINSS := oAtualFolha.taxainss(oReg.data,
                      oReg.SALARIO + +oReg.VLR_HXA + oReg.VLR_HXN +
                      oReg.VLR_HXS);
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      'Desconto INSS(' +
                      trim(checkfloattostr(oReg.TXINSS)) + ')';
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 :=
                      'Desconto INSS(' +
                      trim(checkfloattostr(oReg.TXINSS)) + ')';

                    tiponum := 22; // Desconto INSS
                    letra := 'J';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.INSS;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.INSS;

                    tiponum := 23; // IRRF
                    letra := 'J';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.IRFONTE;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.IRFONTE;

                    tiponum := 24; // ADIANT
                    letra := 'J';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.ADIANT;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.ADIANT;

                    tiponum := 25; // IMPOSTO SINDICAL
                    letra := 'J';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.ISIND;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.ISIND;

                    tiponum := 37; // SALBASE
                    letra := 'B';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALBASE;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALBASE;

                    tiponum := 37; // SALTETO salcontribuicao inss
                    letra := 'D';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO
                      + oReg.VLR_HXA + oReg.VLR_HXN + oReg.VLR_HXS;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO
                      + oReg.VLR_HXA + oReg.VLR_HXN + oReg.VLR_HXS;

                    tiponum := 37; // SALBRUTO
                    letra := 'E';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO
                      + oReg.VLR_HXA + oReg.VLR_HXN + oReg.VLR_HXS;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.SALARIO
                      + oReg.VLR_HXA + oReg.VLR_HXN + oReg.VLR_HXS;

                    tiponum := 37; // FGTS
                    letra := 'G';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.FGTS;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.FGTS;

                    oReg.BASEIRF :=
                      (oReg.SALARIO + oReg.VLR_HXA + oReg.VLR_HXN +
                      oReg.VLR_HXS) - oReg.INSS;
                    oReg.BASEIRF := oReg.BASEIRF - oAtualFolha.PesqDeduzIR
                      (oReg.COD, oReg.data);
                    if oReg.BASEIRF < 0 then
                      oReg.BASEIRF := 0;
                    tiponum := 37; // BASE_IRRF
                    letra := 'I';
                    via1 := linha + tiponum;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.BASEIRF;
                    via1 := linha + tiponum + via2;
                    Range[letra + trim(inttostr(via1)),
                      letra + trim(inttostr(via1))].FormulaR1C1 := oReg.BASEIRF;

                    // SALARIO + VLR_HXA + VLR_HXN+ VLR_HXS
                    // linha := linha + 78;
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

procedure TFrmRelOutros.sbExcelClick(Sender: TObject);
begin
  //
  if rbRelatorio.itemindex = 3 then
    begin
      if (ListaServico.Count > 0) then
        ImprimeReciboExcel;
    end;
end;

procedure TFrmRelOutros.sbExportaBBClick(Sender: TObject);
var
  tarquivo: string;
  Writer: TStreamWriter;//TFileStream;

  Buffer: system.RawByteString;
  escritos, i: int64;
  // streamleitura: TStringStream;
  ind: integer;
  oReg: TRegRelatorio;
  olinha: string;
  vlr,j: integer;
  oLista : TStrings;
begin

  if rbRelatorio.ItemIndex = 3 then
      SaveDialog1.FileName := 'FolhaBB_' + formatdatetime('yyyy_MM',
           dtData1.DateTime)
  else
           SaveDialog1.FileName := 'AdiantBB_' + formatdatetime('yyyy_MM',
           dtData1.DateTime);

  SaveDialog1.DefaultExt := 'txt';
  SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
    begin
      tarquivo := SaveDialog1.FileName;
    end
    else
     exit;
 if (Trim(tarquivo) = '') then
              exit;
  // := File.CreateText(tarquivo);
 Writer := TStreamWriter.Create(TFileStream.Create(tarquivo, fmCreate), TEncoding.ANSI
  );
  // Do not flush after each writing, it is done automatically.
  Writer.AutoFlush := false;

 oLista := TStringList.Create;
  // Set the custom new-line to be Unix-compatible.
// Writer.NewLine := #$0A;

  for ind := 0 to ListaServico.Count - 1 do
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
      olinha := olinha + PreencheEspaco(SoNumericoBB(oReg.Cpf),14);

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
        vlr := ROUND(((oReg.SALLIQ - oReg.ISIND) * 100))
      else
        vlr := ROUND((oReg.SALLIQ * 100));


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
      olinha := olinha + CHR($D) + CHR($A);//+ CHR($D)

     // oLista.Add(oLinha+ CHR($D) + CHR($A));

      for J := 1 to Length(olinha) do
          Writer.Write(olinha[j]);

       //Writer.WriteLine();
    end;
    Writer.Flush();
    Writer.Close();
    Writer.BaseStream.Free;
    Writer.Free;
   // WriteLista(oLista,tarquivo);

end;



function TFrmRelOutros.ConstruaFolhaVirtual(DataSet: TDataSet): TAdoDataSet;
var
  // adopesq:TAdoDataSet;
  i: Integer;
begin
  FolhaVirtual := TAdoDataSet.Create(self);
  for i := 0 to DataSet.FieldDefs.Count - 1 do
    begin
      FolhaVirtual.FieldDefs.Add(
          DataSet.FieldDefs[i].Name,
          DataSet.FieldDefs[i].DataType,
          DataSet.FieldDefs[i].Size);
    end;
  // acrescentei ID para permitir a exclusao...
  with FolhaVirtual.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

  {if not TipoCalc = true then
    begin
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Vlr';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'fgts';
          DataType := ftBCD;
        end;

    end
  else
    begin }
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Vlr';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Fgts';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Inss';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantVlr';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantFgts';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'AdiantInss';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoVlr';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoFgts';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'SaldoInss';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Terc';
          DataType := ftBCD;
        end;
      with FolhaVirtual.FieldDefs.AddFieldDef do
        begin
          Name := 'Educ';
          DataType := ftBCD;
        end;

   // end;
  with FolhaVirtual.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
  with FolhaVirtual.FieldDefs.AddFieldDef do
    begin
      Name := 'Lancado';
      DataType := ftBoolean;
    end;
  with FolhaVirtual.FieldDefs.AddFieldDef do
    begin
      Name := 'Pago';
      DataType := ftBoolean;
    end;
  with FolhaVirtual.FieldDefs.AddFieldDef do
    begin
      Name := 'Tipo2';
      DataType := ftString;
      Size := 1;
    end;

  FolhaVirtual.CreateDataSet;

end;

end.
