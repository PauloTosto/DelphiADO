unit frescisaonovo;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs,

  Grids, ComCtrls, NumEdit, StdCtrls, Mask, ExtCtrls, Buttons,
  DBctrls, DBGrids, funcoes_obj, DB, ADODB, funcoes_server,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  Printers, ActnList, funcoes_conversao,
  OleServer, ExcelXP, clipbrd, WordXP,
  funcoes_trab_cliente, funcoes_trab_servidor, funcoes_uti, DBXJSON,
  MetodoExposto, funcoes_transf_dbf, DateUtils, nTableAdo, funcoes_Linq,
  funcoes_edite, System.JSON, QuickRpt, QRCtrls, fqrCLT, QRextra,
  funcoes_classAPI;
// dbfuncoes,




// Clipbrd unit

type
  TFrmRescisaoNovo = class(TForm)
    Panel1: TPanel;
    sbExcel: TSpeedButton;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    sbTransfere: TSpeedButton;
    sbmatricial: TSpeedButton;
    dtData1: TDateTimePicker;
    datatar1: TDateTimePicker;
    Datatar2: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    cbTransferencia: TComboBox;
    PnPesquisa: TPanel;

    dsRescisao: TDataSource;
    SpeedButton1: TSpeedButton;
    cbImposto: TCheckBox;
    sbEdicao: TSpeedButton;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    pnString: TPanel;
    dbgRescisao: TDBGrid;
    tsEdicao: TTabSheet;
    PnString2: TPanel;
    DBGEditar: TDBGrid;

    procedure sbConsultaClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure sbmatricialClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbTransfereClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure MonteGrids;
    procedure sbEdicaoClick(Sender: TObject);
    procedure PageControl1Change(Sender: TObject);
  private
    { Private declarations }

    dataUltAtual: TDateTime;
    tipoUltAtual: string;
    WordApplication1: TWordApplication;
    ExcelApplication1: TExcelApplication;
    adocltfolha: TAdoDAtaSet;
    adocltadian: TAdoDAtaSet;
    adocltcad: TAdoDAtaSet;
    AdoRescisao, AdoLiterais: TAdoDAtaSet;

    oRescisao, oRescisaoEdicao: TadoFiltroEspecial;

    // Edite: TarmeEdicao;

    procedure ImprimeRescisao;
    procedure CrieCampos_AdoRescisao;
    procedure CrieCampos_AdoLiterais;
    function sbAdoTransfereDemi: Boolean;
    procedure MonteEdits;


    // procedure AdoMonteDemitidoTransf;

    // Procedure CrieCampos_AdoAux;
    // Function GraveRegistrosAdoAux(Assinatura: string;
    // oServ: TREgServico): Boolean;
  public
    { Public declarations }
    inicio, fim: TDateTime;
    oPesquisa: TPesquisa;
    Recalcula: Boolean;
    // ListaServico: TStrings;
    // ListaTRansf: TStrings;
    ListaRescisao: TStrings;
    oRegTotais: TRegRelatorio;
    oAtualFolha: TAtualizaFolha_Cliente;
    eCheque: Boolean;

    procedure TransfDemitidos;
    function Trig_INC_PgRC(DataSet: TDataSet): Boolean;
    function Pre_Inc_Det1(DataSet: TDataSet): Boolean;
    function Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
    procedure tblMovFinBeforePost(DataSet: TDataSet);
    procedure tblCtaCentroBeforePost(DataSet: TDataSet);

    procedure adoRescisaoBeforePost(DataSet: TDataSet);

  end;

  TObjRescisao = class(TObject)
    NOME, COD, SETOR, CENTRO: string;

    SALBASE: double;
    SALMED: double;

    SALMED_DEC: double;
    SALMED_FER: double;
    SALMED_PRO: double;

    SALARIO: double;
    GRATIF: double;
    DIAS: double;
    ADIANT: double;
    SALFAM: double;
    HORAS: double;
    VLRHORAS: double;
    DOMINGOS: double;
    VLRDOMINGOS: double;

    SDOSALRESC: double;
    FGTS_SDO: double;
    INSS_SDO: double;
    TERC_SDO: double;
    SALFAM_SDO: double;

    FGTS: double; // entra

    AFAST: string;

    MULTAFGTS: double;

    FGTSMESANT: double;
    FERIAS: double;
    FERIASPROP: double;
    FERIASTERC: double;
    MMFERIASPROP: integer;
    MMFEAVIZ: integer;
    MMDECAVIZ: integer;

    AVNDZFERIA: double;
    AVNDZFERIATERC: double;

    DECIMO: double;
    NPERDEC: double;
    ADIANTDEC: double;
    AVISODEC: double;
    INSS_DEC: double;

    INSS_DEC_INDEZ: double;
    AVISODEC_LIQ: double;


    IRFONTE: double;

    NFILHOS: integer;
    DIASDEMI: integer;

    INSS: double;

    AVISOINDZ: double;
    SALCONTRIB: double;
    ISIND: double;

    ANOSINDZ: integer;
    VL_INDEN: double;
    SALMESANT: double;

    AVISO_MESES: integer;

    DEMI_AVISO: TDateTime;


    Demi, Admi, Aviso, OPCAO, NASC, AQUIS_INI, AQUIS_FIM: TDateTime;
    TipoDemi, PIS, CTPS, SERIE, CPF, MAE, CBO, CATEGORIA: string;
    Constructor create;

  end;



var
  FrmRescisaoNovo: TFrmRescisaoNovo;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TFrmRescisaoNovo.CrieCampos_AdoRescisao;
begin

  AdoRescisao.Recordset := nil;
  AdoRescisao.FieldDefs.Clear;
  AdoRescisao.Fields.Clear;

  if dmadofinan.UD_APIMODO then
  begin
     AdoRescisao := DevolveQuery('SELECT * FROM RESCISAO WHERE ID = NULL',
      dmadofinan.PATH_TRABALHO, '', AdoRescisao);
    exit;

  end;

  if FileExists(dmadofinan.UD_MAPCLIENTE + '\DADOS\' + 'RESCISAO.DBF') then
  begin
    AdoRescisao := DevolveQuery('SELECT * FROM RESCISAO WHERE ID = NULL',
      dmadofinan.PATH_TRABALHO, '', AdoRescisao);
    exit;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'OUTRO_ID';
    DataType := ftInteger;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TRAB';
    DataType := ftString;
    Size := 4;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'NOME';
    DataType := ftString;
    Size := 40;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPODEMI';
    DataType := ftString;
    Size := 2;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TPDEMI_STR';
    DataType := ftString;
    Size := 35;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMED';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMED_DEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMED_FER';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMED_PRO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SDOSALRESC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALARIO';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ADIANT_SDO';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS_SDO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALFAM_SDO';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'INSS_SDO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TERC_SDO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'DECIMO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TOTDECIMO';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'INSS_DEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'TERC_DEC';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS_DEC';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ADIANT_DEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'INSS06';
    // ((INSS_SDO - SALFAM_SDO + TERC_SDO) + INSS_DEC
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS07'; // FGTS07 := FGTS_SDO + FGTS_DEC
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS11'; // FGTS11 :=  FGTS_AVNDZ +FGTS_AVDEC
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FERIAS';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FERIASPROP';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FERIASTERC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVISOINDZ';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS_AVNDZ';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVISODEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTS_AVDEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'MULTAFGTS';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'FGTSMESANT';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVNDZFERIA';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVNDZFETER';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVISO';
    DataType := ftDate;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ANOSINDZ';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ADMI';
    DataType := ftDate;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'DEMI';
    DataType := ftDate;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AQUIS_INI';
    DataType := ftDate;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AQUIS_FIM';
    DataType := ftDate;
  end;

  // acrescentei
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'GRATIF';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'DIAS';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ADIANT';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALFAM';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'VLRHORAS';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'DOMINGOS';
    DataType := ftBCD;
  end;

  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'VLRDOMINGO';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'MMFERIASPR';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'NPERDEC';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVISO_MESE';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'VL_INDEN';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'ISIND';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'NFILHOS';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'DIASDEMI';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'IRFONTE';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'SALMESANT';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'MMFEAVIZ';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'MMDECAVIZ';
    DataType := ftInteger;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'CENTRO';
    DataType := ftString;
    Size := 4;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'INSS_DEC_INDEZ';
    DataType := ftBCD;
  end;
  with AdoRescisao.FieldDefs.AddFieldDef do
  begin
    Name := 'AVISODEC_LIQ';
    DataType := ftBCD;
  end;


  AdoRescisao.CreateDataSet;
  CrieTabelaSQL('RESCISAO.DBF', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS', AdoRescisao);

end;

procedure TFrmRescisaoNovo.dtData1Change(Sender: TObject);
begin
  datatar1.Date := PrimeiroDiaMes((Sender as TDateTimePicker).DateTime);
  Datatar2.Date := UltimodiaMes((Sender as TDateTimePicker).DateTime);

end;

procedure TFrmRescisaoNovo.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := caFree;
end;

procedure TFrmRescisaoNovo.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;

begin
  Recalcula := false;
  AdoRescisao := TAdoDAtaSet.create(SELF);

  CrieCampos_AdoRescisao;

  oRescisao := TadoFiltroEspecial.create(SELF);
  oRescisaoEdicao := TadoFiltroEspecial.create(SELF);

  with oRescisao do
  begin
    oTable := AdoRescisao;
    dsRescisao.DataSet := oTable;

  end;

  with oRescisaoEdicao do
  begin
    oTable := AdoRescisao;
    dsRescisao.DataSet := oTable;
  end;

  dbgRescisao.Visible := false;
  oRescisao.DbGrid := dbgRescisao;

  oRescisaoEdicao.DbGrid := DBGEditar;

  MonteGrids;

  AdoLiterais := TAdoDAtaSet.create(SELF);

  adocltfolha := TAdoDAtaSet.create(SELF);
  adocltadian := TAdoDAtaSet.create(SELF);
  adocltcad := TAdoDAtaSet.create(SELF);
  dataUltAtual := 0;
  tipoUltAtual := '-1';

  oRegTotais := TRegRelatorio.create;

  // ListaServico := TStringList.create;
  // ListaTRansf := TStringList.create;
  ListaRescisao := TStringList.create;

  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  // dtCheque.Date := dtData1.Date;

  DecodeDate(Date, Ano, Mes, Dia);

  datatar1.Date := EncodeDate(Ano, Mes, 01);
  Datatar2.Date := dtData1.Date;

  oPesquisa := TPesquisa.create(SELF);
  oPesquisa.Parent := PnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;
  sbExcel.Visible := false;

  oAtualFolha := TAtualizaFolha_Cliente.create(SELF);
  oAtualFolha.diretoriobase := dmadofinan.PATH_BASICO;
  // dmadofinan.UD_SERVER+dmadofinan.PATH_BASICO;
  oAtualFolha.Gera_Arquivo();
  oAtualFolha.Enche_TabCodigo;

  CrieCampos_AdoLiterais;
  WordApplication1 := TWordApplication.create(SELF);
end;

procedure TFrmRescisaoNovo.FormDestroy(Sender: TObject);
begin
  try
    oRegTotais.Free;
    // Edite.Destroy;
    // ListaServico.Destroy;
    // ListaTRansf.Destroy;
    ListaRescisao.Destroy;
    oPesquisa.Destroy;
    oAtualFolha.Destroy;
    oRescisao.Destroy;
    WordApplication1.Destroy;
  except

  end;
  // AdoAux.Destroy;
end;

procedure TFrmRescisaoNovo.sbConsultaClick(Sender: TObject);
var
  vCursor: TCursor;
  Ano, Mes, Dia: word;
  datastring, str: string;
  adosoma: TAdoDAtaSet;
  oLinq: TLinq;
  i: integer;
begin
  eCheque := false;
  // ListaServico.Clear;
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

  str := 'SELECT   *  FROM  RESCISAO ' + ' WHERE  (SUBSTR(dtos(demi),1,6)  = '''
    + formatdatetime('yyyymm', fim) + ''' ) ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
  begin
    if pos('CODCAD', datastring) <> 0 then
      datastring := Troque('CODCAD', 'TRAB', datastring);

    str := str + ' AND ' + datastring;

  end;

  oRescisao.oTable.DisableControls;
  oRescisao.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oRescisao.oTable);
  if oRescisao.oTable.RecordCount > 1 then
  begin
    adosoma := TAdoDAtaSet.create(SELF);
    oLinq := TLinq.create;
    oLinq.Destino := adosoma;
    oLinq.origem := oRescisao.oTable;
    oLinq.Agregados.Add('SUM(SDOSALRESC)');
    oLinq.Agregados.Add('SUM(DECIMO)');
    oLinq.Agregados.Add('SUM(FERIAS)');
    oLinq.Agregados.Add('SUM(FERIASPROP)');
    oLinq.Agregados.Add('SUM(FERIASTERC)');
    oLinq.Agregados.Add('SUM(INSS06)');
    oLinq.Agregados.Add('SUM(FGTS07)');
    oLinq.Agregados.Add('SUM(AVISOINDZ)');
    oLinq.Agregados.Add('SUM(MULTAFGTS)');
    oLinq.Agregados.Add('SUM(FGTS11)');
    oLinq.Agregados.Add('SUM(FGTSMESANT)');
    oLinq.Agregados.Add('SUM(AVNDZFERIA)');
    oLinq.Groupby();

    oRescisao.oTable.Append;
    // oRescisao.oTable.FieldByName('TRAB').AsString := '';
    oRescisao.oTable.FieldByName('NOME').AsString := 'TOTAIS';
    for i := 0 to adosoma.FieldDefs.Count - 1 do
    begin
      oRescisao.oTable.FieldByName(adosoma.FieldDefs[i].Name).Value :=
        adosoma.FieldByName(adosoma.FieldDefs[i].Name).Value;
    end;
    oRescisao.oTable.Post;
    adosoma.Destroy;
  end;

  dsRescisao.DataSet := oRescisao.oTable;

  dbgRescisao.DataSource := dsRescisao;
  oRescisao.DbGrid := dbgRescisao;

  oRescisao.ConfigureDBGrid;

  DBGEditar.DataSource := dsRescisao;
  oRescisaoEdicao.DbGrid := DBGEditar;

  oRescisaoEdicao.ConfigureDBGrid;

  // Edite := TarmeEdicao.create(SELF, oRescisaoEdicao.DbGrid);

  // MonteEdits;

  // oRescisao.DbGrid.Refresh;
  oRescisao.DbGrid.Visible := true;

  { with Edite do
    begin
    EPanel.Parent := PageControl1.Parent;
    Top := PageControl1.Top + -80;
    Left := PageControl1.Left + 80;
    // + ((PnGrid.width - Epanel.width) div 2) - 1;
    end;
  }
  oRescisao.oTable.First;
  oRescisao.oTable.EnableControls;

  Screen.cursor := vCursor;
  sbTransfere.enabled := true;
  // AdoMonteDemitidoTransf;

  // sgRelatorio.SetFocus;

end;

procedure TFrmRescisaoNovo.sbEdicaoClick(Sender: TObject);
begin

  { if (Edite <> nil) and (dsRescisao <> nil) then // pecando por excesso
    begin
    Edite.Edite;
    dsRescisao.Edit;
    end;
  }
end;

procedure TFrmRescisaoNovo.sbLimpaFiltroClick(Sender: TObject);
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
          TWinControl(oEdite[i, j]).Parent := SELF;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TFrmRescisaoNovo.sbmatricialClick(Sender: TObject);
var
  bmark: TBytes;
begin

  bmark := AdoRescisao.GetBookMark();
  AdoRescisao.Filter := 'NOME <> ''TOTAIS''';
  AdoRescisao.Filtered := true;
  ImprimeRescisao;
  AdoRescisao.Filtered := false;
  AdoRescisao.GotoBookmark(bmark);

end;

procedure TFrmRescisaoNovo.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TFrmRescisaoNovo.TransfDemitidos;
var
  i, j, ind, indnum, indser, z, depende: integer;
  tret: Boolean;
  // oServ: TREgServico;
  // ttipoDemi: string;
  inicio, tfim: TDateTime;
  Ano, Mes, Dia, ano2, mes2, dia2: word;
  nper: integer;
  // tcentro, tsetor, tnum, tcodser, tcod, tsetorfolha, ttrab: string;
  tinss, tsal, totdecimo, tadiant: double;
  oFerias: TFerias;
  TotMulta, DecimoAviso: double;
  txMultaFgts : double;
  tnovadata, tmesanterior, tinicioaquis: TDateTime;
  contferias: integer;
  contaviso: integer;
  objResc: TObjRescisao;
  MeioMes: integer;
  adoCltAdiant, adoFGTSMESANT: TAdoDAtaSet;
  str: string;
  datastring: string;
  ofolhaatualserver: TAtualizaFolha;
  ClassTeste: TServerMethods1Client;
  resultado: TJSONArray;
  vCursor: TCursor;
  totadiant, difadiant: double;
  totsalfam, dif, totsalario: double;
  i_inicio, i_fim, i_maior, diastrab: integer;
  faltas: integer;
  fatorDiasFerias, tbaseferias, salresc: double;
  ListaSelecao: TStringList;
  strfolha: string;
  inicio_calcsalmed, datarascunho: TDateTime;
  inicio_calcAquis_AVISO: TDateTime;
  quinze: integer;
  // adosoma: TAdoDAtaSet;
  // oLinq: TLinq;
  adopesqFerias: TAdoDAtaSet;
   inicioFGTS50, fimFGTS50  :TdateTime;
begin

  vCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

   inicioFGTS50 := EncodeDate(2001,06,01);
   fimFGTS50 :=  EncodeDate(2019,12,31);

  // ListaServico.Clear;
  // ListaRescisao.Clear;



  // oAtualFolha.Gera_Arquivo();

  AdoRescisao.BeforePost := nil;

  DecodeDate(dtData1.Date, Ano, Mes, Dia);
  inicio := EncodeDate(Ano, Mes, 01);

  tmesanterior := PrimeiroDiaMes(inicio) - 1;
  adopesqFerias := oAtualFolha.PesquiseFerias(tmesanterior);

  fim := UltimodiaMes(dtData1.Date);

  adocltcad := TAdoDAtaSet.create(SELF);

  str := 'SELECT   *  FROM  CLTCAD ' +
    ' WHERE  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI < CTOD(''' + formatdatetime('mm/dd/yyyy', fim) + ''') ) ';

  str := str +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + '''))';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    str := str + ' AND ' + datastring;

  adocltcad := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltcad);

  adocltcad.First;

  strfolha := 'AND (alltrim(dtos(CLTCAD.admi)) <> '''') AND  ' +
    ' ( CLTCAD.ADMI < CTOD(''' + formatdatetime('mm/dd/yyyy', fim) + ''') ) ' +
    ' AND ( (substr(dtos(CLTCAD.demi), 1, 6) = '''') or (substr(dtos(CLTCAD.demi), 1, 6) = '''
    + formatdatetime('yyyymm', fim) + '''))';

  str := 'SELECT  CLTFOLHA.DATA,CLTFOLHA.TRAB,SUM(CLTFOLHA.salario) AS salario, SUM(CLTFOLHA.gratif) AS gratif, '
    + ' SUM(CLTFOLHA.QUANT) AS QUANT,SUM(CLTFOLHA.inss) AS inss, SUM(CLTFOLHA.salfam) AS salfam, SUM(CLTFOLHA.irfonte) AS irfonte, SUM(CLTFOLHA.educ) AS educ, SUM(CLTFOLHA.terc) AS terc, SUM(CLTFOLHA.fgts) AS fgts, '
    + '  SUM(CLTFOLHA.decimo+CLTFOLHA.fgts_dec) AS decimo, SUM(CLTFOLHA.ferias+CLTFOLHA.fgts_fe) AS ferias, SUM(CLTFOLHA.vlr_hxa) AS vlr_hxa, SUM(CLTFOLHA.hx) AS hx, SUM(CLTFOLHA.vlr_hxn) '
    + ' AS vlr_hxn, SUM(CLTFOLHA.hxa) AS hxa, SUM(CLTFOLHA.hxn) AS hxn, SUM(CLTFOLHA.hxs) AS hxs, SUM(CLTFOLHA.vlr_hxs) AS vlr_hxs '
    + ' FROM  NOVACLTFOLHA as CLTFOLHA,CLTCAD ' + ' WHERE    ( CLTFOLHA.trab = CLTCAD.CODCAD) '
    + strfolha + ' AND ( (substr(dtos(CLTFOLHA.data), 1, 6) = ''' +
    formatdatetime('yyyymm', inicio) + ''') ' +
    ' OR  (substr(dtos(CLTFOLHA.data), 1, 6) = ''' + formatdatetime('yyyymm',
    tmesanterior) + ''') )' + ' AND  (TIPO = ''D'') ';
  str := str + ' GROUP BY CLTFOLHA.TRAB,CLTFOLHA.DATA';

  adocltfolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltfolha);

  adocltadian := TAdoDAtaSet.create(SELF);

  str := 'SELECT  TRAB, SUM(CLTADIAN.ADIANT) ADIANT ' +
    ' FROM  CLTADIAN,CLTCAD ' + ' WHERE    ( CLTADIAN.trab = CLTCAD.CODCAD)  ' +
    ' AND  (substr(dtos(data), 1, 6) = ''' + formatdatetime('yyyymm', inicio) +
    ''') ' + strfolha + ' GROUP BY TRAB ';

  adocltadian := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adocltadian);

  with adocltcad do
  begin
    while not Eof do
    begin

      if (FieldByName('DEMI').asFloat = 0) then
      begin
        next;
        continue;
      end;
      if (formatdatetime('yyyymm', FieldByName('DEMI').AsDateTime) <>
        formatdatetime('yyyymm', oAtualFolha.inicio)) then
      begin
        next;
        continue;
      end;
      if (not FieldByName('ADMI').isnull) and
        (FieldByName('ADMI').AsDateTime >= oAtualFolha.fim) then
      begin
        next;
        continue;
      end;
      // tsetorfolha,tcentro,ttrab,tdemi,tadmi,tsetor
     // if FieldByName('CODCAD').AsString = '8172' then
       // objResc := nil;

      objResc := TObjRescisao.create;
      with objResc do
      begin

        SETOR := copy(FieldByName('GLECAD').AsString, 1, 2);
        CENTRO := FieldByName('GLECAD').AsString;
        COD := FieldByName('CODCAD').AsString;
        Demi := FieldByName('DEMI').AsDateTime;
        Admi := FieldByName('ADMI').AsDateTime;
        TipoDemi := FieldByName('TIPODEMI').AsString;
      end;

      with objResc do
      begin
        NOME := FieldByName('NOMECAD').AsString;
        PIS := FieldByName('inscpis').AsString;
        CTPS := FieldByName('carttrab').AsString;
        SERIE := FieldByName('serie').AsString;
        CPF := FieldByName('cpf').AsString;
        MAE := FieldByName('MAE').AsString;
        CBO := FieldByName('CBO').AsString;
        CATEGORIA := FieldByName('CATEGORIA').AsString;
        NASC := FieldByName('NASC').AsDateTime;
        OPCAO := FieldByName('OPCAO').AsDateTime;
        // ANOSINDZ := oAtualFolha.VerifiqueAnosIndez(Admi, OPCAO);
        ANOSINDZ := 0;
        NFILHOS := oAtualFolha.Pesquise_Dep(COD, Demi);
      end;

      salresc := FieldByName('SALRESC').asFloat;

      DecodeDate(objResc.Demi, ano2, mes2, dia2);

      objResc.DIASDEMI := dia2;

      objResc.SALBASE :=
        ptRound(oAtualFolha.CalcSalBase(FieldByName('CODCAD').AsString,
        FieldByName('SALBASE').asFloat, FieldByName('ADMI').AsDateTime,
        FieldByName('DEMI').AsDateTime), 2);

      inicio_calcsalmed :=
        UltimodiaMes(UmAnoaMenos(FieldByName('DEMI').AsDateTime)) + 1;

      if objResc.Admi > inicio_calcsalmed then
        inicio_calcsalmed := objResc.Admi;

      if (salresc = 0) then
        objResc.SALMED := oAtualFolha.CalcSalMedio(FieldByName('CODCAD')
          .AsString, inicio_calcsalmed, FieldByName('DEMI').AsDateTime,
          objResc.SALBASE) + objResc.SALBASE
      else
        objResc.SALMED := salresc;

      DecodeDate(objResc.Demi, Ano, Mes, Dia);

      inicio_calcsalmed := EncodeDate(Ano, 01, 01);
      if objResc.Admi > inicio_calcsalmed then
        inicio_calcsalmed := objResc.Admi;

      if (salresc = 0) then
        objResc.SALMED_DEC := oAtualFolha.CalcSalMedio
          (FieldByName('CODCAD').AsString, inicio_calcsalmed,
          FieldByName('DEMI').AsDateTime, objResc.SALBASE) + objResc.SALBASE
      else
        objResc.SALMED_DEC := salresc;

      // end;

      if objResc.ANOSINDZ > 0 then
        objResc.VL_INDEN := ptRound(objResc.SALMED * objResc.ANOSINDZ, 2)
      else
        objResc.VL_INDEN := 0;

      // \\\\\pega o FGTS DO MES ANTERIOR PARA OS CASOS DE DEMITIDOS ATE O DIA 7 e os tipos específicos de demissão
      objResc.FGTSMESANT := 0;
      //


      // salario mes anterior...

      // Pega o adiantamento de salario para os demitidos após quinzena
      // DecodeDate(tDemi, Ano, Mes, Dia);

      DecodeDate(objResc.Demi, Ano, Mes, Dia);
      if objResc.Demi > DtaPagQuinzena(EncodeDate(Ano, Mes, 15)) then
      begin
        adocltadian.Filter := 'TRAB = ''' + objResc.COD + '''';
        adocltadian.Filtered := true;
        with adocltadian do
        begin
          while not(Eof = true) do
          begin
            objResc.ADIANT := objResc.ADIANT + FieldByName('ADIANT').asFloat;
            next;
          end;
        end;
        adocltadian.Filtered := false;

      end;

      adocltfolha.Filter := 'TRAB = ''' + FieldByName('CODCAD').AsString + '''';
      adocltfolha.Filtered := true;
      with adocltfolha do
      begin
        tinss := 0;
        tsal := 0;

        while not(Eof = true) do
        begin

          if (formatdatetime('yyyymm', inicio) = formatdatetime('yyyymm',
            FieldByName('DATA').AsDateTime)) then
          begin
            with objResc do
            begin
              DIAS := DIAS + FieldByName('HX').asFloat;
              HORAS := HORAS + FieldByName('HXA').asFloat +
                FieldByName('HXN').asFloat;
              VLRHORAS := VLRHORAS + FieldByName('VLR_HXA').asFloat +
                FieldByName('VLR_HXN').asFloat;;
              DOMINGOS := DOMINGOS + FieldByName('HXS').asFloat;
              VLRDOMINGOS := VLRDOMINGOS + FieldByName('VLR_HXS').asFloat;
              GRATIF := GRATIF + FieldByName('GRATIF').asFloat;

              SALFAM := SALFAM + FieldByName('SALFAM').asFloat;
              // ????
              INSS := INSS + FieldByName('INSS').asFloat; //
              SALARIO := SALARIO + FieldByName('SALARIO').asFloat;
              IRFONTE := IRFONTE + FieldByName('IRFONTE').asFloat;
              SDOSALRESC := SDOSALRESC + FieldByName('SALARIO').asFloat +
                FieldByName('GRATIF').asFloat + FieldByName('VLR_HXA').asFloat +
                FieldByName('VLR_HXN').asFloat + FieldByName('VLR_HXS').asFloat;

              TERC_SDO := TERC_SDO + FieldByName('TERC').asFloat; //
              FGTS_SDO := FGTS_SDO + FieldByName('FGTS').asFloat; //
              SALFAM_SDO := SALFAM_SDO + FieldByName('SALFAM').asFloat; //
              INSS_SDO := INSS_SDO + FieldByName('INSS').asFloat;
            end;
          end
          else
          begin
            with objResc do
            begin

              SALMESANT := SALMESANT + FieldByName('VLR_HXA').asFloat +
                FieldByName('VLR_HXN').asFloat + FieldByName('VLR_HXS').asFloat
                + FieldByName('SALARIO').asFloat;

              if (((objResc.TipoDemi = 'I1') or (objResc.TipoDemi = 'I3')) AND
                (Dia <= 7)) then
              begin
                objResc.FGTSMESANT := FieldByName('FGTS').asFloat;

              end;

            end;
          end;

          next;
        end;
        Filtered := false;
      end;

      // Verifica ferias do mes anterior se foi gozada no mes anterior para somar ao salario do mes anterior..
      adopesqFerias.Filter := 'COD = ''' + FieldByName('CODCAD')
        .AsString + '''';
      adopesqFerias.Filtered := true;
      if adopesqFerias.RecordCount > 0 then
      begin
        objResc.SALMESANT := objResc.SALMESANT + adopesqFerias.FieldByName
          ('VLRFERIAS').asFloat;
      end;


      // DecodeDate(UltimodiaMes(objResc.Demi), ano2, mes2, dia2);

      // if objresc.COD = '8490' then
      // TotMulta := 0;

      tnovadata := oAtualFolha.NovaDataAquis(FieldByName('CODCAD').AsString,
        FieldByName('ADMI').AsDateTime, dtData1.Date);

      TotMulta := 0;
      DecimoAviso := 0;
      if FieldByName('AVISO').AsString = 'X' then
      begin

        objResc.DEMI_AVISO := oAtualFolha.NovaDataDemiAviso(objResc.Admi,
          objResc.Demi);
        DecodeDate(objResc.DEMI_AVISO, ano2, mes2, dia2);

        contaviso := trunc((DaysBetween(objResc.DEMI_AVISO, objResc.Demi)
          + 1) / 30);
        quinze := trunc
          ((FRAC((DaysBetween(objResc.DEMI_AVISO, objResc.Demi) + 1) /
          30) * 30));
        if (quinze >= 15) then
          INC(contaviso, 1)
        else if (quinze >= 14) and (mes2 = 2) then
          INC(contaviso, 1);

        objResc.AVISO_MESES := contaviso;
        quinze := DaysBetween(objResc.DEMI_AVISO, objResc.Demi);
        objResc.AVISOINDZ := ptRound((objResc.SALMED / 30) * quinze, 2);
        // data do aviso
        objResc.Aviso := objResc.Demi -
          (oAtualFolha.DiasdeAviso(objResc.Admi, objResc.Demi) - 1);
      end
      else
      begin
        objResc.DEMI_AVISO := objResc.Demi;
        contaviso := 0;
        objResc.AVISOINDZ := 0;
        objResc.AVISO_MESES := 0;
        objResc.Aviso := objResc.Demi - 29;
      end;
      txMultaFgts := 40.0;

      if (fim <= fimFgts50) and (fim >= inicioFGTS50 ) then
      begin
          txMultaFgts := 50.0;
      end;

      if (not FieldByName('VLRFGTS').isnull) then
        TotMulta := ptTruncRound(FieldByName('VLRFGTS').asFloat * (txMultaFgts/100) , 2);

      if (objResc.TipoDemi <> 'I1') then
        TotMulta := 0; // antigo 'A'

      contferias := 0;
      // TotFerias := 0;
      objResc.FERIAS := 0;
      // tnovadata é a dataultima (fim) da aquisição
      while (tnovadata < objResc.Demi) do
      begin
        objResc.AQUIS_INI := UmAnoaMenos(tnovadata) + 1;
        objResc.AQUIS_FIM := tnovadata;

        if (salresc = 0) then
          objResc.SALMED_FER := oAtualFolha.CalcSalMedio
            (FieldByName('CODCAD').AsString, objResc.AQUIS_INI,
            PrimeiroDiaMes(objResc.AQUIS_FIM) - 1, objResc.SALBASE) +
            objResc.SALBASE
        else
          objResc.SALMED_FER := salresc;

        faltas := oAtualFolha.FaltasInJustificadas(UmAnoaMenos(tnovadata) + 1,
          tnovadata, FieldByName('CODCAD').AsString);
        fatorDiasFerias := DireitoFerias_Faltas(faltas);
        tbaseferias := ptRound(objResc.SALMED_FER * (fatorDiasFerias / 30), 2);
        objResc.FERIAS := objResc.FERIAS + tbaseferias;

        // tnovadata := UmAnoaMais(tnovadata + 1)-1 ;
        // acrescentei
        tnovadata := oAtualFolha.NovaDataAquis(FieldByName('CODCAD').AsString,
          tnovadata + 1, dtData1.Date);

        // tnovadata := UmAnoaMais(tnovadata + 1)-1 ;
      end;

      MeioMes := 15;
      nper := 0;
      //
      //
      tinicioaquis := UmAnoaMenos(tnovadata) + 1;
      if (tnovadata >= objResc.Demi) and (tinicioaquis < objResc.Demi)
      // or (contaviso > 0)
      then
      begin

        // tinicioaquis := UmAnoaMenos(tnovadata) + 1;
        //
        DecodeDate(objResc.Demi, Ano, Mes, Dia);


        // verifica se houve afastamento OBSSEFIP (INSS) e
        // como afeta este periodo

        if Mes = 2 then
          MeioMes := 14;
        // inicio da aquis
        DecodeDate(tinicioaquis, ano2, mes2, dia2);

        nper := ((Ano - ano2) * 12); // numero meses entre anos

        nper := nper + (Mes - mes2);
        // mes da demição - mes do inicio do periodo aquis
        if contaviso > 0 then
        begin
          // ano demissao, mes demissoa, dia do inicio da aquis
          // para os casos em que não soma nem diminui periodos
          // em relação aos dias das duas datas
          inicio_calcAquis_AVISO := EncodeDate(Ano, Mes, dia2); // + 1;
        end;
        if (Dia < dia2) then
        // se o dia da demisão é menor que o dia do inicio do periodo,ouseja, não completou um mes...
        begin
          datarascunho := CheckDataValida(Ano, Mes - 1, dia2);

          if (DaysBetween(objResc.Demi, datarascunho) < MeioMes) then
          begin
            nper := nper - 1;
            if contaviso > 0 then
            begin
              // considera a data do mes anterior no dia da aquisicao

              inicio_calcAquis_AVISO := datarascunho;
            end;
          end;
        end
        else if (((Dia - dia2) + 1) >= MeioMes) then
        begin
          if trunc(objResc.DIAS / 8) >= MeioMes then
          begin
            nper := nper + 1;
            if contaviso > 0 then
            begin
              // irá considerar a data até aonde o beneficio foi extendido
              // ou seja até o dia da data de aquisiçcao do mes seguinte
              // porque trabalho +15 dias dentro do mes
              Mes := Mes + 1;
              datarascunho := CheckDataValida(Ano, Mes, dia2);
              inicio_calcAquis_AVISO := datarascunho;
            end;
          end;
        end;
        objResc.MMFERIASPROP := nper;

        if (salresc = 0) then
          objResc.SALMED_PRO := oAtualFolha.CalcSalMedio
            (FieldByName('CODCAD').AsString, tinicioaquis,
            FieldByName('DEMI').AsDateTime, objResc.SALBASE) + objResc.SALBASE
        else
          objResc.SALMED_PRO := salresc;

        objResc.FERIASPROP := ptRound((objResc.SALMED_PRO * nper) / 12, 2);

        faltas := oAtualFolha.FaltasInJustificadas(tinicioaquis,
          FieldByName('DEMI').AsDateTime, FieldByName('CODCAD').AsString);

        fatorDiasFerias := DireitoFerias_Faltas(faltas);

        tbaseferias := ptRound(objResc.FERIASPROP * (fatorDiasFerias / 30), 2);
        objResc.FERIASPROP := tbaseferias;
      end;

      if (contaviso > 0) then // and (objResc.FERIASPROP > 0) then
      begin
        tinicioaquis := inicio_calcAquis_AVISO;
        //
        DecodeDate(objResc.DEMI_AVISO, Ano, Mes, Dia);
        if Mes = 2 then
          MeioMes := 14;
        DecodeDate(tinicioaquis, ano2, mes2, dia2);

        nper := ((Ano - ano2) * 12); // numero meses entre anos

        nper := nper + (Mes - mes2);
        if (Dia < dia2) then

        // se o dia da demisão é menor que o dia do inicio do periodo,ouseja, não completou um mes...
        begin
          // data do ultimo mes adquirido
          datarascunho := CheckDataValida(Ano, Mes - 1, dia2);
          if (DaysBetween(objResc.DEMI_AVISO, datarascunho) < MeioMes) then
            nper := nper - 1;

        end
        else if (((Dia - dia2) + 1) >= MeioMes) then
        begin
          if trunc(objResc.DIAS / 8) >= MeioMes then
          begin
            nper := nper + 1;
          end;
        end;
        contaviso := nper;
        objResc.MMFEAVIZ := nper;
        objResc.AVNDZFERIA := ptRound((objResc.SALMED * nper) / 12, 2);
        objResc.AVNDZFERIATERC := ptRound(objResc.AVNDZFERIA / 3, 2);
        objResc.AVNDZFERIA := objResc.AVNDZFERIA + objResc.AVNDZFERIATERC;
      end;

      objResc.FERIASTERC :=
        ptRound((objResc.FERIAS + objResc.FERIASPROP) / 3, 2);

      if (objResc.TipoDemi = 'H ') then
      begin
        objResc.FERIAS := 0;
        objResc.FERIASPROP := 0;
        objResc.FERIASTERC := 0;

        nper := 0;
      end;

      // nper;

      // Calculo de Decimo Terceiro
      totdecimo := 0;
      tadiant := 0;
      DecodeDate(objResc.Demi, Ano, Mes, Dia);

      nper := oAtualFolha.NPeridoDecimo(FieldByName('ADMI').AsDateTime,
        objResc.Demi, FieldByName('CODCAD').AsString);

      if nper > 0 then
      begin
        DecodeDate(objResc.Demi, Ano, Mes, Dia);
        if (Mes = 12) and (Dia > 20) then
          nper := 0
        else
        begin
          tadiant := oAtualFolha.VlrAdiantDecimo(EncodeDate(Ano, 01, 01),
            objResc.Demi, FieldByName('CODCAD').AsString);
          totdecimo := ptRound(((nper * objResc.SALMED_DEC) / 12), 2);
        end;
        objResc.NPERDEC := nper;
        if contaviso > 0 then
        begin
          nper := 0;
          DecodeDate(objResc.Demi, Ano, Mes, Dia);
          if Mes = 2 then
            MeioMes := 14
          else
            MeioMes := 15;
          if (Dia < MeioMes) then
            nper := oAtualFolha.NPeridoDecimoAviso(EncodeDate(Ano, Mes, 1),
              objResc.DEMI_AVISO, FieldByName('CODCAD').AsString)
          else
            nper := oAtualFolha.NPeridoDecimoAviso(objResc.Demi,
              objResc.DEMI_AVISO, FieldByName('CODCAD').AsString);
          objResc.MMDECAVIZ := nper;
          objResc.AVISODEC := ptRound(((objResc.SALMED * nper) / 12), 2);
          objResc.INSS_DEC_INDEZ := oAtualFolha.CalcInss(FieldByName('DEMI').asFloat,
          objResc.AVISODEC);
          objResc.AVISODEC_LIQ := objResc.AVISODEC - objResc.INSS_DEC_INDEZ;

        end;
        // if (totdecimo - tadiant) < 0 then
        // totdecimo := 0;
      end;
      if (objResc.TipoDemi = 'H ') then
      begin
        totdecimo := 0;
        objResc.AVISODEC := 0;
        objResc.INSS_DEC_INDEZ := 0;
        objResc.AVISODEC_LIQ := 0;
      end;

      with objResc do
      begin
        INSS_DEC := oAtualFolha.CalcInss(FieldByName('DEMI').asFloat,
          totdecimo);
        DECIMO := totdecimo - tadiant;
        // NPERDEC := nper;
        ADIANTDEC := tadiant;

      end;

      // Multa FGTS
      objResc.MULTAFGTS := TotMulta;

      // proposta de campos
      AdoRescisao.Insert;
      with objResc do
      begin

        if TipoDemi = 'H ' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'C/JUSTA CAUSA,INICIATIVA EMPREGADOR';
        if TipoDemi = 'I1' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'S/JUSTA CAUSA,INICIATIVA EMPREGADOR';
        if TipoDemi = 'B ' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'POR CULPA RECÍPROCA OU FORÇA MAIOR ';
        if TipoDemi = 'I3' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'POR TERMINO DE CONTRATO A TERMO    ';
        if TipoDemi = 'J ' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'POR INICIATIVA DO EMPREGADO        ';
        if TipoDemi = 'L ' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'OUTROS MOTIVOS                     ';
        if TipoDemi = 'S2' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'FALECIMENTO                        ';

        if TipoDemi = 'S3' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            'FALECIMENTO POR ACIDENTE TRABALHO  ';

        if trim(TipoDemi) = '' then
          AdoRescisao.FieldByName('TPDEMI_STR').AsString :=
            '                                   ';
        AdoRescisao.FieldByName('TIPODEMI').AsString := TipoDemi;
        AdoRescisao.FieldByName('SALMED').asFloat := SALMED;
        AdoRescisao.FieldByName('SALMED_DEC').asFloat := SALMED_DEC;
        AdoRescisao.FieldByName('SALMED_FER').asFloat := SALMED_FER;
        AdoRescisao.FieldByName('SALMED_PRO').asFloat := SALMED_PRO;

        AdoRescisao.FieldByName('DEMI').AsDateTime := Demi;
        AdoRescisao.FieldByName('ADMI').AsDateTime := Admi;
        AdoRescisao.FieldByName('NOME').AsString := NOME;
        AdoRescisao.FieldByName('TRAB').AsString := COD;
        AdoRescisao.FieldByName('SETOR').AsString := SETOR;
        AdoRescisao.FieldByName('CENTRO').AsString := CENTRO;

        AdoRescisao.FieldByName('SALARIO').asFloat := SALARIO;
        AdoRescisao.FieldByName('VLRHORAS').asFloat := VLRHORAS;
        // (vlr_hxa e vlr_hxn)
        AdoRescisao.FieldByName('GRATIF').asFloat := GRATIF;
        AdoRescisao.FieldByName('VLRDOMINGO').asFloat := VLRDOMINGOS;

        // AdoRescisao.FieldByName('SALFAM').asFloat :=

        // 1
        SDOSALRESC := SDOSALRESC + SALFAM_SDO - (INSS_SDO + ADIANT);
        AdoRescisao.FieldByName('SDOSALRESC').asFloat := SDOSALRESC;

        AdoRescisao.FieldByName('ADIANT_SDO').asFloat := ADIANT;

        AdoRescisao.FieldByName('INSS_SDO').asFloat := INSS_SDO;
        AdoRescisao.FieldByName('SALFAM_SDO').asFloat := SALFAM_SDO;
        AdoRescisao.FieldByName('TERC_SDO').asFloat := TERC_SDO;

        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS_SDO').asFloat := FGTS_SDO;

        // 2

        AdoRescisao.FieldByName('INSS_DEC').asFloat :=
          oAtualFolha.CalcInss(objResc.Demi,
          (objResc.DECIMO + objResc.ADIANTDEC));

        AdoRescisao.FieldByName('TERC_DEC').asFloat :=
          ptTruncRound((objResc.DECIMO + objResc.ADIANTDEC) * 0.002, 2);
        // TERC
        { if not ((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS_DEC').asFloat :=
          ptTruncRound(((oAtualFolha.Valor_TaxaFGts(objResc.Demi) / 100) *
          (objResc.DECIMO + objResc.ADIANTDEC)), 2); }

        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS_DEC').asFloat :=
            ptTruncRound(((oAtualFolha.Valor_TaxaFGts(objResc.Demi) / 100) *
            objResc.DECIMO), 2);

        AdoRescisao.FieldByName('ADIANT_DEC').asFloat := ADIANTDEC;

        AdoRescisao.FieldByName('TOTDECIMO').asFloat := DECIMO + ADIANTDEC;

        AdoRescisao.FieldByName('DECIMO').asFloat := DECIMO -
          AdoRescisao.FieldByName('INSS_DEC').asFloat;

        // acrescente o terceiros ao pagamento do inss do decimo
        AdoRescisao.FieldByName('INSS_DEC').asFloat :=
          AdoRescisao.FieldByName('INSS_DEC').asFloat;
        // AdoRescisao.FieldByName('TERC_DEC').asFloat;

        // 6
        AdoRescisao.FieldByName('INSS06').asFloat :=
          ((AdoRescisao.FieldByName('INSS_SDO').asFloat -
          AdoRescisao.FieldByName('SALFAM_SDO').asFloat +
          AdoRescisao.FieldByName('TERC_SDO').asFloat) + AdoRescisao.FieldByName
          ('INSS_DEC').asFloat);

        // 7
        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS07').asFloat :=
            AdoRescisao.FieldByName('FGTS_SDO').asFloat +
            AdoRescisao.FieldByName('FGTS_DEC').asFloat;

        // 3
        AdoRescisao.FieldByName('FERIAS').asFloat := FERIAS;
        // 4
        AdoRescisao.FieldByName('FERIASPROP').asFloat := FERIASPROP;
        // 5
        AdoRescisao.FieldByName('FERIASTERC').asFloat := FERIASTERC;

        // 8
        AdoRescisao.FieldByName('AVISOINDZ').asFloat := AVISOINDZ;

        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS_AVNDZ').asFloat :=
            ptTruncRound(((oAtualFolha.Valor_TaxaFGts(Demi) / 100) *
            AVISOINDZ), 2);

        // 9
        AdoRescisao.FieldByName('AVISODEC').asFloat := AVISODEC;
        AdoRescisao.FieldByName('INSS_DEC_INDEZ').asFloat := INSS_DEC_INDEZ;
        AdoRescisao.FieldByName('AVISODEC_LIQ').asFloat := AVISODEC_LIQ;

        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS_AVDEC').asFloat :=
            ptTruncRound(((oAtualFolha.Valor_TaxaFGts(Demi) / 100) *
            AVISODEC), 2);
        // 11
        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('FGTS11').asFloat :=
            AdoRescisao.FieldByName('FGTS_AVNDZ').asFloat +
            AdoRescisao.FieldByName('FGTS_AVDEC').asFloat;

        // 10
        if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
          AdoRescisao.FieldByName('MULTAFGTS').asFloat := MULTAFGTS;
        // 12
        AdoRescisao.FieldByName('FGTSMESANT').asFloat := FGTSMESANT;

        // 13
        AdoRescisao.FieldByName('AVNDZFERIA').asFloat := AVNDZFERIA;

        // dados necessários para o recibo

        // acrescentei

        AdoRescisao.FieldByName('AQUIS_INI').AsDateTime := AQUIS_INI;
        AdoRescisao.FieldByName('AQUIS_FIM').AsDateTime := AQUIS_FIM;

        AdoRescisao.FieldByName('DIAS').asFloat := DIAS;
        AdoRescisao.FieldByName('HORAS').asFloat := HORAS;

        AdoRescisao.FieldByName('DOMINGOS').asFloat := DOMINGOS;

        AdoRescisao.FieldByName('MMFERIASPR').asFloat := MMFERIASPROP;
        AdoRescisao.FieldByName('MMFEAVIZ').asFloat := MMFEAVIZ;
        AdoRescisao.FieldByName('MMDECAVIZ').asFloat := MMDECAVIZ;

        AdoRescisao.FieldByName('NPERDEC').asFloat := NPERDEC;

        AdoRescisao.FieldByName('AVISO_MESE').asInteger := AVISO_MESES;

        AdoRescisao.FieldByName('VL_INDEN').asFloat := VL_INDEN;
        AdoRescisao.FieldByName('AVISO').asFloat := Aviso;
        AdoRescisao.FieldByName('ANOSINDZ').asFloat := ANOSINDZ;

        if cbImposto.Checked then
        begin
          AdoRescisao.FieldByName('ISIND').asFloat :=
            ptRound(objResc.SALBASE / 30, 2);
          AdoRescisao.FieldByName('SDOSALRESC').asFloat :=
            AdoRescisao.FieldByName('SDOSALRESC').asFloat -
            AdoRescisao.FieldByName('ISIND').asFloat;
        end;

        AdoRescisao.FieldByName('NFILHOS').asFloat := NFILHOS;
        AdoRescisao.FieldByName('DIASDEMI').asFloat := DIASDEMI;
        AdoRescisao.FieldByName('IRFONTE').asFloat := IRFONTE;
        AdoRescisao.FieldByName('SALMESANT').asFloat := SALMESANT;

        GraveRegistro(AdoRescisao, dmadofinan.PATH_TRABALHO, 'RESCISAO');
      end;
      AdoRescisao.Post;

      ListaRescisao.AddObject(objResc.COD, objResc);

      next;
    end;

  end;
  Screen.cursor := vCursor;
  adocltcad.Destroy;
  adocltadian.Destroy;

end;

procedure TFrmRescisaoNovo.MonteEdits;
begin

  { with Edite do
    begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGEditar.Columns[2].Title.caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGEditar.Columns[2]);

    Cabecalho[Count - 1, 1] := DBGEditar.Columns[3].Title.caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGEditar.Columns[3]);

    Cabecalho[Count - 1, 2] := DBGEditar.Columns[4].Title.caption;
    oEdite[Count - 1, 2] := CrieDBEDit(DBGEditar.Columns[4]);

    Cabecalho[Count - 1, 3] := DBGEditar.Columns[5].Title.caption;
    oEdite[Count - 1, 3] := CrieDBEDit(DBGEditar.Columns[5]);

    Add('');

    Cabecalho[Count - 1, 0] := DBGEditar.Columns[6].Title.caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGEditar.Columns[6]);

    Cabecalho[Count - 1, 1] := DBGEditar.Columns[7].Title.caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGEditar.Columns[7]);

    Cabecalho[Count - 1, 2] := DBGEditar.Columns[8].Title.caption;
    oEdite[Count - 1, 2] := CrieDBEDit(DBGEditar.Columns[8]);

    Add('');

    // ferias
    Cabecalho[Count - 1, 0] := DBGEditar.Columns[9].Title.caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGEditar.Columns[9]);

    Cabecalho[Count - 1, 1] := DBGEditar.Columns[10].Title.caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGEditar.Columns[10]);

    Cabecalho[Count - 1, 2] := DBGEditar.Columns[11].Title.caption;
    oEdite[Count - 1, 2] := CrieDBEDit(DBGEditar.Columns[11]);

    Add('');

    // decimo
    Cabecalho[Count - 1, 0] := DBGEditar.Columns[12].Title.caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGEditar.Columns[12]);

    Cabecalho[Count - 1, 1] := DBGEditar.Columns[13].Title.caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGEditar.Columns[13]);

    Add('');

    // aviso e multa
    Cabecalho[Count - 1, 0] := DBGEditar.Columns[14].Title.caption;
    oEdite[Count - 1, 0] := CrieDBEDit(DBGEditar.Columns[14]);

    Cabecalho[Count - 1, 1] := DBGEditar.Columns[15].Title.caption;
    oEdite[Count - 1, 1] := CrieDBEDit(DBGEditar.Columns[15]);

    end;
    Edite.ArmeEdicao; }
end;

procedure TFrmRescisaoNovo.MonteGrids;
begin
  with oRescisao do
  begin
    Campos.Clear;
    // Campos.AddValores('NUMERO','Numero',6,false,0);
    Campos.AddValores('TRAB', 'Codigo', 6, false, 0);
    Campos.AddValores('NOME', 'Nome Trabalhador', 40, false, 0);
    Campos.AddValores('ADMI', 'Admissao', 10, false, 0);
    Campos.AddValores('DEMI', 'Demissao', 10, false, 0);

    Campos.AddValores('TPDEMI_STR', 'Causa Afastamento', 30, false, 0);

    Campos.AddValores('SDOSALRESC', 'Saldo Salario', 0, false, 0);
    Campos.AddValores('DECIMO', '13.Salario', 0, false, 0);

    Campos.AddValores('FERIAS', 'Ferias Venc.', 0, false, 0);
    Campos.AddValores('FERIASPROP', 'Ferias Prop.', 0, false, 0);
    Campos.AddValores('FERIASTERC', '13.Ferias', 0, false, 0);

    Campos.AddValores('INSS06', 'INSS Folha&DEC', 0, false, 0);
    Campos.AddValores('FGTS07', 'FGTS Folha&DEC', 0, false, 0);
    Campos.AddValores('AVISOINDZ', 'Aviso Prévio', 0, false, 0);
    Campos.AddValores('AVISODEC_LIQ', 'Decimo Aviso', 0, false, 0);
    Campos.AddValores('MULTAFGTS', 'Multa FGTS', 0, false, 0);
    Campos.AddValores('FGTS11', 'FGTS Aviso', 0, false, 0);
    Campos.AddValores('FGTSMESANT', 'FGTS MesAnt.', 0, false, 0);
    Campos.AddValores('AVNDZFERIA', 'Ferias Aviso', 0, false, 0);
    Campos.AddValores('SALMED', 'Sal.Médio', 0, false, 0);
    Campos.AddValores('SALMED_FER', 'FE SalMédio', 0, false, 0);
    Campos.AddValores('SALMED_PRO', 'FePro SalMédio', 0, false, 0);
    Campos.AddValores('SALMED_DEC', 'DEC SalMédio', 0, false, 0);

  end;

  with oRescisaoEdicao do
  begin
    Campos.Clear;
    // Campos.AddValores('NUMERO','Numero',6,false,0);
    Campos.AddValores('TRAB', 'Codigo', 6, false, 0);
    Campos.AddValores('NOME', 'Nome Trabalhador', 40, false, 0);

    Campos.AddValores('SALARIO', 'Salario', 0, false, 0);
    Campos.AddValores('VLRHORAS', 'Horas Ext.& Noturno', 0, false, 0);
    Campos.AddValores('VLRDOMINGO', 'Dom.&Fer.', 0, false, 0);
    Campos.AddValores('GRATIF', 'Gratif.', 0, false, 0);

    Campos.AddValores('ADIANT', 'Adiant.Salario', 0, false, 0);
    Campos.AddValores('INSS_SDO', 'Inss SdoSalario', 0, false, 0);
    Campos.AddValores('SALFAM_SDO', 'SalFam SdoSalario', 0, false, 0);

    Campos.AddValores('FERIAS', 'Ferias Venc.', 0, false, 0);
    Campos.AddValores('FERIASPROP', 'Ferias Prop.', 0, false, 0);
    Campos.AddValores('FERIASTERC', '13.Ferias', 0, false, 0);

    Campos.AddValores('ADIANT_DEC', 'Adiant.Decimo', 0, false, 0);
    Campos.AddValores('TOTDECIMO', 'Total Decimo', 0, false, 0); // totdecimo

    Campos.AddValores('AVISOINDZ', 'Aviso Indenizado', 0, false, 0);

    Campos.AddValores('MULTAFGTS', 'Multa FGTS', 0, false, 0);

  end;

end;

procedure TFrmRescisaoNovo.adoRescisaoBeforePost(DataSet: TDataSet);
var
  SDOSALRESC: double;

begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
    Abort;
  SDOSALRESC := AdoRescisao.FieldByName('SALARIO').asFloat +
    AdoRescisao.FieldByName('VLRHORAS').asFloat + AdoRescisao.FieldByName
    ('GRATIF').asFloat + AdoRescisao.FieldByName('VLRDOMINGO').asFloat;
  SDOSALRESC := SDOSALRESC + AdoRescisao.FieldByName('SALFAM_SDO').asFloat -
    (AdoRescisao.FieldByName('INSS_SDO').asFloat + AdoRescisao.FieldByName
    ('ADIANT').asFloat);
  AdoRescisao.FieldByName('SDOSALRESC').asFloat := SDOSALRESC;

  { AdoRescisao.FieldByName('TERC_SDO').asFloat := TERC_SDO;

    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS_SDO').asFloat := FGTS_SDO;

    // 2

    AdoRescisao.FieldByName('INSS_DEC').asFloat :=
    oAtualFolha.CalcInss(objResc.Demi,
    (objResc.DECIMO + objResc.ADIANTDEC));

    AdoRescisao.FieldByName('TERC_DEC').asFloat :=
    ptTruncRound((objResc.DECIMO + objResc.ADIANTDEC) * 0.002, 2);
    // TERC

    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS_DEC').asFloat :=
    ptTruncRound(((oAtualFolha.Valor_TaxaFGts(objResc.Demi) / 100)
    * objResc.DECIMO), 2);

    AdoRescisao.FieldByName('ADIANT_DEC').asFloat := ADIANTDEC;

    AdoRescisao.FieldByName('TOTDECIMO').asFloat := DECIMO +
    ADIANTDEC;

    AdoRescisao.FieldByName('DECIMO').asFloat := DECIMO -
    AdoRescisao.FieldByName('INSS_DEC').asFloat;

    // acrescente o terceiros ao pagamento do inss do decimo
    AdoRescisao.FieldByName('INSS_DEC').asFloat :=
    AdoRescisao.FieldByName('INSS_DEC').asFloat;
    // AdoRescisao.FieldByName('TERC_DEC').asFloat;

    // 6
    AdoRescisao.FieldByName('INSS06').asFloat :=
    ((AdoRescisao.FieldByName('INSS_SDO').asFloat -
    AdoRescisao.FieldByName('SALFAM_SDO').asFloat +
    AdoRescisao.FieldByName('TERC_SDO').asFloat) +
    AdoRescisao.FieldByName('INSS_DEC').asFloat);

    // 7
    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS07').asFloat :=
    AdoRescisao.FieldByName('FGTS_SDO').asFloat +
    AdoRescisao.FieldByName('FGTS_DEC').asFloat;

    // 3
    AdoRescisao.FieldByName('FERIAS').asFloat := FERIAS;
    // 4
    AdoRescisao.FieldByName('FERIASPROP').asFloat := FERIASPROP;
    // 5
    AdoRescisao.FieldByName('FERIASTERC').asFloat := FERIASTERC;

    // 8
    AdoRescisao.FieldByName('AVISOINDZ').asFloat := AVISOINDZ;

    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS_AVNDZ').asFloat :=
    ptTruncRound(((oAtualFolha.Valor_TaxaFGts(Demi) / 100) *
    AVISOINDZ), 2);

    // 9
    AdoRescisao.FieldByName('AVISODEC').asFloat := AVISODEC;

    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS_AVDEC').asFloat :=
    ptTruncRound(((oAtualFolha.Valor_TaxaFGts(Demi) / 100) *
    AVISODEC), 2);
    // 11
    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('FGTS11').asFloat :=
    AdoRescisao.FieldByName('FGTS_AVNDZ').asFloat +
    AdoRescisao.FieldByName('FGTS_AVDEC').asFloat;

    // 10
    if not((TipoDemi = 'J ') or (TipoDemi = 'H ')) then
    AdoRescisao.FieldByName('MULTAFGTS').asFloat := MULTAFGTS;
    // 12
    AdoRescisao.FieldByName('FGTSMESANT').asFloat := FGTSMESANT;

    // 13
    AdoRescisao.FieldByName('AVNDZFERIA').asFloat := AVNDZFERIA;

    // dados necessários para o recibo

    // acrescentei

    AdoRescisao.FieldByName('AQUIS_INI').AsDateTime := AQUIS_INI;
    AdoRescisao.FieldByName('AQUIS_FIM').AsDateTime := AQUIS_FIM;

    AdoRescisao.FieldByName('DIAS').asFloat := DIAS;
    AdoRescisao.FieldByName('HORAS').asFloat := HORAS;

    AdoRescisao.FieldByName('DOMINGOS').asFloat := DOMINGOS;

    AdoRescisao.FieldByName('MMFERIASPR').asFloat := MMFERIASPROP;
    AdoRescisao.FieldByName('MMFEAVIZ').asFloat := MMFEAVIZ;
    AdoRescisao.FieldByName('MMDECAVIZ').asFloat := MMDECAVIZ;

    AdoRescisao.FieldByName('NPERDEC').asFloat := NPERDEC;

    AdoRescisao.FieldByName('AVISO_MESE').asInteger := AVISO_MESES;

    AdoRescisao.FieldByName('VL_INDEN').asFloat := VL_INDEN;
    AdoRescisao.FieldByName('AVISO').asFloat := Aviso;
    AdoRescisao.FieldByName('ANOSINDZ').asFloat := ANOSINDZ;

    if cbImposto.Checked then
    AdoRescisao.FieldByName('ISIND').asFloat :=
    ptRound(objResc.SALBASE / 30, 2);
    AdoRescisao.FieldByName('NFILHOS').asFloat := NFILHOS;
    AdoRescisao.FieldByName('DIASDEMI').asFloat := DIASDEMI;
    AdoRescisao.FieldByName('IRFONTE').asFloat := IRFONTE;
    AdoRescisao.FieldByName('SALMESANT').asFloat := SALMESANT;


  }

  GraveRegistro(AdoRescisao, dmadofinan.PATH_TRABALHO, 'RESCISAO');
end;

procedure TFrmRescisaoNovo.sbTransfereClick(Sender: TObject);

var
  bmark: TBytes;
begin

  bmark := AdoRescisao.GetBookMark();
  AdoRescisao.Filter := 'NOME <> ''TOTAIS''';
  AdoRescisao.Filtered := true;
  if AdoRescisao.RecordCount > 0 then
    sbAdoTransfereDemi;
  AdoRescisao.Filtered := false;
  AdoRescisao.GotoBookmark(bmark);

end;

procedure TFrmRescisaoNovo.SpeedButton1Click(Sender: TObject);
var
  str, datastring: string;
  Ano, Mes, Dia: word;
begin

  AdoRescisao.BeforePost := nil;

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

  str := 'SELECT   *  FROM  RESCISAO ' + ' WHERE  (SUBSTR(dtos(demi),1,6)  = '''
    + formatdatetime('yyyymm', fim) + ''' ) ';

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
  begin
    if pos('CODCAD', datastring) <> 0 then
      datastring := Troque('CODCAD', 'TRAB', datastring);

    str := str + ' AND ' + datastring;

  end;

  oRescisao.oTable.DisableControls;
  oRescisao.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oRescisao.oTable);

  while not oRescisao.oTable.Eof do
  begin
    DeleteRegistro(oRescisao.oTable, dmadofinan.PATH_TRABALHO, 'RESCISAO');
    oRescisao.oTable.Delete;
  end;

  oRescisao.oTable.EnableControls;

  TransfDemitidos;

  sbConsulta.Click;
  sbTransfere.enabled := true;
  //
end;

procedure TFrmRescisaoNovo.CrieCampos_AdoLiterais;
var
  tnum, tcodser: string;
begin

  AdoLiterais.Recordset := nil;
  AdoLiterais.FieldDefs.Clear;
  AdoLiterais.Fields.Clear;

  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'CAMPO';
    DataType := ftString;
    Size := 20;
  end;

  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'NUMMOD';
    DataType := ftString;
    Size := 2;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'CODSER';
    DataType := ftString;
    Size := 3;
  end;

  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'DESCRICAO';
    DataType := ftString;
    Size := 40;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'DEBITO';
    DataType := ftString;
    Size := 40;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'CREDITO';
    DataType := ftString;
    Size := 40;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOLANCAMENTO';
    DataType := ftString;
    Size := 40;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'DTADEBITO';
    DataType := ftDate;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'DTACREDITO';
    DataType := ftDate;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'DATADEMI';
    DataType := ftBoolean;
  end;
  with AdoLiterais.FieldDefs.AddFieldDef do
  begin
    Name := 'FORN_PGRC';
    DataType := ftString;
    Size := 40;
  end;

  AdoLiterais.CreateDataSet;

  With AdoLiterais do
  begin
    Insert; // 1
    FieldByName('CAMPO').AsString := 'SDOSALRESC';
    FieldByName('DEBITO').AsString := 'PROV # FOLHA';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'SDO SALARIO RESCISÃO ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    Post;

    // DECIMO
    tnum := ModeloCod('PAGTO ENCARGOS');
    tcodser := ServicoCod('DECIMO');

    Insert; // 2
    FieldByName('CAMPO').AsString := 'DECIMO';
    FieldByName('DEBITO').AsString := 'PROV # DECIMO';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'DECIMO RESCISÃO ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;

    Post;

    // FERIAS//FERIASPROP//FERIASTERC
    tnum := ModeloCod('PAGTO ENCARGOS');
    tcodser := ServicoCod('FERIAS');

    Insert; // 3
    FieldByName('CAMPO').AsString := 'FERIAS';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # FERIAS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FERIAS VENC.RESCISÃO ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    Post;

    Insert; // 4
    FieldByName('CAMPO').AsString := 'FERIASPROP';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # FERIAS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FERIAS PROP.RESCISÃO';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    Post;

    Insert; // 5
    FieldByName('CAMPO').AsString := 'FERIASTERC';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # FERIAS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FERIAS 1/3 PROP.RESCISÃO ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    Post;

    Insert; // 6
    FieldByName('CAMPO').AsString := 'INSS06';
    /// Geral INSS
    FieldByName('DEBITO').AsString := 'IMP # INSS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'INSS SDO SAL.E DEC. ';
    FieldByName('DESCRICAO').AsString := 'GERAL ';
    FieldByName('DATADEMI').AsBoolean := false;
    FieldByName('DTADEBITO').AsDateTime := dataPgInss(dtData1.Date);
    FieldByName('DTACREDITO').AsDateTime := UltimodiaMes(dtData1.Date);
    FieldByName('FORN_PGRC').AsString := 'INSS - INST NACIONAL DA PREV SOCIAL';

    Post;

    Insert; // 7
    FieldByName('CAMPO').AsString := 'FGTS07';
    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FGTS SDO SAL.E DEC ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    Insert; // 7
    FieldByName('CAMPO').AsString := 'FGTS07_DEMI_J_H';
    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FGTS SDO SAL.E DEC.';
    FieldByName('DESCRICAO').AsString := 'GERAL ';
    FieldByName('DATADEMI').AsBoolean := false;
    FieldByName('DTADEBITO').AsDateTime := dataPgFgts(dtData1.Date);
    FieldByName('DTACREDITO').AsDateTime := UltimodiaMes(dtData1.Date);
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    // AVISOINDZ
    tnum := ModeloCod('ENCARGOS PAGOS');
    tcodser := ServicoCod('AVISO INDENIZADO');
    Insert; // 8
    FieldByName('CAMPO').AsString := 'AVISOINDZ';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # FOLHA';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'AVISO INDENIZADO ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;

    Post;
    // AVISODEC
    tnum := ModeloCod('ENCARGOS PAGOS');
    tcodser := ServicoCod('DECIMO TERCEIRO INDENIZAD');
    Insert; // 9
    FieldByName('CAMPO').AsString := 'AVISODEC_LIQ';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # DECIMO';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'PAGO 13. AVISO IND. ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;

    Post;

    // MULTAFGTS
    tnum := ModeloCod('ENCARGOS PAGOS');
    tcodser := ServicoCod('MULTA S/ FGTS');
    Insert; // 10
    FieldByName('CAMPO').AsString := 'MULTAFGTS';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'MULTA FGTS ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    tnum := ModeloCod('ENCARGOS PAGOS');
    tcodser := ServicoCod('AVISO INDENIZADO');

    Insert; // 11
    FieldByName('CAMPO').AsString := 'FGTS11';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;

    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FGTS S/AVISO IND.';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    Insert; // 11
    FieldByName('CAMPO').AsString := 'FGTS11_DEMI_J_H';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;

    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FGTS S/AVISO IND.';
    FieldByName('DESCRICAO').AsString := 'GERAL ';
    FieldByName('DATADEMI').AsBoolean := false;
    FieldByName('DTADEBITO').AsDateTime := dataPgFgts(dtData1.Date);
    FieldByName('DTACREDITO').AsDateTime := UltimodiaMes(dtData1.Date);
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    tnum := ModeloCod('PAGTO ENCARGOS');
    tcodser := ServicoCod('FGTS');

    Insert; // 12
    FieldByName('CAMPO').AsString := 'FGTSMESANT';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'IMP # FGTS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FGTS MES ANTERIOR ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;
    FieldByName('FORN_PGRC').AsString := 'CAIXA ECONOMICA FEDERAL';
    Post;

    // AVNDZFERIA
    tnum := ModeloCod('ENCARGOS PAGOS');
    tcodser := ServicoCod('FERIAS PAGAS');
    Insert; // 13
    FieldByName('CAMPO').AsString := 'AVNDZFERIA';
    FieldByName('NUMMOD').AsString := tnum;
    FieldByName('CODSER').AsString := tcodser;
    FieldByName('DEBITO').AsString := 'PROV # FERIAS';
    FieldByName('CREDITO').AsString := FieldByName('DEBITO').AsString;
    FieldByName('TIPOLANCAMENTO').AsString := 'FERIAS DO AVISO IND. ';
    FieldByName('DESCRICAO').AsString := 'NOME';
    FieldByName('DATADEMI').AsBoolean := true;

    Post;

  end;

end;

function TFrmRescisaoNovo.sbAdoTransfereDemi: Boolean;
CONST
  TAM_HIST = 40;
  Function Verifique_Delete(str_pgrc, Descricao, campo: String): Boolean;
  var
    adoMovFin, adoctacentro, adoMov_PgRc: TAdoDAtaSet;
    bdelete: Boolean;
    str: string;
  begin
    bdelete := true;
    adoMovFin := TAdoDAtaSet.create(SELF);
    adoctacentro := TAdoDAtaSet.create(SELF);
    adoMov_PgRc := TAdoDAtaSet.create(SELF);
    adoMov_PgRc := DevolveQuery(str_pgrc, dmadofinan.PATH_ESCRITOR, '',
      adoMov_PgRc);
    if (adoMov_PgRc.RecordCount = 0) then
    begin
      result := true;
      exit;
    end;

    with adoMov_PgRc do
    begin
      while (not Eof) do
      begin
        str := 'SELECT * FROM MOV_FIN WHERE OUTRO_ID = ' +
          FieldByName('MOV_ID').AsString;
        adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
        while not adoMovFin.Eof do
        begin
          if not((trim(adoMovFin.FieldByName('CREDITO').AsString) = '') or
            (copy(adoMovFin.FieldByName('CREDITO').AsString, 1, 2) = '00')) then
          begin
            ShowMessage(' Cuidado Com Duplicidade!!!!!Lançamento ' + campo +
              ' já Pago :' + Descricao);
            bdelete := false;
            Break;
          end;
          adoMovFin.next;
        end;
        if bdelete = false then
          Break;

        next;
      end;
    end;

    if bdelete then
    begin
      with adoMov_PgRc do
      begin
        First;
        while not Eof do
        begin
          str := 'SELECT * FROM MOV_FIN WHERE OUTRO_ID = ' +
            FieldByName('MOV_ID').AsString;
          adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
            adoMovFin);

          while not adoMovFin.Eof do
          begin
            DeleteRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR, 'MOV_FIN');
            adoMovFin.Delete;
          end;
          str := 'SELECT * FROM CTACENTR WHERE MOV_ID = ' +
            FieldByName('MOV_ID').AsString;

          adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
            adoctacentro);
          while not adoctacentro.Eof do
          begin
            DeleteRegistro(adoctacentro, dmadofinan.PATH_ESCRITOR, 'CTACENTR');
            adoctacentro.Delete;
          end;
          DeleteRegistro(adoMov_PgRc, dmadofinan.PATH_ESCRITOR, 'MOV_PGRC');
          Delete;
        end;
      end;
    end;
    result := bdelete;
    adoMovFin.Destroy;
    adoctacentro.Destroy;
    adoMov_PgRc.Destroy;
  end;

  function Grave_ComPagarReceber(adoMov_PgRc, adoMovFin,
    adoctacentro: TAdoDAtaSet; campovalor: string): Boolean;
  var
    Descricao, tipolanc, fornecedor: string;
    dtaCredito, dtaDebito: TDate;
  begin

    if AdoLiterais.FieldByName('DESCRICAO').AsString = 'NOME' then
      Descricao := AdoRescisao.FieldByName('NOME').AsString
    else
      Descricao := AdoLiterais.FieldByName('DESCRICAO').AsString;
    if trim(AdoLiterais.FieldByName('FORN_PGRC').AsString) = '' then
      fornecedor := Descricao
    else
      fornecedor := AdoLiterais.FieldByName('FORN_PGRC').AsString;

    if (AdoLiterais.FieldByName('DATADEMI').AsBoolean) then
    begin
      dtaDebito := AdoRescisao.FieldByName('DEMI').AsDateTime;
      dtaCredito := AdoRescisao.FieldByName('DEMI').AsDateTime;
    end
    else
    begin
      dtaDebito := AdoLiterais.FieldByName('DTADEBITO').AsDateTime;
      dtaCredito := AdoLiterais.FieldByName('DTACREDITO').AsDateTime;
    end;

    adoMov_PgRc.Insert;
    adoMov_PgRc.FieldByName('FORN').AsString := fornecedor;
    adoMov_PgRc.FieldByName('HIST').AsString :=
      AdoLiterais.FieldByName('TipoLancamento').AsString + Descricao;
    adoMov_PgRc.FieldByName('DATA').Value := dtaCredito;
    adoMov_PgRc.FieldByName('DATA_EMI').Value := dtaCredito;
    adoMov_PgRc.FieldByName('VALOR').asFloat :=
      AdoRescisao.FieldByName(campovalor).asFloat;
    adoMov_PgRc.FieldByName('CREDITO').AsString :=
      AdoLiterais.FieldByName('CREDITO').AsString;
    adoMov_PgRc.FieldByName('DOC_DUPL').AsString :=
      AdoRescisao.FieldByName('TRAB').AsString;

    adoMov_PgRc.FieldByName('DOC_FISC').AsString := 'SIST_RESC';
    adoMov_PgRc.Post;

    with adoMovFin do
    begin
      Insert;
      FieldByName('DATA').Value := dtaDebito;
      FieldByName('DATA_EMI').Value := dtaDebito;

      FieldByName('VALOR').asFloat := AdoRescisao.FieldByName
        (campovalor).asFloat;

      FieldByName('FORN').AsString := fornecedor; // Descricao;

      FieldByName('HIST').AsString := AdoLiterais.FieldByName('TipoLancamento')
        .AsString + Descricao;
      FieldByName('DOC_FISC').AsString := 'SIST_RESC';
      FieldByName('DEBITO').AsString := AdoLiterais.FieldByName
        ('DEBITO').AsString;
      FieldByName('EMISSOR').AsString := adoMov_PgRc.FieldByName
        ('EMISSOR').AsString;
      FieldByName('OUTRO_ID').asInteger := adoMov_PgRc.FieldByName('MOV_ID')
        .asInteger;;
      Post;
    end;

    with adoctacentro do
    begin
      Insert;
      FieldByName('DATA').Value := dtaDebito;
      FieldByName('NUM_MOD').Value := AdoLiterais.FieldByName('NUMMOD')
        .AsString;
      FieldByName('CODSER').Value := AdoLiterais.FieldByName('CODSER').AsString;
      FieldByName('SETOR').Value := AdoRescisao.FieldByName('SETOR').AsString;
      FieldByName('GLEBA').Value := AdoRescisao.FieldByName('CENTRO').AsString;
      { FieldByName('QUADRA').Value :=
        AdoRescisao.FieldByName('QUADRA').AsString; }
      FieldByName('VALOR').asFloat := AdoRescisao.FieldByName
        (campovalor).asFloat;
      FieldByName('ICODSER').asInteger := 5;
      FieldByName('HISTORICO').AsString :=
        AdoLiterais.FieldByName('TipoLancamento').AsString + Descricao;
      FieldByName('DOC').AsString := 'SIST_RESC';
      FieldByName('MOV_ID').asInteger := adoMov_PgRc.FieldByName('MOV_ID')
        .asInteger;
      Post;
    end;
  end;

var
  tret: Boolean;
  ind, ind1, ind2: integer;
  velhoCursor: TCursor;
  // objAux: TObjAux;
  // oServ: TREgServico;
  // tdataPadrao: TDateTime;
  z: integer;
  // oldBeforeFIN, oldBeforeCentro: TDataSetNotifyEvent;
  totadiant: double;
  ttrab: string;
  // mselecao: TGridRect;
  // pergunte: Boolean;
  str: string;
  adoMov_PgRc: TAdoDAtaSet;
  adoMovFin: TAdoDAtaSet;
  adoctacentro: TAdoDAtaSet;
  oBook: TBytes;
  dtaCredito, dtaDebito: TDateTime;
  Descricao, fornecedor: string;
  ListaCampos: TStringList;
  i, len_tipolancamento: integer;
  bdelete: Boolean;
begin

  adoMovFin := TAdoDAtaSet.create(SELF);
  adoctacentro := TAdoDAtaSet.create(SELF);
  adoMov_PgRc := TAdoDAtaSet.create(SELF);

  str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoMov_PgRc := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMov_PgRc);
  str := 'SELECT * FROM MOV_FIN WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
  str := 'SELECT * FROM CTACENTR WHERE ' + '(dtos(data) = ''' +
    formatdatetime('yyyymmdd', inicio) + ''') ' + ' AND (ID = 0)';
  adoctacentro := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoctacentro);

  adoMov_PgRc.BeforePost := tblMovFinBeforePost;
  adoMovFin.BeforePost := tblMovFinBeforePost;
  adoctacentro.BeforePost := tblCtaCentroBeforePost;
  adoMov_PgRc.Name := 'MOV_PGRC';
  adoMovFin.Name := 'MOV_FIN';
  adoctacentro.Name := 'CTACENTR';

  result := false;
  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;
  {
    AdoRescisao.FieldByName('SDOSALRESC').asFloat; //1
    AdoRescisao.FieldByName('DECIMO').asFloat; //2
    AdoRescisao.FieldByName('FERIAS').asFloat //3
    AdoRescisao.FieldByName('FERIASPROP').asFloat //4
    AdoRescisao.FieldByName('FERIASTERC').asFloat //5
    AdoRescisao.FieldByName('INSS06').asFloat    //6
    AdoRescisao.FieldByName('FGTS07').asFloat  //7
    AdoRescisao.FieldByName('AVISOINDZ').asFloat //8
    AdoRescisao.FieldByName('AVISODEC').asFloat //9
    AdoRescisao.FieldByName('MULTAFGTS').asFloat //10
    AdoRescisao.FieldByName('FGTS11').asFloat    //11
    AdoRescisao.FieldByName('FGTSMESANT').asFloat //12
    AdoRescisao.FieldByName('AVNDZFERIA').asFloat  //13
  }

  // verifica se a parcela
  ListaCampos := TStringList.create;

  with AdoRescisao do
  begin
    First;
    while not Eof do
    begin
      // verifica primeiro os lançamentos que teem reflexo no pagar_receber e no centros resul
      // são o multafgts (10), AVNDZFERIA(13) , avisoindz(8) e o avisodec
      ListaCampos.Clear;
      ListaCampos.Add('MULTAFGTS');
      ListaCampos.Add('AVNDZFERIA');
      ListaCampos.Add('AVISOINDZ');
      ListaCampos.Add('AVISODEC_LIQ');
      ListaCampos.Add('FGTS11');
      for i := 0 to ListaCampos.Count - 1 do
      begin
        if AdoRescisao.FieldByName(ListaCampos[i]).asFloat = 0 then
          continue;
        AdoLiterais.Filter := 'CAMPO = ''' + ListaCampos[i] + '''';
        AdoLiterais.Filtered := true;
        if AdoLiterais.RecordCount = 0 then
          ShowMessage('ERRO LITERAIS' + ListaCampos[i]);

        if AdoLiterais.FieldByName('DATADEMI').AsBoolean = true then
        begin
          dtaCredito := FieldByName('DEMI').AsDateTime;
        end
        else
          dtaCredito := AdoLiterais.FieldByName('DTACREDITO').AsDateTime;

        if AdoLiterais.FieldByName('DESCRICAO').AsString = 'NOME' then
          Descricao := AdoRescisao.FieldByName('NOME').AsString
        else
          Descricao := AdoLiterais.FieldByName('DESCRICAO').AsString;
        if trim(AdoLiterais.FieldByName('FORN_PGRC').AsString) = '' then
          fornecedor := Descricao
        else
          fornecedor := AdoLiterais.FieldByName('FORN_PGRC').AsString;
        len_tipolancamento :=
          Length(trim(AdoLiterais.FieldByName('TipoLancamento').AsString));

        str := 'SELECT * FROM MOV_PGRC WHERE ' + '(dtos(data) = ''' +
          formatdatetime('yyyymmdd', dtaCredito) + ''') ' +
          ' AND (SUBSTR(HIST,1,' + inttostr(len_tipolancamento) + ') LIKE ''' +
          trim(AdoLiterais.FieldByName('TipoLancamento').AsString) + ''') ' +
          ' AND (DOC_DUPL LIKE ''' + trim(AdoRescisao.FieldByName('TRAB')
          .AsString) + ''') ' + ' AND  (CREDITO LIKE ''' +
          AdoLiterais.FieldByName('CREDITO').AsString + ''') ' +
          ' AND (DOC_FISC LIKE ''' + 'SIST_RESC' + ''') ';

        // verifica se existe algum lancamento do financeiro que evite
        // deletar e gravar de novo este lançamento
        if not Verifique_Delete(str, Descricao, ListaCampos[i]) then
          continue;

        Grave_ComPagarReceber(adoMov_PgRc, adoMovFin, adoctacentro,
          ListaCampos[i]);
      end;
      ListaCampos.Clear;
      ListaCampos.Add('SDOSALRESC');
      ListaCampos.Add('DECIMO');
      ListaCampos.Add('FERIAS');
      ListaCampos.Add('FERIASPROP');
      ListaCampos.Add('FERIASTERC');
      ListaCampos.Add('FGTSMESANT');
      ListaCampos.Add('FGTS07');

      // ListaCampos.Add('INSS06');
      for i := 0 to ListaCampos.Count - 1 do
      begin
        if AdoRescisao.FieldByName(ListaCampos[i]).asFloat = 0 then
          continue;
        AdoLiterais.Filter := 'CAMPO = ''' + ListaCampos[i] + '''';
        AdoLiterais.Filtered := true;
        if AdoLiterais.RecordCount = 0 then
          ShowMessage('ERRO LITERAIS' + ListaCampos[i]);

        if AdoLiterais.FieldByName('DESCRICAO').AsString = 'NOME' then
          Descricao := AdoRescisao.FieldByName('NOME').AsString
        else
          Descricao := AdoLiterais.FieldByName('DESCRICAO').AsString;
        if trim(AdoLiterais.FieldByName('FORN_PGRC').AsString) = '' then
          fornecedor := Descricao
        else
          fornecedor := AdoLiterais.FieldByName('FORN_PGRC').AsString;

        if (AdoLiterais.FieldByName('DATADEMI').AsBoolean) then
        begin
          dtaDebito := AdoRescisao.FieldByName('DEMI').AsDateTime;
          dtaCredito := AdoRescisao.FieldByName('DEMI').AsDateTime;
        end
        else
        begin
          dtaDebito := AdoLiterais.FieldByName('DTADEBITO').AsDateTime;
          dtaCredito := AdoLiterais.FieldByName('DTACREDITO').AsDateTime;
        end;
        len_tipolancamento :=
          Length(trim(AdoLiterais.FieldByName('TipoLancamento').AsString));

        str := 'SELECT * FROM MOV_FIN WHERE ' + '((dtos(data) >= ''' +
          formatdatetime('yyyymmdd', dtaDebito - 7) + ''') AND ' +
          ' (dtos(data) <= ''' + formatdatetime('yyyymmdd', (dtaDebito + 10)) +
          ''') )  ' + ' AND (SUBSTR(HIST,1,' + inttostr(len_tipolancamento) +
          ') LIKE ''' + trim(AdoLiterais.FieldByName('TipoLancamento').AsString)
          + ''') ' + ' AND (DOC_DUPL LIKE ''' +
          trim(AdoRescisao.FieldByName('TRAB').AsString) + ''') ' +
          ' AND  (DEBITO LIKE ''' + AdoLiterais.FieldByName('DEBITO').AsString +
          ''') ' + ' AND (DOC_FISC LIKE ''' + 'SIST_RESC' + ''') ';
        adoMovFin := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adoMovFin);
        bdelete := true;
        while not adoMovFin.Eof do
        begin

          if not((trim(adoMovFin.FieldByName('CREDITO').AsString) = '') or
            (copy(adoMovFin.FieldByName('CREDITO').AsString, 1, 2) = '00')) then
          begin
            ShowMessage(' Cuidado Com Duplicidade!!!!!Lançamento ' + ListaCampos
              [i] + ' já Pago :' + Descricao);
            bdelete := false;
            Break;
          end;
          adoMovFin.next;
        end;
        if bdelete = false then
          continue;
        adoMovFin.First;
        while not adoMovFin.Eof do
        begin
          DeleteRegistro(adoMovFin, dmadofinan.PATH_ESCRITOR, 'MOV_FIN');
          adoMovFin.Delete;
        end;
        // with adoMovFin do
        // begin
        adoMovFin.Insert;
        adoMovFin.FieldByName('DATA').Value := dtaDebito;
        adoMovFin.FieldByName('DATA_EMI').Value := dtaDebito;
        adoMovFin.FieldByName('VALOR').Value :=
          AdoRescisao.FieldByName(ListaCampos[i]).asFloat;
        adoMovFin.FieldByName('FORN').AsString := fornecedor;
        // Descricao;

        adoMovFin.FieldByName('HIST').AsString :=
          AdoLiterais.FieldByName('TipoLancamento').AsString + Descricao;
        adoMovFin.FieldByName('DOC_FISC').AsString := 'SIST_RESC';
        adoMovFin.FieldByName('DEBITO').AsString :=
          AdoLiterais.FieldByName('DEBITO').AsString;
        adoMovFin.FieldByName('DOC_DUPL').AsString :=
          AdoRescisao.FieldByName('TRAB').AsString;

        adoMovFin.Post;
        // end;

      end;
      next;
    end;
  end;
  Screen.cursor := velhoCursor;
  adoMovFin.Destroy;
  adoctacentro.Destroy;
  adoMov_PgRc.Destroy;

end;

procedure TFrmRescisaoNovo.spMontaClick(Sender: TObject);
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

  { oPesquisa.linhas.Add('');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Tipo Lançamento:';
    oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbTransferencia; }

  oPesquisa.linhas.Add('CODCAD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Trabalhador:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  // end;

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;
  oPesquisa.SetFocus;

end;

procedure TFrmRescisaoNovo.PageControl1Change(Sender: TObject);
begin
  with Sender as TPageControl do
  begin
    if (ActivePage.Name = 'tsEdicao') then
    begin
      // sbEdicao.Visible := true;
      // AdoRescisao.BeforePost := adoRescisaoBeforePost;

    end
    else
    begin

      if dsRescisao.DataSet.State in [dsEdit] then
        dsRescisao.DataSet.Cancel;
      sbEdicao.Visible := false;
      AdoRescisao.BeforePost := nil;

    end;

  end;

end;

procedure TFrmRescisaoNovo.ImprimeRescisao;
var
  pFileName, ConfirmConversions, ReadOnly: OleVAriant;
  AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert: OleVAriant;
  WritePasswordDocument, WritePasswordTemplate, Format, encoding,
    ovisible: OleVAriant;
  SaveChanges: OleVAriant;
  What, Which, Name_, type_: OleVAriant;
  RePlace: OleVAriant;
  DiretorioAtual, tdoc: string;
  i, j, col, nlinhas: integer;
  velhoCursor: TCursor;
  bmark: TBookMark;
  tliteral, tdesc: string;
  modelo2por1: Boolean;
  tdepend: integer;
  totbruto: double;
  tdescfaz, tdescnome: string;

  { objResc: TObjRescisao;
    objAux: TObjAux;
    oServ: TREgServico; }
  tret: Boolean;
  z, ind: integer;
  DiretorioNovo: string;
  Dedu, bruto: double;
  thomologa: Boolean;
  AFAST, TipoDemi: string;
  adocadast: TAdoDAtaSet;
begin
  velhoCursor := Screen.cursor;
  Screen.cursor := CRHourGlass;

  DiretorioAtual := ExtractFilePAth(ParamStr(0));

  DiretorioNovo := PegDiretorio('InfoFile.txt', 'RESCISAO');

  adocadast := TAdoDAtaSet.create(SELF);
  // if diretorioNovo = '' then
  // diretorioNovo := dmtrab.DbTrabalho.Directory;

  try
    // WordApplication1 := Word2000.
    WordApplication1.ShowMe;

    with WordApplication1 do
    begin
      connect;
      ConfirmConversions := false;
      ReadOnly := false;
      AddToRecentFiles := false;
      PasswordDocument := '';
      PasswordTemplate := '';
      Revert := false;
      WritePasswordDocument := '';
      WritePasswordTemplate := '';
      Format := wdOpenFormatAuto;
      encoding := '';
      ovisible := false;

      try

        // for ind := 0 to ListaRescisao.Count - 1 do
        AdoRescisao.First;
        while not AdoRescisao.Eof do
        begin
          // objResc := TObjRescisao(ListaRescisao.Objects[ind]);
          // filtro para trab e setor
          adocadast := DevolveQuery('SELECT * FROM CLTCAD WHERE CODCAD = ''' +
            AdoRescisao.FieldByName('TRAB').AsString + '''',
            dmadofinan.PATH_TRABALHO, '', adocadast);

          tret := true;
          thomologa := false;
          if (UmAnoaMais(AdoRescisao.FieldByName('ADMI').AsDateTime) <=
            AdoRescisao.FieldByName('DEMI').AsDateTime) then
            thomologa := true;
          tdoc := DiretorioNovo + 'TRCT' + ' ' +
            trim(AdoRescisao.FieldByName('NOME').AsString) + ' ' +
            formatdatetime('mmmm_yyyy', dtData1.Date) + '.DOC';
          try
            if thomologa then
              CopiaArquivos(DiretorioAtual +
                'PADRAORESCISAO_HOMOLOGAÇÃO.DOC', tdoc)
            else
              CopiaArquivos(DiretorioAtual +
                'PADRAORESCISAO_QUITAÇÃO.DOC', tdoc)
          except
            Screen.cursor := velhoCursor;
            ShowMessage('Feche o Documento no Word Primeiro');
            Quit;
            disconnect;
            exit;
          end;

          // visible := false;
          pFileName := tdoc;

          Documents.OpenOld(pFileName, ConfirmConversions, ReadOnly,
            AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
            WritePasswordDocument, WritePasswordTemplate, Format);

          { Documents.Open(pFileName,
            ConfirmConversions,ReadOnly, AddToRecentFiles,
            PasswordDocument, PasswordTemplate,
            Revert,WritePasswordDocument,
            WritePasswordTemplate, Format,encoding,ovisible);
          }
          TipoDemi := AdoRescisao.FieldByName('TIPODEMI').AsString;

          AFAST := TipoDemi;

          if TipoDemi = 'H ' then
            TipoDemi := 'DISPENSA COM JUSTA CAUSA';
          if TipoDemi = 'I1' then
          begin
            TipoDemi := 'DISPENSA SEM JUSTA CAUSA'; // 01
            AFAST := '01';
          end;

          if TipoDemi = 'B ' then
            TipoDemi := 'POR CULPA RECÍPROCA OU FORÇA MAIOR';
          if TipoDemi = 'I3' then
          begin
            TipoDemi := 'TERMINO DE CONTRATO A TERMO';
            AFAST := '04';
          end;
          if TipoDemi = 'J ' then
            TipoDemi := 'PEDIDO DE DEMISSÃO';
          if TipoDemi = 'L ' then
            TipoDemi := 'OUTROS MOTIVOS  ';
          if TipoDemi = 'S2' then
            TipoDemi := 'FALECIMENTO     ';
          if TipoDemi = 'S3' then
            TipoDemi := 'FALECIMENTO POR ACIDENTE TRABALHO';

          if trim(TipoDemi) = '' then
            TipoDemi := '         ';

          try

            RePlace := wdReplaceAll;
            WordApplication1.Selection.Find.ClearFormatting;
            with Selection.Find do
            begin

              ClearFormatting;
              Replacement.ClearFormatting;
            end;

          except
            ShowMessage('Erro em Preparar para Alteração');
            disconnect;
            // AdoRescisao.Filtered := false;
            exit;
          end;

          // Dedu := 0;
          // bruto := 0;
          With Selection.Find do
          begin
            Text := '[PIS]';
            Replacement.Text := adocadast.FieldByName('INSCPIS').AsString;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;

          With Selection.Find do
          begin
            Text := '[NOME]';
            Replacement.Text := AdoRescisao.FieldByName('NOME').AsString;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[CTPS/SERIE]';
            Replacement.Text := trim(adocadast.FieldByName('CARTTRAB').AsString)
              + ' / ' + trim(adocadast.FieldByName('SERIE').AsString);
            Forward := true;
            Wrap := wdFindContinue;
            // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[CPF]';
            Replacement.Text := adocadast.FieldByName('CPF').AsString;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[NASC]';
            Replacement.Text := formatdatetime('dd/mm/yyyy',
              adocadast.FieldByName('NASC').AsDateTime);
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[MAE]';
            Replacement.Text := adocadast.FieldByName('MAE').AsString;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[SAL_MED]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('SALMED').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[ADMI]';
            Replacement.Text := formatdatetime('dd/mm/yyyy',
              AdoRescisao.FieldByName('ADMI').AsDateTime);
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[AVISO]';
            if AdoRescisao.FieldByName('TIPODEMI').AsString = 'I3' then
              Replacement.Text := 'DISPENSA'
            else if (AdoRescisao.FieldByName('AVISOINDZ').asFloat <> 0) then
              Replacement.Text := 'INDENIZADO'
            else
              Replacement.Text := formatdatetime('dd/mm/yyyy',
                AdoRescisao.FieldByName('AVISO').AsDateTime);
            Forward := true;
            Wrap := wdFindContinue;
            // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[DEMI]';
            Replacement.Text := formatdatetime('dd/mm/yyyy',
              AdoRescisao.FieldByName('DEMI').AsDateTime);
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[TP_DEMI]';
            Replacement.Text := TipoDemi;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[AFAST]';
            Replacement.Text := AFAST;
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);
          end;
          With Selection.Find do
          begin
            Text := '[AVISOINDZ]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('AVISOINDZ')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[INSS]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('INSS_SDO')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[DIAS]';
            Replacement.Text :=
              trim(inttostr(trunc(AdoRescisao.FieldByName('DIAS')
              .asFloat / 8)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          {
            DataExtendida
          }

          With Selection.Find do
          begin
            Text := '[SALARIO]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('SALARIO').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            // Execute := wdReplaceAll;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[SAL_ANT]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('SALMESANT')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_FEAV]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('AVNDZFERIA')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[QDEC_INDZ]';
            Replacement.Text :=
              trim(inttostr(AdoRescisao.FieldByName('MMDECAVIZ').asInteger));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[FEPR_INDZ]';
            Replacement.Text :=
              trim(inttostr(AdoRescisao.FieldByName('MMFEAVIZ').asInteger));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[INI_AQUIS]';
            if AdoRescisao.FieldByName('AQUIS_INI').asFloat <> 0 then
              Replacement.Text := formatdatetime('dd/mm/yyyy',
                AdoRescisao.FieldByName('AQUIS_INI').AsDateTime)
            else
              Replacement.Text := ' ';
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[FIM_AQUIS]';
            if AdoRescisao.FieldByName('AQUIS_FIM').asFloat <> 0 then
              Replacement.Text := formatdatetime('dd/mm/yyyy',
                AdoRescisao.FieldByName('AQUIS_FIM').AsDateTime)
            else
              Replacement.Text := ' ';
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[LOCAL_DATA]';
            Replacement.Text := 'GANDU,' +
              DataExtendida(AdoRescisao.FieldByName('DEMI').AsDateTime);
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[INSS_DEC]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('INSS_DEC')
              .asFloat + AdoRescisao.FieldByName('INSS_DEC_INDEZ').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[QDEC]';
            // periodos do décimo normal
            Replacement.Text :=
              trim(inttostr(trunc(AdoRescisao.FieldByName('NPERDEC').asFloat)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_DEC]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('TOTDECIMO')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue;
            // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[HORAS]';
            Replacement.Text :=
              trim(inttostr(trunc(AdoRescisao.FieldByName('HORAS').asFloat)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_HORAS]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('VLRHORAS')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[GRATIF]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('GRATIF').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[ADIANT]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('ADIANT_SDO')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[QDECI]';
            if AdoRescisao.FieldByName('AVISODEC').asFloat > 0 then
              Replacement.Text := trim(inttostr(1))
            else
              Replacement.Text := trim(inttostr(0));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[VL_DECI]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('AVISODEC')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[IRFONTE]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('IRFONTE').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[FE_VENC]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('FERIAS').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[QDOM]';
            Replacement.Text :=
              trim(inttostr(trunc(AdoRescisao.FieldByName('DOMINGOS')
              .asFloat / 8)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_DOMINGO]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('VLRDOMINGO')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[ADNTDEC]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('ADIANT_DEC')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[FEPR]';
            Replacement.Text :=
              trim(inttostr(AdoRescisao.FieldByName('MMFERIASPR').asInteger));
            // - AdoRescisao.FieldByName('AVISO_MESE')
            // .asInteger));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_FEPR]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('FERIASPROP')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_FE13]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('FERIASTERC')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[ANOSINDZ]';
            Replacement.Text :=
              trim(inttostr(AdoRescisao.FieldByName('ANOSINDZ').asInteger));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[VL_INDEN]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('VL_INDEN')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[IMPSIND]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('ISIND').asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[FILxDIA]';
            Replacement.Text :=
              trim(inttostr(AdoRescisao.FieldByName('NFILHOS').asInteger)) + 'x'
              + trim(inttostr(trunc(AdoRescisao.FieldByName('DIASDEMI')
              .asInteger)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[SALFAM]';
            Replacement.Text :=
              trim(checkfloattostr(AdoRescisao.FieldByName('SALFAM_SDO')
              .asFloat));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          With Selection.Find do
          begin
            Text := '[VL_112INDEN]';
            Replacement.Text :=
              trim(checkfloattostr(ptRound(AdoRescisao.FieldByName('VL_INDEN')
              .asFloat / 12, 2)));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          bruto := AdoRescisao.FieldByName('AVISOINDZ').asFloat +
            AdoRescisao.FieldByName('SALFAM_SDO').asFloat +
            AdoRescisao.FieldByName('Salario').asFloat + AdoRescisao.FieldByName
            ('VLRHORAS').asFloat +
          // (vlr_hxa e vlr_hxn)
            AdoRescisao.FieldByName('GRATIF').asFloat + AdoRescisao.FieldByName
            ('VLRDOMINGO').asFloat +

            AdoRescisao.FieldByName('FERIAS').asFloat + AdoRescisao.FieldByName
            ('FERIASPROP').asFloat + AdoRescisao.FieldByName('FERIASTERC')
            .asFloat + AdoRescisao.FieldByName('TOTDECIMO').asFloat +
            AdoRescisao.FieldByName('AVISODEC').asFloat +
            AdoRescisao.FieldByName('VL_INDEN').asFloat +
            AdoRescisao.FieldByName('AVNDZFERIA').asFloat +
            ptRound(AdoRescisao.FieldByName('VL_INDEN').asFloat / 12, 2);
          Dedu := AdoRescisao.FieldByName('INSS_SDO').asFloat +
            AdoRescisao.FieldByName('INSS_DEC').asFloat +
            AdoRescisao.FieldByName('ADIANT_SDO').asFloat +
            AdoRescisao.FieldByName('INSS_DEC_INDEZ').asFloat +
            AdoRescisao.FieldByName('IRFONTE').asFloat + AdoRescisao.FieldByName
            ('ADIANT_DEC').asFloat + AdoRescisao.FieldByName('ISIND').asFloat;

          { with objResc do
            begin
            bruto := AVISOINDZ + SALARIO + SALFAM + VLRHORAS + GRATIF +
            VLRDOMINGOS + FERIAS + FERIASPROP + FERIASTERC +
            (DECIMO + ADIANTDEC) + AVISODEC + VL_INDEN + AVNDZFERIA +
            ptRound(AdoRescisao.FieldByName('VL_INDEN').asFloat / 12, 2)
            end;
            with objResc do
            begin
            Dedu := INSS + INSS_DEC + ADIANT + IRFONTE +
            ADIANTDEC + ISIND;
            end; }
          With Selection.Find do
          begin
            Text := '[BRUTO]';
            Replacement.Text := trim(checkfloattostr(bruto));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[DEDU]';
            Replacement.Text := trim(checkfloattostr(Dedu));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;
          With Selection.Find do
          begin
            Text := '[LIQUIDO]';
            Replacement.Text := trim(checkfloattostr(bruto - Dedu));
            Forward := true;
            Wrap := wdFindContinue; // Continue;
            Format := false;
            MatchCase := false;
            MatchWholeWord := false;
            MatchWildcards := false;
            MatchSoundsLike := false;
            MatchAllWordForms := false;
            ExecuteOld(emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, emptyParam, emptyParam, emptyParam, emptyParam,
              emptyParam, RePlace);

          end;

          AdoRescisao.next;

          SaveChanges := true;
          ActiveDocument.Close(SaveChanges, emptyParam, emptyParam);

        end;

        Quit;

      finally;
        disconnect;
        Screen.cursor := velhoCursor;

      end;

    end;

  except
    Screen.cursor := velhoCursor;
    WordApplication1.Quit;
    WordApplication1.disconnect;
    ShowMessage('Erro na execução');
  end;

end;

procedure TFrmRescisaoNovo.tblMovFinBeforePost(DataSet: TDataSet);

begin
  if not Trig_INC_PgRC(DataSet) then
    Abort;
  if (DataSet as TDataSet).Name = 'MOV_PGRC' then
    if not Pre_Inc_Mestre(DataSet) then
      Abort;
  if (DataSet as TDataSet).Name = 'MOV_FIN' then
    if not Pre_Inc_Det1(DataSet) then
      Abort;

  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, (DataSet as TDataSet).Name);
  // nao cria
end;

function TFrmRescisaoNovo.Trig_INC_PgRC(DataSet: TDataSet): Boolean;
var
  TMOV_ID: integer;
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
      if (dmadofinan.UD_APIMODO) then
      begin
        str := 'Select MAX(MOV_ID)  from ' + nometabela;

        arrayjson := API_SingleLineValues(str, 1);
        if (arrayjson.Size > 0) then
        begin
          // tid := StrtoInt(arrayjson.Get(0).Value) + 1;
          TMOV_ID := StrtoInt(arrayjson.Get(0).Value) + 1;
        end;

        if TMOV_ID <> 0 then
          with DataSet do
            FieldByName('MOV_ID').asInteger := TMOV_ID;
        // if tid <> 0 then
        // with DataSet do
        // FieldByName('ID').AsInteger := tid;
      end
      else
      begin

        if (not dmadofinan.SqlConnection1.Connected) then
          dmadofinan.SqlConnection1.Connected := true;
        ClassTeste := TServerMethods1Client.create
          (dmadofinan.SqlConnection1.DBXConnection);
        str := 'Select MAX(MOV_ID)  from ' + nometabela;
        arrayjson := ClassTeste.PesquisaNomes(dmadofinan.UD_SERVER +
          dmadofinan.PATH_ESCRITOR, str, '');
        if (arrayjson.Size > 0) then
        begin
          TMOV_ID := StrtoInt(arrayjson.Get(0).Value) + 1;
        end;
        if TMOV_ID <> 0 then
          with DataSet do
            FieldByName('MOV_ID').asInteger := TMOV_ID;

      end;

    except
      result := false;
    end;
  end;

End;

function TFrmRescisaoNovo.Pre_Inc_Mestre(DataSet: TDataSet): Boolean;
var
  temissor: string;
begin
  result := true;
  if not DataSet.Modified then
    exit;
  if not(DataSet.State in [dsEdit, dsInsert]) then
    exit;
  temissor := Ache_Emissor(DataSet.FieldByName('CREDITO').AsString);
  DataSet.FieldByName('EMISSOR').AsString := temissor;
  if (DataSet.State in [dsInsert]) then
  begin
    DataSet.FieldByName('TIPO').AsString := 'P'
  end;

end;

function TFrmRescisaoNovo.Pre_Inc_Det1(DataSet: TDataSet): Boolean;
begin
  result := true;
  // irá funcionar como no pós
  with DataSet do
  begin
    FieldByName('TP_FIN').AsBoolean := true;
    FieldByName('TIPO').AsString := 'P';
    if FieldByName('HIST').AsString = '' then
      FieldByName('HIST').AsString := 'PAGAMENTO';
    FieldByName('VENC').AsDateTime := FieldByName('DATA').AsDateTime;

  end;

end;

procedure TFrmRescisaoNovo.tblCtaCentroBeforePost(DataSet: TDataSet);
begin
  if DataSet.State in [dsInsert] then
    with DataSet do
    begin
      FieldByName('DBCR').AsString := 'D';
    end;
  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'CTACENTR');
end;

{ TObjRescisao }

constructor TObjRescisao.create;
begin
  // zere todos numericos
  SALBASE := 0;
  SALMED := 0;
  SALARIO := 0;
  GRATIF := 0;
  DIAS := 0;
  ADIANT := 0;
  SALFAM := 0;
  HORAS := 0;
  VLRHORAS := 0;
  DOMINGOS := 0;
  VLRDOMINGOS := 0;

  FGTS := 0; // entra
  MULTAFGTS := 0;

  FGTSMESANT := 0;

  AVISO_MESES := 0;

  FERIAS := 0;
  FERIASPROP := 0;
  FERIASTERC := 0;
  MMFERIASPROP := 0;

  AVNDZFERIA := 0;
  AVNDZFERIATERC := 0;

  DECIMO := 0;
  NPERDEC := 0;
  ADIANTDEC := 0;
  AVISODEC := 0;
  INSS_DEC := 0;

  IRFONTE := 0;

  NFILHOS := 0;
  DIASDEMI := 0;

  INSS := 0;

  AVISOINDZ := 0;
  SALCONTRIB := 0;
  ISIND := 0;

  ANOSINDZ := 0;
  VL_INDEN := 0;
  SALMESANT := 0;

  SDOSALRESC := 0;
  FGTS_SDO := 0;
  INSS_SDO := 0;
  TERC_SDO := 0;
  SALFAM_SDO := 0;

  SALMED_DEC := 0;
  SALMED_FER := 0;
  SALMED_PRO := 0;
  MMFEAVIZ := 0;
  MMDECAVIZ := 0;

end;

{ TREgServico }

{ TObjAux }

{ constructor TObjAux.create;
  begin
  VALOR := 0;
  SALMED := 0;
  ADIANT := 0;
  FERIAS_PGRC := 0;
  DECIMO_PGRC := 0;

  end;
}
end.
