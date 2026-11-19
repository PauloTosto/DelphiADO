unit fNovofiltroTrab;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Db, NumEdit, StdCtrls, Mask, ComCtrls, Buttons, ExtCtrls, DBctrls, DBGrids,
  funcoes_check, ufuncoes,
  AdoInt, fPadraoOk,
  Data.SqlExpr, Class_Thread, ActiveX,
  funcoes_trab_cliente, funcoes_server,funcoes,
  ntableAdo, funcoes_uti, DBXJSON, funcoes_novoSelecao, Adodb, variants,
  fThreadQueryAdo,
  fAtividade_CltPonto, fThreadAtividade, System.JSON,eventos_finan;

type

  TfrmNovoFiltroTrab = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    dtData1: TDateTimePicker;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    cbTransferencia: TComboBox;
    MaskEdit4: TMaskEdit;
    UpDown1: TUpDown;
    EdValor: TEditNum;
    dsTrabTarefa: TDataSource;
    dsTrabMov: TDataSource;
    dsTrabNoturno: TDataSource;
    dsTrabCad: TDataSource;
    ADOdsPontoTar: TADODataSet;
    ADOdsPontoN: TADODataSet;
    ADOdsCltPonto: TADODataSet;
    adoDiaristasAnterior: TADODataSet;
    adoNoturnoAnterior: TADODataSet;
    dsNoturnoAnterior: TDataSource;
    dsDiaristasAnterior: TDataSource;
    dsAtividade: TDataSource;
    dsprodutividade: TDataSource;
    dsResumo: TDataSource;
    rgProdutividade: TRadioGroup;
    procedure FormCreate(Sender: TOBJECT);
    procedure FormDestroy(Sender: TOBJECT);
    procedure sbConsultaClick(Sender: TOBJECT);
    procedure sbLimpaFiltroClick(Sender: TOBJECT);
    procedure spMontaClick(Sender: TOBJECT);
    procedure sbSaidaClick(Sender: TOBJECT);
    procedure FormClose(Sender: TOBJECT; var Action: TCloseAction);

    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure dtData1Change(Sender: TOBJECT);
    procedure UpDown1Click(Sender: TOBJECT; Button: TUDBtnType);
    procedure rgProdutividadeClick(Sender: TOBJECT);

  private
    oExclua: TStrings;
    procedure reportarFimThread(Sender: TOBJECT);

    procedure MonteGrids;
    procedure tblTrabMovBeforePost(DataSet: TDataSet);
    procedure tblTrabMovAfterPost(DataSet: TDataSet);
    procedure tblTrabMovBeforeDelete(DataSet: TDataSet);
    procedure tblTrabMovAfterDelete(DataSet: TDataSet);

    function ConstruaAdoAtividade(DataSet: TDataSet; adoCriado: TADODataSet)
      : TADODataSet;

    procedure ThreadFinished(Sender: TOBJECT);
  public
    { Public declarations }
    inicio: TDateTime;
    Eclonal: Boolean;
    ofolhaAtual: TAtualizaFolha_Cliente;
    SalMinimo: double;
    oTrabCad, oTrabMov, oTrabNoturno, oTrabTarefa, ocltCad: TADOFiltroEspecial;

    oTrabMovAnterior, oTrabNoturnoAnterior: TADOFiltroEspecial;

    oAtividade, oProdutividade, oResumo: TADOFiltroEspecial;

    // ListaAssociado: TStrings;
    ListaCodigo: TStrings;
    DataSemana: TDateTime;
    oPesquisa: TPesquisa;
    dsPassadoMov: TADODataSet;
    adoGeralMov: TADODataSet;

    adoProduto: TADODataSet;

    adoLista, adoCltcad: TADODataSet;

    adoAtividade, adoSomaAtividade, adoProdutividade, adoatividadePassado,
      adoResumoProdutividade: TADODataSet;

    oThreadProduto: TThreadQueryAdo;

    oThreadEnchaAtividade: TThreadAtividade;

    oThread_AtividadePassado: TThreadPesquisa_Atividade;

    tretthread: Boolean;

    Mudou: Boolean;

    UsaThread: Boolean;

    procedure FiltroMestre(tdata1: TDateTime);
    procedure FiltroTrabMov(DataSet: TDataSet);
    // procedure FiltroTrabMovRapido(DataSet : TDataSet);
    procedure FiltroTrabMovRapidoNovo;

    function InclusaoNoBrowse(DataSet: TDataSet): TADODataSet;
    Function PegDadoFiltro(var oFiltro: TADOFiltroEspecial): TList;

    function AtualizeTotaisCad(tcodcad: String;
      oFiltro: TADOFiltroEspecial): Boolean;
    // Rotinas ADOLISTA
    function ConstruaAdoLista(DataSet: TDataSet): TADODataSet;
    function AdoHoras_Valores(DataSet: TDataSet): integer;
    function AdoHoras_SemanaAnteriorNovo(DataSet: TDataSet): integer;
    function AdoPegAssociadoNovo(tcod: String; tadmi: TDateTime): Boolean;
    function AdoZere_Horas_Valores(DataSet: TDataSet): integer;
    function AdoZere_Horas_ExcetoSemanaAnterior(DataSet: TDataSet): integer;
    procedure AdotblAssocCalcFields(DataSet: TDataSet);

    // function Zere_Horas_Valores(DataSet:TDataSet):integer;
    // function Zere_Horas_ExcetoSemanaAnterior(DataSet:TDataSet):integer;
    // procedure tblAssocCalcFields(DataSet: TDataSet);
    function ConstruaCltCad(DataSet: TDataSet): TADODataSet;

    function RetornePonto(DataSet: TDataSet): TDiaCodigoExt;

  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): Boolean;

  ffuncao_horas = function(DataSet: TDataSet): integer;

const

  SEMANAS_ANT = 28;
  SEMANAS_ANT_2 = 56;

  // TrabCad
  cod_TrabCad = 0;
  Nome_TrabCad = 1;
  Diaria_TrabCad = 2;

  // TrabMov
  Gleba_TrabMov = 0;
  quadra_TrabMov = 1;
  Modelo_TrabMov = 2;
  Servico_TRabMov = 3;
  Dia1_TRabMov = 4;
  Dia2_TRabMov = 5;
  Dia3_TRabMov = 6;
  Dia4_TRabMov = 7;
  Dia5_TRabMov = 8;
  Dia6_TRabMov = 9;
  Dia7_TRabMov = 10;
  ok_trabMov = 11;
  Quant_trabMov = 12;
  Diaria_trabMov = 13;

  // function CloneRecordset(const Data: _Recordset): _Recordset;  funcoes_server
  // function CloneRecordset_ComRecordSet(DestinoRecordset:_Recordset;const Data: _Recordset):Boolean;
var
  frmNovoFiltroTrab: TfrmNovoFiltroTrab;

implementation

uses fNovotrab_Ponto, u_dmadofinan;
{$R *.DFM}

procedure TfrmNovoFiltroTrab.FormCreate(Sender: TOBJECT);
var
  Ano, Mes, Dia: word;
  oCodigo: TCLTCodigo;
  adopadrao: TADODataSet;
begin
  // exclua das operações de insert,update e delete o campo admi..

  UsaThread := false;

  oExclua := TStringList.Create;
  oExclua.Add('ADMI');

  // o adoproduto será chamado atraves de processo concorrente
  adoProduto := TADODataSet.Create(self);

  ListaCodigo := TStringList.Create;
  ofolhaAtual := TAtualizaFolha_Cliente.Create(self);
  ofolhaAtual.diretoriobase := DmAdoFinan.PATH_BASICO;
  ofolhaAtual.Gera_Arquivo;
  ListaCodigo := ofolhaAtual.Enche_TabCodigo();

  inicio := DiaDoPonto(date, _DIADASEMANA);
//  inicio := DiaDoPonto(date, _DIADASEMANA);
  dtData1.date := inicio;
  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
  oPesquisa.width := self.width - 2;
  oPesquisa.Height := self.Height - oPesquisa.Top - 2;

  adoLista := ConstruaAdoLista(nil);




  // ListaAssociado := TStringList.Create;

  oTrabCad := TADOFiltroEspecial.Create(self);

  oTrabMov := TADOFiltroEspecial.Create(self);
  oTrabNoturno := TADOFiltroEspecial.Create(self);
  oTrabTarefa := TADOFiltroEspecial.Create(self);

  oTrabMovAnterior := TADOFiltroEspecial.Create(self);
  oTrabNoturnoAnterior := TADOFiltroEspecial.Create(self);
  oAtividade := TADOFiltroEspecial.Create(self);

  oProdutividade := TADOFiltroEspecial.Create(self);
  oResumo := TADOFiltroEspecial.Create(self);

  adopadrao := TADODataSet.Create(self);
  adopadrao := DevolveQuery
    ('SELECT ID,CODCAD,NOMECAD,SETOR,ADMI,DEMI,PRAZO,SALBASE,OPCAO,AVULSO,MENSALISTA FROM CLTCAD WHERE id = null',
    DmAdoFinan.PATH_TRABALHO, '', adopadrao);

  ConstruaCltCad(adopadrao);

  with oTrabCad do
  begin
    oTable := adoCltcad; // ADOdsCLTCAD;
    oTable.Name := 'TABTRABCAD';
    dsTrabCad.DataSet := oTable;
    // oTable.OnCalcFields := AdotblAssocCalcFields;
  end;

  ADOdsCltPonto := DevolveQuery('SELECT * From CLTPONTO where id = null',
    DmAdoFinan.PATH_TRABALHO, '', ADOdsCltPonto);

  with oTrabMov do
  begin
    oTable := ADOdsCltPonto;
    oTable.Name := 'TABTRABMOV';
    dsTrabMov.DataSet := oTable;
    oTable.BeforePost := tblTrabMovBeforePost;
    oTable.AfterPost := tblTrabMovAfterPost;
    oTable.BeforeDelete := tblTrabMovBeforeDelete;
    oTable.AfterDelete := tblTrabMovAfterDelete;

  end;

  ADOdsPontoN := DevolveQuery('SELECT * From CLTPONTO where id = null',
    DmAdoFinan.PATH_TRABALHO, '', ADOdsPontoN);
  with oTrabNoturno do
  begin
    oTable := ADOdsPontoN;
    oTable.Name := 'TABTRABNOTURNO';
    dsTrabNoturno.DataSet := oTable;
    oTable.BeforePost := tblTrabMovBeforePost;
    oTable.AfterPost := tblTrabMovAfterPost;
    oTable.BeforeDelete := tblTrabMovBeforeDelete;
    oTable.AfterDelete := tblTrabMovAfterDelete;

  end;

  adoDiaristasAnterior := DevolveQuery('SELECT * From CLTPONTO where id = null',
    DmAdoFinan.PATH_TRABALHO, '', adoDiaristasAnterior);

  with oTrabMovAnterior do
  begin
    oTable := adoDiaristasAnterior;
    oTable.Name := 'TABTRABMOVANTERIOR';
    dsDiaristasAnterior.DataSet := oTable;

  end;
  adoNoturnoAnterior := DevolveQuery('SELECT * From CLTPONTO where id = null',
    DmAdoFinan.PATH_TRABALHO, '', adoNoturnoAnterior);

  with oTrabNoturnoAnterior do
  begin
    oTable := adoNoturnoAnterior;
    oTable.Name := 'TABTRABNOTURNOANTERIOR';
    dsNoturnoAnterior.DataSet := oTable;
  end;

  //if UsaThread then
  //begin
    adoAtividade := TADODataSet.Create(self);
    adoAtividade := ConstruaAdoAtividade(oTrabNoturnoAnterior.oTable,
      adoAtividade);
    adoatividadePassado := TADODataSet.Create(self);
    adoatividadePassado := ConstruaAdoAtividade(oTrabNoturnoAnterior.oTable,
      adoatividadePassado);

    adoSomaAtividade := TADODataSet.Create(self);
    adoSomaAtividade := ConstruaAdoAtividade(oTrabNoturnoAnterior.oTable,
      adoSomaAtividade);
    // criação da tabela resumo
    adoResumoProdutividade := TADODataSet.Create(self);
    adoResumoProdutividade.Recordset := nil;
    adoResumoProdutividade.FieldDefs.Clear;
    adoResumoProdutividade.Fields.Clear;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS_EFETIVA';
      DataType := ftBCD;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'DIARIAS';
      DataType := ftBCD;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'Horas_extra';
      DataType := ftBCD;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_REAL';
      DataType := ftBCD;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'TOT_DIAS_EFETIVA';
      DataType := ftBCD;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftdate;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftdate;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIOGRUPO';
      DataType := ftdate;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'FIMGRUPO';
      DataType := ftdate;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'PRODUTIV';
      DataType := ftBCD;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 10;
    end;
    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;

    with adoResumoProdutividade.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    adoResumoProdutividade.CreateDataset;

    with oAtividade do
    begin
      oTable := adoSomaAtividade;
      oTable.Name := 'TABATIVIDADE';
      dsAtividade.DataSet := oTable;
    end;

    adoProdutividade := TADODataSet.Create(self);
    adoProdutividade := TADODataSet.Create(self);
    adoProdutividade := ConstruaAdoAtividade(oTrabNoturnoAnterior.oTable,
      adoProdutividade);
    with oProdutividade do
    begin
      oTable := adoProdutividade;
      oTable.Name := 'TABPRODUTIV';
      dsprodutividade.DataSet := oTable;
    end;

    with oResumo do
    begin
      oTable := adoResumoProdutividade;
      oTable.Name := 'TABRESUMO';
      dsResumo.DataSet := oTable;
    end;

 // end;
  MonteGrids;

end;

procedure TfrmNovoFiltroTrab.FormDestroy(Sender: TOBJECT);
begin
  if UsaThread then
  begin
    if (oThread_AtividadePassado <> nil) then
      if Assigned(oThread_AtividadePassado) then
      begin
        if not oThread_AtividadePassado.Finished then
          oThread_AtividadePassado.WaitFor;
        FreeandNil(oThread_AtividadePassado);
        // end;
      end;
    if (oThreadEnchaAtividade <> nil) then
      if Assigned(oThreadEnchaAtividade) then
      begin

        if not oThreadEnchaAtividade.Finished then
          oThreadEnchaAtividade.WaitFor;
        FreeandNil(oThreadEnchaAtividade);
      end;
    if (oThreadProduto <> nil) then
      if Assigned(oThreadProduto) then
      begin

        if not oThreadProduto.Finished then
          oThreadProduto.WaitFor;
        FreeandNil(oThreadProduto);

      end;

  end;
  oPesquisa.Destroy;
  adoLista.Destroy;
  ListaCodigo.Destroy;
  oTrabCad.Destroy;
  oTrabMov.Destroy;
  oTrabNoturno.Destroy;
  oTrabTarefa.Destroy;

end;

procedure TfrmNovoFiltroTrab.FiltroMestre(tdata1: TDateTime);
var
  datastring, str, strreaj, ttrab: string;
  ind, i: integer;
  tultAtual: TDateTime;
  adocltreaj: TADODataSet;
  fator: integer;
  datastringdetalhe: string;
  // MovRapido : TFiltroMovRapidoThread;
begin
  // dmadotrabnovo.ListaAssociado.Clear;
  adoLista := ConstruaAdoLista(nil);

  with oTrabCad do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  FiltroTrabMovRapidoNovo;

  datastringdetalhe := oPesquisa.Criterio['Geral'].dump;
  if (datastringdetalhe <> '') then
    datastringdetalhe := ' AND ' + datastringdetalhe;

  datastring := oPesquisa.Criterio['Cadastro'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  str := '  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI <= CTOD(''' + formatDateTime('mm/dd/yyyy', dtData1.date + 6) +
    ''') ) ' +

    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) >= ''' + formatDateTime('yyyymmdd',
    dtData1.date) + ''')) ';

  datastring := datastring + str + ' AND EXISTS ' +
    ' (SELECT data, trab FROM cltponto ' +
    ' WHERE        (trab = cltcad.codcad) ' + datastringdetalhe +
    ' AND (data = ctod(''' + formatDateTime('mm/dd/yyyy', dtData1.date) +
    ''')) ) ';


  // dmadotrabnovo.oTrabCad.oTable.OnCalcFields := nil;

  oTrabCad.oTable := DevolveQuery
    ('SElect ID,CODCAD,NOMECAD,GLECAD,SETOR,ADMI,DEMI,PRAZO,SALBASE,OPCAO,AVULSO,MENSALISTA   from cltcad where '
    + datastring + ' order by NOMECAD ', DmAdoFinan.PATH_TRABALHO, '',
    oTrabCad.oTable);

  // dmadotrabnovo.oTrabCad.oTable.OnCalcFields := dmadotrabnovo.tblAssocCalcFields;

  with oTrabCad do
  begin

    oTable.First;
    while not oTable.eof do
    begin
      AdotblAssocCalcFields(oTable);

      with oTrabCad do
        FuncaoSoma(Campos, oTable, false);

      oTable.next;
    end;
  end;

  with oTrabCad do
  begin
    oTable.EnableControls;
  end;

end;

procedure TfrmNovoFiltroTrab.FiltroTrabMov(DataSet: TDataSet);
var
  tmestre: integer;
  treg: Longint;
  i: integer;
  tret: Boolean;

  datastring, str: string;
  retempreita, retnoturno: Boolean;
  // adotabcltponto:TAdoDataset;
  campo: TField;
begin
  oTrabMov.oTable.DisableControls;
  // oTRabNoturno.oTable.DisableControls;
  if ((frmNovoTrab_ponto <> nil) and frmNovoTrab_ponto.Showing) then
  begin
    if (oTrabMov.DbGrid <> nil) then
      if (oTrabMov.DbGrid.SelectedRows <> nil) then
      begin
        try
          // if (oTrabMov.DbGrid.Enabled) then
          if Assigned(oTrabMov.DbGrid.SelectedRows) and
            (oTrabMov.DbGrid.SelectedRows.Count > 0) then
            oTrabMov.DbGrid.SelectedRows.Clear;
        except
        end;
      end;
    if (oTrabNoturno.DbGrid <> nil) then
      if (oTrabNoturno.DbGrid.SelectedRows <> nil) then
        try
          if Assigned(oTrabNoturno.DbGrid.SelectedRows) and
            (oTrabNoturno.DbGrid.SelectedRows.Count > 0) then
            oTrabNoturno.DbGrid.SelectedRows.Clear;
        except
        end;
    if (oTrabMovAnterior.DbGrid <> nil) then

      if (oTrabMovAnterior.DbGrid.SelectedRows <> nil) then
        try
          if Assigned(oTrabMovAnterior.DbGrid.SelectedRows) and
            (oTrabMovAnterior.DbGrid.SelectedRows.Count > 0) then
            oTrabMovAnterior.DbGrid.SelectedRows.Clear;
        except
        end;
    if (oTrabNoturnoAnterior.DbGrid <> nil) then

      if (oTrabNoturnoAnterior.DbGrid.SelectedRows <> nil) then
        try
          if Assigned(oTrabNoturnoAnterior.DbGrid.SelectedRows) and
            (oTrabNoturnoAnterior.DbGrid.SelectedRows.Count > 0) then
            oTrabNoturnoAnterior.DbGrid.SelectedRows.Clear;
        except
        end;

  end;
  datastring := oPesquisa.Criterio['Geral'].dumpAdoFilter;
  if (datastring <> '') then
  begin

    datastring := datastring + ' AND ';

  end;
  str := '( TRAB = ' + QuotedStr(TAdoTable(DataSet).fieldbyname('CODCAD')
    .asString) + ' ) ' + ' AND (DATA = #' + formatDateTime('dd/mm/yyyy',
    dtData1.date) + '#) ';

  oTrabMov.oTable.Filter := datastring + str;
  oTrabMov.oTable.Filtered := true;

  with oTrabMov do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := tblModeloCodGetText;
    end;
    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin
      campo.OnGetText := tblServicoCodSerGetText;
    end;
  end;
  oTrabNoturno.oTable.Filter := datastring + str;
  oTrabNoturno.oTable.Filtered := true;

  with oTrabNoturno do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
      campo.OnGetText := tblModeloCodGetText;
    campo := oTable.FindField('CODSER');
    if campo <> nil then
      campo.OnGetText := tblServicoCodSerGetText;
  end;

  str := '( TRAB = ' + QuotedStr(TAdoTable(DataSet).fieldbyname('CODCAD')
    .asString) + ' ) ';

  oTrabMovAnterior.oTable.Filter := datastring + str;
  oTrabMovAnterior.oTable.Filtered := true;
  oTrabMovAnterior.oTable.Sort := 'DATA DESC';
  with oTrabMovAnterior do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
      campo.OnGetText := tblModeloCodGetText;
    campo := oTable.FindField('CODSER');
    if campo <> nil then
      campo.OnGetText := tblServicoCodSerGetText;
  end;

  oTrabNoturnoAnterior.oTable.Filter := datastring + str;
  oTrabNoturnoAnterior.oTable.Filtered := true;
  oTrabNoturnoAnterior.oTable.Sort := 'DATA DESC';
  with oTrabNoturnoAnterior do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
      campo.OnGetText := tblModeloCodGetText;
    campo := oTable.FindField('CODSER');
    if campo <> nil then
      campo.OnGetText := tblServicoCodSerGetText;
  end;

  adoGeralMov.Filtered := false;

  oTrabMov.oTable.EnableControls;
  if ((frmNovoTrab_ponto <> nil) and frmNovoTrab_ponto.Showing) then
    if (UsaThread) and (frmNovoTrab_ponto.tsProdutividade <> nil) then
    begin
      frmNovoTrab_ponto.tsProdutividade.TabVisible := true;
      if (frmNovoTrab_ponto.PgGeral.TabIndex = 3) then
      begin
        frmNovoTrab_ponto.sbProdutividade.Click;
        Mudou := false;
        Screen.Cursor := crDefault;
      end;
    end;
    {else
    begin
     if (frmNovoTrab_ponto <> nil)  then
         if (frmNovoTrab_ponto.tsProdutividade <> nil)  then
             frmNovoTrab_ponto.tsProdutividade.TabVisible := false;
    end;}
  // oTrabTarefa.oTable.EnableControls;

end;

procedure TfrmNovoFiltroTrab.FiltroTrabMovRapidoNovo;
var
  i: integer;
  tret: Boolean;
  PegDados: Boolean;
  datastring, str, ttrab, str_longoperiodo: string;
  DiaCodigo: TDiaCodigoExt;
begin

  if UsaThread and (oThreadEnchaAtividade <> nil) then
    if Assigned(oThreadEnchaAtividade) then
    begin

      if not oThreadEnchaAtividade.Finished then
        oThreadEnchaAtividade.WaitFor;
      FreeandNil(oThreadEnchaAtividade);
    end;

  adoGeralMov := TADODataSet.Create(self);
  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  str := ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
    dtData1.date - SEMANAS_ANT) + ''')) AND ' + ' (DATA <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', dtData1.date + 6) + ''')) ORDER BY TRAB,DATA';

  datastring := datastring + str;
  adoGeralMov := DevolveQuery
    ('SElect cltponto.id, data, cltponto.setor, fazmov, trab, tipomov, num_mod, codser,'
    + ' quant, semana, valor, bl, ok, diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini,'
    + ' dta_fim, obs, noturno,cltponto.nreg as nreg ,cltcad.admi as admi from cltponto,cltcad where (trab = cltcad.CODCAD) AND '
    + datastring, DmAdoFinan.PATH_TRABALHO, 'IP2', adoGeralMov);

  while not adoGeralMov.eof do
  begin
    ttrab := adoGeralMov.fieldbyname('TRAB').asString;
    while not adoGeralMov.eof and
      (ttrab = adoGeralMov.fieldbyname('TRAB').asString) do
    begin
      if (adoGeralMov.fieldbyname('DATA').AsDateTime >= dtData1.date) then
        AdoHoras_Valores(adoGeralMov)
      else if (adoGeralMov.fieldbyname('DATA').AsDateTime = (dtData1.date - 7))
      then
        AdoHoras_SemanaAnteriorNovo(adoGeralMov);
      adoGeralMov.next;
    end;
  end;
  /// /   alterações para novo tipo de processamento

  // carrega o trabmov e o otrabnoturno logo de inicio ...

  // adoGeralMov.Filtered := true;

  adoGeralMov.Filter := ' (TIPOMOV = ' + QuotedStr('D') +
    ') AND (NOTURNO = null)  ';
  // + ' AND (DATA = #' + formatDateTime('dd/mm/yyyy',
  // dtData1.date) + '#) ';
  adoGeralMov.Filtered := true;

  oTrabMov.oTable.Recordset := CloneRecordSet(adoGeralMov.Recordset);

  adoGeralMov.Filter := ' (TIPOMOV = ' + QuotedStr('D') +
    ') AND (NOTURNO = null)  ' + ' AND (DATA < #' + formatDateTime('dd/mm/yyyy',
    dtData1.date) + '#) ';
  adoGeralMov.Filtered := true;
  oTrabMovAnterior.oTable.Recordset := CloneRecordSet(adoGeralMov.Recordset);

  adoGeralMov.Filtered := false;

  adoGeralMov.Filter := ' (TIPOMOV = ''D'')  AND (NOTURNO = ''X'') ';
  adoGeralMov.Filtered := true;

  oTrabNoturno.oTable.Recordset := CloneRecordSet(adoGeralMov.Recordset);

  adoGeralMov.Filter := ' (TIPOMOV = ''D'')  AND (NOTURNO = ''X'') ' +
    ' AND (DATA < #' + formatDateTime('dd/mm/yyyy', dtData1.date) + '#) ';

  oTrabNoturnoAnterior.oTable.Recordset :=
    CloneRecordSet(adoGeralMov.Recordset);

  adoGeralMov.Filtered := false;
  adoGeralMov.First;

  // atividade aTual  primeiras 5 semanas
  if (UsaThread) then
  begin
    if (oThreadEnchaAtividade <> nil) then
      if Assigned(oThreadEnchaAtividade) then
      begin
        if not oThreadEnchaAtividade.Finished then
          oThreadEnchaAtividade.WaitFor;
        FreeandNil(oThreadEnchaAtividade);
      end;

    adoAtividade := TADODataSet.Create(self);
    adoAtividade := ConstruaAdoAtividade(adoGeralMov, adoAtividade);

    oThreadEnchaAtividade := TThreadAtividade.Create(true, adoGeralMov,
      adoAtividade, ListaCodigo);
    // oThreadEnchaAtividade.OnTerminate := ThreadFinished;
    oThreadEnchaAtividade.Start;

    // Atividade Passado
    if (oThread_AtividadePassado <> nil) then
      if Assigned(oThread_AtividadePassado) then
      begin
        if not oThread_AtividadePassado.Finished then
          oThread_AtividadePassado.WaitFor;

        FreeandNil(oThread_AtividadePassado);
        { if not oThread_AtividadePassado.terminou then
          begin
          //  oThread_AtividadePassado.Terminate;
          oThread_AtividadePassado.WaitFor;
          end; }
      end;
    adoatividadePassado := ConstruaAdoAtividade(adoGeralMov,
      adoatividadePassado);
    // pesquisa periodo do ponto anterior 8 semanas antes das ultimas 5 semanas
    str := ' (DATA >= CTOD(''' + formatDateTime('mm/dd/yyyy',
      dtData1.date - (SEMANAS_ANT + 7 + SEMANAS_ANT_2)) + ''')) AND ' +
      ' (DATA <= CTOD(''' + formatDateTime('mm/dd/yyyy', -(SEMANAS_ANT + 7)) +
      ''')) ORDER BY TRAB,DATA';

    // datastring := datastring + str;
    str_longoperiodo :=
      'SElect  data, cltponto.setor, fazmov, trab, tipomov, num_mod, codser,' +
      ' quant, semana, valor, bl, ok, diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini,'
      + ' dta_fim, noturno from cltponto where ' + str;

    oThread_AtividadePassado := TThreadPesquisa_Atividade.Create(true,
      str_longoperiodo, DmAdoFinan.SERVIDOR_IP, DmAdoFinan.UD_SERVER,
      DmAdoFinan.PATH_TRABALHO, adoAtividade, ListaCodigo);
    // oThread_AtividadePassado.OnTerminate := ThreadFinished;
    oThread_AtividadePassado.Start;

  end;
  adoGeralMov.First;

end;

procedure TfrmNovoFiltroTrab.sbConsultaClick(Sender: TOBJECT);
var
  i, ind: integer;

  tret: Boolean;
  tlit: string;
  str: string;
  velhoCursor: TCursor;
begin

  Mudou := false;
//  rgProdutividade.Enabled := false;
  if (Screen.Cursor = crHourGlass) then
    Screen.Cursor := crDefault;

  velhoCursor := Screen.Cursor;

  Screen.Cursor := crHourGlass;

  SalMinimo := ofolhaAtual.Valor_SalMin(dtData1.DateTime + 6);
  DataSemana := dtData1.DateTime;

  oTrabCad.oTable.DisableControls;
  oTrabMov.oTable.DisableControls;
  oTrabNoturno.oTable.DisableControls;

  oTrabCad.oTable.AfterScroll := nil;

  FiltroMestre(dtData1.date);

  oTrabCad.oTable.AfterScroll := FiltroTrabMov;
  if oTrabCad.oTable.RecordCount > 0 then
    oTrabCad.oTable.First;

  // oTrabCad.oTable.EnableControls;

  // oTrabTarefa.oTable.EnableControls;

  // as alteracoes que fa'co na oTable nao se refletem na dsassovMOV?
  dsTrabMov.DataSet.EnableControls;
  dsTrabNoturno.DataSet.EnableControls;
  dsTrabCad.DataSet.EnableControls;

  oTrabMov.oTable.EnableControls;
  oTrabNoturno.oTable.EnableControls;




  str := ' (DATAE >= CTOD(''' + formatDateTime('mm/dd/yyyy',
    dtData1.date - SEMANAS_ANT) + ''')) AND ' + ' (DATAE <= CTOD(''' +
    formatDateTime('mm/dd/yyyy', dtData1.date + 15) + ''')) ';

  if UsaThread then
  begin
    // o adoproduto tem que estar criado...
    if (oThreadProduto <> nil) then
    begin
      if Assigned(oThreadProduto) then
      begin
        if not oThreadProduto.Finished then
          oThreadProduto.WaitFor;
        FreeandNil(oThreadProduto);
      end;
    end;
    oThreadProduto := TThreadQueryAdo.Create(true,
      'SELECT QUA,DATAE ,NQUANT,PROD FROM PRODUTO WHERE ' + str,
      DmAdoFinan.SERVIDOR_IP, DmAdoFinan.UD_SERVER, DmAdoFinan.PATH_TRABALHO,
      adoProduto);
    // adoProduto := DevolveQuery('SELECT QUA,DATAE ,NQUANT FROM PRODUTO WHERE ' +
    // str, DmAdoFinan.PATH_TRABALHO, '', adoProduto);

    // oThreadProduto.OnTerminate := reportarFimThread;
    // oThreadProduto.OnTerminate := ThreadFinished;
    oThreadProduto.Start;

  end;

  Screen.Cursor := velhoCursor;
  if frmNovoTrab_ponto <> nil then
  begin
    frmNovoTrab_ponto.recomece := true;
  end;
  _OpenWindow(TFrmNovoTrab_Ponto, frmNovoTrab_ponto);

end;

procedure TfrmNovoFiltroTrab.MonteGrids;
var
  campo: TField;
  i: integer;
begin

  with oTrabCad do
  begin
    Campos.Clear;
    Campos.AddValores('CODCAD', 'Codigo', 6, false, 0);
    Campos.AddValores('NOMECAD', 'Nome Trabalhador', 45, false, 0);
    Campos.AddValores('GLECAD', 'C.R.', 6, false, 0);
    Campos.AddValores('DIARIAS', 'Diarias', 8, true, 0);
    Campos.AddValores('HORAS50', 'H 50', 6, true, 0);
    Campos.AddValores('HORAS100', 'H Dom', 6, true, 0);
    Campos.AddValores('HORASFE', 'H Fer.', 6, true, 0);
    Campos.AddValores('DiariasN', 'DiariasN', 6, true, 0);
    Campos.AddValores('VALOREMP', 'Tarefas', 7, true, 0);

    Campos.AddValores('CRITICA', 'Critica', 20, false, 0);

  end;

  with oTrabMov do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := tblModeloCodGetText;
    end;

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin

      campo.OnGetText := tblServicoCodSerGetText;
    end;


    // if oTable.active = false then oTable.Active := true;

    Campos.Clear;

    Campos.Add('FAZMOV');
    Campos.Cabecalho[Campos.Count - 1] := 'Centro';

    Campos.Add('BL');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.Tamanho[Campos.Count - 1] := 25;
    Campos.Add('DIA1');
    Campos.Cabecalho[Campos.Count - 1] := 'Qui';

    Campos.Add('DIA2');
    Campos.Cabecalho[Campos.Count - 1] := 'Sex';

    Campos.Add('DIA3');
    Campos.Cabecalho[Campos.Count - 1] := 'Sab';

    Campos.Add('DIA4');
    Campos.Cabecalho[Campos.Count - 1] := 'Dom';

    Campos.Add('DIA5');
    Campos.Cabecalho[Campos.Count - 1] := 'Seg';

    Campos.Add('DIA6');
    Campos.Cabecalho[Campos.Count - 1] := 'Ter';

    Campos.Add('DIA7');
    Campos.Cabecalho[Campos.Count - 1] := 'Qua';
    Campos.Add('OK');
    Campos.Cabecalho[Campos.Count - 1] := 'Ok';

    Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    Campos.AddValores('DIARIA', 'Grat+', 12, false, 0);

  end;

  with oTrabNoturno do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := tblModeloCodGetText;
      // campo.Size := 20;
    end;

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin

      campo.OnGetText := tblServicoCodSerGetText;
      // campo.Size := 25;
    end;

    Campos.Clear;

    Campos.Add('FAZMOV');
    Campos.Cabecalho[Campos.Count - 1] := 'Centro';

    Campos.Add('BL');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 15;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.Tamanho[Campos.Count - 1] := 25;
    Campos.Add('DIA1');
    Campos.Cabecalho[Campos.Count - 1] := 'Qui';

    Campos.Add('DIA2');
    Campos.Cabecalho[Campos.Count - 1] := 'Sex';

    Campos.Add('DIA3');
    Campos.Cabecalho[Campos.Count - 1] := 'Sab';

    Campos.Add('DIA4');
    Campos.Cabecalho[Campos.Count - 1] := 'Dom';

    Campos.Add('DIA5');
    Campos.Cabecalho[Campos.Count - 1] := 'Seg';

    Campos.Add('DIA6');
    Campos.Cabecalho[Campos.Count - 1] := 'Ter';

    Campos.Add('DIA7');
    Campos.Cabecalho[Campos.Count - 1] := 'Qua';
    Campos.Add('OK');
    Campos.Cabecalho[Campos.Count - 1] := 'Ok';

    Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    Campos.AddValores('DIARIA', 'Grat+', 12, false, 0);

  end;

  with oTrabMovAnterior do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := tblModeloCodGetText;
    end;

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin

      campo.OnGetText := tblServicoCodSerGetText;
    end;


    // if oTable.active = false then oTable.Active := true;

    Campos.Clear;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Semana';

    Campos.Add('FAZMOV');
    Campos.Cabecalho[Campos.Count - 1] := 'Centro';

    Campos.Add('BL');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.Tamanho[Campos.Count - 1] := 25;
    Campos.Add('DIA1');
    Campos.Cabecalho[Campos.Count - 1] := 'Qui';

    Campos.Add('DIA2');
    Campos.Cabecalho[Campos.Count - 1] := 'Sex';

    Campos.Add('DIA3');
    Campos.Cabecalho[Campos.Count - 1] := 'Sab';

    Campos.Add('DIA4');
    Campos.Cabecalho[Campos.Count - 1] := 'Dom';

    Campos.Add('DIA5');
    Campos.Cabecalho[Campos.Count - 1] := 'Seg';

    Campos.Add('DIA6');
    Campos.Cabecalho[Campos.Count - 1] := 'Ter';

    Campos.Add('DIA7');
    Campos.Cabecalho[Campos.Count - 1] := 'Qua';

    Campos.Add('OK');
    Campos.Cabecalho[Campos.Count - 1] := 'Ok';

    Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    Campos.AddValores('DIARIA', 'Grat+', 12, false, 0);

  end;
  with oTrabNoturnoAnterior do
  begin
    campo := oTable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := tblModeloCodGetText;
    end;

    campo := oTable.FindField('CODSER');
    if campo <> nil then
    begin

      campo.OnGetText := tblServicoCodSerGetText;
    end;


    // if oTable.active = false then oTable.Active := true;

    Campos.Clear;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Semana';

    Campos.Add('FAZMOV');
    Campos.Cabecalho[Campos.Count - 1] := 'Centro';

    Campos.Add('BL');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

    Campos.Add('NUM_MOD');
    Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
    Campos.Tamanho[Campos.Count - 1] := 25;

    Campos.Add('CODSER');
    Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
    Campos.Tamanho[Campos.Count - 1] := 25;
    Campos.Add('DIA1');
    Campos.Cabecalho[Campos.Count - 1] := 'Qui';

    Campos.Add('DIA2');
    Campos.Cabecalho[Campos.Count - 1] := 'Sex';

    Campos.Add('DIA3');
    Campos.Cabecalho[Campos.Count - 1] := 'Sab';

    Campos.Add('DIA4');
    Campos.Cabecalho[Campos.Count - 1] := 'Dom';

    Campos.Add('DIA5');
    Campos.Cabecalho[Campos.Count - 1] := 'Seg';

    Campos.Add('DIA6');
    Campos.Cabecalho[Campos.Count - 1] := 'Ter';

    Campos.Add('DIA7');
    Campos.Cabecalho[Campos.Count - 1] := 'Qua';

    Campos.Add('OK');
    Campos.Cabecalho[Campos.Count - 1] := 'Ok';

    Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    Campos.AddValores('DIARIA', 'Grat+', 12, false, 0);

  end;
  //if UsaThread then
  //begin
    with oAtividade do
    begin
      campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin
        campo.OnGetText := tblModeloCodGetText;
      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin

        campo.OnGetText := tblServicoCodSerGetText;
      end;


      // if oTable.active = false then oTable.Active := true;

      Campos.Clear;

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
      Campos.Tamanho[Campos.Count - 1] := 18;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.Tamanho[Campos.Count - 1] := 30;

      Campos.AddValores('UNID', 'Unidade', 8, false, 0);

      Campos.Add('FAZMOV');
      Campos.Cabecalho[Campos.Count - 1] := 'Centro';

      Campos.Add('BL');
      Campos.Cabecalho[Campos.Count - 1] := 'Bloco';

      Campos.AddValores('OK', 'Ok', 2, false, 0);

      Campos.AddValores('QUANT_REAL', 'Quant.', 7, false, 0);
      Campos.AddValores('TOT_DIAS_EFETIVA', 'Dias', 8, false, 0);
      Campos.AddValores('PRODUTIV', 'Produtiv.', 7, false, 0);
      Campos.Add('INICIOGRUPO');
      Campos.Cabecalho[Campos.Count - 1] := 'INICIO';

      Campos.Add('FIMGRUPO');
      Campos.Cabecalho[Campos.Count - 1] := 'FIM  ';
      Campos.AddValores('PERC_TRAB', '%Trab', 6, false, 0);

      Campos.Add('INICIO');
      Campos.Cabecalho[Campos.Count - 1] := 'INICIO TRAB';

      Campos.Add('FIM');
      Campos.Cabecalho[Campos.Count - 1] := 'FIM TRAB';

      Campos.AddValores('DIARIAS', 'Horas', 6, false, 0);

      Campos.AddValores('HORAS_EXTRA', 'Extras', 5, false, 0);

      Campos.AddValores('HORAS_EFETIVA', 'Efetivas', 6, false, 0);

      Campos.AddValores('OUTROS', 'Outros Trabalhadores', 30, false, 0);



      // Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    end;

    with oProdutividade do
    begin
      campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin
        campo.OnGetText := tblModeloCodGetText;
      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin

        campo.OnGetText := tblServicoCodSerGetText;
      end;


      // if oTable.active = false then oTable.Active := true;

      Campos.Clear;

      Campos.Add('INICIO');
      Campos.Cabecalho[Campos.Count - 1] := 'INICIO';

      Campos.Add('FIM');
      Campos.Cabecalho[Campos.Count - 1] := 'FIM';

      Campos.Add('FAZMOV');
      Campos.Cabecalho[Campos.Count - 1] := 'Centro';

      Campos.Add('BL');
      Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
      Campos.Tamanho[Campos.Count - 1] := 20;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.Tamanho[Campos.Count - 1] := 25;

      Campos.AddValores('HORAS_EFETIVA', 'HEfetivas', 8, false, 0);

      Campos.AddValores('QUANT', ' Quant.', 8, false, 0);

      // Campos.AddValores('QUANT', 'Quant.', 12, false, 0);

    end;

    with oResumo do
    begin

      Campos.Clear;

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
      Campos.Tamanho[Campos.Count - 1] := 18;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.Tamanho[Campos.Count - 1] := 30;

      Campos.AddValores('UNID', 'Unidade', 8, false, 0);

      Campos.AddValores('QUANT_REAL', 'Quant.', 7, false, 0);
      Campos.AddValores('TOT_DIAS_EFETIVA', 'Dias', 8, false, 0);
      Campos.AddValores('PRODUTIV', 'Produtiv.', 7, false, 0);

    end;

 // end;
end;

procedure TfrmNovoFiltroTrab.tblServicoCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: integer;
begin

  Text := (Sender as TStringField).Value + ' ' +
    ServicoDesc((Sender as TStringField).Value)
end;

procedure TfrmNovoFiltroTrab.tblTrabMovAfterDelete(DataSet: TDataSet);
var
  oFiltro: TADOFiltroEspecial;
begin
  //
  // atualização
  if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabMov') then
    oFiltro := oTrabMov
  else if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabNoturno') then
    oFiltro := oTrabNoturno
  else

    if UPPERCASE(DataSet.Name) = UPPERCASE('TabTrabTarefa') then
    oFiltro := oTrabTarefa
  else
    exit;
  // Verificar

  AtualizeTotaisCad('', oFiltro);
  oFiltro.DbGrid.SetFocus;

end;

procedure TfrmNovoFiltroTrab.tblTrabMovAfterPost(DataSet: TDataSet);

var
  oFiltro: TADOFiltroEspecial;
begin
  with DataSet as TADODataSet do
  begin

    if Name = UPPERCASE('TabTrabMov') then
      oFiltro := oTrabMov
    else if Name = UPPERCASE('TabTrabNoturno') then
      oFiltro := oTrabNoturno
    else

      if Name = UPPERCASE('TabTrabTarefa') then
      oFiltro := oTrabTarefa
    else
      exit;

  end;
  AtualizeTotaisCad('', oFiltro);

end;

procedure TfrmNovoFiltroTrab.tblTrabMovBeforeDelete(DataSet: TDataSet);
var
  str, nometabela: string;
  tid: string;

begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    DataSet.Cancel;
    Abort;
    exit;
  end;
  // if UPPERCASE(DataSet.Name) = 'TABTRABCAD' then
  // nometabela := 'CLTCAD.DBF'
  // else
  nometabela := 'CLTPONTO.DBF';
  try
    tid := DataSet.fieldbyname('ID').asString;
    // GenericoAdoEdite(str, DmAdoFinan.PATH_TRABALHO);
    if UsaThread then
    begin
      if (oThreadEnchaAtividade <> nil) then
        if Assigned(oThreadEnchaAtividade) then
        begin
          if not oThreadEnchaAtividade.Finished then
            oThreadEnchaAtividade.WaitFor;
          FreeandNil(oThreadEnchaAtividade);
        end;

      adoAtividade.Filter := 'ID = ' + tid;
      adoAtividade.Filtered := true;
      if not adoAtividade.eof then
        adoAtividade.Delete;
    end;
  except
    ShowMessage('Problemas ao deletar :' + nometabela)
  end;
  DeleteRegistro(DataSet, DmAdoFinan.PATH_TRABALHO, nometabela);
  Mudou := true;
end;

procedure TfrmNovoFiltroTrab.tblTrabMovBeforePost(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegAssoc;
  str: string;
  nometabela: string;
  tid, tnreg: integer;
  arrayjson: TJSonArray;
  i: integer;
  DiaCodigo: TDiaCodigoExt;
begin
  with DataSet do
  begin
    if (trim(fieldbyname('CODSER').asString) = '') or (trim(fieldbyname('FAZMOV').asString) ='') or
      (fieldbyname('NUM_MOD').asString = '') then
    begin
      ShowMessage('Dados Incompletos');
      Abort;
      exit;
    end;

    if (UPPERCASE(Name) = 'TABTRABMOV') or (UPPERCASE(Name) = 'TABTRABNOTURNO')
    then
    begin
      if (trim(fieldbyname('DIA1').AsString) = '') and (trim(fieldbyname('DIA2').AsString) = '') and
        (trim(fieldbyname('DIA3').AsString) = '') and (trim(fieldbyname('DIA4').AsString) = '') and
        (trim(fieldbyname('DIA5').AsString) = '') and (trim(fieldbyname('DIA6').AsString) = '') and
        (trim(fieldbyname('DIA7').AsString) = '') and (fieldbyname('QUANT').asFloat = 0) then
      begin
        ShowMessage('Dados Incompletos');
        Abort;
        exit;
      end;
    end;
    if UPPERCASE(Name) = 'TABTRABNOTURNO' then
    begin
      if ((fieldbyname('NOTURNO').isNull) or
        (trim(fieldbyname('NOTURNO').asString) = '')) then
      begin
        fieldbyname('NOTURNO').asString := 'X';
      end;
    end;

    if UPPERCASE(Name) = 'TABTRABTAREFA' then
    begin
      if (fieldbyname('VALOR').AsFloat = 0) then
      begin
        ShowMessage('Dados Incompletos');
        Abort;
        exit;
      end;
    end;

  end;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  // pegue
  // if UPPERCASE(DataSet.Name) = 'TABTRABCAD' then
  // nometabela := 'CLTCAD.DBF'
  // else
  nometabela := 'CLTPONTO.DBF';
    with DataSet do
      begin

   fieldbyname('DATA').AsDateTime := trunc(DataSemana);
   fieldbyname('SETOR').asString :=
           SetorAtual_PelaData(FieldbyName('FAZMOV').asString,FieldbyName('DATA').asDateTime);

      end;
  if DataSet.State in [dsInsert] then
  begin
    try
      // nometabela := copy(UPPERCASE(DataSet.Name),1);
      // tid := 1;

      tnreg := 1;
      str := 'Select MAX(NREG)  from CLTPONTO';
      arrayjson := GenericoPesquisaCampo(str, DmAdoFinan.PATH_TRABALHO);
      if (arrayjson.Size > 0) then
      begin
        // tid := strtoint(arrayjson.Get(0).Value) + 1;
        if (arrayjson.Get(0).Value <> '') then
        begin
          try
            tnreg := strtoint(arrayjson.Get(0).Value) + 1;
          except
          end;
        end;
      end;
      if tnreg <> 0 then
        with DataSet do
          fieldbyname('NREG').asInteger := tnreg;
      // if tid <> 0 then
      // with DataSet do
      // FieldByName('ID').asInteger := tid;
      with DataSet do
      begin
        fieldbyname('TRAB').asString := oTrabCad.oTable.fieldbyname
          ('CODCAD').asString;
        if ((UPPERCASE(Name) = 'TABTRABMOV') or
          (UPPERCASE(Name) = 'TABTRABNOTURNO')) then
          fieldbyname('TIPOMOV').asString := 'D'
        else if UPPERCASE(Name) = 'TABTRABTAREFA' then
          fieldbyname('TIPOMOV').asString := 'E'
        else
          ShowMessage('Erro no Tipomov');

        //fieldbyname('SETOR').asString :=
          // SetorAtual_PelaData(FieldbyName('FAZMOV').asString,FieldbyName('DATA').asDateTime);
      end;
    except
      DataSet.Cancel;
      Abort;
    end;
  end;

  if (UsaThread and (oThreadEnchaAtividade <> nil)) then
    if Assigned(oThreadEnchaAtividade) then
    begin
      if not oThreadEnchaAtividade.Finished then
        oThreadEnchaAtividade.WaitFor;
      FreeandNil(oThreadEnchaAtividade);
    end;

  if (DataSet is TCustomADODataSet) then
  begin
    str := '';
    if DataSet.State in [dsInsert] then
    begin
      Mudou := true;
      GraveRegistro(DataSet, DmAdoFinan.PATH_TRABALHO, nometabela, oExclua);
      if UsaThread then
      begin
        adoAtividade.Filter := '';
        adoAtividade.Filtered := false;
        try

          adoAtividade.Insert;
          for i := 0 to DataSet.FieldCount - 1 do
          begin

            if (adoAtividade.Fields.FindField(DataSet.Fields[i].DisplayName)
              <> nil) then
            begin
              if (adoAtividade.Fields[i].DataType = ftstring) then
                adoAtividade.fieldbyname(adoAtividade.Fields[i].DisplayName)
                  .asString := DataSet.fieldbyname
                  (DataSet.Fields[i].DisplayName).asString
              else
                adoAtividade.fieldbyname(adoAtividade.Fields[i].DisplayName)
                  .Value := DataSet.fieldbyname
                  (DataSet.Fields[i].DisplayName).Value;

            end;
          end;
          adoAtividade.Post;
          DiaCodigo := RetornePonto(adoAtividade);
          adoAtividade.Edit;
          if DiaCodigo.inicio <> 0 then
            adoAtividade.fieldbyname('INICIO').AsDateTime := DiaCodigo.inicio;
          if DiaCodigo.Fim <> 0 then
            adoAtividade.fieldbyname('FIM').AsDateTime := DiaCodigo.Fim;

          adoAtividade.fieldbyname('DIARIAS').AsFloat := DiaCodigo.Diarias;
          adoAtividade.fieldbyname('Horas_extra').AsFloat := DiaCodigo.HorasFe +
            DiaCodigo.Horas50;
          adoAtividade.fieldbyname('Horas_Efetiva').AsFloat :=
            DiaCodigo.Horas_Efetivas;
          adoAtividade.Post;
        except
          ShowMessage('Erro');
        end;
      end;
    end
    else if DataSet.State in [dsEdit] then
    begin
      Mudou := true;
      GraveRegistro(DataSet, DmAdoFinan.PATH_TRABALHO, nometabela, oExclua);
      if UsaThread then
      begin
        adoAtividade.Filter := 'ID = ' + DataSet.fieldbyname('ID').asString;
        adoAtividade.Filtered := true;
        if adoAtividade.RecordCount > 0 then
        begin
          adoAtividade.Edit;
          for i := 0 to DataSet.FieldCount - 1 do
          begin
            if (adoAtividade.Fields.FindField(DataSet.Fields[i].DisplayName)
              <> nil) then
            begin
              if (adoAtividade.Fields[i].DataType = ftstring) then
                adoAtividade.fieldbyname(adoAtividade.Fields[i].DisplayName)
                  .asString := DataSet.fieldbyname
                  (DataSet.Fields[i].DisplayName).asString
              else
                adoAtividade.fieldbyname(adoAtividade.Fields[i].DisplayName)
                  .Value := DataSet.fieldbyname
                  (DataSet.Fields[i].DisplayName).Value;

            end;

          end;
          DiaCodigo := RetornePonto(adoAtividade);
          if DiaCodigo.inicio <> 0 then
            adoAtividade.fieldbyname('INICIO').AsDateTime := DiaCodigo.inicio;
          if DiaCodigo.Fim <> 0 then
            adoAtividade.fieldbyname('FIM').AsDateTime := DiaCodigo.Fim;

          adoAtividade.fieldbyname('DIARIAS').AsFloat := DiaCodigo.Diarias;
          adoAtividade.fieldbyname('Horas_extra').AsFloat := DiaCodigo.HorasFe +
            DiaCodigo.Horas50;
          adoAtividade.fieldbyname('Horas_Efetiva').AsFloat :=
            DiaCodigo.Horas_Efetivas;
          adoAtividade.Post;
        end;
        adoAtividade.Filter := '';
      end;
    end;

  end;

end;

procedure TfrmNovoFiltroTrab.ThreadFinished(Sender: TOBJECT);
begin
  // TThread(Sender) := nil;
end;

{
  DiaCodigo := RetornePonto(adoAtividade);
  adoAtividade.FieldByName('DIARIAS').AsFloat := diacodigo.Diarias;
  adoAtividade.FieldByName('Horas_extra').AsFloat := diacodigo.HorasFe+diacodigo.Horas50;
  adoAtividade.FieldByName('Horas_Efetivas').AsFloat := diacodigo.Horas_Efetivas;
  adoAtividade.Post;


}

procedure TfrmNovoFiltroTrab.tblModeloCodGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
var
  i: integer;
begin

  Text := (Sender as TStringField).Value + ' ' +
    ModeloDesc((Sender as TStringField).Value)
end;

function ExisteForm(lClass: TFormClass; var fm_Var): Boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

end;

procedure TfrmNovoFiltroTrab.sbLimpaFiltroClick(Sender: TOBJECT);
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
          TWinControl(oEdite[i, j]).visible := false;
        end;
  end;

  with oPesquisa.Pagina['Cadastro'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).Parent := self;
          TWinControl(oEdite[i, j]).visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TfrmNovoFiltroTrab.spMontaClick(Sender: TOBJECT);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin
  if oPesquisa.Pagina['Geral'] <> nil then
    exit;

  oPesquisa.linhas.Clear;
  oPesquisa.linhas.Add('CODCAD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Codigo Trab.:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;;

  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa(Setor):';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

  oPesquisa.NovaPagina('Cadastro');
  oPesquisa.Pagina['Cadastro'].Caption := '&1) Cadastro';

  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('VALOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Valor:';
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @AdoCompareValor;
  // está no dmFinanc
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := CBValor;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 1] := EdValor;

  oPesquisa.linhas.Add('CLTPONTO.SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa(Setor):';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('FAZMOV');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado(C.R.):';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('BL');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Quadra:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;




  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&2) Lançamentos';

  oPesquisa.ActivePageIndex := 0;


  // DataSource1.Dataset.Active := true;

end;

procedure TfrmNovoFiltroTrab.sbSaidaClick(Sender: TOBJECT);
begin
  Close;
end;

procedure TfrmNovoFiltroTrab.FormClose(Sender: TOBJECT;
  var Action: TCloseAction);

begin
  If ExisteForm(TFrmNovoTrab_Ponto, frmNovoTrab_ponto) then
  begin
    frmNovoTrab_ponto.show;
    Abort;
  end;
  Action := CAFREE;
end;

function TfrmNovoFiltroTrab.InclusaoNoBrowse(DataSet: TDataSet): TADODataSet;
var
  Bmark: TBookMark;
  oFiltro: TADOFiltroEspecial;
  i: integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  ADOdsCltCad_Prov: TADODataSet;
begin
  // result := TAdoDataSet.Create(self);
  result := nil;
  with DataSet as TADODataSet do
  begin
    DisableControls;
    Bmark := GetBookMark;
  end;
  oFiltro := TADOFiltroEspecial.Create(self);
  ADOdsCltCad_Prov := TADODataSet.Create(self);
  with oFiltro do
  begin
    oTable := ADOdsCltCad_Prov;
    oTable.Name := 'TABTRABCADPROV';
  end;

  datastring := oPesquisa.Criterio['CADASTRO'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';
  str := '  (alltrim(dtos(admi)) <> '''') AND  ' +
  // admitidos depois do dia 1 do mes..
    ' ( ADMI <= CTOD(''' + formatDateTime('mm/dd/yyyy', dtData1.date + 6) +
    ''') ) ' +

    ' AND (((alltrim(dtos(cltcad.demi)) = '''') AND (alltrim(dtos(cltcad.prazo)) = '''')) OR '
    + '  (substr(dtos(cltcad.demi), 1, 8) >= ''' + formatDateTime('yyyymmdd',
    dtData1.date) + ''')) ';

  datastring := datastring + str + ' AND Not EXISTS ' +
    ' (SELECT data, trab FROM cltponto ' +
    ' WHERE        (trab = cltcad.codcad) ' + 'AND (data = ctod(''' +
    formatDateTime('mm/dd/yyyy', dtData1.date) + '''))) ';

  ADOdsCltCad_Prov := DevolveQuery('SElect *  from cltcad where ' + datastring +
    ' order by NOMECAD ', DmAdoFinan.PATH_TRABALHO, '', ADOdsCltCad_Prov);

  if not ADOdsCltCad_Prov.eof then
  begin
    onovoDados := TListaNovos.Create(self);
    onovoDados.cabecalhos.Add('Lista de Trabalhadores');
    onovoDados.cabecalhos.Add('Codigo');
    onovoDados.cabecalhos.Add('Nome');
    onovoDados.cabecalhos.Add('Setor');
    onovoDados.Campos.Add('CODCAD');
    onovoDados.Campos.Add('NomeCAD');
    onovoDados.Campos.Add('SETOR');
    result := onovoDados.AdoPegDadoFiltro(oFiltro);
    onovoDados.Destroy;
  end
  else
    ShowMessage('Inexistem novos Trabalhadores para inclusao');

  oFiltro.Destroy;
  ADOdsCltCad_Prov.Destroy;
  with DataSet as TADODataSet do
  begin
    EnableControls;
    GotoBookMark(Bmark);
  end;

  //
end;

function TfrmNovoFiltroTrab.PegDadoFiltro(var oFiltro
  : TADOFiltroEspecial): TList;
var
  // objReg : TObjReg;
  tRecno: Longint;
  ent_sai, i: integer;

  Form: TForm;
  oDbGrid: TDbGrid;
  oDataSource: TDataSource;
  inicio: TPoint;
  velhoCursor: TCursor;
begin
  result := TList.Create;
  result.Clear;
  if oFiltro.oTable.eof then
    exit;
  inicio := self.ClientOrigin; // o parent é tabshet
  oDataSource := TDataSource.Create(self);
  Application.CreateForm(TFrmPadraoOk, Form);
  with Form do
  begin
    Align := alnone;
    ClientWidth := 450;
    ClientHeight := 320;
    Left := inicio.x + 50;
    Top := inicio.y + 50;
  end;

  oDataSource.DataSet := oFiltro.oTable;

  oDbGrid := TDbGrid.Create(self);
  oDbGrid.Parent := Form;

  with oDbGrid do
  begin
    width := Form.ClientWidth - 50;
    Height := Form.ClientHeight - 100;
    Align := alTop;
    Left := 0;
    DataSource := oDataSource;
    TabOrder := 0;
    readonly := true;
  end;
  oDbGrid.Options := oDbGrid.Options + [dgMultiSelect, dgRowSelect] - [dgTabs];
  oFiltro.DbGrid := oDbGrid;
  oDbGrid.SelectedRows.Clear;

  oFiltro.Campos.AddValores('CODCAD', 'Codigo', 6, false, 0);
  oFiltro.Campos.AddValores('NOMECAD', 'Descritivo', 50, false, 0);
  oFiltro.Campos.AddValores('SETOR', 'Setor', 6, false, 0);


  // form.onActivate := FormActivate;

  with oFiltro do
  begin
    if oTable.active = false then
      oTable.active := true;
    oTable.First;
  end;
  // oDataSource.DataSet := oFiltro.oTable;

  oFiltro.ConfigureDBGrid;
  with oDbGrid do
  begin
    Left := ((oDbGrid.Parent.width - width) div 2) - 1;
  end;

  if Form.ShowModal = mrOK then
  begin
    with oDbGrid.DataSource.DataSet do
      for i := 0 to oDbGrid.SelectedRows.Count - 1 do
      begin
        GotoBookMark(oDbGrid.SelectedRows.Items[i]);
        result.Add(pointer(oDbGrid.DataSource.DataSet.recno));
      end;
  end
  else
    result.Clear;
  oDataSource.Destroy;
  oDbGrid.Destroy;
  Form.Destroy;

  //
end;

procedure TfrmNovoFiltroTrab.rgProdutividadeClick(Sender: TOBJECT);
begin
  with (Sender as TRadioGroup) do
  begin
    if itemindex = 0 then
      UsaThread := false
    else
      UsaThread := true;
  end;

end;

procedure TfrmNovoFiltroTrab.reportarFimThread(Sender: TOBJECT);
begin
  // FreeandNil(TThread(sender));
end;

{ function CloneRecordset(const Data: _Recordset): _Recordset;
  var
  newRec: _Recordset;
  stm: Stream;
  begin
  newRec := CoRecordset.Create as _Recordset;
  stm := CoStream.Create;
  Data.Save(stm, adPersistADTG);
  newRec.Open(stm, EmptyParam, CursorTypeEnum(adOpenUnspecified),
  LockTypeEnum(adLockUnspecified), 0);
  Result := newRec;
  end;
}
{ function CloneRecordset_ComRecordSet(DestinoRecordset:_Recordset;const Data: _Recordset):Boolean;
  var
  //    newRec: _Recordset;
  stm: Stream;
  begin
  //  newRec := CoRecordset.Create as _Recordset;
  stm := CoStream.Create;
  Data.Save(stm, adPersistADTG);
  //DestinoRecordset.Open(stm, EmptyParam, CursorTypeEnum(adOpenUnspecified),
  //  LockTypeEnum(adLockUnspecified), 0);
  DestinoRecordset := Data.Clone(adLockUnspecified);
  Result := true;//newRec;
  end;
}

function TfrmNovoFiltroTrab.AdoHoras_SemanaAnteriorNovo
  (DataSet: TDataSet): integer;
var
  Dia: array [5 .. 7] of currency;
  ind, i, ind_tab: integer;
  campo, DIA_ANT, DIA_FE_ANT: string;
  oCodigo: TCLTCodigo;
  tret: Boolean;
  oListaReg: TRegAssoc;
begin

  tret := false;
  with DataSet do
  begin

    adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
    adoLista.Filtered := true;
    if adoLista.RecordCount = 0 then
    begin
      AdoPegAssociadoNovo(fieldbyname('TRAB').asString,
        fieldbyname('ADMI').AsDateTime);
      adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
      begin
        ShowMessage('Erro Inclusao AdoLista :' + fieldbyname('TRAB').asString);
        exit;
      end;
    end;
    adoLista.Edit;
    IF (fieldbyname('DIA5').asString = 'FI') or
      (fieldbyname('DIA6').asString = 'FI') or
      (fieldbyname('DIA7').asString = 'FI') then
      adoLista.fieldbyname('FI_ANTERIOR').AsBoolean := true;
    IF (trim(fieldbyname('DIA4').asString) = 'X') then
      adoLista.fieldbyname('DomingoTrab_Anterior').AsBoolean := true;
    // EC 141/2026: sabado (DIA3) da semana anterior tambem e DSR a partir de 16/12/2026
    IF (trim(fieldbyname('DIA3').asString) = 'X') and SegundoDSRAtivo(DataSemana - 5) then
      adoLista.fieldbyname('DomingoTrab_Anterior').AsBoolean := true;

    if fieldbyname('TIPOMOV').asString = 'D' then
    begin
      for i := 5 to 7 do
      begin
        campo := 'DIA' + inttostr(i);
        // horas := 'HORAS'+inttostr(i);
        // dia_fe := 'DIA_FE'+inttostr(i);
        DIA_ANT := 'DIA_ANT' + inttostr(i);
        DIA_FE_ANT := 'DIA_FE_ANT' + inttostr(i);
        // COMPATIVEL := 'COMPATIVEL'+inttostr(i);

        if (trim(fieldbyname(campo).asString) = '') then
        begin
          continue;
        end;
        ind_tab := ListaCodigo.IndexOf(fieldbyname(campo).asString);
        if ind_tab = -1 then
        begin
          ShowMessage('SemanaAnterior.Tabela de Codigo Incoerente :' +
            fieldbyname(campo).asString);
          continue;
        end;
        oCodigo := TCLTCodigo(ListaCodigo.Objects[ind_tab]);

        if oCodigo.Diarias > 0 then
        begin
          adoLista.fieldbyname(DIA_ANT).AsFloat := adoLista.fieldbyname(DIA_ANT)
            .AsFloat + oCodigo.Diarias;
        end
        else
        begin
          if (trim(oCodigo.INDCod) <> '') then
            adoLista.fieldbyname(DIA_FE_ANT).AsFloat := 8;
        end;

      end;

    end;
    adoLista.Post;
  end;

end;

function TfrmNovoFiltroTrab.AdoHoras_Valores(DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  oCodigo: TCLTCodigo;
  ind, i, ind_tab: integer;
  campo, Horas, DIA_FE, Compativel: string;
  ttext: string;
begin
  with DataSet do
  begin
    // ind := dmadotrab.ListaAssociado.IndexOf(FieldbyName('TRAB').asString);
    adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
    adoLista.Filtered := true;
    if adoLista.RecordCount = 0 then
    begin
      AdoPegAssociadoNovo(fieldbyname('TRAB').asString,
        fieldbyname('ADMI').AsDateTime);
      adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
      begin
        ShowMessage('Erro Inclusao AdoLista :' + fieldbyname('TRAB').asString);
        exit;

      end;
    end;
    // oListaReg := TRegAssoc(dmadotrab.ListaAssociado.objects[ind]);
    adoLista.Edit;
    if fieldbyname('TIPOMOV').asString = 'D' then
    begin

      for i := 1 to 7 do
      begin
        campo := 'DIA' + inttostr(i);
        Horas := 'HORAS' + inttostr(i);
        DIA_FE := 'DIA_FE' + inttostr(i);
        // dia_ANT := 'DIA_ANT'+inttostr(i);
        // DIA_FE_ANT := 'DIA_FE_ANT'+inttostr(i);
        Compativel := 'COMPATIVEL' + inttostr(i);
        if fieldbyname(campo).isNull or (trim(fieldbyname(campo).asString) = '')
        then
          continue;
        ttext := fieldbyname(campo).asString;
        if length(ttext) < 2 then
        begin
          ttext := ttext + ' ';
        end;

        ind_tab := ListaCodigo.IndexOf(ttext);
        if ind_tab = -1 then
        begin
          ShowMessage('Tabela de Codigo Incoerente :' + fieldbyname(campo)
            .asString);
          continue;
        end;
        oCodigo := TCLTCodigo(ListaCodigo.Objects[ind_tab]);

        if oCodigo.Diarias > 0 then
        begin
          if fieldbyname('NOTURNO').asString <> 'X' then
          begin
            adoLista.fieldbyname('Diarias').AsFloat :=
              adoLista.fieldbyname('Diarias').AsFloat + (oCodigo.Diarias / 8);
            adoLista.fieldbyname(campo).AsFloat := adoLista.fieldbyname(campo)
              .AsFloat + oCodigo.Diarias;
          end
          else
          begin
            adoLista.fieldbyname('DiariasN').AsFloat :=
              adoLista.fieldbyname('DiariasN').AsFloat + (oCodigo.Diarias / 8);
            adoLista.fieldbyname(campo).AsFloat := adoLista.fieldbyname(campo)
              .AsFloat + oCodigo.Diarias;
          end;
        end
        else
        begin
          if (trim(oCodigo.INDCod) <> '') then
            adoLista.fieldbyname(DIA_FE).AsFloat := 8;
        end;
        if oCodigo.Horas50 > 0 then
        begin
          adoLista.fieldbyname('Horas50').AsFloat :=
            adoLista.fieldbyname('Horas50').AsFloat + oCodigo.Horas50;
          adoLista.fieldbyname(Horas).AsFloat := adoLista.fieldbyname(Horas)
            .AsFloat + oCodigo.Horas50;
        end;
        { if oCodigo.Horas100 > 0 then
          begin
          adoLista.FieldByName('Horas100 := adoLista.FieldByName('Horas100 + oCodigo.Horas100;
          adoLista.FieldByName('Horas[i]  := adoLista.FieldByName('Horas[i] + oCodigo.Horas100;
          end; }
        if oCodigo.HorasFe > 0 then
        begin
          if (i = 4) then
            adoLista.fieldbyname('Horas100').AsFloat :=
              adoLista.fieldbyname('Horas100').AsFloat + oCodigo.HorasFe
          else
            adoLista.fieldbyname('HorasFE').AsFloat :=
              adoLista.fieldbyname('HorasFE').AsFloat + oCodigo.HorasFe;
        end;
        if oCodigo.Compati = 'N' then
          adoLista.fieldbyname(Compativel).asString := oCodigo.Compati;
        if oCodigo.INDCod = 'FI' then
          If (campo = 'DIA1') or (campo = 'DIA2') or (campo = 'DIA3') then
            adoLista.fieldbyname('FI_1_2_3').asInteger :=
              adoLista.fieldbyname('FI_1_2_3').asInteger + 1
          else
            adoLista.fieldbyname('FI_5_6_7').asInteger :=
              adoLista.fieldbyname('FI_5_6_7').asInteger + 1;
        // EC 141/2026: sabado (DIA3) passa a ser DSR a partir de 16/12/2026
        if ((campo = 'DIA4') or ((campo = 'DIA3') and SegundoDSRAtivo(DataSemana + 2))) and (trim(oCodigo.INDCod) = 'R') then
          adoLista.fieldbyname('REMUN').AsBoolean := true;
        if ((campo = 'DIA4') or ((campo = 'DIA3') and SegundoDSRAtivo(DataSemana + 2))) and (trim(oCodigo.INDCod) = 'X') then
          adoLista.fieldbyname('DOMINGO_TRAB').AsBoolean := true;
      end;
    end
    else if fieldbyname('TIPOMOV').asString = 'E' then
    begin
      adoLista.fieldbyname('ValorEmp').AsFloat :=
        adoLista.fieldbyname('ValorEmp').AsFloat + fieldbyname('VALOR')
        .asCurrency;

    end;
    adoLista.Post;
  end;

end;

function TfrmNovoFiltroTrab.AdoPegAssociadoNovo(tcod: String;
  tadmi: TDateTime): Boolean;
var
  ind, i: integer;
  // oListaReg : TregAssoc;
begin
  with adoLista do
  begin
    Insert;
    fieldbyname('ADMI').AsDateTime := tadmi;
    fieldbyname('CODCAD').asString := tcod;
    Post;
  end;

end;

procedure TfrmNovoFiltroTrab.AdotblAssocCalcFields(DataSet: TDataSet);
var
  ind, i: integer;
  DIA_ANT, DIA_FE_ANT, Horas, Dia, DIA_FE: string;
begin

  with DataSet as TADODataSet do
  begin
    try
      adoLista.Filter := 'CODCAD = ''' + fieldbyname('CODCAD').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
      begin
        Edit;
        fieldbyname('Diarias').asCurrency := 0;
        fieldbyname('Horas50').asCurrency := 0;
        fieldbyname('Horas100').asCurrency := 0;
        fieldbyname('DiariasN').asCurrency := 0;
        fieldbyname('HorasFE').asCurrency := 0;
        fieldbyname('ValorEmp').asCurrency := 0;
        fieldbyname('Critica').asString := '';
        Post;
      end
      else
      begin
        Edit;

        try
          for i := 5 to 7 do
          begin
            DIA_ANT := 'DIA_ANT' + inttostr(i);
            DIA_FE_ANT := 'DIA_FE_ANT' + inttostr(i);

            if (adoLista.fieldbyname(DIA_ANT).AsFloat < 8) and
              (adoLista.fieldbyname(DIA_FE_ANT).AsFloat < 8) and
              (not(adoLista.fieldbyname('ADMI').AsDateTime > ((DataSemana - 7) +
              (i - 1)))) then
            begin
              adoLista.Edit;
              adoLista.fieldbyname('FI_Anterior').AsBoolean := true;
              adoLista.Post;
            end;
          end;
          fieldbyname('Critica').asString := '';
          fieldbyname('Diarias').asCurrency := adoLista.fieldbyname('diarias')
            .asCurrency;
          fieldbyname('Horas50').asCurrency := adoLista.fieldbyname('Horas50')
            .asCurrency;
          fieldbyname('Horas100').asCurrency := adoLista.fieldbyname('Horas100')
            .asCurrency;
          fieldbyname('HorasFE').asCurrency := adoLista.fieldbyname('HorasFe')
            .asCurrency;
          fieldbyname('DiariasN').asCurrency := adoLista.fieldbyname('DiariasN')
            .asCurrency;
          fieldbyname('ValorEmp').asCurrency := adoLista.fieldbyname('ValorEmp')
            .asCurrency;
          if (adoLista.fieldbyname('DOMINGO_TRAB').AsBoolean and
            adoLista.fieldbyname('DomingoTrab_Anterior').AsBoolean) then
            fieldbyname('Critica').asString := 'Domingo Trab.Seguido';
          if adoLista.fieldbyname('REMUN').AsBoolean and
            adoLista.fieldbyname('FI_Anterior').AsBoolean then
            fieldbyname('Critica').asString := 'Remunerado Com FI Anterior';
          if (adoLista.fieldbyname('REMUN').AsBoolean and
            (adoLista.fieldbyname('FI_1_2_3').asInteger > 0)) then
            fieldbyname('Critica').asString := 'Remunerado Com FI';
          for i := 1 to 7 do
          begin
            Horas := 'HORAS' + inttostr(i);
            if (adoLista.fieldbyname(Horas).AsFloat > 2) then
              fieldbyname('Critica').asString := 'Horas Extras > 2 ';
          end;
          // quinta e sexta testa
          if adoLista.fieldbyname('REMUN').AsBoolean then
          begin
            for i := 1 to 2 do
            begin
              Dia := 'DIA' + inttostr(i);
              DIA_FE := 'DIA_FE' + inttostr(i);
              if (adoLista.fieldbyname(Dia).AsFloat < 8) and
                (adoLista.fieldbyname(DIA_FE).AsFloat < 8) and
                (not(adoLista.fieldbyname('ADMI').AsDateTime >
                (DataSemana + (i - 1)))) then
                fieldbyname('Critica').asString := 'Remunerado Indevido';
            end; // sabado
            if (adoLista.fieldbyname(Dia).AsFloat < 4) and
              (adoLista.fieldbyname(DIA_FE).AsFloat < 8) and
              (not(adoLista.fieldbyname('ADMI').AsDateTime >
              (DataSemana + (i - 1)))) then
              fieldbyname('Critica').asString := 'Remunerado Indevido';
          end;
          for i := 1 to 7 do
          begin
            Dia := 'DIA' + inttostr(i);
            if i <> 4 then
            begin
              if (adoLista.fieldbyname(Dia).AsFloat > 8) then
                fieldbyname('Critica').asString := 'Horas Normais Excedentes ';
            end
            else
            begin
              if not adoLista.fieldbyname('REMUN').AsBoolean then
              begin
                if (adoLista.fieldbyname(Dia).AsFloat > 8) then
                  fieldbyname('Critica').asString :=
                    'Horas Normais Excedentes ';
              end
              else
              begin
                if (adoLista.fieldbyname(Dia).AsFloat > 16) then
                  fieldbyname('Critica').asString :=
                    'Horas Normais Excedentes ';
              end
            end;
          end;
          for i := 1 to 7 do
          begin
            Dia := 'DIA' + inttostr(i);
            Horas := 'HORAS' + inttostr(i);
            if i = 3 then
            begin
              if (adoLista.fieldbyname(Horas).AsFloat > 0) and
                (adoLista.fieldbyname(Dia).AsFloat < (8 / 2)) then
                fieldbyname('Critica').asString := 'Dia Incompl. + Extra? ';
            end
            else if (adoLista.fieldbyname(Horas).AsFloat > 0) and
              (adoLista.fieldbyname(Dia).AsFloat < 8) then
              fieldbyname('Critica').asString := 'Dia Incompl. + Extra? ';
          end;
        except
          Post;
        end;
        Post;
      end;

    except
      raise
    end;
  end;

end;

function TfrmNovoFiltroTrab.AdoZere_Horas_ExcetoSemanaAnterior
  (DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  ind, i, ind_tab: integer;
  campo: string;
begin
  with DataSet as TADODataSet do
  begin
    adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
    adoLista.Filtered := true;
    if adoLista.RecordCount = 0 then
    begin
      AdoPegAssociadoNovo(fieldbyname('TRAB').asString,
        oTrabCad.oTable.fieldbyname('ADMI').AsDateTime);
      adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
      begin
        ShowMessage('Erro Inclusao AdoLista :' + fieldbyname('TRAB').asString);
        exit;

      end;
    end;
    adoLista.Edit;
    adoLista.fieldbyname('Diarias').AsFloat := 0;
    adoLista.fieldbyname('Horas50').AsFloat := 0;
    adoLista.fieldbyname('Horas100').AsFloat := 0;
    adoLista.fieldbyname('HorasFE').AsFloat := 0;
    adoLista.fieldbyname('DiariasN').AsFloat := 0;
    adoLista.fieldbyname('ValorEmp').AsFloat := 0;
    for i := 1 to 7 do
    begin
      campo := 'DIA' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'DIA_FE' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'HORAS' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'COMPATIVEL' + inttostr(i);
      adoLista.fieldbyname(campo).asString := '';
    end;

    adoLista.fieldbyname('FI_1_2_3').asInteger := 0;
    adoLista.fieldbyname('FI_5_6_7').asInteger := 0;
    adoLista.fieldbyname('DOMINGO_TRAB').AsBoolean := false;
    adoLista.fieldbyname('REMUN').AsBoolean := false;
    adoLista.fieldbyname('EmFerias').AsBoolean := false;
    // end
    // else if Name = 'TabTrabTarefa' then
    adoLista.fieldbyname('ValorEmp').AsFloat := 0;
    adoLista.Post;
  end;

end;

function TfrmNovoFiltroTrab.AdoZere_Horas_Valores(DataSet: TDataSet): integer;
var
  // oListaReg : TRegAssoc;
  ind, i, ind_tab: integer;
  campo: string;
begin
  with DataSet as TADODataSet do
  begin
    adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
    adoLista.Filtered := true;
    if adoLista.RecordCount = 0 then
    begin
      AdoPegAssociadoNovo(fieldbyname('TRAB').asString,
        fieldbyname('ADMI').AsDateTime);
      adoLista.Filter := 'CODCAD = ''' + fieldbyname('TRAB').asString + '''';
      adoLista.Filtered := true;
      if adoLista.RecordCount = 0 then
      begin
        ShowMessage('Erro Inclusao AdoLista :' + fieldbyname('TRAB').asString);
        exit;

      end;

    end;
    adoLista.Edit;
    adoLista.fieldbyname('Diarias').AsFloat := 0;
    adoLista.fieldbyname('Horas50').AsFloat := 0;
    adoLista.fieldbyname('Horas100').AsFloat := 0;
    adoLista.fieldbyname('HorasFE').AsFloat := 0;
    adoLista.fieldbyname('DiariasN').AsFloat := 0;
    adoLista.fieldbyname('ValorEmp').AsFloat := 0;
    for i := 1 to 7 do
    begin
      campo := 'DIA' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'DIA_ANT' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;

    for i := 1 to 7 do
    begin
      campo := 'DIA_FE_ANT' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'DIA_FE' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'HORAS' + inttostr(i);
      adoLista.fieldbyname(campo).AsFloat := 0;
    end;
    for i := 1 to 7 do
    begin
      campo := 'COMPATIVEL' + inttostr(i);
      adoLista.fieldbyname(campo).asString := '';
    end;

    adoLista.fieldbyname('FI_1_2_3').asInteger := 0;
    adoLista.fieldbyname('FI_5_6_7').asInteger := 0;
    adoLista.fieldbyname('DOMINGO_TRAB').AsBoolean := false;
    adoLista.fieldbyname('REMUN').AsBoolean := false;
    adoLista.fieldbyname('EmFerias').AsBoolean := false;
    // end
    // else if Name = 'TabTrabTarefa' then
    adoLista.fieldbyname('ValorEmp').AsFloat := 0;
    adoLista.Post;
  end;

end;

function TfrmNovoFiltroTrab.AtualizeTotaisCad(tcodcad: String;
  oFiltro: TADOFiltroEspecial): Boolean;
var
  fatores: Array [0 .. 5] of currency;
  i, ind: integer;
  Bmark: TBookMark;
  tret: Boolean;
begin
  fatores[0] := oTrabCad.oTable.fieldbyname('Diarias').asCurrency;
  fatores[1] := oTrabCad.oTable.fieldbyname('Horas50').asCurrency;
  fatores[2] := oTrabCad.oTable.fieldbyname('Horas100').asCurrency;
  fatores[3] := oTrabCad.oTable.fieldbyname('HorasFE').asCurrency;
  fatores[4] := oTrabCad.oTable.fieldbyname('DiariasN').asCurrency;
  fatores[5] := oTrabCad.oTable.fieldbyname('ValorEmp').asCurrency;
  AdoZere_Horas_ExcetoSemanaAnterior(oFiltro.oTable);

  with oFiltro.oTable do
  begin
    Bmark := GetBookMark;
    DisableControls;
    First;
    while not eof do
    begin
      AdoHoras_Valores(oFiltro.oTable);
      next;
    end;
    GotoBookMark(Bmark);
    FreeBookMark(Bmark);
    EnableControls;
  end;
  with oTrabCad do
  begin
    AdotblAssocCalcFields(oTrabCad.oTable);
    fatores[0] := oTrabCad.oTable.fieldbyname('Diarias').asCurrency -
      fatores[0];
    fatores[1] := oTrabCad.oTable.fieldbyname('Horas50').asCurrency -
      fatores[1];
    fatores[2] := oTrabCad.oTable.fieldbyname('Horas100').asCurrency -
      fatores[2];
    fatores[3] := oTrabCad.oTable.fieldbyname('HorasFE').asCurrency -
      fatores[3];
    fatores[4] := oTrabCad.oTable.fieldbyname('DiariasN').asCurrency -
      fatores[4];
    fatores[5] := oTrabCad.oTable.fieldbyname('ValorEmp').asCurrency -
      fatores[5];
    ind := -1;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
      begin
        ind := ind + 1;
        Campos.Total[i] := Campos.Total[i] + fatores[ind];
        if sbTotalGeral <> nil then
          Campos.TotalGeral[i] := Campos.TotalGeral[i] + fatores[ind];
      end;

    oTrabCad.DbGrid.Refresh;
    oTrabCad.ColocaTotal;
  end;

  tret := true;

end;

function TfrmNovoFiltroTrab.ConstruaCltCad(DataSet: TDataSet): TADODataSet;
var
  i: integer;
begin
  adoCltcad := TADODataSet.Create(self);
  for i := 0 to DataSet.FieldDefs.Count - 1 do
  begin
    adoCltcad.FieldDefs.Add(DataSet.FieldDefs[i].Name,
      DataSet.FieldDefs[i].DataType, DataSet.FieldDefs[i].Size);
  end;
  // acrescentei ID para permitir a exclusao...

  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'Diarias';
    DataType := ftFloat;
  end;

  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas50';
    DataType := ftFloat;
  end;
  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas100';
    DataType := ftFloat;

  end;
  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'HorasFe';
    DataType := ftFloat;
  end;
  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'ValorEmp';
    DataType := ftFloat;
  end;

  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'DiariasN';
    DataType := ftFloat;
  end;
  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'Critica';
    DataType := ftstring;
    Size := 20;
  end;

  with adoCltcad.FieldDefs.AddFieldDef do
  begin
    Name := 'ULT_ATUAL';
    DataType := ftdate;
  end;

  adoCltcad.CreateDataset;

  result := adoCltcad;

end;

function TfrmNovoFiltroTrab.ConstruaAdoLista(DataSet: TDataSet): TADODataSet;

var
  i: integer;
begin
  adoLista := TADODataSet.Create(self);

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'CODCAD';
    DataType := ftstring;
    Size := 4;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'NOMECAD';
    DataType := ftstring;
    Size := 40;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftstring;
    Size := 2;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'SALBASE';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'ADMI';
    DataType := ftdate;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'ULT_ATUAL';
    DataType := ftdate;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'Diarias';
    DataType := ftBCD;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas50';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas100';
    DataType := ftBCD;

  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HorasFe';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DiariasN';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HorasN';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas50N';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HorasFeN';
    DataType := ftBCD;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'VlrDiaria';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'ValorEmp';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA1';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA2';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA3';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA4';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA5';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA6';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA7';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT1';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT2';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT3';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT4';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT5';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT6';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_ANT7';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS1';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS2';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS3';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS4';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS5';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS6';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS7';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE1';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE2';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE3';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE4';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE5';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE6';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE7';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT1';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT2';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT3';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT4';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT5';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT6';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DIA_FE_ANT7';
    DataType := ftBCD;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL1';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL2';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL3';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL4';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL5';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL6';
    DataType := ftstring;
    Size := 1;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'COMPATIVEL7';
    DataType := ftstring;
    Size := 1;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'FI_1_2_3';
    DataType := ftInteger;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'FI_5_6_7';
    DataType := ftInteger;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DOMINGO_TRAB';
    DataType := ftBoolean;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'DOMINGOTRAB_ANTERIOR';
    DataType := ftBoolean;
  end;

  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'REMUN';
    DataType := ftBoolean;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'EMFERIAS';
    DataType := ftBoolean;
  end;
  with adoLista.FieldDefs.AddFieldDef do
  begin
    Name := 'FI_ANTERIOR';
    DataType := ftBoolean;
  end;

  adoLista.CreateDataset;

  result := adoLista;

end;

procedure TfrmNovoFiltroTrab.dtData1Change(Sender: TOBJECT);
begin
  with Sender as TDateTimePicker do
    date := DiaDoPonto(date, _DIADASEMANA);
end;

procedure TfrmNovoFiltroTrab.UpDown1Click(Sender: TOBJECT; Button: TUDBtnType);
begin
  if (Button = btNext) then
    dtData1.date := dtData1.date + 7
  else
    dtData1.date := dtData1.date - 7;
end;

function TfrmNovoFiltroTrab.ConstruaAdoAtividade(DataSet: TDataSet;
  adoCriado: TADODataSet): TADODataSet;
var
  // adopesq:TAdoDataSet;
  i: integer;
begin

  // adoAtividade := TADODataSet.Create(self);
  adoCriado.Recordset := nil;
  adoCriado.FieldDefs.Clear;
  adoCriado.Fields.Clear;
  for i := 0 to DataSet.FieldDefs.Count - 1 do
  begin
    adoCriado.FieldDefs.Add(DataSet.FieldDefs[i].Name,
      DataSet.FieldDefs[i].DataType, DataSet.FieldDefs[i].Size);

  end;
  // acrescentei ID para permitir a exclusao...

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS_EFETIVA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'DIARIAS';
    DataType := ftBCD;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas_extra';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_REAL';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIO';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FIM';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIOGRUPO';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FIMGRUPO';
    DataType := ftdate;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'PRODUTIV';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'UNID';
    DataType := ftstring;
    Size := 10;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'OUTROS';
    DataType := ftstring;
    Size := 50;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'TOT_HORAS_EFETIVA';
    DataType := ftBCD;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'TOT_DIAS_EFETIVA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'PERC_TRAB';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'OBSCACAUFINO';
    DataType := ftstring;
    Size := 30;
  end;

  adoCriado.CreateDataset;
  result := adoCriado;
end;

function TfrmNovoFiltroTrab.RetornePonto(DataSet: TDataSet): TDiaCodigoExt;

var
  i, j, ind_tab: integer;
  campo: string;
  oCodigo: TCLTCodigo;
  DiaCodigo: TDiaCodigoExt;
  vet_sabado: TStrings;
  oPonto_IndDomingo: integer;
  ttext: string;
begin
  oPonto_IndDomingo := 4;
  vet_sabado := TStringList.Create;
  for i := 1 to 4 do
    vet_sabado.Add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_sabado.Add('.' + inttostr(i));

  DiaCodigo := TDiaCodigoExt.Create;
  with DataSet do
    for j := 1 to 7 do
    begin
      campo := 'DIA' + trim(inttostr(j));
      if trim(fieldbyname(campo).asString) = '' then
        continue;
      ttext := fieldbyname(campo).asString;
      if length(ttext) < 2 then
      begin
        ttext := ttext + ' ';
        // Text := ttext;
      end;

      ind_tab := ListaCodigo.IndexOf(ttext);
      if ind_tab = -1 then
      begin
        ShowMessage('Tabela de Codigo Incoerente :' + fieldbyname(campo)
          .asString);
        continue;
      end;
      oCodigo := TCLTCodigo(ListaCodigo.Objects[ind_tab]);
      if oCodigo.INDCod = 'FI' then
      begin
        DiaCodigo.FI := DiaCodigo.FI + 1;
        // desconta_remun := true;

      end;
      if trim(oCodigo.INDCod) = 'A' then
      begin
        DiaCodigo.Doenca := DiaCodigo.Doenca + 1;
        // oTrab.Vet7.Doenca := oTrab.Vet7.Doenca + 1;

      end;
      if oCodigo.INDCod = 'FE' then
      begin
        DiaCodigo.FE := DiaCodigo.FE + 1;
        { oTrab.Vet7.FE := oTrab.Vet7.FE + 1;
          if (oPonto.temDomingo) and (j = oPonto.IndDomingo) then
          desconta_remun := true; }

      end;

      // horario normal
      oCodigo.Diarias := ptRound(ocodigo.Diarias,3);
      if oCodigo.Diarias > 0 then
      begin

        // EC 141/2026: vet_sabado (meio-expediente) so vale no regime 6x1
        if ((oPonto_IndDomingo - 1) = j) and
          (not SegundoDSRAtivo(DataSemana + (j - 1))) and
          (vet_sabado.IndexOf(oCodigo.INDCod) <> -1) then
        begin
          DiaCodigo.Diarias := DiaCodigo.Diarias + (oCodigo.Diarias * 2);
          if (fieldbyname('NOTURNO').asString = 'X') then
          begin
            DiaCodigo.DiariasN := DiaCodigo.DiariasN + (oCodigo.Diarias * 2);

          end;
        end
        else
        begin
          DiaCodigo.Diarias := DiaCodigo.Diarias + oCodigo.Diarias;
          if (fieldbyname('NOTURNO').asString = 'X') then
          begin
            DiaCodigo.DiariasN := DiaCodigo.DiariasN + oCodigo.Diarias;
          end;
        end;

      end;


      // Parei

      if oCodigo.HorasFe > 0 then
      begin
        DiaCodigo.HorasFe := DiaCodigo.HorasFe + oCodigo.HorasFe;
        // DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.HorasFe;
        if (trim(fieldbyname('NOTURNO').asString) = 'X') then
        begin
          DiaCodigo.HorasFeN := DiaCodigo.HorasFeN + oCodigo.HorasFe;
          // DiaCodigo.Horas_ExtraN := DiaCodigo.Horas_ExtraN + oCodigo.HorasFe;

        end;
      end;

      if oCodigo.Horas50 > 0 then
      begin
        DiaCodigo.Horas50 := DiaCodigo.Horas50 + oCodigo.Horas50;
        if (trim(fieldbyname('NOTURNO').asString) = 'X') then
        begin
          DiaCodigo.Horas50N := DiaCodigo.Horas50N + oCodigo.Horas50;
        end;
        // DiaCodigo.Horas_Extra := DiaCodigo.Horas_Extra + oCodigo.Horas50;
      end;
      // HORAS EFETIVAMENTE TRABALHADAS

      if oCodigo.Horas_Efetivas > 0 then
      begin
        if (DiaCodigo.inicio = 0) then
          DiaCodigo.inicio := DataSemana + (j - 1);
        if DiaCodigo.Fim < DataSemana + (j - 1) then
          DiaCodigo.Fim := DataSemana + (j - 1);

        // EC 141/2026: meio expediente do sabado so vale enquanto o sabado nao e o 2o DSR
        if ((oPonto_IndDomingo - 1) = j) and (trim(oCodigo.INDCod) = 'X') and
          (not SegundoDSRAtivo(DataSemana + (j - 1))) then
        begin
          DiaCodigo.Horas_Efetivas := DiaCodigo.Horas_Efetivas +
            (oCodigo.Horas_Efetivas / 2);
        end
        else
        begin
          DiaCodigo.Horas_Efetivas := DiaCodigo.Horas_Efetivas +
            oCodigo.Horas_Efetivas;
        end;
      end;

    end;

  result := DiaCodigo;
end;

end.
