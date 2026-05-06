unit FExporta;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  System.JSON,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, funcoes_exporta_apoio, funcoes_conversao,funcoes_trab_cliente,CriaTabelas_movimento;
// , DBTables

type

  TFrmExporta = class(TForm)
    GroupBox1: TGroupBox;
    cbTrab: TCheckBox;
    SpeedButton1: TSpeedButton;
    Label5: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    CbModelo: TCheckBox;
    cbOrg: TCheckBox;
    GroupBox2: TGroupBox;
    SpeedButton2: TSpeedButton;
    cbTodasIniciais: TCheckBox;
    cbEstrutura: TCheckBox;
    cbProducao: TCheckBox;

    GroupBox3: TGroupBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    cbAlmoxarifado: TCheckBox;
    cbPonto: TCheckBox;
    SpeedButton3: TSpeedButton;
    Memo1: TMemo;
    cbNaoCriaDiretorio: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure cbProducaoClick(Sender: TObject);
    procedure SpeedButton3Click(Sender: TObject);
  private
    { Private declarations }
    function ExportaTrab: Boolean;
    function ExportaOrg: Boolean;
    function ExportaModelo: Boolean;
    function ExportaCltPonto: Boolean;
    function ExportaProducao: Boolean;
    function ExportaAlmoxarifado: Boolean;
    function ExportaPonto: Boolean;
    function TabelasExporta: Boolean;
    function CopiaTabelaCondicional(nometabela, condicao: string;
      reponhaID: Boolean = false): Boolean;
    function CopiaTabela(nometabela, condicao: string
  ): Boolean;

  public
  //  TabelasDBF: TStrings;
    ListaDBF_TRABALHO: TStrings;
    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
  end;

const
  _DIADASEMANA = 'Quinta';

const
  _NOVODIR = 'DADOSINICIAIS';

var
  FrmExporta: TFrmExporta;

implementation

uses u_dmAdoFinan;
{$R *.dfm}

procedure TFrmExporta.FormCreate(Sender: TObject);
var
  guarde: NovoObj;
  QrGeral: TAdoDataset;
begin

  {TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Exit;
  end;
   }
  Memo1.Visible := false;
  ListaDBF_TRABALHO := TStringList.Create;
 // ListaDBF_TRABALHO.ADD('CLTADIAN.DBF');
  ListaDBF_TRABALHO.ADD('GERPLANO.DBF');

  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := UltimoDiaMes(Date);
  QrGeral := TAdoDataset.Create(nil);
  with CheckSetores do
  begin
    QrGeral := DevolveQuery
      ('Select * FROM SETORES  where (alltrim(dtos(FIM)) = '''') ORDER BY COD ',
      dmadofinan.PATH_TRABALHO, '', QrGeral);
    with QrGeral do
      while not eof do
      begin
        if (fieldbyName('DESCRI').isnull) then
        begin
          next;
          continue;
        end;
        guarde := NovoObj.Create;
        guarde.cod := fieldbyName('COD').AsString;
        Items.AddObject(fieldbyName('COD').AsString + ' ' + fieldbyName('DESCRI')
          .AsString, guarde);
        // CheckListBox1.Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('SC').asString,guarde);
        next;
      end;
  end;
  QrGeral.Destroy;
end;

procedure TFrmExporta.ExportarClick(Sender: TObject);
var
  tsetor: string;
  i: integer;

  velhoCursor: TCursor;
  novodiretorio: string;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
 { if not DirectoryExists(dmadofinan.UD_MAPCLIENTE) then
  begin
    ShowMessage('Para esta operação Preciso de um Diretorio Mapeado Válido');
    Exit;
  end;
  }
  tsetor := '';
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      tsetor := NovoObj(CheckSetores.Items.Objects[i]).cod;
      break;
    end;

  if (tsetor = '') then
  begin
    if (cbOrg.Checked or cbTrab.Checked) then
    begin
      ShowMessage('Selecione Setor');
      Screen.Cursor := velhoCursor;
      Exit;
    end;

  end;

  if (not cbOrg.Checked) and (not cbTrab.Checked) and (not CbModelo.Checked) and
    (not cbEstrutura.Checked) and (not cbProducao.Checked) and
    (not cbAlmoxarifado.Checked) and (not cbPonto.Checked) then
  begin
    ShowMessage('Escolha Algum Item');
    Screen.Cursor := velhoCursor;
    Exit;
  end;

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Screen.Cursor := velhoCursor;
    Exit;
  end;

  if cbNaoCriaDiretorio.Checked = false then
  begin

    if UltimaPalavra(DirectoryListBox1.Directory) <> _NOVODIR then
      if (uppercase(DirectoryListBox1.Directory) <> _NOVODIR) then
      begin
        novodiretorio := DirectoryListBox1.Directory + '\' + _NOVODIR;
        if not DirectoryExists(novodiretorio) then
        begin
          try
            { Create directory to specified path }
            CreateDir(DirectoryListBox1.Directory + '\' + _NOVODIR);
          except
            { Catch the possible exceptions }
            MessageDlg('Não pude criar nova pasta padrao', mtError, [mbOK], 0);
          end;

          DirectoryListBox1.Directory := novodiretorio;

        end
        else
          DirectoryListBox1.Directory := novodiretorio;
      end;

  end;

  try

    TabelasExporta;

    // Trabalhadores
    if cbTrab.Checked then
    begin
      try
        ExportaTrab;
       // ExportaParc; // Parceiros
      except
        ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
      end;
    end;

    /// Estrutura
    if cbOrg.Checked then
    begin
      try
        ExportaOrg;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;

    /// Modelos
    if CbModelo.Checked then
    begin
      try
        ExportaModelo;
      except
        ShowMessage('Falha na Exportação dos Modelos');
      end;

    end;

    /// Produto
    if cbProducao.Checked then
    begin
      try
        ExportaProducao;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;
    /// Produto
    if cbAlmoxarifado.Checked then
    begin
      try
        ExportaAlmoxarifado;
      except
        ShowMessage('Falha na Exportação Estrutura da Organização');
      end;
    end;

    if cbPonto.Checked then
    begin
      try
        ExportaPonto;

      except
        ShowMessage('Falha na Exportação dos Pontos');
      end;
    end;

  finally
    Screen.Cursor := velhoCursor;
  end;


  // exporta toda as restantes

end;

procedure TFrmExporta.SpeedButton1Click(Sender: TObject);
begin
  cbOrg.Checked := true;
  // cbParc.Checked := true;
  cbTrab.Checked := true;
  CbModelo.Checked := true;
  cbAlmoxarifado.Checked := true;
  cbProducao.Checked := true;
  cbPonto.Checked := true;
  // cbEstrutura.Checked := true;
end;

procedure TFrmExporta.SpeedButton3Click(Sender: TObject);
begin
  cbOrg.Checked := false;
  // cbParc.Checked := true;
  cbTrab.Checked := false;
  CbModelo.Checked := false;
  cbAlmoxarifado.Checked := false;
  cbProducao.Checked := false;
  cbPonto.Checked := false;

end;

procedure TFrmExporta.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmExporta.ExportaTrab: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoFolha: TAdoDataset;
  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabelajoin, condicaojoin: string;
  time_ini, timefim: TTime;
  nometabela:string;
begin

  result := true;
  try

    // time_ini
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    strcondicao := strcondicaosetor;

    nometabela := 'CLTCAD';
    CopiaTabela(nometabela,strcondicao);

    /// CONDIçAO COM JOIN
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CLTFILHO where id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    // condicao normal para exclusao eventual
    // codicao para deleção

    // mondagem da condicao join
    nometabelajoin := 'CLTCAD';

    strcondicao := '';
    if (strcondicaosetor <> '') then
      strcondicao := ' Exists (Select CODCAD FROM ' + '"' +
        PrepareDiretorioOrigem(dmadofinan.UD_MAPCLIENTE) + nometabelajoin +
        '" AS ' + nometabelajoin +
        ' WHERE (CLTFILHO.CODCAD = CLTCAD.CODCAD) AND ' +
        strcondicaosetor + ' ) ';
    condicaojoin := '';
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    condicaojoin := ' (CLTFILHO.codcad = cltcad.codcad) AND ' +
      ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

    if (strcondicaosetor <> '') then
      condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'CLTFILHO',
      DirectoryListBox1.Directory, 'CLTFILHO', nometabelajoin, condicaojoin,
      dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    /// CONDIçAO COM JOIN
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CLTREAJ where id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    // condicao normal para exclusao eventual
    // codicao para deleção

    // mondagem da condicao join
    nometabelajoin := 'CLTCAD';

    strcondicao := '';
    if (strcondicaosetor <> '') then
      strcondicao := ' Exists (Select CODCAD FROM ' + '"' +
        PrepareDiretorioOrigem(dmadofinan.UD_MAPCLIENTE) + nometabelajoin +
        '" AS ' + nometabelajoin + ' WHERE (CLTREAJ.TRAB = CLTCAD.CODCAD) AND '
        + strcondicaosetor + ' ) ';
    condicaojoin := '';
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    condicaojoin := ' (CLTREAJ.TRAB = cltcad.codcad) '; // AND '+
    // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

    if (strcondicaosetor <> '') then
      condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'CLTREAJ',
      DirectoryListBox1.Directory, 'CLTREAJ', nometabelajoin, condicaojoin,
      dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    /// CONDIçAO COM JOIN
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM REAJUSTE where id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    // condicao normal para exclusao eventual
    // codicao para deleção

    // mondagem da condicao join
    nometabelajoin := 'CLTCAD';

    strcondicao := '';
    if (strcondicaosetor <> '') then
      strcondicao := ' Exists (Select CODCAD FROM ' + '"' +
        PrepareDiretorioOrigem(dmadofinan.UD_MAPCLIENTE) + nometabelajoin +
        '" AS ' + nometabelajoin + ' WHERE (REAJUSTE.TRAB = CLTCAD.CODCAD) AND '
        + strcondicaosetor + ' ) ';
    condicaojoin := '';
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    condicaojoin := ' (REAJUSTE.TRAB = cltcad.codcad) '; // AND '+
    // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

    if (strcondicaosetor <> '') then
      condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'REAJUSTE',
      DirectoryListBox1.Directory, 'REAJUSTE', nometabelajoin, condicaojoin,
      dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    /// CONDIçAO COM JOIN
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM FERIAS where id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    // condicao normal para exclusao eventual
    // codicao para deleção

    // mondagem da condicao join
    nometabelajoin := 'CLTCAD';

    strcondicao := '';
    if (strcondicaosetor <> '') then
      strcondicao := ' Exists (Select CODCAD FROM ' + '"' +
        PrepareDiretorioOrigem(dmadofinan.UD_MAPCLIENTE) + nometabelajoin +
        '" AS ' + nometabelajoin + ' WHERE (FERIAS.COD = CLTCAD.CODCAD) AND ' +
        strcondicaosetor + ' ) ';
    condicaojoin := '';
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (CLTCAD.SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    condicaojoin := ' (FERIAS.COD = cltcad.codcad) '; // AND '+
    // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

    if (strcondicaosetor <> '') then
      condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'FERIAS',
      DirectoryListBox1.Directory, 'FERIAS', nometabelajoin, condicaojoin,
      dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    strcondicao := '';
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TABINSS where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TABINSS',
      DirectoryListBox1.Directory, 'TABINSS', dmadofinan.UD_MAPCLIENTE);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM SALFAM where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'SALFAM',
      DirectoryListBox1.Directory, 'SALFAM', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TABSAL where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TABSAL',
      DirectoryListBox1.Directory, 'TABSAL', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TABIR where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TABIR',
      DirectoryListBox1.Directory, 'TABIR', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM IRDEDU where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'IRDEDU',
      DirectoryListBox1.Directory, 'IRDEDU', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM IRDEPEND where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'IRDEPEND',
      DirectoryListBox1.Directory, 'IRDEPEND', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM OBSSEFIP where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'OBSSEFIP',
      DirectoryListBox1.Directory, 'OBSSEFIP', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TABSEFIP where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TABSEFIP',
      DirectoryListBox1.Directory, 'TABSEFIP', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TABASSOC where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TABASSOC',
      DirectoryListBox1.Directory, 'TABASSOC', dmadofinan.UD_MAPCLIENTE);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CLTCODIG where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'CLTCODIG',
      DirectoryListBox1.Directory, 'CLTCODIG', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CATEGORIA where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'CATEGORIA',
      DirectoryListBox1.Directory, 'CATEGORIA', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM INDICES where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'INDICES',
      DirectoryListBox1.Directory, 'INDICES', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

    Grave_RecompoeId('CLTCAD', DirectoryListBox1.Directory);
    Grave_RecompoeId('CLTFILHO', DirectoryListBox1.Directory);
    Grave_RecompoeId('CLTREAJ', DirectoryListBox1.Directory);
    Grave_RecompoeId('REAJUSTE', DirectoryListBox1.Directory);
    Grave_RecompoeId('FERIAS', DirectoryListBox1.Directory);

    strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

    // Condição setor que é comum a todos
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    AdoFolha := TAdoDataset.Create(Self);
    str := ' Select * from NOVACLTFOLHA as CLTFOLHA where id = null';
    AdoFolha := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoFolha);

    strcondicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      strcondicao := strcondicao + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast(AdoFolha, strcondicao, 'CLTFOLHA',
      DirectoryListBox1.Directory, 'NOVACLTFOLHA', dmadofinan.UD_MAPCLIENTE);

    Grave_RecompoeId('CLTFOLHA', DirectoryListBox1.Directory);

    AdoFolha.Destroy;

  except
    result := false;
  end;

end;

function TFrmExporta.CopiaTabelaCondicional(nometabela, condicao: string;
  reponhaID: Boolean = false): Boolean;
var
  adoOrigem: TAdoDataset;
  str: string;
begin
  result := true;
  adoOrigem := TAdoDataset.Create(nil);
  try
  //  str := ' Select * from ' + nometabela + ' where Id =null ';
    try
    //  adoOrigem := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoOrigem);

      CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
            DirectoryListBox1.Directory);

       SQLGrave_AtualizandoFast(adoOrigem, condicao, nometabela,
            DirectoryListBox1.Directory, nometabela,
            dmadofinan.UD_MAPCLIENTE);

     // Grave_AtualizandoFast(adoOrigem, condicao, nometabela,
       // DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

      if reponhaID or (condicao <> '') then
        Grave_RecompoeId(nometabela, DirectoryListBox1.Directory);

    except
      result := false;
    end;
  finally
    adoOrigem.Destroy;

  end;

end;


function TFrmExporta.CopiaTabela(nometabela, condicao: string
  ): Boolean;
var
  adoOrigem: TAdoDataset;
  str: string;
begin
  result := true;
  adoOrigem := TAdoDataset.Create(nil);
  try
    try
      CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
            DirectoryListBox1.Directory);

       SQLGrave_AtualizandoFast(adoOrigem, condicao, nometabela,
            DirectoryListBox1.Directory, nometabela,
            dmadofinan.UD_MAPCLIENTE);
    except
      result := false;
    end;
  finally
    adoOrigem.Destroy;

  end;

end;





function TFrmExporta.ExportaProducao: Boolean;

var
  tsetor: string;
  i, icheck: integer;
  // arrayjson: TJSonArray;
  // adoTipoProd, adoCtaCentr, AdoVendas, AdoLote, AdoSegue,
  // AdoProduto: TADODataSet;

  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabela, condicao: string;
begin

  result := true;
  try

    // Condição setor que é comum a todos
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    // grava as tabelas
    nometabela := 'TIPOPROD';
    condicao := '';
    // if (TabelasDBF.IndexOf(nometabela) <> -1) then
   // begin
      if not CopiaTabelaCondicional(nometabela, condicao) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);
   // end
  //  else
    //  ShowMessage('falta tabela:' + nometabela);

    nometabela := 'CATPROD';
    condicao := '';
    //if (TabelasDBF.IndexOf(nometabela) <> -1) then
    //begin
      if not CopiaTabelaCondicional(nometabela, condicao) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);
   // end
   // else
     // ShowMessage('falta tabela:' + nometabela);
     // tirei VENDAS
   { // condicao de periodo
    strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

    nometabela := 'VENDAS';
    condicao := strcondicaoperiodo;
    //if (TabelasDBF.IndexOf(nometabela) <> -1) then
   // begin
      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);
   // end
   // else
    //  ShowMessage('falta tabela:' + nometabela);
    }
    nometabela := 'CTACENTR';
    condicao := strcondicaoperiodo;
   // if (TabelasDBF.IndexOf(nometabela) <> -1) then
   // begin
      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);
   // end
   // else
     // ShowMessage('falta tabela:' + nometabela);

    nometabela := 'SEGUE';
    condicao := strcondicaoperiodo;
      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'PRODUTO';
    // a condição em produto muda porcausa do DATAP...
    strcondicaoperiodo := ' (DATAP >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) AND (DATAP <= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + '''))';
    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'LOTE';
    strcondicaoperiodo := ' DTA_ENT BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''')  ' + ' AND ' +
      ' CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';

    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'TRIAG_MOV';
    strcondicaoperiodo := ' DTA_ENT BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''')  ' + ' AND ' +
      ' CTOD(''' + FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';

    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'FERDADOS';
    strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'FERGERAL';
    strcondicaoperiodo := ' (INICIO_FER >= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) +
      ''')) AND (FIM_FER <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

    nometabela := 'FRUTADLT';
    strcondicaoperiodo := ' (DTACOMPRA >= CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) +
      ''')) AND (DTACOMPRA<= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

    condicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      condicao := condicao + ' AND ' + strcondicaosetor;

      if not CopiaTabelaCondicional(nometabela, condicao, true) then
        ShowMessage('Fracasso na Copia da tabela:' + nometabela);

  except
    result := false;
  end;


end;

function TFrmExporta.ExportaPonto: Boolean;

var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;

  AdoPonto: TAdoDataset;
  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  DtaPonto1, DtaPonto2: TDateTime;
begin

  result := true;
  try

    AdoPonto := TAdoDataset.Create(Self);
    // Condição setor que é comum a todos

    DtaPonto1 := DiadoPonto(dtData1.Date, _DIADASEMANA);
    DtaPonto2 := DiadoPonto(dtData2.Date, _DIADASEMANA);
    if DtaPonto1 > dtData1.Date then
    begin
      DtaPonto1 := DtaPonto1 - 7;
    end;

    // ShowMessage('Pontos:'+FormatDateTime('dd/mm/yyyy',dtaPonto1)+ ' a '+ FormatDateTime('dd/mm/yyyy',dtaPonto2));

    strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      DtaPonto1) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      DtaPonto2) + '''))';

    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    /// PONTO
    str := ' Select * from CLTPONTO where id = null';
    AdoPonto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoPonto);

    strcondicao := strcondicaoperiodo;
    if (strcondicaosetor <> '') then
      strcondicao := strcondicao + ' AND ' + strcondicaosetor;

    Grave_AtualizandoFast(AdoPonto, strcondicao, 'CLTPONTO',
      DirectoryListBox1.Directory, 'CLTPONTO', dmadofinan.UD_MAPCLIENTE);

    // Reatualize ID único para todos
    Grave_RecompoeId('CLTPONTO', DirectoryListBox1.Directory);

  except
    result := false;
  end;
  AdoPonto.Destroy;
end;

function TFrmExporta.ExportaAlmoxarifado: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoCadest, AdoMovEst, adoDeposito, adoClassMat: TAdoDataset;
  str: string;
  strcondicao, strcondicaosetor, tor, strcondicaoperiodo: string;
  dataSaldo, dataref: Tdate;
  AdoSaldoDeposito: TAdoDataset;
begin

  // datareferencia dos saldos depositos...
  dataref := strtodate('01/01/2000'); //

  result := true;
  try

    AdoCadest := TAdoDataset.Create(Self);
    AdoMovEst := TAdoDataset.Create(Self);
    adoDeposito := TAdoDataset.Create(Self);
    adoClassMat := TAdoDataset.Create(Self);

    { datasaldo := dtData1.Date - 60;
      datasaldo := UltimodiaMes(datasaldo);

      AdoSaldoDeposito := TADODataSet.Create(Self);
      str := 'SELECT movest.deposito, movest.cod ,cadest.sc as descricao, cadest.unid,'+
      'CTOD(' +QuotedStr(FormatDateTime('mm/dd/yyyy',datasaldo)) + ') as datasaldo, ' +
      ' SUM(iif((tipo=''E''),movest.quant,movest.quant*-1)) AS totquant ' +
      ' FROM movest,cadest  where (movest.cod = cadest.cod) and ' +
      ' movest.DATA >= CTOD(' + QuotedStr(FormatDateTime('mm/dd/yyyy', dataref)) +
      ') ' + ' AND movest.DATA <= CTOD(' +
      QuotedStr(FormatDateTime('mm/dd/yyyy', datasaldo)) + ') ' +
      '  GROUP BY deposito, movest.cod,cadest.sc,cadest.unid,datasaldo  ORDER BY deposito, movest.cod ';

      AdoSaldoDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      AdoSaldoDeposito);

      // para criar uma tabela (em disco) virtual saldo ou outro tipo...
      Grave_AtualizandoFast(AdoSaldoDeposito, strcondicao, 'SDMOVEST',
      DirectoryListBox1.Directory, 'SDMOVEST', dmadofinan.UD_MAPCLIENTE,true,true);


      strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';

      strcondicaoperiodo := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      datasaldo + 1) + ''')) AND (DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + '''))';
    }
    strcondicaoperiodo := '';

    // Condição setor que é comum a todos
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    str := ' Select * from MOVEST where id = null';

    AdoMovEst := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoMovEst);

    strcondicao := strcondicaoperiodo;

    { if (strcondicaosetor <> '') then
      begin
      if (strcondicaoperiodo <> '') then
      strcondicao := strcondicao + ' AND ' + strcondicaosetor
      else
      strcondicao := strcondicaosetor;

      end;
    }

    // tirei os setores do movest...
    // if (strcondicaosetor <> '') then
    // strcondicao := strcondicao + ' AND ' + strcondicaosetor;

    strcondicao := '';
    Grave_AtualizandoFast(AdoMovEst, strcondicao, 'MOVEST',
      DirectoryListBox1.Directory, 'MOVEST', dmadofinan.UD_MAPCLIENTE);
    // Reatualize ID único Somente para MOVEST
    Grave_RecompoeId('MOVEST', DirectoryListBox1.Directory);

    strcondicao := '';
    str := ' Select * from CADEST where id = null ';
    AdoCadest := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', AdoCadest);
    Grave_AtualizandoFast(AdoCadest, strcondicao, 'CADEST',
      DirectoryListBox1.Directory, 'CADEST', dmadofinan.UD_MAPCLIENTE);

    str := ' Select * from ARMAZEM where id = null';
    adoDeposito := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoDeposito);
    Grave_AtualizandoFast(adoDeposito, strcondicao, 'ARMAZEM',
      DirectoryListBox1.Directory, 'ARMAZEM', dmadofinan.UD_MAPCLIENTE);

    str := ' Select * from CLASSMAT where id = null';
    adoClassMat := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoClassMat);
    Grave_AtualizandoFast(adoClassMat, strcondicao, 'CLASSMAT',
      DirectoryListBox1.Directory, 'CLASSMAT', dmadofinan.UD_MAPCLIENTE);
    adoClassMat.Destroy;

    adoClassMat := TAdoDataset.Create(Self);
    str := ' Select * from PLACON where id = null';
    adoClassMat := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoClassMat);
    Grave_AtualizandoFast(adoClassMat, strcondicao, 'PLACON',
      DirectoryListBox1.Directory, 'PLACON', dmadofinan.UD_MAPCLIENTE);

  except
    result := false;
  end;
  AdoMovEst.Destroy;
  AdoCadest.Destroy;
  adoDeposito.Destroy;
  adoClassMat.Destroy;

end;

function TFrmExporta.ExportaOrg: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoPlantio, AdoNovoPlantio, AdoAreas, AdoQuadras,
    AdoSetores: TAdoDataset;
  strcondicao, strcondicaosetor, tor: string;
begin

  result := true;
  try

    strcondicao := '';
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM NEGOCIO WHERE id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'NEGOCIO',
      DirectoryListBox1.Directory, 'NEGOCIO', dmadofinan.UD_MAPCLIENTE);
    AdoLocal.Destroy;

    // Condição setor pra tabela SETOR
    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (COD = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    // ' (alltrim(dtos(Fim )) = '''' )'
    strcondicao := strcondicaosetor;

    AdoSetores := TAdoDataset.Create(Self);
    AdoSetores := DevolveQuery('select * From Setores where  id = null',
      dmadofinan.PATH_TRABALHO, '', AdoSetores);
    Grave_AtualizandoFast(AdoSetores, strcondicao, 'SETORES',
      DirectoryListBox1.Directory, 'SETORES', dmadofinan.UD_MAPCLIENTE);

    strcondicaosetor := '';
    // segue// ctacentr//cltfolha (porque strcondicao é a mesma
    tor := '';
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;
      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;

      strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
        QuotedStr(tsetor) + ' ) ';
      if (tor = '') then
        tor := ' OR ';
    end;
    if (CheckSetores.Items.Count > 1) then
      strcondicaosetor := ' ( ' + strcondicaosetor + ' ) ';

    strcondicao := strcondicaosetor;

    AdoQuadras := TAdoDataset.Create(nil);
    AdoQuadras := DevolveQuery('select * FROM QUADRAS WHERE id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoQuadras);
    Grave_AtualizandoFast(AdoQuadras, strcondicao, 'QUADRAS',
      DirectoryListBox1.Directory, 'QUADRAS', dmadofinan.UD_MAPCLIENTE);

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('select * From GLEBAS where id = null ',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'GLEBAS',
      DirectoryListBox1.Directory, 'GLEBAS', dmadofinan.UD_MAPCLIENTE);

    AdoPlantio := TAdoDataset.Create(nil);

    AdoPlantio := DevolveQuery('select * FROM PLANTIO WHERE id = null',
      dmadofinan.PATH_TRABALHO, '', AdoPlantio);
    Grave_AtualizandoFast(AdoPlantio, strcondicao, 'PLANTIO',
      DirectoryListBox1.Directory, 'PLANTIO', dmadofinan.UD_MAPCLIENTE);

    AdoNovoPlantio := TAdoDataset.Create(nil);

    try
      AdoNovoPlantio :=
        DevolveQuery('select * FROM NOVOPLANTIO where id = null',
        dmadofinan.PATH_TRABALHO, '', AdoNovoPlantio);

      Grave_AtualizandoFast(AdoNovoPlantio, strcondicao, 'NOVOPLANTIO',
        DirectoryListBox1.Directory, 'NOVOPLANTIO', dmadofinan.UD_MAPCLIENTE);

    except
      ShowMessage('ERRO NOVOPLANTIO');
    end;
    AdoAreas := TAdoDataset.Create(nil);

    AdoAreas := DevolveQuery('select * FROM AREAS where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoAreas);
    strcondicao := ''; // area não tem setores
    Grave_AtualizandoFast(AdoAreas, strcondicao, 'AREAS',
      DirectoryListBox1.Directory, 'AREAS', dmadofinan.UD_MAPCLIENTE);

  except
    result := false;
  end;

end;

procedure TFrmExporta.cbProducaoClick(Sender: TObject);
begin
  { with (Sender as TCheckBox) do
    begin
    if checked  then
    GroupBox3.Visible := true
    else
    GroupBox3.Visible := false;
    end;
  }

end;

function TFrmExporta.ExportaCltPonto: Boolean;
begin
  result := true;
  try
    if FileExists(DirectoryListBox1.Directory + '\' + 'CLTPONTO.DBF') then
    begin
      if Application.MessageBox(PwideChar('Existe CLTPONTO.DBF no ' +
        DirectoryListBox1.Directory + '. Sobreescreve?'), 'Decida', MB_YESNO) = IDNO
      then
        Exit;
    end;

    CrieAdoTabela('CLTPONTO.DBF', DirectoryListBox1.Directory);
  except
    result := false;
  end;

end;

function TFrmExporta.ExportaModelo: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal: TAdoDataset;
  strcondicao: string;
begin

  result := true;
  try

    { CrieAdoTabela('CULTURA.DBF', DirectoryListBox1.Directory);
      CrieAdoTabela('VARIED.DBF', DirectoryListBox1.Directory);
      CrieAdoTabela('CAVALO.DBF', DirectoryListBox1.Directory);

      CrieAdoTabela('MODELO.DBF', DirectoryListBox1.Directory);
      CrieAdoTabela('SERVIC.DBF', DirectoryListBox1.Directory);
      CrieAdoTabela('TIPOMOV.DBF', DirectoryListBox1.Directory);
      CrieAdoTabela('CATPROD.DBF', DirectoryListBox1.Directory); }

    strcondicao := '';
    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CULTURA where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'CULTURA',
      DirectoryListBox1.Directory, 'CULTURA', dmadofinan.UD_MAPCLIENTE);

    // GraveTabela(AdoLocal, 'CULTURA', DirectoryListBox1.Directory);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM VARIED where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'VARIED',
      DirectoryListBox1.Directory, 'VARIED', dmadofinan.UD_MAPCLIENTE);

    // GraveTabela(AdoLocal, 'VARIED', DirectoryListBox1.Directory);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CAVALO where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'CAVALO',
      DirectoryListBox1.Directory, 'CAVALO', dmadofinan.UD_MAPCLIENTE);

    // GraveTabela(AdoLocal, 'CAVALO', DirectoryListBox1.Directory);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM MODELO where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'MODELO',
      DirectoryListBox1.Directory, 'MODELO', dmadofinan.UD_MAPCLIENTE);

    // GraveTabela(AdoLocal, 'MODELO', DirectoryListBox1.Directory);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM SERVIC where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);

    Grave_AtualizandoFast(AdoLocal, strcondicao, 'SERVIC',
      DirectoryListBox1.Directory, 'SERVIC', dmadofinan.UD_MAPCLIENTE);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM TIPOMOV where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'TIPOMOV',
      DirectoryListBox1.Directory, 'TIPOMOV', dmadofinan.UD_MAPCLIENTE);
    AdoLocal.Destroy;

    AdoLocal := TAdoDataset.Create(Self);
    AdoLocal := DevolveQuery('Select * FROM CATPROD where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
    Grave_AtualizandoFast(AdoLocal, strcondicao, 'CATPROD',
      DirectoryListBox1.Directory, 'CATPROD', dmadofinan.UD_MAPCLIENTE);

    AdoLocal.Destroy;

  except
    result := false;
  end;

end;

function TFrmExporta.TabelasExporta: Boolean;
var
  teste: Boolean;
  i, j: integer;
  tdir: string;
  velhoCursor: TCursor;

begin

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  result := false;
  for i := 0 to ListaDBF_TRABALHO.Count - 1 do
  begin
    if FileExists(DirectoryListBox1.Directory + '\' + ListaDBF_TRABALHO[i]) then
      continue;

    CrieAdoTabela(ListaDBF_TRABALHO[i], DirectoryListBox1.Directory);

  end;

  {
    procedure TForm1.btnCreateClick(Sender: TObject);
    begin
    try
    // Create directory to specified path
    TDirectory.CreateDirectory(edSourcePath.Text);
    except
    // Catch the possible exceptions
    MessageDlg('Incorrect path', mtError, [mbOK], 0);
    end;
    end;

  }

  result := true;
  Screen.Cursor := velhoCursor;
end;
{
function TFrmExporta.ExportaParc: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoDetalhe, AdoContrato, AdoPrgArea: TAdoDataset;
begin

  result := true;
  try

    CrieAdoTabela('PARCEIRO.DBF', DirectoryListBox1.Directory);
    CrieAdoTabela('FAMILIA.DBF', DirectoryListBox1.Directory);
    CrieAdoTabela('CONTRATO.DBF', DirectoryListBox1.Directory);
    CrieAdoTabela('PRGAREA.DBF', DirectoryListBox1.Directory);

    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not CheckSetores.Checked[icheck] then
        continue;

      tsetor := NovoObj(CheckSetores.Items.Objects[icheck]).cod;
      AdoLocal := TAdoDataset.Create(Self);

      AdoLocal := DevolveQuery
        ('select DISTINCT pa.COD,pa.NOME,pa.DATA,CIDENT,CPF,NASC,BAIXA,pa.GLEBA,FAMILIA,AGREG,MOBATIVA,CARTTRAB,RESID,ECIVIL '
        + '  from parceiro pa, contrato con,glebas gle where (pa.cod = con.cod) and '
        + ' (gle.cod = con.gleba) and (gle.setor = ''' + tsetor + ''')',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);
      GraveTabela(AdoLocal, 'PARCEIRO', DirectoryListBox1.Directory);

      AdoContrato := TAdoDataset.Create(nil);

      AdoContrato := DevolveQuery('select * FROM CONTRATO',
        dmadofinan.PATH_TRABALHO, '', AdoContrato);

      AdoPrgArea := TAdoDataset.Create(nil);
      AdoPrgArea := DevolveQuery('select * FROM PRGAREA WHERE (COD = ''' +
        AdoLocal.fieldbyName('COD').AsString + ''')', dmadofinan.PATH_TRABALHO,
        '', AdoPrgArea);

      AdoLocal.First;
      while not AdoLocal.eof do
      begin
        AdoDetalhe := TAdoDataset.Create(nil);
        AdoDetalhe := DevolveQuery('select * FROM FAMILIA WHERE (COD = ''' +
          AdoLocal.fieldbyName('COD').AsString + ''')',
          dmadofinan.PATH_TRABALHO, '', AdoDetalhe);
        GraveTabela(AdoDetalhe, 'FAMILIA', DirectoryListBox1.Directory);
        // AdoDetalhe := TADODataSet.Create(nil);
        AdoContrato.Filter := '(COD = ''' + AdoLocal.fieldbyName('COD')
          .AsString + ''')';
        AdoContrato.Filtered := true;
        // AdoDetalhe := DevolveQuery('select * FROM CONTRATO WHERE (COD = '''
        // + AdoLocal.fieldbyName('COD').AsString + ''')',
        // dmadofinan.PATH_TRABALHO, '', AdoDetalhe);
        GraveTabela(AdoContrato, 'CONTRATO', DirectoryListBox1.Directory);
        // AdoDetalhe := TADODataSet.Create(nil);
        AdoPrgArea.Filter := '(COD = ''' + AdoLocal.fieldbyName('COD')
          .AsString + ''')';
        AdoPrgArea.Filtered := true;
        GraveTabela(AdoPrgArea, 'PRGAREA', DirectoryListBox1.Directory);

        AdoLocal.next;
      end;
      AdoLocal.Destroy;

    end;
  except
    result := false;
  end;

end;
 }
end.
