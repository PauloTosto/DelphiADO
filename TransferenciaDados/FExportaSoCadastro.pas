unit FExportaSoCadastro;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  System.JSON,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, funcoes_exporta_apoio, funcoes_conversao, CriaTabelas_Movimento;
// , DBTables

type

  TFrmExportaSoCadastro = class(TForm)
    GroupBox1: TGroupBox;
    cbTrab: TCheckBox;
    SpeedButton1: TSpeedButton;
    Label5: TLabel;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    QrGeral: TADODataSet;
    QrDetalhe: TADODataSet;
    ADODataSet1: TADODataSet;
    CbModelo: TCheckBox;
    cbOrg: TCheckBox;
    cbProducao: TCheckBox;

    GroupBox3: TGroupBox;
    dtData1: TDateTimePicker;
    cbAlmoxarifado: TCheckBox;
    SpeedButton3: TSpeedButton;
    sbPreparar: TSpeedButton;
    dtTime1: TDateTimePicker;
    Label2: TLabel;
    CheckSelecao: TCheckListBox;
    cbTabelasIniciais: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SpeedButton3Click(Sender: TObject);
    procedure sbPrepararClick(Sender: TObject);
  private
    { Private declarations }
    function ExportaTrab: Boolean;
    function ExportaTabelasIniciais: Boolean;

    function ExportaOrg: Boolean;
    // function ExportaParc: Boolean;
    function ExportaModelo: Boolean;
    function ExportaProducao: Boolean;
    function ExportaAlmoxarifado: Boolean;
    function TabelasExporta: Boolean;
    function CopiaTabelaCondicional(nometabela, condicao: string;
      reponhaID: Boolean = false): Boolean;

    function ReportFileTimes(const FileName: string): TDateTime;

  public
    TabelasDBF: TStrings;
    ListaDBF_TRABALHO: TStrings;
    { Public declarations }
  end;

  NovoObj = class(TObject)
    cod: string;
    tabela: string;
    tipotabela: string;
    datamodifida: TDateTime;
  end;

const
  _DIADASEMANA = 'Quinta';

const
  _NOVODIR = 'DADOSCADASTRO';

var
  FrmExportaSoCadastro: TFrmExportaSoCadastro;

implementation

uses u_dmAdoFinan;
{$R *.dfm}

procedure TFrmExportaSoCadastro.FormCreate(Sender: TObject);
var
  guarde: NovoObj;
begin

  TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Exit;
  end;

  ListaDBF_TRABALHO := TStringList.Create;

  dtData1.Date := PrimeiroDiaMes(Date);
  dtTime1.Time := 0;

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
        Items.AddObject(fieldbyName('COD').AsString + ' ' +
          fieldbyName('DESCRI').AsString, guarde);
        // CheckListBox1.Items.AddObject(fieldbyName('COD').AsString+' ' + fieldbyName('DSC').asString,guarde);
        next;
      end;
  end;

end;

function TFrmExportaSoCadastro.ReportFileTimes(const FileName: string)
  : TDateTime;

  procedure ReportTime(const Name: string; const FileTime: TFileTime);
  var
    SystemTime, LocalTime: TSystemTime;
  begin
    if not FileTimeToSystemTime(FileTime, SystemTime) then
      RaiseLastOSError;
    if not SystemTimeToTzSpecificLocalTime(nil, SystemTime, LocalTime) then
      RaiseLastOSError;
  end;

var
  fad: TWin32FileAttributeData;
  adata: TFileTime;
begin
  result := 0;
  if not GetFileAttributesEx(PChar(FileName), GetFileExInfoStandard, @fad) then
    RaiseLastOSError;

  adata := fad.ftLastWriteTime;

  result := FileTimetoDateTime(fad.ftLastWriteTime);
  // Result.AddObject('Created', fad.ftCreationTime);
  // Result.AddObject('Modified', fad.ftLastWriteTime);
  // Result.AddObject('Accessed', fad.ftLastAccessTime);
end;

procedure TFrmExportaSoCadastro.sbPrepararClick(Sender: TObject);
var
  lista: TStrings;
  velhoCursor: TCursor;
  ListaArq: TStrings;
  datatimecompara, datatimetabela: TDateTime;
  oguarde: NovoObj;
  i: integer;
  literal: string;
begin
  //
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  if (not cbOrg.Checked) and (not cbTrab.Checked) and (not CbModelo.Checked) and
    (not cbProducao.Checked) and (not cbAlmoxarifado.Checked) then
  begin
    ShowMessage('Escolha Algum Item');
    Screen.Cursor := velhoCursor;
    Exit;
  end;


  // TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  CheckSelecao.Clear;
  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Screen.Cursor := velhoCursor;
    Exit;
  end;
  dtData1.Time := dtTime1.Time;

  datatimecompara := dtData1.Date;

  ListaArq := TStringList.Create;
  

  if cbTrab.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CLTCAD');
      ListaArq.Add('CLTFILHO');
      ListaArq.Add('CLTREAJ');
      ListaArq.Add('REAJUSTE');
      ListaArq.Add('FERIAS');
      ListaArq.Add('TABINSS');
      ListaArq.Add('SALFAM');
      ListaArq.Add('TABSAL');
      ListaArq.Add('TABIR');
      ListaArq.Add('IRDEDU');
      ListaArq.Add('IRDEPEND');
      ListaArq.Add('OBSSEFIP');
      ListaArq.Add('TABSEFIP');
      ListaArq.Add('TABASSOC');
      ListaArq.Add('CLTCODIG');
      ListaArq.Add('CATEGORIA');
      ListaArq.Add('INDICES');
      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          // datatimetabela := ReportFileTimes(dmadofinan.UD_MAPCLIENTE
          // + '\' +'DADOS\'+ ListaArq[i] + '.DBF');
          // if datatimetabela >= datatimecompara then
          // begin
          datatimetabela := dtData1.Date;
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Trabalho';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbTabelasIniciais.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CLTPONTO');
      ListaArq.Add('MOVEST');
      ListaArq.Add('NOVACLTFOLHA');
      ListaArq.Add('LOTE');
      ListaArq.Add('TRIAG_MOV');
      ListaArq.Add('PRODUTO');
      ListaArq.Add('CTACENTR');
      ListaArq.Add('VENDAS');
      ListaArq.Add('FRUTADLT');
      // desuso
      ListaArq.Add('CONTRATO');
      ListaArq.Add('FAMILIA');
      ListaArq.Add('PARCEIRO');
      ListaArq.Add('PRGAREA');

      ListaArq.Add('CLTADIAN');
      ListaArq.Add('GERPLANO');
      ListaArq.Add('SALGERAL');

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          // datatimetabela := ReportFileTimes(dmadofinan.UD_MAPCLIENTE
          // + '\' +'DADOS\'+ ListaArq[i] + '.DBF');
          // if datatimetabela >= datatimecompara then
          // begin
          datatimetabela := dtData1.Date;
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Tabelas INICIAIS(vazias)';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbOrg.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('NEGOCIO');
      ListaArq.Add('SETORES');
      ListaArq.Add('QUADRAS');
      ListaArq.Add('GLEBAS');
      ListaArq.Add('PLANTIO');
      ListaArq.Add('NOVOPLANTIO');
      ListaArq.Add('AREAS');
      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Estrutura';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbProducao.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('TIPOPROD');
      ListaArq.Add('CATPROD');
      ListaArq.Add('SEGUE');

      // do sistema pareceria (descontinuado)

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Produto';
          oguarde.datamodifida := datatimetabela;
          // literal := oguarde.tabela+'    Ultima Alteração:'+
          // formatDateTime('dd/mm/yyyy hh:nn:ss',oguarde.datamodifida) +'   '+oguarde.tipotabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  if cbAlmoxarifado.Checked then
  begin
    try
      ListaArq.Clear;
      ListaArq.Add('CADEST');
      ListaArq.Add('ARMAZEM');
      ListaArq.Add('CLASSMAT');
      ListaArq.Add('PLACON');

      for i := 0 to ListaArq.Count - 1 do
      begin
        try
          datatimetabela := dtData1.Date;
          // ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\' +
          // 'DADOS\' + ListaArq[i] + '.DBF');

          // if datatimetabela >= datatimecompara then
          // begin
          oguarde := NovoObj.Create;
          oguarde.tabela := ListaArq[i];
          oguarde.tipotabela := 'Insumos';
          oguarde.datamodifida := datatimetabela;

          literal := Format('%s  %s  %s',
            [formatDateTime('dd/mm/yyyy ', oguarde.datamodifida),
            oguarde.tipotabela, oguarde.tabela]);
          CheckSelecao.AddItem(literal, oguarde);
          CheckSelecao.Checked[CheckSelecao.Count - 1] := true;
          // end;

        except

        end;
      end;

    except
      ShowMessage('Falha na Exportação de Trabalhadores e Parceiros');
    end;

  end;

  Screen.Cursor := velhoCursor;
end;

procedure TFrmExportaSoCadastro.ExportarClick(Sender: TObject);
var
  tsetor: string;
  i: integer;

  velhoCursor: TCursor;
  novodiretorio: string;
begin

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  // out/2018
  // if not DirectoryExists(dmadofinan.UD_MAPCLIENTE) then
  // begin
  // ShowMessage('Para esta operação Preciso de um Diretorio Mapeado Válido');
  // Exit;
  // end;
  TabelasExporta;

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
    (not cbProducao.Checked) and (not cbAlmoxarifado.Checked) then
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

  try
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

    if cbTabelasIniciais.Checked then
    begin
      try
        ExportaTabelasIniciais;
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

  finally
    Screen.Cursor := velhoCursor;
  end;


  // exporta toda as restantes

end;

procedure TFrmExportaSoCadastro.SpeedButton1Click(Sender: TObject);
begin
  cbOrg.Checked := true;
  // cbParc.Checked := true;
  cbTrab.Checked := true;
  CbModelo.Checked := true;
  cbAlmoxarifado.Checked := true;
  cbProducao.Checked := true;
 // cbTabelasIniciais.Checked := true;

  // cbEstrutura.Checked := true;
end;

procedure TFrmExportaSoCadastro.SpeedButton3Click(Sender: TObject);
begin
  cbOrg.Checked := false;
  // cbParc.Checked := true;
  cbTrab.Checked := false;
  CbModelo.Checked := false;
  cbAlmoxarifado.Checked := false;
  cbProducao.Checked := false;
 // cbTabelasIniciais.Checked := false;

end;

procedure TFrmExportaSoCadastro.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmExportaSoCadastro.ExportaTrab: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoFolha: TADODataSet;
  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabelajoin, condicaojoin: string;
  ListaChecked: TStrings;
begin

  result := true;
  try

    strcondicaosetor := '';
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

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'TRABALHO'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    for i := 0 to ListaChecked.Count - 1 do
    begin

      if (ListaChecked[i] <> 'CLTFILHO') and (ListaChecked[i] <> 'CLTREAJ') and
        (ListaChecked[i] <> 'REAJUSTE') and (ListaChecked[i] <> 'FERIAS') then
      begin
        try
          if (ListaChecked[i] = 'CLTCAD') then
            strcondicao := strcondicaosetor
          else
            strcondicao := '';
          AdoLocal := TADODataSet.Create(Self);
          AdoLocal := DevolveQuery('Select * FROM ' + ListaChecked[i] +
            ' where id = null ', dmadofinan.PATH_TRABALHO, '', AdoLocal);

          CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
            DirectoryListBox1.Directory);

          SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
            DirectoryListBox1.Directory, ListaChecked[i],
            dmadofinan.UD_MAPCLIENTE);

          // Grave_AtualizandoFast(AdoLocal, strcondicao, ListaChecked[i],
          // DirectoryListBox1.Directory, ListaChecked[i],
          // dmadofinan.UD_MAPCLIENTE);
          AdoLocal.Destroy;
        except
          ShowMessage('Erro Gravação ' + ListaChecked[i]);
          Exit;
        end;
      end;

    end;

    if (ListaChecked.IndexOf('CLTFILHO') <> -1) then
    begin
      /// CONDIçAO COM JOIN
      AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM CLTFILHO where id = null ',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' + ' AS ' +
          nometabelajoin + ' WHERE (CLTFILHO.CODCAD = CLTCAD.CODCAD) AND ' +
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

      i := ListaChecked.IndexOf('CLTFILHO');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);


      // Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'CLTFILHO',
      // DirectoryListBox1.Directory, 'CLTFILHO', nometabelajoin, condicaojoin,
      // dmadofinan.UD_MAPCLIENTE);

      Grave_RecompoeId('CLTFILHO', DirectoryListBox1.Directory);

      AdoLocal.Destroy;

    end;
    if (ListaChecked.IndexOf('CLTREAJ') <> -1) then
    begin

      /// CONDIçAO COM JOIN
      AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM CLTREAJ where id = null ',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' +
          ' WHERE (CLTREAJ.TRAB = CLTCAD.CODCAD) AND ' +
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

      condicaojoin := ' (CLTREAJ.TRAB = cltcad.codcad) '; // AND '+
      // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;
      i := ListaChecked.IndexOf('CLTREAJ');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

      // Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'CLTREAJ',
      // DirectoryListBox1.Directory, 'CLTREAJ', nometabelajoin, condicaojoin,
      // dmadofinan.UD_MAPCLIENTE);
      Grave_RecompoeId('CLTREAJ', DirectoryListBox1.Directory);

      AdoLocal.Destroy;
    end;

    if (ListaChecked.IndexOf('REAJUSTE') <> -1) then
    begin
      /// CONDIçAO COM JOIN
      AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM REAJUSTE where id = null ',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM CLTCAD ' +
          ' WHERE (REAJUSTE.TRAB = CLTCAD.CODCAD) AND ' +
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

      condicaojoin := ' (REAJUSTE.TRAB = cltcad.codcad) '; // AND '+
      // ' (ALLTRIM(DTOS(CLTCAD.DEMI)) = '''') ';

      if (strcondicaosetor <> '') then
        condicaojoin := condicaojoin + ' AND ' + strcondicaosetor;

      i := ListaChecked.IndexOf('REAJUSTE');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

      Grave_RecompoeId('REAJUSTE', DirectoryListBox1.Directory);

      AdoLocal.Destroy;

    end;
    /// CONDIçAO COM JOIN
    if (ListaChecked.IndexOf('FERIAS') <> -1) then
    begin

      AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM FERIAS where id = null ',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);
      // condicao normal para exclusao eventual
      // codicao para deleção

      // mondagem da condicao join
      nometabelajoin := 'CLTCAD';

      strcondicao := '';
      if (strcondicaosetor <> '') then
        strcondicao := ' Exists (Select CODCAD FROM ' + nometabelajoin +
          ' WHERE (FERIAS.COD = CLTCAD.CODCAD) AND ' + strcondicaosetor + ' ) ';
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

      i := ListaChecked.IndexOf('FERIAS');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

      // Grave_AtualizandoFast_Join(AdoLocal, strcondicao, 'FERIAS',
      // DirectoryListBox1.Directory, 'FERIAS', nometabelajoin, condicaojoin,
      // dmadofinan.UD_MAPCLIENTE);
      Grave_RecompoeId('FERIAS', DirectoryListBox1.Directory);

      AdoLocal.Destroy;
    end;
    // Devo Incluir Todas as Tabelas Auxxiliares :
    // Grave_RecompoeId('CLTCAD', DirectoryListBox1.Directory);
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

  except
    result := false;
  end;

end;

function TFrmExportaSoCadastro.ExportaTabelasIniciais: Boolean;
var
  ListaArq: TStrings;
  i: integer;
begin
  ListaArq := TStringList.Create;
  ListaArq.Add('CLTPONTO');
  ListaArq.Add('MOVEST');
  ListaArq.Add('NOVACLTFOLHA');
  ListaArq.Add('LOTE');
  ListaArq.Add('TRIAG_MOV');
  ListaArq.Add('PRODUTO');
  ListaArq.Add('CTACENTR');
  ListaArq.Add('VENDAS');
  ListaArq.Add('FRUTADLT');
  ListaArq.Add('FERDADOS');
  ListaArq.Add('FERGERAL');


  // pareceria (desuso)
  ListaArq.Add('CONTRATO');
  ListaArq.Add('FAMILIA');
  ListaArq.Add('PARCEIRO');
  ListaArq.Add('PRGAREA');

  ListaArq.Add('CLTADIAN');
  ListaArq.Add('GERPLANO');
  ListaArq.Add('SALGERAL');

  for i := 0 to ListaArq.Count - 1 do
  begin
    if FileExists(DirectoryListBox1.Directory + '\' + ListaArq[i] + '.DBF') then
    begin
      if Application.MessageBox(PwideChar('Existe ' + ListaArq[i] + '.DBF' +
        ' no ' + DirectoryListBox1.Directory + '. Sobreescreve?'), 'Decida',
        MB_YESNO) = IDNO then
        continue;
    end;
    CrieNovoAdoTabela_XP(ListaArq[i], ListaArq[i] + '.DBF',
      DirectoryListBox1.Directory);

  end;

end;

function TFrmExportaSoCadastro.CopiaTabelaCondicional(nometabela,
  condicao: string; reponhaID: Boolean = false): Boolean;
var
  adoOrigem: TADODataSet;
  str: string;
begin
  result := true;
  adoOrigem := TADODataSet.Create(nil);
  try
    str := ' Select * from ' + nometabela + ' where Id =null ';
    try
      // adoOrigem := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoOrigem);

      CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, condicao, nometabela,
        DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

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

function TFrmExportaSoCadastro.ExportaProducao: Boolean;

var
  tsetor: string;
  i, icheck: integer;
  // arrayjson: TJSonArray;
  // adoTipoProd, adoCtaCentr, AdoVendas, AdoLote, AdoSegue,
  // AdoProduto: TADODataSet;

  str: string;
  strcondicao, strcondicaoperiodo, strcondicaosetor, tor: string;
  nometabela, condicao: string;
  ListaChecked: TStrings;
begin

  result := true;
  try

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'PRODUTO'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    if (ListaChecked.IndexOf('TIPOPROD') <> -1) then
    begin

      // grava as tabelas
      nometabela := 'TIPOPROD';
      condicao := '';
      if (TabelasDBF.IndexOf(nometabela) <> -1) then
      begin
        if not CopiaTabelaCondicional(nometabela, condicao) then
          ShowMessage('Fracasso na Copia da tabela:' + nometabela);
      end
      else
        ShowMessage('falta tabela:' + nometabela);
    end;
    if (ListaChecked.IndexOf('CATPROD') <> -1) then
    begin

      nometabela := 'CATPROD';
      condicao := '';
      if (TabelasDBF.IndexOf(nometabela) <> -1) then
      begin
        if not CopiaTabelaCondicional(nometabela, condicao) then
          ShowMessage('Fracasso na Copia da tabela:' + nometabela);
      end
      else
        ShowMessage('falta tabela:' + nometabela);

    end;
    if (ListaChecked.IndexOf('SEGUE') <> -1) then
    begin

      nometabela := 'SEGUE';
      condicao := '';
      if (TabelasDBF.IndexOf(nometabela) <> -1) then
      begin
        if not CopiaTabelaCondicional(nometabela, condicao) then
          ShowMessage('Fracasso na Copia da tabela:' + nometabela);
      end
      else
        ShowMessage('falta tabela:' + nometabela);

    end;

    // condicao de periodo

  except
    result := false;
  end;

end;

function TFrmExportaSoCadastro.ExportaAlmoxarifado: Boolean;
var
  i: integer;
  AdoLocal: TADODataSet;
  str, strcondicao: string;
  ListaChecked: TStrings;
begin

  // datareferencia dos saldos depositos...

  result := true;
  try

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'INSUMOS'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    strcondicao := '';
    for i := 0 to ListaChecked.Count - 1 do
    begin
      try
        // i := ListaChecked.IndexOf('FERIAS');
        CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
          DirectoryListBox1.Directory);

        SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
          DirectoryListBox1.Directory, ListaChecked[i],
          dmadofinan.UD_MAPCLIENTE);

        { AdoLocal := TADODataSet.Create(Self);
          AdoLocal := DevolveQuery('Select * FROM ' + ListaChecked[i] +
          ' where id = null ', dmadofinan.PATH_TRABALHO, '', AdoLocal);
          Grave_AtualizandoFast(AdoLocal, strcondicao, ListaChecked[i],
          DirectoryListBox1.Directory, ListaChecked[i],
          dmadofinan.UD_MAPCLIENTE);
          AdoLocal.Destroy; }
      except
        ShowMessage('Erro Gravação ' + ListaChecked[i]);
        Exit;
      end;

    end;

  except
    result := false;
  end;

end;

function TFrmExportaSoCadastro.ExportaOrg: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal, AdoSetores: TADODataSet;
  strcondicao, strcondicaosetor, tor: string;
  ListaChecked: TStrings;
begin

  result := true;
  try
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

    ListaChecked := TStringList.Create;
    for i := 0 to CheckSelecao.Count - 1 do
    begin
      if CheckSelecao.Checked[i] then
      begin
        if uppercase(NovoObj(CheckSelecao.Items.Objects[i]).tipotabela) = 'ESTRUTURA'
        then
          ListaChecked.Add(NovoObj(CheckSelecao.Items.Objects[i]).tabela);
      end;

    end;

    for i := 0 to ListaChecked.Count - 1 do
    begin

      if (ListaChecked[i] <> 'SETORES') and (ListaChecked[i] <> 'NEGOCIO') then
      begin
        try
          if (ListaChecked[i] = 'AREAS') then
            strcondicao := ''
          else
            strcondicao := strcondicaosetor;;

          CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
            DirectoryListBox1.Directory);

          SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
            DirectoryListBox1.Directory, ListaChecked[i],
            dmadofinan.UD_MAPCLIENTE);

          { AdoLocal := TADODataSet.Create(Self);
            AdoLocal := DevolveQuery('Select * FROM ' + ListaChecked[i] +
            ' where id = null ', dmadofinan.PATH_TRABALHO, '', AdoLocal);
            Grave_AtualizandoFast(AdoLocal, strcondicao, ListaChecked[i],
            DirectoryListBox1.Directory, ListaChecked[i],
            dmadofinan.UD_MAPCLIENTE);
            AdoLocal.Destroy; }
        except
          ShowMessage('Erro Gravação ' + ListaChecked[i]);
          Exit;
        end;
      end;

    end;

    if (ListaChecked.IndexOf('NEGOCIO') <> -1) then
    begin

      strcondicao := '';
      i := ListaChecked.IndexOf('NEGOCIO');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

      { AdoLocal := TADODataSet.Create(Self);
        AdoLocal := DevolveQuery('Select * FROM NEGOCIO WHERE id = null',
        dmadofinan.PATH_TRABALHO, '', AdoLocal);
        Grave_AtualizandoFast(AdoLocal, strcondicao, 'NEGOCIO',
        DirectoryListBox1.Directory, 'NEGOCIO', dmadofinan.UD_MAPCLIENTE);
        AdoLocal.Destroy;
      }
    end;
    if (ListaChecked.IndexOf('SETORES') <> -1) then
    begin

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

      i := ListaChecked.IndexOf('SETORES');
      CrieNovoAdoTabela_XP(ListaChecked[i], ListaChecked[i] + '.DBF',
        DirectoryListBox1.Directory);

      SQLGrave_AtualizandoFast(QrGeral, strcondicao, ListaChecked[i],
        DirectoryListBox1.Directory, ListaChecked[i], dmadofinan.UD_MAPCLIENTE);

      { AdoSetores := TADODataSet.Create(Self);
        AdoSetores := DevolveQuery('select * From Setores where  id = null',
        dmadofinan.PATH_TRABALHO, '', AdoSetores);
        Grave_AtualizandoFast(AdoSetores, strcondicao, 'SETORES',
        DirectoryListBox1.Directory, 'SETORES', dmadofinan.UD_MAPCLIENTE);
      }
    end;

  except
    result := false;
  end;

end;

function TFrmExportaSoCadastro.ExportaModelo: Boolean;
var
  tsetor: string;
  i, icheck, max_id: integer;
  arrayjson: TJSonArray;
  AdoLocal: TADODataSet;
  strcondicao, nometabela: string;
begin

  result := true;
  try

    strcondicao := '';
    // AdoLocal := TADODataSet.Create(Self);
    // AdoLocal := DevolveQuery('Select * FROM CULTURA where id = null',
    // dmadofinan.PATH_TRABALHO, '', AdoLocal);
    // Grave_AtualizandoFast(AdoLocal, strcondicao, 'CULTURA',
    // DirectoryListBox1.Directory, 'CULTURA', dmadofinan.UD_MAPCLIENTE);
    nometabela := 'CULTURA';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal.Destroy;
      AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM VARIED where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'VARIED',
      DirectoryListBox1.Directory, 'VARIED', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy; }
    nometabela := 'VARIED';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM CAVALO where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'CAVALO',
      DirectoryListBox1.Directory, 'CAVALO', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy; }
    nometabela := 'CAVALO';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM MODELO where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'MODELO',
      DirectoryListBox1.Directory, 'MODELO', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy; }
    nometabela := 'MODELO';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM SERVIC where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'SERVIC',
      DirectoryListBox1.Directory, 'SERVIC', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy; }

    nometabela := 'SERVIC';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM TIPOMOV where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'TIPOMOV',
      DirectoryListBox1.Directory, 'TIPOMOV', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy;
    }
    nometabela := 'TIPOMOV';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

    { AdoLocal := TADODataSet.Create(Self);
      AdoLocal := DevolveQuery('Select * FROM CATPROD where id = null',
      dmadofinan.PATH_TRABALHO, '', AdoLocal);
      Grave_AtualizandoFast(AdoLocal, strcondicao, 'CATPROD',
      DirectoryListBox1.Directory, 'CATPROD', dmadofinan.UD_MAPCLIENTE);
      AdoLocal.Destroy; }
    nometabela := 'CATPROD';
    CrieNovoAdoTabela_XP(nometabela, nometabela + '.DBF',
      DirectoryListBox1.Directory);
    SQLGrave_AtualizandoFast(QrGeral, strcondicao, nometabela,
      DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

  except
    result := false;
  end;

end;

function TFrmExportaSoCadastro.TabelasExporta: Boolean;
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

  result := true;
  Screen.Cursor := velhoCursor;
end;

end.
