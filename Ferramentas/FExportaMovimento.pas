unit FExportaMovimento;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, funcoes_conversao, funcoes_trab_cliente; // , DBTables

type
  // Exportação da FAzenda para o Escritorio

  TFrmExportaMovimento = class(TForm)
    Label5: TLabel;
    DataSource1: TDataSource;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    GroupBox2: TGroupBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    SpeedButton1: TSpeedButton;
    Label2: TLabel;
    cbSetores: TCheckListBox;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure dtData1Change(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
  private
    { Private declarations }
    oFolha: TAtualizaFolha_Cliente;
    // function ExportaTrab: Boolean;
    function ExportaInsumos: Boolean;
    // function ExportaBeneficiamento: Boolean;

    // function ExportaOrg:Boolean;
    // function ExportaParc:Boolean;
    // function ExportaModelo:Boolean;
    function CrieNovoAdoTabela_XP(oldnometabela, nometabela,
      diretorio: string): Boolean;
    // function NewCrieTabela(Origem,Destino:TTable):boolean;

  public
    { Public declarations }
  end;

  ObjSemana = class(TObject)
    setor: string;
    semana: TDateTime;
    semanafim: TDateTime;
    TipoMov: string;
    semanainicio: TDateTime;
    literal: string;
    nomenovatabela: string;
    CAMPODATA: string;
  end;

var
  FrmExportaMovimento: TFrmExportaMovimento;

const
  _NOVODIR = 'DADOS_XP';

implementation

uses u_dmadofinan, funcoes_exporta_apoio;
{$R *.dfm}

procedure TFrmExportaMovimento.FormCreate(Sender: TObject);
var
  guarde: ObjSemana;
  Ano, Mes, Dia: word;

begin
  with cbSetores do
  begin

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
        guarde := ObjSemana.Create;
        guarde.setor := FieldbyName('COD').asString;
        Items.AddObject(FieldbyName('COD').asString + ' ' + FieldbyName('DESCRI')
          .asString, guarde);
        Next;
      end;
    end;
  end;

  sbExporta.Enabled := false;
  oFolha := TAtualizaFolha_Cliente.Create(self);
  dtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano, Mes, Dia);
  dtData2.Date := ultimoDiaMes(Date);

end;

procedure TFrmExportaMovimento.ExportarClick(Sender: TObject);
var
  tsetor, novodiretorio: string;
  i: integer;
begin
  tsetor := '';
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      tsetor := ObjSemana(CheckSetores.Items.Objects[i]).setor;
      break;
    end;
  if (tsetor = '') then
  begin
    ShowMessage('Selecione Alguma Semana');
    Exit;
  end;

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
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

  { try
    ExportaTrab;

    except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação de CLTPONTO');
    Exit;
    end;
  }
  try
    ExportaInsumos; // geral
  except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação');
  end;

  sbExporta.Enabled := false;

end;

procedure TFrmExportaMovimento.SpeedButton1Click(Sender: TObject);

  function Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela: string;
    CAMPODATA: String = 'DATA'): Boolean;
  var
    QrGeral: TadoDataSet;
    guarde: ObjSemana;
    tsetor: string;
    icheck: integer;
  begin
    result := false;
    try
      QrGeral := TadoDataSet.Create(nil);
      QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);
      with QrGeral do
      begin
        First;
        while not eof do
        begin
          tsetor := FieldbyName('SETOR').asString;
          icheck := CheckSetores.Items.IndexOf(nometabela + ' Setor:' + tsetor);
          if (icheck < 0) then
          begin
            guarde := ObjSemana.Create;
            guarde.setor := FieldbyName('SETOR').asString;
            guarde.semanainicio := FieldbyName('INICIO').AsDateTime;
            guarde.semanafim := FieldbyName('FIM').AsDateTime;
            guarde.TipoMov := nometabela;
            guarde.CAMPODATA := CAMPODATA;
            guarde.nomenovatabela := nomenovatabela;
            guarde.literal := ' Periodo:' + FieldbyName('INICIO').asString +
              ' a ' + FieldbyName('FIM').asString;
            CheckSetores.Items.AddObject(nometabela + ' Setor:' +
              tsetor, guarde);
            CheckSetores.Checked[CheckSetores.Count - 1] := true;
            if not sbExporta.Enabled then
              sbExporta.Enabled := true;
          end;
          Next;
        end;

      end;

    finally
      QrGeral.Destroy;
      result := true;
    end;

  end;

var
  i, icheck: integer;
  guarde: ObjSemana;
  QrGeral: TadoDataSet;
  str, tsetor, strcondicaosetor, tor: string;
  nometabela, nomenovatabela: string;
begin
  //

  strcondicaosetor := '';
  // segue// ctacentr//cltfolha (porque strcondicao é a mesma
  tor := '';
  for icheck := 0 to cbSetores.Items.Count - 1 do
  begin
    tsetor := '';
    if not cbSetores.Checked[icheck] then
      continue;
    tsetor := ObjSemana(cbSetores.Items.Objects[icheck]).setor;

    strcondicaosetor := strcondicaosetor + tor + ' (SETOR = ' +
      QuotedStr(tsetor) + ' ) ';
    if (tor = '') then
      tor := ' OR ';
  end;
  if (cbSetores.Items.Count > 0) then
    strcondicaosetor := ' AND ( ' + strcondicaosetor + ' ) ';

  CheckSetores.Clear;

  nometabela := 'CLTPONTO';
  nomenovatabela := 'XP_PONTO'; // maximo 9 digitos

  oFolha.datadigitada := dtData2.Date;
  oFolha.Tipo := 'W';
  oFolha.Campo_Mov := Peg_Ponto_LongoPeriodo(dtData1.Date, dtData2.Date);
  str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' + nometabela
    + ' WHERE DATA BETWEEN ' + ' CTOD(''' + formatdatetime('mm/dd/yyyy',
    TobjPonto(oFolha.Campo_Mov[0]).semana) + ''') AND  ' + 'CTOD(''' +
    formatdatetime('mm/dd/yyyy',
    TobjPonto(oFolha.Campo_Mov[oFolha.Campo_Mov.Count - 1]).semana) + ''')  ' +
    strcondicaosetor + ' GROUP BY SETOR ORDER BY SETOR';

  Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);

  Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);

  nometabela := 'MOVEST';
  nomenovatabela := 'XP_MOVEST'; // maximo 9 digitos

  str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' + nometabela
    + ' WHERE (TIPO = ''S'') AND DATA BETWEEN ' + ' CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
    ' GROUP BY SETOR ORDER BY SETOR';
  Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);

{  nometabela := 'FERDADOS'; // fermentacoa
  nomenovatabela := 'XP_FERDAD'; // maximo 9 digitos

  str := 'SELECT SETOR,MIN(DTA_COCHO) as inicio,MAX(DTA_COCHO) as fim FROM ' +
    nometabela + ' WHERE DTA_COCHO BETWEEN ' + ' CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
    ' GROUP BY SETOR ORDER BY SETOR';
  Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_COCHO');

  nometabela := 'FERGERAL'; // fermentacoa
  nomenovatabela := 'XP_FERGER'; // maximo 9 digitos

  str := 'SELECT SETOR,MIN(DTA_COCHO) as inicio,MAX(DTA_COCHO) as fim FROM ' +
    nometabela + ' WHERE DTA_COCHO BETWEEN ' + ' CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
    formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
    ' GROUP BY SETOR ORDER BY SETOR';
  Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_COCHO');
 }
  for i := 0 to CheckSetores.Items.Count - 1 do
  begin
    if ObjSemana(CheckSetores.Items.Objects[i]).TipoMov = 'C' then
      continue; // caso especifico do cltponto

    CheckSetores.Items[i] := CheckSetores.Items[i] + ' ' +
      ObjSemana(CheckSetores.Items.Objects[i]).literal;

  end;

end;


procedure TFrmExportaMovimento.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmExportaMovimento.ExportaInsumos: Boolean;
var
  tsetor: string;
  i, icheck: integer;
  CLT: Boolean;
  QrGeral: TadoDataSet;
  str: string;
  velhoCursor: TCursor;
  semana: string;
  obj: ObjSemana;
  strcondicao, strcondicaosetor_semana, strsemana, tor: string;
  Listacondicao: TStrings;
  nometabela, nomenovatabela: string;
  inicio, fim, literalstr: string;
begin
  result := true;
  try

    if CheckSetores.Count < 1 then
    begin
      ShowMessage('Prepare antes');
      Exit;
    end;

    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

    Listacondicao := TStringList.Create;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if CheckSetores.Checked[icheck] then
      begin
        if ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov = 'C' then
          continue; // caso especifico do cltponto

        // tabelanome
        i := Listacondicao.IndexOf(ObjSemana(CheckSetores.Items.Objects[icheck]
          ).TipoMov);
        if (i = -1) then
        begin
          obj := ObjSemana.Create;
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          obj.literal := '( (SETOR = ' + QuotedStr(tsetor) + ')';
          obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;
          obj.nomenovatabela := ObjSemana(CheckSetores.Items.Objects[icheck])
            .nomenovatabela;
          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);

          obj.literal := obj.literal + ' AND ' + '(' +
            ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
            ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
            QuotedStr(fim) + ') ) ) ';
          Listacondicao.AddObject(ObjSemana(CheckSetores.Items.Objects[icheck])
            .TipoMov, obj);
        end
        else
        begin
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          obj := ObjSemana(Listacondicao.Objects[i]);
          literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')';
          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          literalstr := literalstr + ' AND ' + '(' +
            ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
            ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
            QuotedStr(fim) + ') ) ) ';
          obj.literal := obj.literal + ' OR ' + literalstr;
          Listacondicao.Objects[i] := obj;
        end;
      end;
    end;

    for i := 0 to Listacondicao.Count - 1 do
    begin
      nometabela := ObjSemana(Listacondicao.Objects[i]).TipoMov;
      nomenovatabela := ObjSemana(Listacondicao.Objects[i]).nomenovatabela;
      strcondicao := ObjSemana(Listacondicao.Objects[i]).literal;
      try
        QrGeral := TadoDataSet.Create(nil);
        str := 'SELECT * FROM ' + nometabela + ' WHERE id = null';

        QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);

        CrieNovoAdoTabela_XP(nometabela, nomenovatabela + '.DBF',
          DirectoryListBox1.Directory);

        Grave_AtualizandoFast(QrGeral, strcondicao, nomenovatabela,
          DirectoryListBox1.Directory, nometabela, dmadofinan.UD_MAPCLIENTE);

        Grave_RecompoeId(nomenovatabela, DirectoryListBox1.Directory);
        QrGeral.Destroy;
      except
        sbExporta.Enabled := false;
        ShowMessage('Falha na Exportação ' + nometabela);
      end;

    end;

  finally
    Screen.Cursor := velhoCursor;

  end;
end;

function TFrmExportaMovimento.CrieNovoAdoTabela_XP(oldnometabela, nometabela,
  diretorio: string): Boolean;
var
  i: integer;
  str, caminho: string;
  AdoCommand: TAdoCommand;
begin
  if Copy(uppercase(oldnometabela), length(oldnometabela) - 3) <> '.DBF' then
    oldnometabela := oldnometabela + '.DBF';

  if FileExists(diretorio + '\' + nometabela) then
  begin
    if not DeleteFile(diretorio + '\' + nometabela) then
    begin
      ShowMessage('Não foi possivel Deletar Tabela ' + nometabela);
      result := false;
      Exit;
    end;
  end;
  result := true;
  AdoCommand := TAdoCommand.Create(nil);

  if Copy(diretorio, length(diretorio), 1) <> '\' then
    diretorio := diretorio + '\';

  str := 'execscript([USE ' + oldnometabela + ']+CHR(13)+CHR(10)+' +
    '[COPY STRUCTURE TO ' + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[USE '
    + 'STR' + nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO ' + 'FOX' +
    nometabela + ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' +
    '[CLOSE TABLES]+CHR(13)+CHR(10) )';

  caminho := dmadofinan.UD_MAPCLIENTE + '\' + 'DADOS';
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';';
  AdoCommand.CommandText := str;
  try
    try
      AdoCommand.Execute;

      caminho := caminho + '\';

      CopyFile(PwideChar(caminho + 'FOX' + nometabela),
        PwideChar(diretorio + nometabela), true);

    except
      result := false;
    end;
  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(caminho + 'STR' + nometabela);

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(caminho + 'FOX' + nometabela);

    AdoCommand.Destroy;
  end;

end;

procedure TFrmExportaMovimento.dtData1Change(Sender: TObject);
var
  Ano, Mes, Dia: word;
  ano2, mes2, dia2: word;
begin

  if dtData2.Date < dtData1.Date then
    dtData2.Date := dtData1.Date;

  sbExporta.Enabled := false;

end;

procedure TFrmExportaMovimento.FormDestroy(Sender: TObject);
begin
  oFolha.Destroy;
end;

procedure TFrmExportaMovimento.RadioGroup1Click(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmExportaMovimento.dtData2Change(Sender: TObject);
begin
  if dtData1.Date > dtData2.Date then
    dtData1.Date := dtData2.Date;

  sbExporta.Enabled := false;
end;

end.
