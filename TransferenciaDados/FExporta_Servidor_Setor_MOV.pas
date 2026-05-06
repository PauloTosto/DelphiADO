unit FSQLExporta_Servidor_Setor_MOV;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, Buttons, FileCtrl, CheckLst, Adodb,
  funcoes_server, adoparsept, DBXJSON, funcoes_uti, funcoes_transf_dbf,
  Vcl.ComCtrls, funcoes_conversao, funcoes_trab_cliente, criaTabelas_movimento; // , DBTables

type

  // Exportação dos MOVIMENTOS DO ESCRITORIO para as Fazendas

  TFrmSqlExportaMovServidor = class(TForm)
    Label5: TLabel;
    DataSource1: TDataSource;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    GroupBox2: TGroupBox;
    SpeedButton1: TSpeedButton;
    Label2: TLabel;
    cbSetores: TCheckListBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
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
    function ExportaGeral: Boolean;

    // function ExportaTrab: Boolean;
    // function ExportaInsumos: Boolean;
    // function ExportaOrg:Boolean;
    // function ExportaParc:Boolean;
    // function ExportaModelo:Boolean;
  //  function CrieNovoAdoTabela_XP(oldnometabela, nometabela,
    //  diretorio: string): Boolean;
    // function NewCrieTabela(Origem,Destino:TTable):boolean;
    function Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela
      : string; CAMPODATA: String = 'DATA'): Boolean;

  public
    { Public declarations }
  end;

  ObjSemana = class(TObject)
    setor: string;
    semanainicio: TDateTime;
    semanafim: TDateTime;
    TipoMov: string;
    nomenovatabela: string;
    literal: string;
    CAMPODATA: string;
  end;

const
  _NOVODIR = 'DADOSMOVIMENTO';

var
  FrmSqlExportaMovServidor: TFrmSqlExportaMovServidor;

implementation

uses u_dmadofinan, funcoes_exporta_apoio;
{$R *.dfm}

procedure TFrmSqlExportaMovServidor.FormCreate(Sender: TObject);
var
  guarde: ObjSemana;
  // Ano, Mes, Dia: word;

begin

  { with checkSetores do
    begin
    ViewStyle := vsReport;
    Checkboxes := True;
    end;
  }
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
  // DecodeDate(Date, Ano, Mes, Dia);

  // Dia := 1;
  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := ultimoDiaMes(Date);
  // dtData2.mindate := dtData1.Date;
  // dtData2.MaxDate := ultimoDiaMes(dtData1.Date);

end;

procedure TFrmSqlExportaMovServidor.ExportarClick(Sender: TObject);
var
  // tsetor: string;
  i: integer;
  verdade: Boolean;
  novodiretorio: string;
begin
  // tsetor := '';
  verdade := false;
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      verdade := true;
      break;
    end;

  if (verdade = false) then
  begin
    ShowMessage('Check Algum na Lista!!!');
    Exit;
  end;

  if not SysUtils.DirectoryExists(DirectoryListBox1.Directory) then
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




  // if (uppercase(SysUtils.DirectoryExists(DirectoryListBox1.Directory)) =
  // uppercase(dmadofinan.UD_MAPCLIENTE+ '\' + 'DADOS');
  // then

  try
    ExportaGeral;

  except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação');
    Exit;
  end;

  { try
    ExportaInsumos;
    except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Exportação de INSUMOS');
    end;
  }
  sbExporta.Enabled := false;

end;

function TFrmSqlExportaMovServidor.Carregue_CheckSetoresPadrao(str, nometabela,
  nomenovatabela: string; CAMPODATA: String = 'DATA'): Boolean;
var
  QrGeral: TadoDataSet;
  guarde: ObjSemana;
  tsetor: string;
  icheck: integer;
  setornome: string;
begin
  result := false;
  QrGeral := TadoDataSet.Create(nil);
  try
    if nometabela = 'MOVEST' then
      setornome := 'SETOR2'
    else
      setornome := 'SETOR';

    QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);
    with QrGeral do
    begin
      First;
      while not eof do
      begin
        tsetor := '';
        if (QrGeral.FindField(setornome) <> nil) then
          tsetor := FieldbyName(setornome).asString;
        icheck := CheckSetores.Items.IndexOf(nometabela + ' Setor:' + tsetor);
        if (icheck < 0) then
        begin
          guarde := ObjSemana.Create;
          guarde.setor := tsetor;
          guarde.semanainicio := FieldbyName('INICIO').AsDateTime;
          guarde.semanafim := FieldbyName('FIM').AsDateTime;
          guarde.TipoMov := nometabela;
          guarde.CAMPODATA := CAMPODATA;
          guarde.nomenovatabela := nomenovatabela;
          guarde.literal := FieldbyName('INICIO').asString + ' a ' +
            FieldbyName('FIM').asString;
          if tsetor <> '' then
            guarde.literal := Format('Setor:%s    %s    %s',
              [tsetor, guarde.literal, nometabela])
          else
            guarde.literal := Format('Geral        %s    %s',
              [guarde.literal, nometabela]);

          CheckSetores.Items.AddObject(nometabela + ' Setor:' + tsetor, guarde);
          // CheckSetores.TabWidth := 80;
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

procedure TFrmSqlExportaMovServidor.SpeedButton1Click(Sender: TObject);

var
  i, icheck: integer;

  str, tsetor, strcondicaosetor, tor: string;
  TabelasDBF: TStrings;
  nometabela, nomenovatabela: string;
  strdepositosetor: string;
  setor2Agregado : string;
begin
  //

  tsetor := '';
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
  if (cbSetores.Items.Count > 1) then
  begin
    if strcondicaosetor <> '' then
        strcondicaosetor := ' AND ( ' + strcondicaosetor + ' ) ';
  end;
  if strcondicaosetor = '' then
  begin
    ShowMessage('Selecione ao menos 1 setor!!!');
    Exit;
  end;

  TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  if (TabelasDBF.Count < 1) then
  begin
    ShowMessage('Faltam Tabelas de Dados// Diretorio Invalido');
    Exit;
  end;

  CheckSetores.Clear;

  if (TabelasDBF.IndexOf('CLTPONTO') <> -1) then
  begin

    oFolha.datadigitada := dtData2.Date;
    oFolha.Tipo := 'W';
    oFolha.Campo_Mov := Peg_Ponto_LongoPeriodo(dtData1.Date, dtData2.Date);
    nometabela := 'CLTPONTO';
    nomenovatabela := 'IP_PONTO';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE ' + ' DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', TobjPonto(oFolha.Campo_Mov[0]).semana) +
      ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      TobjPonto(oFolha.Campo_Mov[oFolha.Campo_Mov.Count - 1]).semana) + ''')  '
      + strcondicaosetor + ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);

  end;

  if (TabelasDBF.IndexOf('MOVEST') <> -1) then
  begin
    strdepositosetor := '';
    tor := '';
    for icheck := 0 to cbSetores.Items.Count - 1 do
    begin
      tsetor := '';
      if not cbSetores.Checked[icheck] then
        continue;
      tsetor := ObjSemana(cbSetores.Items.Objects[icheck]).setor;

      strdepositosetor := strdepositosetor + tor +
        ' (iif(SETOR<>'''',val(SETOR),VAL(DEPOSITO) )  = ' + tsetor + ') ';

      if (tor = '') then
        tor := ' OR ';
    end;
    if (cbSetores.Items.Count > 1) then
      strdepositosetor := ' AND ( ' + strdepositosetor + ' ) ';

    nometabela := 'MOVEST';
    nomenovatabela := 'IP_MOVEST'; // maximo 9 digitos
    // int(iif(movest.setor<>'',val(movest.SETOR),VAL(movest.DEPOSITO) ))  as setor2

    setor2Agregado :=  'str(iif(movest.setor<>'''',val(movest.SETOR),VAL(movest.DEPOSITO) ),2)';
    str := 'SELECT '+setor2Agregado+'  as setor2,MIN(DATA) as inicio,MAX(DATA) as fim FROM '
      + nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strdepositosetor +
      ' GROUP BY '+setor2Agregado+' ORDER BY SETOR2';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;

  if (TabelasDBF.IndexOf('NOVACLTFOLHA') <> -1) then
  begin
    nometabela := 'NOVACLTFOLHA';
    nomenovatabela := 'IP_FOLHA'; // maximo 9 digitos
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;

  if (TabelasDBF.IndexOf('LOTE') <> -1) then
  begin
    nometabela := 'LOTE';
    nomenovatabela := 'IP_LOTE';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' WHERE DTA_ENT BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_ENT');

  end;

  if (TabelasDBF.IndexOf('TRIAG_MOV') <> -1) then
  begin
    nometabela := 'TRIAG_MOV';
    nomenovatabela := 'IP_TRIAG';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' WHERE DTA_ENT BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';
    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTA_ENT');

  end;

  if (TabelasDBF.IndexOf('PRODUTO') <> -1) then
  begin
    nometabela := 'PRODUTO';
    nomenovatabela := 'IP_PRODUTO';
    str := 'SELECT SETOR,MIN(DATAE) as inicio,MAX(DATAE) as fim FROM ' +
      nometabela + ' WHERE DATAE BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DATAE');
  end;

  if (TabelasDBF.IndexOf('CTACENTR') <> -1) then
  begin
    nometabela := 'CTACENTR';
    nomenovatabela := 'IP_CTACENT';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' WHERE DATA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;
  // RETIREI VENDAS EM OUT/2018
  {if (TabelasDBF.IndexOf('VENDAS') <> -1) then
  begin
    nometabela := 'VENDAS';
    nomenovatabela := 'IP_VENDAS';
    str := 'SELECT MIN(DATA) as inicio,MAX(DATA) as fim FROM ' + nometabela +
      ' WHERE DATA BETWEEN ' + ' CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData1.Date) + ''') AND  ' + 'CTOD(''' + formatdatetime('mm/dd/yyyy',
      dtData2.Date) + ''')  ';
    // strcondicaosetor + ' ';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela);
  end;
   }
  if (TabelasDBF.IndexOf('FRUTADLT') <> -1) then
  begin
    nometabela := 'FRUTADLT';
    nomenovatabela := 'IP_FRUTA';
    str := 'SELECT SETOR,MIN(DTACOMPRA) as inicio,MAX(DTACOMPRA) as fim FROM ' +
      nometabela + ' WHERE DTACOMPRA BETWEEN ' + ' CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData1.Date) + ''') AND  ' + 'CTOD(''' +
      formatdatetime('mm/dd/yyyy', dtData2.Date) + ''')  ' + strcondicaosetor +
      ' GROUP BY SETOR ORDER BY SETOR';

    Carregue_CheckSetoresPadrao(str, nometabela, nomenovatabela, 'DTACOMPRA');
  end;

  for i := 0 to CheckSetores.Items.Count - 1 do
  begin
    CheckSetores.Items[i] := // CheckSetores.Items[i] + ' ' +
      ObjSemana(CheckSetores.Items.Objects[i]).literal;
  end;

end;

procedure TFrmSqlExportaMovServidor.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmSqlExportaMovServidor.ExportaGeral: Boolean;
var
  tsetor: string;
  i, icheck: integer;

  QrGeral: TadoDataSet;
  str: string;
  velhoCursor: TCursor;
  literalstr, nometabela: string;
  obj: ObjSemana;
  strcondicao, nomenovatabela: string;
  Listacondicao: TStrings;
  inicio, fim: string;
begin
  result := true;
  if CheckSetores.Count < 1 then
  begin
    ShowMessage('Prepare antes');
    Exit;
  end;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  { and (iif(setor<>'',val(SETOR),VAL(DEPOSITO) )  = 9)
  }

  try

    Listacondicao := TStringList.Create;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if CheckSetores.Checked[icheck] then
      begin
        // tabelanome
        i := Listacondicao.IndexOf(ObjSemana(CheckSetores.Items.Objects[icheck]
          ).TipoMov);
        if (i = -1) then
        begin
          obj := ObjSemana.Create;
          obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;

          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'MOVEST' then
              obj.literal := '( (SETOR = ' + QuotedStr(tsetor) + ')'
            else
              obj.literal := '( (iif(setor<>'''',val(SETOR),VAL(DEPOSITO) )  = '
                + tsetor + ') ';
          end;
          obj.nomenovatabela := ObjSemana(CheckSetores.Items.Objects[icheck])
            .nomenovatabela;
          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          if (obj.literal <> '') then
            obj.literal := obj.literal + ' AND ' + '(' +
              ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
              ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
              QuotedStr(fim) + ') ) ) '
          else
            obj.literal := '( ' + ObjSemana(CheckSetores.Items.Objects[icheck])
              .CAMPODATA + ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD('
              + QuotedStr(fim) + ') )  ';
          Listacondicao.AddObject(ObjSemana(CheckSetores.Items.Objects[icheck])
            .TipoMov, obj);
        end
        else
        begin
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          obj := ObjSemana(Listacondicao.Objects[i]);
          // obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;

          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'MOVEST' then
              literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')'
            else
              literalstr := '( (iif(setor<>'''',val(SETOR),VAL(DEPOSITO) )  = '
                + tsetor + ') ';
            // literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')';
          end;
          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          if (literalstr <> '') then
            literalstr := literalstr + ' AND ' + '(' +
              ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
              ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
              QuotedStr(fim) + ') ) ) '
          else
            literalstr := '(' + ObjSemana(CheckSetores.Items.Objects[icheck])
              .CAMPODATA + ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD('
              + QuotedStr(fim) + ') ) ';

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
      { if Length(strcondicao) > 256 then
        begin
        ShowMessage('Atenção:Muitos Setores p/'+trim(nometabela)+ '!! Pode ser que Falhe!!!')
        end; }
      try
        QrGeral := TadoDataSet.Create(nil);
        str := 'SELECT * FROM ' + nometabela + ' WHERE id = null';

        QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);

        CrieNovoAdoTabela_XP(nometabela, nomenovatabela + '.DBF',
          DirectoryListBox1.Directory);

        SQLGrave_AtualizandoFast( QrGeral, strcondicao, nomenovatabela,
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

{ function TFrmExportaMovServidor.ExportaTrab: Boolean;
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
  begin
  result := true;
  try

  if oFolha.Campo_Mov.Count < 1 then
  begin
  ShowMessage('Prepare antes');
  Exit;
  end;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  QrGeral := TadoDataSet.Create(nil);
  str := 'SELECT * FROM CLTPONTO WHERE id = null';

  QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);
  // Condição setor pra tabela SETOR
  Listacondicao := TStringList.Create;
  if CheckSetores.Checked[icheck] then
  begin
  for icheck := 0 to CheckSetores.Items.Count - 1 do
  begin

  semana := formatdatetime('mm/dd/yyyy',
  ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
  i := Listacondicao.IndexOf(semana);
  if (i = -1) then
  begin
  obj := ObjSemana.Create;
  tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
  obj.setor := ' (SETOR = ' + QuotedStr(tsetor) + ') ';
  Listacondicao.AddObject(semana, obj);
  end
  else
  begin
  tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
  obj := ObjSemana(Listacondicao.Objects[i]);
  obj.setor := obj.setor + ' OR ' + ' (SETOR = ' +
  QuotedStr(tsetor) + ') ';
  end;
  end;
  end;
  strcondicaosetor_semana := '';
  strcondicao := '';
  // segue// ctacentr//cltfolha (porque strcondicao é a mesma
  tor := '';

  for icheck := 0 to Listacondicao.Count - 1 do
  begin
  tsetor := ObjSemana(Listacondicao.Objects[icheck]).setor;
  strsemana := ' ((DATA = CTOD(' + QuotedStr(Listacondicao[icheck]) +
  ')) AND (' + tsetor + '))';
  strcondicaosetor_semana := strcondicaosetor_semana + tor + strsemana;
  if (tor = '') then
  tor := ' OR ';
  end;

  if (Listacondicao.Count > 1) then
  strcondicaosetor_semana := ' (' + strcondicaosetor_semana + ') ';

  strcondicao := strcondicaosetor_semana;
  // if (strcondicaosetor <> '') then
  // strcondicao := strcondicao + ' AND ' + strcondicaosetor;
  // Cria tabela deletando anterior
  CrieNovoAdoTabela_XP('CLTPONTO', 'XP_PONTO.DBF',
  DirectoryListBox1.Directory);

  Grave_AtualizandoFast(QrGeral, strcondicao, 'XP_PONTO',
  DirectoryListBox1.Directory, 'CLTPONTO', dmadofinan.UD_MAPCLIENTE);

  Grave_RecompoeId('XP_PONTO', DirectoryListBox1.Directory);
  finally
  Screen.Cursor := velhoCursor;

  end;

  end;

  function TFrmExportaMovServidor.ExportaInsumos: Boolean;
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
  begin
  result := true;
  try

  if oFolha.Campo_Mov.Count < 1 then
  begin
  ShowMessage('Prepare antes');
  Exit;
  end;

  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  QrGeral := TadoDataSet.Create(nil);
  str := 'SELECT * FROM MOVEST WHERE id = null';

  QrGeral := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrGeral);
  Listacondicao := TStringList.Create;
  if CheckSetores.Checked[icheck] then
  begin
  for icheck := 0 to CheckSetores.Items.Count - 1 do
  begin

  semana := formatdatetime('mm/dd/yyyy',
  ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);

  i := Listacondicao.IndexOf(semana);
  if (i = -1) then
  begin
  obj := ObjSemana.Create;
  obj.semanainicio := ObjSemana(CheckSetores.Items.Objects[icheck])
  .semanainicio;
  obj.semanafim := obj.semanainicio + 6;
  tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
  obj.setor := ' (SETOR = ' + QuotedStr(tsetor) + ') ';
  Listacondicao.AddObject(semana, obj);
  end
  else
  begin
  tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
  obj := ObjSemana(Listacondicao.Objects[i]);
  obj.setor := obj.setor + ' OR ' + ' (SETOR = ' +
  QuotedStr(tsetor) + ') ';
  end;
  end;
  end;
  strcondicaosetor_semana := '';
  strcondicao := '';
  // segue// ctacentr//cltfolha (porque strcondicao é a mesma
  tor := '';

  for icheck := 0 to Listacondicao.Count - 1 do
  begin
  tsetor := ObjSemana(Listacondicao.Objects[icheck]).setor;
  strsemana := ' ((TIPO = ''S'')AND (DATA BETWEEN CTOD(' +
  QuotedStr(Listacondicao[icheck]) + ') AND CTOD(' +
  QuotedStr(formatdatetime('mm/dd/yyyy',
  (ObjSemana(Listacondicao.Objects[icheck]).semanafim))) + ')) AND (' +
  tsetor + '))';
  strcondicaosetor_semana := strcondicaosetor_semana + tor + strsemana;
  if (tor = '') then
  tor := ' OR ';
  end;

  if (Listacondicao.Count > 1) then
  strcondicaosetor_semana := ' (' + strcondicaosetor_semana + ') ';

  strcondicao := strcondicaosetor_semana;
  // if (strcondicaosetor <> '') then
  // strcondicao := strcondicao + ' AND ' + strcondicaosetor;
  // Cria tabela deletando anterior
  CrieNovoAdoTabela_XP('MOVEST', 'XP_MOVEST.DBF',
  DirectoryListBox1.Directory);

  Grave_AtualizandoFast(QrGeral, strcondicao, 'XP_MOVEST',
  DirectoryListBox1.Directory, 'MOVEST', dmadofinan.UD_MAPCLIENTE);

  Grave_RecompoeId('XP_MOVEST', DirectoryListBox1.Directory);
  finally
  Screen.Cursor := velhoCursor;

  end;

  end;
}
{
function TFrmExportaMovServidor.CrieNovoAdoTabela_XP(oldnometabela, nometabela,
  diretorio: string): Boolean;
var
  // i: integer;
  str, caminho: string;
  AdoCommand: TAdoCommand;
  nomefuncao: string;
begin

  if FileExists(diretorio + '\' + nometabela) then
  begin
    if not DeleteFile(diretorio + '\' + nometabela) then
    begin
      ShowMessage('Não foi possivel Deletar Tabela ' + nometabela);
      result := false;
      Exit;
    end;
  end;

  if copy(diretorio, length(diretorio), 1) <> '\' then
    diretorio := diretorio + '\';

  result := true;
  nomefuncao := uppercase(oldnometabela);
  if  copy(uppercase(oldnometabela), length(oldnometabela) - 3) = '.DBF' then
  begin
      nomefuncao := copy(uppercase(oldnometabela),0,length(oldnometabela) - 4);
  end;

  if copy(uppercase(oldnometabela), length(oldnometabela) - 3) <> '.DBF' then
    oldnometabela := oldnometabela + '.DBF';

   CrieATabelapeloNome(nomefuncao,nometabela,diretorio);


end;
 }
procedure TFrmSqlExportaMovServidor.dtData1Change(Sender: TObject);
// var
// Ano, Mes, Dia: word;
// ano2, mes2, dia2: word;
begin

  if dtData1.Date > dtData2.Date then
    dtData2.Date := dtData1.Date;
  sbExporta.Enabled := false;

end;

procedure TFrmSqlExportaMovServidor.FormDestroy(Sender: TObject);
begin
  oFolha.Destroy;
end;

procedure TFrmSqlExportaMovServidor.RadioGroup1Click(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmSqlExportaMovServidor.dtData2Change(Sender: TObject);
begin
  if dtData2.Date < dtData1.Date then
    dtData1.Date := dtData2.Date;

  sbExporta.Enabled := false;
end;

end.
