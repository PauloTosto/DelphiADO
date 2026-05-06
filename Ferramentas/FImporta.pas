unit FImporta;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, AdoDb, Buttons, FileCtrl, CheckLst,
  ComCtrls, funcoes_trab_cliente, funcoes_server, adoparsept, System.JSON;
// Bde.DBTables;// Bde.DBTables;//Bde.DBTables;//, funcoes, funcoes_trab,dbfuncoes;//DBTables,

type
  TFrmImporta = class(TForm)
    Label5: TLabel;
    DataSource1: TDataSource;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbImporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    sbPreparar: TSpeedButton;
    FileListBox1: TFileListBox;
    AdoQrGeral: TADODataSet;
    ADOQrDetalhe2: TADODataSet;
    ADOQrDetalhe: TADODataSet;
    ADOCLTPOnto: TADODataSet;
    GroupBox3: TGroupBox;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    checkPeriodo: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure sbPrepararClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure dtData1Change(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure DirectoryListBox1Change(Sender: TObject);
    procedure DriveComboBox1Change(Sender: TObject);
    procedure checkPeriodoClick(Sender: TObject);
  private
    { Private declarations }
    oFolha: TAtualizaFolha_Cliente;

    AdoMovest: TADODataSet;
    function ImportaMovPonto: Boolean;
    function ImportaMovInsumo: Boolean;
    function ImportaFERMENTA: Boolean;

    function DevolveQueryLocal(sqlstring: string; diretorio: string;
      index: string; adodataset: TADODataSet): TADODataSet;

  public
    { Public declarations }
  end;

  ObjSemana = class(TObject)
    setor: string;
    semana: TDateTime;
    TipoMov: string;
    Opcao: Integer;
    // inicio,fim: TDateTime;
    semanainicio: TDateTime;
    semanafim: TDateTime;
    literal: string;
    nomenovatabela: string;
    tabela: string;
    CAMPODATA: string;
  end;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;

var
  FrmImporta: TFrmImporta;

implementation

uses u_dmadofinan; // dmTRabalho;
{$R *.dfm}

procedure TFrmImporta.FormCreate(Sender: TObject);
var
  guarde: ObjSemana;
  Ano, Mes, Dia: word;
begin
  sbImporta.Enabled := false;
  oFolha := TAtualizaFolha_Cliente.Create(self);

  dtData2.Date := Date;
  dtData1.Date := Date - 7;

  dtData1.Enabled := false;
  dtData2.Enabled := false;

  checkPeriodo.Checked := false;

  AdoMovest := TADODataSet.Create(self);

end;

procedure TFrmImporta.ExportarClick(Sender: TObject);
var
  tsetor: string;
  i: Integer;
  velhoCursor: TCursor;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  tsetor := '';
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      tsetor := ObjSemana(CheckSetores.Items.Objects[i]).setor;
      break;
    end;
  if (tsetor = '') then
  begin
    ShowMessage('Não Existe Semana Selecionada');
    Exit;
  end;

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;

  try
    ImportaMovPonto;
    ImportaMovInsumo;
    ImportaFERMENTA;
  except
    sbImporta.Enabled := false;
    ShowMessage('Falha na Importação de Movimento');
  end;
  sbImporta.Enabled := false;

  Screen.Cursor := velhoCursor;
end;

procedure TFrmImporta.sbPrepararClick(Sender: TObject);
var
  i, resposta: Integer;
  guarde: ObjSemana;
  CLT, Avulso: Boolean;
  datasemana: TDate;
  oListPonto: TList;
  condicaoPeriodo: string;
  literal: string;
  nometabela: string;
  str: string;
begin
  //

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;

  // DirectoryListBox1.Directory

  { if not FileExists('XP_PONTO.DBF') and not FileExists('XP_MOVEST.DBF') then
    begin
    ShowMessage('Tabelas Não Existe: XP_PONTO.DBF ou XP_MOVEST');
    Exit;
    end;
  }
  CheckSetores.Clear;
  CLT := false;
  Avulso := false;
  // rever

  if FileExists('XP_PONTO.DBF') then
  begin

    condicaoPeriodo := '';
    if checkPeriodo.Checked then
    begin
      condicaoPeriodo := ' WHERE ' + '(DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') and CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') )';
    end;

    AdoQrGeral := DevolveQueryLocal('Select DISTINCT DATA,SETOR FROM XP_PONTO' +
      condicaoPeriodo, DirectoryListBox1.Directory, '', AdoQrGeral);
    with AdoQrGeral do
    begin
      First;
      while not eof do
      begin
        str := 'Select DATA,SETOR FROM CLTPONTO where ' + ' (DATA = CTOD(''' +
          FormatDateTime('mm/dd/yyyy', fieldbyName('DATA').AsDateTime) +
          ''') ) ' + ' and (SETOR = ''' + fieldbyName('SETOR').AsString + ''')';

        ADOQrDetalhe2 := DevolveQuery('Select DATA,SETOR FROM CLTPONTO where ' +
          ' (DATA = CTOD(''' + FormatDateTime('mm/dd/yyyy',
          fieldbyName('DATA').AsDateTime) + ''') ) ' + ' and (SETOR = ''' +
          fieldbyName('SETOR').AsString + ''')', dmAdoFinan.PATH_TRABALHO, '',
          ADOQrDetalhe2);

        if (ADOQrDetalhe2.REcordCount > 0) then
        // resposta := -1;
        begin
          resposta := MessageDlg('Ponto da Semana:' + fieldbyName('DATA')
            .AsString + '   Setor:' + fieldbyName('SETOR').AsString +
            '  Já Existe Lançamento.Sobreescreve?', mtInformation,
            [mbYes, mbNo, mbIgnore], 0);
        end
        else
          resposta := -1;

        with CheckSetores do
        begin
          guarde := ObjSemana.Create;
          guarde.setor := fieldbyName('SETOR').AsString;
          guarde.semana := fieldbyName('DATA').AsDateTime;
          guarde.TipoMov := 'C';
          guarde.Opcao := resposta;
          nometabela := 'CLTPONTO';
          literal := Format('Setor:%s    Semana:%s    %s',
            [fieldbyName('SETOR').AsString, fieldbyName('DATA').AsString,
            nometabela]);
          Items.AddObject(literal, guarde);

          if (resposta = -1) then
            Items[Items.Count - 1] := literal + '  Novo ';
          if (resposta = mrYes) then
            Items[Items.Count - 1] := literal + '  Sobreescreve ';
          // Items[Items.Count - 1] + ' Sobrescreve ';
          if (resposta = mrNo) then
            Items[Items.Count - 1] := literal + '  Acrescenta ';
          // Items[Items.Count - 1] + ' Acrescenta ';  }
          Checked[Items.Count - 1] := true;
          if (resposta = mrIgnore) then
          begin
            Checked[Items.Count - 1] := false;
            Items[Items.Count - 1] := literal + '  Ignore';
          end;
          if not sbImporta.Enabled then
            sbImporta.Enabled := true;
        end;
        next;
      end;
    end;

  end;
  // else
  // ShowMessage('Tabela Não Existe:XP_PONTO.DBF');

  /// /XP_MOVEST
  if FileExists('XP_MOVEST.DBF') then
  begin
    condicaoPeriodo := '';
    if checkPeriodo.Checked then
    begin
      condicaoPeriodo := ' AND ' + '(DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') and CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') )';
    end;

    AdoQrGeral := DevolveQueryLocal
      ('SELECT  setor, MAX(data) AS fim, MIN(data) AS inicio ' +
      ' FROM XP_MOVEST WHERE (tipo = ''S'') AND (setor <> '''') ' +
      condicaoPeriodo + ' GROUP BY setor ORDER BY setor ',
      DirectoryListBox1.Directory, '', AdoQrGeral);

    if AdoQrGeral.REcordCount > 0 then
    begin

      with AdoQrGeral do
      begin
        First;
        while not eof do
        begin
          oListPonto := Peg_Ponto_LongoPeriodo(AdoQrGeral.fieldbyName('INICIO')
            .AsDateTime, AdoQrGeral.fieldbyName('FIM').AsDateTime);

          for i := 0 to oListPonto.Count - 1 do
          begin
            datasemana := TObjPonto(oListPonto[i]).semana;
            ADOQrDetalhe2 := DevolveQuery('Select DATA,SETOR FROM MOVEST where '
              + ' (TIPO = ''S'') and (DATA BETWEEN CTOD(''' +
              FormatDateTime('mm/dd/yyyy', datasemana) + ''') and CTOD(''' +
              FormatDateTime('mm/dd/yyyy', datasemana + 6) + ''') ) ' +
              ' and (SETOR = ''' + fieldbyName('SETOR').AsString + ''')',
              dmAdoFinan.PATH_TRABALHO, '', ADOQrDetalhe2);

            { If ADOQrDetalhe2.RecordCount > 0 then
              begin
              // resposta := MessageDlg('INSUMOS na Semana:' +
              // FormatDateTime('dd/mm/yyyy', datasemana) + '   Setor:' +
              // fieldbyName('SETOR').AsString +
              // '  Já Existe Lançamento.Sobreescreve?', mtInformation,
              // [mbYes, mbNo, mbIgnore, mbCancel], 0);
              end
              else
              begin
              next;
              continue;
              end; }

            { if (resposta = mrCancel) then
              begin
              Next;
              Continue;
              end; }
            with CheckSetores do
            begin
              guarde := ObjSemana.Create;
              guarde.setor := fieldbyName('SETOR').AsString;
              guarde.semana := datasemana;
              guarde.TipoMov := 'I';
              guarde.Opcao := resposta;
              nometabela := 'MOVEST';
              literal := Format('Setor:%s    Semana:%s    %s',
                [fieldbyName('SETOR').AsString, FormatDateTime('dd/mm/yyyy',
                datasemana), nometabela]);
              Items.AddObject(literal, guarde);
              Checked[Items.Count - 1] := true;
              if (resposta = mrIgnore) then
              begin
                Checked[Items.Count - 1] := false;
              end;
              if not sbImporta.Enabled then
                sbImporta.Enabled := true;
            end;

          end;
          next;
        end;

      end;

    end;

  end;
  // else
  // ShowMessage('Tabela Não Existe:XP_MOVEST.DBF');

  // XP_FERDAD
  // XP_FERGER
  if FileExists('XP_FERGER.DBF') then
  begin
    condicaoPeriodo := '';
    if checkPeriodo.Checked then
    begin
      condicaoPeriodo := ' AND ' + '(DTA_COCHO BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') and CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') )';
    end;

    AdoQrGeral := DevolveQueryLocal
      ('SELECT  setor, MAX(DTA_COCHO) AS fim, MIN(dta_Cocho) AS inicio ' +
      ' FROM XP_FERGER WHERE  (setor <> '''') ' + condicaoPeriodo +
      ' GROUP BY setor ORDER BY setor ', DirectoryListBox1.Directory, '',
      AdoQrGeral);

    if AdoQrGeral.REcordCount > 0 then
    begin
      with AdoQrGeral do
      begin
        with CheckSetores do
        begin
          guarde := ObjSemana.Create;
          guarde.setor := fieldbyName('SETOR').AsString;
          guarde.semanainicio := fieldbyName('INICIO').AsDateTime;
          guarde.semanafim := fieldbyName('FIM').AsDateTime;
          guarde.TipoMov := 'FERGERAL';
          guarde.tabela := 'FERGERAL';
          guarde.nomenovatabela := 'XP_FERGER';
          guarde.CAMPODATA := 'DTA_COCHO';
          // guarde.Opcao := resposta;
          nometabela := 'FERGERAL';
          literal := Format('Setor:%s    periodo:%s  a %s  %s',
            [fieldbyName('SETOR').AsString, FormatDateTime('dd/mm/yyyy',
            guarde.semanainicio), FormatDateTime('dd/mm/yyyy',
            guarde.semanafim), nometabela]);

          Items.AddObject(literal, guarde);
          Checked[Items.Count - 1] := true;
          if not sbImporta.Enabled then
            sbImporta.Enabled := true;
        end;
      end;
    end;
  end;

  if FileExists('XP_FERDAD.DBF') then
  begin
    condicaoPeriodo := '';
    if checkPeriodo.Checked then
    begin
      condicaoPeriodo := ' AND ' + '(DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') and CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') )';
    end;

    AdoQrGeral := DevolveQueryLocal
      ('SELECT  setor, MAX(DATA) AS fim, MIN(DATA) AS inicio ' +
      ' FROM XP_FERDAD WHERE  (setor <> '''') ' + condicaoPeriodo +
      ' GROUP BY setor ORDER BY setor ', DirectoryListBox1.Directory, '',
      AdoQrGeral);

    if AdoQrGeral.REcordCount > 0 then
    begin
      with AdoQrGeral do
      begin
        with CheckSetores do
        begin
          guarde := ObjSemana.Create;
          guarde.setor := fieldbyName('SETOR').AsString;
          guarde.semanainicio := fieldbyName('INICIO').AsDateTime;
          guarde.semanafim := fieldbyName('FIM').AsDateTime;
          guarde.TipoMov := 'FERDADOS';
          guarde.CAMPODATA := 'DATA';
          guarde.nomenovatabela := 'XP_FERDAD';
          guarde.tabela := 'FERDADOS';
          // guarde.Opcao := resposta;
          nometabela := 'FERDADOS';
          literal := Format('Setor:%s    periodo:%s  a %s  %s',
            [fieldbyName('SETOR').AsString, FormatDateTime('dd/mm/yyyy',
            guarde.semanainicio), FormatDateTime('dd/mm/yyyy',
            guarde.semanafim), nometabela]);

          Items.AddObject(literal, guarde);
          Checked[Items.Count - 1] := true;
          if not sbImporta.Enabled then
            sbImporta.Enabled := true;
        end;
      end;
    end;
  end;

end;

procedure TFrmImporta.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmImporta.ImportaMovPonto: Boolean;
var
  tsetor: string;
  i, icheck: Integer;
  verdade: Boolean;
  vIndexname: string;
  oquery: TAdoQuery;
  maxreg, maxid: Integer;

  inclua_ID: Boolean;
  arrayjson: TJSONArray;
begin
  result := true;
  try
    // rotina para pegar dados cadastrais dos trabalhadores (CLTCAD e CLTFILHO) e
    // Avulsos

    verdade := false;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      verdade := true;

    end;

    if not verdade then
    begin
      Exit;
    end;

    verdade := false;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov = 'C') then
        verdade := true;
    end;
    if not verdade then
      Exit;

    AdoQrGeral := DevolveQueryLocal('Select * FROM XP_PONTO ',
      DirectoryListBox1.Directory, '', AdoQrGeral);

    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov <> 'C') then
        continue;

      if (ObjSemana(CheckSetores.Items.Objects[icheck]).Opcao = mrYes) then
      begin
        GenericoAdoEdite('DELETE FROM CLTPONTO ' + ' WHERE (SETOR = ''' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''')  ' +
          ' AND  (DATA  = CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + ''') ) ',
          dmAdoFinan.PATH_TRABALHO);
      end;
      // end;
      AdoQrGeral.Filter := 'SETOR = ''' +
        ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''' AND ' +
        ' (DATA = #' + FormatDateTime('dd/mm/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + '#) ';
      AdoQrGeral.Filtered := true;

      ADOCLTPOnto := DevolveQuery('Select * FROM CLTPONTO WHERE ' +
        ' (DATA = CTOD(''' + FormatDateTime('mm/dd/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + ''')) ' +
        ' and (SETOR = ''' + ObjSemana(CheckSetores.Items.Objects[icheck]).setor
        + ''')', dmAdoFinan.PATH_TRABALHO, '', ADOCLTPOnto);

      arrayjson := GenericoPesquisaCampo('SELECT MAX(NREG) FROM CLTPONTO',
        dmAdoFinan.PATH_TRABALHO);
      maxreg := 1;
      if (arrayjson.Size > 0) then
        maxreg := strtoint(arrayjson.Get(0).Value) + 1;

      arrayjson := GenericoPesquisaCampo('SELECT MAX(ID) FROM CLTPONTO',
        dmAdoFinan.PATH_TRABALHO);
      maxid := 1;
      if (arrayjson.Size > 0) then
        try
          maxid := strtoint(arrayjson.Get(0).Value) + 1;
        except
        end;
      // Showmessage('Gravando Setor:'+ObjSemana(CheckSetores.Items.Objects[icheck]).Setor);
      while not AdoQrGeral.eof do
      begin
        ADOCLTPOnto.Append;
        for i := 0 to AdoQrGeral.Fields.Count - 1 do
        begin
          if (ADOCLTPOnto.FieldDefs.IndexOf(AdoQrGeral.Fields[i]
            .DisplayName) < 0) then
            continue;
          if (AdoQrGeral.Fields[i].FieldKind = fkdata) then
            ADOCLTPOnto.fieldbyName(AdoQrGeral.Fields[i].DisplayName).Value :=
              AdoQrGeral.Fields[i].Value;
        end;
        if (ADOCLTPOnto.FieldDefs.IndexOf('NREG') > -1) then
          ADOCLTPOnto.fieldbyName('NREG').AsInteger := maxreg;
        maxreg := maxreg + 1;
        GraveRegistrocomId(ADOCLTPOnto, dmAdoFinan.PATH_TRABALHO,
          'CLTPONTO', maxid);
        ADOCLTPOnto.Post;
        maxid := maxid + 1;
        AdoQrGeral.next;
      end;
    end;
  except
    result := false;
  end;
  AdoQrGeral.Filter := '';
  AdoQrGeral.Filtered := false;
end;

function TFrmImporta.ImportaMovInsumo: Boolean;
var
  tsetor: string;
  i, icheck: Integer;
  Insumo: Boolean;
  vIndexname: string;
  oquery: TAdoQuery;
  maxreg, maxid: Integer;

  inclua_ID: Boolean;
  arrayjson: TJSONArray;

begin
  result := true;
  try
    // rotina para pegar dados cadastrais dos trabalhadores (CLTCAD e CLTFILHO) e
    // Avulsos

    Insumo := false;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov = 'I') then
        Insumo := true;

      if Insumo then
        break;

    end;

    if not Insumo then
      Exit;

    AdoQrGeral := DevolveQueryLocal('Select * FROM XP_MOVEST ',
      DirectoryListBox1.Directory, '', AdoQrGeral);

    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov <> 'I') then
        continue;

      // if (ObjSemana(CheckSetores.Items.Objects[icheck]).Opcao = mrYes) then
      // begin
      GenericoAdoEdite('DELETE FROM MOVEST ' + ' WHERE ' + '(TIPO = ' +
        QuotedStr('S') + ')  AND ' + '(TIPO2 <> ' + QuotedStr('T') + ')  AND ' +
        '(SETOR = ''' + ObjSemana(CheckSetores.Items.Objects[icheck]).setor +
        ''')  ' + ' AND  (DATA  BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + ''') AND ' +
        ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana + 6) + ''')) ',
        dmAdoFinan.PATH_TRABALHO);
      // end;

      AdoQrGeral.Filter := 'SETOR = ''' +
        ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''' AND ' +
        ' (DATA >= #' + FormatDateTime('dd/mm/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + '#) AND ' +
        ' (DATA <= #' + FormatDateTime('dd/mm/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana + 6) + '#) ';
      AdoQrGeral.Filtered := true;

      AdoMovest := DevolveQuery('Select * FROM MOVEST WHERE ' +
        ' (DATA  BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana) + ''') AND ' +
        ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        ObjSemana(CheckSetores.Items.Objects[icheck]).semana + 6) + ''')) ' +
        ' and (SETOR = ''' + ObjSemana(CheckSetores.Items.Objects[icheck]).setor
        + ''')', dmAdoFinan.PATH_TRABALHO, '', AdoMovest);

      arrayjson := GenericoPesquisaCampo('SELECT MAX(ID) FROM MOVEST',
        dmAdoFinan.PATH_TRABALHO);
      maxid := 1;
      if (arrayjson.Size > 0) then
        try
          maxid := strtoint(arrayjson.Get(0).Value) + 1;
        except
        end;
      // Showmessage('Gravando Setor:'+ObjSemana(CheckSetores.Items.Objects[icheck]).Setor);
      AdoQrGeral.First;
      while not AdoQrGeral.eof do
      begin
        AdoMovest.Append;
        for i := 0 to AdoQrGeral.Fields.Count - 1 do
        begin
          if (AdoMovest.FieldDefs.IndexOf(AdoQrGeral.Fields[i].DisplayName) < 0)
          then
            continue;
          if (AdoQrGeral.Fields[i].FieldKind = fkdata) then
            AdoMovest.fieldbyName(AdoQrGeral.Fields[i].DisplayName).Value :=
              AdoQrGeral.Fields[i].Value;
        end;
        GraveRegistrocomId(AdoMovest, dmAdoFinan.PATH_TRABALHO,
          'MOVEST', maxid);
        AdoMovest.Post;
        maxid := maxid + 1;
        AdoQrGeral.next;
      end;
    end;
  except
    result := false;
  end;
  AdoQrGeral.Filter := '';
  AdoQrGeral.Filtered := false;
end;

function TFrmImporta.ImportaFERMENTA: Boolean;
var
  tsetor: string;
  i, icheck: Integer;
  Insumo: Boolean;
  vIndexname: string;
  oquery: TAdoQuery;
  maxreg, maxid: Integer;

  inclua_ID: Boolean;
  arrayjson: TJSONArray;
  adolocal, AdoGeral: TADODataSet;
begin
  result := true;
  try

    // rotina para pegar dados cadastrais dos trabalhadores (CLTCAD e CLTFILHO) e
    // Avulsos

    Insumo := false;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if not CheckSetores.Checked[icheck] then
        continue;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov = 'FERDADOS')
      then
        Insumo := true;
      if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov = 'FERGERAL')
      then
        Insumo := true;

      if Insumo then
        break;

    end;
    if not Insumo then
      Exit;

    adolocal := TADODataSet.Create(nil);
    AdoGeral := TADODataSet.Create(nil);

    try
      AdoGeral := DevolveQueryLocal('Select * FROM XP_FERGER ',
        DirectoryListBox1.Directory, '', AdoGeral);

      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        if not CheckSetores.Checked[icheck] then
          continue;
        if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov <> 'FERGERAL')
        then
          continue;

        GenericoAdoEdite('DELETE FROM ' + ObjSemana(CheckSetores.Items.Objects
          [icheck]).tabela + ' ' + ' WHERE ' + '(SETOR = ''' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''')  ' +
          ' AND  (' + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
          '  BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + ''')) ',
          dmAdoFinan.PATH_TRABALHO);

        AdoGeral.Filter := 'SETOR = ''' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''' AND ' + ' ('
          + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA + ' >= #' +
          FormatDateTime('dd/mm/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          '#) AND ' + ' (' + ObjSemana(CheckSetores.Items.Objects[icheck])
          .CAMPODATA + ' <= #' + FormatDateTime('dd/mm/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + '#) ';
        AdoGeral.Filtered := true;

        adolocal := DevolveQuery('Select * FROM ' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).tabela + ' WHERE ' +
          ' (' + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
          '   BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + ''')) ' +
          ' and (SETOR = ''' + ObjSemana(CheckSetores.Items.Objects[icheck])
          .setor + ''')', dmAdoFinan.PATH_TRABALHO, '', adolocal);

        arrayjson := GenericoPesquisaCampo('SELECT MAX(ID) FROM ' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).tabela,
          dmAdoFinan.PATH_TRABALHO);
        maxid := 1;
        if (arrayjson.Size > 0) then
          try
            maxid := strtoint(arrayjson.Get(0).Value) + 1;
          except
          end;
        // Showmessage('Gravando Setor:'+ObjSemana(CheckSetores.Items.Objects[icheck]).Setor);

        while not AdoGeral.eof do
        begin
          adolocal.Append;
          for i := 0 to AdoGeral.Fields.Count - 1 do
          begin
            if (adolocal.FieldDefs.IndexOf(AdoGeral.Fields[i].DisplayName) < 0)
            then
              continue;
            if (AdoGeral.Fields[i].FieldKind = fkdata) then
              adolocal.fieldbyName(AdoGeral.Fields[i].DisplayName).Value :=
                AdoGeral.Fields[i].Value;
          end;
          GraveRegistrocomId(adolocal, dmAdoFinan.PATH_TRABALHO,
            ObjSemana(CheckSetores.Items.Objects[icheck]).tabela, maxid);
          adolocal.Post;
          maxid := maxid + 1;
          AdoGeral.next;
        end;
      end;
    finally
      adolocal.Destroy;
      AdoGeral.Destroy;
    end;

    adolocal := TADODataSet.Create(nil);
    AdoGeral := TADODataSet.Create(nil);

    try
      AdoGeral := DevolveQueryLocal('Select * FROM XP_FERDAD ',
        DirectoryListBox1.Directory, '', AdoGeral);

      for icheck := 0 to CheckSetores.Items.Count - 1 do
      begin
        if not CheckSetores.Checked[icheck] then
          continue;
        if (ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov <> 'FERDADOS')
        then
          continue;
        GenericoAdoEdite('DELETE FROM ' + ObjSemana(CheckSetores.Items.Objects
          [icheck]).tabela + ' ' + ' WHERE ' + '(SETOR = ''' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''')  ' +
          ' AND  (' + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
          '  BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + ''')) ',
          dmAdoFinan.PATH_TRABALHO);

        AdoGeral.Filter := 'SETOR = ''' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).setor + ''' AND ' + ' ('
          + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA + ' >= #' +
          FormatDateTime('dd/mm/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          '#) AND ' + ' (' + ObjSemana(CheckSetores.Items.Objects[icheck])
          .CAMPODATA + ' <= #' + FormatDateTime('dd/mm/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + '#) ';
        AdoGeral.Filtered := true;

        adolocal := DevolveQuery('Select * FROM ' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).tabela + ' WHERE ' +
          ' (' + ObjSemana(CheckSetores.Items.Objects[icheck]).CAMPODATA +
          '   BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio) +
          ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
          ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim) + ''')) ' +
          ' and (SETOR = ''' + ObjSemana(CheckSetores.Items.Objects[icheck])
          .setor + ''')', dmAdoFinan.PATH_TRABALHO, '', adolocal);

        arrayjson := GenericoPesquisaCampo('SELECT MAX(ID) FROM ' +
          ObjSemana(CheckSetores.Items.Objects[icheck]).tabela,
          dmAdoFinan.PATH_TRABALHO);
        maxid := 1;
        if (arrayjson.Size > 0) then
          try
            maxid := strtoint(arrayjson.Get(0).Value) + 1;
          except
          end;
        // Showmessage('Gravando Setor:'+ObjSemana(CheckSetores.Items.Objects[icheck]).Setor);

        while not AdoGeral.eof do
        begin
          adolocal.Append;
          for i := 0 to AdoGeral.Fields.Count - 1 do
          begin
            if (adolocal.FieldDefs.IndexOf(AdoGeral.Fields[i].DisplayName) < 0)
            then
              continue;
            if (AdoGeral.Fields[i].FieldKind = fkdata) then
              adolocal.fieldbyName(AdoGeral.Fields[i].DisplayName).Value :=
                AdoGeral.Fields[i].Value;
          end;
          GraveRegistrocomId(adolocal, dmAdoFinan.PATH_TRABALHO,
            ObjSemana(CheckSetores.Items.Objects[icheck]).tabela, maxid);
          adolocal.Post;
          maxid := maxid + 1;
          AdoGeral.next;
        end;
      end;
    finally
      adolocal.Destroy;
      AdoGeral.Destroy;
    end;

  except
    result := false;
  end;

end;

procedure TFrmImporta.dtData1Change(Sender: TObject);
var
  Ano, Mes, Dia: word;
  ano2, mes2, dia2: word;
begin

  sbImporta.Enabled := false;
  if dtData1.Date > dtData2.Date then
    dtData2.Date := dtData2.Date;

end;

procedure TFrmImporta.checkPeriodoClick(Sender: TObject);
begin
  if (Sender as TCheckBox).Checked then
  begin
    //
    dtData1.Enabled := true;
    dtData2.Enabled := true;
  end
  else
  begin
    //
    dtData1.Enabled := false;
    dtData2.Enabled := false;

  end;
  sbPreparar.Enabled := true;
  sbImporta.Enabled := false;

end;

function TFrmImporta.DevolveQueryLocal(sqlstring: string; diretorio: string;
  index: string; adodataset: TADODataSet): TADODataSet;

var
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJSONArray;
begin
  try
    if (not dmAdoFinan.SqlConnection1.Connected) then
      dmAdoFinan.SqlConnection1.Connected := true;
    jsonclass := ClassAdoParse.Create;
    arrayjson := AdoQueryLocal(diretorio, sqlstring, index);
    result := jsonclass.JSontoAdoDataSet(adodataset, arrayjson);
  except
    ShowMessage('Pesquisa Invalida:' + sqlstring);
    raise;
  end;

end;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;
var
  ADODataSet1: TADODataSet;
  ConnStr: WideString;
  ojson: ClassAdoParse;
begin
  ConnStr := 'Provider=VFPOLEDB.1;Data Source =' + diretorio + ';';
  ADODataSet1 := TADODataSet.Create(nil); // CoRecordSet.Create;
  // AdoDataSet1.Connection := AdoConnection1;
  ADODataSet1.ConnectionString := ConnStr;
  ADODataSet1.CommandType := CmdText;
  ADODataSet1.CommandText := strselect;
  ADODataSet1.CursorLocation := clUseClient;
  if (indexname <> '') then
    ADODataSet1.indexname := indexname;
  ADODataSet1.active := true;

  ojson := ClassAdoParse.Create;
  result := ojson.AdoDataSettoJson(ADODataSet1);

  ADODataSet1.active := false;
  // AdoConnection1.Connected := false;
  ADODataSet1.Destroy;
  ojson.Free;
end;

procedure TFrmImporta.FormDestroy(Sender: TObject);
begin
  AdoMovest.Destroy;
  oFolha.Destroy;
end;

procedure TFrmImporta.RadioGroup1Click(Sender: TObject);
begin
  sbImporta.Enabled := false;
end;

procedure TFrmImporta.dtData2Change(Sender: TObject);
begin
  sbImporta.Enabled := false;
  if dtData2.Date < dtData1.Date then
    dtData2.Date := dtData1.Date;

end;

procedure TFrmImporta.DirectoryListBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
  FileListBox1.Refresh;
end;

procedure TFrmImporta.DriveComboBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
end;

end.
