unit FImportaMov_Servidor_Setor;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, AdoDb, Buttons, FileCtrl, CheckLst,
  ComCtrls, funcoes_trab_cliente, funcoes_server, adoparsept, System.JSON,
  funcoes_exporta_apoio, funcoes_conversao;

type

  // IMPORTAÇÂO  dos MOVIMENTOS DO ESCRITORIO para as Fazendas

  TFrmImpMov_Serv_Setor = class(TForm)
    Label5: TLabel;
    DataSource1: TDataSource;
    DriveComboBox1: TDriveComboBox;
    DirectoryListBox1: TDirectoryListBox;
    Label1: TLabel;
    sbExporta: TSpeedButton;
    CheckSetores: TCheckListBox;
    SpeedButton1: TSpeedButton;
    FileListBox1: TFileListBox;
    AdoQrGeral: TADODataSet;
    ADOQrDetalhe2: TADODataSet;
    ADOQrDetalhe: TADODataSet;
    ADOCLTPOnto: TADODataSet;
    rgSoCompras: TRadioGroup;
    procedure FormCreate(Sender: TObject);
    procedure ExportarClick(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure dtData1Change(Sender: TObject);
    procedure RadioGroup1Click(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure DirectoryListBox1Change(Sender: TObject);
    procedure DriveComboBox1Change(Sender: TObject);
    procedure CheckSetoresDrawItem(Control: TWinControl; Index: Integer;
      Rect: TRect; State: TOwnerDrawState);
    procedure rgSoComprasClick(Sender: TObject);
  private
    { Private declarations }
    // oFolha: TAtualizaFolha_Cliente;

    // AdoMovest: TADODataSet;
    // function ImportaMovPonto: Boolean;
    oPointCheck: TPoint;

    function ImportaGeral: Boolean;

    function DevolveQueryLocal(sqlstring: string; diretorio: string;
      Index: string; adodataset: TADODataSet): TADODataSet;

  public
    { Public declarations }
  end;

  { ObjSemana = class(TObject)
    setor: string;
    semana: TDateTime;
    TipoMov: string;
    Opcao: Integer;
    end;
  }
  ObjSemana = class(TObject)
    setor: string;
    semanainicio: TDateTime;
    semanafim: TDateTime;
    TipoMov: string;
    nometabelaoriginal: string;
    literal: string;
    CAMPODATA: string;
    condicaoespecial: string;
    fonte: string;
  end;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;

var
  FrmImpMov_Serv_Setor: TFrmImpMov_Serv_Setor;

implementation

uses u_dmadofinan; // dmTRabalho;
{$R *.dfm}

procedure TFrmImpMov_Serv_Setor.FormCreate(Sender: TObject);
var
  guarde: ObjSemana;
  Ano, Mes, Dia: word;
begin
  sbExporta.Enabled := false;
  // oFolha := TAtualizaFolha_Cliente.Create(self);
  // DecodeDate(Date, Ano, Mes, Dia);

  // Dia := 1;

  CheckSetores.Style := TlistBoxStyle.lbOwnerDrawFixed;
  oPointCheck := GetAveCharSize(CheckSetores.Canvas);

end;

procedure TFrmImpMov_Serv_Setor.ExportarClick(Sender: TObject);
var
  tsetor: string;
  i: Integer;
  velhoCursor: TCursor;
  verdade: Boolean;
begin
  velhoCursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  verdade := false;
  tsetor := '';
  for i := 0 to CheckSetores.Items.Count - 1 do
    if CheckSetores.Checked[i] then
    begin
      verdade := true;
      tsetor := ObjSemana(CheckSetores.Items.Objects[i]).setor;
      break;
    end;
  if (verdade = false) then
  begin
    ShowMessage('Check não realizado');
    Exit;
  end;

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;

  try
    ImportaGeral;
  except
    sbExporta.Enabled := false;
    ShowMessage('Falha na Importação de Movimento');
  end;
  sbExporta.Enabled := false;

  Screen.Cursor := velhoCursor;
end;

procedure TFrmImpMov_Serv_Setor.SpeedButton1Click(Sender: TObject);
  function PrepareCheck_Tabela(str, fonte, nometabela, nometabelaoriginal,
    condicaoespecial: String; CAMPODATA: String = 'DATA'): Boolean;
  var
    QrGeral: TADODataSet;
    guarde: ObjSemana;
    tsetor, setornome: string;
    icheck: Integer;
  begin

    if nometabela = 'IP_MOVEST' then
      setornome := 'SETOR2'
    else
      setornome := 'SETOR';

    result := false;
    QrGeral := TADODataSet.Create(nil);
    try
      QrGeral := DevolveQueryLocal(str, DirectoryListBox1.Directory,
        '', QrGeral);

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
            guarde.fonte := fonte;
            guarde.setor := tsetor; // FieldbyName('SETOR').asString;
            guarde.semanainicio := FieldbyName('INICIO').AsDateTime;
            guarde.semanafim := FieldbyName('FIM').AsDateTime;
            guarde.TipoMov := nometabela;
            guarde.CAMPODATA := CAMPODATA;
            guarde.condicaoespecial := condicaoespecial;
            guarde.nometabelaoriginal := nometabelaoriginal;
            guarde.literal := 'Periodo:' + FieldbyName('INICIO').asString +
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
  i, resposta: Integer;
  guarde: ObjSemana;
  datasemana: TDate;
  oListPonto: TList;
  str, nometabela, nometabelaoriginal: string;
  condicaoespecial: string;
begin
  //

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;

  // DirectoryListBox1.Directory

  { if not FileExists('IP_PONTO.DBF') and not FileExists('IP_MOVEST.DBF') then
    begin
    ShowMessage('Tabelas Não Existe: XP_PONTO.DBF ou XP_MOVEST');
    Exit;
    end;
  }
  CheckSetores.Clear;
  // rever
  CheckSetores.Visible := false;
  if FileExists('IP_PONTO.DBF') then
  begin
    nometabela := 'IP_PONTO';
    nometabelaoriginal := 'CLTPONTO';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'trabalho', nometabela, nometabelaoriginal, '');

  end;

  if FileExists('IP_MOVEST.DBF') then
  begin
    nometabela := 'IP_MOVEST';
    nometabelaoriginal := 'MOVEST';
    str := 'SELECT '+
    'str(int(iif('+nometabela+'.setor<>'''',val('+nometabela+'.SETOR),VAL('+nometabela+'.DEPOSITO) )),2)  as setor2, MIN(DATA) as inicio,MAX(DATA) as fim FROM '
      + nometabela + ' ' + ' GROUP BY SETOR2 ORDER BY SETOR2';
    condicaoespecial := ' (TIPO = ''E'') OR (TIPO = ''S'' AND TIPO2=''T'') ';
    if (rgSoCompras.ItemIndex = 1) then
      condicaoespecial := '';

    PrepareCheck_Tabela(str, 'insumos', nometabela, nometabelaoriginal,
      condicaoespecial);

  end;
  condicaoespecial := '';
  if FileExists('IP_LOTE.DBF') then
  begin
    nometabela := 'IP_LOTE';
    nometabelaoriginal := 'LOTE';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'produto', nometabela, nometabelaoriginal, '',
      'DTA_ENT');

  end;

  if FileExists('IP_TRIAG.DBF') then
  begin
    nometabela := 'IP_TRIAG';
    nometabelaoriginal := 'TRIAG_MOV';
    str := 'SELECT SETOR,MIN(DTA_ENT) as inicio,MAX(DTA_ENT) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'produto', nometabela, nometabelaoriginal, '',
      'DTA_ENT');

  end;

  if FileExists('IP_PRODUTO.DBF') then
  begin
    nometabela := 'IP_PRODUTO';
    nometabelaoriginal := 'PRODUTO';
    str := 'SELECT SETOR,MIN(DATAE) as inicio,MAX(DATAE) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'produto', nometabela, nometabelaoriginal,
      '', 'DATAE');

  end;

  if FileExists('IP_CTACENT.DBF') then
  begin
    nometabela := 'IP_CTACENT';
    nometabelaoriginal := 'CTACENTR';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'geral', nometabela, nometabelaoriginal, '');

  end;

  if FileExists('IP_FOLHA.DBF') then
  begin
    nometabela := 'IP_FOLHA';
    nometabelaoriginal := 'CLTFOLHA';
    str := 'SELECT SETOR,MIN(DATA) as inicio,MAX(DATA) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'geral', nometabela, nometabelaoriginal, '');

  end;

  nometabela := 'IP_VENDAS';
  nometabelaoriginal := 'VENDAS';
  if FileExists(nometabela + '.DBF') then
  begin

    str := 'SELECT MIN(DATA) as inicio,MAX(DATA) as fim FROM ' + nometabela;
    PrepareCheck_Tabela(str, 'geral', nometabela, nometabelaoriginal, '');

  end;

  nometabela := 'IP_FRUTA';
  nometabelaoriginal := 'FRUTADLT';
  if FileExists(nometabela + '.DBF') then
  begin
    str := 'SELECT SETOR,MIN(DTACOMPRA) as inicio,MAX(DTACOMPRA) as fim FROM ' +
      nometabela + ' ' + ' GROUP BY SETOR ORDER BY SETOR';
    PrepareCheck_Tabela(str, 'produto', nometabela, nometabelaoriginal, '',
      'DTACOMPRA');
  end;

  CheckSetores.Visible := true;

  { for i := 0 to CheckSetores.Items.Count - 1 do
    begin
    CheckSetores.Items[i] := CheckSetores.Items[i] + ' ' +
    ObjSemana(CheckSetores.Items.Objects[i]).literal;
    end;
  }
end;

procedure TFrmImpMov_Serv_Setor.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmImpMov_Serv_Setor.ImportaGeral: Boolean;
var
  tsetor: string;
  i, icheck: Integer;
  Insumo: Boolean;
  vIndexname: string;
  oquery: TAdoQuery;
  maxreg, maxid: Integer;

  inclua_ID: Boolean;
  arrayjson: TJSONArray;

  Listacondicao: TStrings;
  velhoCursor: TCursor;
  obj: ObjSemana;
  inicio, fim: string;
  literalstr: string;
  nometabela, nometabelaoriginal, strcondicao: string;
  AdoMov: TADODataSet;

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
        // tabelanome
        i := Listacondicao.IndexOf(ObjSemana(CheckSetores.Items.Objects[icheck]
          ).TipoMov);
        if (i = -1) then
        begin
          obj := ObjSemana.Create;
          obj.literal := '';
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          // condicaoespecial := ObjSemana(CheckSetores.Items.Objects[icheck]).condicaoespecial;
          obj.condicaoespecial := ObjSemana(CheckSetores.Items.Objects[icheck])
            .condicaoespecial;
          obj.TipoMov := ObjSemana(CheckSetores.Items.Objects[icheck]).TipoMov;

          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'IP_MOVEST' then
              obj.literal := '( (SETOR = ' + QuotedStr(tsetor) + ')'
            else
              obj.literal := '( (iif(setor<>'''',val(SETOR),VAL(DEPOSITO) )  = '
                + tsetor + ') ';

          end;
          if obj.condicaoespecial <> '' then
          begin
            if tsetor <> '' then
              obj.literal := obj.literal + ' AND (' +
                obj.condicaoespecial + ') '
            else
              obj.literal := '( (' + obj.condicaoespecial + ') '
          end;

          obj.nometabelaoriginal := ObjSemana(CheckSetores.Items.Objects[icheck]
            ).nometabelaoriginal;
          obj.CAMPODATA := ObjSemana(CheckSetores.Items.Objects[icheck])
            .CAMPODATA;
          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);

          if obj.literal <> '' then
            obj.literal := obj.literal + ' AND ' + '(' + obj.CAMPODATA +
              ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
              QuotedStr(fim) + ') ) ) '
          else
            obj.literal := '(' + obj.CAMPODATA + ' BETWEEN CTOD(' +
              QuotedStr(inicio) + ') AND CTOD(' + QuotedStr(fim) + ') )  ';

          Listacondicao.AddObject(ObjSemana(CheckSetores.Items.Objects[icheck])
            .TipoMov, obj);
        end
        else
        begin
          tsetor := ObjSemana(CheckSetores.Items.Objects[icheck]).setor;
          obj := ObjSemana(Listacondicao.Objects[i]);
          literalstr := '';
          if tsetor <> '' then
          begin
            if obj.TipoMov <> 'IP_MOVEST' then
              literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')'
            else
              literalstr := '( (iif(setor<>'''',val(SETOR),VAL(DEPOSITO) )  = '
                + tsetor + ') ';
          end;

          // literalstr := '( (SETOR = ' + QuotedStr(tsetor) + ')';

          if obj.condicaoespecial <> '' then
          begin
            if tsetor <> '' then
              literalstr := literalstr + ' AND (' + obj.condicaoespecial + ') '
            else
              literalstr := '( (' + obj.condicaoespecial + ') '
          end;

          inicio := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanainicio);
          fim := formatdatetime('mm/dd/yyyy',
            ObjSemana(CheckSetores.Items.Objects[icheck]).semanafim);
          if literalstr <> '' then
          begin
            literalstr := literalstr + ' AND ' + '(' + obj.CAMPODATA +
              ' BETWEEN CTOD(' + QuotedStr(inicio) + ') AND CTOD(' +
              QuotedStr(fim) + ') ) ) ';
          end
          else
          begin
            literalstr := '(' + obj.CAMPODATA + ' BETWEEN CTOD(' +
              QuotedStr(inicio) + ') AND CTOD(' + QuotedStr(fim) + ') ) ';

          end;

          obj.literal := obj.literal + ' OR ' + literalstr;
          Listacondicao.Objects[i] := obj;
        end;
      end;
    end;

    for icheck := 0 to Listacondicao.Count - 1 do
    begin
      nometabela := ObjSemana(Listacondicao.Objects[icheck]).TipoMov;
      nometabelaoriginal := ObjSemana(Listacondicao.Objects[icheck])
        .nometabelaoriginal;
      strcondicao := ObjSemana(Listacondicao.Objects[icheck]).literal;
      AdoQrGeral := TADODataSet.Create(nil);

      AdoQrGeral := DevolveQueryLocal('Select * FROM  ' + nometabela +
        ' WHERE (ID = Null)', DirectoryListBox1.Directory, '', AdoQrGeral);

      Grave_AtualizandoFast_SemPrepararDiretorioOrigem(AdoQrGeral, strcondicao,
        nometabelaoriginal, dmAdoFinan.UD_MAPCLIENTE + '\DADOS', nometabela,
        DirectoryListBox1.Directory);
      // Reatualize ID único Somente para MOVEST
      Grave_RecompoeId(nometabelaoriginal, dmAdoFinan.UD_MAPCLIENTE + '\DADOS');

      AdoQrGeral.Destroy;
    end;
  finally
    Screen.Cursor := velhoCursor;

  end;
end;

procedure TFrmImpMov_Serv_Setor.dtData1Change(Sender: TObject);
var
  Ano, Mes, Dia: word;
  ano2, mes2, dia2: word;
begin

  sbExporta.Enabled := false;

end;

procedure TFrmImpMov_Serv_Setor.CheckSetoresDrawItem(Control: TWinControl;
  Index: Integer; Rect: TRect; State: TOwnerDrawState);
var
  tperiodo, tsetor: string;
  oguarde: ObjSemana;
  pixels: Integer;
  quant: double;
  filtro: string;
  cor: Integer;
begin
  (Control as TCheckListBox).Canvas.FillRect(Rect);
  if Index >= 0 then
  begin
    oguarde := ObjSemana((Control as TCheckListBox).Items.Objects[index]);

    tperiodo := '' + Datetostr(oguarde.semanainicio) + ' a ' +
      Datetostr(oguarde.semanafim);

    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 1 * oPointCheck.X,
      Rect.Top + 1, oguarde.fonte);

    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 11 * oPointCheck.X,
      Rect.Top + 1, copy(oguarde.TipoMov, 4)); // nome tabela

    if oguarde.setor <> '' then
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 20 * oPointCheck.X,
        Rect.Top + 1, ' Setor:' + oguarde.setor);

    (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 29 * oPointCheck.X,
      Rect.Top + 1, tperiodo);
    if (uppercase(oguarde.TipoMov) = 'IP_MOVEST') then
    begin
      cor := (Control as TCheckListBox).Canvas.Font.Color;
      (Control as TCheckListBox).Canvas.Font.Color := clRed;
      if rgSoCompras.ItemIndex = 0 then
        (Control as TCheckListBox).Canvas.TextOut
          (Rect.Left + 52 * oPointCheck.X, Rect.Top + 1, '<Só Entradas>')
      else
        (Control as TCheckListBox).Canvas.TextOut
          (Rect.Left + 52 * oPointCheck.X, Rect.Top + 1, '<Tudo>');

      (Control as TCheckListBox).Canvas.Font.Color := cor;

    end;

  end;

  //
end;

function TFrmImpMov_Serv_Setor.DevolveQueryLocal(sqlstring: string;
  diretorio: string; Index: string; adodataset: TADODataSet): TADODataSet;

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

procedure TFrmImpMov_Serv_Setor.RadioGroup1Click(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpMov_Serv_Setor.rgSoComprasClick(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpMov_Serv_Setor.dtData2Change(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpMov_Serv_Setor.DirectoryListBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
  FileListBox1.Refresh;
end;

procedure TFrmImpMov_Serv_Setor.DriveComboBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
end;

end.
