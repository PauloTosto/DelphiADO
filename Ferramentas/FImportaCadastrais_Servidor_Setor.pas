unit FImportaCadastrais_Servidor_Setor;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, StdCtrls, ExtCtrls, DB, AdoDb, Buttons, FileCtrl, CheckLst,
  ComCtrls, funcoes_trab_cliente, funcoes_server, adoparsept, System.JSON,
  funcoes_exporta_apoio, funcoes_conversao, funcoes_uti;

type

  // IMPORTAÇÂO  dos Cadastros DO ESCRITORIO para as Fazendas

  TFrmImpCadastrais_Serv_Setor = class(TForm)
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
    oPointCheck: TPoint;
    ListaArq: TStrings;
    TabelasDBF: TStrings;
    function ImportaGeral: Boolean;

    function DevolveQueryLocal(sqlstring: string; diretorio: string;
      Index: string; adodataset: TADODataSet): TADODataSet;

  public
    { Public declarations }
  end;

  ObjDiretorio = class(TObject)
    setor: string;
    dataorigem: TDateTime;
    datadestino: TDateTime;
    nometabelaoriginal: string;
    fonte: string;
    cabecalho: Boolean;
  end;

function AdoQueryLocal(diretorio: String; strselect: string;
  indexname: string = ''): TJSONArray;

var
  FrmImpCadastrais_Serv_Setor: TFrmImpCadastrais_Serv_Setor;

implementation

uses u_dmadofinan; // dmTRabalho;
{$R *.dfm}

procedure TFrmImpCadastrais_Serv_Setor.FormCreate(Sender: TObject);
begin
  sbExporta.Enabled := false;

  CheckSetores.Style := TlistBoxStyle.lbOwnerDrawFixed;
  oPointCheck := GetAveCharSize(CheckSetores.Canvas);
  TabelasDBF := ListaTabelas(dmadofinan.PATH_TRABALHO);

  ListaArq := TStringList.Create;

end;

procedure TFrmImpCadastrais_Serv_Setor.ExportarClick(Sender: TObject);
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
      tsetor := ObjDiretorio(CheckSetores.Items.Objects[i]).setor;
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
    ShowMessage('Falha na Importação de Cadastros');
  end;
  sbExporta.Enabled := false;

  Screen.Cursor := velhoCursor;
end;

procedure TFrmImpCadastrais_Serv_Setor.SpeedButton1Click(Sender: TObject);
  function PrepareCheckSetores(ListaArq: TStrings; fonte: string): Boolean;
  var
    datatimetabelasetor, datatimetabela_Imp: TDateTime;
    i: Integer;
    guarde: ObjDiretorio;
    DatasArq: TStrings;
  begin

    for i := 0 to ListaArq.Count - 1 do
    // lista com as tabelas dbf que ser~]ao importadas
    begin

      try
        // Result.AddObject('Created', fad.ftCreationTime);
        // Result.AddObject('Modified', fad.ftLastWriteTime);
        // Result.AddObject('Accessed', fad.ftLastAccessTime);

        if (TabelasDBF.IndexOf(ListaArq[i]) <> -1) then
        begin
          datatimetabelasetor := ReportFileTimes(dmadofinan.UD_MAPCLIENTE + '\'
            + 'DADOS\' + ListaArq[i] + '.DBF', 'Modified');
        end
        else
          datatimetabelasetor := DataVazia();

        if FileExists(DirectoryListBox1.Directory + '\' + ListaArq[i] + '.DBF')
        then
          datatimetabela_Imp := ReportFileTimes(DirectoryListBox1.Directory +
            '\' + ListaArq[i] + '.DBF', 'Modified')

        else
          datatimetabela_Imp := DataVazia();

        if (datatimetabela_Imp = DataVazia()) and
          (datatimetabelasetor = DataVazia()) then
          continue;

        if (datatimetabela_Imp = DataVazia()) then
          continue;

        if datatimetabela_Imp >= datatimetabelasetor then
        begin
          guarde := ObjDiretorio.Create;
          guarde.nometabelaoriginal := ListaArq[i];
          guarde.fonte := fonte;
          guarde.dataorigem := datatimetabela_Imp;
          guarde.datadestino := datatimetabelasetor;
          CheckSetores.AddItem(guarde.nometabelaoriginal, guarde);
          CheckSetores.Checked[CheckSetores.Count - 1] := true;
        end;

      except

      end;
    end;

  end;

var
  guarde: ObjDiretorio;
begin
  //

  if not DirectoryExists(DirectoryListBox1.Directory) then
  begin
    ShowMessage('Escolha Algum Diretorio Valido');
    Exit;
  end;
  CheckSetores.Clear;

  CheckSetores.Visible := false;

  ListaArq.Clear;
  // trabalho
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

  guarde := ObjDiretorio.Create;
  guarde.cabecalho := true;
  guarde.fonte := 'Trabalho';
  CheckSetores.AddItem('', guarde);
  CheckSetores.Header[CheckSetores.Items.Count - 1] := true;

  PrepareCheckSetores(ListaArq, 'Trabalho');
  ListaArq.Clear;
  // estrutura
  ListaArq.Add('NEGOCIO');
  ListaArq.Add('SETORES');
  ListaArq.Add('QUADRAS');
  ListaArq.Add('GLEBAS');
  ListaArq.Add('PLANTIO');
  ListaArq.Add('NOVOPLANTIO');
  ListaArq.Add('AREAS');
  guarde := ObjDiretorio.Create;
  guarde.cabecalho := true;
  guarde.fonte := 'Estrutura';
  CheckSetores.AddItem('', guarde);
  CheckSetores.Header[CheckSetores.Items.Count - 1] := true;

  PrepareCheckSetores(ListaArq, 'estrutura');

  ListaArq.Clear;
  // produto
  ListaArq.Add('TIPOPROD');
  ListaArq.Add('CATPROD');
  guarde := ObjDiretorio.Create;
  guarde.cabecalho := true;
  guarde.fonte := 'Produto';
  CheckSetores.AddItem('', guarde);
  CheckSetores.Header[CheckSetores.Items.Count - 1] := true;

  PrepareCheckSetores(ListaArq, 'produto');
  // almoxarifado
  ListaArq.Clear;
  ListaArq.Add('CADEST');
  ListaArq.Add('ARMAZEM');
  ListaArq.Add('CLASSMAT');
  ListaArq.Add('PLACON');
  guarde := ObjDiretorio.Create;
  guarde.cabecalho := true;
  guarde.fonte := 'Almoxarifado';
  CheckSetores.AddItem('', guarde);
  CheckSetores.Header[CheckSetores.Items.Count - 1] := true;

  PrepareCheckSetores(ListaArq, 'Almoxarifado');
  CheckSetores.Visible := true;
  sbExporta.Enabled := true;
end;

procedure TFrmImpCadastrais_Serv_Setor.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := CaFree;
end;

function TFrmImpCadastrais_Serv_Setor.ImportaGeral: Boolean;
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
  // obj: ObjSemana;
  inicio, fim: string;
  literalstr: string;
  nometabela, nometabelaoriginal, strcondicao: string;
  AdoMov: TADODataSet;
  destino,origem : string;
begin

  result := true;
  // refazer
  try
    if CheckSetores.Count < 1 then
    begin
      ShowMessage('Prepare antes');
      Exit;
    end;

    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;

   // Listacondicao := TStringList.Create;
    for icheck := 0 to CheckSetores.Items.Count - 1 do
    begin
      if CheckSetores.Checked[icheck] then
      begin
        origem := DirectoryListBox1.Directory + '\' + ObjDiretorio(
             CheckSetores.Items.Objects[icheck]).nometabelaoriginal + '.DBF';
        destino := dmadofinan.UD_MAPCLIENTE + '\'
            + 'DADOS\' + ObjDiretorio(
             CheckSetores.Items.Objects[icheck]).nometabelaoriginal + '.DBF';
         CopyFile(PWideChar(origem),PWideChar(destino),false);
      end;

    end;
  finally
    Screen.Cursor := velhoCursor;
    sbExporta.Enabled := false;
  end;
end;

procedure TFrmImpCadastrais_Serv_Setor.dtData1Change(Sender: TObject);
var
  Ano, Mes, Dia: word;
  ano2, mes2, dia2: word;
begin

  sbExporta.Enabled := false;

end;

procedure TFrmImpCadastrais_Serv_Setor.CheckSetoresDrawItem
  (Control: TWinControl; Index: Integer; Rect: TRect; State: TOwnerDrawState);
var
  tperiodo, tsetor: string;
  oguarde: ObjDiretorio;
  pixels: Integer;
  quant: double;
  filtro: string;
  cor: Integer;
begin
  // refazer
  (Control as TCheckListBox).Canvas.FillRect(Rect);
  if Index >= 0 then
  begin
    oguarde := ObjDiretorio((Control as TCheckListBox).Items.Objects[index]);
    if (Control as TCheckListBox).Header[Index] then
    begin
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 4 * oPointCheck.X,
        Rect.Top + 1, oguarde.fonte);
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 17 * oPointCheck.X,
        Rect.Top + 1, 'Servidor Data/Hora');
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 39 * oPointCheck.X,
        Rect.Top + 1, 'Local Data/Hora');
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 57 * oPointCheck.X,
        Rect.Top + 1, 'Observações');

    end
    else
    begin
      (Control as TCheckListBox).Canvas.TextOut(Rect.Left + 1 * oPointCheck.X,
        Rect.Top + 1, oguarde.nometabelaoriginal); // nome tabela

      if (oguarde.dataorigem <> DataVazia) then
      begin
        tperiodo := FormatDateTime('dd/mm/yyy hh:nn', oguarde.dataorigem);
        (Control as TCheckListBox).Canvas.TextOut
          (Rect.Left + 15 * oPointCheck.X, Rect.Top + 1, tperiodo);
      end;

      if (oguarde.datadestino <> DataVazia) then
      begin
        tperiodo := FormatDateTime('dd/mm/yyy hh:nn', oguarde.datadestino);
        (Control as TCheckListBox).Canvas.TextOut
          (Rect.Left + 35 * oPointCheck.X, Rect.Top + 1, tperiodo);
        if (oguarde.datadestino >= oguarde.dataorigem) then
        begin
          cor := (Control as TCheckListBox).Canvas.Font.Color;
          (Control as TCheckListBox).Canvas.Font.Color := clRed;
          tperiodo := '<Será Sobreescrito!!>';
          (Control as TCheckListBox).Canvas.TextOut
            (Rect.Left + 54 * oPointCheck.X, Rect.Top + 1, tperiodo);
          (Control as TCheckListBox).Canvas.Font.Color := cor;

        end;
      end
      else
      begin
        cor := (Control as TCheckListBox).Canvas.Font.Color;
        tperiodo := 'Local Será Criado';
        (Control as TCheckListBox).Canvas.TextOut
          (Rect.Left + 54 * oPointCheck.X, Rect.Top + 1, tperiodo);
        (Control as TCheckListBox).Canvas.Font.Color := cor;
      end

    end;
  end;
  //
end;

function TFrmImpCadastrais_Serv_Setor.DevolveQueryLocal(sqlstring: string;
  diretorio: string; Index: string; adodataset: TADODataSet): TADODataSet;

var
  jsonclass: ClassAdoParse; // .Create;
  arrayjson: TJSONArray;
begin
  try
    if (not dmadofinan.SqlConnection1.Connected) then
      dmadofinan.SqlConnection1.Connected := true;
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

procedure TFrmImpCadastrais_Serv_Setor.RadioGroup1Click(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpCadastrais_Serv_Setor.rgSoComprasClick(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpCadastrais_Serv_Setor.dtData2Change(Sender: TObject);
begin
  sbExporta.Enabled := false;
end;

procedure TFrmImpCadastrais_Serv_Setor.DirectoryListBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
  FileListBox1.Refresh;
end;

procedure TFrmImpCadastrais_Serv_Setor.DriveComboBox1Change(Sender: TObject);
begin
  CheckSetores.Clear;
end;

end.
