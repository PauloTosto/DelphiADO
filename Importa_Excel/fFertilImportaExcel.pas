unit fFertilImportaExcel;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Buttons, Data.DB, Data.Win.ADODB,
  Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls, ComObj, ExcelXp, Winapi.ActiveX,
  funcoes_conversao, Vcl.StdCtrls, Vcl.ComCtrls, System.Actions,
  Vcl.ActnList, Vcl.DBActns, ntableAdo, funcoes_transf_dbf, funcoes_uti, json,
  funcoes_server, funcoes_uti_API;

type
  TfrmFertilImportaExcel = class(TForm)
    Panel1: TPanel;
    DBGrid1: TDBGrid;
    DataSource1: TDataSource;
    SaveDialog1: TSaveDialog;
    Panel2: TPanel;
    SpeedButton2: TSpeedButton;
    DtData: TDateTimePicker;
    edSetor: TEdit;
    EdLab: TEdit;
    lbLab: TLabel;
    lbSetor: TLabel;
    spSalveDBF: TSpeedButton;
    ActionList1: TActionList;
    acGraveAltera: TDataSetInsert;
    sbGraveBloco: TSpeedButton;
    procedure spSalveDBFClick(Sender: TObject);
    procedure SpeedButton2Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure acGraveAlteraUpdate(Sender: TObject);
    procedure acGraveAlteraExecute(Sender: TObject);
    procedure sbGraveBlocoClick(Sender: TObject);

  private
    { Private declarations }
    metadata: TADODataSet;
    oE: Variant;
    ExcelApplication1: TExcelApplication;
    visibilidadeExcel: Boolean;
    LCID: integer;
    nomearquivonovo: string;
    tabeladbf: TADODataSet;
    oMestre: TadoFiltroEspecial;
    ADODataSet1: TADODataSet;
    AdoConnection1: TadoConnection;
    adoFertil: TADODataSet;

    function Letras(numerocol: integer): string;
    function PrepareExcelparaExportarTabela(): Boolean;

    function CrieTabelaVirtual(adodataset: TADODataSet): TADODataSet;

    function Verifique_CrieTabela(adoVirtual: TADODataSet): Boolean;

    function GraveFertilid(): Boolean;

  public
    { Public declarations }
  end;

var
  frmFertilImportaExcel: TfrmFertilImportaExcel;

implementation

uses u_dmadoFInan;

{$R *.dfm}

const
  Letras_alfa: array [1 .. 26] of char = ('A', 'B', 'C', 'D', 'E', 'F', 'G',
    'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V',
    'W', 'X', 'Y', 'Z');

  DEFAULT_CULTURA = '  1';


function TfrmFertilImportaExcel.CrieTabelaVirtual(adodataset: TADODataSet)
  : TADODataSet;
var
  i: integer;
  Fertilidade : TadoDataSet;
begin
  metadata := TADODataSet.Create(self);
  Fertilidade := TadoDataSet.Create(self);
  if FileExists(DmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'FERTILID.DBF') then
  begin
     Fertilidade := DevolveQuery('SELECT * FROM FERTILID where id = null',dmadofinan.PATH_TRABALHO,'',
                Fertilidade);
     metadata.Clone(Fertilidade);
     metadata.Recordset := nil;
     metadata.CreateDataSet;
     result := metadata;
     exit;
  end;


  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'NIVEL';
    DataType := ftInteger;
  end;

  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'PROD';
    DataType := ftString;
    size := 3;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'CULT';
    DataType := ftString;
    size := 3;
  end;

  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'EMISSOR';
    DataType := ftString;
    size := 20;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'DTACOLETA';
    DataType := ftDate;
  end;

  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'Setor';
    DataType := ftString;
    size := 2;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'Quadra';
    DataType := ftString;
    size := 3;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'SOLOINF'; // ;
    DataType := ftInteger; // ;
  end;
  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'SOLOSUP'; // ;
    DataType := ftInteger; // ;
  end;
  for i := 0 to ADODataSet1.FieldDefs.Count - 1 do
  begin
    if ((ADODataSet1.FieldDefs[i].DataType = ftInteger) or
      (ADODataSet1.FieldDefs[i].DataType = ftBCD) or
      (ADODataSet1.FieldDefs[i].DataType = ftFloat) or
      (ADODataSet1.FieldDefs[i].DataType = ftDate)) then
    begin
      with metadata.FieldDefs.AddFieldDef do
      begin
        Name := ADODataSet1.FieldDefs[i].Name; // ;
        if (ADODataSet1.FieldDefs[i].DataType = ftFloat) then
          DataType := ftBCD
        else
          DataType := ADODataSet1.FieldDefs[i].DataType; // ;
      end;
    end
    else if ADODataSet1.FieldDefs[i].DataType = ftString then
    begin
      with metadata.FieldDefs.AddFieldDef do
      begin
        Name := ADODataSet1.FieldDefs[i].Name; // ;
        DataType := ftString; // ;
        if ADODataSet1.FieldDefs[i].size > 50 then
          size := 45
        else
          size := ADODataSet1.FieldDefs[i].size;
      end;
    end;

  end;

  with metadata.FieldDefs.AddFieldDef do
  begin
    Name := 'OBS'; // ;
    DataType := ftString; // ;
    size := 45;
  end;





  metadata.CreateDataSet;
  result := metadata;

end;

procedure TfrmFertilImportaExcel.acGraveAlteraExecute(Sender: TObject);
  function PegQuadra(campo: string): string;
  var
    posicao: integer;
  begin
    result := '';
    posicao := Pos('BLOCO ', uppercase(campo));
    if posicao > 0 then
    begin
      Delete(campo, 1, posicao+5);
      result := primeirapalavra(campo);
      try
        result := complete(inttostr(strtoint(trim(result))), 3);
      except
      end;

    end;

  end;
  function PegCultura(campo: string): string;
  var
    i: integer;
    tlit: string;
  begin
    // ultima palavra
    campo := trim(campo);
    result := '';
    i := Length(campo);
    While i > 0 do
    begin
      if ((copy(campo, i, 1) <> ' ')) then
        result := copy(campo, i, 1) + result
      else
        break;
      i := i - 1;
    end;
    if result = '' then exit;

    i := DmAdoFinan.AtualizaQueries.IndexOf('CULTURA');
    if TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualizado = false
    then
      TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).atualize();
    with TAtualizaQueries(DmAdoFinan.AtualizaQueries.Objects[i]).adodataset do
    begin
      Filter := '(DESCRI LIKE ' + QuotedStr('%' + result + '%') + ')';
      Filtered := true;
      if recordCount > 0 then
        result := FieldbyName('COD').AsString
      else
        result := '';
    end;

  end;

var
  temi, tsetor: string;
  dataemi: TdateTime;
  book: TBytes;
  tquadra, tsetorpesq, tcult: string;
  i: integer;
begin
  if (oMestre.oTable = nil) or (oMestre.oTable.recordCount = 0) then
  begin
    ShowMessage('Tabela vazia');
    exit;
  end;

  oMestre.oTable.DisableControls;
  // book := oMestre.oTable.GetBookmark;

  temi := uppercase(primeirapalavra(EdLab.Text));
  dataemi := DtData.Date;
  tsetor := edSetor.Text;
  oMestre.oTable.Sort := '';
  oMestre.oTable.First;

  while (not oMestre.oTable.eof) do
  begin
    oMestre.oTable.Edit;
    tsetorpesq := '';

    if (Pos('20-40',oMestre.oTable.FieldbyName('CULTURA').AsString ) > 0) then
    begin
       oMestre.oTable.FieldbyName('SOLOINF').AsInteger := 20;
       oMestre.oTable.FieldbyName('SOLOSUP').AsInteger := 40;
    end;

    tcult := PegCultura(oMestre.oTable.FieldbyName('CULTURA').AsString);
    if tcult = '' then
       oMestre.oTable.FieldbyName('CULT').AsString := DEFAULT_CULTURA
    else
    oMestre.oTable.FieldbyName('CULT').AsString := tcult;

    tquadra := PegQuadra(oMestre.oTable.FieldbyName('CULTURA').AsString);
    tsetorpesq := '';
    if tquadra <> '' then
    begin
      oMestre.oTable.FieldbyName('QUADRA').AsString := tquadra;
      tsetorpesq := QuadraSetor_pela_Data(tquadra, dataemi);
    end;
    if (tsetor <> '') and (tsetorpesq <> '') and (tsetor <> tsetorpesq) then
    begin
      ShowMessage('Setor <> Setor Bloco em ' + oMestre.oTable.FieldbyName
        ('CULTURA').AsString)
    end;
    if (tsetorpesq <> '') then
      tsetor := tsetorpesq;
    oMestre.oTable.FieldbyName('SETOR').AsString := tsetor;
    oMestre.oTable.FieldbyName('DTACOLETA').AsDateTime := dataemi;
    oMestre.oTable.FieldbyName('EMISSOR').AsString := temi;
    oMestre.oTable.Post;
    oMestre.oTable.Next;
  end;
  // oMestre.oTable.GotoBookmark(book);
  oMestre.oTable.First;
  oMestre.oTable.EnableCOntrols;
  oMestre.DbGrid.Refresh;

end;

procedure TfrmFertilImportaExcel.acGraveAlteraUpdate(Sender: TObject);
begin
  if (DataSource1.DataSet <> nil) and (DataSource1.DataSet.Active) and
    (DataSource1.DataSet.recordCount > 0) and EdLab.Visible = true then
    (Sender as TAction).Enabled := true
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmFertilImportaExcel.FormCreate(Sender: TObject);
begin
  ExcelApplication1 := TExcelApplication.Create(self);
  oMestre := TadoFiltroEspecial.Create(self);
end;

procedure TfrmFertilImportaExcel.FormDestroy(Sender: TObject);
begin
  ExcelApplication1.Destroy;
  oMestre.Destroy;
end;

function TfrmFertilImportaExcel.GraveFertilid: Boolean;
var
  oArray: TJSONArray;
  adopesquisaID: TADODataSet;
  id: integer;
  str: string;
begin
  id := 0;
  adopesquisaID := TADODataSet.Create(self);
  adopesquisaID := DevolveQuery('SELECT MAX(ID) as maxid FROM FERTILID',
    DmAdoFinan.PATH_TRABALHO, '', adopesquisaID);
  if adopesquisaID.recordCount > 0 then
  begin
    id := adopesquisaID.FieldbyName('maxid').asInteger;
  end;
  INC(id, 1);

  oArray := TJSONArray.Create;
  oMestre.oTable.First;
  while not oMestre.oTable.eof do
  begin
    oMestre.oTable.Edit;
    oMestre.oTable.FieldbyName('ID').asInteger := id;
    oMestre.oTable.Post;
    str := ConstruaInclusao(oMestre.oTable, 'FERTILID');
    oArray.Add(str);
    oMestre.oTable.Next;
    INC(id, 1);
  end;

  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, DmAdoFinan.PATH_TRABALHO);

  except
    ShowMessage('Erro Gravar fertilid!! numero' + inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    result := false;
    raise;
  end;

end;

function TfrmFertilImportaExcel.Letras(numerocol: integer): string;
var
  inteiro: integer;
  resto: integer;
begin
  if numerocol > 26 then
  begin
    inteiro := numerocol div 26;
    resto := numerocol mod 26;
    result := Letras_alfa[inteiro] + Letras_alfa[resto];
  end
  else
  begin
    result := Letras_alfa[numerocol];
  end;

end;

procedure TfrmFertilImportaExcel.spSalveDBFClick(Sender: TObject);
var
  linhastr: string;
  numlinha, inicio, fim: integer;

begin
  //

  { try
    oE := GetActiveOleObject('Excel.Application');
    except
    oE := CreateOleObject('Excel.Application');
    end;
    oE.Workbooks.Open(SaveDialog1.FileName, false, false);
  }

  with SaveDialog1 do
  begin
    filename := '';
    Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    Title := 'Exportação para o Excel';
    if not Execute then
    begin
      exit;

    end;
  end;
  // ExcelApplication1 := TExcelApplication.create(nil);

  nomearquivonovo := PegCaminho(SaveDialog1.filename) + 'COPIADADOS' + '.' +
    PegExtensao(SaveDialog1.filename);

  if FileExists(nomearquivonovo) then
  begin
    if not DeleteFile(nomearquivonovo) then
    begin
      ShowMessage('Não consegui deletar ' + nomearquivonovo);
      exit;
    end;
  end;

  LCID := GetUserDefaultLCID;

  with ExcelApplication1 do
  begin
    try
      connect;
    except
      ShowMessage('Não Consegui abrir Excel')
    end;
    try
      visibilidadeExcel := Visible[LCID];
      {
        Open(const Filename: WideString; UpdateLinks: OleVariant; ReadOnly: OleVariant;
        Format: OleVariant; Password: OleVariant; WriteResPassword: OleVariant;
        IgnoreReadOnlyRecommended: OleVariant; Origin: OleVariant; Delimiter: OleVariant;
        Editable: OleVariant; Notify: OleVariant; Converter: OleVariant;
        AddToMru: OleVariant; Local: OleVariant; CorruptLoad: OleVariant; lcid: Integer): ExcelWorkbook; safecall;
      }

      Workbooks.Open(SaveDialog1.filename, false, true, emptyparam, emptyparam,
        emptyparam, emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
        emptyparam, emptyparam, emptyparam, emptyparam, LCID);
      // pesquise
      Visible[LCID] := true;
      // ShowMessage('Selecione linha de cabecalho da Tabela');

    finally

    end;

  end;

end;

function TfrmFertilImportaExcel.Verifique_CrieTabela
  (adoVirtual: TADODataSet): Boolean;
var
  i: integer;
begin
  result := true;
  if FileExists(DmAdoFinan.UD_MAPCLIENTE + '\DADOS\' + 'FERTILID.DBF') then
    exit;

  adoFertil := TADODataSet.Create(self);
  adoFertil.Clone(adoVirtual);
  adoFertil.Recordset := nil;
  adoFertil.CreateDataSet;
  try
    Crie_Nova_Tabela_DBF('FERTILID.DBF', adoFertil);

  except
    ShowMessage('Tabela não foi criada');
  end;
end;

function TfrmFertilImportaExcel.PrepareExcelparaExportarTabela: Boolean;
var
  numlinha, maxLinha, MaxColuna: integer;
  linhastr: string;
  i, z, j, inicio, fim: integer;
  linhaselecionada: Boolean;
  valor: oleVariant;
  codenome: widestring;
  enablesel: TOleEnum;
  orange: ExcelRange;
  queryTable: IPivotTable;
  nome: string;
  ot: PivotTable;
  despache: IDispatch;
  listacampos: TStrings;
  range_celulas: string;
begin

  try
    result := false;
    listacampos := TStringList.Create;

    ExcelApplication1.DisplayAlerts[LCID] := false;
    with ExcelApplication1.ActiveWorkBook.ActiveSheet as ExcelWorksheet do
    begin

      /// CABECA 1

      maxLinha := usedRange[0].EntireRow.Count;
      MaxColuna := usedRange[0].EntireColumn.Count;

      orange := usedRange[0];
      try
        z := orange.Column;
        j := orange.Row;
      except

      end;
      inicio := 0;
      fim := MaxColuna - 1;
      linhaselecionada := false;
      numlinha := 1;
      while (numlinha < (maxLinha + 1)) and (not linhaselecionada) do
      begin
        linhastr := inttostr(numlinha);
        linhaselecionada := false;

        for i := 0 to fim do
        begin
          orange := Range[Letras(i + 1) + linhastr, Letras(i + 1) + linhastr];
          if (numlinha = 1) and (i = 0) then
            EdLab.Text := orange.Text; // laboratorio

          // with orange do
          // select;
          // if (numlinha = 11) and (i = 1)  then
          // ShowMessage(orange.Text);
          try
            if (orange.Text = null) or (trim(orange.Text) = '') and (i > 6) then
              break
            else
            begin
              if uppercase(trim(orange.Text)) = 'DATA' then
              begin
                try
                  DtData.Date :=
                    strtodate(Range[Letras(i + 2) + linhastr,
                    Letras(i + 2) + linhastr].Text);
                except

                end;
              end;
            end;
          except
          end;
        end;
        if i = (fim + 1) then
        begin
          linhaselecionada := true;
          // break;
        end
        else
          INC(numlinha, 1);
      end;
      inicio := numlinha;

      while (numlinha < (inicio + 2)) and (linhaselecionada) do
      begin
        linhastr := inttostr(numlinha);
        linhaselecionada := false;
        for i := 0 to fim do
        begin
          orange := Range[Letras(i + 1) + linhastr, Letras(i + 1) + linhastr];
          with orange do
            select;
          if (orange.Text <> '') and (numlinha = inicio) then
          begin
            listacampos.Add(formatadoDBF(trim(orange.Text)));
          end
          else
          begin

          end;
        end;
        if i = fim then
        begin
          linhaselecionada := true;
          // break;
        end
        else
          INC(numlinha, 1);
      end;

      // ExcelApplication1.Workbooks.Add(EmptyParam,LCID);

      ExcelApplication1.ActiveWorkBook.Sheets.Add(emptyparam, emptyparam, 1,
        xlWorkSheet, LCID);

      (ExcelApplication1.ActiveWorkBook.Sheets[1] as ExcelWorksheet).Name :=
        'DadosExporta';

      Range[Letras(1) + inttostr(inicio), Letras(fim + 1) + inttostr(maxLinha)
        ].copy((ExcelApplication1.ActiveWorkBook.Sheets[1] as ExcelWorksheet)
        .usedRange[LCID]);

      { ExcelApplication1.Workbooks.Add(EmptyParam,LCID);
        (ExcelApplication1.Workbooks[ExcelApplication1.Workbooks.Count].Sheets[1] as ExcelWorksheet).Name:=
        'DadosExporta';
        Range[Letras(1) + Inttostr(inicio), Letras(fim + 1) + Inttostr(maxLinha)
        ].copy((ExcelApplication1.Workbooks[ExcelApplication1.Workbooks.Count].Sheets[1] as ExcelWorksheet)
        .usedRange[LCID]);
      }
    end;
    DtData.Visible := true;
    EdLab.Visible := true;
    edSetor.Visible := true;
    lbLab.Visible := true;
    lbSetor.Visible := true;


    // ExcelApplication1.Workbooks[ExcelApplication1.Workbooks.Count-1].Activate(LCID);

    { with (ExcelApplication1.Workbooks[ExcelApplication1.Workbooks.Count].Sheets[1] as ExcelWorksheet) do
      begin
      linhastr := Inttostr(1);
      for i := 0 to fim do
      begin
      if i < listacampos.Count then
      Range[Letras(i + 1) + linhastr, Letras(i + 1) + linhastr].Value2 :=
      listacampos[i];
      end;
      end;


      ExcelApplication1.Workbooks[ExcelApplication1.Workbooks.Count].SaveAs(nomearquivonovo,  OleVariant(xlNormal), '', '', false,
      false, xlNochange, xlLocalSessionChanges, false, emptyparam, emptyparam,
      emptyparam, LCID);
    }

    with (ExcelApplication1.ActiveWorkBook.Sheets[1] as ExcelWorksheet) do
    begin
      linhastr := inttostr(1);
      for i := 0 to fim do
      begin
        if i < listacampos.Count then
          Range[Letras(i + 1) + linhastr, Letras(i + 1) + linhastr].Value2 :=
            listacampos[i];
      end;
    end;

    ExcelApplication1.ActiveWorkBook.SaveAs(nomearquivonovo,
      oleVariant(xlNormal), '', '', false, false, xlExclusive,
      xlLocalSessionChanges, false, emptyparam, emptyparam, emptyparam, LCID);

  finally
    result := true;
  end;

end;

procedure TfrmFertilImportaExcel.sbGraveBlocoClick(Sender: TObject);
begin
  Verifique_CrieTabela(oMestre.oTable);
  GraveFertilid;
end;

procedure TfrmFertilImportaExcel.SpeedButton2Click(Sender: TObject);
var
  i: integer;
  campo: TField;

begin
  DtData.Visible := false;
  EdLab.Visible := false;
  edSetor.Visible := false;
  lbLab.Visible := false;
  lbSetor.Visible := false;

  with SaveDialog1 do
  begin
    filename := '';
    Filter := 'Documentos do Excel|*.XLS;Todos Arquivos|*.*';
    DefaultExt := 'XLS';
    Title := 'Exportação para o Excel';
    if not Execute then
    begin
      exit;

    end;
  end;

  nomearquivonovo := PegCaminho(SaveDialog1.filename) + 'COPIADADOS' + '.' +
    PegExtensao(SaveDialog1.filename);

  LCID := GetUserDefaultLCID;

  with ExcelApplication1 do
  begin
    try
      connect;
    except
      ShowMessage('Não Consegui abrir Excel')
    end;
    try
      visibilidadeExcel := Visible[LCID];
      Workbooks.Open(SaveDialog1.filename, false, true, emptyparam, emptyparam,
        emptyparam, emptyparam, emptyparam, emptyparam, emptyparam, emptyparam,
        emptyparam, emptyparam, emptyparam, emptyparam, LCID);

      Visible[LCID] := false;

    finally

    end;

  end;

  try
    AdoConnection1 := TadoConnection.Create(self);
    AdoConnection1.LoginPrompt := false;
    ADODataSet1 := TADODataSet.Create(self);
    if PrepareExcelparaExportarTabela = true then
    begin

      try

        AdoConnection1.ConnectionString :=
          'Provider=MSDASQL.1;Persist Security Info=False;Data Source=Excel_amostras;'
          + 'Initial Catalog=' + QuotedStr(nomearquivonovo) + ';';
        AdoConnection1.Connected := true;
      except

        ShowMessage('Conexao Ado falhou');
        exit;
      end;
      try

        ADODataSet1.Connection := AdoConnection1;
        ADODataSet1.CommandText := 'SELECT * FROM `DadosExporta$`';
        ADODataSet1.Active := true;
      except
        ADODataSet1.Destroy;
        ShowMessage('Pesquisa Excel falhou');
        exit;
      end;
      tabeladbf := CrieTabelaVirtual(ADODataSet1);

      ADODataSet1.First;
      while not ADODataSet1.eof do
      begin
        if (ADODataSet1.FieldByName('CULTURA').AsString = '') then
        begin
           ADODataSet1.Next;
           continue;
        end;

        tabeladbf.Insert;
        for i := 0 to ADODataSet1.FieldCount - 1 do
        begin
          if (tabeladbf.FieldDefs.IndexOf(ADODataSet1.Fields[i].DisplayName) < 0)
          then
            continue;
          if (ADODataSet1.FieldDefs[i].DataType = ftBCD) then
          begin
            tabeladbf.FieldbyName(ADODataSet1.Fields[i].DisplayName).AsFloat :=
              ADODataSet1.Fields[i].AsFloat;
          end
          else
            tabeladbf.FieldbyName(ADODataSet1.Fields[i].DisplayName).Value :=
              ADODataSet1.Fields[i].Value;
        end;
        tabeladbf.FieldbyName('SOLOINF').asInteger := 0;
        tabeladbf.FieldbyName('SOLOSUP').asInteger := 20;

        tabeladbf.Post;
        ADODataSet1.Next;
      end;

      with tabeladbf.FieldbyName('V') as TBCDField do // TFloatField do
      begin
        EditFormat := '##,##0.00';
        DisplayFormat := '##,##0.00';
      end;

      with oMestre do
      begin
        oTable := tabeladbf;
        DbGrid := DBGrid1;
        DbGrid.DataSource := DataSource1;
        DataSource1.DataSet := oTable;
        Campos.Clear;
        Campos.Add('EMISSOR');
        Campos.Cabecalho[Campos.Count - 1] := 'Lab';
        Campos.Tamanho[Campos.Count - 1] := 8;

        Campos.Add('DTACOLETA');
        Campos.Cabecalho[Campos.Count - 1] := 'Data';

        Campos.Add('SETOR');
        Campos.Cabecalho[Campos.Count - 1] := 'Setor';
        Campos.Tamanho[Campos.Count - 1] := 4;

        Campos.Add('Quadra');
        Campos.Cabecalho[Campos.Count - 1] := 'Quadra';
        Campos.Tamanho[Campos.Count - 1] := 6;

        Campos.Add('CULT');
        Campos.Cabecalho[Campos.Count - 1] := 'Cultura';
        Campos.Tamanho[Campos.Count - 1] := 6;



        Campos.Add('SOLOINF');
        Campos.Cabecalho[Campos.Count - 1] := 'De(cm)';
        Campos.Tamanho[Campos.Count - 1] := 6;

        Campos.Add('SOLOSUP');
        Campos.Cabecalho[Campos.Count - 1] := 'A (cm)';
        Campos.Tamanho[Campos.Count - 1] := 6;

        for i := 0 to ADODataSet1.FieldDefs.Count - 1 do
        begin
          Campos.Add(ADODataSet1.FieldDefs[i].Name);
          Campos.Cabecalho[Campos.Count - 1] := ADODataSet1.FieldDefs[i].Name;
          if (ADODataSet1.FieldDefs[i].DataType = ftString) then
          begin
            if ADODataSet1.FieldDefs[i].size > 50 then
              Campos.Tamanho[Campos.Count - 1] := 25
            else
              Campos.Tamanho[Campos.Count - 1] := ADODataSet1.FieldDefs[i].size;
          end
          else if (ADODataSet1.FieldDefs[i].DataType = ftDate) or
            (ADODataSet1.FieldDefs[i].DataType = ftDateTime) then
          begin
            Campos.Tamanho[Campos.Count - 1] := 10;
          end;
        end;

      end;
      oMestre.TesteNumerico := true;
      oMestre.ConfigureDBGrid;

      with tabeladbf.FieldbyName('V') as TBCDField do // TFloatField do
      begin
        EditFormat := '##,##0.00';
        DisplayFormat := '##,##0.00';
      end;

      oMestre.oTable.First;

      // DBGrid1.DataSource := DataSource1;
    end;
  finally
    AdoConnection1.Destroy;
    ADODataSet1.Destroy;
    ExcelApplication1.DisplayAlerts[LCID] := false; // Discard unsaved files....
    ExcelApplication1.Quit;
    ExcelApplication1.Disconnect;

  end;

end;

end.

// codenome := Get_CodeName;
// codenome := Get_Name;
// ExcelRange  := Get_Cells;
// queryTable := OLEObjects(1,LCID);
// queryTable := Tab;

{ try
  //function GroupObjects(Index: OleVariant; lcid: Integer): IDispatch; safecall
  despache := OLEObjects(1,LCID);
  except

  end;

  try
  //function GroupObjects(Index: OleVariant; lcid: Integer): IDispatch; safecall
  OLEObjects(0,LCID);
  except

  end;


  try
  despache := GroupObjects(1,LCID);
  except

  end;



  try
  despache := PivotTables(0,lcid);
  except

  end;
  try
  despache := PivotTables(1,lcid);
  except

  end;
}

{
  Range("A14:AC60").Select
  ActiveSheet.ListObjects.Add(xlSrcRange, Range("$A$14:$AC$60"), , xlYes).Name = _
  "Tabela3"

}
// ExcelApplication1.Sheets.
{ XLApplication.Workbooks[2].Sheets.Add(,,1,xlWorkSheet);
  Here is how to create a new chart:
  XLApplication.Workbooks[2].Sheets.Add(,,1,xlChart);
  In this case, the Add method of the Sheets object takes four parameters:
  1.	Before: A variant containing the sheet before which the new sheet is added.
  2.	After : A variant containing the sheet after which the new sheet is added.
  3.	Count: The number of sheets to add, with the value defaulting to one.
  4.	Type: One of the following constants: xlWorksheet, xlChart, xlExcel4MacroSheet, or xlExcel4IntlMacroSheet. The default value is xlWorksheet.

}

{
  Range("B16").Select
  ActiveWorkbook.RefreshAll
  ActiveWorkbook.RefreshAll
  ActiveWorkbook.RefreshAll
  Cells.Select
  Range("A14").Activate
  ActiveWindow.SmallScroll Down:=44
  Range("F60").Select
  ActiveSheet.ListObjects("Tabela1").ShowTotals = True
  Range("F61").Select

}
// oRange  := Get_UsedRange(LCID);

// ExcelApplication1.ActiveCell.QueryTable;

// numlinha := orange.Column;
// numlinha := orange.Row;
// queryTable:=QueryTables;
{ if (QueryTables.Count > 0) then
  begin
  // queryTable :=  QueryTables.Item(0);
  with (QueryTables.Item(0) as ExcelQueryTable) do
  begin
  if (FieldNames = true) then
  begin

  end;

  end;


  end; }
