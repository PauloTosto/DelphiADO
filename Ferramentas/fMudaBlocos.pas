unit fMudaBlocos;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls, ADODB,
  funcoes_server, ntableado, funcoes_conversao, System.JSON,
  funcoes_blocosnovos, Vcl.Grids, Vcl.DBGrids, Data.DB, Vcl.Buttons,
  Vcl.ComCtrls, funcoes_trab_cliente, funcoes_transf_dbf;

type

  TDiaRateio = Class(TOBJECT)
    Diarias: double;
    Horas50: double;
    Horas100: double;
    HorasFe: double;
    Horas_Efetivas: double;
    Quant: double;
    codigo: string;
    codigofrac: string;
    ListaIndCod: TStrings;
    constructor create;

  end;

  TSemana = class(TOBJECT)
    semana: array [1 .. 7] of TDiaRateio;
    semana_total: TDiaRateio;
    id: integer;
    nregistros: integer;
    perc: double;

    bloco: string;
    gleba: string;
    // semanamenorperc: integer;
    // semanamaiorperc: integer;

    horasExtrasSemanaPerc: double;
    horasExtrasSemana: integer;

    Quant: double;

    constructor create;
  end;

  TFrmMudaBlocos = class(TForm)
    Panel1: TPanel;
    Button1: TButton;
    SaveDialog1: TSaveDialog;
    Panel2: TPanel;
    DataSource1: TDataSource;
    DataSource2: TDataSource;
    DBGrid1: TDBGrid;
    DBGrid2: TDBGrid;
    spAlteraSetor: TSpeedButton;
    SpeedButton1: TSpeedButton;
    sbRateie_Blocos: TSpeedButton;
    SpeedButton2: TSpeedButton;
    ProgressBar1: TProgressBar;
    Label1: TLabel;
    sbRAteieCLTPONTO: TSpeedButton;
    DateTimePicker1: TDateTimePicker;
    Label2: TLabel;
    cbTabelas: TComboBox;
    Label3: TLabel;
    sbMySqltoDBF_PLantas: TSpeedButton;

    procedure Button1Click(Sender: TOBJECT);
    procedure FormCreate(Sender: TOBJECT);
    procedure FormClose(Sender: TOBJECT; var Action: TCloseAction);
    procedure spAlteraSetorClick(Sender: TOBJECT);
    procedure SpeedButton1Click(Sender: TOBJECT);
    procedure sbRateie_BlocosClick(Sender: TOBJECT);
    procedure SpeedButton2Click(Sender: TOBJECT);
    procedure sbRAteieCLTPONTOClick(Sender: TOBJECT);
    procedure sbMySqltoDBF_PLantasClick(Sender: TOBJECT);
  private
    oMuda, oArea: TadoFiltroEspecial;
    ListaCodigo: TStrings;
    ofolhaAtual: TAtualizaFolha_Cliente;
    adoCltCodig: TAdoDataSet;

    function AltereCentro(tabela, campo: string): Boolean;

    function RateieBlocos(adoOrigem: TAdoDataSet; adoMudaQua: TAdoDataSet;
      camposvlr: TStrings; bloco, gleba, condicaoperiodo, condicaoperiodogleba
      : String; maxid: integer; nometabela: string): Boolean;
    function RateieCLTPONTO(adoOrigem: TAdoDataSet; adoMudaQua: TAdoDataSet;
      bloco, gleba, condicaoperiodo, condicaoperiodogleba: String;
      maxid: integer; nometabela: string): Boolean;
    function RetornePonto(DataSet: TDataSet): TSemana;

    function CalculeDistribuaHorasExtra(ListaSemana: Tlist;
      aSemana, sobrasSemana: TSemana): integer;
    function PegCodigo(campo: string; numero: double): string;

    { Private declarations }
  public
    adoBlocos, adoarea: TAdoDataSet;
    { Public declarations }
  end;

  TObjValor = class(TOBJECT)
    valor: double;
  end;

var
  FrmMudaBlocos: TFrmMudaBlocos;

implementation

uses u_dmadofinan, fsenha;

{$R *.dfm}

const
  SETOR_ = ' 6';
  DATA_LIM = '20151101'; // '20131201 ';
  DATA_FIM = '22/10/2015'; // '30/11/2013';
  DATA_ULTIMO_PONTO = '20151021'; // '20131127'; quarta
  DATA_INICIO_MUDA_PONTO = '201203'; // '201203';

  DATA_PESQUISA_QUADRA_SETOR = '01/01/2015'; // '01/01/2013';

procedure TFrmMudaBlocos.Button1Click(Sender: TOBJECT);
var
  tarquivo: string;
begin

  SaveDialog1.DefaultExt := 'txt';
  SaveDialog1.Filter := 'Documentos do Texto|*.txt;Todos Arquivos|*.*';

  if SaveDialog1.Execute() then
  begin
    tarquivo := SaveDialog1.FileName;
  end
  else
  begin
    ShowMessage('Processo Abortado');
    exit;
  end;

  ComeceProcesso(tarquivo);

  adoBlocos := DevolveQuery('SELECT * FROM QUA_MUDA ', dmadofinan.PATH_TRABALHO,
    '', adoBlocos);

  adoarea := DevolveQuery('SELECT * FROM QUA_AREA ', dmadofinan.PATH_TRABALHO,
    '', adoarea);

  with oMuda do
  begin
    oTable := adoBlocos;
    dbgrid := DBGrid1;
    DataSource1.DataSet := oTable;
    dbgrid.DataSource := DataSource1;
  end;
  oMuda.Campos.Clear;
  oMuda.Campos.AddValores('CENTRO', 'Gleba', 6, false, 0);
  oMuda.Campos.AddValores('COD', 'Bloco', 6, false, 0);
  oMuda.Campos.AddValores('CODVELHO', 'Bloco Anterior', 12, false, 0);
  oMuda.Campos.AddValores('AREAVELHA', 'Area Velho', 12, false, 0);
  oMuda.Campos.AddValores('P_OLD_NEW', '% Velho', 12, false, 0);

  oMuda.ConfigureDBGrid;
  oMuda.dbgrid.Visible := true;

  with oArea do
  begin
    oTable := adoarea;
    dbgrid := DBGrid2;
    DataSource2.DataSet := oTable;
    dbgrid.DataSource := DataSource2;
  end;
  oArea.Campos.Clear;
  oArea.Campos.AddValores('COD', 'Bloco', 6, false, 0);
  oArea.Campos.AddValores('AREA', 'Hectares', 12, false, 0);
  oArea.ConfigureDBGrid;
  oArea.dbgrid.Visible := true;


  // DataSource1.DataSet := adoBlocos;
  // DataSource2.DataSet := adoarea;

end;

procedure TFrmMudaBlocos.FormClose(Sender: TOBJECT; var Action: TCloseAction);
begin
  Action := cafree;
  inherited;
end;

procedure TFrmMudaBlocos.FormCreate(Sender: TOBJECT);
begin

  Application.CreateForm(TFrmSenha, frmSenha);
  if (frmSenha.ShowModal = mrCancel) then
  begin
    frmSenha.Destroy;
    self.Close;
    exit;
  end
  else
  begin
    if trim(frmSenha.senha) <> 'MARIAMARIA' then
    begin
      frmSenha.Destroy;
      self.Close;
      exit;
    end;
    frmSenha.Destroy;
  end;
  adoCltCodig := TAdoDataSet.create(self);
  adoBlocos := TAdoDataSet.create(self);
  adoarea := TAdoDataSet.create(self);
  oMuda := TadoFiltroEspecial.create(self);
  oArea := TadoFiltroEspecial.create(self);

  Altera_tabelas_MudaCodigo('QUADRAS', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');



  { adoBlocos := CrieCampos_AdoBlocoMuda();
    adoArea := CrieCampos_AdoBlocoArea();

    adoBlocos := DevolveQuery('SELECT * FROM QUA_MUDA ', dmadofinan.PATH_TRABALHO,
    '', adoBlocos);

    adoarea := DevolveQuery('SELECT * FROM QUA_AREA ', dmadofinan.PATH_TRABALHO,
    '', adoarea);
    DataSource1.DataSet := adoBlocos;
    DataSource2.DataSet := adoarea;
    dbGrid1.Visible := true;
    dbGrid2.Visible := true; }
end;

function TFrmMudaBlocos.PegCodigo(campo: string; numero: double): string;
begin
  adoCltCodig.Filter := '(' + campo + ' <> 0 ) AND (HORAS <> 0)';
  adoCltCodig.Filtered := true;
  while not adoCltCodig.eof do
  begin
    if (ptround(adoCltCodig.fieldbyname(campo).asFloat, 3) = ptround(numero, 3))
    then
    begin
      result := adoCltCodig.fieldbyname('INDCOD').AsString;
      break;
    end;
    adoCltCodig.next;
  end;
  adoCltCodig.Filtered := false;
end;

function TFrmMudaBlocos.RateieBlocos(adoOrigem, adoMudaQua: TAdoDataSet;
  camposvlr: TStrings; bloco, gleba, condicaoperiodo, condicaoperiodogleba
  : String; maxid: integer; nometabela: string): Boolean;

  function RateioDistribuido(adoOrigem, copiarateio: TAdoDataSet;
    camposvlr: TStrings; bloco, gleba: string; inteiro: Boolean = false)
    : TAdoDataSet;
  var
    obj: TObjValor;
    Sobras, Totais: Tlist;
    i, j: integer;
    primeira: Boolean;

  begin
    result := TAdoDataSet.create(self);
    for i := 0 to adoOrigem.FieldDefs.Count - 1 do
    begin
      result.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
        adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size);

    end;
    result.CreateDataSet;
    j := 0;
    while j < copiarateio.RecordCount do
    begin
      result.Append;
      for i := 0 to adoOrigem.FieldCount - 1 do
      begin
        if (adoOrigem.Fields[i].FieldKind = fkdata) then
        begin
          if (adoOrigem.Fields[i].DataType = ftBCD) then
            result.fieldbyname(adoOrigem.Fields[i].DisplayName).asFloat :=
              adoOrigem.Fields[i].asFloat
          else
            result.fieldbyname(adoOrigem.Fields[i].DisplayName).Value :=
              adoOrigem.Fields[i].Value;
        end;
      end;
      result.Post;
      j := j + 1;

    end;

    Sobras := Tlist.create;
    Totais := Tlist.create;
    copiarateio.Sort := 'P_OLD_NEW';
    copiarateio.First;
    for i := 0 to camposvlr.Count - 1 do
    begin
      obj := TObjValor.create;
      obj.valor := adoOrigem.fieldbyname(camposvlr[i]).asFloat;
      Sobras.Add(obj);
      obj := TObjValor.create;
      obj.valor := adoOrigem.fieldbyname(camposvlr[i]).asFloat;
      Totais.Add(obj);
    end;

    result.First;
    while not copiarateio.eof do
    begin
      result.Edit;
      result.fieldbyname('mudou').Value := 1;
      result.fieldbyname(bloco).AsString :=
        copiarateio.fieldbyname('COD').AsString;
      { if (trim(gleba) <> '') and (copiarateio.FieldbyName('CENTRO').AsString
        <> '') then
        result.FieldbyName(gleba).AsString :=
        copiarateio.FieldbyName('CENTRO').AsString; }
      for i := 0 to camposvlr.Count - 1 do
      begin
        if (TObjValor(Totais[i]).valor = 0) then
          continue;
        if inteiro then
          result.fieldbyname(camposvlr[i]).asFloat :=
            Round(TObjValor(Totais[i]).valor *
            (copiarateio.fieldbyname('P_OLD_NEW').asFloat / 100))
        else

          result.fieldbyname(camposvlr[i]).asFloat :=
            ptround(TObjValor(Totais[i]).valor *
            (copiarateio.fieldbyname('P_OLD_NEW').asFloat / 100), 2);
        TObjValor(Sobras[i]).valor := TObjValor(Sobras[i]).valor -
          result.fieldbyname(camposvlr[i]).asFloat;
      end;
      result.Post;
      copiarateio.next;
      result.next;
    end;
    // coloca as sobras no maior..
    result.Edit;
    for i := 0 to camposvlr.Count - 1 do
    begin
      if (TObjValor(Sobras[i]).valor <> 0) then
        result.fieldbyname(camposvlr[i]).asFloat :=
          result.fieldbyname(camposvlr[i]).asFloat + TObjValor(Sobras[i]).valor;
    end;
    result.Post;
  end;

var
  copiarateio: TAdoDataSet;
  tcodvelho: string;
  adodistribua, adoresultado: TAdoDataSet;
  adoOrigemAlterado: TAdoDataSet;
  i, altera: integer;
  oexclua: TStrings;
  bMark: TBytes;
  str: string;
begin
  oexclua := TStringList.create;
  oexclua.Add('MUDOU');
  // oexclua.Add('CODVELHO');
  adoOrigemAlterado := TAdoDataSet.create(self);
  for i := 0 to adoOrigem.FieldDefs.Count - 1 do
  begin
    adoOrigemAlterado.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
      adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size);

  end;
  adoOrigemAlterado.CreateDataSet;

  copiarateio := TAdoDataSet.create(self);
  copiarateio.Clone(adoMudaQua);
  copiarateio.Recordset := nil;
  copiarateio.Recordset := CloneRecordSet(adoMudaQua.Recordset);
  adoMudaQua.Sort := 'codvelho';
  adoMudaQua.First;
  while not adoMudaQua.eof do
  begin
    if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '''') or
      (trim(adoMudaQua.fieldbyname('COD').AsString) = '''') or
      (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat = 0) then
    begin
      adoMudaQua.next;
      continue;
    end;
    // if trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '62' then
    // tcodvelho := '';

    if (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat = 100) then
    begin

      /// troca bloco sem necessidade de rateio
      ///
      adoMudaQua.next;
      continue;
    end;
    tcodvelho := adoMudaQua.fieldbyname('CODVELHO').AsString;

    copiarateio.Filter := 'CODVELHO = ''' + tcodvelho + '''';
    copiarateio.Filtered := true;

    adoOrigem.Filter := '(CODVELHO = ''' + tcodvelho + ''') ' +
      ' AND mudou = 0 ';
    adoOrigem.Filtered := true;

    while not adoOrigem.eof do
    begin
      bMark := adoOrigem.GetBookmark;

      copiarateio.First;
      if uppercase(nometabela) = 'PLANTIO' then
        adoresultado := RateioDistribuido(adoOrigem, copiarateio, camposvlr,
          bloco, gleba, true)
      else
        adoresultado := RateioDistribuido(adoOrigem, copiarateio, camposvlr,
          bloco, gleba, false);

      adoresultado.Last;
      // transfere para os alterados....
      adoOrigem.GotoBookmark(bMark);

      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
        if (adoresultado.Fields[i].FieldKind = fkdata) then
        begin
          if (adoresultado.Fields[i].DataType = ftBCD) then
            adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
              .asFloat := adoresultado.Fields[i].asFloat
          else
            adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
              .Value := adoresultado.Fields[i].Value;
        end;
      end;
      adoOrigemAlterado.fieldbyname('mudou').Value := 1;
      adoOrigemAlterado.Post;

      adoresultado.Delete;
      //

      adoresultado.First;

      while not adoresultado.eof do
      begin
        adoOrigemAlterado.Insert;
        for i := 0 to adoresultado.FieldCount - 1 do
        begin
          if (adoresultado.Fields[i].FieldKind = fkdata) then
          begin
            if (adoresultado.Fields[i].DataType = ftBCD) then
              adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
                .asFloat := adoresultado.Fields[i].asFloat
            else
              adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
                .Value := adoresultado.Fields[i].Value;
          end;
        end;
        adoOrigemAlterado.fieldbyname('ID').AsInteger := 0;
        adoOrigemAlterado.fieldbyname('mudou').Value := 2;
        adoOrigemAlterado.Post;
        adoresultado.next;
      end;

      adoOrigem.next;
    end;
    adoOrigem.First;
    // ao sair a condição do filtro é como deletar o registro...
    while adoOrigem.RecordCount <> 0 do
    begin
      try
        adoOrigem.Edit;
        adoOrigem.fieldbyname('mudou').Value := 3; // alterados
        adoOrigem.Post;
      except
      end;
      // adoOrigem.Next;
    end;

    while not adoMudaQua.eof and (tcodvelho = adoMudaQua.fieldbyname('CODVELHO')
      .AsString) do
    begin
      adoMudaQua.next;
    end;

  end;

  Label1.Visible := true;
  // Insere
  Label1.Caption := nometabela + ' Alterando Um a Um';
  Label1.Show;

  ProgressBar1.Position := 0;
  altera := 0;
  ProgressBar1.Max := adoMudaQua.RecordCount;
  // Rotina Alternativa de Mudança dos Blocos 1 a 1
  adoMudaQua.Sort := 'codvelho';
  adoMudaQua.First;
  while not adoMudaQua.eof do
  begin
    Inc(altera, 1);
    ProgressBar1.Position := altera;
    if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '''') or
      (trim(adoMudaQua.fieldbyname('COD').AsString) = '''') then
    begin
      adoMudaQua.next;
      continue;
    end;
    if (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat <> 100) then
    begin
      adoMudaQua.next;
      continue;
    end;
    str := 'UPDATE ' + nometabela + ' SET ' + bloco + ' = ''' +
      adoMudaQua.fieldbyname('COD').AsString + ''' WHERE (CODVELHO = ''' +
      adoMudaQua.fieldbyname('CODVELHO').AsString + ''') AND (SETOR = ' +
      QuotedStr(SETOR_) + ') ';
    if condicaoperiodo <> '' then
      str := str + ' AND ' + condicaoperiodo;
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    if condicaoperiodogleba <> '' then
    begin
      str := 'UPDATE ' + nometabela + ' SET ' + bloco + ' = ''' +
        adoMudaQua.fieldbyname('COD').AsString + ''', ' + gleba + ' = ''' +
        adoMudaQua.fieldbyname('CENTRO').AsString + ''' ' +
        ' WHERE (CODVELHO = ''' + adoMudaQua.fieldbyname('CODVELHO').AsString +
        ''') AND (SETOR = ' + QuotedStr(SETOR_) + ') AND ' +
        condicaoperiodogleba;
      GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    end;

    adoMudaQua.next;
  end;

  altera := 0;
  Label1.Visible := true;
  // Insere
  Label1.Caption := nometabela + 'Incluindo..';

  adoOrigemAlterado.Filter := ' mudou = 2 ';
  adoOrigemAlterado.Filtered := true;
  ProgressBar1.Max := adoOrigemAlterado.RecordCount;
  adoOrigemAlterado.First;
  Label1.Caption := nometabela;
  while not adoOrigemAlterado.eof do
  begin
    adoOrigemAlterado.Edit;
    InsereRegistrocomId(adoOrigemAlterado, dmadofinan.PATH_TRABALHO, nometabela,
      maxid, oexclua);
    Inc(maxid, 1);
    adoOrigemAlterado.Post;
    adoOrigemAlterado.next;
    Inc(altera, 1);

    ProgressBar1.Position := altera;

  end;
  // Usa ID ANTERIOR do maior rateado...
  ProgressBar1.Position := 0;
  altera := 0;
  Label1.Caption := nometabela + 'Alterando "mexidos"..';
  adoOrigemAlterado.Filter := ' mudou = 1 ';
  adoOrigemAlterado.Filtered := true;
  ProgressBar1.Min := 0;
  ProgressBar1.Max := adoOrigemAlterado.RecordCount;
  adoOrigemAlterado.First;
  while not adoOrigemAlterado.eof do
  begin
    adoOrigemAlterado.Edit;
    GraveRegistro(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
      nometabela, oexclua);
    adoOrigemAlterado.Post;
    adoOrigemAlterado.next;
    Inc(altera, 1);
    ProgressBar1.Position := altera;
  end;

  /// altera tudo
  /// inicialmente os que não sofreram rateio..
  ProgressBar1.Position := 0;
  altera := 0;

  //
  { adoOrigem.Filter := ' mudou = 1 ';
    adoOrigem.Filtered := true;
    altera := 0;
    ProgressBar1.Min := 0;
    ProgressBar1.Max := adoOrigem.RecordCount;
    Label1.Caption := nometabela + 'Alterando Um a Um ..';
    while not adoOrigem.eof do
    begin
    adoOrigem.Edit;
    GraveRegistro(adoOrigem, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
    adoOrigem.Post;
    adoOrigem.next;
    INC(altera, 1);
    ProgressBar1.Position := altera;
    end;
    ProgressBar1.Position := 0;
  }
  ShowMessage('Alterada ' + nometabela);
  adoOrigemAlterado.Destroy;
  Label1.Visible := false;
end;

procedure TFrmMudaBlocos.sbRateie_BlocosClick(Sender: TOBJECT);
var
  camposvlr: TStrings;
  adoOrigem: TAdoDataSet;
  omaxid: integer;
  arrayjson: TJSonArray;
  str: string;
begin

  if (cbTabelas.ItemIndex = 0) or (cbTabelas.ItemIndex = -1) then
  begin
    ShowMessage('Defina Tabela');
    exit;

  end;
  camposvlr := TStringList.create;
  adoBlocos := DevolveQuery('SELECT * FROM QUA_MUDA ', dmadofinan.PATH_TRABALHO,
    '', adoBlocos);

  if (cbTabelas.Items[cbTabelas.ItemIndex] = 'PLANTIO') then
  begin

    adoOrigem := TAdoDataSet.create(self);
    Altera_tabelas_MudaCodigo('PLANTIO', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem := DevolveQuery
      ('SELECT PLANTIO.*, 0 as mudou FROM PLANTIO WHERE SETOR = ' +
      QuotedStr(SETOR_) + ' ', dmadofinan.PATH_TRABALHO, '', adoOrigem);
    omaxid := 1;
    str := 'Select MAX(ID)  from PLANTIO';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
    begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
    end;

    camposvlr.Add('QUANT');

    RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUA', '', '', '', omaxid,
      'PLANTIO');

    Altera_tabelas_DeletaMudaCodigo('PLANTIO', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem.Destroy;

  end
  else if (cbTabelas.Items[cbTabelas.ItemIndex] = 'PRODUTO') then
  begin

    Altera_tabelas_MudaCodigo('PRODUTO', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');
    // Verifique_Tabelas('RESCISAO',DmadoFinan.PATH_TRABALHO, DmAdoFinan.UD_MAPCLIENTE+'\DADOS');
    adoOrigem := TAdoDataSet.create(self);
    adoOrigem := DevolveQuery
      ('SELECT PRODUTO.*, 0 as mudou FROM PRODUTO WHERE (PROD = ''  1'') AND SETOR = '
      + QuotedStr(SETOR_) + '  ', dmadofinan.PATH_TRABALHO, '', adoOrigem);
    omaxid := 1;
    str := 'Select MAX(ID)  from PRODUTO';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
    begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
    end;

    camposvlr.Add('NQUANT');
    camposvlr.Add('QUANT');
    camposvlr.Add('QUANT_FR');
    camposvlr.Add('QUANT_PA');
    camposvlr.Add('QUANT_RI');
    // camposvlr.Add('VLR_FR');
    // camposvlr.Add('VLR_PA');
    // camposvlr.Add('vQUANT_FR');
    // camposvlr.Add('VQUANT_PA');
    camposvlr.Add('KG_FAZ');
    camposvlr.Add('KG_ENT');
    camposvlr.Add('APROVE');
    camposvlr.Add('DESAPROVE');
    camposvlr.Add('BOM');
    camposvlr.Add('PEQ');
    camposvlr.Add('MOFO');
    camposvlr.Add('PO');

    RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUA', 'GLEBA',
      ' (DTOS(DATAE) < ' + QuotedStr(DATA_LIM) + ') ',
      ' (DTOS(DATAE) >= ' + QuotedStr(DATA_LIM) + ') ', omaxid, 'PRODUTO');

    { adoOrigem := TAdoDataSet.create(self);
      adoOrigem := DevolveQuery
      ('SELECT PRODUTO.*, 0 as mudou FROM PRODUTO WHERE (PROD = ''  2'') AND SETOR = '+QuotedStr(SETOR_)+'  ',
      dmadofinan.PATH_TRABALHO, '', adoOrigem);
      omaxid := 1;
      str := 'Select MAX(ID)  from PRODUTO';
      arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
      if (arrayjson.Size > 0) then
      begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
      end;

      camposvlr.Add('NQUANT');
      camposvlr.Add('QUANT');
      camposvlr.Add('QUANT_FR');
      camposvlr.Add('QUANT_PA');
      camposvlr.Add('QUANT_RI');
      camposvlr.Add('VLR_FR');
      camposvlr.Add('VLR_PA');
      camposvlr.Add('vQUANT_FR');
      camposvlr.Add('VQUANT_PA');

      RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUA', 'GLEBA',
      ' (DTOS(DATAE) < '+QUOTEDSTR(DATA_LIM) +') ', ' (DTOS(DATAE) >= '+QUOTEDSTR(DATA_LIM) +') ',
      omaxid, 'PRODUTO');
    }
    Altera_tabelas_DeletaMudaCodigo('PRODUTO', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem.Destroy;

  end
  else if (cbTabelas.Items[cbTabelas.ItemIndex] = 'NOVACLTFOLHA') then
  begin

    adoOrigem := TAdoDataSet.create(self);
    Altera_tabelas_MudaCodigo('CLTFOLHA', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');
    adoOrigem := DevolveQuery
      ('SELECT CLTFOLHA.*, 0 as mudou FROM NOVACLTFOLHA as CLTFOLHA  WHERE (SETOR = ' +
      QuotedStr(SETOR_) + ') AND  ' + ' (subs(DTOS(DATA),1,6) > ''200512'') ',
      dmadofinan.PATH_TRABALHO, '', adoOrigem);
    omaxid := 1;
    str := 'Select MAX(ID)  from NOVACLTFOLHA as CLTFOLHA ';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_TRABALHO);
    if (arrayjson.Size > 0) then
    begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
    end;
    camposvlr.Clear;
    camposvlr.Add('QUANT');
    camposvlr.Add('SALARIO');
    camposvlr.Add('VLR_HXS');
    camposvlr.Add('VLR_HXA');
    camposvlr.Add('VLR_HXN');
    camposvlr.Add('FGTS');
    camposvlr.Add('SALFAM');
    camposvlr.Add('INSS');
    camposvlr.Add('FERIAS');
    camposvlr.Add('DECIMO');
    camposvlr.Add('FGTS_DEC');
    camposvlr.Add('fGTS_FE');
    camposvlr.Add('EDUC');
    camposvlr.Add('TERC');
    camposvlr.Add('EDUC_DEC');
    camposvlr.Add('EDUC_FE');
    camposvlr.Add('MULTA_FGTS');
    camposvlr.Add('HX');
    camposvlr.Add('HXS');
    camposvlr.Add('HXA');
    camposvlr.Add('HXN');
    camposvlr.Add('HEFETIVA');
    camposvlr.Add('IRFONTE');
    camposvlr.Add('GRATIF');

    RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUADRA', 'CENTRO',
      ' (subs(DTOS(DATA),1,6) > ''200512'') AND (DTOS(DATA) < ' +
      QuotedStr(DATA_LIM) + ')', ' (DTOS(DATA) >= ' + QuotedStr(DATA_LIM) +
      ') ', omaxid, 'CLTFOLHA');
    Altera_tabelas_DeletaMudaCodigo('CLTFOLHA', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem.Destroy;

  end
  else if (cbTabelas.Items[cbTabelas.ItemIndex] = 'MOVEST') then
  begin

    adoOrigem := TAdoDataSet.create(self);
    Altera_tabelas_MudaCodigo('MOVEST', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem := DevolveQuery
      ('SELECT MOVEST.*, 0 as mudou FROM MOVEST WHERE SETOR = ' +
      QuotedStr(SETOR_) + ' ', dmadofinan.PATH_TRABALHO, '', adoOrigem);
    omaxid := 1;
    str := 'Select MAX(ID)  from MOVEST';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
    begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
    end;
    camposvlr.Clear;
    camposvlr.Add('QUANT');
    camposvlr.Add('VALOR');
    camposvlr.Add('QUANT_PA');
    camposvlr.Add('QUANT_FR');
    camposvlr.Add('VLR_PA');
    camposvlr.Add('VLR_FR');

    RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUADRA', 'GLEBA',
      ' (DTOS(DATA) < ' + QuotedStr(DATA_LIM) + ') ',
      ' (DTOS(DATA) >= ' + QuotedStr(DATA_LIM) + ') ', omaxid, 'MOVEST');
    Altera_tabelas_DeletaMudaCodigo('MOVEST', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem.Destroy;

  end
  else if (cbTabelas.Items[cbTabelas.ItemIndex] = 'CTACENTR') then
  begin

    adoOrigem := TAdoDataSet.create(self);
    Altera_tabelas_MudaCodigo('CTACENTR', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');
    adoOrigem := DevolveQuery
      ('SELECT CTACENTR.*, 0 as mudou FROM CTACENTR WHERE SETOR = ' +
      QuotedStr(SETOR_) + ' ', dmadofinan.PATH_TRABALHO, '', adoOrigem);
    omaxid := 1;
    str := 'Select MAX(ID)  from CTACENTR';
    arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size > 0) then
    begin
      omaxid := strtoint(arrayjson.Get(0).Value) + 1;
    end;
    camposvlr.Clear;
    camposvlr.Add('QUANT');
    camposvlr.Add('VALOR');

    RateieBlocos(adoOrigem, adoBlocos, camposvlr, 'QUADRA', 'GLEBA',
      ' (DTOS(DATA) < ' + QuotedStr(DATA_LIM) + ') ',
      ' (DTOS(DATA) >= ' + QuotedStr(DATA_LIM) + ') ', omaxid, 'CTACENTR');
    Altera_tabelas_DeletaMudaCodigo('CTACENTR', dmadofinan.PATH_TRABALHO,
      dmadofinan.UD_MAPCLIENTE + '\DADOS');

    adoOrigem.Destroy;

  end;
end;

procedure TFrmMudaBlocos.spAlteraSetorClick(Sender: TOBJECT);
var
  str: string;
begin
  //
  try
    str := 'UPDATE       LOTE  ' +
      ' SET                setor = '' 8'', lote = STR(VAL(ALLTRIM(lote)) + 700, 3) '
      + ' WHERE        (setor = '' 7'') AND (lote <> '''')';

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := 'UPDATE       PRODUTO  ' +
      ' SET                setor = '' 8'', lote = STR(VAL(alltrim(lote)) + 700, 3)  '
      + ' WHERE        (setor = '' 7'') AND (lote <> '''') ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE       SEGUE ' +
      ' SET                setor = '' 8'', lote = STR(VAL(alltrim(lote)) + 700, 3) '
      + ' WHERE        (setor = '' 7'') AND (lote <> '''') ';

    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    QUADRAS ' + ' SET                setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    GERPLANO ' + ' SET                setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    CUSPARC ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    str := ' UPDATE    CUSPARC ' + ' SET   setor_cre = '' 8'' ' +
      ' WHERE        (setor_cre = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    CLTCAD ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    CLTADIAN ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    CLTPONTO ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    LANCPRG ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    PLANTIO ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    str := ' UPDATE    MOVEST ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    CTACENTR ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    AUXAPROP ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    AUXAPROP ' + ' SET   setor_cre = '' 8'' ' +
      ' WHERE        (setor_cre = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    PFECHA ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    RATEIOCR ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    RATEIOCR ' + ' SET   setor_cre = '' 8'' ' +
      ' WHERE        (setor_cre = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    str := ' UPDATE    RATEIODB ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    RATEIODB ' + ' SET   setor_cre = '' 8'' ' +
      ' WHERE        (setor_cre = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    RECIBO ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    str := ' UPDATE    RECPARC ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    RECPARC ' + ' SET   setor_deb = '' 8'' ' +
      ' WHERE        (setor_deb = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    TABRATEI ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    PARCMOV ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    GLEBAS ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    str := ' UPDATE    GLEBAS ' + ' SET   setorant = '' 8'' ' +
      ' WHERE        (setorant = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    GLEBAS ' + ' SET   setorpos = '' 8'' ' +
      ' WHERE        (setorpos = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    GRATIF ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    LIDER ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    LNKCONTA ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    str := ' UPDATE    PARCFIS ' + ' SET   setor = '' 8'' ' +
      ' WHERE        (setor = '' 7'')  ';
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

  except
    ShowMessage(str);

  end;

end;

procedure TFrmMudaBlocos.SpeedButton1Click(Sender: TOBJECT);
begin
  AltereCentro('GERPLANO', 'CENTRO');
  AltereCentro('CUSPARC', 'CENTRO');
  AltereCentro('CUSPARC', 'CENTRO_CRE');
  AltereCentro('CONTRATO', 'GLEBA');
  AltereCentro('CLTCAD', 'GLECAD');
  AltereCentro('CLTADIAN', 'CENTRO');
  AltereCentro('CLTPONTO', 'FAZMOV');
  AltereCentro('LANCPRG', 'GLEBA');
  AltereCentro('MOVEST', 'GLEBA');
  AltereCentro('CTACENTR', 'GLEBA');
  AltereCentro('AUXAPROP', 'CENTRO');
  AltereCentro('AUXAPROP', 'CENTRO_CRE');
  AltereCentro('CLTDECIM', 'CENTRO');
  AltereCentro('PFECHA', 'GLEBA');
  AltereCentro('RATEIODB', 'CENTRO');
  AltereCentro('RATEIODB', 'CENTRO_CRE');
  AltereCentro('RATEIOCR', 'CENTRO');
  AltereCentro('RATEIOCR', 'CENTRO_CRE');
  AltereCentro('RECIBO', 'FAZMOV');
  AltereCentro('RECPARC', 'CENTRO');
  AltereCentro('RECPARC', 'CENTRO_DEB');
  AltereCentro('TABRATEI', 'CENTRO');
  AltereCentro('PARCMOV', 'GLEBA');
  AltereCentro('LIDER', 'GLEBA');
  AltereCentro('PARCFIS', 'CENTRO');
  AltereCentro('LNKCONTA', 'CENTRO');

end;

procedure TFrmMudaBlocos.SpeedButton2Click(Sender: TOBJECT);

  function RetifiqueBlocos(adoOrigem, adoMudaQua: TAdoDataSet;
    bloco, gleba: String; maxid: integer; nometabela: string): Boolean;
  var
    copiarateio: TAdoDataSet;
    tcodvelho: string;
    adodistribua, adoresultado: TAdoDataSet;
    adoOrigemAlterado: TAdoDataSet;
    i, altera, j: integer;
    oexclua, Outros, Glebas: TStrings;
    bMark: TBytes;
    glebanova: string;
    inicio, fim: tDate;
  begin
    oexclua := TStringList.create;
    Outros := TStringList.create;
    Glebas := TStringList.create;
    oexclua.Add('MUDOU');
    oexclua.Add('CODVELHO');

    // estrutura para as inclusoes
    adoOrigemAlterado := TAdoDataSet.create(self);
    for i := 0 to adoOrigem.FieldDefs.Count - 1 do
      adoOrigemAlterado.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
        adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size);

    adoOrigemAlterado.CreateDataSet;
    adoMudaQua.Sort := 'codvelho';
    adoMudaQua.First;

    while not adoMudaQua.eof do
    begin
      if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '') or
        (trim(adoMudaQua.fieldbyname('COD').AsString) = '') then
      begin

        adoMudaQua.next;
        continue;
      end;

      tcodvelho := adoMudaQua.fieldbyname('CODVELHO').AsString;
      Outros.Clear;
      Glebas.Clear;
      while not adoMudaQua.eof and
        (tcodvelho = adoMudaQua.fieldbyname('CODVELHO').AsString) do
      begin
        Outros.Add(adoMudaQua.fieldbyname('COD').AsString);
        Glebas.Add(adoMudaQua.fieldbyname('CENTRO').AsString);
        adoMudaQua.next;
      end;

      /// troca bloco sem necessidade de rateio

      adoOrigem.Filter := '(' + 'CODVELHO' + ' = ''' + tcodvelho + ''') ' +
        ' AND mudou = 0 ';
      adoOrigem.Filtered := true;

      adoOrigem.First;
      while not adoOrigem.eof do
      begin
        j := 0;
        adoOrigem.Edit;
        adoOrigem.fieldbyname(bloco).AsString := Outros[j];
        adoOrigem.fieldbyname('DESCRI').AsString := 'Bloco [' + Outros[j] + ']';
        inicio := adoOrigem.fieldbyname('INICIO').asDateTime;
        fim := adoOrigem.fieldbyname('fim').asDateTime;
        adoOrigem.Post;
        // encerra e insere com nova gleba
        if (adoOrigem.fieldbyname('FIM').asDateTime < strtodate('01/01/1900'))
        then
        begin
          adoOrigem.Edit;
          adoOrigem.fieldbyname('FIM').asDateTime := strtodate(DATA_FIM);
          adoOrigem.Post;
          // insere um novo
          adoOrigemAlterado.Insert;
          for i := 0 to adoOrigem.FieldCount - 1 do
          begin
            if (adoOrigem.Fields[i].FieldKind = fkdata) then
            begin
              if (adoOrigem.Fields[i].DataType = ftBCD) then
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .asFloat := adoOrigem.Fields[i].asFloat
              else
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .Value := adoOrigem.Fields[i].Value;
            end;
          end;
          adoOrigemAlterado.fieldbyname(bloco).AsString := Outros[j];
          adoOrigemAlterado.fieldbyname(gleba).AsString := Glebas[j];
          adoOrigemAlterado.fieldbyname('DESCRI').AsString := 'Bloco [' +
            Outros[j] + ']';
          adoOrigemAlterado.fieldbyname('INICIO').asDateTime :=
            (strtodate(DATA_FIM) + 1);
          adoOrigemAlterado.fieldbyname('FIM').asDateTime :=
            strtodate('30/12/1899');
          adoOrigemAlterado.fieldbyname('mudou').Value := 2;
          adoOrigemAlterado.Post;
        end;

        j := j + 1;
        while j < Outros.Count do
        begin
          adoOrigemAlterado.Insert;
          for i := 0 to adoOrigem.FieldCount - 1 do
          begin
            if (adoOrigem.Fields[i].FieldKind = fkdata) then
            begin
              if (adoOrigem.Fields[i].DataType = ftBCD) then
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .asFloat := adoOrigem.Fields[i].asFloat
              else
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .Value := adoOrigem.Fields[i].Value;
            end;
          end;
          adoOrigemAlterado.fieldbyname(bloco).AsString := Outros[j];
          adoOrigemAlterado.fieldbyname('mudou').Value := 2;
          adoOrigemAlterado.fieldbyname('DESCRI').AsString := 'Bloco [' +
            Outros[j] + ']';
          adoOrigemAlterado.fieldbyname('INICIO').asDateTime := inicio;
          adoOrigemAlterado.fieldbyname('fim').asDateTime := fim;
          adoOrigemAlterado.Post;
          if adoOrigemAlterado.fieldbyname('FIM').asDateTime <
            strtodate('01/01/1900') then
          begin
            adoOrigemAlterado.Edit;
            adoOrigemAlterado.fieldbyname('FIM').asDateTime :=
              strtodate(DATA_FIM);
            adoOrigemAlterado.Post;

            // insere um novo
            adoOrigemAlterado.Insert;
            for i := 0 to adoOrigem.FieldCount - 1 do
            begin
              if (adoOrigem.Fields[i].FieldKind = fkdata) then
              begin
                if (adoOrigem.Fields[i].DataType = ftBCD) then
                  adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                    .asFloat := adoOrigem.Fields[i].asFloat
                else
                  adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                    .Value := adoOrigem.Fields[i].Value;
              end;
            end;
            adoOrigemAlterado.fieldbyname(bloco).AsString := Outros[j];
            adoOrigemAlterado.fieldbyname(gleba).AsString := Glebas[j];
            adoOrigemAlterado.fieldbyname('DESCRI').AsString :=
              '' + Outros[j] + ']';
            adoOrigemAlterado.fieldbyname('INICIO').asDateTime :=
              strtodate(DATA_FIM);
            adoOrigemAlterado.fieldbyname('FIM').asDateTime :=
              strtodate('30/12/1899');
            adoOrigemAlterado.fieldbyname('mudou').Value := 2;
            adoOrigemAlterado.Post;
          end;
          j := j + 1;
        end;

        adoOrigem.next;
      end;
      adoOrigem.First;
      while not adoOrigem.eof do
      begin
        adoOrigem.Edit;
        adoOrigem.fieldbyname('mudou').Value := 1;
        adoOrigem.Post;
      end;
    end;

    { for i := 0 to Outros do
      begin
      adoOrigem.Filter := '(' + bloco + ' = ''' + Outros[i] + ''') ' +
      ' AND mudou = 1 ';
      while not adoOrigem.eof do
      begin
      if adoOrigem.FieldbyName('FIM').asFloat = 0 then
      begin
      adoOrigem.Edit;
      adoOrigem.FieldbyName('FIM').asDateTime :=
      strtodate('11/30/2013');
      adoOrigem.Post;
      end;
      adoOrigem.Next;
      end;
      end;
      for i := 0 to Outros do
      begin

      adoOrigemAlterado.Filter := '(' + bloco + ' = ''' + outros[i] +
      ''') ' + ' AND mudou = 1 ';
      while not adoOrigemAlterado.eof do
      begin
      if adoOrigemAlterado.FieldbyName('FIM').asFloat = 0 then
      begin
      adoOrigemAlterado.Edit;
      adoOrigemAlterado.FieldbyName('FIM').asDateTime :=
      strtodate('11/30/2013');
      adoOrigemAlterado.Post;




      end;
      adoOrigemAlterado.Next;
      end;

      end;
      adoMudaQua.Next;

      end;
      end;

      { if (trim(gleba) <> '') and (trim(adoMudaQua.FieldbyName('CENTRO').AsString) <> '') then
      adoOrigem.FieldbyName(gleba).AsString :=
      adoMudaQua.FieldbyName('CENTRO').AsString; }

    { tcodvelho := adoMudaQua.FieldbyName('CODVELHO').AsString;

      adoOrigem.Filter := '(' + bloco + ' = ''' + tcodvelho + ''') ' +
      ' AND mudou = 0 ';
      adoOrigem.Filtered := true;

      while not adoOrigem.eof do
      begin
      bMark := adoOrigem.GetBookmark;
      adoOrigem.GotoBookmark(bMark);

      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
      if (adoresultado.Fields[i].FieldKind = fkdata) then
      begin
      if (adoresultado.Fields[i].DataType = ftBCD) then
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).asFloat :=
      adoresultado.Fields[i].asFloat
      else
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).Value :=
      adoresultado.Fields[i].Value;
      end;
      end;
      adoOrigemAlterado.FieldbyName('mudou').Value := 1;
      adoOrigemAlterado.Post;

      adoresultado.Delete;
      //

      adoresultado.First;

      while not adoresultado.eof do
      begin
      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
      if (adoresultado.Fields[i].FieldKind = fkdata) then
      begin
      if (adoresultado.Fields[i].DataType = ftBCD) then
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).asFloat :=
      adoresultado.Fields[i].asFloat
      else
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).Value :=
      adoresultado.Fields[i].Value;
      end;
      end;
      adoOrigemAlterado.FieldbyName('ID').AsInteger := 0;
      adoOrigemAlterado.FieldbyName('mudou').Value := 2;
      adoOrigemAlterado.Post;
      adoresultado.Next;
      end;

      adoOrigem.Next;
      end;
      adoOrigem.First;
      // ao sair a condição do filtro é como deletar o registro...
      while not adoOrigem.eof do
      begin
      adoOrigem.Edit;
      adoOrigem.FieldbyName('mudou').Value := 3; // alterados
      adoOrigem.Post;
      // adoOrigem.Next;
      end;

      while not adoMudaQua.eof and
      (tcodvelho = adoMudaQua.FieldbyName('CODVELHO').AsString) do
      begin
      adoMudaQua.Next;
      end;

      end;
    }
    altera := 0;
    Label1.Visible := true;
    // Insere
    adoOrigemAlterado.Filter := ' mudou = 2 ';
    adoOrigemAlterado.Filtered := true;
    adoOrigemAlterado.First;
    while not adoOrigemAlterado.eof do
    begin
      adoOrigemAlterado.Edit;
      InsereRegistrocomId(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
        nometabela, maxid, oexclua);
      Inc(maxid, 1);
      adoOrigemAlterado.Post;
      adoOrigemAlterado.next;
      Inc(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
    end;
    // Usa ID ANTERIOR do maior rateado...
    { adoOrigemAlterado.Filter := ' mudou = 1 ';
      adoOrigemAlterado.Filtered := true;
      adoOrigemAlterado.First;
      while not adoOrigemAlterado.eof do
      begin
      adoOrigemAlterado.Edit;
      GraveRegistro(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
      nometabela, oexclua);
      adoOrigemAlterado.Post;
      adoOrigemAlterado.Next;
      INC(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
      end;
    }
    /// altera tudo
    /// inicialmente os que não sofreram rateio..
    adoOrigem.Filter := ' mudou = 1 ';
    adoOrigem.Filtered := true;
    while not adoOrigem.eof do
    begin
      adoOrigem.Edit;
      GraveRegistro(adoOrigem, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
      adoOrigem.Post;
      adoOrigem.next;
      Inc(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
    end;

    Label1.Visible := false;
  end;

// novo retifique
  function NovoRetifiqueBlocos(adoOrigem, adoMudaQua: TAdoDataSet;
    bloco, gleba: String; maxid: integer; nometabela: string): Boolean;
  var
    copiarateio: TAdoDataSet;
    tcodvelho: string;
    adodistribua, adoresultado: TAdoDataSet;
    adoOrigemAlterado: TAdoDataSet;
    i, altera, j: integer;
    oexclua, Outros, Glebas: TStrings;
    bMark: TBytes;
    glebanova: string;
    inicio, fim: tDate;
  begin
    oexclua := TStringList.create;
    Outros := TStringList.create;
    Glebas := TStringList.create;
    oexclua.Add('MUDOU');
    oexclua.Add('CODVELHO');

    // estrutura para as inclusoes
    adoOrigemAlterado := TAdoDataSet.create(self);
    for i := 0 to adoOrigem.FieldDefs.Count - 1 do
      adoOrigemAlterado.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
        adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size);

    adoOrigemAlterado.CreateDataSet;


    adoMudaQua.Sort := 'codvelho';
    adoMudaQua.First;

    while not adoMudaQua.eof do
    begin
      if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '') or
        (trim(adoMudaQua.fieldbyname('COD').AsString) = '') then
      begin

        adoMudaQua.next;
        continue;
      end;

      tcodvelho := adoMudaQua.fieldbyname('CODVELHO').AsString;
      Outros.Clear;
      Glebas.Clear;
      while not adoMudaQua.eof and
        (tcodvelho = adoMudaQua.fieldbyname('CODVELHO').AsString) do
      begin
        Outros.Add(adoMudaQua.fieldbyname('COD').AsString);
        Glebas.Add(adoMudaQua.fieldbyname('CENTRO').AsString);
        adoMudaQua.next;
      end;
      if (Outros.Count = 0) then
      begin
         continue;
      end;

      /// troca bloco sem necessidade de rateio

      adoOrigem.Filter := '(' + 'CODVELHO' + ' = ''' + tcodvelho + ''') '+
        ' AND mudou = 0 ';
      adoOrigem.Filtered := true;

      adoOrigem.First;
      while not adoOrigem.eof do
      begin

        // encerra e insere com nova gleba
        if (adoOrigem.fieldbyname('FIM').asDateTime < strtodate('01/01/1900'))
        then
        begin
          adoOrigem.Edit;
          adoOrigem.fieldbyname('FIM').asDateTime := strtodate(DATA_FIM);
          adoOrigem.Post;
          // insere um novo
         { adoOrigemAlterado.Insert;
          for i := 0 to adoOrigem.FieldCount - 1 do
          begin
            if (adoOrigem.Fields[i].FieldKind = fkdata) then
            begin
              if (adoOrigem.Fields[i].DataType = ftBCD) then
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .asFloat := adoOrigem.Fields[i].asFloat
              else
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .Value := adoOrigem.Fields[i].Value;
            end;
          end;
          adoOrigemAlterado.fieldbyname(bloco).AsString := Outros[j];
          adoOrigemAlterado.fieldbyname(gleba).AsString := Glebas[j];
          adoOriC').AsString := 'Bloco [' +
            Outros[j] + ']';
          adoOrigemAlterado.fieldbyname('INICIO').asDateTime :=
            (strtodate(DATA_FIM) + 1);
          adoOrigemAlterado.fieldbyname('FIM').asDateTime :=
            strtodate('30/12/1899');
          adoOrigemAlterado.fieldbyname('mudou').Value := 2;
          adoOrigemAlterado.Post;  }
        end;

       // j := j + 1;
        j := 0;
        while j < Outros.Count do
        begin
          adoOrigemAlterado.Insert;
          for i := 0 to adoOrigem.FieldCount - 1 do
          begin
            if (adoOrigem.Fields[i].FieldKind = fkdata) then
            begin
              if (adoOrigem.Fields[i].DataType = ftBCD) then
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .asFloat := adoOrigem.Fields[i].asFloat
              else
                adoOrigemAlterado.fieldbyname(adoOrigem.Fields[i].DisplayName)
                  .Value := adoOrigem.Fields[i].Value;
            end;
          end;
          adoOrigemAlterado.fieldbyname(bloco).AsString := Outros[j];
          adoOrigemAlterado.fieldbyname('mudou').Value := 2;
          adoOrigemAlterado.fieldbyname('DESCRI').AsString := 'Bloco [' +
            Outros[j] + ']';
          adoOrigemAlterado.fieldbyname('INICIO').asDateTime := strtodate(DATA_FIM)+1;
          adoOrigemAlterado.fieldbyname('fim').asDateTime := strtodate('30/12/1899');
          adoOrigemAlterado.Post;
          j := j + 1;
        end;
        adoOrigem.next;
      end;
      adoOrigem.First;
      try
      while not adoOrigem.eof do
      begin
        adoOrigem.Edit;
        adoOrigem.fieldbyname('mudou').Value := 1;
        adoOrigem.Post;
      end;
      except
      end;
    end;

    { for i := 0 to Outros do
      begin
      adoOrigem.Filter := '(' + bloco + ' = ''' + Outros[i] + ''') ' +
      ' AND mudou = 1 ';
      while not adoOrigem.eof do
      begin
      if adoOrigem.FieldbyName('FIM').asFloat = 0 then
      begin
      adoOrigem.Edit;
      adoOrigem.FieldbyName('FIM').asDateTime :=
      strtodate('11/30/2013');
      adoOrigem.Post;
      end;
      adoOrigem.Next;
      end;
      end;
      for i := 0 to Outros do
      begin

      adoOrigemAlterado.Filter := '(' + bloco + ' = ''' + outros[i] +
      ''') ' + ' AND mudou = 1 ';
      while not adoOrigemAlterado.eof do
      begin
      if adoOrigemAlterado.FieldbyName('FIM').asFloat = 0 then
      begin
      adoOrigemAlterado.Edit;
      adoOrigemAlterado.FieldbyName('FIM').asDateTime :=
      strtodate('11/30/2013');
      adoOrigemAlterado.Post;




      end;
      adoOrigemAlterado.Next;
      end;

      end;
      adoMudaQua.Next;

      end;
      end;

      { if (trim(gleba) <> '') and (trim(adoMudaQua.FieldbyName('CENTRO').AsString) <> '') then
      adoOrigem.FieldbyName(gleba).AsString :=
      adoMudaQua.FieldbyName('CENTRO').AsString; }

    { tcodvelho := adoMudaQua.FieldbyName('CODVELHO').AsString;

      adoOrigem.Filter := '(' + bloco + ' = ''' + tcodvelho + ''') ' +
      ' AND mudou = 0 ';
      adoOrigem.Filtered := true;

      while not adoOrigem.eof do
      begin
      bMark := adoOrigem.GetBookmark;
      adoOrigem.GotoBookmark(bMark);

      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
      if (adoresultado.Fields[i].FieldKind = fkdata) then
      begin
      if (adoresultado.Fields[i].DataType = ftBCD) then
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).asFloat :=
      adoresultado.Fields[i].asFloat
      else
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).Value :=
      adoresultado.Fields[i].Value;
      end;
      end;
      adoOrigemAlterado.FieldbyName('mudou').Value := 1;
      adoOrigemAlterado.Post;

      adoresultado.Delete;
      //

      adoresultado.First;

      while not adoresultado.eof do
      begin
      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
      if (adoresultado.Fields[i].FieldKind = fkdata) then
      begin
      if (adoresultado.Fields[i].DataType = ftBCD) then
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).asFloat :=
      adoresultado.Fields[i].asFloat
      else
      adoOrigemAlterado.FieldbyName
      (adoresultado.Fields[i].DisplayName).Value :=
      adoresultado.Fields[i].Value;
      end;
      end;
      adoOrigemAlterado.FieldbyName('ID').AsInteger := 0;
      adoOrigemAlterado.FieldbyName('mudou').Value := 2;
      adoOrigemAlterado.Post;
      adoresultado.Next;
      end;

      adoOrigem.Next;
      end;
      adoOrigem.First;
      // ao sair a condição do filtro é como deletar o registro...
      while not adoOrigem.eof do
      begin
      adoOrigem.Edit;
      adoOrigem.FieldbyName('mudou').Value := 3; // alterados
      adoOrigem.Post;
      // adoOrigem.Next;
      end;

      while not adoMudaQua.eof and
      (tcodvelho = adoMudaQua.FieldbyName('CODVELHO').AsString) do
      begin
      adoMudaQua.Next;
      end;

      end;
    }
    altera := 0;
    Label1.Visible := true;
    // Insere
    adoOrigemAlterado.Filter := ' mudou = 2 ';
    adoOrigemAlterado.Filtered := true;
    adoOrigemAlterado.First;
    while not adoOrigemAlterado.eof do
    begin
      adoOrigemAlterado.Edit;
      InsereRegistrocomId(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
        nometabela, maxid, oexclua);
      Inc(maxid, 1);
      adoOrigemAlterado.Post;
      adoOrigemAlterado.next;
      Inc(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
    end;
    // Usa ID ANTERIOR do maior rateado...
    { adoOrigemAlterado.Filter := ' mudou = 1 ';
      adoOrigemAlterado.Filtered := true;
      adoOrigemAlterado.First;
      while not adoOrigemAlterado.eof do
      begin
      adoOrigemAlterado.Edit;
      GraveRegistro(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
      nometabela, oexclua);
      adoOrigemAlterado.Post;
      adoOrigemAlterado.Next;
      INC(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
      end;
    }
    /// altera tudo
    /// inicialmente os que não sofreram rateio..
    adoOrigem.Filter := ' mudou = 1 ';
    adoOrigem.Filtered := true;
    while not adoOrigem.eof do
    begin
      adoOrigem.Edit;
      GraveRegistro(adoOrigem, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
      adoOrigem.Post;
      adoOrigem.next;
      Inc(altera, 1);
      Label1.Caption := nometabela + ':' + inttostr(altera);
      Label1.Show;
    end;

    Label1.Visible := false;
  end;




var
  adoOrigem, adoApoio: TAdoDataSet;
  omaxid: integer;
  str: string;
  arrayjson: TJSonArray;
begin

  adoOrigem := TAdoDataSet.create(self);

  adoApoio := TAdoDataSet.create(self);

  adoApoio := DevolveQuery('SELECT * FROM QUA_MUDA  ', dmadofinan.PATH_TRABALHO,
    '', adoApoio);

  adoOrigem := DevolveQuery
    ('SELECT QUADRAS.*, 0 as mudou,QUA as CODVELHO FROM QUADRAS WHERE (SETOR = '
    + QuotedStr(SETOR_) + ') and (FIM = CTOD('''')) ', dmadofinan.PATH_TRABALHO, '', adoOrigem);
  omaxid := 1;
  str := 'Select MAX(ID)  from QUADRAS';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.Size > 0) then
  begin
    omaxid := strtoint(arrayjson.Get(0).Value) + 1;
  end;

  NovoRetifiqueBlocos(adoOrigem, adoApoio, 'QUA', 'GLEBA', omaxid, 'QUADRAS');

  adoOrigem.Destroy;

end;

function TFrmMudaBlocos.AltereCentro(tabela, campo: string): Boolean;
var
  de, para: TStrings;
  i: integer;
  str: string;
begin
  de := TStringList.create;
  para := TStringList.create;
  de.Add(' 760');
  de.Add(' 761');
  de.Add(' 763');
  de.Add(' 767');
  de.Add(' 770');
  de.Add(' 790');
  para.Add(' 860');
  para.Add(' 861');
  para.Add(' 863');
  para.Add(' 867');
  para.Add(' 870');
  para.Add(' 890');

  try
    for i := 0 to de.Count - 1 do
    begin
      str := ' UPDATE   ' + tabela + ' SET   ' + campo + ' = ''' + para[i] +
        ''' ' + ' WHERE        (' + campo + ' = ''' + de[i] + ''')  ';
      GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    end;
  except
    ShowMessage(str);

  end;
  de.Free;
  para.Free;
end;

function TFrmMudaBlocos.RetornePonto(DataSet: TDataSet): TSemana;

var
  i, j, ind_tab: integer;
  campo: string;
  oCodigo: TCLTCodigo;
  semana: TSemana;
  vet_sabado: TStrings;
  oPonto_IndDomingo: integer;
begin
  oPonto_IndDomingo := 4;
  vet_sabado := TStringList.create;
  for i := 1 to 4 do
    vet_sabado.Add(' ' + inttostr(i));
  for i := 1 to 9 do
    vet_sabado.Add('.' + inttostr(i));

  semana := TSemana.create;
  with DataSet do
    for j := 1 to 7 do
    begin
      campo := 'DIA' + trim(inttostr(j));
      if trim(fieldbyname(campo).AsString) = '' then
        continue;
      ind_tab := ListaCodigo.IndexOf(fieldbyname(campo).AsString);
      if ind_tab = -1 then
      begin
        ShowMessage('Tabela de Codigo Incoerente :' + fieldbyname(campo)
          .AsString);
        continue;
      end;
      oCodigo := TCLTCodigo(ListaCodigo.Objects[ind_tab]);
      if (oCodigo.Horas_Efetivas = 0) then
      begin
        semana.semana[j].codigo := oCodigo.INDCod;
        continue;
      end;

      if (oCodigo.Diarias = 0) and (oCodigo.Horas50 = 0) and
        (oCodigo.HorasFe = 0) and (fieldbyname('QUANT').asFloat = 0) then
      begin
        semana.semana[j].codigo := oCodigo.INDCod;
        continue;
      end;

      if (j = (oPonto_IndDomingo - 1)) and
        (vet_sabado.IndexOf(oCodigo.INDCod) = -1)

      then // sábado
      begin
        // caso de 'X' //' 7'//' 6'// ' 5' nos sabados
        semana.semana[j].Diarias := oCodigo.Diarias / 2;
        semana.semana[j].Horas_Efetivas := oCodigo.Horas_Efetivas / 2;
      end
      else
      begin
        semana.semana[j].Diarias := oCodigo.Diarias;
        semana.semana[j].Horas_Efetivas := oCodigo.Horas_Efetivas;
      end;

      semana.semana[j].Horas50 := oCodigo.Horas50;
      semana.semana[j].HorasFe := oCodigo.HorasFe;
      semana.semana[j].Horas_Efetivas := oCodigo.Horas_Efetivas;
      semana.semana[j].Quant := fieldbyname('QUANT').asFloat;
      semana.semana[j].codigo := oCodigo.INDCod;

      semana.semana_total.Diarias := semana.semana_total.Diarias +
        oCodigo.Diarias;
      semana.semana_total.Horas50 := semana.semana_total.Horas50 +
        oCodigo.Horas50;
      semana.semana_total.HorasFe := semana.semana_total.HorasFe +
        oCodigo.HorasFe;
      semana.semana_total.Horas_Efetivas := semana.semana_total.Horas_Efetivas +
        oCodigo.Horas_Efetivas;
      semana.semana_total.Quant := semana.semana_total.Quant +
        fieldbyname('QUANT').asFloat;

    end;
  // horario normal

  result := semana;
end;

function TFrmMudaBlocos.RateieCLTPONTO(adoOrigem, adoMudaQua: TAdoDataSet;
  bloco, gleba, condicaoperiodo, condicaoperiodogleba: String; maxid: integer;
  nometabela: string): Boolean;

  function RateioDistribuido(adoOrigem, copiarateio: TAdoDataSet;
    bloco, gleba: string; inteiro: Boolean = false): TAdoDataSet;
  var
    obj: TObjValor;
    Sobras, Totais: Tlist;
    i, j, ind: integer;
    primeira: Boolean;
    aSemana, sobrasSemana: TSemana;
    ListaSemana: Tlist;
    fatorfrac: double;
    fatorint: integer;
    iMaior, imenor: integer;
    menor, maior: double;
    nreg, nregmaior: integer;
    codigo: string;
    numdiasHExtra, numblocos: integer;
    sobraquant, totquant: double;
    oPonto_IndDomingo: integer;
    // totalHExtra, totalHExtraCalc, SobraHExtraCalc: double;
  begin
    oPonto_IndDomingo := 4;
    result := TAdoDataSet.create(self);
    for i := 0 to adoOrigem.FieldDefs.Count - 1 do
    begin
      result.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
        adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size);
    end;

    result.CreateDataSet;
    // j := 0;
    ListaSemana := Tlist.create;
    { maior := 0;
      menor := 200;
      iMaior := -1;
      imenor := -1; }
    copiarateio.Sort := 'P_OLD_NEW DESC';
    copiarateio.First;

    totquant := adoOrigem.fieldbyname('QUANT').asFloat;
    sobraquant := totquant;
    while not copiarateio.eof do
    begin
      ListaSemana.Add(TSemana.create);
      TSemana(ListaSemana[ListaSemana.Count - 1]).id :=
        adoOrigem.fieldbyname('ID').AsInteger;
      TSemana(ListaSemana[ListaSemana.Count - 1]).bloco :=
        copiarateio.fieldbyname('COD').AsString;
      TSemana(ListaSemana[ListaSemana.Count - 1]).gleba :=
        copiarateio.fieldbyname('CENTRO').AsString;

      TSemana(ListaSemana[ListaSemana.Count - 1]).perc :=
        copiarateio.fieldbyname('P_OLD_NEW').asFloat;

      if totquant <> 0 then
      begin
        TSemana(ListaSemana[ListaSemana.Count - 1]).Quant :=
          ptround(totquant * (TSemana(ListaSemana[ListaSemana.Count - 1]).perc
          / 100), 2);
        sobraquant := sobraquant -
          TSemana(ListaSemana[ListaSemana.Count - 1]).Quant;
      end;

      { if TSemana(ListaSemana[ListaSemana.Count - 1]).perc >= maior then
        begin
        maior := TSemana(ListaSemana[ListaSemana.Count - 1]).perc;
        iMaior := ListaSemana.Count - 1;
        end;
        if TSemana(ListaSemana[ListaSemana.Count - 1]).perc <= menor then
        begin
        menor := TSemana(ListaSemana[ListaSemana.Count - 1]).perc;
        imenor := ListaSemana.Count - 1;
        end;
      }
      copiarateio.next;
    end;
    copiarateio.First;

    if (sobraquant <> 0) then
    begin
      TSemana(ListaSemana[0]).Quant := TSemana(ListaSemana[0]).Quant +
        sobraquant;

    end;
    /// Os valores decodificáveis serao aqueles

    aSemana := RetornePonto(adoOrigem);

    // volta sem rateiar porque valores não implicam horas efetivas
    if ((aSemana.semana_total.Diarias + aSemana.semana_total.Horas50 +
      aSemana.semana_total.Horas100 + aSemana.semana_total.HorasFe +
      aSemana.semana_total.Quant) = 0) then
    begin
      ListaSemana.Destroy;
      // manda o original que deve ser gravado como está só alterado o bloco
      // porque não implica em horas efetivas
      // o onus fica para o bloco maior
      result.Append;
      for i := 0 to adoOrigem.FieldCount - 1 do
      begin
        if (adoOrigem.Fields[i].FieldKind = fkdata) then
        begin
          if (adoOrigem.Fields[i].DataType = ftBCD) then
            result.fieldbyname(adoOrigem.Fields[i].DisplayName).asFloat :=
              adoOrigem.Fields[i].asFloat
          else if (adoOrigem.Fields[i].DataType = ftString) then
            result.fieldbyname(adoOrigem.Fields[i].DisplayName).AsString :=
              adoOrigem.Fields[i].AsString
          else
            result.fieldbyname(adoOrigem.Fields[i].DisplayName).Value :=
              adoOrigem.Fields[i].Value;
        end;
      end;
      // o registro unico fica com o bloco o maior
      result.fieldbyname(bloco).AsString :=
        copiarateio.fieldbyname('COD').AsString;
      result.Post;
      exit;
    end;

    sobrasSemana := TSemana.create;
    // faça uma copia em sobras
    for i := 1 to 7 do
    begin
      // sobra para cada dia da semana
      sobrasSemana.semana[i].Diarias := aSemana.semana[i].Diarias;
      sobrasSemana.semana[i].Horas50 := aSemana.semana[i].Horas50;
      sobrasSemana.semana[i].HorasFe := aSemana.semana[i].HorasFe;
      sobrasSemana.semana[i].Horas_Efetivas := aSemana.semana[i].Horas_Efetivas;
      sobrasSemana.semana[i].Quant := aSemana.semana[i].Quant;
      sobrasSemana.semana[i].codigo := aSemana.semana[i].codigo;
    end;
    // copia do total da semana
    sobrasSemana.semana_total.Diarias := aSemana.semana_total.Diarias;
    sobrasSemana.semana_total.Horas50 := aSemana.semana_total.Horas50;
    sobrasSemana.semana_total.HorasFe := aSemana.semana_total.HorasFe;
    sobrasSemana.semana_total.Horas_Efetivas :=
      aSemana.semana_total.Horas_Efetivas;
    sobrasSemana.semana_total.Quant := aSemana.semana_total.Quant;
    sobrasSemana.semana_total.codigo := aSemana.semana_total.codigo;

    if (sobrasSemana.semana_total.Diarias > 0) then
    begin
      // Pegar primeiro as DIARIAS = FATOR na cltcodig
      // percentual do maior para o menor
      // copiarateio.Sort := 'P_OLD_NEW DESC';
      // copiarateio.First;

      // verifique como vai realizar os percentuais..
      for ind := 0 to ListaSemana.Count - 1 do
      begin
        for i := 1 to 7 do
        begin
          if (aSemana.semana[i].Diarias <> 0) then
          begin
            TSemana(ListaSemana[ind]).semana[i].Diarias :=
              ptround(aSemana.semana[i].Diarias * (TSemana(ListaSemana[ind])
              .perc / 100), 1);
            sobrasSemana.semana[i].Diarias := sobrasSemana.semana[i].Diarias -
              TSemana(ListaSemana[ind]).semana[i].Diarias;
          end;
        end;

      end;
      // veja a sobra de cada dia e ponha no menor se for positivo
      // ou ponha no maior se  for negativo
      for i := 1 to 7 do
      begin
        if (aSemana.semana[i].Diarias <> 0) and
          (sobrasSemana.semana[i].Diarias <> 0) then
        begin
          if (sobrasSemana.semana[i].Diarias > 0) then
          begin
            TSemana(ListaSemana[imenor]).semana[i].Diarias :=
              TSemana(ListaSemana[imenor]).semana[i].Diarias +
              sobrasSemana.semana[i].Diarias;
          end
          else
          begin
            TSemana(ListaSemana[iMaior]).semana[i].Diarias :=
              TSemana(ListaSemana[iMaior]).semana[i].Diarias +
              sobrasSemana.semana[i].Diarias;
          end;
        end;

      end;
      // para cada dia veja o que cada indice pode representar em codigo
      nregmaior := 0;

      for i := 1 to 7 do
      begin
        if (aSemana.semana[i].Diarias <> 0) then
        begin
          // conte numero de registros  para os diversos blocos
          for ind := 0 to ListaSemana.Count - 1 do
          begin
            nreg := 0;
            fatorint := Trunc(TSemana(ListaSemana[ind]).semana[i].Diarias);
            fatorfrac := Frac(TSemana(ListaSemana[ind]).semana[i].Diarias);
            // - fatorint;
            codigo := '';
            if (fatorint <> 0) then
            begin
              if (j = (oPonto_IndDomingo - 1)) and (fatorint = 4) then
                codigo := 'X '
              else
                codigo := PegCodigo('FATOR', fatorint);
              if codigo <> '' then
              begin
                TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Add(codigo);
                Inc(nreg, 1);

              end;
            end;
            codigo := '';
            if (fatorfrac <> 0) then
            begin
              codigo := PegCodigo('FATOR', fatorfrac);
              if codigo <> '' then
              begin
                TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Add(codigo);
                Inc(nreg, 1);

              end;

            end;
            if nreg > nregmaior then
              nregmaior := nreg;

            if nreg > nregmaior then
              nregmaior := nreg;
            if nreg > TSemana(ListaSemana[ind]).nregistros then
              TSemana(ListaSemana[ind]).nregistros := nreg;
          end;

        end;
      end;
    end;

    // maior é a quantidade de registros que vou precisar para o rateio dos blocos

    if (sobrasSemana.semana_total.HorasFe > 0) then
    begin

      /// TRATAMENTO A SER DADO a TRABALHO NO DOMINgO OU FERIADO

      // verifique como vai realizar os percentuais..
      for ind := 0 to ListaSemana.Count - 1 do
      begin
        for i := 1 to 7 do
        begin
          if (aSemana.semana[i].HorasFe <> 0) then
          begin
            TSemana(ListaSemana[ind]).semana[i].HorasFe :=
              Round(aSemana.semana[i].HorasFe * (TSemana(ListaSemana[ind])
              .perc / 100));
            sobrasSemana.semana[i].HorasFe := sobrasSemana.semana[i].HorasFe -
              TSemana(ListaSemana[ind]).semana[i].HorasFe;
          end;
        end;

      end;

      // veja a sobra de cada dia e ponha no menor se for positivo
      // ou ponha no maior se  for negativo
      for i := 1 to 7 do
      begin
        if (aSemana.semana[i].HorasFe <> 0) and
          (sobrasSemana.semana[i].HorasFe <> 0) then
        begin
          if (sobrasSemana.semana[i].HorasFe > 0) then
          begin
            TSemana(ListaSemana[imenor]).semana[i].HorasFe :=
              TSemana(ListaSemana[imenor]).semana[i].HorasFe +
              sobrasSemana.semana[i].HorasFe;
          end
          else
          begin
            TSemana(ListaSemana[iMaior]).semana[i].HorasFe :=
              TSemana(ListaSemana[iMaior]).semana[i].HorasFe +
              sobrasSemana.semana[i].HorasFe;
          end;
        end;

      end;

      // para cada dia veja o que cada indice pode representar em codigo

      for i := 1 to 7 do
      begin
        if (aSemana.semana[i].HorasFe <> 0) then
        begin
          // conte numero de registros  para os diversos blocos
          for ind := 0 to ListaSemana.Count - 1 do
          begin
            nreg := 0;
            fatorint := Trunc(TSemana(ListaSemana[ind]).semana[i].HorasFe);
            codigo := '';
            if (fatorint <> 0) then
            begin
              codigo := '';
              if (i = 4) then // domingo
                adoCltCodig.Filter := '(h_normal = ' + inttostr(fatorint) +
                  ') AND (indcod LIKE ''D%'')'
              else
                adoCltCodig.Filter := '(h_normal = ' + inttostr(fatorint) +
                  ') AND (indcod LIKE ''F%'')';
              adoCltCodig.Filtered := true;
              if adoCltCodig.RecordCount > 0 then
              begin
                codigo := adoCltCodig.fieldbyname('indcod').AsString;
                TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Add
                  (TSemana(ListaSemana[ind]).semana[i].codigo);
                Inc(nreg, 1);
              end;
            end;
            if nreg > nregmaior then
              nregmaior := nreg;
            if nreg > TSemana(ListaSemana[ind]).nregistros then
              TSemana(ListaSemana[ind]).nregistros := nreg;
          end;

        end;
      end;
    end;
    if (sobrasSemana.semana_total.Horas50 > 0) then
    begin
      CalculeDistribuaHorasExtra(ListaSemana, aSemana, sobrasSemana);
      // for ind := 0 to Listasemana.Count-1  do
      // begin
      if TSemana(ListaSemana[0]).nregistros = 0 then
        TSemana(ListaSemana[0]).nregistros := 1;
      // end;
      // if nregmaior = 0 then
      // nregmaior := 1;
      // if nreg > TSemana(ListaSemana[ind]).nregistros  then
      // TSemana(ListaSemana[ind]).nregistros := nreg;
    end;

    // o primeiro registro a ser criado é uma copia registro anterior
    // com o nome do bloco + antigo
    { result.Append;
      for i := 0 to adoOrigem.FieldCount - 1 do
      begin
      if (adoOrigem.Fields[i].FieldKind = fkdata) then
      begin
      if (adoOrigem.Fields[i].DataType = ftBCD) then
      result.fieldbyname(adoOrigem.Fields[i].DisplayName).asFloat :=
      adoOrigem.Fields[i].asFloat
      else if (adoOrigem.Fields[i].DataType = ftString) then
      result.fieldbyname(adoOrigem.Fields[i].DisplayName).AsString :=
      adoOrigem.Fields[i].AsString
      else
      result.fieldbyname(adoOrigem.Fields[i].DisplayName).Value :=
      adoOrigem.Fields[i].Value;
      end;
      end;
      // o registro unico fica com o bloco o maior
      result.fieldbyname(bloco).AsString :=
      copiarateio.fieldbyname('COD').AsString;
      result.fieldbyname('NREG').AsFloat := 999998;
      result.Post;
    }
    // nregmaior := 0;
    ind := 0;
    while ind < ListaSemana.Count do
    begin
      nreg := 0;
      while nreg < TSemana(ListaSemana[ind]).nregistros do
      begin
        // cria registro novo
        result.Append;
        for j := 0 to adoOrigem.FieldCount - 1 do
        begin
          if (adoOrigem.Fields[j].FieldKind = fkdata) then
          begin
            if (adoOrigem.Fields[j].DataType = ftBCD) then
              result.fieldbyname(adoOrigem.Fields[j].DisplayName).asFloat :=
                adoOrigem.Fields[i].asFloat
            else if (adoOrigem.Fields[i].DataType = ftString) then
              result.fieldbyname(adoOrigem.Fields[j].DisplayName).AsString :=
                adoOrigem.Fields[j].AsString
            else
              result.fieldbyname(adoOrigem.Fields[j].DisplayName).Value :=
                adoOrigem.Fields[j].Value;
          end;
        end;
        // o registro unico fica com o bloco o maior
        result.fieldbyname(bloco).AsString := TSemana(ListaSemana[ind]).bloco;
        if (trim(gleba) <> '') and (adoOrigem.fieldbyname('DATA').asDateTime >
          strtodate(DATA_FIM) - 3) then
          result.fieldbyname(gleba).AsString := TSemana(ListaSemana[ind]).gleba;

        if not((ind = 0) and (nreg = 0)) then
        // só não Limba para o  para o 1. registro
        begin
          for j := 1 to 7 do
          begin
            result.fieldbyname('DIA' + inttostr(j)).AsString := '';
          end;
          result.fieldbyname('OK').AsString := '';
          // result.fieldbyname('NREG').asFloat := 999999;
          result.fieldbyname('QUANT').asFloat := 0;
        end;
        if nreg = 0 then
        begin // para cada primeiro registro de um bloco novo
          result.fieldbyname('OK').AsString :=
            adoOrigem.fieldbyname('OK').AsString;
          result.fieldbyname('QUANT').asFloat :=
            TSemana(ListaSemana[ind]).Quant;
        end;

        for i := 1 to 7 do
        begin
          if (aSemana.semana[i].Diarias <> 0) then
          begin
            if (nreg < TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Count)
            then
              result.fieldbyname('DIA' + inttostr(i)).AsString :=
                completedireita(TSemana(ListaSemana[ind]).semana[i].ListaIndCod
                [nreg], 2);
          end;
          if (aSemana.semana[i].HorasFe <> 0) then
          begin
            if (nreg < TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Count)
            then
              result.fieldbyname('DIA' + inttostr(i)).AsString :=
                completedireita(TSemana(ListaSemana[ind]).semana[i].ListaIndCod
                [nreg], 2);
          end;
          if (aSemana.semana[i].Horas50 <> 0) then
          begin
            if (nreg < TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Count)
            then
              result.fieldbyname('DIA' + inttostr(i)).AsString :=
                completedireita(TSemana(ListaSemana[ind]).semana[i]
                .ListaIndCod[nreg], 2)
            else
              result.fieldbyname('DIA' + inttostr(i)).AsString := '';
          end;
        end;
        result.Post;
        Inc(nreg, 1);

      end;
      Inc(ind, 1);
    end;

  end;

var
  copiarateio: TAdoDataSet;
  tcodvelho, str: string;
  adodistribua, adoresultado: TAdoDataSet;
  adoOrigemAlterado: TAdoDataSet;
  i, altera: integer;
  oexclua: TStrings;
  bMark: TBytes;
begin
  oexclua := TStringList.create;
  oexclua.Add('MUDOU');

  adoOrigemAlterado := TAdoDataSet.create(self);
  for i := 0 to adoOrigem.FieldDefs.Count - 1 do
  begin
    adoOrigemAlterado.FieldDefs.Add(adoOrigem.FieldDefs[i].Name,
      adoOrigem.FieldDefs[i].DataType, adoOrigem.FieldDefs[i].Size)

  end;
  adoOrigemAlterado.CreateDataSet;

  copiarateio := TAdoDataSet.create(self);
  copiarateio.Clone(adoMudaQua);
  copiarateio.Recordset := nil;
  copiarateio.Recordset := CloneRecordSet(adoMudaQua.Recordset);
  adoMudaQua.Sort := 'codvelho';
  adoMudaQua.First;
  while not adoMudaQua.eof do
  begin
    if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '''') or
      (trim(adoMudaQua.fieldbyname('COD').AsString) = '''') or
      (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat = 0) then
    begin
      adoMudaQua.next;
      continue;
    end;
    // if trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '62' then
    // tcodvelho := '';

    if (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat = 100) then
    begin
      /// troca bloco sem necessidade de rateio
      { adoOrigem.Filter := '(CODVELHO = ''' + adoMudaQua.fieldbyname
        ('CODVELHO').AsString + ''') ' + ' AND mudou = 0 ';
        adoOrigem.Filtered := true;
        while not adoOrigem.eof do
        begin
        adoOrigem.Edit;
        adoOrigem.fieldbyname(bloco).AsString :=
        adoMudaQua.fieldbyname('COD').AsString;
        adoOrigem.fieldbyname('mudou').Value := 1;
        if (trim(gleba) <> '') and
        (trim(adoMudaQua.fieldbyname('CENTRO').AsString) <> '') and
        (adoOrigem.fieldbyname('DATA').asDateTime >
        strtodate('27/11/2013')) then
        adoOrigem.fieldbyname(gleba).AsString :=
        adoMudaQua.fieldbyname('CENTRO').AsString;
        adoOrigem.Post;
        // adoOrigem.Next;
        end; }
      adoMudaQua.next;
      continue;
    end;
    tcodvelho := adoMudaQua.fieldbyname('CODVELHO').AsString;

    copiarateio.Filter := 'CODVELHO = ''' + tcodvelho + '''';
    copiarateio.Filtered := true;

    adoOrigem.Filter := '(CODVELHO = ''' + tcodvelho + ''') ' +
      ' AND mudou = 0 ';
    adoOrigem.Filtered := true;

    while not adoOrigem.eof do
    begin
      bMark := adoOrigem.GetBookmark;
      copiarateio.First;
      adoresultado := RateioDistribuido(adoOrigem, copiarateio, bloco,
        gleba, false);

      adoresultado.First;
      // transfere para os alterados....
      adoOrigem.GotoBookmark(bMark);

      adoOrigemAlterado.Insert;
      for i := 0 to adoresultado.FieldCount - 1 do
      begin
        if (adoresultado.Fields[i].FieldKind = fkdata) then
        begin
          if (adoresultado.Fields[i].DataType = ftBCD) then
            adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
              .asFloat := adoresultado.Fields[i].asFloat
          else
            adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
              .Value := adoresultado.Fields[i].Value;
        end;
      end;
      adoOrigemAlterado.fieldbyname('mudou').Value := 1;
      adoOrigemAlterado.Post;

      adoresultado.Delete;

      // caso de um bloco para ser alterado onde não houve apontamento com horasefetivas
      // só gera um registro..
      if adoresultado.RecordCount = 0 then
      begin
        adoOrigem.next;
        continue;
      end;
      //

      adoresultado.First;

      while not adoresultado.eof do
      begin
        adoOrigemAlterado.Insert;
        for i := 0 to adoresultado.FieldCount - 1 do
        begin
          if (adoresultado.Fields[i].FieldKind = fkdata) then
          begin
            if (adoresultado.Fields[i].DataType = ftBCD) then
              adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
                .asFloat := adoresultado.Fields[i].asFloat
            else
              adoOrigemAlterado.fieldbyname(adoresultado.Fields[i].DisplayName)
                .Value := adoresultado.Fields[i].Value;
          end;
        end;
        adoOrigemAlterado.fieldbyname('ID').AsInteger := 0;
        adoOrigemAlterado.fieldbyname('mudou').Value := 2;
        adoOrigemAlterado.Post;
        adoresultado.next;
      end;
      adoOrigem.next;
    end;
    adoOrigem.First;
    // ao sair a condição do filtro é como deletar o registro...
    while not adoOrigem.eof do
    begin
      adoOrigem.Edit;
      adoOrigem.fieldbyname('mudou').Value := 3; // alterados
      adoOrigem.Post;
      // adoOrigem.Next;
    end;

    while not adoMudaQua.eof and (tcodvelho = adoMudaQua.fieldbyname('CODVELHO')
      .AsString) do
    begin
      adoMudaQua.next;
    end;

  end;

  altera := 0;
  Label1.Visible := true;
  Label1.Caption := nometabela + 'Alterando Um a Um ..';
  Label1.Show;

  ProgressBar1.Min := 0;
  ProgressBar1.Max := adoMudaQua.RecordCount;

  adoMudaQua.Sort := 'codvelho';
  adoMudaQua.First;
  while not adoMudaQua.eof do
  begin
    Inc(altera, 1);
    ProgressBar1.Position := altera;
    if (trim(adoMudaQua.fieldbyname('CODVELHO').AsString) = '''') or
      (trim(adoMudaQua.fieldbyname('COD').AsString) = '''') then
    begin
      adoMudaQua.next;
      continue;
    end;
    if (adoMudaQua.fieldbyname('P_OLD_NEW').asFloat <> 100) then
    begin
      adoMudaQua.next;
      continue;
    end;
    str := 'UPDATE ' + nometabela + ' SET ' + bloco + ' = ''' +
      adoMudaQua.fieldbyname('COD').AsString + ''' WHERE (CODVELHO = ''' +
      adoMudaQua.fieldbyname('CODVELHO').AsString + ''') AND (SETOR = ' +
      QuotedStr(SETOR_) + ') ';
    if condicaoperiodo <> '' then
      str := str + ' AND ' + condicaoperiodo;
    GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);
    if condicaoperiodogleba <> '' then
    begin
      str := 'UPDATE ' + nometabela + ' SET ' + bloco + ' = ''' +
        adoMudaQua.fieldbyname('COD').AsString + ''', ' + gleba + ' = ''' +
        adoMudaQua.fieldbyname('CENTRO').AsString + ''' ' +
        ' WHERE (CODVELHO = ''' + adoMudaQua.fieldbyname('CODVELHO').AsString +
        ''') AND (SETOR = ' + QuotedStr(SETOR_) + ') AND ' +
        condicaoperiodogleba;
      GenericoAdoEdite(str, dmadofinan.PATH_TRABALHO);

    end;

    adoMudaQua.next;
  end;

  // Insere
  Label1.Caption := nometabela + 'Incluindo..';
  altera := 0;
  adoOrigemAlterado.Filter := ' mudou = 2 ';
  adoOrigemAlterado.Filtered := true;
  ProgressBar1.Max := adoOrigemAlterado.RecordCount;
  adoOrigemAlterado.First;
  Label1.Caption := nometabela;
  while not adoOrigemAlterado.eof do
  begin
    adoOrigemAlterado.Edit;
    InsereRegistrocomId(adoOrigemAlterado, dmadofinan.PATH_TRABALHO, nometabela,
      maxid, oexclua);
    Inc(maxid, 1);
    adoOrigemAlterado.Post;
    adoOrigemAlterado.next;
    Inc(altera, 1);
    ProgressBar1.Position := altera;
  end;
  // Usa ID ANTERIOR do maior rateado...
  ProgressBar1.Position := 0;
  altera := 0;
  Label1.Caption := nometabela + 'Alterando "mexidos"..';
  adoOrigemAlterado.Filter := ' mudou = 1 ';
  adoOrigemAlterado.Filtered := true;
  ProgressBar1.Min := 0;
  ProgressBar1.Max := adoOrigemAlterado.RecordCount;
  adoOrigemAlterado.First;
  while not adoOrigemAlterado.eof do
  begin
    adoOrigemAlterado.Edit;
    GraveRegistro(adoOrigemAlterado, dmadofinan.PATH_TRABALHO,
      nometabela, oexclua);
    adoOrigemAlterado.Post;
    adoOrigemAlterado.next;
    Inc(altera, 1);
    ProgressBar1.Position := altera;
  end;

  /// altera tudo
  /// inicialmente os que não sofreram rateio..
  { ProgressBar1.Position := 0;
    altera := 0;

    adoOrigem.Filter := ' mudou = 1 ';
    adoOrigem.Filtered := true;
    altera := 0;
    ProgressBar1.Min := 0;
    ProgressBar1.Max := adoOrigem.RecordCount;
    Label1.Caption := nometabela + 'Alterando Um a Um ..';
    while not adoOrigem.eof do
    begin
    adoOrigem.Edit;
    GraveRegistro(adoOrigem, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
    adoOrigem.Post;
    adoOrigem.next;
    INC(altera, 1);
    ProgressBar1.Position := altera;
    end;
    ProgressBar1.Position := 0; }
  adoOrigemAlterado.Destroy;
  ProgressBar1.Max := 0;
  Label1.Visible := false;
  ShowMessage('Atualizada ' + nometabela);

end;

procedure TFrmMudaBlocos.sbMySqltoDBF_PLantasClick(Sender: TOBJECT);
var
  adomysqlplantas: TAdoDataSet;
  adoplantio: TAdoDataSet;
  variedade: string;
begin
  //
  adomysqlplantas := TAdoDataSet.create(self);
  adomysqlplantas := DevolveMySqlQuery('SELECT * FROM plantasquant',
    'clonesmysql', 'root', 'mlsa', adomysqlplantas);
  adoplantio := TAdoDataSet.create(self);
  adoplantio := DevolveQuery('SELECT * FROM plantio', dmadofinan.PATH_TRABALHO,
    '', adoplantio);
  while not adomysqlplantas.eof do
  begin
    adoplantio.Insert;
    adoplantio.fieldbyname('QUA').AsString := adomysqlplantas.fieldbyname
      ('QUADRA').AsString;
    adoplantio.fieldbyname('CULTURA').AsString := '  1';
    // adomysqlplantas.FieldByName('CULT').AsString;
    variedade := complete(inttostr(adomysqlplantas.fieldbyname('VARIEDADE')
      .AsInteger), 3);
    if adomysqlplantas.fieldbyname('VARIEDADE').AsString = '145' then
      variedade := '  2'
    else if adomysqlplantas.fieldbyname('VARIEDADE').AsString = '145' then
      variedade := '  1';
    adoplantio.fieldbyname('VARIEDADE').AsString := variedade;
    adoplantio.fieldbyname('DATA_PLANT').asDateTime :=
      adomysqlplantas.fieldbyname('DATA').asDateTime;
    adoplantio.fieldbyname('QUANT').asFloat := adomysqlplantas.fieldbyname
      ('QUANT').AsInteger;
    adoplantio.fieldbyname('TIPOMOV').AsString := 'E';
    adoplantio.fieldbyname('SETOR').AsString :=
      QuadraSetor_Pela_Data(adoplantio.fieldbyname('QUA').AsString,
      strtodate(DATA_PESQUISA_QUADRA_SETOR));
    GraveRegistro(adoplantio, dmadofinan.PATH_TRABALHO, 'PLANTIO');
    adoplantio.Post;
    adomysqlplantas.next;

  end;

end;

procedure TFrmMudaBlocos.sbRAteieCLTPONTOClick(Sender: TOBJECT);

var
  camposvlr: TStrings;
  adoOrigem: TAdoDataSet;
  omaxid: integer;
  arrayjson: TJSonArray;
  str: string;

begin
  ListaCodigo := TStringList.create;
  ofolhaAtual := TAtualizaFolha_Cliente.create(self);
  ofolhaAtual.diretoriobase := dmadofinan.PATH_BASICO;
  ofolhaAtual.Gera_Arquivo;
  ListaCodigo := ofolhaAtual.Enche_TabCodigo();
  str := 'SELECT * FROM CLTCODIG';
  adoCltCodig := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoCltCodig);

  camposvlr := TStringList.create;
  adoBlocos := DevolveQuery
    ('SELECT * FROM QUA_MUDA WHERE alltrim(CODVELHO) <> '''' order by codvelho ',
    dmadofinan.PATH_TRABALHO, '', adoBlocos);

  adoOrigem := TAdoDataSet.create(self);

  Altera_tabelas_MudaCodigo('CLTPONTO', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS');

  adoOrigem := DevolveQuery
    ('SELECT CLTPONTO.*, 0 as mudou FROM CLTPONTO WHERE (SETOR = ' +
    QuotedStr(SETOR_) + ') AND  ' + ' (subs(DTOS(DATA),1,6) >= ' +
    QuotedStr(DATA_INICIO_MUDA_PONTO) + ') ', dmadofinan.PATH_TRABALHO, '',
    adoOrigem);
  omaxid := 1;
  str := 'Select MAX(ID)  from CLTPONTO';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_TRABALHO);
  if (arrayjson.Size > 0) then
  begin
    omaxid := strtoint(arrayjson.Get(0).Value) + 1;
  end;

  RateieCLTPONTO(adoOrigem, adoBlocos, 'BL', 'FAZMOV',
    ' (subs(DTOS(DATA),1,6) >= ' + QuotedStr(DATA_INICIO_MUDA_PONTO) +
    ') AND  (subs(DTOS(DATA),1,8) < ' + QuotedStr(DATA_ULTIMO_PONTO) + ')',
    ' (subs(DTOS(DATA),1,8) >= ' + QuotedStr(DATA_ULTIMO_PONTO) + ')', omaxid,
    'CLTPONTO');

  Altera_tabelas_DeletaMudaCodigo('CLTPONTO', dmadofinan.PATH_TRABALHO,
    dmadofinan.UD_MAPCLIENTE + '\DADOS');

end;

function TFrmMudaBlocos.CalculeDistribuaHorasExtra(ListaSemana: Tlist;
  aSemana, sobrasSemana: TSemana): integer;
var
  i, j, ind: integer;
  codigo: string;
  numdiasHExtra, numblocos: integer;
  totalHExtra, totalHExtraCalc, SobraHExtraCalc: double;
  diashextra: array [1 .. 7] of integer;
  codigoint: integer;
begin

  /// TRATAMENTO A SER DADO às HORAS EXTRAS
  /// // maximo de horas num dia é 2
  ///
  result := 0;
  numdiasHExtra := 0;
  totalHExtra := 0;
  for i := 1 to 7 do
  begin
    diashextra[i] := 0;
    if (aSemana.semana[i].Horas50 <> 0) then
    begin
      Inc(numdiasHExtra, 1);
      totalHExtra := totalHExtra + aSemana.semana[i].Horas50;
    end;
  end;

  for ind := 0 to ListaSemana.Count - 1 do
  begin
    TSemana(ListaSemana[ind]).horasExtrasSemanaPerc :=
      ptround((TSemana(ListaSemana[ind]).perc / 100) * totalHExtra, 1);

  end;

  // redistribui as horas extras semanais atribuindo o limite
  // maximo de 2horas por cada dia trabalhado
  for ind := 0 to ListaSemana.Count - 1 do
  begin
    if (Trunc(TSemana(ListaSemana[ind]).horasExtrasSemanaPerc) = 0) then
    begin // aredonda pra cima se numero percentual muito pequno
      if (Frac(TSemana(ListaSemana[ind]).horasExtrasSemanaPerc) >= 0.5) and
        (totalHExtra > 2) then
        TSemana(ListaSemana[ind]).horasExtrasSemana := 1;
    end
    else
    begin
      if (Frac(TSemana(ListaSemana[ind]).horasExtrasSemanaPerc) <= 0.5) then
      begin
        TSemana(ListaSemana[ind]).horasExtrasSemana :=
          Trunc(TSemana(ListaSemana[ind]).horasExtrasSemanaPerc);
        if TSemana(ListaSemana[ind]).perc > 50 then
          TSemana(ListaSemana[ind]).horasExtrasSemana :=
            TSemana(ListaSemana[ind]).horasExtrasSemana - 1;
        if (numdiasHExtra * 2) < TSemana(ListaSemana[ind]).horasExtrasSemana
        then
        begin
          TSemana(ListaSemana[ind]).horasExtrasSemana := (numdiasHExtra * 2);
        end;
      end
      else
      begin //
        TSemana(ListaSemana[ind]).horasExtrasSemana :=
          Trunc(TSemana(ListaSemana[ind]).horasExtrasSemanaPerc);
        if (numdiasHExtra * 2) < TSemana(ListaSemana[ind]).horasExtrasSemana
        then
        begin
          TSemana(ListaSemana[ind]).horasExtrasSemana := (numdiasHExtra * 2);
        end;
      end;
    end;
  end;
  // Verifica a distribuição de horas extras entre os blocos atribuindo limite (2h dia)
  totalHExtraCalc := 0;
  // total calculada...
  for ind := 0 to ListaSemana.Count - 1 do
  begin
    totalHExtraCalc := totalHExtraCalc + TSemana(ListaSemana[ind])
      .horasExtrasSemana;
  end;
  SobraHExtraCalc := totalHExtra - totalHExtraCalc;

  if SobraHExtraCalc <> 0 then
  begin
    if SobraHExtraCalc > 0 then
    // distribui o que sobrou de horas extra respeitando o limite
    begin
      while (SobraHExtraCalc > 0) do
      begin
        ind := 0; // ListaSemana.Count-1;
        while (ind < ListaSemana.Count) and (SobraHExtraCalc > 0) do
        begin
          { if (TSemana(ListaSemana[ind]).horasExtrasSemanaPerc  < 0.5) and (ind > 0) then
            begin
            ind := ind - 1;
            continue;
            end; }
          if (TSemana(ListaSemana[ind]).horasExtrasSemana < (numdiasHExtra * 2))
          then
          begin
            TSemana(ListaSemana[ind]).horasExtrasSemana :=
              TSemana(ListaSemana[ind]).horasExtrasSemana + 1;
            SobraHExtraCalc := SobraHExtraCalc - 1;
          end;
          ind := ind + 1;
        end;
      end;
    end
    else if SobraHExtraCalc < 0 then
    begin
      // sobra pra tirar (pegue o maior
      while (SobraHExtraCalc < 0) do
      begin
        ind := 0;
        while (ind < ListaSemana.Count) and (SobraHExtraCalc < 0) do
        begin
          if (TSemana(ListaSemana[ind]).horasExtrasSemana > 0) then
          begin
            TSemana(ListaSemana[ind]).horasExtrasSemana :=
              TSemana(ListaSemana[ind]).horasExtrasSemana - 1;
            SobraHExtraCalc := SobraHExtraCalc + 1;
          end;
          Inc(ind, 1);
        end;
      end;
    end
  end;

  /// coloque os codigos de horas extras
  /// a ordem está do maior para o menor
  for ind := 0 to ListaSemana.Count - 1 do
  begin
    for i := 1 to 7 do
    begin
      if (aSemana.semana[i].Horas50 <> 0) then
      begin // regula para não ser mais de 2 por dia p
        if diashextra[i] = 2 then
          continue;
        if TSemana(ListaSemana[ind]).horasExtrasSemana = 0 then
          continue;

        if TSemana(ListaSemana[ind]).horasExtrasSemana > 1 then
        begin
          if diashextra[i] = 0 then
          begin
            TSemana(ListaSemana[ind]).semana[i].Horas50 :=
              TSemana(ListaSemana[ind]).semana[i].Horas50 + 2;
            diashextra[i] := diashextra[i] + 2;
            TSemana(ListaSemana[ind]).horasExtrasSemana :=
              TSemana(ListaSemana[ind]).horasExtrasSemana - 2;
            continue;
          end;
          if diashextra[i] = 1 then
          begin
            TSemana(ListaSemana[ind]).semana[i].Horas50 :=
              TSemana(ListaSemana[ind]).semana[i].Horas50 + 1;
            diashextra[i] := diashextra[i] + 1;
            TSemana(ListaSemana[ind]).horasExtrasSemana :=
              TSemana(ListaSemana[ind]).horasExtrasSemana - 1;
            continue;
          end;
        end;
        if TSemana(ListaSemana[ind]).horasExtrasSemana = 1 then
        begin
          TSemana(ListaSemana[ind]).semana[i].Horas50 :=
            TSemana(ListaSemana[ind]).semana[i].Horas50 + 1;
          diashextra[i] := diashextra[i] + 1;
          TSemana(ListaSemana[ind]).horasExtrasSemana :=
            TSemana(ListaSemana[ind]).horasExtrasSemana - 1;
          continue;
        end;
      end;
    end;
  end;

  for ind := 0 to ListaSemana.Count - 1 do
  begin
    for i := 1 to 7 do
    begin
      result := 0;
      if (aSemana.semana[i].Horas50 <> 0) then
      begin
        if TSemana(ListaSemana[ind]).semana[i].Horas50 > 0 then
        begin
          codigoint := Trunc(TSemana(ListaSemana[ind]).semana[i].Horas50);
          if codigoint = 0 then
            continue;
          adoCltCodig.Filter := '(x_horas = ' + inttostr(codigoint) + ')';
          adoCltCodig.Filtered := true;

          if adoCltCodig.RecordCount > 0 then
          begin
            codigo := adoCltCodig.fieldbyname('indcod').AsString;
            TSemana(ListaSemana[ind]).semana[i].ListaIndCod.Add(codigo);
            result := result + 1;
          end;
        end;
      end;
      if result > TSemana(ListaSemana[ind]).nregistros then
        TSemana(ListaSemana[ind]).nregistros := result;
    end;
  end;
end;

{ TSemana }

constructor TSemana.create;
var
  i: integer;
begin
  for i := 1 to 7 do
    semana[i] := TDiaRateio.create;
  semana_total := TDiaRateio.create;
  nregistros := 0;
  id := 0;
  perc := 0;
  horasExtrasSemanaPerc := 0;
  horasExtrasSemana := 0;
  Quant := 0;

end;

{ TDiaRateio }

constructor TDiaRateio.create;
begin
  Diarias := 0;
  Horas50 := 0;
  Horas100 := 0;
  HorasFe := 0;
  Horas_Efetivas := 0;
  Quant := 0;
  codigo := '';
  codigofrac := '';
  ListaIndCod := TStringList.create;
end;

end.
