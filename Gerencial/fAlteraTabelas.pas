unit fAlteraTabelas;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls, Vcl.ComCtrls,
  Vcl.StdCtrls, Vcl.DBCtrls, Vcl.Grids, Vcl.DBGrids, funcoes_prev, ADODB,
  funcoes_server, ntableado, Vcl.Buttons, Data.DB, funcoes_conversao,
  System.Actions, Vcl.ActnList,ExcelXp,funcoes_excel;

type
  TfrmAlteraTabela = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    Panel3: TPanel;
    DBGrid1: TDBGrid;
    CBSetores: TComboBox;
    CBCentros: TComboBox;
    CBQuadras: TComboBox;
    CBModelo: TComboBox;
    CBServico: TComboBox;
    CBSetores2: TComboBox;
    CBQuadras2: TComboBox;
    CBCentros2: TComboBox;
    CBModelo2: TComboBox;
    CBServico2: TComboBox;
    SpeedButton1: TSpeedButton;
    dsTabela: TDataSource;
    Panel4: TPanel;
    cbTabelas: TComboBox;
    Label1: TLabel;
    dtData2: TDateTimePicker;
    dtData1: TDateTimePicker;
    Label2: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    lb1: TLabel;
    Label3: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    Label12: TLabel;
    spAltera: TSpeedButton;
    ActionList1: TActionList;
    Action1: TAction;
    sbExcel: TSpeedButton;
    SaveDialog1: TSaveDialog;
    procedure FormCreate(Sender: TObject);
    procedure CBCentrosEnter(Sender: TObject);
    procedure CBSetoresChange(Sender: TObject);
    procedure CBCentrosChange(Sender: TObject);
    procedure CBQuadrasEnter(Sender: TObject);
    procedure CBServicoEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure CBModeloChange(Sender: TObject);
    procedure cbTabelasChange(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure CBQuadrasChange(Sender: TObject);
    procedure CBServicoChange(Sender: TObject);
    procedure Action1Update(Sender: TObject);
    procedure spAlteraClick(Sender: TObject);
    procedure CBSetores2Change(Sender: TObject);
    procedure CBCentros2Enter(Sender: TObject);
    procedure CBCentros2Change(Sender: TObject);
    procedure CBQuadras2Enter(Sender: TObject);
    procedure CBModelo2Change(Sender: TObject);
    procedure CBServico2Enter(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
  private
    { Private declarations }
    adomodeloServ: TadoDataSet;
    adoTabela: TadoDataSet;
    oFiltro: TAdoFiltroEspecial;

    pesquisaAtiva: Boolean;
    ExcelApplication1: TExcelApplication;

    procedure MonteGrids;
    procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblModeloCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblTrabNomeGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblEstoqueDescUnidText(Sender: TField; var Text: String;
      DisplayText: Boolean);

  public
    { Public declarations }
  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
    tnum: string;
  end;

var
  frmAlteraTabela: TfrmAlteraTabela;

implementation

uses U_dmadofinan;

{$R *.dfm}

procedure TfrmAlteraTabela.Action1Update(Sender: TObject);
begin
  //

  (Sender as TAction).Enabled := pesquisaAtiva;
  if (pesquisaAtiva = false) then
  begin
    Panel2.Enabled := false;
    CBSetores2.ItemIndex := -1;
    CBCentros2.ItemIndex := -1;
    CBQuadras2.ItemIndex := -1;
    CBModelo2.ItemIndex := -1;
    CBServico2.ItemIndex := -1;
    CBSetores2.Enabled := false;
    CBCentros2.Enabled := false;
    CBQuadras2.Enabled := false;
    CBModelo2.Enabled := false;
    CBServico2.Enabled := false;
  end
  else if (Panel2.Enabled = false) then // só na primeira vez que
  begin
    if (CBSetores.ItemIndex = -1) and (CBSetores.Text = '') then
    begin
      CBSetores2.Enabled := false;
    end
    else
    begin
      if (CBSetores.ItemIndex > -1) then
      begin
        CBSetores2.ItemIndex := CBSetores.ItemIndex;
        CBSetores2.Text := CBSetores.Text;
        CBSetores2.Enabled := true;
      end
      else if (CBSetores.Text <> '') then
      begin
        CBSetores2.Text := CBSetores.Text;
        CBSetores2.Enabled := true;
      end;
    end;

    if (CBCentros.ItemIndex = -1) and (CBCentros.Text = '') then
    begin
      CBCentros2.Enabled := false;
    end
    else
    begin
      if (CBCentros.ItemIndex > -1) then
      begin
        CBCentros2.ItemIndex := CBCentros.ItemIndex;
        CBCentros2.Text := CBCentros.Text;
        CBCentros2.Enabled := true;
      end
      else if (CBCentros.Text <> '') then
      begin
        CBCentros2.Text := CBCentros.Text;
        CBCentros2.Enabled := true;
      end;

    end;
    if (CBQuadras.ItemIndex = -1) and (CBQuadras.Text = '') then
    begin
      CBQuadras2.Enabled := false;
    end
    else
    begin
      if (CBQuadras.ItemIndex > -1) then
      begin
        CBQuadras2.ItemIndex := CBQuadras.ItemIndex;
        CBQuadras2.Text := CBQuadras.Text;
        CBQuadras2.Enabled := true;
      end
      else if (CBQuadras.Text <> '') then
      begin
        CBQuadras2.Text := CBQuadras.Text;
        CBQuadras2.Enabled := true;
      end;
    end;
    if (CBModelo.ItemIndex = -1) and (CBModelo.Text = '') then
    begin
      CBModelo2.Enabled := false;
    end
    else
    begin
      if (CBModelo.ItemIndex > -1) then
      begin
        CBModelo2.ItemIndex := CBModelo.ItemIndex;
        CBModelo2.Text := CBModelo.Text;
        CBModelo2.Enabled := true;
      end
      else if (CBModelo.Text <> '') then
      begin
        CBModelo2.Text := CBModelo.Text;
        CBModelo2.Enabled := true;
      end;
    end;
    if (CBServico.ItemIndex = -1) and (CBServico.Text = '') then
    begin
      CBServico2.Enabled := false;
    end
    else
    begin
      if (CBServico.ItemIndex > -1) then
      begin
        CBServico2.ItemIndex := CBServico.ItemIndex;
        CBServico2.Text := CBServico.Text;
        CBServico2.Enabled := true;
      end
      else if (CBServico.Text <> '') then
      begin
        CBServico2.Text := CBServico.Text;
        CBServico2.Enabled := true;
      end;
    end;
    Panel2.Enabled := true;
  end;
end;

procedure TfrmAlteraTabela.CBCentros2Change(Sender: TObject);
begin
  CBQuadras2.Text := '';
  CBQuadras2.Items.Clear;

end;

procedure TfrmAlteraTabela.CBCentros2Enter(Sender: TObject);
var
  tsetor: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tsetor := CBSetores2.Text;
    if (CBSetores2.ItemIndex > -1) then
      tsetor := TObjDoc(CBSetores2.Items.Objects[CBSetores2.ItemIndex]).tDoc;
    Preencha_CbCentro(TCustomComboBox(Sender), tsetor);
  end;

end;

procedure TfrmAlteraTabela.CBCentrosChange(Sender: TObject);
begin
  CBQuadras.Text := '';
  CBQuadras.Items.Clear;
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.CBCentrosEnter(Sender: TObject);
var
  tsetor: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tsetor := CBSetores.Text;
    if (CBSetores.ItemIndex > -1) then
      tsetor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc;
    Preencha_CbCentro(TCustomComboBox(Sender), tsetor);
  end;

end;

procedure TfrmAlteraTabela.CBModelo2Change(Sender: TObject);
begin
  CBServico2.Items.Clear;

  CBServico2.Text := '';

end;

procedure TfrmAlteraTabela.CBModeloChange(Sender: TObject);
begin
  CBServico.Text := '';
  CBServico.Items.Clear;
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.CBQuadras2Enter(Sender: TObject);

var
  tcentro: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tcentro := CBCentros2.Text;
    if (CBCentros2.ItemIndex > -1) then
      tcentro := TObjDoc(CBCentros2.Items.Objects[CBCentros2.ItemIndex]).tDoc;
    Preencha_CbQuadra(TCustomComboBox(Sender), tcentro);
  end;

end;

procedure TfrmAlteraTabela.CBQuadrasChange(Sender: TObject);
begin
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.CBQuadrasEnter(Sender: TObject);
var
  tcentro: string;
begin

  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tcentro := CBCentros.Text;
    if (CBCentros.ItemIndex > -1) then
      tcentro := TObjDoc(CBCentros.Items.Objects[CBCentros.ItemIndex]).tDoc;
    Preencha_CbQuadra(TCustomComboBox(Sender), tcentro);
  end;

end;

procedure TfrmAlteraTabela.CBServico2Enter(Sender: TObject);
var
  tnum: string;
  guarde: TObjDoc;
begin
  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tnum := CBModelo2.Text;
    if (CBModelo2.ItemIndex > -1) then
      tnum := TObjDoc(CBModelo2.Items.Objects[CBModelo2.ItemIndex]).tDoc;
    Items.Clear;
    adomodeloServ.Filtered := false;
    adomodeloServ.Filter := '(NUM = ''' + tnum + ''') ';
    adomodeloServ.Filtered := true;
    while not adomodeloServ.Eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := adomodeloServ.fieldbyName('COD').AsString;
      Items.AddObject(adomodeloServ.fieldbyName('COD').AsString + ' ' +
        trim(adomodeloServ.fieldbyName('DesCricao').AsString), guarde);
      // + ' [' +
      // adomodeloServ.fieldbyName('COD').AsString + ']', guarde);
      adomodeloServ.next;

    end;
    adomodeloServ.Filtered := false;

  end;

end;

procedure TfrmAlteraTabela.CBServicoChange(Sender: TObject);
begin
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.CBServicoEnter(Sender: TObject);
var
  tnum: string;
  guarde: TObjDoc;
begin
  with (Sender as TComboBox) do
  begin
    if Items.Count > 0 then
      exit;

    tnum := CBModelo.Text;
    if (CBModelo.ItemIndex > -1) then
      tnum := TObjDoc(CBModelo.Items.Objects[CBModelo.ItemIndex]).tDoc;
    Items.Clear;
    adomodeloServ.Filtered := false;
    adomodeloServ.Filter := '(NUM = ''' + tnum + ''') ';
    adomodeloServ.Filtered := true;
    while not adomodeloServ.Eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := adomodeloServ.fieldbyName('COD').AsString;
      Items.AddObject(adomodeloServ.fieldbyName('COD').AsString + ' ' +
        trim(adomodeloServ.fieldbyName('DesCricao').AsString), guarde);
      // + ' [' +
      // adomodeloServ.fieldbyName('COD').AsString + ']', guarde);
      adomodeloServ.next;

    end;
    adomodeloServ.Filtered := false;
  end;

end;

procedure TfrmAlteraTabela.CBSetores2Change(Sender: TObject);
begin
  CBCentros2.Text := '';
  CBCentros2.Items.Clear;

end;

procedure TfrmAlteraTabela.CBSetoresChange(Sender: TObject);
begin
  CBCentros.Text := '';
  CBCentros.Items.Clear;
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.cbTabelasChange(Sender: TObject);
begin
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.dtData1Change(Sender: TObject);
begin
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.dtData2Change(Sender: TObject);
begin
  pesquisaAtiva := false;
end;

procedure TfrmAlteraTabela.FormCreate(Sender: TObject);
var
  str: string;
  // aa,mm,dd:word;
begin
  //
   ExcelApplication1 := TExcelApplication.Create(self);
  pesquisaAtiva := false;
  // decodedate(dtData1.Date,aa,mm,dd);

  dtData1.date := PrimeiroDiaMes(date);
  dtData2.date := UltimoDiaMes(date);
  Dmadofinan.AtualQuery('SERVICOMODELO');
  Preencha_CbSetores(TCustomComboBox(CBSetores));
  Preencha_CbSetores(TCustomComboBox(CBSetores2));
  Preencha_CbModelo(TCustomComboBox(CBModelo));
  Preencha_CbModelo(TCustomComboBox(CBModelo2));

  adomodeloServ := TadoDataSet.Create(self);

  str := 'SELECT modelo.NUM,modelo.COD,SERVIC.DESCRI as descricao ' +
    ' FROM MODELO,SERVIC ' +
    '  WHERE (MODELO.cod  <>'''') and( modelo.cod = servic.cod) ' +
    'ORDER BY num,Descricao  '; // (servic.apagado = ''S'')

  adomodeloServ := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '',
    adomodeloServ);
  adoTabela := TadoDataSet.Create(self);
  // AdoTabela := DevolveQuery('SELECT * FROM CLTPONTO where id = null',dmadofinan.PATH_TRABALHO,'',adotabela);
  // AdoTabela
  oFiltro := TAdoFiltroEspecial.Create(self);
  with oFiltro do
  begin
    oTable := adoTabela;
    oTable.Name := 'MCLTPONTO';
    // dsMestre.DataSet.Active := False;
    dsTabela.DataSet := oTable;
    // oTable.BeforePost := tblMovFinBeforePost;
    // oTable.BeforeDelete := tblMovFinBeforeDelete;
    // oTable.BeforeCancel := tblMovFinBeforeCancel;
    // oTable.AfterCancel := tblMovFinAfterCancel;
    // oTable.OnNewRecord := tblMestreMovFinOnNewRecord;
  end;

end;

procedure TfrmAlteraTabela.FormDestroy(Sender: TObject);
begin
 if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;

end;

procedure TfrmAlteraTabela.SpeedButton1Click(Sender: TObject);
var
  campo: TField;
  str: string;
  tsetor, tcentro, tquadra, tnum, tcodser: string;
  velhoCursor: TCursor;
begin

  try
    if (Screen.Cursor = crHourGlass) then
      Screen.Cursor := crDefault;

    velhoCursor := Screen.Cursor;

    Screen.Cursor := crHourGlass;

    pesquisaAtiva := false;
    adoTabela := TadoDataSet.Create(self);
    tsetor := '';
    if CBSetores.ItemIndex <> -1 then
      tsetor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc
    else if (trim(CBSetores.Text) <> '') then
    begin
      if CBSetores.Text = '-1' then
        tsetor := '  '
      else
        tsetor := copy(CBSetores.Text, 1, 2);

    end;
    tcentro := '';
    if CBCentros.ItemIndex <> -1 then
      tcentro := TObjDoc(CBCentros.Items.Objects[CBCentros.ItemIndex]).tDoc
    else if (trim(CBCentros.Text) <> '') then
    begin
      if CBCentros.Text = '-1' then
        tcentro := '    '
      else
        tcentro := copy(CBCentros.Text, 1, 4);

    end;
    tquadra := '';
    if CBQuadras.ItemIndex <> -1 then
      tquadra := TObjDoc(CBQuadras.Items.Objects[CBQuadras.ItemIndex]).tDoc
    else if (trim(CBQuadras.Text) <> '') then
    begin
      if CBQuadras.Text = '-1' then
        tquadra := '   '
      else
        tquadra := copy(CBQuadras.Text, 1, 3);

    end;
    tnum := '';
    if CBModelo.ItemIndex <> -1 then
      tnum := TObjDoc(CBModelo.Items.Objects[CBModelo.ItemIndex]).tDoc
    else if (trim(CBModelo.Text) <> '') then
    begin
      if CBModelo.Text = '-1' then
        tnum := '  '
      else
        tnum := copy(CBModelo.Text, 1, 2);
    end;
    tcodser := '';
    if CBServico.ItemIndex <> -1 then
      tcodser := TObjDoc(CBServico.Items.Objects[CBServico.ItemIndex]).tDoc
    else if (trim(CBServico.Text) <> '') then
    begin
      if CBServico.Text = '-1' then
        tcodser := '   '
      else
        tcodser := copy(CBServico.Text, 1, 3);
    end;

    {
      CLTPONTO - Lançamentos Pontos
      INSUMOS   - Lançados pelo ALMOXARIFADO
      INSUMOS   - Lançados Diretamente
      SERVIÇOS TERCEIROS (DIVERSOS)
      MAQ e EQUIPAMENTO
      RECEITAS (entradas de recursos)
    }

    if (cbTabelas.ItemIndex = 0) then
    begin
      // CLTPONTO
      str := 'SELECT * FROM CLTPONTO ' + ' WHERE ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (FAZMOV = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (BL = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';

    end
    else if (cbTabelas.ItemIndex = 1) then
    begin // INSUMOS SAIDAS DO ALMOXARIFADO
      str := 'SELECT MOVEST.ID,MOVEST.DATA,MOVEST.SETOR,' +
        ' MOVEST.GLEBA ,MOVEST.QUADRA,MOVEST.NUM_MOD,' +
        'MOVEST.CODSER,MOVEST.VLR_FR AS VALOR ,MOVEST.QUANT_FR AS QUANT,MOVEST.COD,MOVEST.DEPOSITO FROM MOVEST '
        + ' WHERE ' + ' DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
        dtData1.date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
        dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';
      str := str +
        ' and ( TIPO = ''S'')  and ( TIPO2 = '''')  and (quant_fr <> 0) ';

    end
    else if (cbTabelas.ItemIndex = 2) then
    begin // INSUMOS  LANÇADOS DIRETAMENTE
      str := 'SELECT CTACENTR.*  ' + '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD('''
        + FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';
      str := str + ' and ( DBCR = ''D'') ' +
        ' and (( GRUPO = 3) or (ICODSER = 0 ) ) ';

    end
    else if (cbTabelas.ItemIndex = 3) then
    begin // SERVIÇOS DE TERCEIROS (DIVERSOS)
      str := 'SELECT CTACENTR.* ' + '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD('''
        + FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';
      str := str + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 4)  ';

    end
    else if (cbTabelas.ItemIndex = 4) then
    begin // MAQUINAS E EQUIPAMENTOS
      str := 'SELECT CTACENTR.* ' + '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD('''
        + FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';
      str := str + ' and ( DBCR = ''D'') ' + ' and ( GRUPO = 5)  ';

    end
    else if (cbTabelas.ItemIndex = 5) then
    begin // RECEITAS
      str := 'SELECT CTACENTR.*  ' + '  FROM CTACENTR, TIPOMOV ' +
        ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD('''
        + FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CODSER = ''' + tcodser + ''' ) ';
      str := str + ' and ( DBCR = ''C'') ' + ' and ( GRUPO = 11)  ';

    end
    else
      exit;

    adoTabela := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adoTabela);

    campo := adoTabela.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.ongettext := tblModeloCodSerGetText;
      // campo.DisplayWidth := 20;
    end;

    campo := adoTabela.FindField('CODSER');
    if campo <> nil then
    begin
      campo.ongettext := tblServicoCodSerGetText;
      // campo.Size := 30;
    end;

    if (cbTabelas.ItemIndex = 0) then
    begin

      campo := adoTabela.FindField('trab');
      if campo <> nil then
      begin
        campo.ongettext := tblTrabNomeGetText;
        // campo.Size := 30;
      end;

    end;

    if (cbTabelas.ItemIndex = 1) then
    begin

      campo := adoTabela.FindField('COD');
      if campo <> nil then
      begin
        campo.ongettext := tblEstoqueDescUnidText;
        // campo.Size := 30;
      end;

    end;

    oFiltro := TAdoFiltroEspecial.Create(self);
    with oFiltro do
    begin
      oTable := adoTabela;
      // oTable.Name := 'MCLTPONTO';
      // dsMestre.DataSet.Active := False;
      dsTabela.DataSet := oTable;
      // oTable.BeforePost := tblMovFinBeforePost;
      // oTable.BeforeDelete := tblMovFinBeforeDelete;
      // oTable.BeforeCancel := tblMovFinBeforeCancel;
      // oTable.AfterCancel := tblMovFinAfterCancel;
      // oTable.OnNewRecord := tblMestreMovFinOnNewRecord;
    end;
    MonteGrids;
    oFiltro.DbGrid := DBGrid1;
    oFiltro.DbGrid.DataSource := dsTabela;

    oFiltro.ConfigureDBGrid;
    // oFiltro.DbGrid.DataSource := dsTabela;
    // dsTabela.DataSet := adoTabela;
    // DBGrid1.DataSource := dsTabela;
    // and (tcentro <> '') and (tquadra <> '')
    // if ((tsetor <> '') and (tnum <> '') and (tcodser <> '')) then
    // begin
    if adoTabela.RecordCount > 0 then
      pesquisaAtiva := true;
    // end;

  finally
    Screen.Cursor := velhoCursor;
  end;
end;

procedure TfrmAlteraTabela.tblModeloCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := (Sender as TStringField).value + ' ' +
    ModeloDesc((Sender as TStringField).value);
end;

procedure TfrmAlteraTabela.tblServicoCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := (Sender as TStringField).value + ' ' +
    ServicoDesc((Sender as TStringField).value);
end;

procedure TfrmAlteraTabela.tblTrabNomeGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  Text := (Sender as TStringField).value + ' ' +
    CLTCadNome((Sender as TStringField).value);
end;

procedure TfrmAlteraTabela.tblEstoqueDescUnidText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := (Sender as TStringField).value + ' ' +
    EstoqueDesc_Unid((Sender as TStringField).value);
end;

// EstoqueDesc_Unid(fieldbyName('COD').AsString)

procedure TfrmAlteraTabela.MonteGrids;
begin
  with oFiltro do
  begin
    Campos.Clear;

    if (cbTabelas.ItemIndex = 0) then
    begin
      // CLTPONTO
      Campos.AddValores('DATA', 'Data', 10, false, 0);
      Campos.AddValores('Setor', 'Setor', 6, false, 0);
      Campos.AddValores('FAZMOV', 'Centro', 6, false, 0);
      Campos.AddValores('BL', 'Quadra', 6, false, 0);
      Campos.AddValores('NUM_MOD', 'Modelo', 20, false, 0);
      Campos.AddValores('CODSER', 'Serviço', 30, false, 0);
      Campos.AddValores('TRAB', 'Trabalhador', 40, false, 0);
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

      // Campos.AddValores('SEMANA', 'Semana ', 40, false, 0);

    end
    else if (cbTabelas.ItemIndex = 1) then
    begin
      // movest
      Campos.AddValores('DATA', 'Data', 10, false, 0);
      Campos.AddValores('Setor', 'Setor', 6, false, 0);
      Campos.AddValores('GLEBA', 'Centro', 6, false, 0);
      Campos.AddValores('QUADRA', 'Quadra', 6, false, 0);
      Campos.AddValores('NUM_MOD', 'Modelo', 20, false, 0);
      Campos.AddValores('CODSER', 'Serviço', 30, false, 0);
      Campos.AddValores('Deposito', 'Dep.', 5, false, 0);
      Campos.AddValores('COD', 'Cod.Mat.', 30, false, 0);
      Campos.AddValores('QUANT', 'Quant.', 10, false, 0);
      Campos.AddValores('VALOR', 'Valor ', 10, false, 0);

    end
    else if (cbTabelas.ItemIndex >= 2) then
    begin

      Campos.AddValores('DATA', 'Data', 10, false, 0);
      Campos.AddValores('Setor', 'Setor', 6, false, 0);
      Campos.AddValores('GLEBA', 'Centro', 6, false, 0);
      Campos.AddValores('QUADRA', 'Quadra', 6, false, 0);
      Campos.AddValores('NUM_MOD', 'Modelo', 20, false, 0);
      Campos.AddValores('CODSER', 'Serviço', 30, false, 0);
      Campos.AddValores('VALOR', 'Valor ', 10, false, 0);
    end;
  end;

end;

procedure TfrmAlteraTabela.sbExcelClick(Sender: TObject);
var
tperiodo: string;
  tsetor: string;
  ListaTotal: TStrings;
  // objvalor: TObjValor;
  i: integer;
begin
//

  tperiodo := 'Periodo:' + DataExtendida(dtData1.Date) + '  a  ' +
    DataExtendida(dtData2.Date);
  tsetor := trim(CBSetores2.Text);
  if (tsetor = '') then
    tsetor := trim(CBSetores.Text);
  ListaTotal := TStringList.Create;
  with oFiltro do
  begin
    // otable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
      begin
        // objvalor := TObjValor.Create;
        // objvalor.valor := Campos.Total[i];
        ListaTotal.Add(inttostr(i));
      end;
  end;

  NovoGenericoExportaExcel('Listagem ' + tsetor, tperiodo, adoTabela,
    DBGrid1, SaveDialog1, ExcelApplication1, ListaTotal);


end;

procedure TfrmAlteraTabela.spAlteraClick(Sender: TObject);
var
  //
  tsetor, tcentro, tquadra, tnum, tcodser: string;
  tsetor2, tcentro2, tquadra2, tnum2, tcodser2: string;
  tliteral: string;
  tnometabela: string;
  campocentro, campoquadra, alterados: string;
  str: string;
  strwhere: string;
  virgula: string;

  velhoCursor: TCursor;
begin

  try
    if (Screen.Cursor = crHourGlass) then
      Screen.Cursor := crDefault;

    velhoCursor := Screen.Cursor;

    Screen.Cursor := crHourGlass;

    tsetor := '';
    if CBSetores.ItemIndex <> -1 then
      tsetor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc
    else if (trim(CBSetores.Text) <> '') then
    begin
      if CBSetores.Text = '-1' then
        tsetor := '  '
      else
        tsetor := copy(CBSetores.Text, 1, 2);

    end;
    tcentro := '';
    if CBCentros.ItemIndex <> -1 then
      tcentro := TObjDoc(CBCentros.Items.Objects[CBCentros.ItemIndex]).tDoc
    else if (trim(CBCentros.Text) <> '') then
    begin
      if CBCentros.Text = '-1' then
        tcentro := '    '
      else
        tcentro := copy(CBCentros.Text, 1, 4);

    end;
    tquadra := '';
    if CBQuadras.ItemIndex <> -1 then
      tquadra := TObjDoc(CBQuadras.Items.Objects[CBQuadras.ItemIndex]).tDoc
    else if (trim(CBQuadras.Text) <> '') then
    begin
      if CBQuadras.Text = '-1' then
        tquadra := '   '
      else
        tquadra := copy(CBQuadras.Text, 1, 3);

    end;
    tnum := '';
    if CBModelo.ItemIndex <> -1 then
      tnum := TObjDoc(CBModelo.Items.Objects[CBModelo.ItemIndex]).tDoc
    else if (trim(CBModelo.Text) <> '') then
    begin
      if CBModelo.Text = '-1' then
        tnum := '  '
      else
        tnum := copy(CBModelo.Text, 1, 2);
    end;
    tcodser := '';
    if CBServico.ItemIndex <> -1 then
      tcodser := TObjDoc(CBServico.Items.Objects[CBServico.ItemIndex]).tDoc
    else if (trim(CBServico.Text) <> '') then
    begin
      if CBServico.Text = '-1' then
        tcodser := '   '
      else
        tcodser := copy(CBServico.Text, 1, 3);
    end;

    tsetor2 := '';
    if CBSetores2.ItemIndex <> -1 then
      tsetor2 := TObjDoc(CBSetores2.Items.Objects[CBSetores2.ItemIndex]).tDoc
    else if (trim(CBSetores2.Text) <> '') then
    begin
      if CBSetores2.Text = '-1' then
        tsetor2 := '  '
      else
        tsetor2 := copy(CBSetores2.Text, 1, 2);

    end;
    tcentro2 := '';
    if CBCentros2.ItemIndex <> -1 then
      tcentro2 := TObjDoc(CBCentros2.Items.Objects[CBCentros2.ItemIndex]).tDoc
    else if (trim(CBCentros2.Text) <> '') then
    begin
      if CBCentros2.Text = '-1' then
        tcentro2 := '    '
      else
        tcentro2 := copy(CBCentros2.Text, 1, 4);

    end;
    tquadra2 := '';
    if CBQuadras2.ItemIndex <> -1 then
      tquadra2 := TObjDoc(CBQuadras2.Items.Objects[CBQuadras2.ItemIndex]).tDoc
    else if (trim(CBQuadras2.Text) <> '') then
    begin
      if CBQuadras2.Text = '-1' then
        tquadra2 := '   '
      else
        tquadra2 := copy(CBQuadras2.Text, 1, 3);

    end;
    tnum2 := '';
    if CBModelo2.ItemIndex <> -1 then
      tnum2 := TObjDoc(CBModelo2.Items.Objects[CBModelo2.ItemIndex]).tDoc
    else if (trim(CBModelo2.Text) <> '') then
    begin
      if CBModelo2.Text = '-1' then
        tnum2 := '  '
      else
        tnum2 := copy(CBModelo2.Text, 1, 2);
    end;
    tcodser2 := '';
    if CBServico2.ItemIndex <> -1 then
      tcodser2 := TObjDoc(CBServico2.Items.Objects[CBServico2.ItemIndex]).tDoc
    else if (trim(CBServico2.Text) <> '') then
    begin
      if CBServico2.Text = '-1' then
        tcodser2 := '   '
      else
        tcodser2 := copy(CBServico2.Text, 1, 3);
    end;

    tliteral := 'Periodo:' + FormatDateTime('dd/mm/yyyy', dtData1.date) + ' a '
      + FormatDateTime('dd/mm/yyyy', dtData2.date) + Chr(13) + Chr(10);
    tliteral := tliteral + 'Altera Tabela ' + cbTabelas.Text + Chr(13)
      + Chr(10);
    if (tsetor <> tsetor2) and (tsetor2 <> '') AND (tsetor <> '') then
    begin
      tliteral := tliteral + 'Setor: ' + tsetor + ' para ' + tsetor2 + Chr(13)
        + Chr(10);
    end;
    if (tcentro <> tcentro2) and (tcentro2 <> '') AND (tcentro <> '') then
    begin
      tliteral := tliteral + 'Centro: ' + tcentro + ' para ' + tcentro2 +
        Chr(13) + Chr(10);
    end;
    if (tquadra <> tquadra2) and (tquadra2 <> '') AND (tquadra <> '') then
    begin
      tliteral := tliteral + 'Quadra: ' + tquadra + ' para ' + tquadra2 +
        Chr(13) + Chr(10);
    end;
    if (tnum <> tnum2) and (tnum2 <> '') AND (tnum <> '') then
    begin
      tliteral := tliteral + 'Modelo: ' + tnum + ' para ' + tnum2 + Chr(13)
        + Chr(10);
    end;
    if (tcodser <> tcodser2) and (tcodser2 <> '') AND (tcodser <> '') then
    begin
      tliteral := tliteral + 'Servico: ' + tcodser + ' para ' + tcodser2 +
        Chr(13) + Chr(10);
    end;

    if Application.MessageBox(PwideChar(tliteral + 'Confirma?'), 'Decida',
      MB_YESNO) = IDNO then
      exit;
    campocentro := 'GLEBA';
    campoquadra := 'QUADRA';

    if (cbTabelas.ItemIndex = 0) then
    begin
      tnometabela := 'CLTPONTO';
      campocentro := 'FAZMOV';
      campoquadra := 'BL'

    end
    else if (cbTabelas.ItemIndex = 1) then
    begin
      tnometabela := 'MOVEST';
    end
    else if (cbTabelas.ItemIndex > 1) then
    begin
      tnometabela := 'CTACENTR';
    end;

    {

      WHERE        EXISTS
      (SELECT        tpmov
      FROM            TIPOMOV TIPOMOV_1
      WHERE        (grupo = 3) AND (tpmov = CTACENTR.icodser)) AND (data BETWEEN CTOD('01/01/2014') AND CTOD('12/31/2014')) AND (setor = ' 9') AND (dbcr = 'D') OR
      (data BETWEEN CTOD('01/01/2014') AND CTOD('12/31/2014')) AND (setor = ' 9') AND (dbcr = 'D') AND (icodser = 0)
    }

    strwhere := '';
    if (cbTabelas.ItemIndex = 0) then
    begin
      // CLTPONTO
      strwhere := ' WHERE ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (FAZMOV = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (BL = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';

    end
    else if (cbTabelas.ItemIndex = 1) then
    begin // INSUMOS SAIDAS DO ALMOXARIFADO
      strwhere := ' WHERE ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';
      strwhere := strwhere +
        ' and ( TIPO = ''S'')  and ( TIPO2 = '''')  and (quant_fr <> 0) ';

    end
    else if (cbTabelas.ItemIndex = 2) then
    begin // INSUMOS  LANÇADOS DIRETAMENTE
      strwhere := ' where ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';
      strwhere := strwhere + ' and ( DBCR = ''D'') ' +
        ' AND ( EXISTS (SELECT tpmov FROM TIPOMOV  WHERE (grupo = 3) AND ' +
        ' (tpmov = CTACENTR.icodser)) OR (ICODSER = 0 ) ) ';

    end
    else if (cbTabelas.ItemIndex = 3) then
    begin // SERVIÇOS DE TERCEIROS (DIVERSOS)
      strwhere := ' where ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';
      strwhere := strwhere + ' and ( DBCR = ''D'') ' + // ' and ( GRUPO = 4)  ';
        ' AND  EXISTS (SELECT tpmov FROM TIPOMOV  WHERE (grupo = 4) AND ' +
        ' (tpmov = CTACENTR.icodser))  ';

    end
    else if (cbTabelas.ItemIndex = 4) then
    begin // MAQUINAS E EQUIPAMENTOS
      strwhere := ' where ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';
      strwhere := strwhere + ' and ( DBCR = ''D'') ' + // ' and ( GRUPO = 5)  ';
        ' AND  EXISTS (SELECT tpmov FROM TIPOMOV  WHERE (grupo = 5) AND ' +
        ' (tpmov = CTACENTR.icodser))  ';

    end
    else if (cbTabelas.ItemIndex = 5) then
    begin // RECEITAS
      strwhere := ' where  ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (GLEBA = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';
      strwhere := strwhere + ' and ( DBCR = ''C'') ' +
      // ' and ( GRUPO = 11)  ';
        ' AND  EXISTS (SELECT tpmov FROM TIPOMOV  WHERE (grupo = 11) AND ' +
        ' (tpmov = CTACENTR.icodser))  ';

    end
    else
      exit;

    str := 'UPDATE ' + tnometabela + ' SET ';
    alterados := '';
    virgula := ' ';
    if (tsetor <> tsetor2) AND (tsetor2 <> '') AND (tsetor <> '') then
    begin
      alterados := alterados + virgula + 'SETOR = ' + QuotedStr(tsetor2);
      virgula := ', ';
    end;
    if (tcentro <> tcentro2) AND (tcentro2 <> '') AND (tcentro <> '') then
    begin
      alterados := alterados + virgula + campocentro + ' = ' +
        QuotedStr(tcentro2);
      virgula := ', ';
    end;
    if (tquadra <> tquadra2) AND (tquadra2 <> '') AND (tquadra <> '') then
    begin
      alterados := alterados + virgula + campoquadra + ' = ' +
        QuotedStr(tquadra2);
      virgula := ', ';
    end;
    if (tnum <> tnum2) AND (tnum2 <> '') AND (tnum <> '') then
    begin
      alterados := alterados + virgula + 'NUM_MOD = ' + QuotedStr(tnum2);
      virgula := ', ';
    end;
    if (tcodser <> tcodser2) AND (tcodser2 <> '') AND (tcodser <> '') then
    begin
      alterados := alterados + virgula + 'CODSER = ' + QuotedStr(tcodser2);
      virgula := ', ';
    end;
    if alterados = '' then
      exit;
    try
      str := str + alterados + strwhere;

      GenericoAdoEdite(str, Dmadofinan.PATH_TRABALHO);
    finally

    end;

    //
    if (tnometabela = 'CLTPONTO') then
    begin
      tliteral := 'Altera NOVACLTFOLHA Também?';
      if Application.MessageBox(PwideChar(tliteral + 'Confirma?'), 'Decida',
        MB_YESNO) = IDNO then
        exit;

      tnometabela := 'NOVACLTFOLHA';
      campocentro := 'CENTRO';
      campoquadra := 'QUADRA';
      strwhere := ' WHERE ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.date) + ''') ';
      if (tsetor <> '') then
        strwhere := strwhere + ' AND (SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        strwhere := strwhere + ' AND (CENTRO = ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        strwhere := strwhere + ' AND (QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        strwhere := strwhere + ' AND (NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        strwhere := strwhere + ' AND (CODSER = ''' + tcodser + ''' ) ';

      str := 'UPDATE ' + tnometabela + ' SET ';
      alterados := '';
      virgula := ' ';
      if (tsetor <> tsetor2) AND (tsetor2 <> '') AND (tsetor <> '') then
      begin
        alterados := alterados + virgula + 'SETOR = ' + QuotedStr(tsetor2);
        virgula := ', ';
      end;
      if (tcentro <> tcentro2) AND (tcentro2 <> '') AND (tcentro <> '') then
      begin
        alterados := alterados + virgula + campocentro + ' = ' +
          QuotedStr(tcentro2);
        virgula := ', ';
      end;
      if (tquadra <> tquadra2) AND (tquadra2 <> '') AND (tquadra <> '') then
      begin
        alterados := alterados + virgula + campoquadra + ' = ' +
          QuotedStr(tquadra2);
        virgula := ', ';
      end;
      if (tnum <> tnum2) AND (tnum2 <> '') AND (tnum <> '') then
      begin
        alterados := alterados + virgula + 'NUM_MOD = ' + QuotedStr(tnum2);
        virgula := ', ';
      end;
      if (tcodser <> tcodser2) AND (tcodser2 <> '') AND (tcodser <> '') then
      begin
        alterados := alterados + virgula + 'CODSER = ' + QuotedStr(tcodser2);
        virgula := ', ';
      end;
      if alterados = '' then
        exit;
      try
        str := str + alterados + strwhere;

        GenericoAdoEdite(str, Dmadofinan.PATH_TRABALHO);
      finally

      end;

    end;

  finally
    SpeedButton1.Click;
    Screen.Cursor := velhoCursor;
  end;
  { with oFiltro.oTable do
    begin
    DisableControls;
    First;
    while (not Eof) do
    begin
    Edit;
    if (tsetor <> tsetor2) then
    begin
    fieldbyName('SETOR').AsString := tsetor2;
    end;
    if (tcentro <> tcentro2) then
    begin
    fieldbyName(campocentro).AsString := tcentro2;
    end;
    if (tquadra <> tquadra2) then
    begin
    fieldbyName(campoquadra).AsString := tquadra2;
    end;
    if (tnum <> tnum2) then
    begin
    fieldbyName('NUM_MOD').AsString := tnum2;
    end;
    if (tcodser <> tcodser2) then
    begin
    fieldbyName('CODSER').AsString := tcodser2;
    end;
    GraveRegistro(oFiltro.oTable, Dmadofinan.PATH_TRABALHO, tnometabela);
    Post;
    next;
    end;
    First;
    EnableControls;

    end;
  }
end;

end.

{

  // Grupo INSUMOS
  {
  Fertilizantes 11
  Inseticidas 12
  Insumos/Mat  2
  Ração    13
  Combustível 15
  Mat.Divs  10


  /// serviços de terceiros

  // Grupo SERVICOS DE TERCEIROS
  {
  Servicos 1
  Viagem   8
  Frete    9

  // (tipo = 4)
  // Grupo MAQ e EQUIPAMENTOS
  {
  Maq e eQuipamento 14
  Peças de Reposição

  // (tipo = 5)


  // receita 21

  {
  Todo Tipo de Credito

  // receitas e diversos tipos de créditos
  // (tipo = 21)

  oQuery := TAdoDataSet.Create(self);
  with oQuery do
  begin
  str := 'SELECT SETOR,GLEBA,NUM_MOD,CODSER, SUM(VALOR) as tval ' +
  '  FROM CTACENTR, TIPOMOV ' +
  ' where ctacentr.icodser = tipomov.tpmov AND ' + ' ( DATA <= CTOD(''' +
  FormatDateTime('mm/dd/yyyy', Data2Fin) + ''') ) ' +
  ' and ( DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', Data1Fin) +
  ''') )' + ' and ( DBCR = ''C'') ' + ' and ( GRUPO = 11  ) ' +
  ' group by Setor,Gleba,Num_mod,CodSer ' +
  ' order by Setor,Gleba,Num_mod,Codser ';





}
