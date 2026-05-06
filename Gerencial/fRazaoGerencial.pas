unit fRazaoGerencial;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ExtCtrls, Vcl.ComCtrls,
  Vcl.StdCtrls, Vcl.DBCtrls, Vcl.Grids, Vcl.DBGrids, funcoes_prev, ADODB,
  funcoes_server, ntableado, Vcl.Buttons, Data.DB, funcoes_conversao,
  System.Actions, Vcl.ActnList, ExcelXP, funcoes_excel,eventos_setget_text;

type
  TfrmRazaoGerencial = class(TForm)
    Panel1: TPanel;
    Panel3: TPanel;
    DBGrid1: TDBGrid;
    CBSetores: TComboBox;
    CBCentros: TComboBox;
    CBQuadras: TComboBox;
    CBModelo: TComboBox;
    CBServico: TComboBox;
    sbExcel: TSpeedButton;
    dsTabela: TDataSource;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    lb1: TLabel;
    sbTotais: TStatusBar;
    Panel2: TPanel;
    Label3: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    Label12: TLabel;
    spAltera: TSpeedButton;
    CBSetores2: TComboBox;
    CBQuadras2: TComboBox;
    CBCentros2: TComboBox;
    CBModelo2: TComboBox;
    CBServico2: TComboBox;
    ActionList1: TActionList;
    Action1: TAction;
    Label2: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    Label1: TLabel;
    cbTabelas: TComboBox;
    lbMateriais: TLabel;
    cbMateriais: TComboBox;
    SpeedButton2: TSpeedButton;
    SaveDialog1: TSaveDialog;
    Label13: TLabel;
    dtData1_2: TDateTimePicker;
    dtData2_2: TDateTimePicker;
    cbTotaliza: TCheckBox;
    cbTotalizaFiltro: TCheckBox;
    procedure FormCreate(Sender: TObject);
    procedure CBCentrosEnter(Sender: TObject);
    procedure CBSetoresChange(Sender: TObject);
    procedure CBCentrosChange(Sender: TObject);
    procedure CBQuadrasEnter(Sender: TObject);
    procedure CBServicoEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure CBModeloChange(Sender: TObject);
    procedure cbTabelasChange(Sender: TObject);
    procedure dtData2Change(Sender: TObject);
    procedure CBSetores2Change(Sender: TObject);
    procedure CBCentros2Enter(Sender: TObject);
    procedure CBCentros2Change(Sender: TObject);
    procedure CBQuadras2Enter(Sender: TObject);
    procedure CBModelo2Change(Sender: TObject);
    procedure CBServico2Enter(Sender: TObject);
    procedure spAlteraClick(Sender: TObject);
    procedure Action1Update(Sender: TObject);
    procedure sbExcelClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure dtData1Change(Sender: TObject);
    procedure cbTotalizaFiltroClick(Sender: TObject);
  private
    { Private declarations }
    pesquisaAtiva: Boolean;
    pesquiseiTodos: Boolean;
    adomodeloServ: TadoDataSet;
    adoTabela: TadoDataSet;
    oFiltro: TAdoFiltroEspecial;

    filtro_tabela, filtro_campos: string;

    ExcelApplication1: TExcelApplication;
    function PegFiltros(): string;

    procedure MonteGrids(completo: Boolean);
  //  procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
    //  DisplayText: Boolean);
    //procedure tblModeloCodSerGetText(Sender: TField; var Text: String;
    //  DisplayText: Boolean);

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
  frmRazaoGerencial: TfrmRazaoGerencial;

implementation

{
  procedure TFrmFiltroEstMov.tblServicoCodSerGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin

  end;

  procedure TFrmFiltroEstMov.tblModeloCodGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin
  text := ModeloDesc((Sender as TStringField).value);
  end;

}

uses U_dmadofinan;

{$R *.dfm}

procedure TfrmRazaoGerencial.CBSetores2Change(Sender: TObject);
begin
  CBCentros2.Text := '';
  CBCentros2.Items.Clear;

end;

procedure TfrmRazaoGerencial.Action1Update(Sender: TObject);
begin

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
    dtData1_2.Enabled := false;
    dtData2_2.Enabled := false;
    cbtotalizafiltro.enabled := false;
    // AND (DATA = #' + formatDateTime('dd/mm/yyyy',
    // dtData1.date) + '#) ';
  end
  else if (Panel2.Enabled = false) then // só na primeira vez que
  begin
    dtData1_2.Enabled := true;
    dtData2_2.Enabled := true;
    cbtotalizafiltro.enabled := true;

    { if (CBSetores.ItemIndex > -1) then
      begin
      CBSetores2.ItemIndex := CBSetores.ItemIndex;
      CBSetores2.Text := CBSetores.Text;
      CBSetores2.Enabled := false;
      end
      else if (CBSetores.Text <> '') then
      begin
      CBSetores2.Text := CBSetores.Text; }
    CBSetores2.Enabled := true;
    { end;
      if (CBCentros.ItemIndex = -1) and (CBCentros.Text = '') then
      begin
      CBCentros2.Enabled := true;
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
      CBCentros2.Text := CBCentros.Text; }
    CBCentros2.Enabled := true;
    { end;

      end;
      if (CBQuadras.ItemIndex = -1) and (CBQuadras.Text = '') then
      begin
      CBQuadras2.Enabled := true;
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
      CBQuadras2.Text := CBQuadras.Text; }
    CBQuadras2.Enabled := true;
    { end;
      end;
      if (CBModelo.ItemIndex = -1) and (CBModelo.Text = '') then
      begin
      CBModelo2.Enabled := true;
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
      CBModelo2.Text := CBModelo.Text; }
    CBModelo2.Enabled := true;
    { end;
      end;
      if (CBServico.ItemIndex = -1) and (CBServico.Text = '') then
      begin }
    CBServico2.Enabled := true;
    { end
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
      end; }
    Panel2.Enabled := true;
  end;
end;

procedure TfrmRazaoGerencial.CBCentros2Change(Sender: TObject);
begin
  CBQuadras2.Text := '';
  CBQuadras2.Items.Clear;

end;

procedure TfrmRazaoGerencial.CBCentros2Enter(Sender: TObject);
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

procedure TfrmRazaoGerencial.CBQuadras2Enter(Sender: TObject);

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

procedure TfrmRazaoGerencial.CBModelo2Change(Sender: TObject);
begin
  CBServico2.Items.Clear;

  CBServico2.Text := '';

end;

procedure TfrmRazaoGerencial.CBServico2Enter(Sender: TObject);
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

procedure TfrmRazaoGerencial.CBCentrosChange(Sender: TObject);
begin
  CBQuadras.Text := '';
  CBQuadras.Items.Clear;
  pesquisaAtiva := false;
end;

procedure TfrmRazaoGerencial.CBCentrosEnter(Sender: TObject);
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

procedure TfrmRazaoGerencial.CBModeloChange(Sender: TObject);
begin
  CBServico.Text := '';
  CBServico.Items.Clear;
  pesquisaAtiva := false;

end;

procedure TfrmRazaoGerencial.CBQuadrasEnter(Sender: TObject);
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

procedure TfrmRazaoGerencial.CBServicoEnter(Sender: TObject);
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
    adomodeloServ.Filter := '(NUM = ''' + tnum + ''') ';
    adomodeloServ.Filtered := true;
    while not adomodeloServ.Eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := adomodeloServ.fieldbyName('COD').AsString;
      Items.AddObject(adomodeloServ.fieldbyName('COD').AsString + ' ' +
        adomodeloServ.fieldbyName('DesCricao').AsString, guarde);
      adomodeloServ.next;

    end;

  end;

end;

procedure TfrmRazaoGerencial.CBSetoresChange(Sender: TObject);
begin
  CBCentros.Text := '';
  CBCentros.Items.Clear;
  pesquisaAtiva := false;
end;

procedure TfrmRazaoGerencial.cbTabelasChange(Sender: TObject);
var
  i: integer;
  tfiltro, tfiltro2: string;
begin

  if (not pesquisaAtiva) then
    exit;
  if (adoTabela = nil) then
    exit;
  if (pesquiseiTodos = false) then
    exit;

  if (cbTabelas.ItemIndex = 3) then
  begin
    lbMateriais.Visible := true;
    cbMateriais.Visible := true;
  end
  else
  begin
    lbMateriais.Visible := false;
    cbMateriais.Visible := false;
    cbMateriais.ItemIndex := -1;
    cbMateriais.Text := '';
  end;

  // spAltera.Click;
  {


    with oFiltro do
    begin
    otable.DisableControls;
    for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    Campos.Total[i] := 0;
    end;
    DBGrid1.Visible := false;

    tfiltro := PegFiltros();

    // lbMateriais.Visible := false;
    // cbMateriais.Visible := false;

    // filtro_tabela := tfiltro;
    adoTabela.Filter := '';
    adoTabela.Filtered := false;

    if (tfiltro <> '') then
    begin
    try
    adoTabela.Filter := tfiltro;
    adoTabela.Filtered := true;
    finally

    end;
    end;

     with oFiltro do
    begin
    if otable.RecordCount > 0 then
    begin
    otable.First;
    with otable do
    while not Eof do
    begin
    FuncaoSoma(Campos, otable, true);
    next;
    end;
    otable.First;
    end;
    end;

    DBGrid1.Visible := true;
    adoTabela.EnableControls;
    oFiltro.ColocaTotal;
    //oFiltro.sbTotal.Panels[0].Style := }
end;

procedure TfrmRazaoGerencial.cbTotalizaFiltroClick(Sender: TObject);
var
  velhoCursor: TCursor;
  totvalor, totquant: single;
begin

  if oFiltro.oTable = nil then
    exit;
  if cbTotalizaFiltro.Checked then
  begin

    if (Screen.Cursor = crHourGlass) then
      Screen.Cursor := crDefault;
    velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
    totvalor := 0;
    totquant := 0;
    adoTabela.DisableControls;
    with oFiltro do
    begin
      if oTable.RecordCount > 0 then
      begin
        oTable.First;
        with oTable do
          while not Eof do
          begin
            totvalor := totvalor + fieldbyName('VALOR').AsFloat;
            if (cbTabelas.ItemIndex = 3) or (cbTabelas.ItemIndex = 1) then
              totquant := totquant + fieldbyName('QUANT').AsFloat;
            next;
          end;
        oTable.First;
      end;
    end;
    oFiltro.Campos.Total[8] := totvalor;
    if (cbTabelas.ItemIndex = 3) or (cbTabelas.ItemIndex = 1) then
      oFiltro.Campos.Total[9] := totquant;

    Screen.Cursor := crDefault;
    DBGrid1.Visible := true;
    adoTabela.EnableControls;
    SbTotais.Visible := true;
    oFiltro.ColocaTotal;
  end
  else
    SbTotais.Visible := false;

end;

procedure TfrmRazaoGerencial.dtData1Change(Sender: TObject);
begin
  pesquisaAtiva := false;
  dtData1_2.Date := (Sender as TDateTimePicker).Date;
end;

procedure TfrmRazaoGerencial.dtData2Change(Sender: TObject);
begin
  pesquisaAtiva := false;
  dtData2_2.Date := (Sender as TDateTimePicker).Date;
end;

procedure TfrmRazaoGerencial.FormCreate(Sender: TObject);
var
  str: string;
  // aa,mm,dd:word;
  guarde: TObjDoc;
begin
  ExcelApplication1 := TExcelApplication.Create(self);
  pesquiseiTodos := false; //

  // decodedate(dtData1.Date,aa,mm,dd);
  lbMateriais.Visible := false;
  cbMateriais.Visible := false;

  pesquisaAtiva := false;
  dtData1.Date := PrimeiroDiaMes(Date);
  dtData2.Date := UltimoDiaMes(Date);
  dtData1_2.Date := dtData1.Date;
  dtData2_2.Date := dtData2.Date;

  Dmadofinan.AtualQuery('SERVICOMODELO');
  Preencha_CbSetores(TCustomComboBox(CBSetores));
  Preencha_CbSetores(TCustomComboBox(CBSetores2));
  Preencha_CbModelo(TCustomComboBox(CBModelo));
  Preencha_CbModelo(TCustomComboBox(CBModelo2));

  adomodeloServ := TadoDataSet.Create(self);

  str := 'SELECT modelo.NUM,modelo.COD,SERVIC.DESCRI as descricao ' +
    ' FROM MODELO,SERVIC ' +
    '  WHERE (MODELO.cod  <>'''') and( modelo.cod = servic.cod) ' +
    ' ORDER BY num,Descricao  '; // and (servic.apagado = ''S'')

  adomodeloServ := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '',
    adomodeloServ);

  Dmadofinan.AtualQuery('CADEST');

  with Dmadofinan.qrCadMat do
  begin
    Filtered := false;
    Dmadofinan.qrCadMat.Sort := 'DESCR';
    First;
    while not Eof do
    begin
      guarde := TObjDoc.Create;
      guarde.tDoc := fieldbyName('COD').AsString;
      cbMateriais.Items.AddObject(trim(fieldbyName('DESCR').AsString) + ' (' +
        trim(fieldbyName('UNID').AsString) + ')', guarde);
      next;
    end;
    Dmadofinan.qrCadMat.Sort := '';
    First;
  end;

end;

procedure TfrmRazaoGerencial.FormDestroy(Sender: TObject);
begin
  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;

end;

procedure TfrmRazaoGerencial.SpeedButton1Click(Sender: TObject);
var
  campo: TField;
  str, tfiltro: string;
  ttabela, tsetor, tcentro, tquadra, tnum, tcodser: string;
  adolocal: TadoDataSet;
  i: integer;
  totvalor: double;
  velhoCursor: TCursor;
  totquant: double;
begin

  if dtData1.Date > dtData2.Date then
  begin
    ShowMessage('Informe Periodo Correto');
    exit;
  end;

  filtro_tabela := '';
  filtro_campos := '';
  // rgProdutividade.Enabled := false;
  if (Screen.Cursor = crHourGlass) then
    Screen.Cursor := crDefault;

  velhoCursor := Screen.Cursor;

  Screen.Cursor := crHourGlass;
  try
    // adoTabela := TadoDataSet.Create(self);

    pesquiseiTodos := true;
    lbMateriais.Visible := false;
    cbMateriais.Visible := false;
    cbMateriais.ItemIndex := -1;
    cbMateriais.Text := '';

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
    if (adoTabela <> nil) then
      adoTabela.Destroy;


    str := 'SELECT ''FOLHA    '' as TABELA, CLTFOLHA.DATA, GLEBAS.SETOR,CLTFOLHA.CENTRO,CLTFOLHA.QUADRA,CLTFOLHA.NUM_MOD,CLTFOLHA.CODSER,'
      + ' (SALARIO+GRATIF+VLR_HXA+VLR_HXN+VLR_HXS+' +
      'EDUC+TERC+FGTS+FGTS_FE+FERIAS+DECIMO+FGTS_DEC+MULTA_FGTS) as Valor,' +
      ' ROUND(HEFETIVA/8,2) as QUANT,TRAB,IIF((CLTCAD.codcad <> ''''), CLTCAD.NOMECAD,CLTFOLHA.trab+space(36) ) AS HISTORICO  '
      + ' FROM NOVACLTFOLHA as CLTFOLHA LEFT OUTER JOIN CLTCAD ON (CLTCAD.CODCAD = CLTFOLHA.TRAB),'
      + 'GLEBAS  ' + ' WHERE ' + '(GLEBAS.COD = CLTFOLHA.CENTRO) AND ' +
      ' (DTOS(FIM) = '''') AND ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
    if (tsetor <> '') then
      str := str + ' AND (GLEBAS.SETOR = ''' + tsetor + ''' ) ';
    if (tcentro <> '') then
      str := str + ' AND (CLTFOLHA.cENTRO= ''' + tcentro + ''' ) ';
    if (tquadra <> '') then
      str := str + ' AND (CLTFOLHA.QUADRA = ''' + tquadra + ''' ) ';
    if (tnum <> '') then
      str := str + ' AND (CLTFOLHA.NUM_MOD = ''' + tnum + ''' ) ';
    if (tcodser <> '') then
      str := str + ' AND (CLTFOLHA.CODSER = ''' + tcodser + ''' ) ';

    adoTabela := TadoDataSet.Create(self);
    adoTabela := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adoTabela);

    totvalor := 0;
    if cbTotaliza.Checked then
    begin
      str := 'SELECT  SUM(SALARIO+GRATIF+VLR_HXA+VLR_HXN+VLR_HXS+' +
        'EDUC+TERC+FGTS+FGTS_FE+FERIAS+DECIMO+FGTS_DEC+MULTA_FGTS) as  totvalor ' +

      // ' SUM(ROUND(HEFETIVA/8,2))  as totQUANT ' +
        ' FROM NOVACLTFOLHA as CLTFOLHA LEFT OUTER JOIN CLTCAD ON (CLTCAD.CODCAD = CLTFOLHA.TRAB),'
        + 'GLEBAS  ' + ' WHERE ' + '(GLEBAS.COD = CLTFOLHA.CENTRO) AND ' +
        ' (DTOS(FIM) = '''') AND ' + ' DATA BETWEEN CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
        FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
      if (tsetor <> '') then
        str := str + ' AND (GLEBAS.SETOR = ''' + tsetor + ''' ) ';
      if (tcentro <> '') then
        str := str + ' AND (CLTFOLHA.cENTRO= ''' + tcentro + ''' ) ';
      if (tquadra <> '') then
        str := str + ' AND (CLTFOLHA.QUADRA = ''' + tquadra + ''' ) ';
      if (tnum <> '') then
        str := str + ' AND (CLTFOLHA.NUM_MOD = ''' + tnum + ''' ) ';
      if (tcodser <> '') then
        str := str + ' AND (CLTFOLHA.CODSER = ''' + tcodser + ''' ) ';

      adolocal := TadoDataSet.Create(self);
      adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
      if adolocal.RecordCount > 0 then
        totvalor := adolocal.fieldbyName('TOTVALOR').AsFloat;
      adolocal.Destroy;
    end;

    str := 'SELECT MOVEST.DATA,MOVEST.SETOR, MOVEST.GLEBA as CENTRO,MOVEST.QUADRA,MOVEST.NUM_MOD,'
      + 'MOVEST.CODSER,MOVEST.VALOR ,MOVEST.QUANT AS QUANT,MOVEST.COD, ' +
      ' ALLTRIM(CADEST.DESCRI) +'' (''+ALLTRIM(CADEST.UNID)+''):''+ALLTRIM(STR(MOVEST.QUANT,8,2))  AS HISTORICO '
      + 'FROM MOVEST,CADEST '

      + ' WHERE ' + ' (MOVEST.COD = CADEST.COD) AND ' +
      ' MOVEST.DATA BETWEEN CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData1.Date) + ''') AND ' + ' CTOD(''' + FormatDateTime('mm/dd/yyyy',
      dtData2.Date) + ''') ';
    if (tsetor <> '') then
      str := str + ' AND (MOVEST.SETOR = ''' + tsetor + ''' ) ';
    if (tcentro <> '') then
      str := str + ' AND (MOVEST.GLEBA = ''' + tcentro + ''' ) ';
    if (tquadra <> '') then
      str := str + ' AND (MOVEST.QUADRA = ''' + tquadra + ''' ) ';
    if (tnum <> '') then
      str := str + ' AND (MOVEST.NUM_MOD = ''' + tnum + ''' ) ';
    if (tcodser <> '') then
      str := str + ' AND (MOVEST.CODSER = ''' + tcodser + ''' ) ';
    str := str +
      ' and ( MOVEST.TIPO = ''S'')  and ( MOVEST.TIPO2 = '''')  and (MOVEST.quant <> 0) ';

    adolocal := TadoDataSet.Create(self);
    adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
    ttabela := 'ALMOX';
    with adolocal do
    begin
      while (not Eof) do
      begin
        adoTabela.Insert;
        adoTabela.fieldbyName('TABELA').AsString := ttabela;
        adoTabela.fieldbyName('DATA').AsDateTime := fieldbyName('DATA')
          .AsDateTime;
        adoTabela.fieldbyName('HISTORICO').AsString :=
          adolocal.fieldbyName('HISTORICO').AsString;
        // EstoqueDesc_Unid(fieldbyName('COD').AsString) + ':' +
        // fieldbyName('QUANT').AsString;
        adoTabela.fieldbyName('SETOR').AsString := fieldbyName('SETOR')
          .AsString;
        adoTabela.fieldbyName('CENTRO').AsString :=
          fieldbyName('CENTRO').AsString;
        adoTabela.fieldbyName('QUADRA').AsString :=
          fieldbyName('QUADRA').AsString;
        adoTabela.fieldbyName('NUM_MOD').AsString :=
          fieldbyName('NUM_MOD').AsString;
        adoTabela.fieldbyName('CODSER').AsString :=
          fieldbyName('CODSER').AsString;
        adoTabela.fieldbyName('QUANT').AsFloat := fieldbyName('QUANT').AsFloat;

        // POnha Aqui o codigo do material
        adoTabela.fieldbyName('TRAB').AsString := fieldbyName('COD').AsString;

        adoTabela.fieldbyName('VALOR').AsFloat := fieldbyName('VALOR').AsFloat;
        if cbTotaliza.Checked then
        begin
          totvalor := totvalor + fieldbyName('VALOR').AsFloat;
        end;

        adoTabela.Post;
        next;
      end;
    end;
    adolocal.Destroy;

    // end
    // else if (cbTabelas.ItemIndex = 2) then
    // begin // INSUMOS  LANÇADOS DIRETAMENTE
    str := 'SELECT  DATA,SETOR, GLEBA as CENTRO,QUADRA,NUM_MOD,CODSER,VALOR ,HISTORICO ,QUANT,CODMAT '
      + '  FROM CTACENTR, TIPOMOV ' +
      ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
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

    adolocal := TadoDataSet.Create(self);
    adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
    ttabela := 'INSUMOS';
    with adolocal do
    begin
      while (not Eof) do
      begin
        adoTabela.Insert;
        adoTabela.fieldbyName('TABELA').AsString := ttabela;
        adoTabela.fieldbyName('DATA').AsDateTime := fieldbyName('DATA')
          .AsDateTime;
        adoTabela.fieldbyName('HISTORICO').AsString :=
          fieldbyName('HISTORICO').AsString;
        adoTabela.fieldbyName('SETOR').AsString := fieldbyName('SETOR')
          .AsString;
        adoTabela.fieldbyName('CENTRO').AsString :=
          fieldbyName('CENTRO').AsString;
        adoTabela.fieldbyName('QUADRA').AsString :=
          fieldbyName('QUADRA').AsString;
        adoTabela.fieldbyName('NUM_MOD').AsString :=
          fieldbyName('NUM_MOD').AsString;
        adoTabela.fieldbyName('CODSER').AsString :=
          fieldbyName('CODSER').AsString;
        adoTabela.fieldbyName('QUANT').AsFloat := fieldbyName('QUANT').AsFloat;
        // POnha Aqui o codigo do material
        adoTabela.fieldbyName('TRAB').AsString := fieldbyName('CODMAT')
          .AsString;

        adoTabela.fieldbyName('VALOR').AsFloat := fieldbyName('VALOR').AsFloat;
        if cbTotaliza.Checked then
        begin
          totvalor := totvalor + fieldbyName('VALOR').AsFloat;
        end;

        adoTabela.Post;
        next;
      end;
    end;
    adolocal.Destroy;

    // end
    // else if (cbTabelas.ItemIndex = 3) then
    // begin // SERVIÇOS DE TERCEIROS (DIVERSOS)
    str := 'SELECT  DATA,SETOR, GLEBA as CENTRO,QUADRA,NUM_MOD,CODSER,VALOR ,HISTORICO,QUANT,CODMAT  '
      + '  FROM CTACENTR, TIPOMOV ' +
      ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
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

    adolocal := TadoDataSet.Create(self);
    adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
    ttabela := 'DIVERSOS';
    with adolocal do
    begin
      while (not Eof) do
      begin
        adoTabela.Insert;
        adoTabela.fieldbyName('TABELA').AsString := ttabela;
        adoTabela.fieldbyName('DATA').AsDateTime := fieldbyName('DATA')
          .AsDateTime;
        adoTabela.fieldbyName('HISTORICO').AsString :=
          fieldbyName('HISTORICO').AsString;
        adoTabela.fieldbyName('SETOR').AsString := fieldbyName('SETOR')
          .AsString;
        adoTabela.fieldbyName('CENTRO').AsString :=
          fieldbyName('CENTRO').AsString;
        adoTabela.fieldbyName('QUADRA').AsString :=
          fieldbyName('QUADRA').AsString;
        adoTabela.fieldbyName('NUM_MOD').AsString :=
          fieldbyName('NUM_MOD').AsString;
        adoTabela.fieldbyName('CODSER').AsString :=
          fieldbyName('CODSER').AsString;
        adoTabela.fieldbyName('QUANT').AsFloat := fieldbyName('QUANT').AsFloat;
        // POnha Aqui o codigo do material
        adoTabela.fieldbyName('TRAB').AsString := fieldbyName('CODMAT')
          .AsString;

        adoTabela.fieldbyName('VALOR').AsFloat := fieldbyName('VALOR').AsFloat;
        if cbTotaliza.Checked then
        begin
          totvalor := totvalor + fieldbyName('VALOR').AsFloat;
        end;

        adoTabela.Post;
        next;
      end;
    end;
    adolocal.Destroy;

    // end
    // else if (cbTabelas.ItemIndex = 4) then
    // begin // MAQUINAS E EQUIPAMENTOS
    str := 'SELECT  DATA,SETOR, GLEBA as CENTRO,QUADRA,NUM_MOD,CODSER,VALOR ,HISTORICO,QUANT,CODMAT  '
      + '  FROM CTACENTR, TIPOMOV ' +
      ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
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

    adolocal := TadoDataSet.Create(self);
    adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
    ttabela := 'MAQ_EQUIP';
    with adolocal do
    begin
      while (not Eof) do
      begin
        adoTabela.Insert;
        adoTabela.fieldbyName('TABELA').AsString := ttabela;
        adoTabela.fieldbyName('DATA').AsDateTime := fieldbyName('DATA')
          .AsDateTime;
        adoTabela.fieldbyName('HISTORICO').AsString :=
          fieldbyName('HISTORICO').AsString;
        adoTabela.fieldbyName('SETOR').AsString := fieldbyName('SETOR')
          .AsString;
        adoTabela.fieldbyName('CENTRO').AsString :=
          fieldbyName('CENTRO').AsString;
        adoTabela.fieldbyName('QUADRA').AsString :=
          fieldbyName('QUADRA').AsString;
        adoTabela.fieldbyName('NUM_MOD').AsString :=
          fieldbyName('NUM_MOD').AsString;
        adoTabela.fieldbyName('CODSER').AsString :=
          fieldbyName('CODSER').AsString;
        adoTabela.fieldbyName('QUANT').AsFloat := fieldbyName('QUANT').AsFloat;
        // POnha Aqui o codigo do material
        adoTabela.fieldbyName('TRAB').AsString := fieldbyName('CODMAT')
          .AsString;

        adoTabela.fieldbyName('VALOR').AsFloat := fieldbyName('VALOR').AsFloat;
        if cbTotaliza.Checked then
        begin
          totvalor := totvalor + fieldbyName('VALOR').AsFloat;
        end;

        adoTabela.Post;
        next;
      end;
    end;
    adolocal.Destroy;

    str := 'SELECT   DATA,SETOR, GLEBA as CENTRO,QUADRA,NUM_MOD,CODSER,VALOR ,HISTORICO,QUANT,CODMAT '
      + '  FROM CTACENTR, TIPOMOV ' +
      ' where ctacentr.icodser = tipomov.tpmov AND ' + ' DATA BETWEEN CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData1.Date) + ''') AND ' + ' CTOD(''' +
      FormatDateTime('mm/dd/yyyy', dtData2.Date) + ''') ';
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

    adolocal := TadoDataSet.Create(self);
    adolocal := DevolveQuery(str, Dmadofinan.PATH_TRABALHO, '', adolocal);
    ttabela := 'RECEITAS';
    with adolocal do
    begin
      while (not Eof) do
      begin
        adoTabela.Insert;
        adoTabela.fieldbyName('TABELA').AsString := ttabela;
        adoTabela.fieldbyName('DATA').AsDateTime := fieldbyName('DATA')
          .AsDateTime;
        adoTabela.fieldbyName('HISTORICO').AsString :=
          fieldbyName('HISTORICO').AsString;
        adoTabela.fieldbyName('SETOR').AsString := fieldbyName('SETOR')
          .AsString;
        adoTabela.fieldbyName('CENTRO').AsString :=
          fieldbyName('CENTRO').AsString;
        adoTabela.fieldbyName('QUADRA').AsString :=
          fieldbyName('QUADRA').AsString;
        adoTabela.fieldbyName('NUM_MOD').AsString :=
          fieldbyName('NUM_MOD').AsString;
        adoTabela.fieldbyName('CODSER').AsString :=
          fieldbyName('CODSER').AsString;
        adoTabela.fieldbyName('VALOR').AsFloat :=
          (fieldbyName('VALOR').AsFloat * -1);
        adoTabela.fieldbyName('QUANT').AsFloat := fieldbyName('QUANT').AsFloat;
        // POnha Aqui o codigo do material
        adoTabela.fieldbyName('TRAB').AsString := fieldbyName('CODMAT')
          .AsString;
        if cbTotaliza.Checked then
        begin
          totvalor := totvalor + adoTabela.fieldbyName('VALOR').AsFloat;
        end;

        adoTabela.Post;
        next;
      end;
    end;
    adolocal.Destroy;

    campo := adoTabela.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.ongettext := TGetSet.ModeloDescGetText;//tblModeloCodSerGetText;
      // campo.DisplayWidth := 20;
    end;

    campo := adoTabela.FindField('CODSER');
    if campo <> nil then
    begin
      campo.ongettext := TGetSet.ServicoDescGetText;//tblServicoCodSerGetText;
      // campo.Size := 30;
    end;

    // 'FOLHA','ALMOXARIFADO','INSUMOS DIRETOS','DIVERSOS','MAQ_EQUIP','RECEITAS';

    tfiltro := '';
    { if (cbTabelas.ItemIndex = 0) or (cbTabelas.ItemIndex = -1) then
      tfiltro := ''
      else if (cbTabelas.ItemIndex = 1) then
      tfiltro := '(TABELA = ''FOLHA'')'
      else if (cbTabelas.ItemIndex = 2) then
      tfiltro := ' (TABELA = ''INSUMOS'') '
      else if (cbTabelas.ItemIndex = 3) then
      tfiltro := ' (TABELA = ''ALMOX'')'
      else if (cbTabelas.ItemIndex = 4) then
      begin
      tfiltro := '(TABELA = ''ALMOX'') OR ' + ' (TABELA = ''INSUMOS'') ';
      end
      else if (cbTabelas.ItemIndex = 5) then
      tfiltro := '(TABELA = ''DIVERSOS'')'
      else if (cbTabelas.ItemIndex = 6) then
      tfiltro := '(TABELA = ''MAQ_EQUIP'')'
      else if (cbTabelas.ItemIndex = 7) then
      tfiltro := '(TABELA = ''RECEITAS'')';
    }
    adoTabela.Sort := 'DATA,NUM_MOD,CODSER';
    adoTabela.First;
    { if tfiltro <> '' then
      begin
      adoTabela.Filter := tfiltro;
      adoTabela.Filtered := true;
      end
      else
      begin
      adoTabela.Filter := tfiltro;
      adoTabela.Filtered := false;
      end; }

    { if rbTotaliza.Checked then
      begin
      totvalor := 0;
      //totquant := 0;
      if adoTabela.RecordCount > 0 then
      begin
      adoTabela.First;
      with adoTabela do
      while not Eof do
      begin
      totvalor := totvalor + fieldbyName('VALOR').AsFloat;
      // totquant := totquant + fieldbyName('QUANT').AsFloat;
      next;
      end;
      adoTabela.First;
      end;

      end; }

    DBGrid1.Visible := false;
    adoTabela.EnableControls;
    oFiltro := TAdoFiltroEspecial.Create(self);
    with oFiltro do
    begin
      oTable := adoTabela;
      dsTabela.DataSet := oTable;
    end;

    MonteGrids(false);
    oFiltro.DbGrid := DBGrid1;

    oFiltro.DbGrid.DataSource := dsTabela;
    if cbTotaliza.Checked then
    begin
      oFiltro.sbTotal := sbTotais;
      sbTotais.Visible := true;
    end
    else
    begin
      oFiltro.sbTotal := nil;
      sbTotais.Visible := false;
    end;

    oFiltro.ConfigureDBGrid;
    with oFiltro do
    begin
      // otable.DisableControls;
      for i := 0 to Campos.Count - 1 do
        if Campos.Soma[i] then
        begin
          Campos.Total[i] := totvalor;
          break;
        end;
    end;
    // DBGrid1.Visible := false;

    pesquisaAtiva := true;
    // DBGrid1.Columns[DBGrid1.Columns.Count-1].Visible := false;

    DBGrid1.Visible := true;
    // adoTabela.EnableControls;
    if cbTotaliza.Checked then
      oFiltro.ColocaTotal;
    // oFiltro.DbGrid.DataSource := dsTabela;
    // dsTabela.DataSet := adoTabela;
    // DBGrid1.DataSource := dsTabela;
  finally

    if (cbTabelas.ItemIndex = 3) then
    begin
      lbMateriais.Visible := true;
      cbMateriais.Visible := true;
    end;

    Screen.Cursor := velhoCursor;
  end;
end;

{procedure TfrmRazaoGerencial.tblModeloCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := ModeloDesc((Sender as TStringField).value);
end;

procedure TfrmRazaoGerencial.tblServicoCodSerGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := ServicoDesc((Sender as TStringField).value);
end;
 }
procedure TfrmRazaoGerencial.MonteGrids(completo: Boolean);
begin
  with oFiltro do
  begin
    Campos.Clear;
    Campos.AddValores('TABELA', 'ORIGEM', 8, false, 0);
    Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('Setor', 'Setor', 6, false, 0);
    Campos.AddValores('CENTRO', 'Centro', 6, false, 0);
    Campos.AddValores('QUADRA', 'Quadra', 6, false, 0);
    Campos.AddValores('NUM_MOD', 'Modelo', 18, false, 0);
    Campos.AddValores('CODSER', 'Serviço', 28, false, 0);
    Campos.AddValores('HISTORICO', 'Historico', 40, false, 0);
    Campos.AddValores('VALOR', 'Valor ', 12, true, 0);
    if completo then
    begin
     // Campos.AddValores('QUANT', 'Quant ', 10, true, 0);
      if (cbTabelas.ItemIndex = 1) then
        Campos.AddValores('QUANT', 'Quant', 10, true, 0);

    end;
  end;

end;

function TfrmRazaoGerencial.PegFiltros: string;
var
  i: integer;
  tfiltrocampo, tfiltro, tfiltro2: string;
  tsetor2, tcentro2, tquadra2, tnum2, tcodser2, tcodmat: string;
  tdata1, tdata2: TDateTime;
  filtro_Periodo: string;
begin

  result := '';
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

  tcodmat := '';
  if cbMateriais.ItemIndex <> -1 then
    tcodmat := TObjDoc(cbMateriais.Items.Objects[cbMateriais.ItemIndex]).tDoc
  else if (trim(cbMateriais.Text) <> '') then
  begin
    if cbMateriais.Text = '-1' then
      tcodmat := '    '
    else
      tcodmat := copy(cbMateriais.Text, 1, 4);
  end;

  tfiltrocampo := '';
  if (tsetor2 <> '') then
    tfiltrocampo := '(SETOR = ' + QuotedStr(tsetor2) + ') ';

  if (tcentro2 <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + '(CENTRO = ' +
        QuotedStr(tcentro2) + ') '
    else
      tfiltrocampo := '(CENTRO = ' + QuotedStr(tcentro2) + ') ';
  end;

  if (tquadra2 <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + '(QUADRA = ' +
        QuotedStr(tquadra2) + ') '
    else
      tfiltrocampo := '(QUADRA = ' + QuotedStr(tquadra2) + ') ';
  end;

  if (tnum2 <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + '(NUM_MOD = ' +
        QuotedStr(tnum2) + ') '
    else
      tfiltrocampo := '(NUM_MOD = ' + QuotedStr(tnum2) + ') ';
  end;

  if (tcodser2 <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + '(CODSER = ' +
        QuotedStr(tcodser2) + ') '
    else
      tfiltrocampo := '(CODSER = ' + QuotedStr(tcodser2) + ') ';
  end;
  if (tcodmat <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + '(TRAB = ' +
        QuotedStr(tcodmat) + ') '
    else
      tfiltrocampo := '(TRAB = ' + QuotedStr(tcodmat) + ') ';
  end;

  filtro_Periodo := '';
  if (dtData1_2.Date <> dtData1.Date) or (dtData2_2.Date <> dtData2.Date) then
  begin
    filtro_Periodo := ' ( (DATA >= #' + FormatDateTime('dd/mm/yyyy',
      dtData1_2.Date) + '#) AND ' + '(DATA <= #' + FormatDateTime('dd/mm/yyyy',
      dtData2_2.Date) + '#) ) ';

  end;
  if (filtro_Periodo <> '') then
  begin
    if (tfiltrocampo <> '') then
      tfiltrocampo := tfiltrocampo + ' AND ' + filtro_Periodo
    else
      tfiltrocampo := filtro_Periodo;

  end;
  // Filtros tabelas
  tfiltro := '';
  tfiltro2 := '';
  if (cbTabelas.ItemIndex = 0) or (cbTabelas.ItemIndex = -1) then
    tfiltro := ''
  else if (cbTabelas.ItemIndex = 1) then
    tfiltro := '(TABELA = ''FOLHA'')'
  else if (cbTabelas.ItemIndex = 2) then
    tfiltro := ' (TABELA = ''INSUMOS'') '
  else if (cbTabelas.ItemIndex = 3) then
    tfiltro := ' (TABELA = ''ALMOX'')'
  else if (cbTabelas.ItemIndex = 4) then
  begin
    tfiltro := '(TABELA = ''ALMOX'')';
    tfiltro2 := ' (TABELA = ''INSUMOS'') '
  end
  else if (cbTabelas.ItemIndex = 5) then
    tfiltro := '(TABELA = ''DIVERSOS'')'
  else if (cbTabelas.ItemIndex = 6) then
    tfiltro := '(TABELA = ''MAQ_EQUIP'')'
  else if (cbTabelas.ItemIndex = 7) then
    tfiltro := '(TABELA = ''RECEITAS'')';

  if (tfiltro2 <> '') then
  begin
    if tfiltrocampo = '' then
      result := tfiltro2 + ' OR ' + tfiltro
    else
    begin
      tfiltro2 := '( ' + tfiltrocampo + ' AND ' + tfiltro2 + ') ';
      tfiltro := '( ' + tfiltrocampo + ' AND ' + tfiltro + ') ';
      result := tfiltro2 + ' OR ' + tfiltro
    end;
  end
  else if (tfiltro <> '') then
  begin
    if tfiltrocampo = '' then
      result := tfiltro
    else
      result := '( ' + tfiltrocampo + ' AND ' + tfiltro + ') ';

  end
  else if (tfiltrocampo <> '') then
  begin
    result := tfiltrocampo;
  end;
end;

procedure TfrmRazaoGerencial.sbExcelClick(Sender: TObject);
var
  LCID: integer;
  pFileName: OleVAriant;
  // oaux : TExcel_RelatorioGerencial;
  NumCOl: integer;
  tperiodo: string;
  tsetor: string;
  ListaTotal: TStrings;
  // objvalor: TObjValor;
  i: integer;
begin
  //

  tperiodo := 'Periodo:' + DataExtendida(dtData1_2.Date) + '  a  ' +
    DataExtendida(dtData2_2.Date);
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

  NovoGenericoExportaExcel('Razão Gerencial ' + tsetor, tperiodo, adoTabela,
    DBGrid1, SaveDialog1, ExcelApplication1, ListaTotal);

  // oaux := TExcel_RelatorioGerencial.Create(ExcelApplication1);

  { with ExcelApplication1 do
    begin

    connect;
    try

    LCID := GetUserDefaultLCID;

    WorkBooks.Add(EmptyParam, LCID);
    oaux.indset := 1;//
    with ActiveWorkBook.Sheets[oaux.indset] as _workSheet do
    begin
    // if (rgRelatorio.ItemIndex <> 0) then
    PageSetUp.Orientation := xlPortrait;
    // else
    // PageSetUp.Orientation := xlLandscape;

    PageSetUp.LeftMargin := InchesToPoints((0.393700787401575) / 2);
    PageSetUp.RightMargin := InchesToPoints((0.393700787401575) / 2);
    PageSetUp.TopMargin := InchesToPoints(0.511811023622047);
    PageSetUp.BottomMargin := InchesToPoints(0.511811023622047);
    oaux.ColInicio := 1;
    oaux.ColFim := DBGrid1.Columns.Count;
    // if (rgRelatorio.ItemIndex = 2) then
    oaux.fatorincremento := 49;
    // else
    // oaux.fatorincremento := 31; // 37

    oaux.incremento := oaux.fatorincremento;

    oaux.linhas := 2;
    // tamanho da 1.coluna
    NumCol := 1;
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].ColumnWidth := 34;

    // tamanho das colunas numericas
    Inc(NumCol);
    Range[Letras[NumCol] + oaux.LinhaStr(), Letras[NumCol + 11] +
    oaux.LinhaStr()].ColumnWidth := 10;

    for NumCol := 2 to 4 do
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
    '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';
    NumCol := 5;
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
    '_(* #.##0,00000_);_(* (#.##0,00000);_(* ""-""??_);_(@_)';
    for NumCol := 6 to 10 do
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].EntireColumn.NumberFormat :=
    '_(* #.##0,00_);_(* (#.##0,00);_(* ""-""??_);_(@_)';

    // Titulo da Empresa
    oaux.linhas := 1;

    NumCol := 1;
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Value2 := dmadofinan.UD_NOMEFIRMA;
    // 'M.Libanio Agricola S.A.';
    with Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Font do
    begin
    Name := 'Arial';
    Bold := true;
    Size := 12;
    end;

    // Titulo do Relatorio e Periodo
    Inc(oaux.linhas);
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Value2 := titulorel;

    NumCol := 4;

    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Value2 := 'Periodo:' +
    DataExtendida(data1) + '  a  ' + DataExtendida(data2);
    with Range[Letras[1] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Font do
    begin
    Name := 'Arial';
    Bold := true;
    Size := 10;
    end;

    oaux.linhas := 2;
    oaux.InicioPagina := oaux.linhas + 1;

    // fim do
    /// ///////////////////////////////////
    tdescSetor := SetorDesc(QrSetores.FieldbyName('Setor').asString);
    if tdescSetor = '' then
    tdescSetor := 'Falta_Setor_' +
    trim(QrSetores.FieldbyName('Setor').asString);
    oaux.SubTitulo := tdescSetor + ' (MLSA) ';
    oaux.NumPagina := 1;
    oaux.NomeRelatorio := titulorel;
    // nome da planilha excel
    Name := tdescSetor;

    oaux.Setor := tdescSetor;
    oaux.Cabecalho();
    oaux.LocalLinha := 0;

    NumCol := 1;
    with Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol + 11] + oaux.LinhaStr()].Font do
    begin
    Name := 'Arial';
    Bold := true;
    Size := 8;
    end;

    // Linha da Totalização Geral ()
    Range[Letras[NumCol] + oaux.LinhaStr(),
    Letras[NumCol] + oaux.LinhaStr()].Value2 :=
    'RESULTADO FLUXO DE CAIXA   ';
    LinhaSet := oaux.LinhaStr();
    oaux.FormateLinhaCorrente;

    ListaSoma.Clear;




    end;
    ActiveWorkBook.Close(false, EmptyParam, EmptyParam, LCID);
    Quit;

    finally
    // Visible[LCID] := false;

    end;
    end;
  }

end;

procedure TfrmRazaoGerencial.spAlteraClick(Sender: TObject);
var
  i: integer;
  tfiltro: string;
  tsetor2, tcentro2, tquadra2, tnum2, tcodser2: string;
  velhoCursor: TCursor;
  totvalor, totquant: double;
begin

  if (not pesquisaAtiva) then
    exit;
  if (adoTabela = nil) then
    exit;
  tfiltro := PegFiltros();
  adoTabela.Filter := '';
  adoTabela.Filtered := false;

  if (tfiltro <> '') then
  begin
    try
      adoTabela.Filter := tfiltro;
      adoTabela.Filtered := true;
    finally

    end;
  end;

  if (cbTabelas.ItemIndex = 3) or (cbTabelas.ItemIndex = 1) then
  begin
    MonteGrids(true);
  end
  else
    MonteGrids(false);

  oFiltro.DbGrid := DBGrid1;

  oFiltro.DbGrid.DataSource := dsTabela;
  if cbTotalizaFiltro.Checked then
  begin
    oFiltro.sbTotal := sbTotais;
    sbTotais.Visible := true;
  end
  else
  begin
    oFiltro.sbTotal := sbTotais;
    sbTotais.Visible := false;
  end;

  oFiltro.ConfigureDBGrid;

  if (cbTabelas.ItemIndex = 3) then
  begin
    DBGrid1.Columns[DBGrid1.Columns.Count - 1].Title.Caption := 'Quant';
  end
  else if (cbTabelas.ItemIndex = 1) then
  begin
    DBGrid1.Columns[DBGrid1.Columns.Count - 1].Title.Caption := 'Diarias';
  end;

  DBGrid1.Visible := false;

  if (Screen.Cursor = crHourGlass) then
    Screen.Cursor := crDefault;

  velhoCursor := Screen.Cursor;

  Screen.Cursor := crHourGlass;
  if cbTotalizaFiltro.Checked then
  begin
    totvalor := 0;
    totquant := 0;
    with oFiltro do
    begin
      if oTable.RecordCount > 0 then
      begin
        oTable.First;
        with oTable do
          while not Eof do
          begin
            totvalor := totvalor + fieldbyName('VALOR').AsFloat;
            if (cbTabelas.ItemIndex = 3) or (cbTabelas.ItemIndex = 1) then
              totquant := totquant + fieldbyName('QUANT').AsFloat;
            next;
          end;
        oTable.First;
      end;
    end;
    oFiltro.Campos.Total[8] := totvalor;
    if (cbTabelas.ItemIndex = 3) or (cbTabelas.ItemIndex = 1) then
      oFiltro.Campos.Total[9] := totquant;

  end;
  Screen.Cursor := crDefault;
  DBGrid1.Visible := true;
  adoTabela.EnableControls;

  if cbTotalizaFiltro.Checked then
    oFiltro.ColocaTotal;

end;

end.
