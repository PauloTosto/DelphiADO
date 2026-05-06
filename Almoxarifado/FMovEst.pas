unit FMovEst;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Db, ExtCtrls, StdCtrls, DBCtrls, Grids, DBGrids,
  ComCtrls, ToolWin, Menus, ImgList, DBActns, ActnList,
  funcoes_hist, UFUNCOES, ADODB, // Ntable1,DBTables,funcoes,

  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
  funcoes_estoque, StdActns, Clipbrd, funcoes_server, funcoes_conversao,
  System.Actions, System.ImageList;

type
  TFrmMovEst = class(TFrmPadrao1)
    DataSource1: TDataSource;
    ImageList2: TImageList;
    MainMenu1: TMainMenu;
    MenuItem1: TMenuItem;
    MenuItem2: TMenuItem;
    MenuItem3: TMenuItem;
    MenuItem4: TMenuItem;
    MenuItem5: TMenuItem;
    MenuItem6: TMenuItem;
    MenuItem7: TMenuItem;
    MenuItem8: TMenuItem;
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    GroupBox3: TGroupBox;
    DBCBQuadras: TDBComboBox;
    GbMestre: TGroupBox;
    DBGMestre: TDBGrid;
    PnEditar: TPanel;
    DataSource2: TDataSource;
    DBCBSetores: TDBComboBox;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    DBCBItemsMat: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    DBCBModelo: TDBComboBox;
    DBCbServicos: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ToolButton15: TToolButton;
    ToolButton16: TToolButton;
    EditCopy1: TEditCopy;
    EditPaste1: TEditPaste;
    Memo1: TMemo;
    DBGMovEst: TDBGrid;
    PopupMenu1: TPopupMenu;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure Valide_Periodo(Sender: TField);
    procedure tblCoopCodCodSetText(Sender: TField; const Text: String);
    procedure pgGeralEnter(Sender: TObject);

    PROCEDURE Valide_Valor(Sender: TField);
    procedure DBCbEnterMexido(Sender: TObject);
    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);
    procedure DBCBGlebasChange(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure GbMestreEnter(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);

    // esse procedimento locados no editPanel (monteEdits()) faz com que desarme os TDBCOMBOBOX para receber as novas ediçoes(setembro 2012)
    procedure OnConfirmaEdit(Sender: TObject);
    procedure EditCopy1Execute(Sender: TObject);
    procedure EditCopy1Update(Sender: TObject);
    procedure EditPaste1Execute(Sender: TObject);
    procedure EditPaste1Update(Sender: TObject);
    procedure PopupMenu1Popup(Sender: TObject);

  private
    procedure MonteEdits;

    procedure tblMovEstCodSetText(Sender: TField; const Text: String);
    procedure tblMovEstDepositoSetText(Sender: TField; const Text: String);
    procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblModeloCodSetText(Sender: TField; const Text: String);
    procedure tblSetorSetText(Sender: TField; const Text: String);
    procedure tblGlebaSetText(Sender: TField; const Text: String);
    procedure tblQuadraSetText(Sender: TField; const Text: String);
    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);
    procedure Valide_Quadra(Sender: TField);

    { Private declarations }
  public
    { Public declarations }
    EditeMestre, EditeMovEst: TArmeEdicao;
    Recomece: Boolean;
   // ListaMateriaisDeposito: TStringList;
    procedure Preencha_DBCBMAteriais();

  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
  end;

  // número dos campos pela ordem que aparece no dbgrid ( definido no Filtro pra q as somas antecipdas tenham efeito )
const
  // mestre
  Setor_CadEst = 0;
  // Gleba_CadEst = 1;
  // Modelo_CadEst = 2;
  // Servico_CadEst = 3;
  Deposito_CadEst = 1;

  // MovEst
  Data_MovEst = 0;
  Gleba_CadEst = 1;
  quadra_MovEst = 2;
  Modelo_CadEst = 3;
  Servico_CadEst = 4;

  Cod_movEst = 5;
  Unid_movEst = 6;
  Quant_MovEst = 7;

  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;

var
  FrmMovEst: TFrmMovEst;

implementation

uses u_dmAdoFinan, FFiltroEstMov; // , DmTrabalho,U_DMADO;

{$R *.DFM}

procedure TFrmMovEst.FormCreate(Sender: TObject);
var
  ind1, colunas, linhas: integer;
  ponto: Tpoint;
  objguarde: TObjDoc;
  campo: TField;
begin

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeMovEst := TArmeEdicao.Create(self, DBGMovEst);

  with FrmFiltroEstMov.oCadEst do
  begin
    DBGrid := DBGMestre;

  end;

  with FrmFiltroEstMov.ado_oEstMov do
  begin
    DBGrid := DBGMovEst;

  end;

  Recomece := true;

  // preenche modelo
  dmadofinan.AtualQuery('MODELO');
  with dmadofinan.QrModelo do
  begin
    // if active = false then active := true;
    First;
    DBCBModelo.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := fieldbyName('NUM').asString;
      DBCBModelo.Items.AddObject(fieldbyName('Descricao').asString, objguarde);
      next;
    end;
    // Active := false;
  end;

  with DBCbServicos do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.DsMovEst;
    DataField := 'CODSER';
    CharCase := ecuppercase;
    Field.onSetText := tblServicoCodSerSetText;
    onEnter := DBCbServicosEnter;
    // verifica necessidade de recarregar ITems pela alteraçOes no modelo

  end;

  with DBCBModelo do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.DsMovEst;
    DataField := 'NUM_MOD';
    CharCase := ecuppercase;
    onChange := DBcbModeloChange;
    Field.onSetText := tblModeloCodSetText;
    onEnter := DBCbEnterMexido;
  end;

  with DBCBSetores do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.dsCadEst;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onSetText := tblSetorSetText;
    onChange := DBCBSetoresChange;
    // onEnter :=  DBCbEnterMexido;
  end;

  PreenchaServer_CbSetores(TCustomCOmboBox(DBCBSetores)); // funcoes_prev

  with DBCBGlebas do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.DsMovEst;
    DataField := 'Gleba';
    CharCase := ecuppercase;
    Field.onSetText := tblGlebaSetText;
    onEnter := DBCBGlebasEnter;
    // onChange := DBCBGLebasChange;

  end;

  with DBCBQuadras do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.DsMovEst;
    DataField := 'QuaDRA';
    CharCase := ecuppercase;
    Field.onSetText := tblQuadraSetText;
    onEnter := DBCBQuadrasEnter;
  end;

  with DBCBItemsMat do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.DsMovEst;
    DataField := 'COD';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstCodSetText;
  end;

 { dmadofinan.AtualQuery('CADEST');
  with dmadofinan.qrCadMat do
  begin
    // if active = false then active := true;
    filtered := false;
    First;
    DBCBItemsMat.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := fieldbyName('COD').asString;
      DBCBItemsMat.Items.AddObject(fieldbyName('DESCR').asString, objguarde);
      next;
    end;
    // Active := false;
  end;
  }

  with DBCBDeposito do
  begin
    Sorted := true;
    DataSource := FrmFiltroEstMov.dsCadEst;
    DataField := 'DEPOSITO';
    CharCase := ecuppercase;
    Field.onSetText := tblMovEstDepositoSetText;
    // onEnter :=  DBCbEnterMexido;
  end;
  dmadofinan.AtualQuery('ARMAZEM');
  with dmadofinan.QrDeposito do
  begin
    // if active = false then active := true;
    First;
    DBCBDeposito.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := fieldbyName('COD').asString;
      DBCBDeposito.Items.AddObject(fieldbyName('COD').asString, objguarde);
      next;
    end;
    // Active := false;
  end;

  ClipBoard.Clear();
  ClipBoard.CleanupInstance();
  ClipBoard.Close;
  inherited;

end;

procedure TFrmMovEst.FormActivate(Sender: TObject);
begin

  if Recomece = true then
  begin
    // por ter deletado a tabprov 'e necessario repetir
    with DBCbServicos do
    begin
      DataSource := FrmFiltroEstMov.DsMovEst;
      DataField := 'CODSER';
      Field.onSetText := tblServicoCodSerSetText;
    end;

    with DBCBModelo do
    begin
      DataSource := FrmFiltroEstMov.DsMovEst;
      DataField := 'NUM_MOD';
      Field.onSetText := tblModeloCodSetText;
    end;

    with DBCBSetores do
    begin

      DataSource := FrmFiltroEstMov.dsCadEst;
      DataField := 'SETOR';
      Field.onSetText := tblSetorSetText;

    end;

    with DBCBGlebas do
    begin
      DataSource := FrmFiltroEstMov.DsMovEst;
      DataField := 'Gleba';
      Field.onSetText := tblGlebaSetText;
    end;
    with DBCBDeposito do
    begin
      DataSource := FrmFiltroEstMov.dsCadEst;
      DataField := 'DEPOSITO';
      Field.onSetText := tblMovEstDepositoSetText;
    end;

    pgGeral.Visible := false;
    with FrmFiltroEstMov do
    begin

      oCadEst.DBGrid.DataSource := FrmFiltroEstMov.dsCadEst;
      DBGMestre.DataSource := FrmFiltroEstMov.dsCadEst;

      ado_oEstMov.DBGrid.DataSource := FrmFiltroEstMov.DsMovEst;
      DBGMovEst.DataSource := FrmFiltroEstMov.DsMovEst;

      dsDados := FrmFiltroEstMov.dsCadEst;

      oCadEst.ConfigureDBGrid;
      ado_oEstMov.ConfigureDBGrid;

      with DBGMestre do
      begin
        Left := ((DBGMestre.parent.width - width) div 2) - 1;
      end;

      with DBGMovEst do
      begin
        Left := ((DBGMovEst.parent.width - width) div 2) - 1;
      end;

      oCadEst.Otable.First;
      oCadEst.DBGrid.Refresh;
      oCadEst.Otable.First;

      with ado_oEstMov do
      begin
        Otable.First;
        DBGrid.Refresh;
        // ColocaTotal;
      end;
      with ado_oEstMov.Otable do
      begin
        with fieldbyName('QUANT') as TBCDField do // TFloatField do
        begin
          EditFormat := '#,###,##0.000';
          DisplayFormat := '#,###,##0.000';
          onvalidate := Valide_Valor;
        end;
        with fieldbyName('QUADRA') as TStringField do
          EditMask := '999;1; ';
      end;

    end;

    MonteEdits;

    with EditeMestre do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;

      // OnAposConfirme :=OnConfirmaEdit;
    end;
    EditeMestre.Combo_Estilo := 'C';
    with EditeMovEst do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
      Combo_Estilo := 'C';
      // OnAposConfirme :=OnConfirmaEdit;
    end;

    // Recomece := false;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;
    // FrmFiltroEstMov.oCadEst.DbGrid.SetFocus;
    EditeDados := EditeMestre;
    Recomece := false;

  end;

end;

procedure TFrmMovEst.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    abort;
  inherited;

end;

procedure TFrmMovEst.SairUpdate(Sender: TObject);

begin

  if dsDados.DataSet <> nil then
  begin
    if (dsDados.DataSet.state in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmMovEst.ConsultaExecute(Sender: TObject);
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    exit;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;
  FrmFiltroEstMov.Show;

end;

procedure TFrmMovEst.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmMovEst.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmMovEst.FormDestroy(Sender: TObject);
begin
  inherited;
  EditeMestre.Free;
  EditeMovEst.Free;
end;

procedure TFrmMovEst.MonteEdits;
begin
  DBCBModelo.Field.onvalidate := Valide_Modelo;
  DBCbServicos.Field.onvalidate := Valide_Servico;
  DBCBSetores.Field.onvalidate := Valide_Setor;
  DBCBGlebas.Field.onvalidate := Valide_Gleba;
  DBCBQuadras.Field.onvalidate := Valide_Quadra;

  with EditeMestre do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[Setor_CadEst].Title.caption;
    OEdite[Count - 1, 0] := DBCBSetores;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMestre.Columns[Deposito_CadEst].Title.caption;
    OEdite[Count - 1, 0] := DBCBDeposito;
  end;

  with EditeMovEst do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := DBGMovEst.Columns[Data_MovEst].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMovEst.Columns[Data_MovEst]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGMovEst.Columns[Gleba_CadEst].Title.caption;
    OEdite[Count - 1, 0] := DBCBGlebas;

    Cabecalho[Count - 1, 1] := DBGMovEst.Columns[quadra_MovEst].Title.caption;
    OEdite[Count - 1, 1] := DBCBQuadras;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMovEst.Columns[Modelo_CadEst].Title.caption;
    OEdite[Count - 1, 0] := DBCBModelo;

    Cabecalho[Count - 1, 1] := DBGMovEst.Columns[Servico_CadEst].Title.caption;
    OEdite[Count - 1, 1] := DBCbServicos;

    Add('');

    Add('');
    Cabecalho[Count - 1, 0] := DBGMovEst.Columns[Cod_movEst].Title.caption;
    OEdite[Count - 1, 0] := DBCBItemsMat;

    Cabecalho[Count - 1, 1] := DBGMovEst.Columns[Quant_MovEst].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMovEst.Columns[Quant_MovEst]);

    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      width := width + (2 * 6);
    end;

  end;
  EditeMestre.ArmeEdicao;
  EditeMovEst.ArmeEdicao;
end;

procedure TFrmMovEst.Valide_Periodo(Sender: TField);
begin
  with Sender as TDateTimeField do
  begin
    if (DataSet.state in [dsInsert, dsEdit]) and
      not((value >= FrmFiltroEstMov.DtData1.Date) and
      (value <= FrmFiltroEstMov.Dtdata2.Date)) then
    begin
      raise EInvalidOp.CreateFmt('Data Fora do Periodo Selecionado', []);
    end;
  end;

end;

procedure TFrmMovEst.tblCoopCodCodSetText(Sender: TField; const Text: String);
begin
  try
    (Sender as TStringField).value := ConvertaStr(Text, 4);
  except
    raise;
  end;
end;

procedure TFrmMovEst.pgGeralEnter(Sender: TObject);
begin
  DBGMovEst.setFocus;
  EditeDados := EditeMovEst;
  dsDados := FrmFiltroEstMov.DsMovEst;
  PreenchaServer_CbCentro(TCustomCOmboBox(DBCBGlebas),
    (FrmFiltroEstMov.dsCadEst.DataSet as TCustomADODataSet).fieldbyName('SETOR')
    .asString);
  Preencha_DBCBMAteriais();
  // dmadofinan.AtualQuery('CADEST');
  //with dmadofinan.qrCadMat do

end;

procedure TFrmMovEst.Preencha_DBCBMAteriais;
var
objguarde : TObjDoc;

begin
//
  with frmfiltroestmov.AdoSaldoDeposito do
  begin
    filtered := false;
    filter := '(DEPOSITO = '+QuotedStr(FrmFiltroEstMov.dsCadEst.DataSet.fieldbyName('DEPOSITO').asString)+ ') ' +
              ' AND (TOTQUANT <> 0) ';
    filtered := true;
    Sort := 'DESCRICAO';
    First;
    DBCBItemsMat.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := fieldbyName('COD').asString;
      objguarde.tprod :=  '['+trim(floattostrf(fieldbyName('TOTQUANT').asFloat,ffNumber,12,3))+']';//+'('+fieldbyName('UNID').asString+')';
      DBCBItemsMat.Items.AddObject(trim(fieldbyName('DESCRICAO').asString) , objguarde);
      next;
    end;
    filtered := false;
  end;

end;



procedure TFrmMovEst.PopupMenu1Popup(Sender: TObject);
var
filtro:string;
tdep , tcod : string;
begin
  inherited;

  if (dbcbItemsMat.ItemIndex < 0) then
  begin
    tcod :=DBGMovEst.DataSource.DataSet.FieldByName('COD').AsString;
  end
  else
    tcod := TobjDoc(dbcbItemsMat.Items.Objects[dbcbItemsMat.ItemIndex]).tDoc;
  tdep := FrmFiltroEstMov.dsCadEst.DataSet.fieldbyName('DEPOSITO').asString;
    filtro :=  '(DEPOSITO = '+QuotedStr(tdep)+ ') '
    + ' AND ' + '(COD = ' + QuotedStr(tcod) + ') ';
    FrmFiltroEstMov.AdoSaldoDeposito.Filter := filtro;
    try
    FrmFiltroEstMov.AdoSaldoDeposito.filtered := true;
     if FrmFiltroEstMov.AdoSaldoDeposito.RecordCount > 0  then
      ShowMessage('Quant: '+trim(floattostrf(FrmFiltroEstMov.AdoSaldoDeposito.fieldByName('TotQuant').asFloat,ffNumber,12,3))
        +' ' + LowerCase(FrmFiltroEstMov.AdoSaldoDeposito.fieldByName('Unid').asString));
    finally
       FrmFiltroEstMov.AdoSaldoDeposito.filtered := false;
    end;
end;






procedure TFrmMovEst.DBcbModeloChange(Sender: TObject);
begin
  DBCbServicos.Items.Clear;
  DBCbServicos.Text := '';
end;

procedure TFrmMovEst.DBCbServicosEnter(Sender: TObject);
var
  objguarde: TObjDoc;
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  with Sender as TDBComboBox do
  begin
    dmadofinan.AtualQuery('SERVICOMODELO');
    with dmadofinan.QrServicoModelo do
    begin
      First;
      while not eof do
      begin
        if (fieldbyName('NUM').asString <> DBCBModelo.Field.asString) then
        begin
          next;
          continue;
        end;
        objguarde := TObjDoc.Create;
        // objGuarde.tnum := dmAdoFinan.oDetalheCentro.otable.FieldbyName('NUM_MOD').asString;
        objguarde.tDoc := fieldbyName('CodServ').asString;
        Items.AddObject(fieldbyName('DescServ').asString, objguarde);
        next;
      end;
    end;
  end;
end;

procedure TFrmMovEst.DBCBSetoresChange(Sender: TObject);
begin
  // DBCBGlebas.Clear;
  // DBCBGlebas.Text := '';
  // DBCBQuadras.Items.clear;
  // DBCBQuadras.text := '';
end;

procedure TFrmMovEst.DBCBGlebasEnter(Sender: TObject);
begin
  // with Sender as TDBComboBox do if (Items.Count > 0) then EXIT;
  // if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;
  // Preencha_CbCentro(TCustomComboBox(Sender),TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);
end;


procedure TFrmMovEst.DBCBGlebasChange(Sender: TObject);
begin
  DBCBQuadras.Items.Clear;
  DBCBQuadras.Text := '';
end;

procedure TFrmMovEst.DBCBQuadrasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebas, Copy(DBCBGlebas.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  // Preencha_CbCentro(TCustomComboBox(Sender),TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc);

  PreenchaServer_CbQuadra(TCustomCOmboBox(Sender),
    TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc);

end;

procedure TFrmMovEst.tblMovEstCodSetText(Sender: TField; const Text: String);
begin
  if DBCBItemsMat.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBItemsMat.Items.Objects[DBCBItemsMat.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmMovEst.tblMovEstDepositoSetText(Sender: TField;
  const Text: String);
begin
  if DBCBDeposito.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBDeposito.Items.Objects[DBCBDeposito.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmMovEst.tblServicoCodSerSetText(Sender: TField;
  const Text: String);
begin
  if DBCbServicos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbServicos.Items.Objects[DBCbServicos.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmMovEst.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if DBCBModelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBModelo.Items.Objects[DBCBModelo.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmMovEst.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := Copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmMovEst.tblGlebaSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := Copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmMovEst.tblQuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := Copy(Text, 1, TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmMovEst.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCBModelo.Text = '') then
      exit;
    if DBCBModelo.Items.IndexOf(DBCBModelo.Text) = -1 then
      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;

end;

procedure TFrmMovEst.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCbServicos.Text = '') then
      exit;
    if DBCbServicos.Items.IndexOf(DBCbServicos.Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;

end;

procedure TFrmMovEst.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBSetores.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBSetores), Text) = -1 then
      raise ERangeError.CreateFmt('Setor Invalido', []);
  end;
end;

procedure TFrmMovEst.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebas.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc) then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBGlebas), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TFrmMovEst.Valide_Quadra(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBQuadras.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBQuadras.Items.Objects[DBCBQuadras.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomCOmboBox(DBCBQuadras), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

procedure TFrmMovEst.GbMestreEnter(Sender: TObject);
begin
  inherited;
  EditeDados := EditeMestre;
  dsDados := FrmFiltroEstMov.dsCadEst;
  DBGMestre.setFocus;
end;

procedure TFrmMovEst.DataSetDelete1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) then
    if (dsDados.DataSet is TCustomADODataSet) and
      (Copy(uppercase((dsDados.DataSet as TCustomADODataSet).name), 1, 7)
      = 'TABPROV') then
    begin
      (Sender as TAction).enabled := false;
    end
    else
      inherited;
end;

procedure TFrmMovEst.DataSetEdit1Update(Sender: TObject);
begin

  if (dsDados <> nil) and (dsDados.DataSet <> nil) then
    if (dsDados.DataSet is TCustomADODataSet) and
      (Copy(uppercase((dsDados.DataSet as TCustomADODataSet).name), 1, 7)
      = 'TABPROV') then

    begin

      if (not FrmFiltroEstMov.ado_oEstMov.Otable.eof) then
        (Sender as TAction).enabled := false;
    end
    else
      inherited;
end;

procedure TFrmMovEst.Valide_Valor(Sender: TField);
var
  tcod, tdeposito: string;
  objdepsdo: TDepositosdo;
  i: integer;
  tvalor: Double;
  filtro: string;
begin
  with Sender as TBCDField do // TFloatField do
    tvalor := value;
  if (tvalor = 0) then
    exit;
  with Sender as TField do
  begin
    if (DBCBItemsMat.Text = '') then
      raise ERangeError.CreateFmt('Ponha material', []);
    tdeposito := (DataSet as TCustomADODataSet).fieldbyName('DEPOSITO')
      .asString;
    /// / = 'TabSai' then

    tcod := TObjDoc(DBCBItemsMat.Items.Objects
      [DBCBItemsMat.Items.IndexOf(DBCBItemsMat.Text)]).tDoc;
    with Sender as TBCDField do // TFloatField do
      tvalor := value;

    filtro := '(DEPOSITO = ' + QuotedStr((DataSet as TCustomADODataSet)
      .fieldbyName('DEPOSITO').asString) + ') AND ' + '(COD = ' +
      QuotedStr((DataSet as TCustomADODataSet).fieldbyName('COD')
      .asString) + ') ';
    FrmFiltroEstMov.AdoSaldoDeposito.Filter := filtro;
    try
    FrmFiltroEstMov.AdoSaldoDeposito.filtered := true;
    if FrmFiltroEstMov.AdoSaldoDeposito.RecordCount > 0 then
    begin
      if (tvalor > FrmFiltroEstMov.AdoSaldoDeposito.fieldbyName('TOTQUANT')
        .asFloat) then
        raise ERangeError.CreateFmt('Saldo Insuficiente:' +
          floattostr(ptround(FrmFiltroEstMov.AdoSaldoDeposito.fieldbyName
          ('TOTQUANT').asFloat, 3)), []);
    end
    else
      raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito', []);
    finally
      FrmFiltroEstMov.AdoSaldoDeposito.filtered := false;
    end;
    { i := frmFiltroEstmov.ListaDepositoSdo.IndexOf(tdeposito+tcod);
      if (i = -1) then
      raise ERangeError.CreateFmt('Não Existe Saldo neste Deposito',[]);
      with Sender as TBCDField do //TFloatField do
      tvalor := value;
      objdepsdo := TDepositosdo(frmFiltroEstmov.ListaDepositosdo.Objects[i]);
      if (objdepsdo.Saldo < tvalor) then
      raise ERangeError.CreateFmt('Saldo Insuficiente:'+floattostr(ptround(objdepsdo.Saldo,2)),[]);
      if (text = '')  then
      begin
      raise ERangeError.CreateFmt('Valor ',[]);
      end; }
  end;
end;

procedure TFrmMovEst.DBCbEnterMexido(Sender: TObject);
var
  i: integer;
begin
  with Sender as TDBComboBox do
  begin
    // i := ItemIndex;
    // ItemIndex := -1;

  end;
end;

procedure TFrmMovEst.OnConfirmaEdit(Sender: TObject);
var
  i, j: integer;
  E_Panel: TPanel;
begin
  { if MessageDlg('Confirma Edição?',mtConfirmation,[mbYes,mbNo],0) <> mrNo then
    begin

    if tvProgramas.Selected.Level <> 1 then exit;

    objInss := TObjInss.Create;
    objinss.data := dtData1.Date;

    tvProgramas.Items.AddChildObject(tvProgramas.Selected,formatDAteTime('mm/yyyy',objinss.data),
    objinss);
    end;
  }

  with Sender as TEditPanel do
  begin
    if (ControlCount < 1) then
      exit;

    if (Controls[0] is TPanel) then
      E_Panel := TPanel(Controls[0])
    else
      exit;

  end;
  with E_Panel do
  begin
    for i := 0 to E_Panel.ControlCount - 1 do

      if (Controls[i] is TwinControl) then
      begin
        if (Controls[i] as TwinControl) is TDBComboBox then
        begin
          with Controls[i] as TDBComboBox do
          begin
            // i := ItemIndex;
            ItemIndex := -1;
          end;
        end;

      end;
  end;
  { with sender as TDBCOmboBox do
    begin
    i := ItemIndex;
    ItemIndex := -1;
    // ItemIndex := i;
    //Items.Move(ItemIndex,Items.Count-1);
    //Items.Move(ItemIndex,i);
    end; }
end;

procedure TFrmMovEst.EditCopy1Execute(Sender: TObject);

var
  MeuClip: TClipBoard;
  i, j: integer;
  linha, coluna: integer;

begin
  MeuClip := ClipBoard;

  MeuClip.Open;
  MeuClip.Clear;
  Memo1.Clear;
  if (dsDados <> nil) and
    (uppercase((dsDados.DataSet as TCustomADODataSet).name) = 'ADOQRMOVEST')
  then
  Begin
    with DBGMovEst.DataSource.DataSet do
      for i := 0 to DBGMovEst.SelectedRows.Count - 1 do
      begin
        GotoBookmark(DBGMovEst.SelectedRows.Items[i]);
        Memo1.Lines.Add('');
        for j := 0 to DBGMovEst.Columns.Count - 2 do
        begin
          if (j = 6) then
            continue;
          Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i] + DBGMovEst.Columns
            [j].Field.asString + '|';
        end;
      end;
  end;
  MeuClip.SetComponent(Memo1);

  MeuClip.Close;

end;

procedure TFrmMovEst.EditCopy1Update(Sender: TObject);
begin

  if (dsDados <> nil) and
    (Copy(uppercase((dsDados.DataSet as TCustomADODataSet).name), 1, 7)
    = 'TABPROV') then
  begin
    (Sender as TAction).enabled := false;
  end
  else
  begin
    if (dsDados <> nil) and
      (uppercase((dsDados.DataSet as TCustomADODataSet).name) = 'ADOQRMOVEST')
      and (DBGMovEst.SelectedRows.Count > 0) then
      (Sender as TAction).enabled := true
    else
      (Sender as TAction).enabled := false;

  end;

end;

procedure TFrmMovEst.EditPaste1Execute(Sender: TObject);
  function RetireString(campo: string): TStringList;
  var
    ind, i: integer;
    subcampo: string;
  begin
    result := TStringList.Create;
    subcampo := '';
    for i := 1 to length(campo) do
    begin
      if campo[i] = '|' then
      begin
        result.Add(subcampo);
        subcampo := '';
      end
      else
        subcampo := subcampo + campo[i];
    end;
  end;

var
  MeuClip: TClipBoard;
  i: integer;
  oMemo: TMemo;
  ocampos: TStringList;
  bmark: System.TArray<System.Byte>;
begin
  MeuClip := ClipBoard;
  MeuClip.Open;
  oMemo := MeuClip.GetComponent(self, Memo1.parent) as TMemo;
  try
    FrmFiltroEstMov.ado_oEstMov.Otable.Last;
    bmark := FrmFiltroEstMov.ado_oEstMov.Otable.GetBookmark();

    FrmFiltroEstMov.ado_oEstMov.Otable.BeforePost := nil;

    for i := 0 to oMemo.Lines.Count - 1 do
    begin
      ocampos := RetireString(oMemo.Lines.Strings[i]);
      if (dsDados <> nil) and
        (uppercase((dsDados.DataSet as TCustomADODataSet).name) = 'ADOQRMOVEST')
      then
      begin
        with FrmFiltroEstMov.ado_oEstMov.Otable do
        begin
          fieldbyName('GLEBA').onvalidate := nil;
          fieldbyName('QUADRA').onvalidate := nil;
          fieldbyName('NUM_MOD').onvalidate := nil;
          fieldbyName('CODSER').onvalidate := nil;
          fieldbyName('QUANT').onvalidate := nil;
          fieldbyName('COD').onvalidate := nil;

          Append;

          fieldbyName('DATA').AsDateTime := strtodate(ocampos.Strings[0]);

          fieldbyName('GLEBA').asString := ocampos.Strings[1];
          fieldbyName('QUADRA').asString := ocampos.Strings[2];
          fieldbyName('NUM_MOD').asString := ocampos.Strings[3];
          fieldbyName('CODSER').asString := ocampos.Strings[4];
          fieldbyName('COD').asString := ocampos.Strings[5];

          fieldbyName('QUANT').asFloat := 0;

          fieldbyName('NUM_MOD').onvalidate := Valide_Modelo;
          fieldbyName('CODSER').onvalidate := Valide_Servico;
          fieldbyName('GLEBA').onvalidate := Valide_Gleba;
          fieldbyName('QUADRA').onvalidate := Valide_Quadra;
          fieldbyName('QUANT').onvalidate := Valide_Valor;
        end;
      end;

    end;
    FrmFiltroEstMov.ado_oEstMov.Otable.GotoBookmark(bmark);
  finally
    FrmFiltroEstMov.ado_oEstMov.Otable.BeforePost :=
      FrmFiltroEstMov.tblEstMOvBeforePost;
  end;
  MeuClip.Clear();
  MeuClip.Close;
end;

procedure TFrmMovEst.EditPaste1Update(Sender: TObject);
var
  MeuClip: TClipBoard;
begin

  if (dsDados <> nil) and
    (Copy(uppercase((dsDados.DataSet as TCustomADODataSet).name), 1, 7)
    = 'TABPROV') then
  begin
    (Sender as TAction).enabled := false;
  end
  else
  begin
    if (dsDados <> nil) and
      (uppercase((dsDados.DataSet as TCustomADODataSet).name) = 'ADOQRMOVEST')
    then
    begin
      MeuClip := ClipBoard;
      if MeuClip.HasFormat(CF_COMPONENT) then
        (Sender as TAction).enabled := true
      else
        (Sender as TAction).enabled := false;
    end;
  end;
end;

end.
