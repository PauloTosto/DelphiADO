unit FNewProd_Rel;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, Grids,
  DBGrids, StdCtrls, ComCtrls, ToolWin,
  funcoes_hist, UFUNCOES, funcoes_server, funcoes_uti,
  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
   Eventos_produto_Rel, ExcelXP,
  DBCtrls, ADODB, System.Actions, Eventos_SetGet_text, class_configura_adotable,
  faltereLoteProduto, fFiltroNewProd, funcoes_excel,fFrmCacauCortes,activex,
  System.ImageList;
// ,dbfuncoes;         // funcoes,

type

 TThreadAtividade = class(TThread)

    FEncapsulaProduto: TProdutoRel;
    _OForm : TForm;
    protected
      procedure Execute; override;
      procedure RetornaForm;
    public
       Terminou : Boolean;
      // const oSqlConnection:TSqlConnection;
      constructor create(CreateSuspended: boolean;
          oForm : TForm;
         oEncapsulaProduto:TProdutoRel);

  end;



  TFrmNewProd_Rel = class(TForm)
    ToolBar1: TToolBar;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    ToolButton13: TToolButton;
    GbMestre: TGroupBox;
    DBGMestre: TDBGrid;
    sbMestre: TStatusBar;
    PnEditar: TPanel;

    ToolButton1: TToolButton;
    tbRecalcula: TToolButton;
    DBCBSetores: TDBComboBox;
    SpeedButton1: TSpeedButton;
    ListBox1: TListBox;

    ToolButton14: TToolButton;
    DsDados: TDataSource;
    ImageList1: TImageList;
    ActionList1: TActionList;
    ToolButton16: TToolButton;
    actFiltro: TDataSetInsert;
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    sbRecalc: TSpeedButton;
    sbPagarGeral: TStatusBar;
    GroupBox3: TGroupBox;
    sbaprop: TStatusBar;
    DBGProdMov: TDBGrid;
    sbProdmov: TStatusBar;
    Panel1: TPanel;
    ToolButton17: TToolButton;
    actExcel: TDataSetInsert;
    SaveDialog1: TSaveDialog;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormActivate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);

    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);

    procedure pgGeralEnter(Sender: TObject);
    procedure GbMestreEnter(Sender: TObject);
    procedure tsMestreEnter(Sender: TObject);
    // procedure DBCBQuadrasEnter(Sender: TObject);
    // procedure tsRecEnter(Sender: TObject);
    // procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Muda_Data(Sender: TField);
    procedure DBGMestreEnter(Sender: TObject);

    procedure tblSetorSetText(Sender: TField; const Text: String);

    procedure DBGProdMovEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);

    procedure actFiltroUpdate(Sender: TObject);
    procedure actExcelExecute(Sender: TObject);
    procedure actExcelUpdate(Sender: TObject);
    procedure ToolButton3Click(Sender: TObject);
    procedure ToolButton5Click(Sender: TObject);

  private
    ultimosetor: string;
    ofrmFiltro: TfrmFiltroNewProd;
    ExcelApplication1: TExcelApplication;
    adoAtividade: TADODataSet;

    oThreadEnchaAtividade : TThreadAtividade;

    procedure Configure_Inicial;
    // procedure MonteEdits;
    // procedure tblQuadraSetText(Sender: TField; const Text: String);
    // procedure Valide_Quadra(Sender: TField);
    // procedure MudouQuadra(Sender: TField);
    // procedure Valide_Setor(Sender: TField);
    // procedure Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
    // tSetor: String);

  public
    { Public declarations }
    oEncapsulaProduto: TProdutoRel;

    // EditeMestre, EditeProdMov, EditeSetor: TArmeEdicao;

    // EditeDados, EditeMestreAlteraTipo: TArmeEdicao;

    // EditeEntrada, EditeAprove, EditeCatagem, EditeMofo: TArmeEdicao;

    Recomece: Boolean;
    SetorCorrente: string;

    ofrmCorteCacau : TfrmCortesCacau;

  end;




const
  // mestre
  COD_mst = 0;
  NOME_mst = 1;
  TIPO_PROD_mst = 9;

  // trabmov

  DATAE_ProdMov = 0;
  QUADRA_ProdMov = 1;
  QUANT_ProdMov = 2;

  DATA_ProdRec = 0;
  // SETOR_ProdRec = 1;
  QUANT_ProdREc = 1;
  TIPO_ProdREc = 2; // scs

  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;

  SEMANAS_ANT = 20;

var
  FrmNewProd_Rel: TFrmNewProd_Rel;

implementation

uses u_dmadofinan, ffrmtriagem_Edita ;
{$R *.DFM}

procedure TFrmNewProd_Rel.FormCreate(Sender: TObject);
var
  ind1, colunas, linhas: integer;
  ponto: Tpoint;
  objguarde: TObjDoc;
  campo: TField;
  result: integer;

begin
  ExcelApplication1 := TExcelApplication.Create(self);

  Recomece := true;
  // EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  // EditeMestreAlteraTipo := TArmeEdicao.Create(self, DBGMestre);
  // EditeProdMov := TArmeEdicao.Create(self, DBGProdMov);

  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroNewProd.Create(Application);
  // ofrmFiltro.Visible := false;
  // ofrmFiltro.FormStyle := fsNormal;
  LockWindowUpdate(0);

  oEncapsulaProduto := TProdutoRel.Create(self, ofrmFiltro, FrmNewProd_Rel,
    ofrmFiltro.cbSafra, ofrmFiltro.cbProdutos, ofrmFiltro.cbTipoProd,
    ofrmFiltro.rgEstagio, ofrmFiltro.rgDestinos);

  oEncapsulaProduto.TipoRelatorio := true;

  with FrmNewProd_Rel.oEncapsulaProduto.oPesquisa do
  begin
    Top := ofrmFiltro.Panel1.Top + ofrmFiltro.Panel1.Height + 1;
    Width := ofrmFiltro.Width - 2;
    Height := ofrmFiltro.Height - Top - 2;
  end;

  ofrmFiltro.spMonta.OnClick := oEncapsulaProduto.spMontaClick;
  ofrmFiltro.sbLimpaFiltro.OnClick := oEncapsulaProduto.sbLimpaFiltroClick;

  ultimosetor := '';
{$IFDEF MLSA }
  with DBCBSetores do
  begin
    Sorted := true;
    DataSource := oEncapsulaProduto.DsProdLote;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onsettext := tblSetorSetText;
  end;
  Preencha_CbSetores(TCustomComboBox(DBCBSetores)); // funcoes_prev

{$ENDIF}
  SetorCorrente := '';

  // EditeProdRec := TArmeEdicao.Create(self, DBGProdRec);

  with oEncapsulaProduto.oProdLote do
  begin
    DBGrid := DBGMestre;
    sbTotal := sbMestre;
  end;

  with oEncapsulaProduto.oProdMov do
  begin
    DBGrid := DBGProdMov;
    sbTotal := sbProdmov;
    sbTotal.Visible := true;
  end;

  { with oEncapsulaProduto.oProdRec do
    begin
    DBGrid := DBGProdRec;
    // sbTotal := sbCoopMov;
    end;
  }
  DsDados := nil;

{   if (oThreadEnchaAtividade = nil) then

   begin
      oThreadEnchaAtividade := TThreadAtividade.Create(true,self,oEncapsulaProduto );
   // oThreadEnchaAtividade.OnTerminate := ThreadFinished;
   //oThreadEnchaAtividade.Start;
   // oThreadEnchaAtividade.Execute;
     //Recomece := true;
     self.WindowState := wsMinimized;
     //EXIT;
   end;
 }
{    while not oThreadEnchaAtividade.Terminou do
    begin
    end;

   oThreadEnchaAtividade.Free;
   oThreadEnchaAtividade := nil;

 }

  // Recomece := true;

  { with DBCBQuadras do
    begin
    Sorted := true;
    DataSource := oEncapsulaProduto.dsProdMov;
    DataField := 'QUA';
    CharCase := ecuppercase;
    //Field.onsettext := tblQuadraSetText;
    //  Field.onChange := MudouQuadra;
    //onEnter := DBCBQuadrasEnter;
    end;

    with FrmFiltroNovoProd do
    begin
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras), '');

    end;
  }

  // cltponto

end;

// adoGeralMov.First;

const
  TIPOPROD_LOTE = 3;
  TIPOPROD_REC = 2;

procedure TFrmNewProd_Rel.FormActivate(Sender: TObject);
begin
  // recomece := false;
  if Recomece = true then
  begin
    ultimosetor := '';
    // LockWindowUpdate(Handle);
    self.pgGeral.Visible := false;
    self.GbMestre.Visible := false;
    self.PnEditar.Visible := false;
   oEncapsulaProduto.ConsulteTipoRelatorio;
   {if (oThreadEnchaAtividade = nil) then

   begin
      oThreadEnchaAtividade := TThreadAtividade.Create(true,self,oEncapsulaProduto );
   // oThreadEnchaAtividade.OnTerminate := ThreadFinished;
   //oThreadEnchaAtividade.Start;
   // oThreadEnchaAtividade.Execute;
     Recomece := true;
     self.WindowState := wsMinimized;
     EXIT;
   end;
   if oThreadEnchaAtividade.Terminou then
   begin
    oThreadEnchaAtividade.Free;
    oThreadEnchaAtividade := nil;   }
    Configure_Inicial;
    self.pgGeral.Visible := true;
    self.GbMestre.Visible := true;
    self.PnEditar.Visible := true;

  // end;

    // LockWindowUpdate(0);
    Recomece := FALSE;
  end;

end;

procedure TFrmNewProd_Rel.Configure_Inicial;
begin
  try
    // pgGeral.Visible := false;
    with oEncapsulaProduto do
    begin
      oProdLote.DBGrid.DataSource := DsProdLote;
      DBGMestre.DataSource := DsProdLote;
      oProdMov.DBGrid := DBGPRODMOV;
      oProdMov.DBGrid.DataSource := dsProdMov;
      DBGProdMov.DataSource := dsProdMov;
      oProdMov.sbTotal := sbProdMov;


      DsDados := DsProdLote;
      oProdLote.ConfigureDBGrid;

      if (CBProduto.ItemIndex <> -1) and
        (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao <> 0)
      then
      begin

        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Title.Alignment :=
          taLeftJustify;
        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Width :=
          (oProdLote.Campos.tamanho[TIPOPROD_LOTE] * 6);
        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Alignment := taLeftJustify;

      end;

      oProdMov.ConfigureDBGrid;

      with DBGMestre do
      begin
        Left := ((DBGMestre.parent.Width - Width) div 2) - 1;
      end;

      with DBGProdMov do
      begin
        Left := ((DBGProdMov.parent.Width - Width) div 2) - 1;
      end;

      oProdLote.Otable.First;
      oProdLote.DBGrid.Refresh;
      oProdLote.Otable.First;

      with oProdMov do
      begin
        Otable.First;
        DBGrid.Refresh;
        ColocaTotal;
      end;

      with oProdMov.Otable do
      begin
        with FieldByName('NQUANT') as TBCDField do
        begin
          EditFormat := '###,##0.00';
          DisplayFormat := '###,##0.00';
        end;
        with FieldByName('QUANT') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldByName('HEFETIVAS') as TBCDField do
        begin
          EditFormat := '###,##0.0';
          DisplayFormat := '###,##0.0';
        end;

        with FieldByName('QUANT_FR') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldByName('QUANT_PA') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldByName('QUANT_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldByName('QUANT_PA_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldByName('QUA') as TStringField do
          EditMask := '999;1; ';
      end;
      oProdLote.ColocaTotal;
    end;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;

  except
  end;
end;

procedure TFrmNewProd_Rel.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    abort;
  if (ofrmFiltro <> nil) then
    ofrmFiltro.Close;

  Action := caFree;
end;

{ procedure TFrmNewProd_Rel.Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
  tSetor: String);
  var
  guarde: TObjDoc;
  // adoquadras : TAdoDataSet;
  begin
  if (ultimosetor = tSetor) then
  exit;
  // adoquadras := TAdoDataSet.Create(nil);
  DmAdoFinan.AtualQuery('QUADRAS');
  // adoquadras.Recordset := RetornaFiltroAdo('SETOR = '''+tsetor+'''',dmadofinan.QrQuadras);
  with CbQuadra do
  begin
  Items.Clear;
  DmAdoFinan.qrQuadras.Filter := 'SETOR = ''' + tSetor + '''';
  DmAdoFinan.qrQuadras.Filtered := true;

  with DmAdoFinan.qrQuadras do
  begin
  First;
  while (not Eof) do
  begin
  if (FieldByName('FIM').AsDateTime > strtodate('01/01/1900')) then
  begin
  next;
  continue;
  end;
  guarde := TObjDoc.Create;
  guarde.tDoc := FieldByName('QUA').asString;
  Items.AddObject(FieldByName('QUA').asString, guarde);
  next;
  end;
  Filtered := false;
  end;
  end;

  end;
}
procedure TFrmNewProd_Rel.SairUpdate(Sender: TObject);

begin

  if (DsDados <> nil) and (DsDados.DataSet <> nil) then
  begin
    if (DsDados.DataSet.state in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNewProd_Rel.actExcelExecute(Sender: TObject);
var
  tperiodo: string;
  ListaTotal: TStrings;
begin
  //
  { tperiodo := 'Periodo:' + DataExtendida(dtData1_2.Date) + '  a  ' +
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
    end; }

  // NovoGenericoExportaExcel('Relatorio Caixas Cacau ' + tsetor, tperiodo, adoTabela,
  // DBGrid1, SaveDialog1, ExcelApplication1, ListaTotal);
  ListaTotal := TStringList.Create;
  tperiodo := '';
  NovoGenericoExportaExcel('Relatorio Caixas Cacau ', tperiodo,
    oEncapsulaProduto.oProdLote.Otable, oEncapsulaProduto.oProdLote.DBGrid,
    SaveDialog1, ExcelApplication1, ListaTotal);

end;

procedure TFrmNewProd_Rel.actExcelUpdate(Sender: TObject);
begin
//  if (DsDados <> nil) then
 // begin
  //  (Sender as TAction).enabled := false
  //end
  //else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNewProd_Rel.actFiltroUpdate(Sender: TObject);
begin
  if (DsDados <> nil) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNewProd_Rel.ConsultaExecute(Sender: TObject);
var
  result: integer;
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    exit;
  result := ofrmFiltro.ShowModal;
  if (result = mrOk) then
  begin
    oEncapsulaProduto.ConsulteTipoRelatorio;
    Configure_Inicial;
  end;

end;

procedure TFrmNewProd_Rel.ConsultaUpdate(Sender: TObject);
begin
  if (DsDados <> nil) then
  begin
    (Sender as TAction).enabled := true
  end
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmNewProd_Rel.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmNewProd_Rel.FormDestroy(Sender: TObject);
begin

  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;
  oEncapsulaProduto.Destroy;
  ofrmFiltro.Destroy;

  inherited;
end;

procedure TFrmNewProd_Rel.SpeedButton1Click(Sender: TObject);
begin
  inherited;
  if ListBox1.Visible then
    ListBox1.Visible := false
  else
    ListBox1.Visible := true;
end;

procedure TFrmNewProd_Rel.Muda_Data(Sender: TField);
var

  ind: integer;
  oListaREg: TRegProd;
begin
  with oEncapsulaProduto do
  begin
    with oProdLote.Otable do
      ind := ListaLote.IndexOf(FieldByName('PROD').asString +
        FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
        FieldByName('SETOR').asString);
    if ind = -1 then
      exit;
    oListaREg := TRegProd(ListaLote.Objects[ind]);
    with Sender as TDateTimeField do
    begin
      if UpperCase(DataSet.Name) = UpperCase('TabProdMov') then
      begin
        oListaREg.mudou := true;
        if (oListaREg.transp < Value) then
        begin
          oListaREg.transp := Value;
        end;
      end
      else if UpperCase(DataSet.Name) = UpperCase('TabProdRec') then
      begin
        if (oListaREg.Apronte < Value) then
        begin
          oListaREg.Apronte := Value;
          oListaREg.mudou := true;
        end;
      end;
    end;
    ListaLote.Objects[ind] := oListaREg;
  end;

end;

procedure TFrmNewProd_Rel.pgGeralEnter(Sender: TObject);
begin
  SelectNext(Sender as TWincontrol, true, true);

end;

{
  procedure TFrmNewProd_Rel.DBCBQuadrasEnter(Sender: TObject);
  begin


  with oEncapsulaProduto do
  begin
  if (not(oProdLote.Otable.FieldByName('SETOR').isNull)) and
  (oProdLote.Otable.FieldByName('SETOR').asString <> SetorCorrente) then
  begin
  SetorCorrente := oProdLote.Otable.FieldByName('SETOR').asString;
  Preencha_CbQuadra_Setor(TCustomComboBox(Sender), SetorCorrente);
  end;
  end;

  end;

  procedure TFrmNewProd_Rel.tblQuadraSetText(Sender: TField; const Text: String);
  begin
  if Text <> '' then
  TStringField(Sender).Value := complete(trim(Text), TAM_QUADRA)
  else
  TStringField(Sender).Value := '';
  end;

  procedure TFrmNewProd_Rel.Valide_Quadra(Sender: TField);
  begin
  with Sender as TField do
  begin
  if Text = '' then
  exit;
  if (DBCBQuadras.ItemIndex <> -1) and
  (Text = TObjDoc(DBCBQuadras.Items.Objects[DBCBQuadras.ItemIndex]).tDoc)
  then
  exit;
  if Verifique_Cod(TCustomComboBox(DBCBQuadras), Text) = -1 then
  raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
  end;
}
procedure TFrmNewProd_Rel.GbMestreEnter(Sender: TObject);
begin
  inherited;
  // EditeDados := EditeMestre;
  DsDados := oEncapsulaProduto.DsProdLote;
  DBGMestre.setFocus;

end;

procedure TFrmNewProd_Rel.tsMestreEnter(Sender: TObject);
begin
  // inherited;
  DBGProdMov.setFocus;
  // dsProdMov.DataSet.FieldbyName('NQUANT').onsettext :=
  // SetEdit_AtualTotal;
  // dsProdMov.DataSet.FieldbyName('DATAE').onChange :=
  // Muda_Data;
  // EditeDados := EditeProdMov;
  DsDados := oEncapsulaProduto.dsProdMov;

end;

procedure TFrmNewProd_Rel.DBGMestreEnter(Sender: TObject);
var
  ind: integer;
begin
  inherited;

end;

{ procedure TFrmNewProd_Rel.RecalculaUpdate(Sender: TObject);
  var
  ind: integer;
  begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
  (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  // and (TobjProd(oencapsulaProduto.CBProduto.Items.Objects[oencapsulaProduto.CBProduto.ItemIndex]).Conversao <> 0) then
  begin
  with oEncapsulaProduto do
  begin
  with (DsDados.DataSet) do
  ind := ListaLote.IndexOf(FieldByName('PROD').asString +
  FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
  FieldByName('SETOR').asString);
  if (ind <> -1) and TRegProd(ListaLote.Objects[ind]).mudou then
  begin
  (Sender as TAction).enabled := false;
  AltereLote(DsDados.DataSet);
  oProdLote.Otable.Refresh;
  oProdMov.Otable.Refresh;
  sbProdmov.Visible := true;
  oProdMov.ColocaTotal;
  oProdMov.DBGrid.Refresh;
  with oProdLote do
  begin
  if (Campos.Total[Campos.IndexOf('BENEF')] <> 0) and
  (Campos.Total[Campos.IndexOf('NATURA')] <> 0) then
  Campos.Total[Campos.IndexOf('CONVERSAO')] :=
  Campos.Total[Campos.IndexOf('BENEF')] / Campos.Total
  [Campos.IndexOf('NATURA')];
  end;
  oProdLote.ColocaTotal;

  end
  else
  (Sender as TAction).enabled := false;

  end;
  end
  else
  (Sender as TAction).enabled := false;
  end;

  procedure TFrmNewProd_Rel.RecalculaExecute(Sender: TObject);
  var
  ind: integer;
  oldcursor: TCursor;
  BMark: TBytes;
  begin
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  with oEncapsulaProduto do
  begin
  if (oProdLote.Otable.RecordCount = 0) then
  begin
  Screen.Cursor := oldcursor;
  exit;
  end;
  with (DsProdLote.DataSet) do
  begin
  // oldcursor := Cursor;
  // Cursor := crHourGlass;

  BMark := GetBookmark;
  oProdMov.Otable.DisableControls;
  dsProdMov.DataSet.DisableControls;
  oProdRec.Otable.DisableControls;
  DisableControls;
  First;
  ListBox1.Clear;
  ListBox1.Visible := false;
  Lig_Mensagem := false;
  while not Eof do
  begin
  ind := ListaLote.IndexOf(FieldByName('PROD').asString +
  FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
  FieldByName('SETOR').asString);
  if ind = -1 then
  begin
  next;
  continue;
  end;
  FiltroProdMov_Recalcula(DsProdLote.DataSet);
  // Memo1.
  ListBox1.Items.Add('Safra:' + FieldByName('SAFRA').asString +
  '   Setor:' + FieldByName('SETOR').asString + '   Lote:' +
  FieldByName('LOTE').asString);
  AltereLote(DsProdLote.DataSet);
  // tblAssocCalcFields(dsProdLote.DataSet);
  next;
  end;
  ListBox1.Visible := true;
  SpeedButton1.Visible := true;
  Lig_Mensagem := true;
  // Memo1.Visible := false;
  GotoBookmark(BMark);
  FiltroProdMov(DsProdLote.DataSet);

  oProdMov.Otable.EnableControls;
  dsProdMov.DataSet.EnableControls;
  oProdRec.Otable.EnableControls;
  EnableControls;
  // Cursor := oldCursor;
  // oProdLote.oTable.refresh;
  // oProdMov.oTable.refresh;
  // oProdrec.oTable.refresh;
  sbProdmov.Visible := true;
  oProdMov.ColocaTotal;
  if (CBProduto.ItemIndex <> -1) and
  (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao <> 0)
  then
  with oProdLote do
  begin
  if (Campos.Total[Campos.IndexOf('BENEF')] <> 0) and
  (Campos.Total[Campos.IndexOf('NATURA')] <> 0) then
  Campos.Total[Campos.IndexOf('CONVERSAO')] :=
  Campos.Total[Campos.IndexOf('BENEF')] / Campos.Total
  [Campos.IndexOf('NATURA')];
  end;
  oProdLote.ColocaTotal;
  end;
  end;
  Screen.Cursor := oldcursor;
  end;
}
procedure TFrmNewProd_Rel.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).Value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).Value := '';
end;

procedure TFrmNewProd_Rel.ToolButton3Click(Sender: TObject);
var

  bmark: Tbytes;
  tfiltro, tsort: string;
begin


  try
   // LockWindowUpdate(Handle);
     //_OpenWindow(TfrmCortesCacau,frmCortesCacau);

    ofrmCorteCacau := TfrmCortesCacau.Create(Application);
    // ofrmFiltro.Visible := false;
    // ofrmFiltro.FormStyle := fsNormal;
   // LockWindowUpdate(0);
    oEncapsulaProduto.oProdCltPonto.oTable.filter := '';
    oEncapsulaProduto.oProdCltPonto.oTable.Filtered := false;
    ofrmCorteCacau.dsMestre := oEncapsulaProduto.dsGrupo;
    ofrmCorteCacau.oMestre := oEncapsulaProduto.oProdCltPonto;
    ofrmCorteCacau.oMestre.DBGrid := ofrmCorteCacau.DBGMestre;
    ofrmCorteCacau.oMestre.DBGrid.DataSource := ofrmCorteCacau.dsMestre;

    bmark := oEncapsulaProduto.oProdMov.Otable.GetBookmark;
    tfiltro := oEncapsulaProduto.oProdMov.Otable.Filter;
    tsort := oEncapsulaProduto.oProdMov.Otable.Sort;
    oEncapsulaProduto.oProdMov.sbTotal := nil;

    ofrmCorteCacau.dsDEtalhe := oEncapsulaProduto.dsProdMov;
    ofrmCorteCacau.oDetalhe := oEncapsulaProduto.oProdMov;
    ofrmCorteCacau.oDetalhe.DBGrid := ofrmCorteCacau.DBGDetalhe;
    ofrmCorteCacau.oDetalhe.DBGrid.DataSource := ofrmCorteCacau.dsDEtalhe;


    ofrmCorteCacau.dsDetalhe2 := oEncapsulaProduto.dsAtividade;
    ofrmCorteCacau.oDetalhe2 := oEncapsulaProduto.oProdAtividade;
    ofrmCorteCacau.oDetalhe2.DBGrid := ofrmCorteCacau.DBGDetalhe2;
    ofrmCorteCacau.oDetalhe2.DBGrid.DataSource := ofrmCorteCacau.dsDetalhe2;

    with ofrmCorteCacau.oMestre do
    begin

      Campos.Clear;

      Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Setor'; // 999

      Campos.Add('BL');
      Campos.Cabecalho[Campos.Count - 1] := 'Quadra'; // 999

      Campos.Add('OCORRENCIA');
      Campos.Cabecalho[Campos.Count - 1] := 'Corte'; // 999

      Campos.AddValores('INICIO', 'Inicio', 12, false, 0);
      Campos.AddValores('FIM', 'Fim', 12, false, 0);

      Campos.AddValores('HORAS_EFETIVA', 'H. Efetivas', 10, true, 0);
      Campos.AddValores('TOTCAIXA', 'Caixas', 10, true, 0);
      Campos.AddValores('AREA', 'Area(ha)', 10, true, 0);
      Campos.AddValores('NTRAB', 'Grupo(N.)', 10, true, 0);
      Campos.AddValores('PRODUTIV', 'horas/caixa', 12, true, 0);
      Campos.AddValores('FATORAREA', '(kg)cacau/ha', 12, true, 0);
      // Campos.AddValores('HORAS_EXTRA', 'H.Extras', 10, false, 0);

      // Campos.AddValores('DIARIAS', 'Diarias', 10, true, 0);
      // Campos.AddValores('HORAS_EXTRA', 'H.Extras', 10, false, 0);
      // 999999.999

    end;

    with ofrmCorteCacau.oDetalhe do
    begin

      Campos.Clear;

      Campos.AddValores('DATAE', 'Data', 12, false, 0);

      Campos.Add('SAFRA');
      Campos.Cabecalho[Campos.Count - 1] := 'Safra'; // 999

      Campos.Add('LOTE');
      Campos.Cabecalho[Campos.Count - 1] := 'Lote'; // 999

       Otable.FindField('TIPOPROD').onGetText :=
          TGetSet.TpProdGetText;

      Campos.Add('TIPOPROD');
      Campos.Cabecalho[Campos.Count - 1] := 'Tipo Lote'; // 999

      Campos.Add('QUA');
      Campos.Cabecalho[Campos.Count - 1] := 'Quadra'; // 999

      Campos.AddValores('NQUANT', 'CAIXAS', 9, true, 0); // 999999.99
      Campos.AddValores('QUANT', 'Tot.Benef.', 10, true, 0); // 999999.999

      Campos.AddValores('HEFETIVAS', 'Horas Trab.', 10, true, 0);
      Campos.AddValores('KGHORAS', 'Horas/Cx', 10, false, 0);
    end;

    with ofrmCorteCacau.oDetalhe2 do
    begin

      Campos.Clear;

      // Campos.Add('FAZMOV');
       //Campos.Cabecalho[Campos.Count - 1] := 'Centro';

      // Campos.Add('BL');
      // Campos.Cabecalho[Campos.Count - 1] := 'Quadra';
       Campos.Add('DATA');
       Campos.Cabecalho[Campos.Count - 1] := 'Semana';

       Campos.Add('INICIO');
       Campos.Cabecalho[Campos.Count - 1] := 'Inicio';
       Campos.Add('FIM');
       Campos.Cabecalho[Campos.Count - 1] := 'FIm';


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

      Campos.Add('X_PT');
      Campos.Cabecalho[Campos.Count - 1] := 'Ok_';


            Campos.Add('TRAB');
       Campos.Cabecalho[Campos.Count - 1] := 'Trab';


      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
      Campos.tamanho[Campos.Count - 1] := 6;


      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.tamanho[Campos.Count - 1] := 6;
    end;

    ofrmCorteCacau.oMestre.ConfigureDBGrid;
    with ofrmCorteCacau.oMestre.DBGrid do
    begin
      Left := ((ofrmCorteCacau.oMestre.DBGrid.parent.Width - Width) div 2) - 1;
    end;

    ofrmCorteCacau.oDetalhe.ConfigureDBGrid;
    with ofrmCorteCacau.oDetalhe.DBGrid do
    begin
      Left := ((ofrmCorteCacau.oDetalhe.DBGrid.parent.Width - Width) div 2) - 1;
    end;


    ofrmCorteCacau.oDetalhe2.ConfigureDBGrid;
    with ofrmCorteCacau.oDetalhe2.DBGrid do
    begin
      Left := ((ofrmCorteCacau.oDetalhe2.DBGrid.parent.Width - Width) div 2) - 1;
    end;



    ofrmCorteCacau.oMestre.Otable.Filtered := false;
    ofrmCorteCacau.oMestre.Otable.Sort := 'BL,OCORRENCIA';

    ofrmCorteCacau.oMestre.Otable.AfterScroll :=
      ofrmCorteCacau.FiltroMestreDetalhe;

    ofrmCorteCacau.ShowModal;


  finally
    ofrmCorteCacau.oMestre.Otable.AfterScroll := nil;
    ofrmCorteCacau.Destroy;

    oEncapsulaProduto.oProdMov.Otable.Filter := tfiltro;
    oEncapsulaProduto.oProdMov.Otable.Filtered := true;
    oEncapsulaProduto.oProdMov.Otable.Sort := tsort;
     oEncapsulaProduto.oProdMov.sbTotal := sbProdMov;
    oEncapsulaProduto.oProdMov.Otable.GotoBookmark(bmark);

  end;

end;

procedure TFrmNewProd_Rel.ToolButton5Click(Sender: TObject);
var

  bmark: Tbytes;
  tfiltro, tsort: string;
begin


  try
   // LockWindowUpdate(Handle);
     //_OpenWindow(TfrmCortesCacau,frmCortesCacau);

    ofrmCorteCacau := TfrmCortesCacau.Create(Application);
    // ofrmFiltro.Visible := false;
    // ofrmFiltro.FormStyle := fsNormal;
   // LockWindowUpdate(0);

    ofrmCorteCacau.pnCabecalho.visible := false;
    ofrmCorteCacau.Panel3.Visible := false;
    ofrmCorteCacau.Panel4.Visible := false;
    bmark := oEncapsulaProduto.oProdMov.Otable.GetBookmark;
    tfiltro := oEncapsulaProduto.oProdMov.Otable.Filter;
    tsort := oEncapsulaProduto.oProdMov.Otable.Sort;

    oEncapsulaProduto.oProdMov.Otable.Filter := '(ID_GRUPO = 0) AND (QUA <> '''') ';
    oEncapsulaProduto.oProdMov.Otable.Filtered := true;

    ofrmCorteCacau.dsMestre := oEncapsulaProduto.dsProdMov;
    ofrmCorteCacau.oMestre := oEncapsulaProduto.oProdMov;
    ofrmCorteCacau.oMestre.DBGrid := ofrmCorteCacau.DBGMestre;
    ofrmCorteCacau.oMestre.DBGrid.DataSource := ofrmCorteCacau.dsMestre;



    with ofrmCorteCacau.oMestre do
    begin
        Campos.Clear;

      Campos.AddValores('DATAE', 'Data', 12, false, 0);

      Campos.Add('SAFRA');
      Campos.Cabecalho[Campos.Count - 1] := 'Safra'; // 999

      Campos.Add('LOTE');
      Campos.Cabecalho[Campos.Count - 1] := 'Lote'; // 999

       Otable.FindField('TIPOPROD').onGetText :=
          TGetSet.TpProdGetText;

      Campos.Add('TIPOPROD');
      Campos.Cabecalho[Campos.Count - 1] := 'Tipo Lote'; // 999

      Campos.Add('QUA');
      Campos.Cabecalho[Campos.Count - 1] := 'Quadra'; // 999

      Campos.AddValores('NQUANT', 'CAIXAS', 9, true, 0); // 999999.99
      Campos.AddValores('QUANT', 'Tot.Benef.', 10, true, 0); // 999999.999

      Campos.AddValores('HEFETIVAS', 'Horas Trab.', 10, true, 0);
      Campos.AddValores('KGHORAS', 'Horas/Cx', 10, false, 0);

    end;

    ofrmCorteCacau.oMestre.ConfigureDBGrid;
    with ofrmCorteCacau.oMestre.DBGrid do
    begin
      Left := ((ofrmCorteCacau.oMestre.DBGrid.parent.Width - Width) div 2) - 1;
    end;


    ofrmCorteCacau.ShowModal;

    {
      AdoGrupo.FieldByName('BL').asString :=
      AdoAtividade.FieldByName('BL').asString;
      AdoGrupo.FieldByName('SETOR').asString :=
      AdoAtividade.FieldByName('SETOR').asString;
      AdoGrupo.FieldByName('NUM_MOD').asString :=
      AdoAtividade.FieldByName('NUM_MOD').asString;
      AdoGrupo.FieldByName('CODSER').asString :=
      AdoAtividade.FieldByName('CODSER').asString;
      AdoGrupo.FieldByName('INICIO').asDateTime :=
      AdoAtividade.FieldByName('INICIO').asDateTime;
      AdoGrupo.FieldByName('FIM').asDateTime :=
      AdoAtividade.FieldByName('FIM').asDateTime;;
      AdoGrupo.FieldByName('ULTIMOX').asDateTime := tultimox;
      INC(ocorrencia, 1);
      AdoGrupo.FieldByName('OCORRENCIA').asInteger := ocorrencia;
      AdoGrupo.FieldByName('DIARIAS').asFloat :=
      AdoGrupo.FieldByName('DIARIAS').asFloat + AdoAtividade.FieldByName
      ('DIARIAS').asFloat;
      AdoGrupo.FieldByName('HORAS_EXTRA').asFloat :=
      AdoGrupo.FieldByName('HORAS_EXTRA').asFloat + AdoAtividade.FieldByName
      ('HORAS_EXTRA').asFloat;
      AdoGrupo.FieldByName('HORAS_EFETIVA').asFloat :=
      AdoGrupo.FieldByName('HORAS_EFETIVA').asFloat +
      AdoAtividade.FieldByName('HORAS_EFETIVA').asFloat;
      if tinicio >  AdoAtividade.FieldByName('INICIO').asDatetime then
      begin
      tinicio :=  AdoAtividade.FieldByName('INICIO').asDatetime;
      tdataponto :=  AdoAtividade.FieldByName('DATA').asDatetime;
      end;


    }

  finally
    ofrmCorteCacau.oMestre.Otable.AfterScroll := nil;
    ofrmCorteCacau.Destroy;

    oEncapsulaProduto.oProdMov.Otable.Filter := tfiltro;
    oEncapsulaProduto.oProdMov.Otable.Filtered := true;
    oEncapsulaProduto.oProdMov.Otable.Sort := tsort;
    oEncapsulaProduto.oProdMov.Otable.GotoBookmark(bmark);

  end;

end;

{ procedure TFrmNewProd_Rel.NovoRecalculaExecute(Sender: TObject);
  begin

  oEncapsulaProduto.Reconstrua_Editados();
  //
  end;

  procedure TFrmNewProd_Rel.NovoRecalculaUpdate(Sender: TObject);
  var
  ind, i: integer;
  tret: Boolean;
  begin
  with oEncapsulaProduto do
  begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
  (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) and
  (not oProdLote.Otable.Eof) then
  begin
  tret := false;
  // with FrmFiltroNovoProd do
  // begin
  tret := (qrTriag_mov.FieldByName('EDITADO').AsInteger <> -1);
  // end;
  (Sender as TAction).enabled := tret;
  end
  else
  (Sender as TAction).enabled := false;
  end;
  end;
}
procedure TFrmNewProd_Rel.DBGProdMovEnter(Sender: TObject);
begin
  inherited;
  with Sender as TDBGrid do
    Refresh;
  oEncapsulaProduto.oProdMov.ColocaTotal;
end;

{ TThreadAtividade }

{constructor TThreadAtividade.create(const CreateSuspended: boolean;
  var oEncapsulaProduto: TProdutoRel);
begin
inherited Create (CreateSuspended);
terminou := false;
FEncapsulaProduto := oEncapsulaProduto;
FreeOnTerminate := false;

end;
   }

constructor TThreadAtividade.create(CreateSuspended: boolean;
          oForm : TForm;
         oEncapsulaProduto:TProdutoRel);

begin
  inherited Create (CreateSuspended);
  terminou := false;
  _OForm := oFOrm;
  FEncapsulaProduto := oEncapsulaProduto;
  FreeOnTerminate := false;
end;



procedure TThreadAtividade.Execute;
begin

  NameThreadForDebugging('fThreadAtividade');
  { Place thread code here }
  try
    CoInitialize(nil);
   // Synchronize(
    FEncapsulaProduto.ConsulteTipoRelatorio;//);
    Terminou := true;
    Synchronize(RetornaForm);
   finally
     CoUnInitialize();
     Terminate();

    end;


//  inherited;
//

end;

procedure TThreadAtividade.RetornaForm;
var lForm1 : TFrmNewProd_Rel;
begin
lForm1 := _oForm As TFrmNewProd_Rel;
lForm1.WindowState := wsNormal;

lForm1.Configure_Inicial;

end;

end.
