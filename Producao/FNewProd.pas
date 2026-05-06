unit FNewProd;

interface

uses
  Windows, Messages,  SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, Grids,
  DBGrids, StdCtrls, ComCtrls, ToolWin,
  funcoes_hist, UFUNCOES, funcoes_server, funcoes_uti,
  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
   Eventos_produto, ExcelXP,
  DBCtrls, ADODB, System.Actions, Eventos_SetGet_text, class_configura_adotable,
  faltereLoteProduto, fFiltroNewProd, funcoes_excel, System.ImageList;
// ,dbfuncoes;         // funcoes,

type
  TFrmNewProd = class(TForm)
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
    ToolButton15: TToolButton;
    DsDados: TDataSource;
    ImageList1: TImageList;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    ToolButton16: TToolButton;
    actFiltro: TDataSetInsert;
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    sbRecalc: TSpeedButton;
    sbPagarGeral: TStatusBar;
    GroupBox3: TGroupBox;
    sbaprop: TStatusBar;
    DBGProdMov: TDBGrid;
    DBCBQuadras: TDBComboBox;
    sbProdmov: TStatusBar;
    tsRec: TTabSheet;
    GroupBox1: TGroupBox;
    StatusBar1: TStatusBar;
    DBGProdRec: TDBGrid;
    DBCBSetores2: TDBComboBox;
    Panel1: TPanel;
    ToolButton17: TToolButton;
    actExcel: TDataSetInsert;
    SaveDialog1: TSaveDialog;
    tsFruta: TTabSheet;
    GroupBox2: TGroupBox;
    StatusBar2: TStatusBar;
    DBGFruta: TDBGrid;
    DBCBFruta: TDBComboBox;
    tsDestino: TTabSheet;
    GroupBox4: TGroupBox;
    StatusBar3: TStatusBar;
    DBGDestino: TDBGrid;
    tsSobra: TTabSheet;
    GroupBox5: TGroupBox;
    StatusBar4: TStatusBar;
    DBGSobra: TDBGrid;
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
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure tsRecEnter(Sender: TObject);
    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Muda_Data(Sender: TField);
    procedure DBGMestreEnter(Sender: TObject);
    procedure RecalculaUpdate(Sender: TObject);
    procedure RecalculaExecute(Sender: TObject);

    procedure Valide_DataMaracuja(Sender: TField);
    procedure Valide_DataCampo(Sender: TField);

    procedure tblSetorSetText(Sender: TField; const Text: String);

    procedure tblFrutaSetText(Sender: TField; const Text: String);
    procedure DBGProdMovEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);

    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure NovoRecalculaUpdate(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure EditaTriagemUpdate(Sender: TObject);
    procedure EditaTriagemExecute(Sender: TObject);
    procedure NovoRecalculaExecute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure actFiltroUpdate(Sender: TObject);
    procedure actExcelExecute(Sender: TObject);
    procedure actExcelUpdate(Sender: TObject);
    procedure tsFrutaEnter(Sender: TObject);

  private
    ultimosetor: string;
    ofrmFiltro: TfrmFiltroNewProd;
    ExcelApplication1: TExcelApplication;
    procedure Configure_Inicial;
    procedure MonteEdits;
    procedure tblQuadraSetText(Sender: TField; const Text: String);
    procedure Valide_Quadra(Sender: TField);
    procedure MudouQuadra(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    procedure Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
      tSetor: String);

    procedure TpVendaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);


  public
    { Public declarations }
    oEncapsulaProduto: TProdutoMethodo;

    EditeMestre, EditeProdMov, EditeSetor, EditeFruta: TArmeEdicao;

    EditeDados, EditeMestreAlteraTipo: TArmeEdicao;

    EditeEntrada, EditeAprove, EditeCatagem, EditeMofo: TArmeEdicao;

    Recomece: Boolean;
    SetorCorrente: string;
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

var
  FrmNewProd: TFrmNewProd;

implementation

uses u_dmadofinan, ffrmtriagem_Edita;
{$R *.DFM}

procedure TFrmNewProd.FormCreate(Sender: TObject);
var
  ind1, colunas, linhas: integer;
  ponto: Tpoint;
  objguarde: TObjDoc;
  campo: TField;
  result: integer;
begin
  ExcelApplication1 := TExcelApplication.Create(self);

  Recomece := true;
  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeMestreAlteraTipo := TArmeEdicao.Create(self, DBGMestre);
  EditeProdMov := TArmeEdicao.Create(self, DBGProdMov);
  EditeFruta := TArmeEdicao.Create(self, DBGFruta);

  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroNewProd.Create(Application);
  LockWindowUpdate(0);

  oEncapsulaProduto := TProdutoMethodo.Create(self, ofrmFiltro, FrmNewProd,
      tsFruta, tsDestino,tsSobra);

  with FrmNewProd.oEncapsulaProduto.oPesquisa do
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
  with DBCBFruta do
  begin
    Sorted := true;
    DataSource := oEncapsulaProduto.DsFruta;
    DataField := 'CODPROD';
    CharCase := ecuppercase;
    Field.onsettext := tblFrutaSetText;
  end;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.qrCatProd do
  begin
    filtered := false;
    First;
    DBCBFruta.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tdoc := fieldbyName('COD').asString;
      DBCBFruta.Items.AddObject(fieldbyName('DESCRI').asString, objguarde);
      next;
    end;
  end;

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

  with oEncapsulaProduto.oProdRec do
  begin
    DBGrid := DBGProdRec;
    // sbTotal := sbCoopMov;
  end;

  with oEncapsulaProduto.oProdFruta do
  begin
    DBGrid := DBGFruta;
  end;

  with oEncapsulaProduto.oProdDestino do
  begin
    DBGrid := DBGDestino;
  end;


  with oEncapsulaProduto.oProdSobra do
  begin
    DBGrid := DBGSobra;
  end;


  DsDados := nil;

  // Recomece := true;

  with DBCBQuadras do
  begin
    Sorted := true;
    DataSource := oEncapsulaProduto.dsProdMov;
    DataField := 'QUA';
    CharCase := ecuppercase;
    Field.onsettext := tblQuadraSetText;
    Field.onChange := MudouQuadra;
    onEnter := DBCBQuadrasEnter;
  end;

{$IFDEF MLSA }
{$ELSE}
  with FrmFiltroNovoProd do
  begin
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras), '');

  end;

{$ENDIF}
  tsFruta.TabVisible := false;
end;

const
  TIPOPROD_LOTE = 3;
  TIPOPROD_REC = 2;

procedure TFrmNewProd.FormActivate(Sender: TObject);
begin
  // recomece := false;
  if Recomece = true then
  begin
    ultimosetor := '';
    // LockWindowUpdate(Handle);
    self.pgGeral.Visible := false;
    self.GbMestre.Visible := false;
    self.PnEditar.Visible := false;
    oEncapsulaProduto.Consulte;
    Configure_Inicial;
    self.pgGeral.Visible := true;
    self.GbMestre.Visible := true;
    self.PnEditar.Visible := true;

    // LockWindowUpdate(0);
    Recomece := false;
  end;

end;

procedure TFrmNewProd.Configure_Inicial;
begin
  try
    // pgGeral.Visible := false;
    with oEncapsulaProduto do
    begin
      oProdLote.DBGrid.DataSource := DsProdLote;
      DBGMestre.DataSource := DsProdLote;

      oProdMov.DBGrid.DataSource := dsProdMov;
      DBGProdMov.DataSource := dsProdMov;

      tsFruta.TabVisible := false;
      oProdFruta.DBGrid.DataSource := DsFruta;
      DBGFruta.DataSource := DsFruta;
      oProdFruta.ConfigureDBGrid;

      tsDestino.TabVisible := false;
      oProdDestino.DBGrid.DataSource := DsDestino;
      DBGDestino.DataSource := DsDestino;
      oProdDestino.ConfigureDBGrid;


      tsSobra.TabVisible := false;
      oProdSobra.DBGrid.DataSource := DsSobra;
      DBGSobra.DataSource := DsSobra;
      oProdSobra.ConfigureDBGrid;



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
        with fieldbyName('NQUANT') as TBCDField do
        begin
          EditFormat := '###,##0.00';
          DisplayFormat := '###,##0.00';
        end;
        with fieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with fieldbyName('QUANT_FR') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with fieldbyName('QUANT_PA') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with fieldbyName('QUANT_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with fieldbyName('QUANT_PA_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with fieldbyName('QUA') as TStringField do
          EditMask := '999;1; ';
      end;

      with oProdFruta do
      begin
        with Otable do
        begin
          with fieldbyName('QUANT') as TBCDField do
          begin
            EditFormat := '###,##0.000';
            DisplayFormat := '###,##0.000';
          end;
          with fieldbyName('POLPA') as TBCDField do
          begin
            EditFormat := '###,##0.000';
            DisplayFormat := '###,##0.000';
          end;

          with fieldbyName('VALOR') as TBCDField do
          begin
            EditFormat := '###,##0.00';
            DisplayFormat := '###,##0.00';
          end;
          with fieldbyName('DTACOMPRA') as TDateField do
          begin
            EditMask := '99/99/9999;1; ';
            onvalidate := Valide_DataMaracuja;
          end;

        end;

      end;

      with oProdDestino do
      begin
        with Otable do
        begin
          with fieldbyName('BULK_KG') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';
          end;
          with fieldbyName('FINO') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';

          end;
          with fieldbyName('DALTON') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';

          end;

          with fieldbyName('DTA_VENDA') as TDateField do
          begin
            EditMask := '99/99/9999;1; '
          end;

          FindField('FIRMA').onGetText := TGetSet.PlaconDescricaoGetText;
          FindField('COMPLEM').onGetText := TpVendaGetText;

        end;

      end;
      with oProdSobra do
      begin
        with Otable do
        begin
          with fieldbyName('BULK_KG') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';
          end;
          with fieldbyName('FINO') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';

          end;
          with fieldbyName('DALTON') as TBCDField do
          begin
            EditFormat := '###,###.##';
            DisplayFormat := '###,###.##';

          end;

          with fieldbyName('DTA_VENDA') as TDateField do
          begin
            EditMask := '99/99/9999;1; '
          end;

          FindField('FIRMA').onGetText := TGetSet.PlaconDescricaoGetText;
          FindField('COMPLEM').onGetText := TpVendaGetText;

        end;

      end;





      oProdLote.ColocaTotal;
      if (CBProduto.ItemIndex <> -1) and
        (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao <> 0)
      then
      begin
        tsRec.TabVisible := true;
        oProdRec.DBGrid.DataSource := dsProdRec;
        DBGProdRec.DataSource := dsProdRec;
        oProdRec.ConfigureDBGrid;

        oProdRec.Otable.FindField('TIPOPROD').onsettext :=
          TGetSet.TpProdSetText;
        oProdRec.Otable.FindField('TIPOPROD').onGetText :=
          TGetSet.TpProdGetText;

        // coluna de scs
        oProdRec.DBGrid.Columns[TIPOPROD_REC].Title.Alignment := taLeftJustify;
        oProdRec.DBGrid.Columns[TIPOPROD_REC].Width :=
          (oProdRec.Campos.tamanho[TIPOPROD_REC] * 6);
        oProdRec.DBGrid.Columns[TIPOPROD_REC].Alignment := taLeftJustify;

        with DBGProdRec do
        begin
          Left := ((DBGProdRec.parent.Width - Width) div 2) - 1;
        end;
        with oProdRec do
        begin
          Otable.First;
          DBGrid.Refresh;
          // ColocaTotal;
        end;

      end
      else
      begin
        tsRec.TabVisible := false;
      end;

    end;

    MonteEdits;

    with EditeMestre do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;
    with EditeMestreAlteraTipo do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    with EditeProdMov do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    with EditeFruta do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;
    // oProdLote.DbGrid.SetFocus;
    EditeDados := EditeMestre;

  except
    EditeDados := EditeMestre;
  end;
end;

procedure TFrmNewProd.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    abort;
  if (ofrmFiltro <> nil) then
    ofrmFiltro.Close;

  Action := caFree;
end;

procedure TFrmNewProd.Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
  tSetor: String);
var
  guarde: TObjDoc;
  // adoquadras : TAdoDataSet;
begin
  if (ultimosetor = tSetor) then
    exit;
  // adoquadras := TAdoDataSet.Create(nil);
  dmadofinan.AtualQuery('QUADRAS');
  // adoquadras.Recordset := RetornaFiltroAdo('SETOR = '''+tsetor+'''',dmadofinan.QrQuadras);
  with CbQuadra do
  begin
    Items.Clear;
    dmadofinan.qrQuadras.Filter := 'SETOR = ''' + tSetor + '''';
    dmadofinan.qrQuadras.filtered := true;

    with dmadofinan.qrQuadras do
    begin
      First;
      while (not eof) do
      begin
        if (fieldbyName('FIM').AsDateTime > strtodate('01/01/1900')) then
        begin
          next;
          continue;
        end;
        guarde := TObjDoc.Create;
        guarde.tdoc := fieldbyName('QUA').asString;
        Items.AddObject(fieldbyName('QUA').asString, guarde);
        next;
      end;
      filtered := false;
    end;
  end;

end;

procedure TFrmNewProd.SairUpdate(Sender: TObject);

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

procedure TFrmNewProd.actExcelExecute(Sender: TObject);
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

procedure TFrmNewProd.actExcelUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNewProd.actFiltroUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNewProd.ConsultaExecute(Sender: TObject);
var
  result: integer;
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    exit;
  result := ofrmFiltro.ShowModal;
  if (result = mrOk) then
  begin
    oEncapsulaProduto.Consulte;
    Configure_Inicial;
  end;

end;

procedure TFrmNewProd.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmNewProd.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmNewProd.FormDestroy(Sender: TObject);
begin

  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;

  EditeMestre.Free;
  EditeProdMov.Free;
  // EditeProdRec.Free;
  EditeMestreAlteraTipo.Free;
  EditeFruta.Free;
  oEncapsulaProduto.Destroy;
  ofrmFiltro.Destroy;

  inherited;
end;

const
  DATA_FRUTA = 0;
  PROD_FRUTA = 1;

  QUANT_FRUTA = 2;
  QUANT_POLPA = 3;
  VALOR_FRUTA = 4;

procedure TFrmNewProd.MonteEdits;
begin

  with oEncapsulaProduto.DBCBTipoProdLote do
  begin
    parent := self;
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  with oEncapsulaProduto.DBCBSafra do
  begin
    parent := self;
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'SAFRA';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;


  with oEncapsulaProduto.DBCBTipoProdLote_edita do
  begin
    parent := self;
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  // dbCBGlebas.Field.onValidate := Valide_Gleba;
  DBCBQuadras.Field.onvalidate := Valide_Quadra;

  // {$IFDEF MLSA}
  DBCBSetores.Field.onvalidate := Valide_Setor;
  with EditeMestre do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := 'Safra';
    OEdite[Count - 1, 0] := oEncapsulaProduto.DBCBSAfra;

    Add('');

    Cabecalho[Count - 1, 0] := 'Setor';
    OEdite[Count - 1, 0] := DBCBSetores;

    if (oEncapsulaProduto.CBProduto.ItemIndex <> -1) and
      (TobjProd(oEncapsulaProduto.CBProduto.Items.Objects
      [oEncapsulaProduto.CBProduto.ItemIndex]).cod = '  1') then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := oEncapsulaProduto.DBCBTipoProdLote;
      // CrieDBEDit(DBGMestre.Columns[TIPO_PROD_mst]);

    end;

    ArmeEdicao;
  end;

  with EditeMestreAlteraTipo do
  begin
    Clear;

    if (oEncapsulaProduto.CBProduto.ItemIndex <> -1) and
      (TobjProd(oEncapsulaProduto.CBProduto.Items.Objects
      [oEncapsulaProduto.CBProduto.ItemIndex]).cod = '  1') then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := oEncapsulaProduto.DBCBTipoProdLote_edita;

    end;

    ArmeEdicao;
  end;

  // {$ENDIF}
  with EditeProdMov do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGProdMov.Columns[DATAE_ProdMov].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdMov.Columns[DATAE_ProdMov]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onChange := Muda_Data;
      Field.OnValidate :=  Valide_DataCampo;
    end;

    Cabecalho[Count - 1, 1] := DBGProdMov.Columns[QUADRA_ProdMov].Title.caption;
    OEdite[Count - 1, 1] := DBCBQuadras;

    Add('');
    Cabecalho[Count - 1, 0] := DBGProdMov.Columns[QUANT_ProdMov].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdMov.Columns[QUANT_ProdMov]);

    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Width := Width + (2 * 6);

      Field.onsettext := SetEdit_AtualTotal;
      // Field.onChange := Change_AtualTotal;

    end;
    ArmeEdicao;
  end;


  // EditeProdRec.ArmeEdicao;

  with EditeFruta do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGFruta.Columns[DATA_FRUTA].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFruta.Columns[DATA_FRUTA]);

    Cabecalho[Count - 1, 1] := DBGFruta.Columns[PROD_FRUTA].Title.caption;
    OEdite[Count - 1, 1] := DBCBFruta;

    Add('');

    Cabecalho[Count - 1, 0] := DBGFruta.Columns[QUANT_FRUTA].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFruta.Columns[QUANT_FRUTA]);

    Cabecalho[Count - 1, 1] := DBGFruta.Columns[QUANT_POLPA].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGFruta.Columns[QUANT_POLPA]);

    Add('');

    Cabecalho[Count - 1, 0] := DBGFruta.Columns[VALOR_FRUTA].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFruta.Columns[VALOR_FRUTA]);

    ArmeEdicao;

  end;

end;

procedure TFrmNewProd.MudouQuadra(Sender: TField);
var
  ind: integer;
  oListaREg: TRegProd;

begin

  with Sender as TStringField do
  begin
    if DataSet.state in [dsEdit] then

      with oEncapsulaProduto do
      begin
        // if TobjProd(oencapsulaProduto.CBProduto.Items.Objects[oencapsulaProduto.CBProduto.ItemIndex]).Conversao <> 0 then
        with oProdLote.Otable do
        begin
          ind := ListaLote.indexof(fieldbyName('PROD').asString +
            fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
            fieldbyName('SETOR').asString);
          if ind = -1 then
          begin
            showMessage('Cade Lote?');
            exit;
          end;
          oListaREg := TRegProd(ListaLote.Objects[ind]);
        end;
        oListaREg.mudou := true;
        ListaLote.Objects[ind] := oListaREg;
      end;
  end;
end;

procedure TFrmNewProd.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBSetores.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tdoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBSetores), Text) = -1 then
      raise ERangeError.CreateFmt('Setor Invalido', []);
  end;
end;

procedure TFrmNewProd.Valide_DataMaracuja(Sender: TField);
begin
  with Sender as TDateTimeField do
    if value < oEncapsulaProduto.oProdLote.Otable.fieldbyName('TRANSP').AsDateTime
    then
      raise ERangeError.CreateFmt('Data Maracujá < Data Campo??', []);

end;

procedure TFrmNewProd.Valide_Datacampo(Sender: TField);
var
aa : integer;
inicio_safra, fim_safra : TdateTime;
 ind: integer;
  oListaREg: TRegProd;
begin
  aa := strtoint(oEncapsulaProduto.oProdLote.Otable.fieldbyName('SAFRA').AsString);
  inicio_safra := encodeDate(aa,04,1);
  fim_safra := encodeDate(aa+1,03,31);
  oListaREg := nil;
  with oencapsulaproduto do
  begin
   with oProdLote.Otable do
      ind := ListaLote.indexof(fieldbyName('PROD').asString +
        fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
        fieldbyName('SETOR').asString);

   if ind <> -1 then
   begin
       oListaREg := TRegProd(ListaLote.Objects[ind]);

   end;
  end;

  with Sender as TDateTimeField do
  begin
    if (value < strtodate('01/01/1900')) then exit;
    if ((value >= inicio_safra) and (value <= fim_safra)) then
    begin
        if (oListareg <> nil) and (olistareg.apronte > 0) then
        begin
          if (value > oListareg.apronte) then
               raise ERangeError.CreateFmt('Data Campo > Apronte', []);
        end;
        exit;
    end;

    raise ERangeError.CreateFmt('Data Invalida?? (fora da safra)', []);
  end;

end;




procedure TFrmNewProd.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
  tvalor: double;
  ind: integer;
  oListaREg: TRegProd;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;
  with Sender as TBCDField do
  begin
    with oEncapsulaProduto do
    begin
      with oProdLote.Otable do
      begin
        ind := ListaLote.indexof(fieldbyName('PROD').asString +
          fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
          fieldbyName('SETOR').asString);
        if ind = -1 then
        begin
          showMessage('Cade Lote');
          exit;
        end
        else
          oListaREg := TRegProd(ListaLote.Objects[ind]);
      end;
      if UpperCase(DataSet.Name) = UpperCase('TabProdMov') then
      begin
        if (CBProduto.ItemIndex <> -1) and
          (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao <> 0)
        then
          oListaREg.Natura := oListaREg.Natura - value
        else
          oListaREg.Benef := oListaREg.Benef - value;
        // soma tvalor

        if (CBProduto.ItemIndex <> -1) and
          (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao <> 0)
        then
          oListaREg.Natura := oListaREg.Natura + tvalor
        else
          oListaREg.Benef := oListaREg.Benef + tvalor;

        oListaREg.mudou := true;
        ListaLote.Objects[ind] := oListaREg;

        try
          value := tvalor;
        except
          if ind <> -1 then
          begin
            if (CBProduto.ItemIndex <> -1) and
              (TobjProd(CBProduto.Items.Objects[CBProduto.ItemIndex]).Conversao
              <> 0) then
              oListaREg.Natura := oListaREg.Natura + value
            else
              oListaREg.Benef := oListaREg.Benef + value;

          end;
        end;
      end
      else

        if UpperCase(DataSet.Name) = UpperCase('TabProdRec') then
      begin

        oListaREg.Benef := oListaREg.Benef - value;
        // soma tvalor
        oListaREg.Benef := oListaREg.Benef + tvalor;

        oListaREg.mudou := true;
        ListaLote.Objects[ind] := oListaREg;

        try
          value := tvalor;
        except
          if ind <> -1 then
            oListaREg.Benef := oListaREg.Benef + value;

        end;
      end;

    end;
  end;
end;

procedure TFrmNewProd.SpeedButton1Click(Sender: TObject);
begin
  inherited;
  if ListBox1.Visible then
    ListBox1.Visible := false
  else
    ListBox1.Visible := true;
end;

procedure TFrmNewProd.Muda_Data(Sender: TField);
var

  ind: integer;
  oListaREg: TRegProd;
begin
  with oEncapsulaProduto do
  begin
    with oProdLote.Otable do
      ind := ListaLote.indexof(fieldbyName('PROD').asString +
        fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
        fieldbyName('SETOR').asString);
    if ind = -1 then
      exit;
    oListaREg := TRegProd(ListaLote.Objects[ind]);
    with Sender as TDateTimeField do
    begin
      if UpperCase(DataSet.Name) = UpperCase('TabProdMov') then
      begin
        oListaREg.mudou := true;
        if (oListaREg.transp < value) then
        begin
          oListaREg.transp := value;
        end;
      end
      else if UpperCase(DataSet.Name) = UpperCase('TabProdRec') then
      begin
        if (oListaREg.Apronte < value) then
        begin
          oListaREg.Apronte := value;
          oListaREg.mudou := true;
        end;
      end;
    end;
    ListaLote.Objects[ind] := oListaREg;
  end;

end;

procedure TFrmNewProd.pgGeralEnter(Sender: TObject);
begin
  SelectNext(Sender as TWincontrol, true, true);

end;

procedure TFrmNewProd.DBCBQuadrasEnter(Sender: TObject);
begin

{$IFDEF MLSA}
  with oEncapsulaProduto do
  begin
    if (not(oProdLote.Otable.fieldbyName('SETOR').isNull)) and
      (oProdLote.Otable.fieldbyName('SETOR').asString <> SetorCorrente) then
    begin
      SetorCorrente := oProdLote.Otable.fieldbyName('SETOR').asString;
      Preencha_CbQuadra_Setor(TCustomComboBox(Sender), SetorCorrente);
    end;
  end;
{$ENDIF}
end;

procedure TFrmNewProd.tblQuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := complete(trim(Text), TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNewProd.Valide_Quadra(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBQuadras.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBQuadras.Items.Objects[DBCBQuadras.ItemIndex]).tdoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBQuadras), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

procedure TFrmNewProd.GbMestreEnter(Sender: TObject);
begin
  inherited;
  EditeDados := EditeMestre;
  DsDados := oEncapsulaProduto.DsProdLote;
  DBGMestre.setFocus;

end;

procedure TFrmNewProd.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: integer;

begin
  if (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestre;
  end;
  if (EditeDados <> nil) and (DsDados <> nil) then
  begin
    EditeDados.Inserte;
    DsDados.DataSet.Append;
  end;
  // end;

end;

procedure TFrmNewProd.DataSetEdit1Execute(Sender: TObject);
begin
  if (DsDados <> nil) and (UpperCase(DsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestreAlteraTipo;
  end;
  if (EditeDados <> nil) and (DsDados <> nil) then
  begin
    EditeDados.Edite;
    DsDados.Edit;
  end;

end;

procedure TFrmNewProd.DataSetEdit1Update(Sender: TObject);
begin
  // oEncapsulaProduto

  if (DsDados <> nil) and (UpperCase(DsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin

    if (oEncapsulaProduto.CBProduto.ItemIndex <> -1) and
      (TobjProd(oEncapsulaProduto.CBProduto.Items.Objects
      [oEncapsulaProduto.CBProduto.ItemIndex]).cod = '  1') then
    begin
      if (DsDados.DataSet.fieldbyName('kg_resto').asFloat <> 0) then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;

    end
    else
      (Sender as TAction).enabled := false;
    // if  then

  end
  else
  begin
    if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil)
    then
      (Sender as TAction).enabled := DsDados.DataSet.Active and
        DsDados.DataSet.CanModify and not(DsDados.DataSet.state in [dsEdit])
    else
      (Sender as TAction).enabled := false;

    // inherited;
  end;
end;

procedure TFrmNewProd.DataSetDelete1Update(Sender: TObject);
begin
  with oEncapsulaProduto do
  begin
    if (DsDados <> nil) and
      (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) then
    begin
      if (not oProdMov.Otable.eof) or (not oProdRec.Otable.eof) then
        (Sender as TAction).enabled := false
      else
      begin
        if (DsDados <> nil) and (DsDados.DataSet <> nil) then
        begin
          (Sender as TAction).enabled := DsDados.DataSet.Active and
            DsDados.DataSet.CanModify and
            not(DsDados.DataSet.Bof and DsDados.DataSet.eof) and
            not(DsDados.DataSet.state in [dsEdit, dsInsert]);
          if (DsDados.DataSet.fieldbyName('KG_RESTO').asFloat <> 0) then
            (Sender as TAction).enabled := false;
        end
        else
          (Sender as TAction).enabled := false;

      end;
    end
    else
    begin
      if (DsDados <> nil) and
        (UpperCase(DsDados.DataSet.Name) = UpperCase('TABPRODREC')) then
        (Sender as TAction).enabled := false
      else
      begin
        if (DsDados <> nil) and (DsDados.DataSet <> nil) then
          (Sender as TAction).enabled := DsDados.DataSet.Active and
            DsDados.DataSet.CanModify and
            not(DsDados.DataSet.Bof and DsDados.DataSet.eof) and
            not(DsDados.DataSet.state in [dsEdit, dsInsert])
        else
          (Sender as TAction).enabled := false;

      end;

    end;

  end;
end;

procedure TFrmNewProd.tsFrutaEnter(Sender: TObject);
begin
  DBGFruta.setFocus;
  // dsProdMov.DataSet.FieldbyName('NQUANT').onsettext :=
  // SetEdit_AtualTotal;
  // dsProdMov.DataSet.FieldbyName('DATAE').onChange :=
  // Muda_Data;
  EditeDados := EditeFruta;
  DsDados := oEncapsulaProduto.DsFruta;

end;

procedure TFrmNewProd.tsMestreEnter(Sender: TObject);
begin
  // inherited;
  DBGProdMov.setFocus;
  // dsProdMov.DataSet.FieldbyName('NQUANT').onsettext :=
  // SetEdit_AtualTotal;
  // dsProdMov.DataSet.FieldbyName('DATAE').onChange :=
  // Muda_Data;
  EditeDados := EditeProdMov;
  DsDados := oEncapsulaProduto.dsProdMov;

end;

procedure TFrmNewProd.tsRecEnter(Sender: TObject);
begin
  inherited;
  DBGProdRec.setFocus;
  // dsProdRec.DataSet.FieldbyName('QUANT').onsettext :=
  // SetEdit_AtualTotal;
  // dsProdRec.DataSet.FieldbyName('DATA').onChange := Muda_Data;
  // EditeDados := EditeProdRec;
  EditeDados := nil;
  DsDados := oEncapsulaProduto.dsProdRec;

end;

procedure TFrmNewProd.DBGMestreEnter(Sender: TObject);
var
  ind: integer;
begin
  inherited;

end;

procedure TFrmNewProd.RecalculaUpdate(Sender: TObject);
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
        ind := ListaLote.indexof(fieldbyName('PROD').asString +
          fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
          fieldbyName('SETOR').asString);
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
          if (Campos.Total[Campos.indexof('BENEF')] <> 0) and
            (Campos.Total[Campos.indexof('NATURA')] <> 0) then
            Campos.Total[Campos.indexof('CONVERSAO')] :=
              Campos.Total[Campos.indexof('BENEF')] / Campos.Total
              [Campos.indexof('NATURA')];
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

procedure TFrmNewProd.RecalculaExecute(Sender: TObject);
var
  ind: integer;
  oldcursor: TCursor;
  bMark: TBytes;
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

      bMark := GetBookMark;
      oProdMov.Otable.disableControls;
      dsProdMov.DataSet.disableControls;
      oProdRec.Otable.disableControls;
      disableControls;
      First;
      ListBox1.Clear;
      ListBox1.Visible := false;
      Lig_Mensagem := false;
      while not eof do
      begin
        ind := ListaLote.indexof(fieldbyName('PROD').asString +
          fieldbyName('SAFRA').asString + fieldbyName('LOTE').asString +
          fieldbyName('SETOR').asString);
        if ind = -1 then
        begin
          next;
          continue;
        end;
        FiltroProdMov_Recalcula(DsProdLote.DataSet);
        // Memo1.
        ListBox1.Items.Add('Safra:' + fieldbyName('SAFRA').asString +
          '   Setor:' + fieldbyName('SETOR').asString + '   Lote:' +
          fieldbyName('LOTE').asString);
        AltereLote(DsProdLote.DataSet);
        // tblAssocCalcFields(dsProdLote.DataSet);
        next;
      end;
      ListBox1.Visible := true;
      SpeedButton1.Visible := true;
      Lig_Mensagem := true;
      // Memo1.Visible := false;
      GotoBookMark(bMark);
      FiltroProdMov(DsProdLote.DataSet);

      oProdMov.Otable.enableControls;
      dsProdMov.DataSet.enableControls;
      oProdRec.Otable.enableControls;
      enableControls;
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
          if (Campos.Total[Campos.indexof('BENEF')] <> 0) and
            (Campos.Total[Campos.indexof('NATURA')] <> 0) then
            Campos.Total[Campos.indexof('CONVERSAO')] :=
              Campos.Total[Campos.indexof('BENEF')] / Campos.Total
              [Campos.indexof('NATURA')];
        end;
      oProdLote.ColocaTotal;
    end;
  end;
  Screen.Cursor := oldcursor;
end;

procedure TFrmNewProd.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNewProd.TpVendaGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
     (Sender as TField).Alignment := taLeftJustify;
     if ((Sender as TField).isNull) then text := ''
     else
     begin
         if (Sender as TField).asInteger = 0 then
             text := 'VENDA'
         else if (Sender as TField).asInteger = 1 then
            text := 'COMPLEM.'
         else if (Sender as TField).asInteger = 99 then
            text := 'AJUSTE CARGA'
         else if (Sender as TField).asInteger = 98 then
            text := 'AJUSTE ESTOQUE';
     end;
end;

procedure TFrmNewProd.tblFrutaSetText(Sender: TField; const Text: String);
begin
  if DBCBFruta.Items.indexof(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBFruta.Items.Objects[DBCBFruta.Items.indexof(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmNewProd.NovoRecalculaExecute(Sender: TObject);
begin

  oEncapsulaProduto.Reconstrua_Editados();
  //
end;

procedure TFrmNewProd.NovoRecalculaUpdate(Sender: TObject);
var
  ind, i: integer;
  tret: Boolean;
begin
  with oEncapsulaProduto do
  begin
    if (DsDados <> nil) and (DsDados.DataSet <> nil) and
      (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) and
      (not oProdLote.Otable.eof) then
    begin
      //tret := false;
      //tret := (qrTriag_mov.fieldbyName('EDITADO').AsInteger <> -1);
      // end;
      (Sender as TAction).enabled := true;
    end
    else
      (Sender as TAction).enabled := false;
  end;
end;

procedure TFrmNewProd.DBGProdMovEnter(Sender: TObject);
begin
  inherited;
  with Sender as TDBGrid do
    Refresh;
  oEncapsulaProduto.oProdMov.ColocaTotal;
end;

procedure TFrmNewProd.EditaTriagemExecute(Sender: TObject);
// inherited;
var
  oform: TfrmTriagem_Edita;
  objguarde: TObjDoc;
  lvlwidthmain, lvlwidthwind: integer;
  lvlheightmain, lvlheightwind: integer;
  result: integer;
  obeforepost: TDataSetNotifyEvent;
  oprod, olote, osegue: Tconfigura_adoTable;
  i: integer;
  tafterscroll: TDataSetNotifyEvent;
  bMark: TBytes;
begin

  with oEncapsulaProduto do
  begin
    if oProdLote.Otable.RecordCount = 0 then
      exit;

    oform := TfrmTriagem_Edita.Create(Application);
    oform.FormStyle := fsNormal;
    oform.Visible := false;
    // 'Descrição do Material:';

    oprod := Tconfigura_adoTable.Create;
    oprod.PegTable(oProdMov.Otable, 'PRODUTO');
    olote := Tconfigura_adoTable.Create;
    olote.PegTable(oProdLote.Otable, 'LOTE');

    osegue := Tconfigura_adoTable.Create;
    osegue.PegTable(oProdRec.Otable, 'SEGUE');

    oform.AdoLote := oProdLote.Otable;
    oform.AdoProduto := oProdMov.Otable;
    oform.AdoSegue := oProdRec.Otable;

    oform.So_Um_Registro := true;
    // oform.oPesquisa.Linhas.Dado[1,0] := opala;
    oform.btnOk.Visible := true;
    oform.btnCancel.Visible := true;
    oform.Panel1.Visible := false;

    result := oform.ShowModal;
    if (result = mrOk) then
    begin
      // altera o qrtriag_mov que está no filtro...
      if (oform.oMestre <> nil) and (oform.oMestre.Otable <> nil) then
      begin
        if (oform.oMestre.Otable.RecordCount > 0) then
        begin
          if (oform.oMestre.Otable.fieldbyName('ID_LOTE')
            .AsInteger = qrTriag_mov.fieldbyName('ID_LOTE').AsInteger) then
          begin
            qrTriag_mov.Edit;
            for i := 0 to qrTriag_mov.Fields.Count - 1 do
            begin
              if (qrTriag_mov.Fields[i].DisplayName = 'ID') or
                (qrTriag_mov.Fields[i].DisplayName = 'ID_LOTE') then
                continue;
              if (oform.oMestre.Otable.FieldDefs.indexof(qrTriag_mov.Fields[i]
                .DisplayName) < 0) then
                continue;
              qrTriag_mov.fieldbyName(qrTriag_mov.Fields[i].DisplayName).value
                := oform.oMestre.Otable.fieldbyName
                (qrTriag_mov.Fields[i].DisplayName).value;
            end;
            qrTriag_mov.Post;

          end;
        end;
      end;
      oprod.DevolveTable(oProdMov.Otable, 'PRODUTO');
      olote.DevolveTable(oProdLote.Otable, 'LOTE');
      osegue.DevolveTable(oProdRec.Otable, 'SEGUE');

      with oProdLote do
        for i := 0 to Campos.Count - 1 do
          if Campos.Soma[i] then
            Campos.Total[i] := 0;

      with oProdLote do
      begin
        bMark := Otable.GetBookMark;
        Otable.disableControls;
        tafterscroll := Otable.AfterScroll;
        Otable.AfterScroll := nil;
        bMark := Otable.GetBookMark;
        Otable.First;
        while not Otable.eof do
        begin
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                Otable.fieldbyName(Campos.Strings[i]).asFloat;
          end;
          Otable.next;
        end;

        Otable.AfterScroll := tafterscroll;
        Otable.GotoBookMark(bMark);
        Otable.enableControls;
        // tblAssocCalcFields(oProdLote.Otable);
        ColocaTotal;
      end;

      with oProdMov do
        for i := 0 to Campos.Count - 1 do
          if Campos.Soma[i] then
            Campos.Total[i] := 0;

      with oProdMov do
      begin
        Otable.disableControls;
        bMark := Otable.GetBookMark;
        Otable.First;
        while not Otable.eof do
        begin
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                Otable.fieldbyName(Campos.Strings[i]).asFloat;
          end;
          Otable.next;
        end;
        Otable.enableControls;
        Otable.First;
        Otable.GotoBookMark(bMark);
        ColocaTotal;
      end;

    end
    else
    begin
      // retorno sem ok
      oprod.DevolveTable(oProdMov.Otable, 'PRODUTO');
      olote.DevolveTable(oProdLote.Otable, 'LOTE');
      osegue.DevolveTable(oProdRec.Otable, 'SEGUE');
      // retorna
      qrTriag_mov.Edit;
      GraveRegistro(qrTriag_mov, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
      qrTriag_mov.Post;
      // retorna no banco de dados valor to triag_mov antes da edicao...

    end;

  end;
end;

procedure TFrmNewProd.EditaTriagemUpdate(Sender: TObject);
begin
  // inherited;
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (oEncapsulaProduto.CBProduto.ItemIndex <> -1) and
    (UpperCase(DsDados.DataSet.Name) = UpperCase('TabProdLote')) and
    (TobjProd(oEncapsulaProduto.CBProduto.Items.Objects
    [oEncapsulaProduto.CBProduto.ItemIndex]).Conversao <> 0) and
    (not oEncapsulaProduto.oProdLote.Otable.eof) then
  begin
    (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := false;
end;

{ procedure TFrmNewProd.DataSetEdit1Execute(Sender: TObject);
  begin
  if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
  EditeDados.Edite;
  dsDados.Edit;
  end;
  end;
}

{ procedure TFrmNewProd.DataSetEdit1Update(Sender: TObject);
  begin
  if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
  (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
  and not (dsDados.DataSet.State in [dsEdit])
  else
  (Sender as TAction).enabled := false;
  end;
}
{ procedure TFrmNewProd.DataSetInsert1Execute(Sender: TObject);
  begin

  if EditeDados <> nil then
  begin
  EditeDados.Inserte;
  dsDados.Dataset.Insert;

  end;

  end;
}
procedure TFrmNewProd.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and
      not(DsDados.DataSet.state in [dsEdit, dsInsert])
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmNewProd.DataSetDelete1Execute(Sender: TObject);
begin
  DsDados.DataSet.delete;
end;

{ procedure TFrmNewProd.DataSetDelete1Update(Sender: TObject);
  begin
  if (dsDados <> nil)  and (dsDados.Dataset <> nil) then
  (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
  and not (dsDados.DataSet.Bof and dsDados.DataSet.Eof)
  and not (dsDados.DataSet.State in [dsEdit,dsInsert])
  else
  (Sender as TAction).enabled := false;


  end;
}

procedure TFrmNewProd.DataSetPost1Execute(Sender: TObject);
// var
// lNx: Integer;
begin

  if DsDados.DataSet.state in [dsInsert, dsEdit] then
    try
      DsDados.DataSet.Post;
    except
      DsDados.DataSet.Cancel;
    end
  else
    DsDados.DataSet.Cancel;

end;

procedure TFrmNewProd.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmNewProd.DataSetCancel1Execute(Sender: TObject);
begin
  DsDados.DataSet.Cancel;
end;

procedure TFrmNewProd.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

end.
{

  var
  oform: TfrmCadEstoque;
  objGuarde: TObjDOc;
  lvlwidthmain, lvlwidthwind: integer;
  lvlheightmain, lvlheightwind: integer;
  opala: string;
  result: integer;
  obeforepost: TDataSetNotifyEvent;
  begin
  oform := TfrmCadEstoque.Create(Application);
  oform.FormStyle := fsNormal;
  oform.Visible := false;
  // 'Descrição do Material:';
  if oMaterial.oTable.ReCordCount > 0 then
  begin
  // oform.spMonta.Click;

  opala := Palavras(oMaterial.oTable.FieldbyName('HISTORICO').asString, 1);
  oform.ofiltro_extra := ' (SC LIKE ' + QuotedStr('%' + opala + '%') + ') ';
  oform.odesc_extra := Palavras(oMaterial.oTable.FieldbyName('HISTORICO')
  .asString, 4);
  oform.ounid_extra := oMaterial.oTable.FieldbyName('UNID').asString;
  // oform.oPesquisa.Linhas.Dado[1,0] := opala;
  oform.btnOk.Visible := True;
  oform.btnCancel.Visible := True;

  end;
  result := oform.ShowModal;

  Dmadofinan.AtualQuery('CADEST');
  with Dmadofinan.QrCadMat do
  begin
  // if active = false then active := true;
  filtered := false;
  First;
  dbcbItemsMat.Items.clear;
  while not eof do
  begin
  objGuarde := TObjDOc.Create;
  objGuarde.tDoc := FieldbyName('COD').asString;
  objGuarde.tnum := FieldbyName('UNID').asString;
  dbcbItemsMat.Items.AddObject(FieldbyName('Descr').asString, objGuarde);
  next;
  end;
  // Active := false;
  end;

  if (result = mrOk) and (oform.oMestre.oTable.ReCordCount > 0) then
  begin
  //
  if oMaterial.oTable.State in [dsInsert, dsEdit] then
  begin
  oMaterial.oTable.FieldbyName('CODMAT').asString :=
  oform.oMestre.oTable.FieldbyName('COD').asString;
  oMaterial.oTable.FieldbyName('UNID_NOVO').asString :=
  oform.oMestre.oTable.FieldbyName('UNID').asString;
  if (trim(oMaterial.oTable.FieldbyName('UNID_NOVO').asString)
  = trim(oMaterial.oTable.FieldbyName('UNID').asString)) and
  (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat = 0.0) then
  oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat :=
  oMaterial.oTable.FieldbyName('QUANT').asFloat;
  end
  else
  begin
  obeforepost := oMaterial.oTable.BeforePost;
  try
  oMaterial.oTable.BeforePost := nil;
  oMaterial.oTable.DisableControls;
  oMaterial.oTable.Edit;
  oMaterial.oTable.FieldbyName('CODMAT').asString :=
  oform.oMestre.oTable.FieldbyName('COD').asString;
  oMaterial.oTable.FieldbyName('UNID_NOVO').asString :=
  oform.oMestre.oTable.FieldbyName('UNID').asString;
  if (trim(oMaterial.oTable.FieldbyName('UNID_NOVO').asString)
  = trim(oMaterial.oTable.FieldbyName('UNID').asString)) and
  (oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat = 0.0) then
  oMaterial.oTable.FieldbyName('QUANT_NOVO').asFloat :=
  oMaterial.oTable.FieldbyName('QUANT').asFloat;
  oMaterial.oTable.Post;
  finally
  oMaterial.DbGrid.Refresh;
  oMaterial.oTable.EnableControls;
  oMaterial.oTable.BeforePost := obeforepost;
  end;

  end;

  end;
  // oform.Destroy;


}
