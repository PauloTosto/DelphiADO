unit FNovoProd;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, Grids,
  DBGrids, StdCtrls, ComCtrls, ToolWin,
  funcoes_hist, UFUNCOES, funcoes_server, funcoes_uti,
  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
  funcoes_trab,   Eventos_produto,
  DBCtrls, ADODB, System.Actions, Eventos_SetGet_text, class_configura_adotable,faltereLoteProduto;
// ,dbfuncoes;         // funcoes,

type
  TFrmNovoProd = class(TFrmPadrao1)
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
    sbPagarGeral: TStatusBar;
    GroupBox3: TGroupBox;
    sbaprop: TStatusBar;
    DBGProdMov: TDBGrid;
    GbMestre: TGroupBox;
    DBGMestre: TDBGrid;
    sbMestre: TStatusBar;
    PnEditar: TPanel;
    DataSource2: TDataSource;
    ImageList3: TImageList;
    MainMenu2: TMainMenu;
    MenuItem9: TMenuItem;
    MenuItem10: TMenuItem;
    MenuItem11: TMenuItem;
    MenuItem12: TMenuItem;
    MenuItem13: TMenuItem;
    MenuItem14: TMenuItem;
    MenuItem15: TMenuItem;
    MenuItem16: TMenuItem;
    DataSource3: TDataSource;
    ImageList4: TImageList;
    MainMenu3: TMainMenu;
    MenuItem17: TMenuItem;
    MenuItem18: TMenuItem;
    MenuItem19: TMenuItem;
    MenuItem20: TMenuItem;
    MenuItem21: TMenuItem;
    MenuItem22: TMenuItem;
    MenuItem23: TMenuItem;
    MenuItem24: TMenuItem;
    DBCBQuadras: TDBComboBox;
    consulta: TDataSetInsert;
    sair: TDataSetInsert;
    tsRec: TTabSheet;
    GroupBox1: TGroupBox;
    StatusBar1: TStatusBar;
    DBGProdRec: TDBGrid;
    sbProdmov: TStatusBar;
    Recalcula: TDataSetInsert;
    ToolButton1: TToolButton;
    tbRecalcula: TToolButton;
    DBCBSetores: TDBComboBox;
    NovoRecalcula: TDataSetInsert;
    sbRecalc: TSpeedButton;
    DBCBSetores2: TDBComboBox;
    SpeedButton1: TSpeedButton;
    ListBox1: TListBox;
    EditaTriagem: TDataSetInsert;
    ToolButton14: TToolButton;
    ToolButton15: TToolButton;
    Armazenamento: TTabSheet;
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

    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure tsMestreEnter(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure tsRecEnter(Sender: TObject);
    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
    procedure Muda_Data(Sender: TField);
    procedure DBGMestreEnter(Sender: TObject);
    procedure RecalculaUpdate(Sender: TObject);
    procedure RecalculaExecute(Sender: TObject);
    procedure tblSetorSetText(Sender: TField; const Text: String);

    procedure NovoRecalculaUpdate(Sender: TObject);
    procedure DBGProdMovEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure EditaTriagemUpdate(Sender: TObject);
    procedure EditaTriagemExecute(Sender: TObject);
    procedure NovoRecalculaExecute(Sender: TObject);

  private
    ultimosetor: string;
    procedure MonteEdits;
    procedure tblQuadraSetText(Sender: TField; const Text: String);
    procedure Valide_Quadra(Sender: TField);
    procedure MudouQuadra(Sender: TField);
    procedure Valide_Setor(Sender: TField);
    // procedure Valide2_Setor(Sender: TField);
    procedure Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
      tSetor: String);
  public
    { Public declarations }
    EditeMestre, EditeProdMov, EditeSetor: TArmeEdicao;

    EditeMestreAlteraTipo: TArmeEdicao;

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
  FrmNovoProd: TFrmNovoProd;

implementation

uses fFiltroNovoProd, u_dmadofinan, ffrmtriagem_Edita;
{$R *.DFM}

procedure TFrmNovoProd.FormCreate(Sender: TObject);
var
  ind1, colunas, linhas: integer;
  ponto: Tpoint;
  objguarde: TObjDoc;
  campo: TField;
begin
  ultimosetor := '';
{$IFDEF MLSA }
  with DBCBSetores do
  begin
    Sorted := true;
    DataSource := FrmFiltroNovoProd.oEncapsulaProduto.DsProdLote;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onsettext := tblSetorSetText;
  end;
  Preencha_CbSetores(TCustomComboBox(DBCBSetores)); // funcoes_prev

  { with dbCbSetores2 do
    begin
    Sorted := true;
    DataSource := FrmFiltroNovoProd.dsProdRec;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onsettext := tblSetorSetText;
    Field.onValidate := Valide2_Setor;
    end;
    SoPreencha_CbSetores(TCustomCOmboBox(dbcbSetores2)); // funcoes_prev
  }

{$ENDIF}
  SetorCorrente := '';

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeMestreAlteraTipo := TArmeEdicao.Create(self, DBGMestre);
  EditeProdMov := TArmeEdicao.Create(self, DBGProdMov);
  // EditeProdRec := TArmeEdicao.Create(self, DBGProdRec);

  with FrmFiltroNovoProd.oEncapsulaProduto.oProdLote do
  begin
    DBGrid := DBGMestre;
    sbTotal := sbMestre;
  end;

  with FrmFiltroNovoProd.oEncapsulaProduto.oProdMov do
  begin
    DBGrid := DBGProdMov;
    sbTotal := sbProdmov;
    sbTotal.Visible := true;
  end;

  with FrmFiltroNovoProd.oEncapsulaProduto.oProdRec do
  begin
    DBGrid := DBGProdRec;
    // sbTotal := sbCoopMov;
  end;

  dsDados := nil;

  Recomece := true;

  with DBCBQuadras do
  begin
    Sorted := true;
    DataSource := FrmFiltroNovoProd.oEncapsulaProduto.dsProdMov;
    DataField := 'QUA';
    CharCase := ecuppercase;
    Field.onsettext := tblQuadraSetText;
    Field.onChange := MudouQuadra;
    onEnter := DBCBQuadrasEnter;
  end;

{$IFDEF MLSA }
  { with FrmFiltroNovoProd do
    begin
    if cbSetor.ItemIndex <> -1 then
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras),TObjDoc(CBSetor.Items.Objects[CBSetor.ItemIndex]).tdoc);

    end; }

{$ELSE}
  with FrmFiltroNovoProd do
  begin
    // if cbSetor.ItemIndex <> -1 then
    // Preencha_CbQuadra_Setor(TCusTomComboBox(DBCBQuadras),TObjDoc(CBSetor.Items.Objects[CBSetor.ItemIndex]).tdoc)
    // else
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras), '');

  end;

{$ENDIF}
end;

const
  TIPOPROD_LOTE = 3;
  TIPOPROD_REC = 2;

procedure TFrmNovoProd.FormActivate(Sender: TObject);
begin
  ultimosetor := '';
  if Recomece = true then
  begin
    pgGeral.Visible := false;
    with FrmFiltroNovoProd.oEncapsulaProduto do
    begin
      oProdLote.DBGrid.DataSource := dsProdLote;
      DBGMestre.DataSource := dsProdLote;

      oProdMov.DBGrid.DataSource := dsProdMov;
      DBGProdMov.DataSource := dsProdMov;

      dsDados := dsProdLote;
      oProdLote.ConfigureDBGrid;

      if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0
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
        with FieldbyName('NQUANT') as TBCDField do
        begin
          EditFormat := '###,##0.00';
          DisplayFormat := '###,##0.00';
        end;
        with FieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldbyName('QUANT_FR') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldbyName('QUANT_PA') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldbyName('QUANT_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldbyName('QUANT_PA_RI') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
        end;
        with FieldbyName('QUA') as TStringField do
          EditMask := '999;1; ';
      end;

      oProdLote.ColocaTotal;
      // oProdMov.ColocaTotal;

      { with oProdRec.oTable do
        begin
        with FieldbyName('SCS') as TBCDField do
        begin
        EditFormat :=    '#0';
        DisplayFormat := '#0';
        end;
        end; }
      if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0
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

    { with EditeProdRec do
      begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
      end;
    }
    // Recomece := false;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;
    // FrmFiltroNovoProd.oProdLote.DbGrid.SetFocus;
    EditeDados := EditeMestre;
    Recomece := false;

  end;

end;

procedure TFrmNovoProd.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if (dsDados <> nil) and not(dsDados.DataSet.state in [dsBrowse]) then
    abort;
  inherited;

end;

procedure TFrmNovoProd.Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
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
    dmadofinan.qrQuadras.Filtered := true;

    with dmadofinan.qrQuadras do
    begin
      First;
      while (not eof) do
      begin
        if (FieldbyName('FIM').AsDateTime > strtodate('01/01/1900')) then
        begin
          next;
          continue;
        end;
        guarde := TObjDoc.Create;
        guarde.tDoc := FieldbyName('QUA').AsString;
        Items.AddObject(FieldbyName('QUA').AsString, guarde);
        next;
      end;
      Filtered := false;
    end;
  end;

end;

procedure TFrmNovoProd.SairUpdate(Sender: TObject);

begin

  if (dsDados <> nil) and (dsDados.DataSet <> nil) then
  begin
    if (dsDados.DataSet.state in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNovoProd.ConsultaExecute(Sender: TObject);
begin
  if (dsDados <> nil) and not(dsDados.DataSet.state in [dsBrowse]) then
    exit;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;
  FrmFiltroNovoProd.Show;

end;

procedure TFrmNovoProd.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmNovoProd.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmNovoProd.FormDestroy(Sender: TObject);
begin
  inherited;
  EditeMestre.Free;
  EditeProdMov.Free;
  // EditeProdRec.Free;
  EditeMestreAlteraTipo.Free;
end;

procedure TFrmNovoProd.MonteEdits;
begin

  with FrmFiltroNovoProd.oEncapsulaProduto.DBCBTipoProdLote do
  begin
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  with FrmFiltroNovoProd.oEncapsulaProduto.DBCBTipoProdLote_edita do
  begin
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  // dbCBGlebas.Field.onValidate := Valide_Gleba;
  DBCBQuadras.Field.onValidate := Valide_Quadra;

  // {$IFDEF MLSA}
  DBCBSetores.Field.onValidate := Valide_Setor;
  with EditeMestre do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := 'Setor';
    OEdite[Count - 1, 0] := DBCBSetores;

    if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
      [FrmFiltroNovoProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := FrmFiltroNovoProd.oEncapsulaProduto.DBCBTipoProdLote;
      // CrieDBEDit(DBGMestre.Columns[TIPO_PROD_mst]);

    end;

    ArmeEdicao;
  end;

  with EditeMestreAlteraTipo do
  begin
    Clear;

    if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
      [FrmFiltroNovoProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := FrmFiltroNovoProd.oEncapsulaProduto.DBCBTipoProdLote_edita;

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

  end;

  { with FrmFiltroNovoProd.DBCBTipoProd do
    begin
    Sorted := true;
    DataSource := DBGProdRec.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
    end;

    with EditeProdRec do
    begin
    Clear;
    if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
    [FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0 then
    begin

    Add('');

    Cabecalho[Count - 1, 0] := DBGProdRec.Columns[DATA_ProdRec].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdRec.Columns[DATA_ProdRec]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
    Field.onChange := Muda_Data;
    end;


    // Cabecalho[Count-1,1] := DBGProdRec.Columns[Setor_ProdRec].Title.caption;
    // OEdite[Count-1,1] := DBCBSetores2;

    Add('');

    Cabecalho[Count - 1, 0] := DBGProdRec.Columns[QUANT_ProdREc]
    .Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdRec.Columns[QUANT_ProdREc]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
    Field.onsettext := SetEdit_AtualTotal;
    // Field.onChange := Change_AtualTotal;
    Width := Width + (2 * 6);
    end;

    Add('');

    Cabecalho[Count - 1, 0] := DBGProdRec.Columns[TIPO_ProdREc].Title.caption;
    OEdite[Count - 1, 0] := FrmFiltroNovoProd.DBCBTipoProd;

    end;
    end;
  }
  EditeProdMov.ArmeEdicao;
  // EditeProdRec.ArmeEdicao;

end;

procedure TFrmNovoProd.MudouQuadra(Sender: TField);
var
  ind: integer;
  oListaREg: TRegProd;

begin

  with Sender as TStringField do
  begin
    if DataSet.state in [dsEdit] then

      with FrmFiltroNovoProd.oEncapsulaProduto do
      begin
        // if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0 then
        with oProdLote.Otable do
        begin
          ind := ListaLote.indexof(FieldbyName('PROD').AsString +
            FieldbyName('SAFRA').AsString + FieldbyName('LOTE').AsString +
            FieldbyName('SETOR').AsString);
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

procedure TFrmNovoProd.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBSetores.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBSetores.Items.Objects[DBCBSetores.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBSetores), Text) = -1 then
      raise ERangeError.CreateFmt('Setor Invalido', []);
  end;
end;

procedure TFrmNovoProd.SetEdit_AtualTotal(Sender: TField; const Text: String);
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
    with FrmFiltroNovoProd.oEncapsulaProduto do
    begin
      with oProdLote.Otable do
      begin
        ind := ListaLote.indexof(FieldbyName('PROD').AsString +
          FieldbyName('SAFRA').AsString + FieldbyName('LOTE').AsString +
          FieldbyName('SETOR').AsString);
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
        if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0
        then
          oListaREg.Natura := oListaREg.Natura - value
        else
          oListaREg.Benef := oListaREg.Benef - value;
        // soma tvalor

        if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0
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
            if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex])
              .Conversao <> 0 then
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

procedure TFrmNovoProd.SpeedButton1Click(Sender: TObject);
begin
  inherited;
  if ListBox1.Visible then
    ListBox1.Visible := false
  else
    ListBox1.Visible := true;
end;

procedure TFrmNovoProd.Muda_Data(Sender: TField);
var

  ind: integer;
  oListaREg: TRegProd;
begin
  with FrmFiltroNovoProd.oEncapsulaProduto do
  begin
    with oProdLote.Otable do
      ind := ListaLote.indexof(FieldbyName('PROD').AsString +
        FieldbyName('SAFRA').AsString + FieldbyName('LOTE').AsString +
        FieldbyName('SETOR').AsString);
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

procedure TFrmNovoProd.pgGeralEnter(Sender: TObject);
begin
  SelectNext(Sender as TWincontrol, true, true);

end;

procedure TFrmNovoProd.DBCBQuadrasEnter(Sender: TObject);
begin

{$IFDEF MLSA}
 with FrmFiltroNovoProd.oEncapsulaProduto do
 begin
  if (not(oProdLote.Otable.FieldbyName('SETOR').isNull)) and
    (oProdLote.Otable.FieldbyName('SETOR').AsString <>
    SetorCorrente) then
  begin
    SetorCorrente := oProdLote.Otable.FieldbyName
      ('SETOR').AsString;
    Preencha_CbQuadra_Setor(TCustomComboBox(Sender), SetorCorrente);
  end;
 end;
{$ENDIF}
end;

procedure TFrmNovoProd.tblQuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := complete(trim(Text), TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNovoProd.Valide_Quadra(Sender: TField);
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

procedure TFrmNovoProd.GbMestreEnter(Sender: TObject);
begin
  inherited;
  EditeDados := EditeMestre;
  dsDados := FrmFiltroNovoProd.oEncapsulaProduto.DsProdLote;
  DBGMestre.setFocus;

end;

procedure TFrmNovoProd.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: integer;

begin
  if (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestre;
  end;

  // {$IFDEF MLSA }
  // dbCbQuadras.Items.Clear;
  // inherited;
  // {$ELSE}
  // dsDados.DataSet.Append;
  // DS.DataSet.Append;

  // dsDados.DataSet.Post;
  // {$ENDIF}
  // end
  // else
  // begin
  if EditeDados <> nil then
  begin
    EditeDados.Inserte;
    dsDados.DataSet.Append;
  end;
  // end;

end;

procedure TFrmNovoProd.DataSetEdit1Execute(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestreAlteraTipo;
  end;

  inherited;

end;

procedure TFrmNovoProd.DataSetEdit1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin

    if TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
      [FrmFiltroNovoProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      (Sender as TAction).enabled := true;

    end
    else
      (Sender as TAction).enabled := false;
    // if  then

  end
  else
    inherited;
end;

procedure TFrmNovoProd.DataSetDelete1Update(Sender: TObject);
begin
  with FrmFiltroNovoProd.oEncapsulaProduto do
  begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin
    if (not oProdMov.Otable.eof) or
      (not oProdRec.Otable.eof) then
      (Sender as TAction).enabled := false
    else
      inherited;
  end
  else
  begin
    if (dsDados <> nil) and
      (UpperCase(dsDados.DataSet.Name) = UpperCase('TABPRODREC')) then
      (Sender as TAction).enabled := false
    else
      inherited;

  end;

  end;
end;

procedure TFrmNovoProd.tsMestreEnter(Sender: TObject);
begin
  inherited;
  DBGProdMov.setFocus;
  // FrmFiltroNovoProd.dsProdMov.DataSet.FieldbyName('NQUANT').onsettext :=
  // SetEdit_AtualTotal;
  // FrmFiltroNovoProd.dsProdMov.DataSet.FieldbyName('DATAE').onChange :=
  // Muda_Data;
  EditeDados := EditeProdMov;
  dsDados := FrmFiltroNovoProd.oEncapsulaProduto.dsProdMov;

end;

procedure TFrmNovoProd.tsRecEnter(Sender: TObject);
begin
  inherited;
  DBGProdRec.setFocus;
  // FrmFiltroNovoProd.dsProdRec.DataSet.FieldbyName('QUANT').onsettext :=
  // SetEdit_AtualTotal;
  // FrmFiltroNovoProd.dsProdRec.DataSet.FieldbyName('DATA').onChange := Muda_Data;
  // EditeDados := EditeProdRec;
  EditeDados := nil;
  dsDados := FrmFiltroNovoProd.oEncapsulaProduto.dsProdRec;

end;

procedure TFrmNovoProd.DBGMestreEnter(Sender: TObject);
var
  ind: integer;
begin
  inherited;

end;

procedure TFrmNovoProd.RecalculaUpdate(Sender: TObject);
var
  ind: integer;
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  // and (TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects[FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0) then
  begin
    with FrmFiltroNovoProd.oEncapsulaProduto do
    begin
      with (dsDados.DataSet) do
        ind := ListaLote.indexof(FieldbyName('PROD').AsString +
          FieldbyName('SAFRA').AsString + FieldbyName('LOTE').AsString +
          FieldbyName('SETOR').AsString);
      if (ind <> -1) and TRegProd(ListaLote.Objects[ind]).mudou then
      begin
        (Sender as TAction).enabled := false;
        AltereLote(dsDados.DataSet);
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

procedure TFrmNovoProd.RecalculaExecute(Sender: TObject);
var
  ind: integer;
  oldcursor: TCursor;
  bMark: TBytes;
begin
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  with FrmFiltroNovoProd.oEncapsulaProduto do
  begin
    if (oProdLote.Otable.RecordCount = 0) then
    begin
      Screen.Cursor := oldcursor;
      exit;
    end;
    with (dsProdLote.DataSet) do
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
        ind := ListaLote.indexof(FieldbyName('PROD').AsString +
          FieldbyName('SAFRA').AsString + FieldbyName('LOTE').AsString +
          FieldbyName('SETOR').AsString);
        if ind = -1 then
        begin
          next;
          continue;
        end;
        FiltroProdMov_Recalcula(dsProdLote.DataSet);
        // Memo1.
        ListBox1.Items.Add('Safra:' + FieldbyName('SAFRA').AsString +
          '   Setor:' + FieldbyName('SETOR').AsString + '   Lote:' +
          FieldbyName('LOTE').AsString);
        AltereLote(dsProdLote.DataSet);
        //tblAssocCalcFields(dsProdLote.DataSet);
        next;
      end;
      ListBox1.Visible := true;
      SpeedButton1.Visible := true;
      Lig_Mensagem := true;
      // Memo1.Visible := false;
      GotoBookMark(bMark);
      FiltroProdMov(dsProdLote.DataSet);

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
      if (TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
        [FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0) then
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

procedure TFrmNovoProd.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNovoProd.NovoRecalculaExecute(Sender: TObject);
begin

frmFiltroNovoProd.oEncapsulaProduto.Reconstrua_Editados();
  //
end;

procedure TFrmNovoProd.NovoRecalculaUpdate(Sender: TObject);
var
  ind, i: integer;
  tret: Boolean;
begin
with frmFiltroNovoProd.oEncapsulaProduto do
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote'))
    and (not oProdLote.Otable.eof) then
  begin
    tret := false;
    //with FrmFiltroNovoProd do
   // begin
      {if oPesquisa.Pagina['Geral'] <> nil then
        with oPesquisa.Pagina['Geral'] do
          for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
            begin
              tret := true;
              break;
            end;
          end;  }
       tret := (qrTriag_mov.FieldByName('EDITADO').AsInteger <> -1);
    //end;
    (Sender as TAction).enabled := tret;
  end
  else
    (Sender as TAction).enabled := false;
end;
end;

procedure TFrmNovoProd.DBGProdMovEnter(Sender: TObject);
begin
  inherited;
  with Sender as TDBGrid do
    Refresh;
  FrmFiltroNovoProd.oEncapsulaProduto.oProdMov.ColocaTotal;
end;

procedure TFrmNovoProd.EditaTriagemExecute(Sender: TObject);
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

with FrmFiltroNovoProd.oEncapsulaProduto do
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
        if (oform.oMestre.Otable.FieldbyName('ID_LOTE')
          .AsInteger = qrTRIAG_MOV.FieldbyName('ID_LOTE')
          .AsInteger) then
        begin

            qrTRIAG_MOV.Edit;
            for i := 0 to qrTRIAG_MOV.Fields.Count - 1 do
            begin
              if (qrTRIAG_MOV.Fields[i].DisplayName = 'ID') or
                (qrTRIAG_MOV.Fields[i].DisplayName = 'ID_LOTE') then
                continue;
              if (oform.oMestre.Otable.FieldDefs.indexof(qrTRIAG_MOV.Fields[i]
                .DisplayName) < 0) then
                continue;
              qrTRIAG_MOV.FieldbyName(qrTRIAG_MOV.Fields[i].DisplayName).value
                := oform.oMestre.Otable.FieldbyName
                (qrTRIAG_MOV.Fields[i].DisplayName).value;
            end;
            qrTRIAG_MOV.Post;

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
              Otable.FieldbyName(Campos.Strings[i]).asFloat;
        end;
        Otable.next;
      end;

      Otable.AfterScroll := tafterscroll;
      Otable.GotoBookMark(bMark);
      Otable.enableControls;
     // FrmFiltroNovoProd.tblAssocCalcFields(FrmFiltroNovoProd.oProdLote.Otable);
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
              Otable.FieldbyName(Campos.Strings[i]).asFloat;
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
    qrTRIAG_MOV.Edit;
    GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO,
      'TRIAG_MOV');
    qrTRIAG_MOV.Post;
    // retorna no banco de dados valor to triag_mov antes da edicao...

  end;

end;
end;

procedure TFrmNovoProd.EditaTriagemUpdate(Sender: TObject);
begin
  // inherited;
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote')) and
    (TobjProd(FrmFiltroNovoProd.CBProdutos.Items.Objects
    [FrmFiltroNovoProd.CBProdutos.ItemIndex]).Conversao <> 0) and
    (not FrmFiltroNovoProd.oEncapsulaProduto.oProdLote.Otable.eof) then
  begin
    (Sender as TAction).enabled := true;
  end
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
  oform.ofiltro_extra := ' (DESC LIKE ' + QuotedStr('%' + opala + '%') + ') ';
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
