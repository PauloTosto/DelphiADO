unit FProd;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, Grids,
  DBGrids, StdCtrls, ComCtrls, ToolWin,
  funcoes_hist, UFUNCOES, funcoes_server, funcoes_uti,
  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
  funcoes_trab,
  DBCtrls, ADODB, System.Actions, Eventos_SetGet_text;
// ,dbfuncoes;         // funcoes,

type
  TFrmProd = class(TFrmPadrao1)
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
    EditeMestre, EditeProdMov, EditeProdRec, EditeSetor: TArmeEdicao;

    EditeMestreAlteraTipo: TArmeEdicao;

    EditeDados : TArmeEdicao;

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
  FrmProd: TFrmProd;

implementation

uses fFiltroProd, u_dmadofinan; // , DmTrabalho;
{$R *.DFM}

procedure TFrmProd.FormCreate(Sender: TObject);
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
    DataSource := frmFiltroProd.dsProdLote;
    DataField := 'SETOR';
    CharCase := ecuppercase;
    Field.onsettext := tblSetorSetText;
  end;
  Preencha_CbSetores(TCustomComboBox(DBCBSetores)); // funcoes_prev

  { with dbCbSetores2 do
    begin
    Sorted := true;
    DataSource := frmFiltroProd.dsProdRec;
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
  EditeProdRec := TArmeEdicao.Create(self, DBGProdRec);

  with frmFiltroProd.oProdLote do
  begin
    DBGrid := DBGMestre;
    sbTotal := sbMestre;
  end;

  with frmFiltroProd.oProdMov do
  begin
    DBGrid := DBGProdMov;
    sbTotal := sbProdmov;
    sbTotal.Visible := true;
  end;

  with frmFiltroProd.oProdRec do
  begin
    DBGrid := DBGProdRec;
    // sbTotal := sbCoopMov;
  end;

  dsDados := nil;

  Recomece := true;

  with DBCBQuadras do
  begin
    Sorted := true;
    DataSource := frmFiltroProd.dsProdMov;
    DataField := 'QUA';
    CharCase := ecuppercase;
    Field.onsettext := tblQuadraSetText;
    Field.onChange := MudouQuadra;
    onEnter := DBCBQuadrasEnter;
  end;

{$IFDEF MLSA }
  { with frmfiltroProd do
    begin
    if cbSetor.ItemIndex <> -1 then
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras),TObjDoc(CBSetor.Items.Objects[CBSetor.ItemIndex]).tdoc);

    end; }

{$ELSE}
  with frmFiltroProd do
  begin
    // if cbSetor.ItemIndex <> -1 then
    // Preencha_CbQuadra_Setor(TCusTomComboBox(DBCBQuadras),TObjDoc(CBSetor.Items.Objects[CBSetor.ItemIndex]).tdoc)
    // else
    Preencha_CbQuadra_Setor(TCustomComboBox(DBCBQuadras), '');

  end;

{$ENDIF}
end;

const
  TIPOPROD_LOTE = 9;
  TIPOPROD_REC = 2;

procedure TFrmProd.FormActivate(Sender: TObject);
begin
  ultimosetor := '';
  if Recomece = true then
  begin
    pgGeral.Visible := false;
    with frmFiltroProd do
    begin
      oProdLote.DBGrid.DataSource := frmFiltroProd.dsProdLote;
      DBGMestre.DataSource := frmFiltroProd.dsProdLote;


      dsDados := frmFiltroProd.dsProdLote;
      oProdLote.ConfigureDBGrid;

      if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0
      then
      begin

        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Title.Alignment :=
          taLeftJustify;
        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Width :=
          (oProdLote.Campos.tamanho[TIPOPROD_LOTE] * 6);
        oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Alignment := taLeftJustify;

      end;

      with DBGMestre do
      begin
        Left := ((DBGMestre.parent.Width - Width) div 2) - 1;
      end;



      oProdMov.DBGrid.DataSource := frmFiltroProd.dsProdMov;
      DBGProdMov.DataSource := frmFiltroProd.dsProdMov;

      oProdMov.ConfigureDBGrid;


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
          {if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0 then
             onsettext := SetEdit_AtualTotal
          else
             onsettext := nil;}
        end;
        with FieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '###,##0.000';
          DisplayFormat := '###,##0.000';
          {if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao = 0 then
             onsettext := SetEdit_AtualTotal
          else
             onsettext := nil;}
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
      if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0
      then
      begin
        tsRec.TabVisible := true;
        oProdRec.DBGrid.DataSource := frmFiltroProd.dsProdRec;
        DBGProdRec.DataSource := frmFiltroProd.dsProdRec;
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

    with EditeProdRec do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    // Recomece := false;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;
    // frmFiltroProd.oProdLote.DbGrid.SetFocus;
    EditeDados := EditeMestre;
    Recomece := false;

  end;

end;

procedure TFrmProd.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if (dsDados <> nil) and not(dsDados.DataSet.state in [dsBrowse]) then
    abort;
  inherited;

end;

procedure TFrmProd.Preencha_CbQuadra_Setor(var CbQuadra: TCustomComboBox;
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

procedure TFrmProd.SairUpdate(Sender: TObject);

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

procedure TFrmProd.ConsultaExecute(Sender: TObject);
begin
  if (dsDados <> nil) and not(dsDados.DataSet.state in [dsBrowse]) then
    exit;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;
  frmFiltroProd.Show;

end;

procedure TFrmProd.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmProd.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmProd.FormDestroy(Sender: TObject);
begin
  inherited;
  EditeMestre.Free;
  EditeProdMov.Free;
  EditeProdRec.Free;
  EditeMestreAlteraTipo.Free;
end;

procedure TFrmProd.MonteEdits;
begin

  with frmFiltroProd.DBCBTipoProdLote do
  begin
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  with frmFiltroProd.DBCBTipoProdLote_edita do
  begin
    Sorted := true;
    DataSource := DBGMestre.DataSource;
    DataField := 'TIPOPROD';
    CharCase := ecuppercase;
    // onEnter := DBCbModeloEnter; // Padrao
  end;

  // dbCBGlebas.Field.onValidate := Valide_Gleba;
  DBCBQuadras.Field.onValidate := Valide_Quadra;

//{$IFDEF MLSA}
  DBCBSetores.Field.onValidate := Valide_Setor;
  with EditeMestre do
  begin
    Clear;
    Add('');
    Cabecalho[Count - 1, 0] := 'Setor';
    OEdite[Count - 1, 0] := DBCBSetores;

    if TobjProd(frmFiltroProd.CBProdutos.Items.Objects
      [frmFiltroProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := frmFiltroProd.DBCBTipoProdLote;
      // CrieDBEDit(DBGMestre.Columns[TIPO_PROD_mst]);

    end;

    ArmeEdicao;
  end;

  with EditeMestreAlteraTipo do
  begin
    Clear;

    if TobjProd(frmFiltroProd.CBProdutos.Items.Objects
      [frmFiltroProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      Add('');
      Cabecalho[Count - 1, 0] := 'Tipo Produto';
      OEdite[Count - 1, 0] := frmFiltroProd.DBCBTipoProdLote_edita;

    end;

    ArmeEdicao;
  end;

//{$ENDIF}
  with EditeProdMov do
  begin
    Clear;




    Add('');

    Cabecalho[Count - 1, 0] := DBGProdMov.Columns[DATAE_ProdMov].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdMov.Columns[DATAE_ProdMov]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      TDateField(Field).onChange := Muda_Data;
    end;



    Cabecalho[Count - 1, 1] := DBGProdMov.Columns[QUADRA_ProdMov].Title.caption;
    OEdite[Count - 1, 1] := DBCBQuadras;



      Add('');
    Cabecalho[Count - 1, 0] := DBGProdMov.Columns[QUANT_ProdMov].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGProdMov.Columns[QUANT_ProdMov]);

    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Width := Width + (2 * 6);
      TBCDField(Field).onsettext := SetEdit_AtualTotal;
    end;




     //tirei

  end;

  with frmFiltroProd.DBCBTipoProd do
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
    if TobjProd(frmFiltroProd.CBProdutos.Items.Objects
      [frmFiltroProd.CBProdutos.ItemIndex]).Conversao <> 0 then
    begin

      Add('');

      Cabecalho[Count - 1, 0] := DBGProdRec.Columns[DATA_ProdRec].Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGProdRec.Columns[DATA_ProdRec]);
      with OEdite[Count - 1, 0] as TDBEdit do
      begin
        TDateField(Field).onChange := Muda_Data;
      end;


      // Cabecalho[Count-1,1] := DBGProdRec.Columns[Setor_ProdRec].Title.caption;
      // OEdite[Count-1,1] := DBCBSetores2;

      Add('');

      Cabecalho[Count - 1, 0] := DBGProdRec.Columns[QUANT_ProdREc]
        .Title.caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGProdRec.Columns[QUANT_ProdREc]);
      with OEdite[Count - 1, 0] as TDBEdit do
      begin
        TBCDField(Field).onsettext := SetEdit_AtualTotal;
        // Field.onChange := Change_AtualTotal;
        Width := Width + (2 * 6);
      end;

      Add('');

      Cabecalho[Count - 1, 0] := DBGProdRec.Columns[TIPO_ProdREc].Title.caption;
      OEdite[Count - 1, 0] := frmFiltroProd.DBCBTipoProd;
      { CrieDBEDit(DBGProdREc.Columns[TIPO_ProdRec]);
        with OEdite[Count-1,0] as TDBEdit do
        begin
        // Field.onSetText := SetEdit_AtualTotal;
        //     Field.onChange := Change_AtualTotal;
        width := width + (2 * 6);
        end;
      }

    end;
  end;

  EditeProdMov.ArmeEdicao;
  EditeProdRec.ArmeEdicao;

end;

procedure TFrmProd.MudouQuadra(Sender: TField);
var
  ind: integer;
  oListaREg: TRegProd;

begin

  with Sender as TStringField do
  begin
    if DataSet.state in [dsEdit] then

      with frmFiltroProd do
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

procedure TFrmProd.Valide_Setor(Sender: TField);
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

procedure TFrmProd.SetEdit_AtualTotal(Sender: TField; const Text: String);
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
    with frmFiltroProd do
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
        if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0
        then
          oListaREg.Natura := oListaREg.Natura - value
        else
          oListaREg.Benef := oListaREg.Benef - value;
        // soma tvalor

        if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Conversao <> 0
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
            if TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex])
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

procedure TFrmProd.SpeedButton1Click(Sender: TObject);
begin
  inherited;
  if ListBox1.Visible then
    ListBox1.Visible := false
  else
    ListBox1.Visible := true;
end;

procedure TFrmProd.Muda_Data(Sender: TField);
var

  ind: integer;
  oListaREg: TRegProd;
begin
  with frmFiltroProd do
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

procedure TFrmProd.pgGeralEnter(Sender: TObject);
begin
  SelectNext(Sender as TWincontrol, true, true);

end;

procedure TFrmProd.DBCBQuadrasEnter(Sender: TObject);
begin

{$IFDEF MLSA}
  if (not(frmFiltroProd.oProdLote.Otable.FieldbyName('SETOR').isNull)) and
    (frmFiltroProd.oProdLote.Otable.FieldbyName('SETOR').AsString <>
    SetorCorrente) then
  begin
    SetorCorrente := frmFiltroProd.oProdLote.Otable.FieldbyName
      ('SETOR').AsString;
    Preencha_CbQuadra_Setor(TCustomComboBox(Sender), SetorCorrente);
  end;
{$ENDIF}
end;

procedure TFrmProd.tblQuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := complete(trim(Text), TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmProd.Valide_Quadra(Sender: TField);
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

procedure TFrmProd.GbMestreEnter(Sender: TObject);
begin
  inherited;
  EditeDados := EditeMestre;
  dsDados := frmFiltroProd.dsProdLote;
  DBGMestre.setFocus;

end;

procedure TFrmProd.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: integer;

begin
  if (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestre;
  end;

//{$IFDEF MLSA }
    // dbCbQuadras.Items.Clear;
//    inherited;
//{$ELSE}
   // dsDados.DataSet.Append;
    //DS.DataSet.Append;

   // dsDados.DataSet.Post;
//{$ENDIF}
  //end
  //else
  //begin
    if EditeDados <> nil then
    begin
      EditeDados.Inserte;
      dsDados.DataSet.Append;
    end;
  //end;

end;

procedure TFrmProd.DataSetEdit1Execute(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin
    EditeDados := EditeMestreAlteraTipo;
  end;

 // inherited;
 if (EditeDados <> nil) and (dsDados <> nil) then  // pecando por excesso
  begin
      EditeDados.Edite;
      dsDados.Edit;
  end;

end;

procedure TFrmProd.DataSetEdit1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin

    if TobjProd(frmFiltroProd.CBProdutos.Items.Objects
      [frmFiltroProd.CBProdutos.ItemIndex]).cod = '  1' then
    begin
      (Sender as TAction).enabled := true;

    end
    else
      (Sender as TAction).enabled := false;
    // if  then

  end
  else
     if (EditeDados <> nil) and (dsDados <> nil) and (DsDados.Dataset <> nil) then
   (Sender as TAction).Enabled := dsDados.DataSet.Active and dsDados.DataSet.CanModify
        and not (dsDados.DataSet.State in [dsEdit])
   else
   (Sender as TAction).enabled := false;

end;

procedure TFrmProd.DataSetDelete1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase(dsDados.DataSet.Name)
    = UpperCase('TabProdLote')) then
  begin
    if (not frmFiltroProd.oProdMov.Otable.eof) or
      (not frmFiltroProd.oProdRec.Otable.eof) then
      (Sender as TAction).enabled := false
    else
      inherited;
  end
  else
    inherited;

end;

procedure TFrmProd.tsMestreEnter(Sender: TObject);
begin

  DBGProdMov.setFocus;

  if TobjProd(frmFiltroProd.CbProdutos.Items.Objects[frmFiltroProd.CbProdutos.ItemIndex]).Conversao <> 0 then
  begin
     frmFiltroProd.oProdMov.oTable.FindField('NQUANT').onsettext := SetEdit_AtualTotal;
     frmFiltroProd.oProdMov.oTable.FindField('QUANT').onsettext := nil;
  end
  else
  begin
     TBCDField(frmFiltroProd.oProdMov.oTable.FindField('QUANT')).onsettext := SetEdit_AtualTotal;
     frmFiltroProd.oProdMov.oTable.FindField('NQUANT').onsettext := nil;
  end;

  TDateField(frmFiltroProd.oProdMov.oTable.FindField('DATAE')).onChange := Muda_Data;
  DBCBQuadras.Field.onValidate := Valide_Quadra;


  EditeDados := EditeProdMov;
  dsDados := frmFiltroProd.dsProdMov;




end;

procedure TFrmProd.tsRecEnter(Sender: TObject);
begin
  DBGProdRec.setFocus;
//  frmFiltroProd.dsProdRec.DataSet.FieldByName('QUANT').onsettext := SetEdit_AtualTotal;
 // frmFiltroProd.dsProdRec.DataSet.FieldByName('DATA').onChange := Muda_Data;
  EditeDados := EditeProdRec;
  dsDados := frmFiltroProd.dsProdRec;

end;

procedure TFrmProd.DBGMestreEnter(Sender: TObject);
var
  ind: integer;
begin
  inherited;

end;

procedure TFrmProd.RecalculaUpdate(Sender: TObject);
var
  ind: integer;
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote')) then
  // and (TobjProd(frmFiltroProd.CBProdutos.Items.Objects[frmFiltroProd.CBProdutos.ItemIndex]).Conversao <> 0) then
  begin
    with frmFiltroProd do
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

procedure TFrmProd.RecalculaExecute(Sender: TObject);
var
  ind: integer;
  oldcursor: TCursor;
  bMark: TBytes;
begin
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  with frmFiltroProd do
  begin
    if oProdLote.Otable.eof then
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
        tblAssocCalcFields(dsProdLote.DataSet);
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
      if (TobjProd(frmFiltroProd.CBProdutos.Items.Objects
        [frmFiltroProd.CBProdutos.ItemIndex]).Conversao <> 0) then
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

procedure TFrmProd.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmProd.NovoRecalculaUpdate(Sender: TObject);
var
  ind, i: integer;
  tret: Boolean;
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (UpperCase(dsDados.DataSet.Name) = UpperCase('TabProdLote'))
  // and (TobjProd(frmFiltroProd.CBProdutos.Items.Objects[frmFiltroProd.CBProdutos.ItemIndex]).Conversao <> 0)
    and (not frmFiltroProd.oProdLote.Otable.eof) then
  begin
    tret := false;
    with frmFiltroProd do
    begin
      if oPesquisa.Pagina['Geral'] <> nil then
        with oPesquisa.Pagina['Geral'] do
          for i := 0 to NumLinhas - 1 do
          begin
            if checked[i] and (variavel[i, 0] <> '') then
            begin
              tret := true;
              break;
            end;
          end;
    end;
    (Sender as TAction).enabled := not tret;
  end
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmProd.DBGProdMovEnter(Sender: TObject);
begin
  inherited;
  with Sender as TDBGrid do
    Refresh;
  frmFiltroProd.oProdMov.ColocaTotal;
end;

end.
