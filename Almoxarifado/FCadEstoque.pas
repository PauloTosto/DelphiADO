unit FCadEstoque;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  UformPad2, Menus, ImgList, DBActns, ActnList, Db, ComCtrls, ToolWin,
  NumEdit, StdCtrls, Mask, Buttons, ExtCtrls,  Grids, DBGrids,
  NtableAdo, funcoes_obj,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  // funcoes_trab,
  Funcoes_Edite, DBCtrls, funcoes_prev, funcoes_imprime, funcoes_estoque,
  Data.Win.ADODB, funcoes_server, DBXJSON, funcoes_uti, funcoes_conversao,
  System.Actions, System.Json; // ,funcoes;   //
// dbfuncoes,

type
  TfrmCadEstoque = class(TfrmPadrao2)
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
    ToolButton1: TToolButton;
    PnGrid: TPanel;
    DBGMestre: TDBGrid;
    DsCadEst: TDataSource;
    RgOrdem: TRadioGroup;
    DBCbClassMat: TDBComboBox;
    Imprime: TDataSetInsert;
    TABCADEST: TADODataSet;
    btnOk: TButton;
    btnCancel: TButton;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure tblAssocBeforePost(DataSet: TDataSet);
    procedure tblAssocBeforeDelete(DataSet: TDataSet);
    procedure imprimeExecute(Sender: TObject);
    procedure imprimeUpdate(Sender: TObject);
    procedure tblCLTCadastCODCADSetText(Sender: TField; const Text: String);

    procedure tblLocalCadEstTP_MATSetText(Sender: TField; const Text: String);
    procedure tblLocalCadEstTP_MATGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure tblLocalCadEstTP_MATValidate(Sender: TField);
    // procedure tblLocalCadEstCalcFields(DataSet: TDataSet);
    procedure CadestNewRecord(DataSet: TDataSet);

    procedure ConsultaExecute(Sender: TObject);
    procedure RgOrdemClick(Sender: TObject);
    procedure FormActivate(Sender: TObject);

  private
    procedure Valide_Cod(Sender: TField);

    { Private declarations }
  public
    oPesquisa: TPesquisa;
    Recalcula: Boolean;
    EditeMestre: TArmeEdicao;
    recomece: Boolean;
    oMestre: TAdoFiltroEspecial;
    oImprime: TObjImprime;

    ofiltro_extra : string;
    odesc_extra : string;
    ounid_extra : string;

    procedure FiltroMestre;
    procedure MonteGrids;
    procedure MonteEdits;

    { Public declarations }
  end;

  // ffuncao_Filtro = function(Pagina_Pesq:TTabSheet1; linha : integer; DataSet : TDataSet):boolean;
const
  COD_A = 0;
  DESC_A = 1;
  UNID_A = 2;
  TP_MAT_A = 3;
  DATA_CAD_A = 4;
  QUANT_A = 5;
  VALOR_A = 6;
  CustoMedio_A = 7;
  DATA_A = 8;

var
  frmCadEstoque: TfrmCadEstoque;

implementation

uses u_dmadofinan; // ,u_dmado;

{$R *.DFM}

procedure TfrmCadEstoque.FormCreate(Sender: TObject);
var
  objguarde: TObjDoc;
begin
  visible := true;
  btnOk.Visible := false;
  btnCancel.Visible := false;
  // truques para novo campo
  ofiltro_extra := '';
  odesc_extra := '';
  ounid_extra := '';

  dmadofinan.AtualQuery('CLASSMAT');
  with DBCbClassMat do
  begin
    with dmadofinan.QrClassMat do
    begin
      first;
      while not eof do
      begin
        objguarde := TObjDoc.Create;
        objguarde.tdoc := fieldbyName('Cod').asString;
        Items.AddObject(fieldbyName('Nome_Mat').asString, objguarde);
        next;
      end;
    end;
  end;

  oImprime := TObjImprime.Create;
  dtData1.Date := UltimodiaMes(Date); // EncodeDate(Ano,Mes,Dia);

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.Parent := pnPesquisa;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := 0;
  oPesquisa.Align := alclient;

  TABCADEST := DevolveQuery
    ('SELECT  id, cod, DESCRI , forn, unid, quant, pmedio, punit,' +
    ' data_cad, data, valor, tp_mat FROM CADEST WHERE id = null',
    dmadofinan.PATH_ESCRITOR, '', TABCADEST);

  oMestre := TAdoFiltroEspecial.Create(self);

  with oMestre do
  begin
    oTable := TABCADEST;
    DsCadEst.DataSet := oTable;
    oTable.BeforePost := tblAssocBeforePost;
    oTable.BeforeDelete := tblAssocBeforeDelete;
    oTable.OnNewRecord := CadestNewRecord;
  end;

  TABCADEST.fieldbyName('TP_MAT').OnGetText := tblLocalCadEstTP_MATGetText;
  // TABCADESTtp_mat.OnSetText := tblLocalCadEstTP_MATSetText;
  // TABCADESTtp_mat.OnValidate := tblLocalCadEstTP_MATValidate;

  // TABCADESTcod.OnValidate := Valide_Cod;
  // TABCADESTcod.onSetTExt := tblCLTCadastCODCADSetText;

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  DBGMestre.visible := false;
  oMestre.DbGrid := DBGMestre;

end;

procedure TfrmCadEstoque.FormDestroy(Sender: TObject);
begin
  // visible := false;
  oImprime.Destroy;
  EditeMestre.Destroy;
  oPesquisa.Destroy;
  oMestre.Destroy;
  inherited;
end;

procedure TfrmCadEstoque.spMontaClick(Sender: TObject);

var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin

  if oPesquisa.Pagina['Cadastro'] <> nil then
    exit;
  oPesquisa.linhas.Clear;
  oPesquisa.linhas.Add('COD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Código Material:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

  oPesquisa.linhas.Add('DESCRI');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Descrição do Material:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;
  // rever nov/2012
  oPesquisa.linhas.Add('TP_MAT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Classe de Produto:';
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] :=
    @CompareDescClassMat;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('QUANT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Quantidade:';
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @ADOCompareValor;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := CBValor;
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 1] := EdValor;

  oPesquisa.NovaPagina('Cadastro');
  oPesquisa.Pagina['Cadastro'].Caption := '&1) Cadastro';

  oPesquisa.ActivePageIndex := 0;

end;

procedure TfrmCadEstoque.FiltroMestre;
var
  tmestre: integer;

  i, j, ind: integer;
  datastring, order: string;
  tultAtual: TDateTime;
begin

  // Pegue os Dados Do Filtro e Classifique para a PEsquisa
  // CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);

  with oMestre do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  // if (rgordem.ItemIndex = 0 ) then
  order := 'DESCRI';
  // else
  // order := 'COD';





  datastring := oPesquisa.Criterio['Cadastro'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';


  if (ofiltro_extra <> '') then
     datastring := ofiltro_extra + ' AND ';


  datastring := datastring + '((DATA <= CTOD(''' + Formatdatetime('mm/dd/yyyy',
    dtData1.Date) + ''') ) OR  (DATA = ctod('''')) ) ';

  oMestre.oTable := DevolveQuery('SELECT * FROM CADEST WHERE ' + datastring +
    ' ORDER BY CADEST.' + order, dmadofinan.PATH_ESCRITOR, '', oMestre.oTable);

  if (RgOrdem.ItemIndex = 1) then
    oMestre.oTable.SORT := 'COD';

end;

procedure TfrmCadEstoque.MonteGrids;
var
  campo: TField;
  i: integer;
begin
  with oMestre do
  begin
    Campos.Clear;
    Campos.AddValores('COD', 'Codigo', 6, false, 0);
    Campos.AddValores('DESCRI', 'Descricao do Material', 50, false, 0);
    Campos.AddValores('UNID', 'Unidade', 20, false, 0);
    Campos.AddValores('TP_MAT', 'Classe Produto ', 20, false, 0);
    Campos.AddValores('DATA_CAD', 'Data Cadastro', 10, false, 0);
    Campos.AddValores('QUANT', 'Quant.', 0, false, 0);
    Campos.AddValores('VALOR', 'Vlr Estoque', 0, false, 0);
    // Campos.AddValores('CustoMedio','Custo Medio' ,0,false,0);
    Campos.AddValores('DATA', 'Ult.Compra', 0, false, 0);
  end;
end;

procedure TfrmCadEstoque.RgOrdemClick(Sender: TObject);
begin
  inherited;
  if oMestre.oTable.RecordCount = 0 then
    exit;

  if ((Sender as TRadioGroup).ItemIndex = 1) then
    oMestre.oTable.SORT := 'COD'
  else
    oMestre.oTable.SORT := '';
end;

procedure TfrmCadEstoque.MonteEdits;
begin

  DBCbClassMat.Field.onValidate := tblLocalCadEstTP_MATValidate;
  with EditeMestre do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[COD_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[COD_A]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_Cod;
      Field.onSetTExt := tblCLTCadastCODCADSetText;
      with Field as TStringField do
      begin
        EditMask := '9999';
      end;
    end;

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[DESC_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[DESC_A]);

    Cabecalho[Count - 1, 2] := DBGMestre.Columns[TP_MAT_A].Title.Caption;
    OEdite[Count - 1, 2] := DBCbClassMat;

    Add('');

    Cabecalho[Count - 1, 0] := DBGMestre.Columns[UNID_A].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[UNID_A]);

    Cabecalho[Count - 1, 1] := DBGMestre.Columns[DATA_CAD_A].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[DATA_CAD_A]);

  end;
  EditeMestre.ArmeEdicao;

end;

procedure TfrmCadEstoque.FormActivate(Sender: TObject);
begin
  inherited;
  if ofiltro_extra <> '' then
  begin
     Consulta.Execute;
     ofiltro_extra :='';
  end;
  if odesc_extra <> '' then
  begin
     if (oMestre.oTable.RecordCount > 0) then
     begin
        //odesc_extra := '';
     end
     else
     begin
        DatasetInsert1.Execute;
     end;

  end;


end;

procedure TfrmCadEstoque.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  // if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;

  inherited;
  // Action := CAFree;
end;

procedure TfrmCadEstoque.Valide_Cod(Sender: TField);

  function EmissorExiste(tcampo: string): Boolean;
  var
    arrayjson: TJSonArray;
  begin
    arrayjson := GenericoPesquisaCampo('Select COD FROM CADEST WHERE COD = ''' +
      tcampo + '''', dmadofinan.PATH_ESCRITOR);
    if (arrayjson.Size = 0) then
      result := false
    else
      result := true;
  end;

begin
  with Sender as TStringField do
  begin
    if value = '' then
    begin
      raise EInvalidOp.CreateFmt('Codigo é necessário', []);
      exit;
    end;

    if (DataSet.State in [dsInsert, dsEdit]) and EmissorExiste(value) then
    begin
      raise EInvalidOp.CreateFmt('Codigo  já Existe', []);
    end;
  end;

end;

procedure TfrmCadEstoque.tblAssocBeforePost(DataSet: TDataSet);
var
  str: string;
  arrayjson: TJSonArray;
begin
  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if (Dataset.fieldbyname('TP_MAT').asString = '') or
     (Dataset.fieldbyname('DATA_CAD').asDateTime = DataVazia())
  then
  begin
     ShowMessage('Preencha. Campos Incompletos');
     Abort;
  end;
  odesc_extra := '';
  ounid_extra := '';





  GraveRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'CADEST');

end;

procedure TfrmCadEstoque.tblAssocBeforeDelete(DataSet: TDataSet);
var
  str: string;
begin
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  { str := ConstruaDelete((dataSet as TCustomADODataSet),'CADEST','ID');

    if str <>'' then
    begin
    if not GenericoAdoEdite(str,dmadofinan.PATH_ESCRITOR) then
    ShowMessage('Problemas na Exclusao da tabela:CADEST')
    end;
  }
  DeleteRegistro(DataSet, dmadofinan.PATH_ESCRITOR, 'CADEST');

end;

procedure TfrmCadEstoque.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Cadastro'] = nil then
    exit;

  with oPesquisa.Pagina['Cadastro'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).Parent := self;
          TWinControl(OEdite[i, j]).visible := false;
        end;
  end;

end;

procedure TfrmCadEstoque.imprimeExecute(Sender: TObject);
begin
  oImprime.tipoRelatorio := 'S';
  oImprime.DbGrid := DBGMestre;

  oImprime.empresa := dmadofinan.UD_NOMEFIRMA; // 'M.Libanio S.A.';
  oImprime.Cabecalho := 'LISTAGEM DE MATERIAIS EM ESTOQUE';
  oImprime.Imprime;

end;

procedure TfrmCadEstoque.tblCLTCadastCODCADSetText(Sender: TField;
  const Text: String);
begin
  try
    // if (Text='') then

    (Sender as TStringField).value := ConvertaStr(Text, 4);
  except
    raise;
  end;

end;

procedure TfrmCadEstoque.imprimeUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else

    if (oMestre <> nil) and (not oMestre.oTable.eof) then
    (Sender as TAction).enabled := true
  else
    (Sender as TAction).enabled := false;

end;

procedure TfrmCadEstoque.tblLocalCadEstTP_MATSetText(Sender: TField;
  const Text: String);
begin

  if DBCbClassMat.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbClassMat.Items.Objects[DBCbClassMat.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TfrmCadEstoque.tblLocalCadEstTP_MATGetText(Sender: TField;
  var Text: String; DisplayText: Boolean);
begin
  Text := DescClassMat((Sender as TStringField).value)

end;

procedure TfrmCadEstoque.tblLocalCadEstTP_MATValidate(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if DBCbClassMat.Items.IndexOf(Text) = -1 then
      raise ERangeError.CreateFmt('Classe Mat. Invalido', []);
  end;

end;

{ procedure TfrmCadEstoque.tblLocalCadEstCalcFields(DataSet: TDataSet);
  begin

  with dataset as TTable do
  begin

  If (Fieldbyname('VALOR').asFloat <> 0) and (FieldByName('Quant').asFloat <> 0) then
  Fieldbyname('CustoMedio').asFloat := ptRound((Fieldbyname('VALOR').asFloat/FieldByName('Quant').asFloat),2)
  else
  Fieldbyname('CustoMedio').asFloat := 0;
  END;

  end; }

procedure TfrmCadEstoque.CadestNewRecord(DataSet: TDataSet);
var
  tcod: integer;
  tnum: integer;
begin
  dmadofinan.AtualQuery('CADEST');
  with dmadofinan.QrCadMat do
  begin
    // if active = false then active := true;
    filtered := false;
    SORT := 'COD';
    first;
    tnum := 1;
    while not eof do
    begin
      try
        tcod := strtoint(fieldbyName('COD').asString);
        if (tcod <> tnum) then
        begin
          break;
        end;

      except
      end;

      next;
      INC(tnum);
    end;
    SORT := '';
    first;
  end;
  DataSet.fieldbyName('COD').asString := complete(inttostr(tnum), 4);
  if (odesc_extra <> '') then
  begin
    DataSet.fieldbyName('DESCRI').asString := odesc_extra;
    DataSet.fieldbyName('UNID').asString := ounid_extra;
   // odesc_extra := '';
  end;




end;

procedure TfrmCadEstoque.ConsultaExecute(Sender: TObject);
begin
  oMestre.oTable.DisableControls;

  // if oMestre.Otable.Active = true then   oMestre.Otable.Active := false;

  MonteGrids;


  // oMestre.Otable.Active := true;

  FiltroMestre;

  oMestre.oTable.EnableControls;
  DsCadEst.DataSet.EnableControls;

  DBGMestre.visible := false;
  oMestre.DbGrid.DataSource := DsCadEst;

  DBGMestre.DataSource := DsCadEst;
  dsDados := DsCadEst;

  oMestre.ConfigureDBGrid;

  with DBCbClassMat do
  begin
    // Sorted := true;
    DataSource := DsCadEst;
    DataField := 'TP_MAT';
    CharCase := ecuppercase;
    Field.onSetTExt := tblLocalCadEstTP_MATSetText;
  end;

  with DBGMestre do
  begin
    if width > DBGMestre.Parent.width then
      width := DBGMestre.Parent.width - 12;
    Left := ((DBGMestre.Parent.width - width) div 2) - 1;
  end;

  oMestre.oTable.first;
  oMestre.DbGrid.Refresh;
  // oMestre.ColocaTotal;

  MonteEdits;

  with EditeMestre do
  begin
    EPanel.Parent := PnGrid.Parent;
    Top := PnGrid.Top + 5;
    Left := PnGrid.Left + ((PnGrid.width - EPanel.width) div 2) - 1;
  end;
  recomece := false;
  EditeDados := EditeMestre;
  DBGMestre.visible := true;
  oMestre.DbGrid.SetFocus;

end;

end.
