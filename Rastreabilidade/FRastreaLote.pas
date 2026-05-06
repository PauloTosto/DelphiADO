unit FRastreaLote;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Menus, ImgList, DBActns, ActnList, Db, ExtCtrls, Grids,
  DBGrids, StdCtrls, ComCtrls, ToolWin,
  funcoes_hist, UFUNCOES, funcoes_server, funcoes_uti,
  Mask, NumEdit, funcoes_obj, funcoes_prev, Funcoes_Edite, Buttons,
   Eventos_QualificaCacau, ExcelXP,
  DBCtrls, ADODB, System.Actions, Eventos_SetGet_text, class_configura_adotable,
  fFiltroNewProd, funcoes_excel, VclTee.TeeGDIPlus, VclTee.TeEngine,
  VclTee.TeeProcs, VclTee.Chart, VclTee.Series, VclTee.DBChart;
// ,dbfuncoes;         // funcoes,

type
  TFrmRastreaLote = class(TForm)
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
    PnEditar: TPanel;

    ToolButton1: TToolButton;
    SpeedButton1: TSpeedButton;
    ListBox1: TListBox;
    DsDados: TDataSource;
    ImageList1: TImageList;
    ActionList1: TActionList;
    DataSetEdit1: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    DataSetPost1: TDataSetPost;
    DataSetCancel1: TDataSetCancel;
    actFiltro: TDataSetInsert;
    ToolButton17: TToolButton;
    actExcel: TDataSetInsert;
    SaveDialog1: TSaveDialog;
    ToolButton14: TToolButton;
    acNovoFermentaGeral: TDataSetInsert;
    sbMestre: TStatusBar;
    pgGeral: TPageControl;
    tsFermenta: TTabSheet;
    sbRecalc: TSpeedButton;
    GroupBox3: TGroupBox;
    DBGFerDados: TDBGrid;
    DBCBEventos: TDBComboBox;
    GroupBox4: TGroupBox;
    DBGFerGeral: TDBGrid;
    PnFermentacao: TPanel;
    Panel2: TPanel;
    tsCorte: TTabSheet;
    GroupBox1: TGroupBox;
    StatusBar1: TStatusBar;
    DBGCorte: TDBGrid;
    tsFruta: TTabSheet;
    GroupBox2: TGroupBox;
    StatusBar2: TStatusBar;
    DBGFruta: TDBGrid;
    tsGraficoFer: TTabSheet;
    pnGrafico: TPanel;
    Chart1: TChart;
    Series3: TLineSeries;
    Series2: TLineSeries;
    ADODataSet1: TADODataSet;
    ADOConnection1: TADOConnection;
    Series4: TPointSeries;
    Series1: TLineSeries;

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
    procedure tsFermentaEnter(Sender: TObject);
    procedure tsCorteEnter(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);

    // procedure Valide_DataMaracuja(Sender: TField);

    procedure DBGFerDadosEnter(Sender: TObject);
    procedure SpeedButton1Click(Sender: TObject);

    procedure marktextponto(Sender: TChartSeries; ValueIndex: System.Integer;
      var MarkText: string);

    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetCancel1Update(Sender: TObject);
    procedure DataSetCancel1Execute(Sender: TObject);
    procedure DataSetPost1Execute(Sender: TObject);
    procedure DataSetPost1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure actFiltroUpdate(Sender: TObject);
    procedure actExcelExecute(Sender: TObject);
    procedure actExcelUpdate(Sender: TObject);
    procedure acNovoFermentaGeralUpdate(Sender: TObject);
    procedure DBGFerGeralEnter(Sender: TObject);
    procedure GroupBox3Enter(Sender: TObject);
    procedure pgGeralChange(Sender: TObject);

    function estiloponto(Sender: TChartSeries; ValueIndex: Integer)
      : TseriesPointerStyle;
    procedure Chart1GetLegendRect(Sender: TCustomChart; var Rect: TRect);
    procedure Chart1GetLegendText(Sender: TCustomAxisPanel;
      LegendStyle: TLegendStyle; Index: Integer; var LegendText: string);
    procedure Chart1GetLegendPos(Sender: TCustomChart; Index: Integer;
      var X, Y, XColor: Integer);

    // procedure Seire3AfterDrawValues(Sender: TObject);

  private
    ultimosetor: string;
    ofrmFiltro: TfrmFiltroNewProd;
    ExcelApplication1: TExcelApplication;
    oListaEventoPoint: Tstrings;
    procedure Configure_Inicial;
    procedure MonteEdits;
    procedure Valide_Data(Sender: TField);
    procedure Valide_Temp(Sender: TField);
    procedure Valide_Evento(Sender: TField);


  public
    { Public declarations }
    oQualificacacau: TQualificaCacau;

    EditeFerGeral, EditeDados, EditeFerDados: TArmeEdicao;

    // EditeDados, EditeMestreAlteraTipo: TArmeEdicao;

    // EditeEntrada, EditeAprove, EditeCatagem, EditeMofo: TArmeEdicao;

    Recomece: Boolean;
    SetorCorrente: string;
     procedure AtiveGrafico;
  end;

const
  // Gerais de Fermentaçao
  ID_COCHO = 0;
  Dta_Cocho = 1;
  Alt_Mass = 2;
  Tem_Amb = 3;

  // ferdados
  DATA = 0;
  HORA = 1;
  EVENTO = 2;
  SUPERFICIE = 3;
  MEIO = 4;
  MEDIA = 5;

  SUP_1 = 6;
  SUP_2 = 7;
  SUP_3 = 8;
  SUP_4 = 9;
  SUP_5 = 10;

  MEIO_1 = 11;
  MEIO_2 = 12;
  MEIO_3 = 13;
  MEIO_4 = 14;
  MEIO_5 = 15;

_TEMP_MAX = 60;
_TEMP_MIN = 16;



var
  FrmRastreaLote: TFrmRastreaLote;

implementation

uses u_dmadofinan, ffrmtriagem_Edita;
{$R *.DFM}

procedure TFrmRastreaLote.FormCreate(Sender: TObject);
var
  i: Integer;
  objguarde: TObjDoc;

  result: Integer;
begin
  oListaEventoPoint := TstringList.Create;

  ExcelApplication1 := TExcelApplication.Create(self);

  Recomece := true;

  EditeFerGeral := TArmeEdicao.Create(self, DBGFerGeral);
  EditeFerDados := TArmeEdicao.Create(self, DBGFerDados);

  LockWindowUpdate(Handle);
  ofrmFiltro := TfrmFiltroNewProd.Create(Application);
  ofrmFiltro.rgEstagio.Visible := false;
  ofrmFiltro.rgDestinos.Visible := false;

  // ofrmFiltro.Visible := false;
  // ofrmFiltro.FormStyle := fsNormal;
  LockWindowUpdate(0);

  oQualificacacau := TQualificaCacau.Create(self, ofrmFiltro, FrmRastreaLote,
    ofrmFiltro.cbSafra, ofrmFiltro.cbProdutos, ofrmFiltro.cbTipoProd,
    ofrmFiltro.rgEstagio, ofrmFiltro.rgDestinos);

  with FrmRastreaLote.oQualificacacau.oPesquisa do
  begin
    Top := ofrmFiltro.Panel1.Top + ofrmFiltro.Panel1.Height + 1;
    Width := ofrmFiltro.Width - 2;
    Height := ofrmFiltro.Height - Top - 2;
  end;

  ofrmFiltro.spMonta.OnClick := oQualificacacau.spMontaClick;
  ofrmFiltro.sbLimpaFiltro.OnClick := oQualificacacau.sbLimpaFiltroClick;

  ultimosetor := '';

  with oQualificacacau.oProdLote do
  begin
    DBGrid := DBGMestre;
    sbTotal := sbMestre;
  end;

  with oQualificacacau.oFerGeral do
  begin
    DBGrid := DBGFerGeral;
  end;

  with oQualificacacau.oFerDados do
  begin
    DBGrid := DBGFerDados;
  end;

  DsDados := nil;

  // Recomece := true;

  with DBCBEventos do
  begin
    Sorted := true;
    DataSource := oQualificacacau.DsFerDados;
    DataField := 'EVENTO';
    CharCase := ecuppercase;
    Field.onsettext := oQualificacacau.EventoSetText;
    // Field.OnValidate := Valide_Evento;
  end;
  for i := 0 to oQualificacacau.ListaEvento.Count - 1 do
  begin
    DBCBEventos.Items.AddObject
      (TObjevento(oQualificacacau.ListaEvento.Objects[i]).Descr,
      TObjevento(oQualificacacau.ListaEvento.Objects[i]));
  end;

end;

const
  TIPOPROD_LOTE = 3;
  // TIPOPROD_REC = 2;

procedure TFrmRastreaLote.FormActivate(Sender: TObject);
begin
  // recomece := false;
  if Recomece = true then
  begin
    ultimosetor := '';
    // LockWindowUpdate(Handle);
    self.pgGeral.Visible := false;
    self.GbMestre.Visible := false;
    self.PnEditar.Visible := false;
    oQualificacacau.Consulte;
    Configure_Inicial;
    self.pgGeral.Visible := true;
    self.GbMestre.Visible := true;
    self.PnEditar.Visible := true;

    // LockWindowUpdate(0);
    Recomece := false;
  end;

end;

procedure TFrmRastreaLote.Configure_Inicial;
begin
  try
    // pgGeral.Visible := false;
    with oQualificacacau do
    begin
      oProdLote.DBGrid.DataSource := DsProdLote;
      DBGMestre.DataSource := DsProdLote;

      oFerGeral.DBGrid.DataSource := dsFerGeral;
      DBGFerGeral.DataSource := dsFerGeral;

      oFerDados.DBGrid.DataSource := DsFerDados;
      DBGFerDados.DataSource := DsFerDados;
      oFerDados.ConfigureDBGrid;
      oFerDados.oTable.FieldByName('HORA').onGetText := TimeData_get;

      DsDados := DsProdLote;
      oProdLote.ConfigureDBGrid;

      oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Title.Alignment := taLeftJustify;
      oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Width :=
        (oProdLote.Campos.tamanho[TIPOPROD_LOTE] * 6);
      oProdLote.DBGrid.Columns[TIPOPROD_LOTE].Alignment := taLeftJustify;

      oFerGeral.ConfigureDBGrid;

      with DBGMestre do
      begin
        Left := ((DBGMestre.parent.Width - Width) div 2) - 1;
      end;

      with DBGFerGeral do
      begin
        Left := ((DBGFerGeral.parent.Width - Width) div 2) - 1;
      end;

      oProdLote.oTable.First;
      oProdLote.DBGrid.Refresh;
      oProdLote.oTable.First;

      with oFerGeral do
      begin
        with oTable.FieldByName('ID_COCHO') as TBCDField do
        begin
          EditFormat := '##0';
          DisplayFormat := '##0';
        end;

        oTable.First;
        DBGrid.Refresh;
      end;

      with oFerDados do
      begin
        DBGrid.OnTitleClick := nil;
        oFerDados.DBGrid.Columns[SUP_1].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_2].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_3].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_4].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_5].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_1].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_2].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_3].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_4].Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_5].Font.Style := [fsItalic];

        oFerDados.DBGrid.Columns[SUP_1].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_2].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_3].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_4].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_5].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_1].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_2].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_3].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_4].Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_5].Font.Color := clmedGray;

        oFerDados.DBGrid.Columns[SUP_1].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_2].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_3].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_4].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[SUP_5].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_1].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_2].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_3].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_4].Title.Font.Style := [fsItalic];
        oFerDados.DBGrid.Columns[MEIO_5].Title.Font.Style := [fsItalic];

        oFerDados.DBGrid.Columns[SUP_1].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_2].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_3].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_4].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[SUP_5].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_1].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_2].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_3].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_4].Title.Font.Color := clmedGray;
        oFerDados.DBGrid.Columns[MEIO_5].Title.Font.Color := clmedGray;

        with oTable do
        begin
          { with fieldbyName('QUANT') as TBCDField do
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
            end; }
          with FieldByName('DATA') as TDateField do
          begin
            EditMask := '99/99/9999;1; ';
            // onvalidate := Valide_DataMaracuja;
          end;
          with FieldByName('HORA') as TBCDField do
          begin
            onGetText := TimeData_get;
            onsettext := TimeData_Set;
            EditMask := '99:99;0; ';
            onValidate := TimeData_Valide;
            // DisplayFormat := 'HH:mm';
            // onvalidate := Valide_DataMaracuja;
          end;

        end;

      end;

      oProdLote.ColocaTotal;

    end;

    MonteEdits;

    with EditeFerGeral do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    with EditeFerDados do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.Width - EPanel.Width) div 2) - 1;
    end;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsFermenta;
    // oProdLote.DbGrid.SetFocus;
    EditeDados := EditeFerGeral;

  except
    EditeDados := EditeFerGeral;
  end;
end;

procedure TFrmRastreaLote.FormClose(Sender: TObject; var Action: TCloseAction);
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    abort;
  if (ofrmFiltro <> nil) then
    ofrmFiltro.Close;

  Action := caFree;
end;

procedure TFrmRastreaLote.SairUpdate(Sender: TObject);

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

{ procedure TFrmRastreaLote.Seire3AfterDrawValues(Sender: TObject);
  var
  i : integer;
  begin
  //
  {With PaintBox1.Canvas do
  for i := 0 to Chart1.SeriesCount - 1 do
  begin
  Font.Color := Chart1[i].SeriesColor;
  TextOut(40,20 + (16 * i),Chart1.SeriesTitleLegend(i));

  end;

  inherited;
  end; }

procedure TFrmRastreaLote.acNovoFermentaGeralUpdate(Sender: TObject);
begin
  //
end;

procedure TFrmRastreaLote.actExcelExecute(Sender: TObject);
var
  tperiodo: string;
  ListaTotal: Tstrings;
begin
  //
  ListaTotal := TstringList.Create;
  tperiodo := ' SAFRA:' + oQualificacacau.oFerGeral.oTable.FieldByName('SAFRA')
    .asString + ' SETOR:' + oQualificacacau.oFerGeral.oTable.FieldByName
    ('SETOR').asString + ' LOTE:' + oQualificacacau.oFerGeral.oTable.FieldByName
    ('LOTE').asString;

  NovoGenericoExportaExcel('Dados Fermentação ', tperiodo,
    oQualificacacau.oFerDados.oTable, oQualificacacau.oFerDados.DBGrid,
    SaveDialog1, ExcelApplication1, ListaTotal);

end;

procedure TFrmRastreaLote.actExcelUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmRastreaLote.actFiltroUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmRastreaLote.ConsultaExecute(Sender: TObject);
var
  result: Integer;
begin
  if (DsDados <> nil) and not(DsDados.DataSet.state in [dsBrowse]) then
    exit;
  result := ofrmFiltro.ShowModal;
  if (result = mrOk) then
  begin
    oQualificacacau.Consulte;
    Configure_Inicial;
  end;

end;

procedure TFrmRastreaLote.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;

procedure TFrmRastreaLote.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmRastreaLote.FormDestroy(Sender: TObject);
begin
  oListaEventoPoint.Free;;
  if ExcelApplication1 <> nil then
    ExcelApplication1.Destroy;

  EditeFerGeral.Free;
  EditeFerDados.Free;
  oQualificacacau.Destroy;
  ofrmFiltro.Destroy;

  inherited;
end;

procedure TFrmRastreaLote.MonteEdits;
begin

  with EditeFerGeral do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGFerGeral.Columns[DTA_COCHO].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFerGeral.Columns[DTA_COCHO]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_Data;
    end;

    Cabecalho[Count - 1, 1] := DBGFerGeral.Columns[ALT_MASS].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGFerGeral.Columns[ALT_MASS]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGFerGeral.Columns[TEM_AMB].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFerGeral.Columns[TEM_AMB]);

  end;

  EditeFerGeral.ArmeEdicao;
  // EditeProdRec.ArmeEdicao;

  with DBCBEventos do
  begin
    Field.onValidate := Valide_Evento;
  end;

  with EditeFerDados do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGFerDados.Columns[DATA].Title.caption;

    OEdite[Count - 1, 0] := CrieDBEDit(DBGFerDados.Columns[DATA]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_Data;
    end;

    Cabecalho[Count - 1, 1] := DBGFerDados.Columns[HORA].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGFerDados.Columns[HORA]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      Field.EditMask := '99:99;0; '; // Valide_data;
    end;

    Add('');
    Cabecalho[Count - 1, 0] := DBGFerDados.Columns[EVENTO].Title.caption;
    OEdite[Count - 1, 0] := DBCBEventos;

    { Add('');
      Cabecalho[Count - 1, 0] := '';
      oEdite[Count - 1, 0] := Edit1;
      Edit1.Text :=  '.............superficie.............';
      Edit1.TabStop := false;
      Edit1.Enabled := false; }
    Add('');

    Cabecalho[Count - 1, 0] := DBGFerDados.Columns[SUP_1].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFerDados.Columns[SUP_1]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 1] := DBGFerDados.Columns[SUP_2].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGFerDados.Columns[SUP_2]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 2] := DBGFerDados.Columns[SUP_3].Title.caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGFerDados.Columns[SUP_3]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 3] := DBGFerDados.Columns[SUP_4].Title.caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGFerDados.Columns[SUP_4]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 4] := DBGFerDados.Columns[SUP_5].Title.caption;
    OEdite[Count - 1, 4] := CrieDBEDit(DBGFerDados.Columns[SUP_5]);
    with OEdite[Count - 1, 4] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Add('');
    Cabecalho[Count - 1, 0] := DBGFerDados.Columns[MEIO_1].Title.caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGFerDados.Columns[MEIO_1]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 1] := DBGFerDados.Columns[MEIO_2].Title.caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGFerDados.Columns[MEIO_2]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 2] := DBGFerDados.Columns[MEIO_3].Title.caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGFerDados.Columns[MEIO_3]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 3] := DBGFerDados.Columns[MEIO_4].Title.caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGFerDados.Columns[MEIO_4]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    Cabecalho[Count - 1, 4] := DBGFerDados.Columns[MEIO_5].Title.caption;
    OEdite[Count - 1, 4] := CrieDBEDit(DBGFerDados.Columns[MEIO_5]);
    with OEdite[Count - 1, 4] as TDBEdit do
    begin
      Field.onValidate := Valide_Temp;
    end;

    { Add('');


      Cabecalho[Count - 1, 2] := DBGFerDados.Columns[MEIO].Title.caption;
      OEdite[Count - 1, 2] := CrieDBEDit(DBGFerDados.Columns[MEIO]);
      with OEdite[Count - 1, 2] as TDBEdit do
      begin
      Field.onValidate := Valide_Temp;
      end;

      { Cabecalho[Count - 1, 0] := DBGFruta.Columns[DATA_FRUTA].Title.caption;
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
    }
    ArmeEdicao;

  end;

end;

{
  procedure TFrmRastreaLote.MudouQuadra(Sender: TField);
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

  procedure TFrmRastreaLote.Valide_Setor(Sender: TField);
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



}
procedure TFrmRastreaLote.SpeedButton1Click(Sender: TObject);
begin
  inherited;
  if ListBox1.Visible then
    ListBox1.Visible := false
  else
    ListBox1.Visible := true;
end;

procedure TFrmRastreaLote.Valide_Data(Sender: TField);
begin
  if ((Sender as TField).DataSet.state in [dsEdit]) and
    (oQualificacacau.oFerDados.oTable.RecordCount > 0) then
  begin
    raise ERangeError.CreateFmt
      ('Não é possivel alterar a Dta do Cocho quando já existem lancamentos de dados',
      []);
  end;

  with Sender as TDateTimeField do
    if value < oQualificacacau.oProdLote.oTable.FieldByName('TRANSP').asDateTime
    then
      raise ERangeError.CreateFmt('Data < Data Campo??', []);

end;

procedure TFrmRastreaLote.Valide_Evento(Sender: TField);
begin
  with Sender as TField do
  begin
    if trim(text) = '' then
      exit;

    if (DBCBEventos.ItemIndex <> -1) and
      (trim(text) = trim(TObjevento(DBCBEventos.Items.Objects
      [DBCBEventos.ItemIndex]).Descr)) then
    begin
      if (oQualificacacau.oProdLote.oTable.FieldByName('TIPOPROD').asInteger <>
        11) and (TObjevento(DBCBEventos.Items.Objects[DBCBEventos.ItemIndex])
        .EVENTO = 'S') then
      begin
        raise ERangeError.CreateFmt('Evento Invalido!Exclusivo DALTON', []);
      end;
      exit;
    end
    else
      // if Verifique_Cod(TCustomComboBox(DBCBSetores), Text) = -1 then
      raise ERangeError.CreateFmt('Evento Invalido', []);
  end;

end;

procedure TFrmRastreaLote.Valide_Temp(Sender: TField);
begin
  if (Sender as TBCDField).value = 0 then
    exit;

  if ((Sender as TBCDField).value > _TEMP_MAX) or ((Sender as TBCDField).value < _TEMP_MIN)
  then
    raise ERangeError.CreateFmt('Temperatura fora do intervalo', []);

end;

procedure TFrmRastreaLote.pgGeralChange(Sender: TObject);
begin
  with (Sender as TPageControl) do
  begin
    if uppercase(ActivePage.Name) = uppercase('tsGraficoFer') then
    begin
      if oQualificacacau.oFerDados.oTable.RecordCount > 0 then
        AtiveGrafico
      else
        Chart1.Visible := false;
    end;
    { else
      if uppercase(ActivePage.Name) = uppercase('tsGrafico2') then
      begin
      if oQualificacacau.oFerDados.oTable.RecordCount > 0 then
      AtiveGrafico2;
      end; }
  end;

end;

procedure TFrmRastreaLote.Chart1GetLegendPos(Sender: TCustomChart;
  Index: Integer; var X, Y, XColor: Integer);
var
  i: Integer;
begin
  //
  i := X;

end;

procedure TFrmRastreaLote.Chart1GetLegendRect(Sender: TCustomChart;
  var Rect: TRect);
begin
  //
  Rect.Inflate(6, 6, 6, 6);

end;

procedure TFrmRastreaLote.Chart1GetLegendText(Sender: TCustomAxisPanel;
  LegendStyle: TLegendStyle; Index: Integer; var LegendText: string);
var
  tex: string;
begin
  //
  // (Sender as TCustomAxisPanel).
  // LegendText := 'Tudo Igual';

  tex := LegendText;

end;

const
  temperatura_inc_dec = 20;
  horas_inc_dec = 5;

procedure TFrmRastreaLote.AtiveGrafico;
var
  bmark: TBytes;
  tsort: string;
  min_temp, max_temp: double;
  min_data, max_data, serie_data: TDateTime;
  oSerieGrupo: TSeriesGroup;
  x_numero: double;
  lit_data: string;
  vira, vira_ant: Integer;
  dia: word;
  horas: double;
  cor: Integer;
  // objMark : TmarksItem;
  oSeriesLegend: TSeriesLegend;
  oShape: TShape;
  virada, substancia: Boolean;
  i: Integer;
begin
  if (oQualificacacau.oFerDados.oTable.RecordCount = 0) then
  begin
    Chart1.Visible := false;
    exit;
  end;

  bmark := oQualificacacau.oFerDados.oTable.GetBookmark;
  oQualificacacau.oFerDados.oTable.DisableControls;

  // ano := yearof(dtData1.Date) - seAnos.Value + 1;
  // tutorial
  // https://www.steema.com/files/public/teechart/java/v1/docs/Tutorials/tutorial6.htm

  Chart1.Title.text.Clear;

  virada := false;
  substancia := false;
  tsort := oQualificacacau.oFerDados.oTable.Sort;
  oQualificacacau.oFerDados.oTable.Sort := 'SUPERFICIE';
  oQualificacacau.oFerDados.oTable.First;
  min_temp := oQualificacacau.oFerDados.oTable.FieldByName
    ('SUPERFICIE').AsFloat;
  oQualificacacau.oFerDados.oTable.Last;
  max_temp := oQualificacacau.oFerDados.oTable.FieldByName
    ('SUPERFICIE').AsFloat;
  oQualificacacau.oFerDados.oTable.Sort := 'MEIO';
  oQualificacacau.oFerDados.oTable.First;
  if min_temp > oQualificacacau.oFerDados.oTable.FieldByName('MEIO').AsFloat
  then
    min_temp := oQualificacacau.oFerDados.oTable.FieldByName('MEIO').AsFloat;
  oQualificacacau.oFerDados.oTable.Last;
  max_temp := oQualificacacau.oFerDados.oTable.FieldByName
    ('SUPERFICIE').AsFloat;
  if max_temp < oQualificacacau.oFerDados.oTable.FieldByName('MEIO').AsFloat
  then
    max_temp := oQualificacacau.oFerDados.oTable.FieldByName('MEIO').AsFloat;

  oQualificacacau.oFerDados.oTable.Sort := 'DATA,HORA';
  oQualificacacau.oFerDados.oTable.First;

  min_data := oQualificacacau.PegDataHora(oQualificacacau.oFerDados.oTable);
  oQualificacacau.oFerDados.oTable.Last;
  max_data := oQualificacacau.PegDataHora(oQualificacacau.oFerDados.oTable);

  Chart1.Title.text.Add('Curva de Fermentação Iniciada em ' +
    FormatDateTime('dd/mm/yyyy hh:nn', min_data));
  Chart1.Title.text.Add(' SAFRA:' + oQualificacacau.oFerGeral.oTable.FieldByName
    ('SAFRA').asString + ' SETOR:' + oQualificacacau.oFerGeral.oTable.
    FieldByName('SETOR').asString + ' LOTE:' +
    oQualificacacau.oFerGeral.oTable.FieldByName('LOTE').asString);

  oQualificacacau.oFerDados.oTable.First;

  Chart1.LeftAxis.Title.caption := 'Temperatura (C)';
  Chart1.BottomAxis.Title.caption := 'Horas de Fermentação ';

  Chart1.LeftAxis.Maximum := max_temp + temperatura_inc_dec;
  Chart1.LeftAxis.Minimum := min_temp - temperatura_inc_dec;

  Chart1.BottomAxis.Maximum := ((max_data - min_data) * 24) + horas_inc_dec;

  Chart1.BottomAxis.Minimum := 0;
  Chart1.BottomAxis.Increment := 0;
  Chart1.BottomAxis.LabelsAngle := 45;
  Chart1.BottomAxis.LabelsMultiLine := true;
  // Chart1.BottomAxis.LabelsAlign :=  TAxisLabelAlign.alCenter;
  // Chart1.BottomAxis.LabelsGridIgnoresLabelSize := true;


  // Chart1.SeriesList[0].MaxMarkWidth := 2;
  // Chart1.SeriesList[1].MaxMarkWidth := 2;
  // Chart1.SeriesList[2].MaxMarkWidth := 2;

  for i := 0 to Chart1.SeriesList.Count - 1 do
  begin
    Chart1.SeriesList.Items[i].Clear;
  end;
  while (Chart1.SeriesList.Count > 4) do
  begin
    Chart1.SeriesList.Delete(Chart1.SeriesList.Count - 1);
  end;

  { Chart1.SeriesList.Items[0].Title := 'Superfície';
    Chart1.SeriesList.Items[2].Title := 'Meio   ';

    Chart1.SeriesList.Items[1].Color := clBlack;
    Chart1.SeriesList.Items[1].Title := 'Media   ';

    Chart1.SeriesList.Items[3].Title := 'Virada'; }

  // superficie cor Azul
  (Chart1.SeriesList[0] as TLineSeries).Color := clBlue;
  (Chart1.SeriesList[0] as TLineSeries).Legend.Color := clBlue;
  (Chart1.SeriesList[0] as TLineSeries).Legend.text := 'Superficie Massa';
  // Meio cor verde
  (Chart1.SeriesList[2] as TLineSeries).Color := clGreen;
  (Chart1.SeriesList[2] as TLineSeries).Legend.Color := clGreen;
  (Chart1.SeriesList[2] as TLineSeries).Legend.text := 'Meio Massa';

  // Media cor preta
  (Chart1.SeriesList[1] as TLineSeries).Color := clBlack;
  (Chart1.SeriesList[1] as TLineSeries).Legend.Color := clBlack;
  (Chart1.SeriesList[1] as TLineSeries).Legend.text := 'Media';
  // (Chart1.SeriesList[1] as TLineSeries).Pointer.Size

  // (Chart1.SeriesList[3] as TPointSeries).Legend.Color := clBlack;
  (Chart1.SeriesList[3] as TPointSeries).Legend.text := 'Tomada Temperatura';
  (Chart1.SeriesList[3] as TPointSeries).Pointer.Style :=
    TseriesPointerStyle.psCross;
  // (Chart1.SeriesList[3] as TPointSeries).Pointer.Color := clBlack;

  // Chart1.Legend.LegendStyle := TLegendStyle.lsSeries;

  (Chart1.SeriesList[3] as TPointSeries).onGetPointerStyle := estiloponto;

  x_numero := 0;
  vira := 0;
  vira_ant := vira;
  dia := 0;
  oListaEventoPoint.Clear;
  while not oQualificacacau.oFerDados.oTable.eof do
  begin
    serie_data := oQualificacacau.PegDataHora(oQualificacacau.oFerDados.oTable);
    horas := Round((serie_data - min_data) * 24);

    oListaEventoPoint.Add(oQualificacacau.oFerDados.oTable.FieldByName('EVENTO')
      .asString);

    if strtoint(FormatDateTime('dd', serie_data)) <> dia then
    begin
      lit_data := FormatDateTime('dd/MM', serie_data) + CHR(13) +
        FormatDateTime('HH', serie_data) + 'hs';
      dia := strtoint(FormatDateTime('dd', serie_data));
    end
    else
      lit_data := FormatDateTime('HH', serie_data) + 'hs';

    lit_data := inttostr(trunc(horas));

    cor := clBlue;

    if (oQualificacacau.oFerDados.oTable.FieldByName('EVENTO').asString = 'X')
    then
    begin
      INC(vira);
      lit_data := lit_data + CHR(13) + CHR(10) + ' Vira ' + inttostr(vira);
      cor := clYellow;
    end;
    if vira <> vira_ant then
    begin
      vira_ant := vira;
      cor := clRed;
    end;

    if (oQualificacacau.oFerDados.oTable.FieldByName('EVENTO').asString = 'S')
    then
    begin
      lit_data := lit_data + CHR(13) + CHR(10) + ' Substancia ';
      cor := clYellow;
    end;

    Chart1.SeriesList[0].AddXY(horas,
      oQualificacacau.oFerDados.oTable.FieldByName('SUPERFICIE').AsFloat);
    Chart1.SeriesList[1].AddXY(horas,
      oQualificacacau.oFerDados.oTable.FieldByName('MEDIA').AsFloat);

    Chart1.SeriesList[2].AddXY(horas,
      oQualificacacau.oFerDados.oTable.FieldByName('MEIO').AsFloat);

    // Pontos
    Chart1.SeriesList[3].AddXY(horas,
      oQualificacacau.oFerDados.oTable.FieldByName('MEDIA').AsFloat,
      lit_data, cor);

    if (oQualificacacau.oFerDados.oTable.FieldByName('EVENTO').asString = 'X')
    then
      virada := true;

    if (oQualificacacau.oFerDados.oTable.FieldByName('EVENTO').asString = 'S')
    then
      substancia := true;

    x_numero := x_numero + 1;
    oQualificacacau.oFerDados.oTable.Next;
  end;

  if virada then
  begin
    Chart1.AddSeries(TPointSeries);
    Chart1.SeriesList.Items[Chart1.SeriesList.Count - 1].Title :=
      'Virada da Massa';
    (Chart1.SeriesList[Chart1.SeriesList.Count - 1] as TPointSeries)
      .Pointer.Color := clRed;
    (Chart1.SeriesList[Chart1.SeriesList.Count - 1] as TPointSeries)
      .Pointer.Style := TseriesPointerStyle.psDownTriangle;

  end;

  if substancia then
  begin
    Chart1.AddSeries(TPointSeries);
    Chart1.SeriesList.Items[Chart1.SeriesList.Count - 1].Title :=
      'Colocação Substancia';
    (Chart1.SeriesList[Chart1.SeriesList.Count - 1] as TPointSeries)
      .Legend.Color := clYellow;
    (Chart1.SeriesList[Chart1.SeriesList.Count - 1] as TPointSeries)
      .Pointer.Style := TseriesPointerStyle.psTriangle;

  end;

  Chart1.Visible := true;

  oQualificacacau.oFerDados.oTable.Sort := tsort;
  oQualificacacau.oFerDados.oTable.GotoBookmark(bmark);
  oQualificacacau.oFerDados.oTable.EnableControls;
  Chart1.SeriesList.Items[0].Active := true;
  Chart1.SeriesList.Items[0].Repaint;
  Chart1.SeriesList.Items[1].Active := true;
  Chart1.SeriesList.Items[1].Repaint;
  Chart1.SeriesList.Items[2].Active := true;
  Chart1.SeriesList.Items[2].Repaint;

  if Chart1.SeriesList.Items[3].Count > 0 then
  begin
    Chart1.SeriesList.Items[3].Active := true;
    Chart1.SeriesList.Items[3].Repaint;
  end
  else
  begin
    Chart1.SeriesList.Items[3].Active := false;
    Chart1.SeriesList.Items[3].Repaint;
  end;

end;

function TFrmRastreaLote.estiloponto(Sender: TChartSeries; ValueIndex: Integer)
  : TseriesPointerStyle;

begin

  {
    with (sender as TPointSeries) do
    begin

    if(ValueIndex > 0) then begin
    if(YValues[ValueIndex] >
    YValues[ValueIndex - 1]) then begin
    result :=  psTRIANGLE;
    end
    else if(YValues[ValueIndex] <
    YValues[ValueIndex - 1]) then begin
    result := psDOWNTRIANGLE;
    end
    else begin
    result := psDIAMOND;
    end
    end
    else begin
    result := psDIAMOND;
    end

    end;

    0: Pointer.Style := psCircle;
    1: Pointer.Style := psCross;
    2: Pointer.Style := psDiagontalCross;
    3: Pointer.Style := psDiamond;
    4: Pointer.Style := psDownTriangle;
    5: Pointer.Style := psSmallDot;
    6: Pointer.Style := psSquare;
    7: Pointer.Style := psStar;
    8: Pointer.Style := psTriangle;
    else
    Pointer.Style :=psDiamond; // use as default
    end;   // case
  }
  result := psCross;
  if (oListaEventoPoint.Count - 1) < ValueIndex then
  begin

    exit;
  end;

  with (Sender as TPointSeries) do
  begin

    if trim(oListaEventoPoint[ValueIndex]) = 'X' then
      result := psDownTriangle
    else if trim(oListaEventoPoint[ValueIndex]) = 'S' then
      result := psTriangle;

  end;

end;
{
  if(e.ValueIndex > 0)  {
  if(line1.getYValues().getValue(e.ValueIndex) >
  line1.getYValues().getValue(e.ValueIndex - 1)) {
  e.MarkText = e.MarkText + " (Up)";
  end
  else if(line1.getYValues().getValue(e.ValueIndex) <
  line1.getYValues().getValue(e.ValueIndex - 1)) {
  e.MarkText = e.MarkText + " (Down)";
  end
  else {
  e.MarkText = e.MarkText + " (No Change)";
  end
  end
  end

}

procedure TFrmRastreaLote.marktextponto(Sender: TChartSeries;
  ValueIndex: System.Integer; var MarkText: string);
begin
  if (oListaEventoPoint.Count - 1) < ValueIndex then
  begin
    exit;
  end
  else
    MarkText := MarkText + oListaEventoPoint[ValueIndex];

end;

procedure TFrmRastreaLote.pgGeralEnter(Sender: TObject);
begin
  // SelectNext(Sender as TWincontrol, true, true);
  // DBGFerGeral.setFocus;
end;

procedure TFrmRastreaLote.GbMestreEnter(Sender: TObject);
begin
  inherited;
  DsDados := oQualificacacau.DsProdLote;
  EditeDados := nil;
  DBGMestre.setFocus;

end;

procedure TFrmRastreaLote.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: Integer;

begin
  if (EditeDados <> nil) and (DsDados <> nil) then
  begin
    if (uppercase(DsDados.DataSet.Name) = uppercase('TabFerdados')) then
      oQualificacacau.FerDadosGuardeDataAnterior;

    EditeDados.Inserte;
    DsDados.DataSet.Append;
  end; // end;

end;

procedure TFrmRastreaLote.DataSetEdit1Execute(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) then
  begin
    EditeDados.Edite;
    DsDados.Edit;
  end;

end;

procedure TFrmRastreaLote.DataSetEdit1Update(Sender: TObject);
begin
  if (DsDados <> nil) and (uppercase(DsDados.DataSet.Name)
    = uppercase('TabProdLote')) then
  begin
    (Sender as TAction).enabled := false;
  end
  else
  begin
    (Sender as TAction).enabled := true;
  end;
end;

procedure TFrmRastreaLote.DataSetDelete1Update(Sender: TObject);
begin

  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) and
    not(DsDados.DataSet.state in [dsEdit, dsInsert]) then
  begin
    if (uppercase(DsDados.DataSet.Name) = uppercase('TabFerdados')) then
    begin
      if DsDados.DataSet.RecordCount <> 0 then
        (Sender as TAction).enabled := true
      else
        (Sender as TAction).enabled := false;
    end
    else if (uppercase(DsDados.DataSet.Name) = uppercase('TabFerGeral')) then
    begin
      if oQualificacacau.oFerDados.oTable.RecordCount > 0 then
        (Sender as TAction).enabled := false
      else
        (Sender as TAction).enabled := true;
    end
    else
      (Sender as TAction).enabled := false;

  end
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmRastreaLote.tsFermentaEnter(Sender: TObject);
begin
  // inherited;
  // DBGFerGeral.setFocus;

end;

procedure TFrmRastreaLote.tsCorteEnter(Sender: TObject);
begin
  inherited;
  // DBGProdRec.setFocus;
  // EditeDados := nil;
  // DsDados := oEncapsulaProduto.dsProdRec;

end;

procedure TFrmRastreaLote.DBGMestreEnter(Sender: TObject);
var
  ind: Integer;
begin
  inherited;

end;

procedure TFrmRastreaLote.GroupBox3Enter(Sender: TObject);
begin
  if (oQualificacacau.dsFerGeral.DataSet.RecordCount = 0) then
  begin
    SelectNext(Sender as TWincontrol, false, true);
    exit;
  end;

end;

procedure TFrmRastreaLote.DBGFerDadosEnter(Sender: TObject);
begin
  DsDados := oQualificacacau.DsFerDados;
  EditeDados := EditeFerDados;

end;

procedure TFrmRastreaLote.DBGFerGeralEnter(Sender: TObject);
begin
  DsDados := oQualificacacau.dsFerGeral;
  EditeDados := EditeFerGeral;
end;

procedure TFrmRastreaLote.DataSetInsert1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) and
    not(DsDados.DataSet.state in [dsEdit, dsInsert]) then
  begin
    if (uppercase(DsDados.DataSet.Name) = uppercase('TabFerGeral')) then
    begin
      // if DsDados.DataSet.RecordCount = 0 then
      (Sender as TAction).enabled := true
      // else
      // (Sender as TAction).enabled := false;
    end
    else if (uppercase(DsDados.DataSet.Name) = uppercase('TabFerDados')) then
      (Sender as TAction).enabled := true
    else
      (Sender as TAction).enabled := false;

  end
  else
    (Sender as TAction).enabled := false;
end;

procedure TFrmRastreaLote.DataSetDelete1Execute(Sender: TObject);
begin
  DsDados.DataSet.Delete;
end;

procedure TFrmRastreaLote.DataSetPost1Execute(Sender: TObject);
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

procedure TFrmRastreaLote.DataSetPost1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmRastreaLote.DataSetCancel1Execute(Sender: TObject);
begin
  DsDados.DataSet.Cancel;
end;

procedure TFrmRastreaLote.DataSetCancel1Update(Sender: TObject);
begin
  if (EditeDados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and (DsDados.DataSet.state in dsEditModes)
  else
    (Sender as TAction).enabled := false;

end;

end.

{

  https://www.steema.com/files/public/teechart/java/v1/docs/Tutorials/tutorial1.htm

  Series bar = new Bar(tChart1.getChart());
  tChart1.getAxes().getBottom().setIncrement(1);
  bar.add(400, "pears", Color.Green);
  bar.add(500, "apples", Color.Red);
  bar.add(400, "bananas", Color.Yellow);
  bar.add(200, "oranges", Color.Orange);

  //
  Random rnd = new Random();

  Series bar = new Bar(tChart1.getChart());

  if (bar.getCount() > 0)
  begin
  // Increment X Axis value and add a new random point
  bar.add((bar.getXValues().getLast() + rnd.nextInt(10)),
  ((bar.getYValues().getLast() / (bar.getYValues().getLast() - 1.0)) +
  rnd.nextInt(10)), "Lemons", Color.GreenYellow);
  end
  else
  begin
  // Add a new random point
  bar.add(1, rnd.nextInt(10), "Lemons", Color.Yellow);
  end


  Series events


  The previous section introduces some use of Series events. This section shows some additional uses.


  OnGetSeriesPointerStyle
  For those Series that use the TChart Pointer, you may access and modify the Pointer using the OnGetSeriesPointer event:

  Drawing an Uptriangle if the Point is higher than the last, DownTriangle if lower, etc.


  if(e.ValueIndex > 0)  {
  if(line1.getYValues().getValue(e.ValueIndex) >
  line1.getYValues().getValue(e.ValueIndex - 1))  {
  e.Style = PointerStyles.TRIANGLE;
  end
  else if(line1.getYValues().getValue(e.ValueIndex) <
  line1.getYValues().getValue(e.ValueIndex - 1)) {
  e.Style = PointerStyles.DOWNTRIANGLE;
  end
  else {
  e.Style = PointerStyles.DIAMOND;
  end
  end
  else {
  e.Style = PointerStyles.DIAMOND;
  end

  OnGetSeriesMark
  Use the OnGetSeriesMark event to modify the Mark contents at runtime. The following code varies the MarkText according to the value relative to the last;
  TeeChart supports the dragging of Marks in cases of overlapping via the DragMarks Tool:



  if(e.ValueIndex > 0)  {
  if(line1.getYValues().getValue(e.ValueIndex) >
  line1.getYValues().getValue(e.ValueIndex - 1)) {
  e.MarkText = e.MarkText + " (Up)";
  end
  else if(line1.getYValues().getValue(e.ValueIndex) <
  line1.getYValues().getValue(e.ValueIndex - 1)) {
  e.MarkText = e.MarkText + " (Down)";
  end
  else {
  e.MarkText = e.MarkText + " (No Change)";
  end
  end
  end

  The Chart appearance resulting from the last 2 events is:






  Standard types 	No. of variables   Datasource Properties


  Line              2                   XValues, YValues, XLabel

  Horizontal Line    2                XValues, YValues, XLabel

  Fast Line           2        XValues, YValues, XLabel
  Bar              2       XValues, YValues (called Bar), XLabel

  HorizBar       2         XValues, YValues (called Bar), XLabel

  Area            2       XValues, YValues, XLabel

  HorizArea      2        XValues, YValues, XLabel

  Point          2         Xvalues, YValues, XLabel

  Pie          1        PieValues, XLabel

  Arrow     4       StartXValues, StartYValues, XLabel, EndXValues, EndYValues

  Bubble        3   Xvalues, YValues, XLabel, RadiusValues

  Gantt        3    StartValues, EndValues, AY (Y axis level), AXLabel (Label optionally shown on Y-axis or as mark)

  Shape    4         X0 (Top), Y0 (Bottom), X1 (Left), Y1 (Right)

  Subset of Extended Types


  Bezier  2    XValues, YValues, XLabel

  Candle  5  OpenValues, CloseValues, HighValues, LowValues, DateValues

  Contour  3  XValues, YValues, XLabel, ZValues

  Error Bar  3   XValues, YValues, XLabel, ErrorValues

  Point3D  3 XValues, YValues, XLabel, ZValues

  Polar   2   XValues, YValues, Labels (Polar has Angle and Radius)

  Radar   2   XValues, YValues, Labels (Radar has Angle and Radius)

  3D Surface 3   XValues, YValues, ZValues

  Volume  2   XValues, YValues (VolumeValues), XLabel






}
