unit fNovotrab_Ponto;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, Menus, ImgList, DBActns, ActnList, ExtCtrls, DB,
  DBCtrls, StdCtrls, Grids, DBGrids, ComCtrls, ToolWin,
  UFUNCOES, ntableado, adodb, funcoes_server,
  Mask, NumEdit, Funcoes_Edite, Buttons, funcoes_conversao,
  StdActns, funcoes_Linq, System.Actions, Eventos_SetGet_Text, System.ImageList; // ,funcoes_trab;

type

  TFrmNovoTrab_ponto = class(TFrmPadrao1)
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
    ToolButton13: TToolButton;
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
    consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    ToolButton1: TToolButton;
    ToolButton14: TToolButton;
    ConsultaServ: TDataSetInsert;
    PopupMenu1: TPopupMenu;
    Copiar1: TMenuItem;
    Colar1: TMenuItem;
    EditCopy1: TEditCopy;
    EditPaste1: TEditPaste;
    ToolButton12: TToolButton;
    ToolButton15: TToolButton;
    ToolButton16: TToolButton;
    ToolButton17: TToolButton;
    ToolButton18: TToolButton;
    ToolButton20: TToolButton;
    Codigos: TAction;
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    sbPagarGeral: TStatusBar;
    GroupBox3: TGroupBox;
    sbaprop: TStatusBar;
    DBCBSetores: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    DBCbServicos: TDBComboBox;
    DBCBQuadras: TDBComboBox;
    DBCBModelo: TDBComboBox;
    DBGTrabMov: TDBGrid;
    tsMestreNoturno: TTabSheet;
    GroupBox2: TGroupBox;
    DBGTrabNoturno: TDBGrid;
    sbapropnoturno: TStatusBar;
    DBCBSetoresN: TDBComboBox;
    DBCBGlebasN: TDBComboBox;
    DBCBServicosN: TDBComboBox;
    DBCBQuadrasN: TDBComboBox;
    DBCBModeloN: TDBComboBox;
    tsTarefa: TTabSheet;
    GroupBox1: TGroupBox;
    StatusBar1: TStatusBar;
    DBGTrabTarefa: TDBGrid;
    DBCBModelo2: TDBComboBox;
    DBCBServicos2: TDBComboBox;
    DBCBSetores2: TDBComboBox;
    DBCBGlebas2: TDBComboBox;
    DBCBQuadras2: TDBComboBox;
    tsSemanaAnterior: TTabSheet;
    PgSemanaAnterior: TPageControl;
    tsMestreAnterior: TTabSheet;
    GroupBox4: TGroupBox;
    StatusBar2: TStatusBar;
    DBComboBox1: TDBComboBox;
    DBComboBox2: TDBComboBox;
    DBComboBox3: TDBComboBox;
    DBComboBox4: TDBComboBox;
    DBComboBox5: TDBComboBox;
    DBGDiaristasAnterior: TDBGrid;
    tsNoturnoAnterior: TTabSheet;
    GroupBox5: TGroupBox;
    dbgNoturnoAnterior: TDBGrid;
    StatusBar3: TStatusBar;
    tsProdutividade: TTabSheet;
    GroupBox7: TGroupBox;
    StatusBar5: TStatusBar;
    DBGProdutividade: TDBGrid;
    sbProdutividade: TSpeedButton;
    Memo1: TMemo;
    GroupBox6: TGroupBox;
    DBGResumo: TDBGrid;
    procedure FormCreate(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormDestroy(Sender: TObject);

    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);

    procedure tblCoopCodCodSetText(Sender: TField; const Text: String);
    procedure pgGeralEnter(Sender: TObject);

    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCbModeloEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);
    procedure DBCBGlebasChange(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);
    // noturno
    procedure DBCbServicosNEnter(Sender: TObject);
    procedure DBCbModeloNEnter(Sender: TObject);
    procedure DBCBGlebasNEnter(Sender: TObject);
    procedure DBCBGlebasNChange(Sender: TObject);
    procedure DBCBQuadrasNEnter(Sender: TObject);
    procedure DBCBSetoresNChange(Sender: TObject);
    procedure DBcbModeloNChange(Sender: TObject);


    // Comeca a 2. bateria de combos

    procedure DBCbServicos2Enter(Sender: TObject);
    procedure DBCBGLebas2Change(Sender: TObject);
    procedure DBCBQuadras2Enter(Sender: TObject);
    procedure DBcbModelo2Change(Sender: TObject);
    procedure GbMestreEnter(Sender: TObject);

    procedure DataSetInsert1Execute(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure tsMestreEnter(Sender: TObject);
    procedure tsTarefaEnter(Sender: TObject);
    procedure Passa(Sender: TObject);
    procedure EntraQuant(Sender: TObject);
    procedure ConsultaServExecute(Sender: TObject);
    procedure EditCopy1Update(Sender: TObject);
    procedure EditCopy1Execute(Sender: TObject);
    procedure EditPaste1Update(Sender: TObject);
    procedure EditPaste1Execute(Sender: TObject);
    procedure CodigosExecute(Sender: TObject);
    procedure tsMestreNoturnoEnter(Sender: TObject);
    procedure PgSemanaAnteriorEnter(Sender: TObject);
    procedure tsMestreAnteriorEnter(Sender: TObject);
    procedure tsNoturnoAnteriorEnter(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DBGDiaristasAnteriorDrawColumnCell(Sender: TObject;
      const Rect: TRect; DataCol: Integer; Column: TColumn;
      State: TGridDrawState);
    procedure spAtividadeClick(Sender: TObject);
    procedure pgGeralChange(Sender: TObject);
    procedure DataSetEdit1Execute(Sender: TObject);
    procedure FormActivate(Sender: TObject);

  private
    procedure MonteEdits;
    procedure SetEdit_AtualTotal(Sender: TField; const Text: String);

    procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
    procedure tblModeloCodSetText(Sender: TField; const Text: String);
    // noturno
    procedure tblServicoCodSerNSetText(Sender: TField; const Text: String);
    procedure tblModeloCodNSetText(Sender: TField; const Text: String);

    procedure tblServicoCodSer2SetText(Sender: TField; const Text: String);
    procedure tblModeloCod2SetText(Sender: TField; const Text: String);

    // procedure tblSetorSetText(Sender: TField;  const Text: String);
    procedure tblGlebaSetText(Sender: TField; const Text: String);
    procedure tblQuadraSetText(Sender: TField; const Text: String);

    procedure Valide_Modelo(Sender: TField);
    procedure Valide_Servico(Sender: TField);

    procedure Valide_ModeloN(Sender: TField);
    procedure Valide_ServicoN(Sender: TField);
    procedure Valide_GlebaN(Sender: TField);
    procedure Valide_QuadraN(Sender: TField);

    //

    // procedure Valide_Setor(Sender: TField);
    procedure Valide_Gleba(Sender: TField);
    procedure Valide_Quadra(Sender: TField);

    procedure Valide2_Modelo(Sender: TField);
    procedure Valide2_Servico(Sender: TField);
    // procedure Valide_Setor(Sender: TField);
    procedure Valide2_Gleba(Sender: TField);
    procedure Valide2_Quadra(Sender: TField);

    procedure Valide_Codigo(Sender: TField);
    function Verifique_Cod(dbCombo: TCustomComboBox; ttext: string): Integer;

    // para os modelos e serviços
    // procedure ModeloCodGetText_Produtividade(Sender: TField; var Text: String;
    // DisplayText: Boolean);
    // procedure ServicoCodGetText_Produtividade(Sender: TField; var Text: String;
    // DisplayText: Boolean);

    { Private declarations }
  public
    { Public declarations }
    EditeMestre, EditeTrabMov, EditeTrabNoturno, EditeTrabTarefa: TArmeEdicao;
    Recomece: Boolean;
    GlebaAtual: string;
    function PegQuantidade(tquadra, tcodser, tnum: string;
      dtaponto, dtafim: TDate): double;

    function AgoraVouRecomecar(): Boolean;

  end;

  TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    tnum: string;
    ttp: string;
    ttipo: string;
    tprod: string;
  end;

  TRecTrab = class(TObject)
    FAZMOV: string;
    BL: string;
    NUM_MOD: string;
    CODSER: string;
    DIA1: string;
    DIA2: string;
    DIA3: string;
    DIA4: string;
    DIA5: string;
    DIA6: string;
    DIA7: string;
    ok: string;
    quant: double;
    DIARIA: double;
  end;

  TCLTCodigo = Class(TObject)
    INDCod: string;
    DESCCod: string;
    Diarias: Currency;
    Horas50: Currency;
    Horas100: Currency;
    HorasFe: Currency;
    DiariasN: double;
    Horas50N: double;
    HorasFeN: double;
    Diarias_ADC: Currency;
    GRATIF_ADC: Currency;
    Horas_Efetivas: Currency;
    Compati: string;
    quant: double;
  end;

const
  // mestre
  COD_mst = 0;
  NOME_mst = 1;

  // trabmov
  Gleba_TrabMov = 0;
  quadra_TrabMov = 1;
  Modelo_TrabMov = 2;
  Servico_TRabMov = 3;
  Dia1_TRabMov = 4;
  Dia2_TRabMov = 5;
  Dia3_TRabMov = 6;
  Dia4_TRabMov = 7;
  Dia5_TRabMov = 8;
  Dia6_TRabMov = 9;
  Dia7_TRabMov = 10;
  ok_trabMov = 11;
  Quant_trabMov = 12;
  Diaria_trabMov = 13;

  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;

  SEMANAS_ANT = 28;
  SEMANAS_ANT_2 = 56;

var
  FrmNovoTrab_ponto: TFrmNovoTrab_ponto;

implementation

uses FNovofiltroTrab, fserv, Clipbrd, u_dmadofinan;

{$R *.DFM}

procedure TFrmNovoTrab_ponto.FormCreate(Sender: TObject);
var
  ind1, colunas, linhas: Integer;
  ponto: Tpoint;
  objguarde: TObjDoc;
  campo: TField;
begin

  GlebaAtual := '';
  Dmadofinan.AtualQuery('SERVICOMODELO');

  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditeTrabMov := TArmeEdicao.Create(self, DBGTrabMov);
  EditeTrabNoturno := TArmeEdicao.Create(self, DBGTrabNoturno);

  with frmNovoFiltroTrab do
  begin
    with oTRabCad do
    begin
      DBGrid := DBGMestre;
      sbTotal := sbMestre;
    end;

    with oTrabMov do
    begin
      DBGrid := DBGTrabMov;
      // sbTotal := sbCoopMov;
    end;
    with oTrabNoturno do
    begin
      DBGrid := DBGTrabNoturno;
      // sbTotal := sbCoopMov;
    end;

    with oTrabMovAnterior do
    begin
      DBGrid := DBGDiaristasAnterior;
    end;

    with oTrabNoturnoAnterior do
    begin
      DBGrid := dbgNoturnoAnterior;
    end;

  end;
  Recomece := true;

  // preenche modelo
  Dmadofinan.AtualQuery('MODELO');
  with Dmadofinan.QrModelo do
  begin
    filtered := false;
    // if active = false then
    // active := true;
    First;
    DBCBModelo.Items.Clear;
    DBCBModeloN.Items.Clear;
    DBCBModelo2.Items.Clear;
    while not eof do
    begin
      objguarde := TObjDoc.Create;
      objguarde.tDoc := fieldbyName('NUM').asString;
      DBCBModelo.Items.AddObject(fieldbyName('NUM').asString + ' ' +
        fieldbyName('Descricao').asString, objguarde);
      DBCBModeloN.Items.AddObject(fieldbyName('NUM').asString + ' ' +
        fieldbyName('Descricao').asString, objguarde);
      DBCBModelo2.Items.AddObject(fieldbyName('NUM').asString + ' ' +
        fieldbyName('Descricao').asString, objguarde);
      next;
    end;
    DBCBModelo.ItemIndex := -1;
    DBCBModeloN.ItemIndex := -1;
    DBCBModelo2.ItemIndex := -1;
    // Active := false;
  end;

  with DBCbServicos do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabMov;
    DataField := 'CODSER';
    CharCase := ecuppercase;
    Field.onSetText := tblServicoCodSerSetText;
    onEnter := DBCbServicosEnter;
    // verifica necessidade de recarregar ITems pela alteraçOes no modelo
  end;

  with DBCBServicosN do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabNoturno;
    DataField := 'CODSER';
    CharCase := ecuppercase;
    Field.onSetText := tblServicoCodSerNSetText;
    onEnter := DBCbServicosNEnter;
    // verifica necessidade de recarregar ITems pela alteraçOes no modelo
  end;

  with DBCBModelo do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabMov;
    DataField := 'NUM_MOD';
    CharCase := ecuppercase;
    onChange := DBcbModeloChange;
    Field.onSetText := tblModeloCodSetText;
    onEnter := DBCbModeloEnter;
  end;
  with DBCBModeloN do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabNoturno;
    DataField := 'NUM_MOD';
    CharCase := ecuppercase;
    onChange := DBcbModeloNChange;
    Field.onSetText := tblModeloCodNSetText;
    onEnter := DBCbModeloNEnter;
  end;

  with DBCBGlebas do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabMov;
    DataField := 'FAZMOV';
    CharCase := ecuppercase;
    Field.onSetText := tblGlebaSetText;
    onEnter := DBCBGlebasEnter;
    onChange := DBCBGlebasChange;
    // onEnter := DBCbModeloEnter;
  end;
  with DBCBGlebasN do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabNoturno;
    DataField := 'FAZMOV';
    CharCase := ecuppercase;
    Field.onSetText := tblGlebaSetText;
    onEnter := DBCBGlebasNEnter;
    onChange := DBCBGlebasNChange;
    // onEnter := DBCbModeloEnter;
  end;

  with DBCBQuadras do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabMov;
    DataField := 'BL';
    CharCase := ecuppercase;
    Field.onSetText := tblQuadraSetText;
    onEnter := DBCBQuadrasEnter;
  end;

  with DBCBQuadrasN do
  begin
    Sorted := true;
    DataSource := frmNovoFiltroTrab.dsTRabNoturno;
    DataField := 'BL';
    CharCase := ecuppercase;
    Field.onSetText := tblQuadraSetText;
    onEnter := DBCBQuadrasNEnter;
  end;

  // inherited;
  if Recomece = true then
  begin
    { pgGeral.Visible := false;
      if frmNovoFiltroTrab.UsaThread then
      begin
      tsProdutividade.TabVisible := true;
      end
      else
      tsProdutividade.TabVisible := false;


      tsSemanaAnterior.Caption := 'Semanas &Ant';
      with frmNovoFiltroTrab do
      begin
      frmNovoFiltroTrab.oTRabCad.DBGrid.DataSource :=
      frmNovoFiltroTrab.dsTrabCad;
      DBGMestre.DataSource := frmNovoFiltroTrab.dsTrabCad;

      frmNovoFiltroTrab.oTrabMov.DBGrid.DataSource :=
      frmNovoFiltroTrab.dsTRabMov;
      DBGTrabMov.DataSource := frmNovoFiltroTrab.dsTRabMov;

      frmNovoFiltroTrab.oTrabNoturno.DBGrid.DataSource :=
      frmNovoFiltroTrab.dsTRabNoturno;
      DBGTrabNoturno.DataSource := frmNovoFiltroTrab.dsTRabNoturno;

      frmNovoFiltroTrab.oTrabMovAnterior.DBGrid.DataSource :=
      frmNovoFiltroTrab.dsDiaristasAnterior;
      DBGDiaristasAnterior.DataSource := frmNovoFiltroTrab.dsDiaristasAnterior;

      frmNovoFiltroTrab.oTrabNoturnoAnterior.DBGrid.DataSource :=
      frmNovoFiltroTrab.dsNoturnoAnterior;

      dbgNoturnoAnterior.DataSource := frmNovoFiltroTrab.dsNoturnoAnterior;

      dsDados := frmNovoFiltroTrab.dsTrabCad;

      frmNovoFiltroTrab.oTRabCad.ConfigureDBGrid;
      frmNovoFiltroTrab.oTrabMov.ConfigureDBGrid;
      frmNovoFiltroTrab.oTrabNoturno.ConfigureDBGrid;

      frmNovoFiltroTrab.oTrabMovAnterior.ConfigureDBGrid;

      frmNovoFiltroTrab.oTrabNoturnoAnterior.ConfigureDBGrid;



      // FrmNovoFiltroTrab.oTrabTarefa.ConfigureDBGrid;

      with DBGMestre do
      begin
      Left := ((DBGMestre.parent.width - width) div 2) - 1;
      end;

      with DBGTrabMov do
      begin
      if width > parent.width then
      begin
      width := parent.width - 12;
      Left := 6;
      end
      else
      Left := ((parent.width - width) div 2) - 1;

      end;
      with DBGTrabNoturno do
      begin
      if width > parent.width then
      begin
      width := parent.width - 12;
      Left := 6;
      end
      else
      Left := ((parent.width - width) div 2) - 1;

      end;
      with dbgNoturnoAnterior do
      begin
      if width > parent.width then
      begin
      width := parent.width - 12;
      Left := 6;
      end
      else
      Left := ((parent.width - width) div 2) - 1;

      end;
      with DBGDiaristasAnterior do
      begin
      if width > parent.width then
      begin
      width := parent.width - 12;
      Left := 6;
      end
      else
      Left := ((parent.width - width) div 2) - 1;

      end;

      frmNovoFiltroTrab.oTRabCad.Otable.First;
      frmNovoFiltroTrab.oTRabCad.DBGrid.Refresh;
      frmNovoFiltroTrab.oTRabCad.Otable.First;

      with frmNovoFiltroTrab.oTrabMov do
      begin
      Otable.First;
      DBGrid.Refresh;
      // ColocaTotal;
      end;
      with frmNovoFiltroTrab.oTrabNoturno do
      begin
      Otable.First;
      DBGrid.Refresh;
      // ColocaTotal;
      end;
      with frmNovoFiltroTrab.oTrabMov.Otable do
      begin
      with fieldbyName('QUANT') as TBCDField do
      begin
      EditFormat := '#,###,##0.00';
      DisplayFormat := '#,###,##0.00';
      end;
      with fieldbyName('BL') as TStringField do
      EditMask := '999;1; ';
      end;
      with frmNovoFiltroTrab.oTrabNoturno.Otable do
      begin
      with fieldbyName('QUANT') as TBCDField do
      begin
      EditFormat := '#,###,##0.00';
      DisplayFormat := '#,###,##0.00';
      end;
      with fieldbyName('BL') as TStringField do
      EditMask := '999;1; ';
      end;

      frmNovoFiltroTrab.oTRabCad.ColocaTotal;

      end;

      MonteEdits;

      with EditeMestre do
      begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
      end;
      with EditeTrabMov do
      begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
      end;
      with EditeTrabNoturno do
      begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
      end;

      // Recomece := false;

      pgGeral.Visible := true;
      pgGeral.ActivePage := tsMestre;
      // FrmNovoFiltroTrab.oTRabCad.DbGrid.SetFocus;
      EditeDados := EditeMestre;

      Recomece := false;
    }

    AgoraVouRecomecar;
  end;

  Screen.Cursor := crDefault;
end;

function TFrmNovoTrab_ponto.AgoraVouRecomecar: Boolean;
begin
  try
    pgGeral.Visible := false;

    with frmNovoFiltroTrab do
    begin
      self.Caption := 'Lançamentos Ponto' + ' Semana:' +
        FormatDateTime('dd/mm/yyyy', dtData1.Date);
      frmNovoFiltroTrab.oTRabCad.DBGrid.DataSource :=
        frmNovoFiltroTrab.dsTrabCad;
      DBGMestre.DataSource := frmNovoFiltroTrab.dsTrabCad;

      frmNovoFiltroTrab.oTrabMov.DBGrid.DataSource :=
        frmNovoFiltroTrab.dsTRabMov;
      DBGTrabMov.DataSource := frmNovoFiltroTrab.dsTRabMov;

      frmNovoFiltroTrab.oTrabNoturno.DBGrid.DataSource :=
        frmNovoFiltroTrab.dsTRabNoturno;
      DBGTrabNoturno.DataSource := frmNovoFiltroTrab.dsTRabNoturno;

      frmNovoFiltroTrab.oTrabMovAnterior.DBGrid.DataSource :=
        frmNovoFiltroTrab.dsDiaristasAnterior;
      DBGDiaristasAnterior.DataSource := frmNovoFiltroTrab.dsDiaristasAnterior;

      frmNovoFiltroTrab.oTrabNoturnoAnterior.DBGrid.DataSource :=
        frmNovoFiltroTrab.dsNoturnoAnterior;

      dbgNoturnoAnterior.DataSource := frmNovoFiltroTrab.dsNoturnoAnterior;

      dsDados := frmNovoFiltroTrab.dsTrabCad;

      frmNovoFiltroTrab.oTRabCad.ConfigureDBGrid;
      frmNovoFiltroTrab.oTrabMov.ConfigureDBGrid;
      frmNovoFiltroTrab.oTrabNoturno.ConfigureDBGrid;

      frmNovoFiltroTrab.oTrabMovAnterior.ConfigureDBGrid;

      frmNovoFiltroTrab.oTrabNoturnoAnterior.ConfigureDBGrid;

      tsSemanaAnterior.Caption := 'Semanas &Ant';
      if frmNovoFiltroTrab.UsaThread then
      begin
        tsProdutividade.TabVisible := true;
      end
      else
        tsProdutividade.TabVisible := false;


      // FrmNovoFiltroTrab.oTrabTarefa.ConfigureDBGrid;

      with DBGMestre do
      begin
        Left := ((DBGMestre.parent.width - width) div 2) - 1;
      end;

      with DBGTrabMov do
      begin
        if width > parent.width then
        begin
          width := parent.width - 12;
          Left := 6;
        end
        else
          Left := ((parent.width - width) div 2) - 1;

      end;
      with DBGTrabNoturno do
      begin
        if width > parent.width then
        begin
          width := parent.width - 12;
          Left := 6;
        end
        else
          Left := ((parent.width - width) div 2) - 1;

      end;
      with dbgNoturnoAnterior do
      begin
        if width > parent.width then
        begin
          width := parent.width - 12;
          Left := 6;
        end
        else
          Left := ((parent.width - width) div 2) - 1;

      end;
      with DBGDiaristasAnterior do
      begin
        if width > parent.width then
        begin
          width := parent.width - 12;
          Left := 6;
        end
        else
          Left := ((parent.width - width) div 2) - 1;

      end;

      frmNovoFiltroTrab.oTRabCad.Otable.First;
      frmNovoFiltroTrab.oTRabCad.DBGrid.Refresh;
      frmNovoFiltroTrab.oTRabCad.Otable.First;

      with frmNovoFiltroTrab.oTrabMov do
      begin
        Otable.First;
        DBGrid.Refresh;
        // ColocaTotal;
      end;
      with frmNovoFiltroTrab.oTrabNoturno do
      begin
        Otable.First;
        DBGrid.Refresh;
        // ColocaTotal;
      end;
      with frmNovoFiltroTrab.oTrabMov.Otable do
      begin
        with fieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '#,###,##0.00';
          DisplayFormat := '#,###,##0.00';
        end;
        with fieldbyName('BL') as TStringField do
          EditMask := '999;1; ';
      end;
      with frmNovoFiltroTrab.oTrabMov.Otable do
      begin
        with fieldbyName('DIARIA') as TBCDField do
        begin
          EditFormat := '#,###,##0.00';
          DisplayFormat := '#,###,##0.00';
        end;

      end;
      with frmNovoFiltroTrab.oTrabNoturno.Otable do
      begin
        with fieldbyName('QUANT') as TBCDField do
        begin
          EditFormat := '#,###,##0.00';
          DisplayFormat := '#,###,##0.00';
        end;
        with fieldbyName('BL') as TStringField do
          EditMask := '999;1; ';
      end;

      with frmNovoFiltroTrab.oTrabNoturno.Otable do
      begin
        with fieldbyName('DIARIA') as TBCDField do
        begin
          EditFormat := '#,###,##0.00';
          DisplayFormat := '#,###,##0.00';
        end;

      end;


      frmNovoFiltroTrab.oTRabCad.ColocaTotal;

    end;

    MonteEdits;

    with EditeMestre do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
    end;
    with EditeTrabMov do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
    end;
    with EditeTrabNoturno do
    begin
      EPanel.parent := PnEditar.parent;
      Top := PnEditar.Top + 5;
      Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
    end;

    // Recomece := false;

    pgGeral.Visible := true;
    pgGeral.ActivePage := tsMestre;
    // FrmNovoFiltroTrab.oTRabCad.DbGrid.SetFocus;
    EditeDados := EditeMestre;

    Recomece := false;
  except
    ShowMessage('Erro');
    raise;
  end;

end;

procedure TFrmNovoTrab_ponto.FormActivate(Sender: TObject);
begin
  inherited;
  if Recomece = true then
  begin
    AgoraVouRecomecar;

  end;
end;

procedure TFrmNovoTrab_ponto.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  if not(dsDados.DataSet.State in [dsBrowse]) then
    abort;
  inherited;

end;

procedure TFrmNovoTrab_ponto.SairUpdate(Sender: TObject);

begin

  if dsDados.DataSet <> nil then
  begin
    if (dsDados.DataSet.State in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmNovoTrab_ponto.ConsultaExecute(Sender: TObject);
begin
  if not(dsDados.DataSet.State in [dsBrowse]) then
    exit;
  // if (EditeDados <> nil) and EditeDados.Focused then
  // EditeDados.Close;

  frmNovoFiltroTrab.Show;

end;

procedure TFrmNovoTrab_ponto.ConsultaUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;
end;


procedure TFrmNovoTrab_ponto.DataSetEdit1Execute(Sender: TObject);
begin
  inherited;
  //
end;

procedure TFrmNovoTrab_ponto.DataSetEdit1Update(Sender: TObject);
begin
  if (dsDados <> nil) and
    ((UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABCAD') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABMOVANTERIOR') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNOANTERIOR')) then
  begin
    (Sender as TAction).enabled := false;
  end
  else
    inherited;

end;

procedure TFrmNovoTrab_ponto.DataSetDelete1Update(Sender: TObject);
begin
  if (dsDados <> nil) and
    ((UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABCAD') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABMOVANTERIOR') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNOANTERIOR')) then
  begin
    (Sender as TAction).enabled := false;
  end
  else
    inherited;

end;

procedure TFrmNovoTrab_ponto.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmNovoTrab_ponto.FormDestroy(Sender: TObject);
begin
  inherited;
  EditeMestre.Free;
  EditeTrabMov.Free;
  EditeTrabNoturno.Free;
  // EditeTrabTarefa.Free;
end;

procedure TFrmNovoTrab_ponto.MonteEdits;
begin

  DBCBModelo.Field.onValidate := Valide_Modelo;
  DBCbServicos.Field.onValidate := Valide_Servico;
  DBCBGlebas.Field.onValidate := Valide_Gleba;
  DBCBQuadras.Field.onValidate := Valide_Quadra;

  DBCBModeloN.Field.onValidate := Valide_ModeloN;
  DBCBServicosN.Field.onValidate := Valide_ServicoN;
  DBCBGlebasN.Field.onValidate := Valide_GlebaN;
  DBCBQuadrasN.Field.onValidate := Valide_QuadraN;

  with EditeTrabMov do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGTrabMov.Columns[Gleba_TrabMov].Title.Caption;
    OEdite[Count - 1, 0] := DBCBGlebas;

    Cabecalho[Count - 1, 1] := DBGTrabMov.Columns[quadra_TrabMov].Title.Caption;
    OEdite[Count - 1, 1] := DBCBQuadras;

    Add('');
    Cabecalho[Count - 1, 0] := DBGTrabMov.Columns[Modelo_TrabMov].Title.Caption;
    OEdite[Count - 1, 0] := DBCBModelo;

    Cabecalho[Count - 1, 1] := DBGTrabMov.Columns[Servico_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := DBCbServicos;

    Add('');

    Cabecalho[Count - 1, 0] := DBGTrabMov.Columns[Dia1_TRabMov].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGTrabMov.Columns[Dia1_TRabMov]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;
    Cabecalho[Count - 1, 1] := DBGTrabMov.Columns[Dia2_TRabMov].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabMov.Columns[Dia2_TRabMov]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 2] := DBGTrabMov.Columns[Dia3_TRabMov].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGTrabMov.Columns[Dia3_TRabMov]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 3] := DBGTrabMov.Columns[Dia4_TRabMov].Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGTrabMov.Columns[Dia4_TRabMov]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 4] := DBGTrabMov.Columns[Dia5_TRabMov].Title.Caption;
    OEdite[Count - 1, 4] := CrieDBEDit(DBGTrabMov.Columns[Dia5_TRabMov]);
    with OEdite[Count - 1, 4] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 5] := DBGTrabMov.Columns[Dia6_TRabMov].Title.Caption;
    OEdite[Count - 1, 5] := CrieDBEDit(DBGTrabMov.Columns[Dia6_TRabMov]);
    with OEdite[Count - 1, 5] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 6] := DBGTrabMov.Columns[Dia7_TRabMov].Title.Caption;
    OEdite[Count - 1, 6] := CrieDBEDit(DBGTrabMov.Columns[Dia7_TRabMov]);
    with OEdite[Count - 1, 6] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    { Cabecalho[Count-1,2] := DBGTrabMov.Columns[DIA2_TrabMov].Title.caption;
      OEdite[Count-1,2] := CrieDBEDit(DBGTrabMov.Columns[DIA2_TrabMov]); }

    Add('');
    Cabecalho[Count - 1, 0] := DBGTrabMov.Columns[ok_trabMov].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGTrabMov.Columns[ok_trabMov]);

    Cabecalho[Count - 1, 1] := DBGTrabMov.Columns[Quant_trabMov].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabMov.Columns[Quant_trabMov]);

    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      onEnter := EntraQuant;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 1] := DBGTrabMov.Columns[Diaria_trabMov].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabMov.Columns[Diaria_trabMov]);


    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      //onEnter := EntraQuant;
      width := width + (2 * 6);
    end;


  end;

  with EditeTrabNoturno do
  begin
    Clear;
    Add('');

    Cabecalho[Count - 1, 0] := DBGTrabNoturno.Columns[Gleba_TrabMov]
      .Title.Caption;
    OEdite[Count - 1, 0] := DBCBGlebasN;

    Cabecalho[Count - 1, 1] := DBGTrabNoturno.Columns[quadra_TrabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := DBCBQuadrasN;

    Add('');
    Cabecalho[Count - 1, 0] := DBGTrabNoturno.Columns[Modelo_TrabMov]
      .Title.Caption;
    OEdite[Count - 1, 0] := DBCBModeloN;

    Cabecalho[Count - 1, 1] := DBGTrabNoturno.Columns[Servico_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := DBCBServicosN;

    Add('');

    Cabecalho[Count - 1, 0] := DBGTrabNoturno.Columns[Dia1_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGTrabNoturno.Columns[Dia1_TRabMov]);
    with OEdite[Count - 1, 0] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;
    Cabecalho[Count - 1, 1] := DBGTrabNoturno.Columns[Dia2_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabNoturno.Columns[Dia2_TRabMov]);
    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 2] := DBGTrabNoturno.Columns[Dia3_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGTrabNoturno.Columns[Dia3_TRabMov]);
    with OEdite[Count - 1, 2] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 3] := DBGTrabNoturno.Columns[Dia4_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 3] := CrieDBEDit(DBGTrabNoturno.Columns[Dia4_TRabMov]);
    with OEdite[Count - 1, 3] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 4] := DBGTrabNoturno.Columns[Dia5_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 4] := CrieDBEDit(DBGTrabNoturno.Columns[Dia5_TRabMov]);
    with OEdite[Count - 1, 4] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 5] := DBGTrabNoturno.Columns[Dia6_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 5] := CrieDBEDit(DBGTrabNoturno.Columns[Dia6_TRabMov]);
    with OEdite[Count - 1, 5] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 6] := DBGTrabNoturno.Columns[Dia7_TRabMov]
      .Title.Caption;
    OEdite[Count - 1, 6] := CrieDBEDit(DBGTrabNoturno.Columns[Dia7_TRabMov]);
    with OEdite[Count - 1, 6] as TDBEdit do
    begin
      onEnter := Passa;
      Field.onValidate := Valide_Codigo;
      width := width + (2 * 6);
    end;

    { Cabecalho[Count-1,2] := DBGTrabNoturno.Columns[DIA2_TrabMov].Title.caption;
      OEdite[Count-1,2] := CrieDBEDit(DBGTrabNoturno.Columns[DIA2_TrabMov]); }

    Add('');
    Cabecalho[Count - 1, 0] := DBGTrabNoturno.Columns[ok_trabMov].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGTrabNoturno.Columns[ok_trabMov]);

    Cabecalho[Count - 1, 1] := DBGTrabNoturno.Columns[Quant_trabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabNoturno.Columns[Quant_trabMov]);

    with OEdite[Count - 1, 1] as TDBEdit do
    begin
      onEnter := EntraQuant;
      width := width + (2 * 6);
    end;

    Cabecalho[Count - 1, 1] := DBGTrabNoturno.Columns[Diaria_trabMov]
      .Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGTrabNoturno.Columns[Diaria_trabMov]);





  end;

  // EditeMestre.ArmeEdicao;
  EditeTrabMov.ArmeEdicao;
  EditeTrabNoturno.ArmeEdicao;
  // EditeTrabTarefa.ArmeEdicao;

end;

procedure TFrmNovoTrab_ponto.Passa(Sender: TObject);
var
  ind: Integer;
begin
  ind := -1;
  with Sender as TDBEdit do
  begin
    if (copy(Field.FieldName, 1, 3) = 'DIA') and (length(Field.FieldName) > 3)
    then
    begin
      try
        ind := strtoint(copy(Field.FieldName, 4, 1));
      except
        exit;
      end;
    end
    else
      exit;
    if not(trim(Field.asString) = '') then
      exit;
  end;
  if ind <> -1 then
  begin
    frmNovoFiltroTrab.AdoLista.Filter := 'CODCAD = ''' +
      frmNovoFiltroTrab.oTRabCad.Otable.fieldbyName('CODCAD').asString + '''';
    frmNovoFiltroTrab.AdoLista.filtered := true;
    // ind_cad := FrmNovoFiltroTrab.ListaAssociado.IndexOf(FrmNovoFiltroTrab.oTrabCad.oTable.FieldByName('CODCAD').asString);
    if frmNovoFiltroTrab.AdoLista.RecordCount > 0 then
    begin
      if frmNovoFiltroTrab.AdoLista.fieldbyName('COMPATIVEL' + inttostr(ind))
        .asString = 'N' then
        SelectNext(Sender as TwinCOntrol, true, true);
    end;
  end;

end;

procedure TFrmNovoTrab_ponto.EntraQuant(Sender: TObject);
begin
  with Sender as TDBEdit do
  begin

    if (Field.asFloat = 0) and
      (not(trim(Field.DataSet.fieldbyName('ok').asString) = '')) and
      (not(trim(Field.DataSet.fieldbyName('ok').asString) = '')) then
    begin
      try
        Field.asFloat := PegQuantidade(Field.DataSet.fieldbyName('BL').asString,
          Field.DataSet.fieldbyName('CODSER').asString,
          Field.DataSet.fieldbyName('NUM_MOD').asString,
          Field.DataSet.fieldbyName('DATA').asdatetime,
          Field.DataSet.fieldbyName('DATA').asdatetime);
      except
        exit;
      end;
    end
    else
      exit;

  end;

end;

procedure TFrmNovoTrab_ponto.Valide_Codigo(Sender: TField);
var
  ind: string;
  ttext: string;
begin
  with Sender as TField do
  begin
    if trim(Text) = '' then
      exit;
    ttext := Text;
    if length(ttext) < 2 then
    begin
      ttext := ttext + ' ';
      Text := ttext;
    end;
    if frmNovoFiltroTrab.oFolhaAtual.TABCODIGo.IndexOf(ttext) = -1 then
    begin
      raise ERangeError.CreateFmt('Codigo Invalido', []);
    end;
  end;

end;

procedure TFrmNovoTrab_ponto.tblCoopCodCodSetText(Sender: TField;
  const Text: String);
begin
  try
    (Sender as TStringField).value := ConvertaStr(Text, 4);
  except
    raise;
  end;
end;

{
  procedure TFrmNovoTrab_ponto.ServicoCodGetText_Produtividade(Sender: TField;
  var Text: String; DisplayText: Boolean);
  begin
  Text := ServicoDesc((Sender as TStringField).value);
  end;

  procedure TFrmNovoTrab_ponto.ModeloCodGetText_Produtividade(Sender: TField;
  var Text: String; DisplayText: Boolean);
  begin

  Text := ModeloDesc((Sender as TStringField).value);

  end;
}
procedure TFrmNovoTrab_ponto.SetEdit_AtualTotal(Sender: TField;
  const Text: String);
var
  tvalor: double;
  ind: Integer;
  // oListaReg : TRegAssoc;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;
  with Sender as TBCDField do
  begin
    with frmNovoFiltroTrab do
    begin
      // ind := FrmNovoFiltroTrab.ListaAssociado.IndexOf(FrmNovoFiltroTrab.oTRabCad.oTable.FieldbyName('CODCAD').asString);
      frmNovoFiltroTrab.AdoLista.Filter := 'CODCAD = ''' +
        frmNovoFiltroTrab.oTRabCad.Otable.fieldbyName('CODCAD').asString + '''';
      frmNovoFiltroTrab.AdoLista.filtered := true;
      // ind_cad := FrmNovoFiltroTrab.ListaAssociado.IndexOf(FrmNovoFiltroTrab.oTrabCad.oTable.FieldByName('CODCAD').asString);

      try
        value := tvalor;
      except

      end;

      if frmNovoFiltroTrab.AdoLista.RecordCount > 0 then
      begin
        // FrmNovoFiltroTrab.ListaAssociado.Objects[ind] := oListaReg;
        frmNovoFiltroTrab.oTRabCad.Otable.Refresh;
        frmNovoFiltroTrab.oTRabCad.ColocaTotal;
      end;
    end;
  end;

end;

procedure TFrmNovoTrab_ponto.spAtividadeClick(Sender: TObject);
var
  str: string;
  campo: TField;
  oLinq: TLinq;
  adosoma, adosomatodos: TAdoDataSet;
  tinicio, tfim, tiniciogrupo, tfimgrupo, tdatapesq: TDate;
  i: Integer;
  dia: string;
  strcondicao, strcondicaopassado, tequipe, ttrab: string;
  horas_efetiva, Diarias, horas_extra, areas, quant: double;
  tok: string;
  dataok: TDate;
  nequipe, i_compara, i_comparatrab: Integer;
  datafinal, datainicio: TDate;
  Inicio_PrimeiroPeriodo, dataok_passado, tdatapesqtrab, tfimpesqtrab, tfimpesq,
    tfimpassado: TDate;
  ListaEquipe: TStrings;
  velhocursor: TCursor;
begin
  if frmNovoFiltroTrab.UsaThread = false then
    exit;

  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  if frmNovoFiltroTrab.oThreadProduto <> nil then
    if Assigned(frmNovoFiltroTrab.oThreadProduto) then
    begin
      if not frmNovoFiltroTrab.oThreadProduto.Finished then
        frmNovoFiltroTrab.oThreadProduto.WaitFor;
      FreeandNil(frmNovoFiltroTrab.oThreadProduto);
    end;
  if frmNovoFiltroTrab.oThreadEnchaAtividade <> nil then
    if Assigned(frmNovoFiltroTrab.oThreadEnchaAtividade) then
    begin
      if not frmNovoFiltroTrab.oThreadEnchaAtividade.Finished then
        frmNovoFiltroTrab.oThreadEnchaAtividade.WaitFor;
      FreeandNil(frmNovoFiltroTrab.oThreadEnchaAtividade);
    end;
  if frmNovoFiltroTrab.oThread_AtividadePassado <> nil then
    if Assigned(frmNovoFiltroTrab.oThread_AtividadePassado) then
    begin
      if not frmNovoFiltroTrab.oThread_AtividadePassado.Finished then

        frmNovoFiltroTrab.oThread_AtividadePassado.WaitFor;
      FreeandNil(frmNovoFiltroTrab.oThread_AtividadePassado);

    end;
  Inicio_PrimeiroPeriodo := frmNovoFiltroTrab.dtData1.Date - SEMANAS_ANT;

  str := '( TRAB = ' + QuotedStr(frmNovoFiltroTrab.oTRabCad.Otable.fieldbyName
    ('CODCAD').asString) + ' ) AND (BL <> null) ';
  oLinq := TLinq.Create;
  adosoma := TAdoDataSet.Create(self);
  oLinq.Condicao := str;
  oLinq.Destino := adosoma;
  oLinq.origem := frmNovoFiltroTrab.adoAtividade;
  oLinq.Agregados.Add('SUM(DIARIAS)');
  oLinq.Agregados.Add('SUM(HORAS_EXTRA)');
  oLinq.Agregados.Add('SUM(HORAS_EFETIVA)');
  oLinq.CamposGroup.Add('FAZMOV');
  oLinq.CamposGroup.Add('BL');
  oLinq.CamposGroup.Add('NUM_MOD');
  oLinq.CamposGroup.Add('CODSER');
  oLinq.Groupby();

  frmNovoFiltroTrab.adoSomaAtividade.Recordset := nil;

  frmNovoFiltroTrab.adoSomaAtividade.CreateDataSet;
  ttrab := frmNovoFiltroTrab.oTRabCad.Otable.fieldbyName('CODCAD').asString;
  ListaEquipe := TStringList.Create;
  //
  adosoma.First;
  while not adosoma.eof do
  begin

    if adosoma.fieldbyName('HORAS_EFETIVA').asFloat = 0 then
    begin
      adosoma.next;
      continue;
    end;

    horas_efetiva := 0;
    horas_extra := 0;
    Diarias := 0;
    ListaEquipe.Clear;
    tequipe := '';
    tok := '';
    dataok := 0;
    tinicio := 0;
    tfim := 0;
    tiniciogrupo := 0;
    tfimgrupo := 0;
    quant := 0;
    str := '';
    strcondicao := '';
    if trim(adosoma.fieldbyName('FAZMOV').asString) <> '' then
      strcondicao := strcondicao + '(FAZMOV = ''' +
        adosoma.fieldbyName('FAZMOV').asString + ''') ';
    if trim(adosoma.fieldbyName('BL').asString) <> '' then
      strcondicao := strcondicao + ' AND (BL = ''' + adosoma.fieldbyName('BL')
        .asString + ''') ';
    if trim(adosoma.fieldbyName('NUM_MOD').asString) <> '' then
      strcondicao := strcondicao + ' AND (NUM_MOD = ''' +
        adosoma.fieldbyName('NUM_MOD').asString + ''') ';
    if trim(adosoma.fieldbyName('CODSER').asString) <> '' then
      strcondicao := strcondicao + ' AND (CODSER = ''' +
        adosoma.fieldbyName('CODSER').asString + ''') ';

    // DETERMINAR O INICIO DA ATIVIDADE (todas)
    // inicio para trabalhador
    frmNovoFiltroTrab.adoAtividade.Filter := '(TRAB = ''' + ttrab + ''') and ' +
      strcondicao;
    frmNovoFiltroTrab.adoAtividade.filtered := true;
    frmNovoFiltroTrab.adoAtividade.Sort := 'DATA';
    frmNovoFiltroTrab.adoAtividade.First;
    tinicio := frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO').asdatetime;

    frmNovoFiltroTrab.adoAtividade.Last;
    tfim := frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM').asdatetime;

    // inicio para todos
    frmNovoFiltroTrab.adoAtividade.Filter := strcondicao;
    frmNovoFiltroTrab.adoAtividade.filtered := true;
    frmNovoFiltroTrab.adoAtividade.Sort := 'DATA';
    frmNovoFiltroTrab.adoAtividade.First;
    tiniciogrupo := frmNovoFiltroTrab.adoAtividade.fieldbyName('Data')
      .asdatetime;
    frmNovoFiltroTrab.adoAtividade.Last;
    tfimgrupo := frmNovoFiltroTrab.adoAtividade.fieldbyName('Data').asdatetime;

    frmNovoFiltroTrab.adoAtividade.First;

    while not frmNovoFiltroTrab.adoAtividade.eof do
    begin

      if (frmNovoFiltroTrab.adoAtividade.fieldbyName('HORAS_EFETIVA')
        .asFloat = 0) then
      begin
        frmNovoFiltroTrab.adoAtividade.next;
        continue;
      end;

      if (frmNovoFiltroTrab.adoAtividade.fieldbyName('TRAB').asString <> ttrab)
      then
      begin
        if (ListaEquipe.IndexOf(frmNovoFiltroTrab.adoAtividade.fieldbyName
          ('TRAB').asString) = -1) then
          ListaEquipe.Add(frmNovoFiltroTrab.adoAtividade.fieldbyName('TRAB')
            .asString);

        horas_efetiva := horas_efetiva + frmNovoFiltroTrab.adoAtividade.
          fieldbyName('HORAS_EFETIVA').asFloat;
        Diarias := Diarias + frmNovoFiltroTrab.adoAtividade.fieldbyName
          ('DIARIAS').asFloat;
        horas_extra := horas_extra + frmNovoFiltroTrab.adoAtividade.fieldbyName
          ('HORAS_EXTRA').asFloat;
      end
      else
      begin
        // para o trabalhador ver inicio
        if tinicio > frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO').asdatetime
        then
          tinicio := frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO')
            .asdatetime;
        if tfim < frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM').asdatetime
        then
          tfim := frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM').asdatetime;

      end;
      if (frmNovoFiltroTrab.adoAtividade.fieldbyName('OK').asString <> '') then
      begin
        tok := 'X';
        dataok := frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM').asdatetime;
        quant := frmNovoFiltroTrab.adoAtividade.fieldbyName('QUANT').asFloat;
      end;
      // inicio grupo

      if tiniciogrupo > frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO').asdatetime
      then
        tiniciogrupo := frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO')
          .asdatetime;
      if tfimgrupo < frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM').asdatetime
      then
        tfimgrupo := frmNovoFiltroTrab.adoAtividade.fieldbyName('FIM')
          .asdatetime;

      frmNovoFiltroTrab.adoAtividade.next;
    end;


    // Determinado o inicio do serviço, verifica se há pode ter registro
    // anterior a ser pesquisado

    if ((tiniciogrupo - (Inicio_PrimeiroPeriodo + 6)) < 14) then
    begin // se o inicio da atividade em relação a primeira data da pesquisa
      // é menor que 2 semnas, devo procurar nas atividades anteriores para ver
      // se houve lançamentos para estas atividades

      // HOUVE OK?
      frmNovoFiltroTrab.adoatividadePassado.Filter := strcondicao +
        ' AND (OK = ''X'') ';
      frmNovoFiltroTrab.adoatividadePassado.filtered := true;
      dataok_passado := 0;

      if frmNovoFiltroTrab.adoatividadePassado.RecordCount > 0 then
      begin
        frmNovoFiltroTrab.adoatividadePassado.Sort := 'DATA DESC';
        dataok_passado := frmNovoFiltroTrab.adoatividadePassado.fieldbyName
          ('Data').asdatetime;
      end;
      if (dataok_passado = 0) then
      begin
        strcondicaopassado := strcondicao;
      end
      else
        strcondicaopassado := strcondicao + ' AND (DATA >= #' +
          FormatDateTime('dd/mm/yyyy', dataok_passado) + '#)';

      frmNovoFiltroTrab.adoatividadePassado.Filter := '(TRAB = ''' + ttrab +
        ''') AND ' + strcondicaopassado;
      frmNovoFiltroTrab.adoatividadePassado.filtered := true;
      frmNovoFiltroTrab.adoatividadePassado.Sort := 'DATA';
      frmNovoFiltroTrab.adoatividadePassado.First;
      // primeira data trab
      // tdatapesqtrab := FrmNovoFiltroTrab.adoatividadePassado.fieldbyName('INICIO')
      // .asdatetime;
      // primeira data grupo
      frmNovoFiltroTrab.adoatividadePassado.Filter := strcondicaopassado;
      frmNovoFiltroTrab.adoatividadePassado.filtered := true;
      if frmNovoFiltroTrab.adoatividadePassado.RecordCount > 0 then
      begin
        frmNovoFiltroTrab.adoatividadePassado.Sort := 'DATA';
        frmNovoFiltroTrab.adoatividadePassado.First;
        // soma as atividades do passado
        while not frmNovoFiltroTrab.adoatividadePassado.eof do
        begin
          if (ttrab = frmNovoFiltroTrab.adoatividadePassado.fieldbyName('TRAB')
            .asString) then
          begin
            adosoma.fieldbyName('DIARIAS').asFloat :=
              adosoma.fieldbyName('DIARIAS').asFloat +
              frmNovoFiltroTrab.adoatividadePassado.fieldbyName
              ('DIARIAS').asFloat;
            adosoma.fieldbyName('HORAS_EXTRA').asFloat :=
              adosoma.fieldbyName('HORAS_EXTRA').asFloat +
              frmNovoFiltroTrab.adoatividadePassado.fieldbyName
              ('HORAS_EXTRA').asFloat;
            adosoma.fieldbyName('DIARIAS').asFloat :=
              adosoma.fieldbyName('DIARIAS').asFloat +
              frmNovoFiltroTrab.adoatividadePassado.fieldbyName
              ('DIARIAS').asFloat;
            adosoma.fieldbyName('HORAS_EFETIVA').asFloat :=
              adosoma.fieldbyName('HORAS_EFETIVA').asFloat +
              frmNovoFiltroTrab.adoatividadePassado.fieldbyName
              ('HORAS_EFETIVA').asFloat;

            if tinicio > frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO').asdatetime
            then
              tinicio := frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO')
                .asdatetime;

          end
          else
          begin
            horas_efetiva := horas_efetiva +
              frmNovoFiltroTrab.adoatividadePassado.fieldbyName
              ('HORAS_EFETIVA').asFloat;
            horas_extra := horas_extra + frmNovoFiltroTrab.adoatividadePassado.
              fieldbyName('HORAS_EXTRA').asFloat;
            Diarias := Diarias + frmNovoFiltroTrab.adoatividadePassado.
              fieldbyName('DIARIAS').asFloat;
          end;
          if tiniciogrupo > frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO')
            .asdatetime then
            tiniciogrupo := frmNovoFiltroTrab.adoAtividade.fieldbyName('INICIO')
              .asdatetime;

          if (ttrab <> frmNovoFiltroTrab.adoatividadePassado.fieldbyName('TRAB')
            .asString) then
          begin
            if (ListaEquipe.IndexOf(frmNovoFiltroTrab.adoatividadePassado.
              fieldbyName('TRAB').asString) = -1) then
              ListaEquipe.Add(frmNovoFiltroTrab.adoatividadePassado.fieldbyName
                ('TRAB').asString);

          end;
          frmNovoFiltroTrab.adoatividadePassado.next;
        end;
      end;

    end;

    frmNovoFiltroTrab.adoSomaAtividade.Insert;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('INICIO').asdatetime
      := tinicio;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('FIM').asdatetime := tfim;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('BL').asString :=
      adosoma.fieldbyName('BL').asString;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('FAZMOV').asString :=
      adosoma.fieldbyName('FAZMOV').asString;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('NUM_MOD').asString :=
      adosoma.fieldbyName('NUM_MOD').asString;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('CODSER').asString :=
      adosoma.fieldbyName('CODSER').asString;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('DIARIAS').asFloat :=
      adosoma.fieldbyName('DIARIAS').asFloat;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('HORAS_EXTRA').asFloat :=
      adosoma.fieldbyName('HORAS_EXTRA').asFloat;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('HORAS_EFETIVA').asFloat :=
      adosoma.fieldbyName('HORAS_EFETIVA').asFloat;
    frmNovoFiltroTrab.adoSomaAtividade.POst;

    horas_efetiva := horas_efetiva + frmNovoFiltroTrab.adoSomaAtividade.
      fieldbyName('HORAS_EFETIVA').asFloat;
    Diarias := Diarias + frmNovoFiltroTrab.adoSomaAtividade.fieldbyName
      ('DIARIAS').asFloat;
    horas_extra := horas_extra + frmNovoFiltroTrab.adoSomaAtividade.fieldbyName
      ('HORAS_EXTRA').asFloat;

    frmNovoFiltroTrab.adoSomaAtividade.Edit;

    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('TOT_HORAS_EFETIVA').asFloat
      := horas_efetiva;

    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('TOT_DIAS_EFETIVA').asFloat
      := ptRound(horas_efetiva / 8, 2);

    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('PERC_TRAB').asFloat :=
      ptRound((frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('HORAS_EFETIVA')
      .asFloat / horas_efetiva) * 100, 1);
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('INICIOGRUPO').asdatetime :=
      tiniciogrupo;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('FIMGRUPO').asdatetime :=
      tfimgrupo;
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('OK').asString := '';
    frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('UNID').asString :=
      trim(ServicoUnid(adosoma.fieldbyName('CODSER').asString));

    if trim(tok) <> '' then
    begin
      frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('OK').asString := 'X';
      // se a quantidade foi informada junto com o ok (veja acima) é o que prevalece..
      if quant <> 0 then
      begin
        frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL')
          .asFloat := quant;
      end
      else
      begin // pegq dados nas tabelas
        datafinal := tfimgrupo;
        datainicio := tiniciogrupo;

        quant := PegQuantidade(frmNovoFiltroTrab.adoSomaAtividade.fieldbyName
          ('BL').asString, frmNovoFiltroTrab.adoSomaAtividade.fieldbyName
          ('CODSER').asString, frmNovoFiltroTrab.adoSomaAtividade.fieldbyName
          ('NUM_MOD').asString, datafinal, datafinal);
        frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL').asFloat :=
          frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL')
          .asFloat + quant;
        { if (copy(FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('UNID')
          .asString, 1, 2) = 'CX') then
          begin
          FrmNovoFiltroTrab.AdoProduto.Filter := '(QUA = ''' +
          FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('BL').asString +
          ''') AND ' + ' (DATAE >= #' + formatDateTime('dd/mm/yyyy',
          datafinal - 6) + '# ) AND ' + ' (DATAE <= #' +
          formatDateTime('dd/mm/yyyy', datafinal + 12) + '# ) ';
          FrmNovoFiltroTrab.AdoProduto.filtered := true;
          while not FrmNovoFiltroTrab.AdoProduto.eof do
          begin
          FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL')
          .asFloat := FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName
          ('QUANT_REAL').asFloat +
          FrmNovoFiltroTrab.AdoProduto.fieldbyName('NQUANT').asFloat;
          FrmNovoFiltroTrab.AdoProduto.next;
          end;

          end;

          areas := 0;
          Dmadofinan.AtualQuery('AREAS');
          Dmadofinan.QrAreas.Filter := 'QUA = ''' +
          FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('BL')
          .asString + '''';
          Dmadofinan.QrAreas.filtered := true;
          if Dmadofinan.QrAreas.RecordCount > 0 then
          begin
          with Dmadofinan.QrAreas do
          begin
          areas := ((fieldbyName('HA').asFloat * 10000) +
          (fieldbyName('AIR').asFloat * 100) + fieldbyName('CENT')
          .asFloat) / 10000;
          end;
          end;
          Dmadofinan.QrAreas.filtered := false;
          if copy(FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('UNID')
          .asString, 1, 3) = 'TAR' then
          FrmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL').asFloat
          := round(areas * 2.33);
        }
      end;
      if horas_efetiva <> 0 then
        frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('PRODUTIV').asFloat :=
          ptRound(frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('QUANT_REAL')
          .asFloat / (horas_efetiva / 8), 2);
    end;

    tequipe := '';
    if ListaEquipe.Count > 0 then
    begin

      for i := 0 to ListaEquipe.Count - 1 do
      begin
        tequipe := tequipe + ListaEquipe[i];
        if i <> ListaEquipe.Count - 1 then
          tequipe := tequipe + '/';
      end;
      if length(tequipe) > 28 then
        tequipe := copy(tequipe, 1, 26) + '...';
      frmNovoFiltroTrab.adoSomaAtividade.fieldbyName('OUTROS').asString :=
        '[' + '+' + inttostr(ListaEquipe.Count) + ']  ' + tequipe;

    end;
    frmNovoFiltroTrab.adoSomaAtividade.POst;
    adosoma.next;
  end;

  frmNovoFiltroTrab.adoSomaAtividade.Sort := 'NUM_MOD,CODSER';
  frmNovoFiltroTrab.adoAtividade.filtered := false;
  with frmNovoFiltroTrab.oAtividade do
  begin
    campo := Otable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ModeloDescGetText;
      // ModeloCodGetText_Produtividade;
    end;
    campo := Otable.FindField('CODSER');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ServicoDescGetText;
      // ServicoCodGetText_Produtividade;
    end;
  end;

  frmNovoFiltroTrab.oAtividade.Otable := frmNovoFiltroTrab.adoSomaAtividade;
  frmNovoFiltroTrab.dsAtividade.DataSet := frmNovoFiltroTrab.oAtividade.Otable;
  frmNovoFiltroTrab.oAtividade.DBGrid := DBGProdutividade;
  frmNovoFiltroTrab.oAtividade.DBGrid.DataSource :=
    frmNovoFiltroTrab.dsAtividade;
  DBGProdutividade.DataSource := frmNovoFiltroTrab.dsAtividade;
  frmNovoFiltroTrab.oAtividade.ConfigureDBGrid;
  // FrmNovoFiltroTrab.oTrabTarefa.ConfigureDBGrid;
  with DBGProdutividade do
  begin
    Left := ((DBGProdutividade.parent.width - width) div 2) - 1;
  end;
  DBGProdutividade.Visible := true;
  // inherited;

  adosoma.Destroy;
  oLinq := TLinq.Create;
  adosoma := TAdoDataSet.Create(self);
  oLinq.Condicao := 'QUANT_REAL > 0';
  oLinq.Destino := adosoma;
  oLinq.origem := frmNovoFiltroTrab.adoSomaAtividade;
  oLinq.Agregados.Add('SUM(TOT_DIAS_EFETIVA)');
  // oLinq.Agregados.Add('SUM(HORAS_EXTRA)');
  // oLinq.Agregados.Add('SUM(HORAS_EFETIVA)');
  oLinq.Agregados.Add('SUM(QUANT_REAL)');
  oLinq.CamposGroup.Add('NUM_MOD');
  oLinq.CamposGroup.Add('UNID');
  oLinq.CamposGroup.Add('CODSER');
  oLinq.Groupby();

  frmNovoFiltroTrab.adoresumoprodutividade.Recordset := nil;

  frmNovoFiltroTrab.adoresumoprodutividade.CreateDataSet;
  //
  adosoma.First;
  while not adosoma.eof do
  begin
    frmNovoFiltroTrab.adoresumoprodutividade.Insert;
    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('NUM_MOD').asString :=
      adosoma.fieldbyName('NUM_MOD').asString;
    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('CODSER').asString :=
      adosoma.fieldbyName('CODSER').asString;
    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('UNID').asString :=
      adosoma.fieldbyName('UNID').asString;

    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('QUANT_REAL').asFloat
      := adosoma.fieldbyName('QUANT_REAL').asFloat;
    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('TOT_DIAS_EFETIVA')
      .asFloat := adosoma.fieldbyName('TOT_DIAS_EFETIVA').asFloat;
    frmNovoFiltroTrab.adoresumoprodutividade.fieldbyName('PRODUTIV').asFloat :=
      ptRound(adosoma.fieldbyName('QUANT_REAL').asFloat /
      adosoma.fieldbyName('TOT_DIAS_EFETIVA').asFloat, 2);

    frmNovoFiltroTrab.adoresumoprodutividade.POst;
    adosoma.next;
  end;
  frmNovoFiltroTrab.adoresumoprodutividade.Sort := 'NUM_MOD,CODSER';
  frmNovoFiltroTrab.adoresumoprodutividade.First;

  with frmNovoFiltroTrab.oResumo do
  begin
    campo := Otable.FindField('NUM_MOD');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ModeloDescGetText;
      // ModeloCodGetText_Produtividade;
    end;
    campo := Otable.FindField('CODSER');
    if campo <> nil then
    begin
      campo.OnGetText := TGetSet.ServicoDescGetText;
      // ServicoCodGetText_Produtividade;
    end;
  end;

  frmNovoFiltroTrab.oResumo.Otable := frmNovoFiltroTrab.adoresumoprodutividade;
  frmNovoFiltroTrab.dsResumo.DataSet := frmNovoFiltroTrab.oResumo.Otable;
  frmNovoFiltroTrab.oResumo.DBGrid := DBGResumo;
  frmNovoFiltroTrab.oResumo.DBGrid.DataSource := frmNovoFiltroTrab.dsResumo;
  DBGResumo.DataSource := frmNovoFiltroTrab.dsResumo;
  frmNovoFiltroTrab.oResumo.ConfigureDBGrid;
  // FrmNovoFiltroTrab.oTrabTarefa.ConfigureDBGrid;
  with DBGResumo do
  begin
    Left := ((DBGResumo.parent.width - width) div 2) - 1;
  end;
  DBGResumo.Visible := true;

  Screen.Cursor := velhocursor;

end;

procedure TFrmNovoTrab_ponto.pgGeralChange(Sender: TObject);
begin
  inherited;
  if frmNovoFiltroTrab.UsaThread then
  begin
    if (Sender as TPageControl).TabIndex = 3 then
    begin
      if frmNovoFiltroTrab.Mudou then
      begin
        sbProdutividade.Click;
        frmNovoFiltroTrab.Mudou := false;
      end;
    end;
  end;

end;

procedure TFrmNovoTrab_ponto.pgGeralEnter(Sender: TObject);
begin
  if frmNovoFiltroTrab.oTRabCad.Otable.RecordCount = 0 then
    SelectNext(Sender as TwinCOntrol, false, true);
  SelectNext(Sender as TwinCOntrol, true, true);

end;

procedure TFrmNovoTrab_ponto.DBcbModeloChange(Sender: TObject);
begin
  DBCbServicos.Items.Clear;
  DBCbServicos.Text := '';
  DBCbServicos.ItemIndex := -1;
end;

procedure TFrmNovoTrab_ponto.DBCbModeloEnter(Sender: TObject);

begin
  with Sender as TDBComboBox do
  begin
    if (trim(Field.asString) = '') then
    begin
      Text := '';
      ItemIndex := -1;
    end;
  end;
end;

procedure TFrmNovoTrab_ponto.DBCbServicosEnter(Sender: TObject);
var
  objguarde: TObjDoc;

begin

  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if DBCBModelo.Field = nil then
    exit;
  if (trim(DBCBModelo.Field.asString) = '') then
    exit;

  with Sender as TDBComboBox do
  begin
    with Dmadofinan.QrServicoModelo do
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
        objguarde.tnum := fieldbyName('NUM').asString;
        objguarde.tDoc := fieldbyName('CodServ').asString;
        Items.AddObject(fieldbyName('CodServ').asString + ' ' +
          fieldbyName('DescServ').asString, objguarde);
        next;
      end;
    end;

  end;

end;

procedure TFrmNovoTrab_ponto.DBCBSetoresChange(Sender: TObject);
begin
  DBCBGlebas.Clear;
  DBCBGlebas.Text := '';
  DBCBQuadras.Items.Clear;
  DBCBQuadras.Text := '';
end;

procedure TFrmNovoTrab_ponto.DBCBGlebasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) then
    begin
      if (trim(Field.asString) = '') then
      begin
        Text := '';
        ItemIndex := -1;
      end;
      exit;
    end;
  end;
  PreenchaServer_CbCentro(TCustomComboBox(Sender), '');
end;

procedure TFrmNovoTrab_ponto.DBCBGlebasChange(Sender: TObject);
begin
  DBCBQuadras.Items.Clear;
  DBCBQuadras.Text := '';

end;

procedure TFrmNovoTrab_ponto.DBCBQuadrasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebas, copy(DBCBGlebas.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc);
end;

function TFrmNovoTrab_ponto.Verifique_Cod(dbCombo: TCustomComboBox;
  ttext: string): Integer;
var
  i: Integer;
begin
  result := -1;
  for i := 0 to dbCombo.Items.Count - 1 do
    if (dbCombo.Items.Objects[i] <> nil) and
      (TObjDoc(dbCombo.Items.Objects[i]).tDoc = ttext) then
    begin
      result := i;
      dbCombo.ItemIndex := i;
      break;
    end;

end;

procedure TFrmNovoTrab_ponto.tblServicoCodSerSetText(Sender: TField;
  const Text: String);
begin
  if DBCbServicos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbServicos.Items.Objects[DBCbServicos.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmNovoTrab_ponto.tblModeloCodSetText(Sender: TField;
  const Text: String);
begin
  if DBCBModelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBModelo.Items.Objects[DBCBModelo.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

// noturno
procedure TFrmNovoTrab_ponto.DBcbModeloNChange(Sender: TObject);
begin
  DBCBServicosN.Items.Clear;
  DBCBServicosN.Text := '';
  DBCBServicosN.ItemIndex := -1;
end;

procedure TFrmNovoTrab_ponto.DBCbModeloNEnter(Sender: TObject);

begin
  with Sender as TDBComboBox do
  begin
    if (trim(Field.asString) = '') then
    begin
      Text := '';
      ItemIndex := -1;
    end;
  end;
end;

procedure TFrmNovoTrab_ponto.DBCbServicosNEnter(Sender: TObject);
var
  objguarde: TObjDoc;

begin

  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if DBCBModeloN.Field = nil then
    exit;
  if (trim(DBCBModeloN.Field.asString) = '') then
    exit;

  with Sender as TDBComboBox do
  begin
    with Dmadofinan.QrServicoModelo do
    begin
      Dmadofinan.QrServicoModelo.filtered := false;
      First;
      while not eof do
      begin
        if (fieldbyName('NUM').asString <> DBCBModeloN.Field.asString) then
        begin
          next;
          continue;
        end;
        objguarde := TObjDoc.Create;
        objguarde.tnum := fieldbyName('NUM').asString;
        objguarde.tDoc := fieldbyName('CodServ').asString;
        Items.AddObject(fieldbyName('CodServ').asString + ' ' +
          fieldbyName('DescServ').asString, objguarde);
        next;
      end;
    end;
  end;

end;

procedure TFrmNovoTrab_ponto.DBCBSetoresNChange(Sender: TObject);
begin
  DBCBGlebasN.Clear;
  DBCBGlebasN.Text := '';
  DBCBQuadrasN.Items.Clear;
  DBCBQuadrasN.Text := '';
end;

procedure TFrmNovoTrab_ponto.DBGDiaristasAnteriorDrawColumnCell(Sender: TObject;
  const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
var
  cores: array [1 .. 4] of TColor;
  indice: Integer;
begin
  // (Sender as TDBGrid).Canvas.
  if UpperCase(Column.Field.Name) = 'DATA' then
  begin
    cores[1] := clWebSnow; // clWhite;
    cores[2] := clWebFloralWhite; // clCream;
    cores[3] := clWebLavenderBlush; // clSkyBlue;
    cores[4] := clMenu;

    indice := trunc((frmNovoFiltroTrab.dtData1.Date - (Sender as TDBGrid)
      .DataSource.DataSet.fieldbyName('DATA').asdatetime) / 7);

    with (Sender as TDBGrid).Canvas do
    begin
      if (indice > 0) and (indice < 5) then

      begin
        Font.Color := clBlack;
        Brush.Color := cores[indice];
        // clAqua; // clBlue;//HighLightText;

        (Sender as TDBGrid).DefaultDrawColumnCell(Rect, DataCol, Column, State);
      end

    end;
  end;
  inherited;

end;

procedure TFrmNovoTrab_ponto.DBCBGlebasNEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
  begin
    if (Items.Count > 0) then
    begin
      if (trim(Field.asString) = '') then
      begin
        Text := '';
        ItemIndex := -1;
      end;
      exit;
    end;
  end;
  PreenchaServer_CbCentro(TCustomComboBox(Sender), '');
end;

procedure TFrmNovoTrab_ponto.DBCBGlebasNChange(Sender: TObject);
begin
  DBCBQuadrasN.Items.Clear;
  DBCBQuadrasN.Text := '';

end;

procedure TFrmNovoTrab_ponto.DBCBQuadrasNEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebasN, copy(DBCBGlebasN.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDoc(DBCBGlebasN.Items.Objects[DBCBGlebasN.ItemIndex]).tDoc);
end;

procedure TFrmNovoTrab_ponto.tblServicoCodSerNSetText(Sender: TField;
  const Text: String);
begin
  if DBCBServicosN.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBServicosN.Items.Objects
      [DBCBServicosN.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmNovoTrab_ponto.tblModeloCodNSetText(Sender: TField;
  const Text: String);
begin
  if DBCBModeloN.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBModeloN.Items.Objects[DBCBModeloN.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;
// fim noturno

procedure TFrmNovoTrab_ponto.DBcbModelo2Change(Sender: TObject);
begin
  DBCBServicos2.Items.Clear;
  DBCBServicos2.Text := '';
  DBCBServicos2.ItemIndex := -1;
end;

procedure TFrmNovoTrab_ponto.DBCbServicos2Enter(Sender: TObject);
var
  objguarde: TObjDoc;
  // oListaReg: TRegAssoc;
begin

  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if DBCBModelo2.Field = nil then
    exit;
  if (DBCBModelo2.Field.asString = '') then
    exit;

  with Sender as TDBComboBox do
  begin
    { with QrServico do
      begin
      Active := false;
      ParambyName('PNum').AsString := dbcbModelo2.Field.asString;
      Active := true;
      First;
      while not eof do
      begin
      objGuarde := TObjDoc.Create;
      objGuarde.tdoc := fieldbyName('CodServ').asString;
      Items.AddObject(fieldbyName('CodServ').asString + ' '+fieldbyName('DescServ').asString,objGuarde);
      next;
      end;
      Active := false;
      end; }
    with Dmadofinan.QrServicoModelo do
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
        objguarde.tnum := fieldbyName('NUM').asString;
        objguarde.tDoc := fieldbyName('CodServ').asString;
        Items.AddObject(fieldbyName('DescServ').asString, objguarde);
        next;
      end;
    end;
  end;

end;


// Comeca a 2. bateria de combos

procedure TFrmNovoTrab_ponto.DBCBGLebas2Change(Sender: TObject);
begin
  DBCBQuadras2.Items.Clear;
  DBCBQuadras2.Text := '';
end;

procedure TFrmNovoTrab_ponto.DBCBQuadras2Enter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebas2, copy(DBCBGlebas2.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDoc(DBCBGlebas2.Items.Objects[DBCBGlebas2.ItemIndex]).tDoc);
end;

procedure TFrmNovoTrab_ponto.tblServicoCodSer2SetText(Sender: TField;
  const Text: String);
begin
  if DBCBServicos2.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBServicos2.Items.Objects
      [DBCBServicos2.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;
end;

procedure TFrmNovoTrab_ponto.tblModeloCod2SetText(Sender: TField;
  const Text: String);
begin
  if DBCBModelo2.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBModelo2.Items.Objects[DBCBModelo2.Items.IndexOf(Text)]).tDoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmNovoTrab_ponto.tblGlebaSetText(Sender: TField;
  const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNovoTrab_ponto.tblQuadraSetText(Sender: TField;
  const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmNovoTrab_ponto.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCBModelo.Text = '') then
      exit;
    if DBCBModelo.Items.IndexOf(DBCBModelo.Text) = -1 then

      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCbServicos.Text = '') then
      exit;
    if DBCbServicos.Items.IndexOf(DBCbServicos.Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;
end;
// noturno

procedure TFrmNovoTrab_ponto.Valide_ModeloN(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCBModeloN.Text = '') then
      exit;
    if DBCBModeloN.Items.IndexOf(DBCBModeloN.Text) = -1 then

      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide_ServicoN(Sender: TField);
begin
  with Sender as TField do
  begin
    if (Text = '') and (DBCBServicosN.Text = '') then
      exit;
    if DBCBServicosN.Items.IndexOf(DBCBServicosN.Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide_GlebaN(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebasN.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBGlebasN.Items.Objects[DBCBGlebasN.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBGlebasN), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide_QuadraN(Sender: TField);
begin
  with Sender as TField do
  begin
    if trim(Text) = '' then
      exit;
    if (DBCBQuadrasN.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBQuadrasN.Items.Objects[DBCBQuadrasN.ItemIndex]).tDoc)
    then
      exit;

    if Verifique_Cod(TCustomComboBox(DBCBQuadrasN), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

{ procedure TFrmTrab.Valide_Setor(Sender: TField);
  begin
  with sender as TField do
  begin
  if text = '' then exit;
  if (dbcbSetores.ItemIndex <> -1) and
  (text = TObjDoc(dbcbSetores.Items.Objects[dbcbSetores.ItemIndex]).tdoc) then
  exit;
  if Verifique_Cod(TCustomComboBox(dbcbSetores),text) = - 1 then
  raise ERangeError.CreateFmt('Setor Invalido',[]);
  end;
  end; }

procedure TFrmNovoTrab_ponto.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebas.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tDoc) then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBGlebas), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide_Quadra(Sender: TField);
begin
  with Sender as TField do
  begin
    if trim(Text) = '' then
      exit;
    if (DBCBQuadras.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBQuadras.Items.Objects[DBCBQuadras.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBQuadras), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide2_Modelo(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if DBCBModelo2.Items.IndexOf(Text) = -1 then
      raise ERangeError.CreateFmt('Modelo Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide2_Servico(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if DBCBServicos2.Items.IndexOf(Text) = -1 then
      raise ERangeError.CreateFmt('Servico Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide2_Gleba(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBGlebas2.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBGlebas2.Items.Objects[DBCBGlebas2.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBGlebas2), Text) = -1 then
      raise ERangeError.CreateFmt('Centro Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.Valide2_Quadra(Sender: TField);
begin
  with Sender as TField do
  begin
    if Text = '' then
      exit;
    if (DBCBQuadras2.ItemIndex <> -1) and
      (Text = TObjDoc(DBCBQuadras2.Items.Objects[DBCBQuadras2.ItemIndex]).tDoc)
    then
      exit;
    if Verifique_Cod(TCustomComboBox(DBCBQuadras2), Text) = -1 then
      raise ERangeError.CreateFmt('Quadra Invalido', []);
  end;
end;

procedure TFrmNovoTrab_ponto.GbMestreEnter(Sender: TObject);
begin
  inherited;
  EditeDados := EditeMestre;
  dsDados := frmNovoFiltroTrab.dsTrabCad;
  DBGMestre.setFocus;
end;

procedure TFrmNovoTrab_ponto.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: Integer;
  bMark: TBytes;
  tultatual: TDateTime;
  ocadpesq: TAdoDataSet;
begin
  if (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = UpperCase('TABTRABCAD'))
  then
  begin
    with frmNovoFiltroTrab do
    begin
      bMark := nil;
      if ((oTRabCad.Otable.RecordCount > 0) and (oTRabCad.Otable.active)) then
        bMark := oTRabCad.Otable.GetBookmark;

      ocadpesq := frmNovoFiltroTrab.InclusaonoBrowse(dsDados.DataSet);
      if (ocadpesq = nil) then
      begin

        oTRabCad.Otable.GotoBookMark(bMark);

        exit;

      end;
      if (ocadpesq.RecordCount > 0) then
      begin
        ocadpesq.First;
        while not ocadpesq.eof do
        begin
          with oTRabCad.Otable do
          begin

            Insert;
            for i := 0 to ocadpesq.FieldCount - 1 do
            begin
              if (FieldDefs.IndexOf(ocadpesq.Fields[i].DisplayName) > -1) then
              begin
                if (ocadpesq.Fields[i].FieldKind = fkdata) then
                  fieldbyName(ocadpesq.Fields[i].DisplayName).value :=
                    ocadpesq.Fields[i].value;
              end;
            end;
            POst;
          end;
          ocadpesq.next;
        end;

        with oTRabCad.Otable do
        begin
          disableControls;
          First;
          while not eof do
          begin
            frmNovoFiltroTrab.AdoLista.Filter := 'CODCAD = ''' +
              fieldbyName('CODCAD').asString + '''';
            frmNovoFiltroTrab.AdoLista.filtered := true;
            if frmNovoFiltroTrab.AdoLista.RecordCount = 0 then
            begin
              frmNovoFiltroTrab.AdoPegAssociadoNovo(fieldbyName('CODCAD')
                .asString, fieldbyName('ADMI').asdatetime);
              frmNovoFiltroTrab.AdoLista.Filter := 'CODCAD = ''' +
                fieldbyName('CODCAD').asString + '''';
              frmNovoFiltroTrab.AdoLista.filtered := true;
            end;

            next;
          end;

        end;
        with oTRabCad.Otable do
        begin
          { if bMark <> nil then
            begin
            GotoBookMark(bMark);
            FreeBookMark(bMark);
            end
            else }
          Last;
        end;
      end;
      // Delphi 10.4: religar o dsTrabCad ao mesmo dataset ainda com os controles
      // desligados (disableControls acima) dava "Grid index out of range" no
      // DBGMestre quando a inclusao passava das linhas visiveis do grid.
      oTRabCad.Otable.enableControls;
      if frmNovoFiltroTrab.dsTrabCad.DataSet <> oTRabCad.Otable then
        frmNovoFiltroTrab.dsTrabCad.DataSet := oTRabCad.Otable;
      frmNovoFiltroTrab.dsTrabCad.DataSet.enableControls;

    end
  end
  else
  begin

    if (not Assigned(DBCBModelo.Field.onValidate)) or
      (not Assigned(DBCBQuadras.Field.onValidate)) then
    begin // martelada....
      DBCBModelo.Field.onValidate := Valide_Modelo;
      DBCbServicos.Field.onValidate := Valide_Servico;
      DBCBGlebas.Field.onValidate := Valide_Gleba;
      DBCBQuadras.Field.onValidate := Valide_Quadra;

      DBCBModeloN.Field.onValidate := Valide_ModeloN;
      DBCBServicosN.Field.onValidate := Valide_ServicoN;
      DBCBGlebasN.Field.onValidate := Valide_GlebaN;
      DBCBQuadrasN.Field.onValidate := Valide_QuadraN;
    end;
    inherited;
  end;

end;

procedure TFrmNovoTrab_ponto.DataSetInsert1Update(Sender: TObject);
begin
  if (dsDados <> nil) and
    ((UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABMOVANTERIOR')
    or (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNOANTERIOR')) then
  begin
    (Sender as TAction).enabled := false;
  end
  else
    inherited;

end;

procedure TFrmNovoTrab_ponto.tsMestreAnteriorEnter(Sender: TObject);
begin
  inherited;
  DBGDiaristasAnterior.setFocus;
  // EditeDados := EditeTrabNoturno;
  dsDados := frmNovoFiltroTrab.dsDiaristasAnterior;

end;

procedure TFrmNovoTrab_ponto.PgSemanaAnteriorEnter(Sender: TObject);
begin
  inherited;
  if dbgNoturnoAnterior.Visible then
    dbgNoturnoAnterior.setFocus;
  // EditeDados := EditeTrabNoturno;
  dsDados := frmNovoFiltroTrab.dsNoturnoAnterior;

end;

procedure TFrmNovoTrab_ponto.tsMestreEnter(Sender: TObject);
begin
  inherited;
  DBGTrabMov.setFocus;
  EditeDados := EditeTrabMov;
  dsDados := frmNovoFiltroTrab.dsTRabMov;

end;

procedure TFrmNovoTrab_ponto.tsMestreNoturnoEnter(Sender: TObject);
begin
  inherited;
  DBGTrabNoturno.setFocus;
  EditeDados := EditeTrabNoturno;
  dsDados := frmNovoFiltroTrab.dsTRabNoturno;

  //
end;

procedure TFrmNovoTrab_ponto.tsNoturnoAnteriorEnter(Sender: TObject);
begin
  inherited;
  dbgNoturnoAnterior.setFocus;
  // EditeDados := EditeTrabNoturno;
  dsDados := frmNovoFiltroTrab.dsNoturnoAnterior;

end;

procedure TFrmNovoTrab_ponto.tsTarefaEnter(Sender: TObject);
begin
  inherited;
  // DBGTrabTarefa.setFocus;
  // EditeDados := EditeTrabTarefa;
  // dsDados := FrmNovoFiltroTrab.dsTRabTarefa;

end;

procedure TFrmNovoTrab_ponto.ConsultaServExecute(Sender: TObject);
begin
  _OpenWindow(TFrmServ, FrmServ);
  if (dsDados.DataSet <> nil) and (dsDados.DataSet.FindField('NUM_MOD') <> nil)
  then
  begin
    FrmServ.FormPadrao := self;
    FrmServ.NumModelo := dsDados.DataSet.fieldbyName('NUM_MOD').asString;
    FrmServ.AdicioneAoModelo := true;

  end;

end;

procedure TFrmNovoTrab_ponto.EditCopy1Update(Sender: TObject);
begin
  if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABCAD') then
  begin
    (Sender as TAction).enabled := false;
  end
  else
  begin
    if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
      = 'TABTRABMOV') and (DBGTrabMov.SelectedRows.Count > 0) then
      (Sender as TAction).enabled := true
    else if (dsDados <> nil) and
      (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABNOTURNO') and
      (DBGTrabNoturno.SelectedRows.Count > 0) then
      (Sender as TAction).enabled := true
    else if (dsDados <> nil) and
      (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
      = 'TABTRABNOTURNOANTERIOR') and (dbgNoturnoAnterior.SelectedRows.Count > 0)
    then
      (Sender as TAction).enabled := true
    else if (dsDados <> nil) and
      (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABMOVANTERIOR')
      and (DBGDiaristasAnterior.SelectedRows.Count > 0) then
      (Sender as TAction).enabled := true
    else
      (Sender as TAction).enabled := false;
  end;

end;

procedure TFrmNovoTrab_ponto.EditCopy1Execute(Sender: TObject);
var
  MeuClip: TClipBoard;
  i, j: Integer;
  linha, coluna: Integer;

begin
  MeuClip := ClipBoard;

  MeuClip.Open;
  MeuClip.Clear;
  Memo1.Clear;
  if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABMOV') then
  Begin
    with (DBGTrabMov.DataSource.DataSet as TAdoDataSet) do
      for i := 0 to DBGTrabMov.SelectedRows.Count - 1 do
      begin
        try
          GotoBookMark(DBGTrabMov.SelectedRows.Items[i]);
        except
          continue;
        end;
        Memo1.Lines.Add('');
        for j := 0 to DBGTrabMov.Columns.Count - 1 do
        begin
          Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i] + DBGTrabMov.Columns
            [j].Field.asString + '|';
        end;
      end;
  end
  else if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNO') then
  Begin
    with (DBGTrabNoturno.DataSource.DataSet as TAdoDataSet) do
      for i := 0 to DBGTrabNoturno.SelectedRows.Count - 1 do
      begin
        GotoBookMark(DBGTrabNoturno.SelectedRows.Items[i]);
        Memo1.Lines.Add('');
        for j := 0 to DBGTrabNoturno.Columns.Count - 1 do
        begin
          Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i] +
            DBGTrabNoturno.Columns[j].Field.asString + '|';
        end;
      end;
  end
  else if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABMOVANTERIOR') then
  Begin
    with (DBGDiaristasAnterior.DataSource.DataSet as TAdoDataSet) do
      for i := 0 to DBGDiaristasAnterior.SelectedRows.Count - 1 do
      begin
        GotoBookMark(DBGDiaristasAnterior.SelectedRows.Items[i]);
        Memo1.Lines.Add('');
        // deixe a data fora da copia... começando do 2 campo..
        for j := 1 to DBGDiaristasAnterior.Columns.Count - 1 do
        begin
          Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i] +
            DBGDiaristasAnterior.Columns[j].Field.asString + '|';
        end;
      end;
  end
  else if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNOANTERIOR') then
  Begin
    with (dbgNoturnoAnterior.DataSource.DataSet as TAdoDataSet) do
      for i := 0 to dbgNoturnoAnterior.SelectedRows.Count - 1 do
      begin
        GotoBookMark(dbgNoturnoAnterior.SelectedRows.Items[i]);
        Memo1.Lines.Add('');
        // deixe a data fora da copia... começando do 2 campo..
        for j := 1 to dbgNoturnoAnterior.Columns.Count - 1 do
        begin
          Memo1.Lines.Strings[i] := Memo1.Lines.Strings[i] +
            dbgNoturnoAnterior.Columns[j].Field.asString + '|';
        end;
      end;
  end;

  MeuClip.SetComponent(Memo1);

  MeuClip.Close;

end;

procedure TFrmNovoTrab_ponto.EditPaste1Update(Sender: TObject);
var
  MeuClip: TClipBoard;
  i: Integer;
  objTrab: TRecTrab;

begin
  if (dsDados <> nil) and
    ((UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABCAD') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABMOVANTERIOR') or
    (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
    = 'TABTRABNOTURNOANTERIOR')) then
  begin
    (Sender as TAction).enabled := false;
  end
  else

  begin
    if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
      = 'TABTRABMOV') then
    begin
      MeuClip := ClipBoard;
      if MeuClip.HasFormat(CF_COMPONENT) then
        (Sender as TAction).enabled := true;

    end
    else if (dsDados <> nil) and
      (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABNOTURNO') then
    begin
      MeuClip := ClipBoard;
      if MeuClip.HasFormat(CF_COMPONENT) then
        (Sender as TAction).enabled := true;

    end
    else
      (Sender as TAction).enabled := false;
  end;

end;

procedure TFrmNovoTrab_ponto.EditPaste1Execute(Sender: TObject);

  function RetireString(campo: string): TStringList;
  var
    ind, i: Integer;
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
  i: Integer;
  objTrab: TRecTrab;
  oMemo: TMemo;
  ocampos: TStringList;
  curcontrol: TwinCOntrol;
begin
  try
    curcontrol := self.ActiveControl;
    MeuClip := ClipBoard;
    MeuClip.Open;
    memo1.Width := 250; // atenção o tamanho condiciona as pegadas
    oMemo := MeuClip.GetComponent(self, Memo1.parent) as TMemo;
    for i := 0 to oMemo.Lines.Count - 1 do
    begin
      ocampos := RetireString(oMemo.Lines.Strings[i]);
      if (dsDados <> nil) and (UpperCase((dsDados.DataSet as TAdoDataSet).Name)
        = 'TABTRABMOV') then
      begin

        frmNovoFiltroTrab.oTrabMov.Otable.Append;
        with frmNovoFiltroTrab.oTrabMov.Otable do
        begin
          try
            fieldbyName('FAZMOV').onValidate := nil;
            fieldbyName('BL').onValidate := nil;
            fieldbyName('NUM_MOD').onValidate := nil;
            fieldbyName('CODSER').onValidate := nil;

            fieldbyName('FAZMOV').asString := ocampos.Strings[0];
            fieldbyName('BL').asString := ocampos.Strings[1];
            fieldbyName('NUM_MOD').asString := ocampos.Strings[2];
            fieldbyName('CODSER').asString := ocampos.Strings[3];
            fieldbyName('DIA1').asString := ocampos.Strings[4];
            fieldbyName('DIA2').asString := ocampos.Strings[5];
            fieldbyName('DIA3').asString := ocampos.Strings[6];
            fieldbyName('DIA4').asString := ocampos.Strings[7];
            fieldbyName('DIA5').asString := ocampos.Strings[8];
            fieldbyName('DIA6').asString := ocampos.Strings[9];
            fieldbyName('DIA7').asString := ocampos.Strings[10];
            fieldbyName('OK').asString := ocampos.Strings[11];
            if ocampos.Count > 12 then
               fieldbyName('QUANT').asString := ocampos.Strings[12]
            else
                fieldbyName('QUANT').asString := '0';
            if ocampos.Count > 13 then
               fieldbyName('DIARIA').asString := ocampos.Strings[13]
            else
               fieldbyName('DIARIA').asString := '0';
            fieldbyName('NOTURNO').asString := '';
            POst;
          finally
            fieldbyName('FAZMOV').onValidate := Valide_Gleba;
            fieldbyName('BL').onValidate := Valide_Quadra;
            fieldbyName('NUM_MOD').onValidate := Valide_Modelo;
            fieldbyName('CODSER').onValidate := Valide_Servico;
          end;

        end;
      end
      else if (dsDados <> nil) and
        (UpperCase((dsDados.DataSet as TAdoDataSet).Name) = 'TABTRABNOTURNO')
      then
      begin

        frmNovoFiltroTrab.oTrabNoturno.Otable.Append;
        with frmNovoFiltroTrab.oTrabNoturno.Otable do
        begin
          try
            fieldbyName('FAZMOV').onValidate := nil;
            fieldbyName('BL').onValidate := nil;
            fieldbyName('NUM_MOD').onValidate := nil;
            fieldbyName('CODSER').onValidate := nil;

            fieldbyName('FAZMOV').asString := ocampos.Strings[0];
            fieldbyName('BL').asString := ocampos.Strings[1];
            fieldbyName('NUM_MOD').asString := ocampos.Strings[2];
            fieldbyName('CODSER').asString := ocampos.Strings[3];
            fieldbyName('DIA1').asString := ocampos.Strings[4];
            fieldbyName('DIA2').asString := ocampos.Strings[5];
            fieldbyName('DIA3').asString := ocampos.Strings[6];
            fieldbyName('DIA4').asString := ocampos.Strings[7];
            fieldbyName('DIA5').asString := ocampos.Strings[8];
            fieldbyName('DIA6').asString := ocampos.Strings[9];
            fieldbyName('DIA7').asString := ocampos.Strings[10];
            fieldbyName('OK').asString := ocampos.Strings[11];
            if ocampos.Count > 12 then
               fieldbyName('QUANT').asString := ocampos.Strings[12]
            else
                fieldbyName('QUANT').asString := '0';
            if ocampos.Count > 13 then
               fieldbyName('DIARIA').asString := ocampos.Strings[13]
            else
               fieldbyName('DIARIA').asString := '0';

            fieldbyName('NOTURNO').asString := 'X';
            POst;
          finally
            fieldbyName('FAZMOV').onValidate := Valide_GlebaN;
            fieldbyName('BL').onValidate := Valide_QuadraN;
            fieldbyName('NUM_MOD').onValidate := Valide_ModeloN;
            fieldbyName('CODSER').onValidate := Valide_ServicoN;
          end;

        end;
      end;
    end;
    MeuClip.Close;
    curcontrol.setFocus;
  except
    ShowMessage('Ocorreu um erro ao colar linhas');
  end;
end;

procedure TFrmNovoTrab_ponto.CodigosExecute(Sender: TObject);
var
  Form: TForm;
  ostringgrid: TStringGrid;
  i: Integer;
begin

  Form := TForm.Create(self);
  Form.Top := 300;
  Form.Left := 400;
  Form.Height := Form.Height + 60;
  ostringgrid := TStringGrid.Create(Form);
  ostringgrid.parent := Form;
  ostringgrid.Align := alclient;
  ostringgrid.RowCount := frmNovoFiltroTrab.oFolhaAtual.TABCODIGo.Count;
  ostringgrid.ColCount := 3;
  ostringgrid.DefaultColWidth := 12;
  ostringgrid.ColWidths[1] := 6 * 6;
  ostringgrid.ColWidths[2] := 6 * 30;
  ostringgrid.Cells[1, 0] := 'Codigo';
  ostringgrid.Cells[2, 0] := 'Descricao';
  for i := 0 to frmNovoFiltroTrab.oFolhaAtual.TABCODIGo.Count - 1 do
  begin
    ostringgrid.Cells[1, i + 1] := frmNovoFiltroTrab.oFolhaAtual.TABCODIGo.
      Strings[i];
    ostringgrid.Cells[2, i + 1] :=
      TCLTCodigo(frmNovoFiltroTrab.oFolhaAtual.TABCODIGo.Objects[i]).DESCCod;
  end;
  Form.ShowModal;
  {
    oCodigo := TCLTCodigo.Create;
    oCodigo.DescCod := FieldByName('DESCCOD').asString;
    oCodigo.Diarias   := FieldByName('FATOR').asCurrency; // 3  horas normais
    oCodigo.Horas_Efetivas   := FieldByName('HORAS').asCurrency; // 4 horas efetivas
    oCodigo.Horas50   := FieldByName('X_HORAS').asCurrency; // 5 horas 50
    oCodigo.Horas100   := FieldByName('NOTURNO').asCurrency; // 6  horas 100
    oCodigo.Compati := FieldByName('COMPATI').asString;  // 7
    oCodigo.HorasFe   := FieldByName('H_NORMAL').asCurrency; // 8 horas Feriado

  }

  Form.Free;
end;

function TFrmNovoTrab_ponto.PegQuantidade(tquadra, tcodser, tnum: string;
  dtaponto, dtafim: TDate): double;
var
  tunid, tcult, tprod: string;
begin
  result := 0;
  if trim(tquadra) = '' then
    exit;
  if trim(tcodser) = '' then
    exit;
  tunid := ServicoUnid(tcodser);
  if trim(tnum) <> '' then
    tcult := ModeloCultura(tnum);
  if (copy(tunid, 1, 2) = 'PL') then
  begin
    if (trim(tcult) = '') then
      tcult := '  1'; // cacau
    Dmadofinan.AtualQuery('PLANTIO');
    Dmadofinan.QrPLantio.Filter := '(QUA = ''' + tquadra +
      ''') AND (CULTURA = ''' + tcult + ''')';
    Dmadofinan.QrPLantio.filtered := true;
    while not Dmadofinan.QrPLantio.eof do
    begin
      if Dmadofinan.QrPLantio.fieldbyName('TIPOMOV').asString = 'S' then
        result := result - Dmadofinan.QrPLantio.fieldbyName('QUANT').asFloat
      else
        result := result + Dmadofinan.QrPLantio.fieldbyName('QUANT').asFloat;
      Dmadofinan.QrPLantio.next;
    end;
    Dmadofinan.QrPLantio.filtered := false;
  end
  else if (copy(tunid, 1, 3) = 'TAR') or (copy(tunid, 1, 2) = 'HA') or
    (copy(tunid, 1, 2) = 'HE') then
  begin
    Dmadofinan.AtualQuery('AREAS');
    Dmadofinan.QrAreas.Filter := 'QUA = ''' + tquadra + '''';
    Dmadofinan.QrAreas.filtered := true;
    if Dmadofinan.QrAreas.RecordCount > 0 then
    begin
      with Dmadofinan.QrAreas do
      begin
        result := ((fieldbyName('HA').asFloat * 10000) +
          (fieldbyName('AIR').asFloat * 100) + fieldbyName('CENT')
          .asFloat) / 10000;
      end;
    end;
    Dmadofinan.QrAreas.filtered := false;
    if (copy(tunid, 1, 3) = 'TAR') then
      result := ptRound(result * 2.333, 4)
    else
      result := ptRound(result * 1, 4)
  end
  else if (copy(tunid, 1, 2) = 'CX') then
  begin
    // tprod := ModeloProduto(tnum);
    tprod := '  1';
    if frmNovoFiltroTrab.oThreadProduto <> nil then
      if Assigned(frmNovoFiltroTrab.oThreadProduto) then
      begin
        if not frmNovoFiltroTrab.oThreadProduto.Finished then
          frmNovoFiltroTrab.oThreadProduto.WaitFor;
        FreeandNil(frmNovoFiltroTrab.oThreadProduto);
      end;
    frmNovoFiltroTrab.AdoProduto.Filter := '(QUA = ''' + tquadra + ''') AND ' +
      ' (DATAE >= #' + FormatDateTime('dd/mm/yyyy', dtafim - 6) + '# ) AND ' +
      ' (DATAE <= #' + FormatDateTime('dd/mm/yyyy', dtafim + 12) +
      '# ) AND (PROD = ''' + tprod + ''')';
    frmNovoFiltroTrab.AdoProduto.filtered := true;
    while not frmNovoFiltroTrab.AdoProduto.eof do
    begin
      result := result + frmNovoFiltroTrab.AdoProduto.fieldbyName
        ('NQUANT').asFloat;
      frmNovoFiltroTrab.AdoProduto.next;
    end;

  end;

end;

initialization

RegisterClasses([TMemo]); { registers the TButton class }

end.
