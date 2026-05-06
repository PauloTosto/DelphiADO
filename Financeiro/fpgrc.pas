unit fpgrc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  uFormPad, stdctrls, ComCtrls, Grids, DBGrids, Db, Buttons, ExtCtrls,
  Funcoes_Edite,
  DBCtrls, ufuncoes, ActnList, DBActns, ImgList, dbedit1, Menus, ToolWin,
  funcoes_hist,System.JSON,
  Mask, NumEdit, funcoes_obj, funcoes_prev, funcoes_NovoSelecao, funcoes_uti,
  fPadraoOk, funcoes_imprime, fserv, AdoDB,  ntableado, DBXJSON, funcoes_conversao,
  System.Actions,eventos_finan,eventos_setGet_Text,funcoes_uti_API,
  System.ImageList;
// , funcoes, ntable1                       //funcoes,
// , DbTables

type
  TObjAprop = Class(TObject)
    desc2: string;
    Valor: double;
    Historico: string;
    data: TdateTime;
    VerifiqueNum: TStrings;
    Setor, num_mod, codser, centro: string;
    icodser: integer;
    numconta_ap: string;
    valor_ap: double;
    mov_id_ap: integer;
  end;

  TFrmpgrc = class(TFrmPadrao1)
    ToolBar1: TToolBar;
    ToolInserte: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton5: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton11: TToolButton;
    ToolButton13: TToolButton;
    Sair: TDataSetInsert;
    Consulta: TDataSetInsert;
    pgGeral: TPageControl;
    tsMestre: TTabSheet;
    tsCentros: TTabSheet;
    DBCBTipo: TDBComboBox;
    DBCBQuadras: TDBComboBox;
    sbCentroGeral: TStatusBar;
    sbCentros: TStatusBar;
    tsEstoque: TTabSheet;
    sbestGeral: TStatusBar;
    sbEst: TStatusBar;
    sbPagarGeral: TStatusBar;
    GbMestre: TGroupBox;
    DBGMestre: TDBGrid;
    sbMestre: TStatusBar;
    PnEditar: TPanel;
    DBCBCentroContab: TDBComboBox;
    DBCBDeposito: TDBComboBox;
    ImageList2: TImageList;
    DesfazLink: TDataSetInsert;
    DesfazLink1: TMenuItem;
    tscontab: TTabSheet;
    GroupBox3: TGroupBox;
    DBGAprop: TDBGrid;
    sbaprop: TStatusBar;
    sgApropGeral: TStatusBar;
    DBCbServicos: TDBComboBox;
    DBCBGlebas: TDBComboBox;
    DBCBServicos_Est: TDBComboBox;
    DBCBGlebas_est: TDBComboBox;
    tsVendas: TTabSheet;
    sbVendas: TStatusBar;
    RefazLink: TDataSetInsert;
    RefazLink1: TMenuItem;
    Imprime: TDataSetInsert;
    ToolButton14: TToolButton;
    gbTotais: TGroupBox;
    lbPagar: TLabel;
    lbAprop: TLabel;
    lbCentro: TLabel;
    lbEstoque: TLabel;
    ListaNum: TListBox;
    NovoApropria: TDataSetInsert;
    ptcbListaNum: TComboBox;
    ToolButton17: TToolButton;
    ToolButton18: TToolButton;
    ReaPropria: TDataSetInsert;
    tbReapropria: TToolButton;
    Pesquisa: TAction;
    GerencialContbil1: TMenuItem;
    ToolButton1: TToolButton;
    ToolButton15: TToolButton;
    ToolButton16: TToolButton;
    ToolButton19: TToolButton;
    Servico: TDataSetInsert;
    ToolButton23: TToolButton;
    ToolButton24: TToolButton;
    ToolButton2: TToolButton;
    DBCBBAncos: TDBComboBox;
    DBNavigator1: TDBNavigator;
    sbPagar: TStatusBar;
    adoLinkCon: TADODataSet;
    ScrollBox1: TScrollBox;
    DBGPAgar: TDBGrid;
    ScrollBox2: TScrollBox;
    DBGCentros: TDBGrid;
    ScrollBox3: TScrollBox;
    DBGEST: TDBGrid;
    ScrollBox4: TScrollBox;
    DBGVendas: TDBGrid;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);
    procedure DBGPAgarEnter(Sender: TObject);
    procedure DBGApropEnter(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure ConsultarExecute(Sender: TObject);
    procedure SairExecute(Sender: TObject);

    procedure SairUpdate(Sender: TObject);
    procedure ConsultarUpdate(Sender: TObject);

    procedure DBCbModeloEnter(Sender: TObject);
    procedure DBCbServicosEnter(Sender: TObject);
    procedure DBCBGlebasEnter(Sender: TObject);
    procedure DBCBGlebasChange(Sender: TObject);
    procedure DBCBQuadrasEnter(Sender: TObject);
    procedure DBCBSetoresChange(Sender: TObject);
    procedure DBcbModeloChange(Sender: TObject);
    procedure tsCentrosEnter(Sender: TObject);
    procedure tsEstoqueEnter(Sender: TObject);
    procedure tsCentrosExit(Sender: TObject);
    procedure tsEstoqueExit(Sender: TObject);
    procedure DBGMestreKeyPress(Sender: TObject; var Key: Char);
    procedure tsMestreEnter(Sender: TObject);
    procedure tsMestreExit(Sender: TObject);
    procedure ActApropExecute(Sender: TObject);
    procedure ActApropUpdate(Sender: TObject);
    procedure ActEstoqueExecute(Sender: TObject);
    procedure DesfazLinkUpdate(Sender: TObject);
    procedure DesfazLinkExecute(Sender: TObject);
    procedure tscontabEnter(Sender: TObject);
    procedure tscontabExit(Sender: TObject);
    procedure tsVendasEnter(Sender: TObject);
    procedure tsVendasExit(Sender: TObject);
    procedure RefazLinkUpdate(Sender: TObject);
    procedure RefazLinkExecute(Sender: TObject);
    procedure ImprimeExecute(Sender: TObject);
    procedure ImprimeUpdate(Sender: TObject);
    // procedure vAutoApropUpdate(Sender: TObject);
    // procedure vAutoApropExecute(Sender: TObject);
    procedure NovoApropriaUpdate(Sender: TObject);
    procedure NovoApropriaExecute(Sender: TObject);
    procedure ReaPropriaUpdate(Sender: TObject);
    procedure ReaPropriaExecute(Sender: TObject);
    procedure PesquisaExecute(Sender: TObject);
    procedure ServicoExecute(Sender: TObject);
    procedure ServicoUpdate(Sender: TObject);
    procedure gbTotaisClick(Sender: TObject);
    procedure adoLinkConBeforePost(DataSet: TDataSet);
    private
      { Private declarations }

      oListaAprop: TStrings;
      procedure MonteEdits;

      procedure ComboBoxValideConta(Sender: TField);
      procedure ComboBoxValideBco(Sender: TField);
      procedure SetEdit_AtualTotal(Sender: TField; const Text: String);
      procedure Change_AtualTotal(Sender: TField);
      procedure Valide_RangeDetalhe(Sender: TField);
      procedure tblServicoCodSerSetText(Sender: TField; const Text: String);
      procedure tblModeloCodSetText(Sender: TField; const Text: String);
      procedure tblSetorSetText(Sender: TField; const Text: String);
      procedure tblGlebaSetText(Sender: TField; const Text: String);
      procedure tblQuadraSetText(Sender: TField; const Text: String);
      procedure Valide_Modelo(Sender: TField);
      procedure Valide_Deposito(Sender: TField);
      procedure Valide_Servico(Sender: TField);
      procedure Valide_Setor(Sender: TField);
      procedure Valide_Gleba(Sender: TField);
      procedure Valide_Quadra(Sender: TField);
      procedure Mst_DataExit(Sender: TObject);

      // bancos
      procedure tblBancosSetText(Sender: TField; const Text: String);

      // movest
      procedure tblMovEstCodSetText(Sender: TField; const Text: String);
      procedure tblMovEstDEPOSITOSetText(Sender: TField; const Text: String);

      procedure tblServico2CodSerSetText(Sender: TField; const Text: String);
      procedure tblModelo2CodSetText(Sender: TField; const Text: String);
      procedure tblSetor2SetText(Sender: TField; const Text: String);
      procedure tblGleba2SetText(Sender: TField; const Text: String);

      procedure TipoProdSetText(Sender: TField; const Text: String);
      procedure ComplemSetText(Sender: TField; const Text: String);
      procedure CertificadoSetText(Sender: TField; const Text: String);



      procedure Valide_Modelo2(Sender: TField);
      procedure Valide_Servico2(Sender: TField);
      procedure Valide_Setor2(Sender: TField);
      procedure Valide_Gleba2(Sender: TField);
      procedure Valide_TipoMov(Sender: TField);

      procedure DBCbServicos2Enter(Sender: TObject);
      procedure DBCBGlebas2Enter(Sender: TObject);
      procedure DBCBSetores2Change(Sender: TObject);
      procedure DBcbModelo2Change(Sender: TObject);

      procedure tblVendasProdSetText(Sender: TField; const Text: String);
      procedure tblFirmaSetText(Sender: TField; const Text: String);

      function InclusaoNoBrowse(DataSet: TDataSet;
        tdoc, temissor, ttitular: string; tdata: TdateTime;
        tvalor: double): TList;

      Function ExecuteNova(oApro: TObjAprop): Boolean;

    public
      EditeMestre, EditePagar, EditeAprop, EditeCentro, EditeEst,
        EditeVendas: TArmeEdicao;
      oList: TCheckList_edite;
      Recomece: Boolean;

      { Public declarations }
  end;

  // número dos campos pela ordem que aparece no dbgrid ( definido no Filtro pra q as somas antecipdas tenham efeito )
const
  // mestre
  DATA_mst = 0;
  VALOR_mst = 1;
  CONTA_mst = 2;
  DOC_FISC_mst = 3;
  DATAEMI_mst = 4;

  // det1
  DATA_det1 = 0;
  VALOR_det1 = 1;
  CONTA_det1 = 2;
  FORN_det1 = 3;
  HIST_det1 = 4;
  OBS_det1 = 5;

  // det2
  DATA_det2 = 0;
  VALOR_det2 = 1;
  CONTA_det2 = 2;
  HIST_det2 = 3;

  DATA_centro = 0;
  valor_centro = 1;
  // quant_Centro = 2;
  Modelo_centro = 2;
  Servico_Centro = 3;
  Setor_centro = 4;
  Gleba_Centro = 5;
  quadra_centro = 6;
  tipo_Centro = 7;

  HIST_Centro = 8;

  DATA_Est = 0;
  valor_Est = 1;

  Quant_Est = 2;

  Items_Est = 3;
  Deposito_Est = 4;

  Setor_Est = 5;
  {Gleba_Est = 6;
  Modelo_Est = 7;
  Servico_Est = 8;
   }
  Doc_Est = 6;//9;

  SAFRA_Ven = 0;
  PROD_Ven = 1;
  FIRMA_Ven = 2;
  CONT_Ven = 3;
  UNID_Ven = 4;
  QUANT_Ven = 5;
  VALOR_Ven = 6;
  Preco_Ven = 7;
  Prod_Tp = 8;
  Certif = 9;
  Complem = 10;

  TAM_SETOR = 2;
  TAM_GLEBA = 4;
  TAM_QUADRA = 3;

  TAM_DEPOSITO = 2;

  TAM_BANCOS = 2;
{$U+}

var
  Frmpgrc: TFrmpgrc;

implementation

uses ffiltropgrc, U_dmAdoFinan, fmenu,// fArvoreLink, ffiltroArvLink,
  funcoes_server;// fArvoreLink, ffiltroArvLink; // DmTrabalho,
{$R *.DFM}

procedure TFrmpgrc.FormCreate(Sender: TObject);
var
  OBJguarde: TObjDoc;
begin
  Dmadofinan.AtualQuery('SERVICOMODELO');
  Recomece := true;
  EditeMestre := TArmeEdicao.Create(self, DBGMestre);
  EditePagar := TArmeEdicao.Create(self, DBGPAgar);
  EditeAprop := TArmeEdicao.Create(self, DBGAprop);
  EditeCentro := TArmeEdicao.Create(self, DBGCentros);
  EditeEst := TArmeEdicao.Create(self, DBGEST);
  EditeVendas := TArmeEdicao.Create(self, DBGVendas);
  oListaAprop := TSTringList.Create;

  Menu := MeuMenu;
  with Dmadofinan.oDetalhe1 do
    begin
      DBGrid := DBGPAgar;
      sbTotal := sbPagar;
      sbTotalGeral := sbPagarGeral;
    end;

  with Dmadofinan.oDetalhe2 do
    begin
      DBGrid := DBGAprop;
      sbTotal := sbaprop;
      sbTotalGeral := sgApropGeral;
    end;

  with Dmadofinan.oMestre do
    begin
      DBGrid := DBGMestre;
      sbTotal := sbMestre;
    end;

  with Dmadofinan.oDetalheCentro do
    begin
      DBGrid := DBGCentros;
      sbTotal := sbCentros;
      sbTotalGeral := sbCentroGeral;
    end;

  with Dmadofinan.oDetalheEst do
    begin
      DBGrid := DBGEST;
      sbTotal := sbEst;
      sbTotalGeral := sbestGeral;
    end;

  with Dmadofinan.oVendas do
    begin
      DBGrid := DBGVendas;
      sbTotal := sbVendas;
      // sbTotalGeral := sbEstGeral;
    end;

  // auxiliares das contas desc2

  with frmFiltroPgrc.dbComboConta do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsMestre;
      CharCase := ecuppercase;
    end;

  With frmFiltroPgrc.DbComboCentro do
    begin
      // Items.clear;
      Sorted := true;
      DataSource := Dmadofinan.dsAprop;
      CharCase := ecuppercase;
    end;

  With DBCBBAncos do
    begin
      Items.clear;
      Sorted := true;
      DataSource := Dmadofinan.dsPagar;
      CharCase := ecuppercase;
    end;
  Dmadofinan.AtualQuery('BANCOS');
  with Dmadofinan.QrBancos do
    begin
      // Open;
      First;
      DBCBBAncos.Items.clear;
      while not eof do
        begin
          DBCBBAncos.Items.Add(ConvertaStrZero(FieldbyName('NBANCO').asString,
            2) + ' ' + FieldbyName('NOME_BANCO').asString);
          next;
        end;
      // Active := false;
    end;

  with frmFiltroPgrc.dbcbmodelo do
    begin
      // Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'NUM_MOD';
      CharCase := ecuppercase;
      Field.onSetText := tblModeloCodSetText;
      onChange := DBcbModeloChange; // reinicia o servico
      onEnter := DBCbModeloEnter;
    end;

  with frmFiltroPgrc.dbcbmodelo_est do
    begin
      // Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'NUM_MOD';
      CharCase := ecuppercase;
      Field.onSetText := tblModelo2CodSetText;
      onChange := DBcbModelo2Change; // reinicia o servico
      onEnter := DBCbModeloEnter;
    end;

  with DBCbServicos do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'CODSER';
      CharCase := ecuppercase;
      Field.onSetText := tblServicoCodSerSetText;
      onEnter := DBCbServicosEnter;
      // verifica necessidade de recarregar ITems pela alteraçOes no modelo
    end;

  with DBCBServicos_Est do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'CODSER';
      CharCase := ecuppercase;
      Field.onSetText := tblServico2CodSerSetText;
      onEnter := DBCbServicos2Enter;
      // verifica necessidade de recarregar ITems pela alteraçOes no modelo
    end;

  with frmFiltroPgrc.dbcbsetores do
    begin
      // Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'SETOR';
      CharCase := ecuppercase;
      Field.onSetText := tblSetorSetText;
      onChange := DBCBSetoresChange;
      onEnter := DBCbModeloEnter; // Padrao
    end;

  // Preencha_CbSetores(TCustomCOmboBox(dbcbSetores)); // funcoes_prev

  with frmFiltroPgrc.dbcbsetores_est do
    begin
      // Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'SETOR';
      CharCase := ecuppercase;
      Field.onSetText := tblSetor2SetText;
      onChange := DBCBSetores2Change;
      onEnter := DBCbModeloEnter; // Padrao
    end;

  with DBCBGlebas do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'Gleba';
      CharCase := ecuppercase;
      Field.onSetText := tblGlebaSetText;
      onEnter := DBCBGlebasEnter;
      onChange := DBCBGlebasChange;

    end;

  with DBCBGlebas_est do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'Gleba';
      CharCase := ecuppercase;
      Field.onSetText := tblGleba2SetText;
      onEnter := DBCBGlebas2Enter;
      onChange := nil;

    end;

  with DBCBQuadras do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'Quadra';
      CharCase := ecuppercase;
      Field.onSetText := tblQuadraSetText;
      onEnter := DBCBQuadrasEnter;
    end;

  with DBCBTipo do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsCentros;
      DataField := 'ICODSER';
      CharCase := ecuppercase;
      onEnter := DBCbModeloEnter; // Padrao
    end;

  // movest
  with frmFiltroPgrc.dbCbItemsMat do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'COD';
      CharCase := ecuppercase;
      Field.onSetText := tblMovEstCodSetText;
      onEnter := DBCbModeloEnter; // Padrao
    end;

  with frmFiltroPgrc.dbcbprodutos do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsVendas;
      DataField := 'PROD';
      CharCase := ecuppercase;
      Field.onSetText := tblVendasProdSetText;
      onEnter := DBCbModeloEnter; // Padrao
    end;

  with frmFiltroPgrc.dbcbfirmas do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsVendas;
      DataField := 'FIRMA';
      CharCase := ecuppercase;
      Field.onSetText := tblFirmaSetText;
    end;

  with DBCBDeposito do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsEst;
      DataField := 'DEPOSITO';
      CharCase := ecuppercase;
      Field.onSetText := tblMovEstDEPOSITOSetText;
    end;

  with frmFiltroPgrc.dbCbTipoProd do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsVendas;
      DataField := 'PROD_TP';
      CharCase := ecuppercase;
      Field.onSetText := TipoProdSetText;
    end;

  with frmFiltroPgrc.dbCbCertificado do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsVendas;
      DataField := 'CERTIF';
      CharCase := ecuppercase;
      Field.onSetText := CertificadoSetText;
    end;

    //procedure ComplemSetText(Sender: TField; const Text: String);

  with frmFiltroPgrc.dbCbComplemento do
    begin
      Sorted := true;
      DataSource := Dmadofinan.dsVendas;
      DataField := 'COMPLEM';
      CharCase := ecuppercase;
      Field.onSetText := ComplemSetText;
    end;




  // preenche Depósitos
  Dmadofinan.AtualQuery('ARMAZEM');
  with Dmadofinan.QrDeposito do
    begin
      // if active = false then active := true;
      First;
      DBCBDeposito.Items.clear;
      while not eof do
        begin
           objGuarde := TObjDoc.Create;
           objGuarde.tdoc := fieldbyName('COD').asString;

          DBCBDeposito.Items.AddObject(FieldbyName('COD').asString + ' ' +
            FieldbyName('NOME_DEP').asString,objGuarde);
          next;
        end;
      // Active := false;
    end;

  Dmadofinan.AtualQuery('TIPOMOV');
  with Dmadofinan.QrTipoMov do
    begin
      // if active = false then active := true;
      First;
      DBCBTipo.Items.clear;
      while not eof do
        begin
          DBCBTipo.Items.Add(uppercase(FieldbyName('DESCRICAO').asString));
          next;
        end;
    end;
  inherited;
end;

procedure TFrmpgrc.FormDestroy(Sender: TObject);
var
  i: integer;
begin
  EditeMestre.Free;
  EditePagar.Free;
  EditeAprop.Free;
  EditeCentro.Free;
  EditeEst.Free;
  EditeVendas.Free;

  oListaAprop.Free;
  inherited;

end;

procedure TFrmpgrc.gbTotaisClick(Sender: TObject);
begin
  inherited;

end;

// criar uma procedure separada que controle pelo filtro
procedure TFrmpgrc.FormActivate(Sender: TObject);
var
  i: integer;

begin
  if Recomece = true then
    begin
      if Dmadofinan.TipoConta = 1 then
        begin
          GbMestre.Caption := 'Pagamentos';
          tsEstoque.TabVisible := true;
          tsVendas.TabVisible := False;
        end
      else
        begin
          GbMestre.Caption := 'Recebimentos';
          tsEstoque.TabVisible := False;
          tsVendas.TabVisible := true;
        end;

      pgGeral.Visible := False;
      with Dmadofinan do
        begin

          oMestre.DBGrid.DataSource := dsMestre;
          oDetalhe1.DBGrid.DataSource := dsPagar;
          oDetalhe2.DBGrid.DataSource := dsAprop;
          oDetalheCentro.DBGrid.DataSource := dsCentros;

          DBGMestre.DataSource := dsMestre;
          DBGPAgar.DataSource := dsPagar;
          DBGAprop.DataSource := dsAprop;
          DBGCentros.DataSource := dsCentros;

          dsDados := dsMestre;

          oMestre.ConfigureDBGrid;

          oDetalhe1.ConfigureDBGrid;
          oDetalhe2.ConfigureDBGrid;
          oDetalheCentro.ConfigureDBGrid;

          with DBGMestre do
            begin

              Left := ((DBGMestre.parent.width - width) div 2) - 1;
            end;
          with DBGPAgar do
            begin
              Left := ((DBGPAgar.parent.width - DBGPAgar.width) div 2) - 1;
            end;

          with DBGAprop do
            begin

              Left := ((DBGAprop.parent.width - width) div 2) - 1;
            end;

          with DBGCentros do
            begin
              if width > parent.width then
                begin
                  width := parent.width - 12;
                  Left := 6;
                end
              else
                Left := ((parent.width - width) div 2) - 1;

            end;

          DBGCentros.Columns[tipo_Centro].Alignment := taLeftJustify;
          // as posicoes dos statusbar dos totais podem ser alterados aqui.
          with oDetalhe1 do
            begin
              sbTotalGeral.parent := gbTotais;
              sbTotalGeral.Top := lbPagar.Top + lbPagar.Height;
              sbTotalGeral.Left := lbPagar.Left + 5;
              sbTotalGeral.width := 0;
              for i := 0 to Campos.Count - 1 do
                if not Campos.Soma[i] then
                  sbTotalGeral.Panels[i].width := 0
                else
                  sbTotalGeral.width := sbTotalGeral.width +
                    sbTotalGeral.Panels[i].width;
            end;

          with oDetalhe2 do
            begin
              sbTotalGeral.parent := gbTotais;
              sbTotalGeral.Top := lbAprop.Top + lbAprop.Height;
              sbTotalGeral.Left := lbAprop.Left + 5;
              sbTotalGeral.width := 0;
              for i := 0 to Campos.Count - 1 do
                if not Campos.Soma[i] then
                  sbTotalGeral.Panels[i].width := 0
                else
                  sbTotalGeral.width := sbTotalGeral.width +
                    sbTotalGeral.Panels[i].width;
            end;
          with oDetalheCentro do
            begin
              sbTotalGeral.parent := gbTotais;
              sbTotalGeral.Top := lbCentro.Top + lbCentro.Height;
              sbTotalGeral.Left := lbCentro.Left + 5;
              sbTotalGeral.width := 0;
              for i := 0 to Campos.Count - 1 do
                if not Campos.Soma[i] then
                  sbTotalGeral.Panels[i].width := 0
                else
                  sbTotalGeral.width := sbTotalGeral.width +
                    sbTotalGeral.Panels[i].width;
            end;

          if Dmadofinan.TipoConta = 1 then
            begin
              DBGEST.DataSource := dsEst;
              oDetalheEst.DBGrid.DataSource := dsEst;
              oDetalheEst.ConfigureDBGrid;

              with DBGEST do
                begin
                  if width > parent.width then
                    begin
                      width := parent.width - 12;
                      Left := 6;
                    end
                  else
                    Left := ((parent.width - width) div 2) - 1;
                end;
              with oDetalheEst do
                begin
                  sbTotalGeral.parent := gbTotais;
                  sbTotalGeral.Top := lbEstoque.Top + lbEstoque.Height;
                  sbTotalGeral.Left := lbEstoque.Left + 5;
                  sbTotalGeral.width := 0;
                  for i := 0 to Campos.Count - 1 do
                    if not Campos.Soma[i] then
                      sbTotalGeral.Panels[i].width := 0
                    else
                      sbTotalGeral.width := sbTotalGeral.width +
                        sbTotalGeral.Panels[i].width;
                end;
              // oDetalheEst.DBGrid.Refresh;
              // oDetalheEst.ColocaTotal;
            end
          else if Dmadofinan.TipoConta = 2 then
            begin
              DBGVendas.DataSource := dsVendas;
              oVendas.DBGrid.DataSource := dsVendas;
              oVendas.ConfigureDBGrid;

              with DBGVendas do
                begin
                  if width > parent.width then
                    begin
                      width := parent.width - 12;
                      Left := 6;
                    end
                  else
                    Left := ((parent.width - width) div 2) - 1;
                end;

            end;

          oMestre.Otable.First;
          oMestre.DBGrid.Refresh;
          oDetalhe1.DBGrid.Refresh;
          // oDetalhe2.DBGrid.Refresh;
          // oDetalheCentro.DBGrid.Refresh;

          oMestre.ColocaTotal;
          oDetalhe1.ColocaTotal;
          oDetalhe2.ColocaTotal;
          oDetalheCentro.ColocaTotal;

          if Dmadofinan.TipoConta = 1 then
            begin

              // oDetalheEst.DBGrid.Refresh;
              oDetalheEst.ColocaTotal;
            end
          else
            begin
              // oVendas.DBGrid.Refresh;
              oVendas.ColocaTotal;

            end;
        end;
      MonteEdits;

      with EditeMestre do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;
      with EditePagar do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;

      with EditeAprop do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;

      with EditeCentro do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;

      with EditeEst do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;
      with EditeVendas do
        begin
          EPanel.parent := PnEditar.parent;
          Top := PnEditar.Top + 5;
          Left := PnEditar.Left + ((PnEditar.width - EPanel.width) div 2) - 1;
        end;

      Recomece := False;

      pgGeral.Visible := true;
      pgGeral.ActivePage := tsMestre;
      Dmadofinan.oMestre.DBGrid.SetFocus;
    end;
  inherited;
  // incorpora a habilitação das teclas
  // HabilitaPaginas;

end;

procedure TFrmpgrc.MonteEdits;
begin

  if Dmadofinan.TipoConta = 1 then
    begin
      frmFiltroPgrc.dbComboConta.DataField := 'CREDITO';
      frmFiltroPgrc.DbComboCentro.DataField := 'DEBITO';
      DBCBBAncos.DataField := 'CREDITO';
    end
  else
    begin
      frmFiltroPgrc.dbComboConta.DataField := 'DEBITO';
      frmFiltroPgrc.DbComboCentro.DataField := 'CREDITO';
      DBCBBAncos.DataField := 'DEBITO';
    end;



  frmFiltroPgrc.DbComboCentro.Field.onValidate := ComboBoxValideConta;
  frmFiltroPgrc.dbComboConta.Field.onValidate := ComboBoxValideConta;

  frmFiltroPgrc.dbcbmodelo.Field.onValidate := Valide_Modelo;
  DBCbServicos.Field.onValidate := Valide_Servico;
  frmFiltroPgrc.dbcbsetores.Field.onValidate := Valide_Setor;
  DBCBGlebas.Field.onValidate := Valide_Gleba;

  frmFiltroPgrc.dbcbmodelo_est.Field.onValidate := Valide_Modelo2;
  DBCBServicos_Est.Field.onValidate := Valide_Servico2;
  frmFiltroPgrc.dbcbsetores_est.Field.onValidate := Valide_Setor2;
  DBCBGlebas_est.Field.onValidate := Valide_Gleba2;

  DBCBQuadras.Field.onValidate := Valide_Quadra;

  DBCBBAncos.Field.onValidate := ComboBoxValideBco;

  DBCBBAncos.Field.onSetText := tblBancosSetText;

  DBCBTipo.Field.onValidate := Valide_TipoMov;


  with EditeMestre do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGMestre.Columns[DATA_mst].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[DATA_mst]);
      with OEdite[Count - 1, 0] as TDBEdit do
        onExit := Mst_DataExit;

      Add('');
      Cabecalho[Count - 1, 0] := DBGMestre.Columns[VALOR_mst].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[VALOR_mst]);
      (OEdite[Count - 1, 0] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count - 1, 0] as TDBEdit).Field.onChange := Change_AtualTotal;

      Add('');
      Cabecalho[Count - 1, 0] := DBGMestre.Columns[CONTA_mst].Title.Caption;
      OEdite[Count - 1, 0] := frmFiltroPgrc.dbComboConta;

      Add('');
      Cabecalho[Count - 1, 0] := DBGMestre.Columns[DOC_FISC_mst].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGMestre.Columns[DOC_FISC_mst]);

      Add('');
      Cabecalho[Count - 1, 1] := DBGMestre.Columns[DATAEMI_mst].Title.Caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGMestre.Columns[DATAEMI_mst]);
    end;

  with EditePagar do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGPAgar.Columns[DATA_det1].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPAgar.Columns[DATA_det1]);

      Cabecalho[Count - 1, 1] := DBGPAgar.Columns[VALOR_det1].Title.Caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGPAgar.Columns[VALOR_det1]);

      (OEdite[Count - 1, 1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onChange := Change_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onValidate := Valide_RangeDetalhe;
      (OEdite[Count - 1, 1] as TDBEdit).width :=
        (OEdite[Count - 1, 1] as TDBEdit).width + 18;

      Cabecalho[Count - 1, 2] := DBGPAgar.Columns[CONTA_det1].Title.Caption;
      OEdite[Count - 1, 2] := DBCBBAncos;

      Add('');
      Cabecalho[Count - 1, 0] := DBGPAgar.Columns[FORN_det1].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPAgar.Columns[FORN_det1]);

      Add('');
      Cabecalho[Count - 1, 0] := DBGPAgar.Columns[HIST_det1].Title.Caption;
      OEdite[Count - 1, 0] := TDBEDitCheckList.Create(self);
      with OEdite[Count - 1, 0] as TDBEDitCheckList do
        begin
          Visible := False;
          parent := self;
          DataSource := DBGPAgar.Columns[HIST_det1].Grid.DataSource;
          DataField := DBGPAgar.Columns[HIST_det1].Field.FieldName;
          width := DBGPAgar.Columns[HIST_det1].width;
          if Field.DataType = ftstring then
            CharCase := ecuppercase;
          CrieCheckList;
        end;

      // if dmAdoFinan.TipoConta = 1 then
      // begin
      Add('');
      Cabecalho[Count - 1, 0] := DBGPAgar.Columns[OBS_det1].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGPAgar.Columns[OBS_det1]);
      // end;

    end;

  with EditeAprop do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGAprop.Columns[DATA_det2].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGAprop.Columns[DATA_det2]);

      Cabecalho[Count - 1, 1] := DBGAprop.Columns[VALOR_det2].Title.Caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGAprop.Columns[VALOR_det2]);

      (OEdite[Count - 1, 1] as TDBEdit).Field.onSetText := SetEdit_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onChange := Change_AtualTotal;
      (OEdite[Count - 1, 1] as TDBEdit).Field.onValidate := Valide_RangeDetalhe;
      (OEdite[Count - 1, 1] as TDBEdit).width :=
        (OEdite[Count - 1, 1] as TDBEdit).width + 18;

      Cabecalho[Count - 1, 2] := DBGAprop.Columns[CONTA_det2].Title.Caption;
      OEdite[Count - 1, 2] := frmFiltroPgrc.DbComboCentro;

      Add('');

      Cabecalho[Count - 1, 0] := DBGAprop.Columns[HIST_det2].Title.Caption;
      OEdite[Count - 1, 0] := TDBEDitCheckList.Create(self);
      with OEdite[Count - 1, 0] as TDBEDitCheckList do
        begin
          Visible := False;
          parent := self;
          DataSource := DBGAprop.Columns[HIST_det2].Grid.DataSource;
          DataField := DBGAprop.Columns[HIST_det2].Field.FieldName;
          width := DBGAprop.Columns[HIST_det2].width;
          if Field.DataType = ftstring then
            CharCase := ecuppercase;
          CrieCheckList;
        end;

    end;

  with EditeCentro do
    begin
      clear;
      Add('');
      Cabecalho[Count - 1, 0] := DBGCentros.Columns[DATA_centro].Title.Caption;
      OEdite[Count - 1, 0] := CrieDBEDit(DBGCentros.Columns[DATA_centro]);

      Cabecalho[Count - 1, 1] := DBGCentros.Columns[valor_centro].Title.Caption;
      OEdite[Count - 1, 1] := CrieDBEDit(DBGCentros.Columns[valor_centro]);
      with OEdite[Count - 1, 1] as TDBEdit do
        begin
          Field.onValidate := Valide_RangeDetalhe;
          Field.onSetText := SetEdit_AtualTotal;
          Field.onChange := Change_AtualTotal;
        end;
      (OEdite[Count - 1, 1] as TDBEdit).width :=
        (OEdite[Count - 1, 0] as TDBEdit).width + 18;

      Add('');

      Cabecalho[Count - 1, 0] := DBGCentros.Columns[Modelo_centro]
        .Title.Caption;
      OEdite[Count - 1, 0] := frmFiltroPgrc.dbcbmodelo;

      Cabecalho[Count - 1, 1] := DBGCentros.Columns[Servico_Centro]
        .Title.Caption;
      OEdite[Count - 1, 1] := DBCbServicos;

      Add('');

      Cabecalho[Count - 1, 0] := DBGCentros.Columns[Setor_centro].Title.Caption;
      OEdite[Count - 1, 0] := frmFiltroPgrc.dbcbsetores;

      Cabecalho[Count - 1, 1] := DBGCentros.Columns[Gleba_Centro].Title.Caption;
      OEdite[Count - 1, 1] := DBCBGlebas;

      Cabecalho[Count - 1, 2] := DBGCentros.Columns[quadra_centro]
        .Title.Caption;
      OEdite[Count - 1, 2] := DBCBQuadras;

      Add('');
      Cabecalho[Count - 1, 0] := DBGCentros.Columns[HIST_Centro].Title.Caption;

      OEdite[Count - 1, 0] := TDBEDitCheckList.Create(self);
      with OEdite[Count - 1, 0] as TDBEDitCheckList do
        begin
          Visible := False;
          parent := self;
          DataSource := DBGCentros.Columns[HIST_Centro].Grid.DataSource;
          DataField := DBGCentros.Columns[HIST_Centro].Field.FieldName;
          width := DBGCentros.Columns[HIST_Centro].width;
          if Field.DataType = ftstring then
            CharCase := ecuppercase;
          CrieCheckList;
        end;

      Add('');

      Cabecalho[Count - 1, 0] := DBGCentros.Columns[tipo_Centro].Title.Caption;
      OEdite[Count - 1, 0] := DBCBTipo;

    end;

  if Dmadofinan.TipoConta = 1 then
    begin
      DBCBDeposito.Field.onValidate := Valide_Deposito;
      with EditeEst do
        begin
          clear;
          Add('');
          Cabecalho[Count - 1, 0] := DBGEST.Columns[DATA_Est].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGEST.Columns[DATA_Est]);

          Cabecalho[Count - 1, 1] := DBGEST.Columns[valor_Est].Title.Caption;
          OEdite[Count - 1, 1] := CrieDBEDit(DBGEST.Columns[valor_Est]);
          with OEdite[Count - 1, 1] as TDBEdit do
            begin
              Field.onValidate := Valide_RangeDetalhe;
              Field.onSetText := SetEdit_AtualTotal;
              Field.onChange := Change_AtualTotal;

            end;
          (OEdite[Count - 1, 1] as TDBEdit).width :=
            (OEdite[Count - 1, 1] as TDBEdit).width + 18;

          Cabecalho[Count - 1, 2] := DBGEST.Columns[Quant_Est].Title.Caption;
          OEdite[Count - 1, 2] := CrieDBEDit(DBGEST.Columns[Quant_Est]);

          Add('');

          Cabecalho[Count - 1, 0] := DBGEST.Columns[Items_Est].Title.Caption;
          OEdite[Count - 1, 0] := frmFiltroPgrc.dbCbItemsMat;

          Cabecalho[Count - 1, 1] := DBGEST.Columns[Deposito_Est].Title.Caption;
          OEdite[Count - 1, 1] := DBCBDeposito;

          Add('');
          Cabecalho[Count - 1, 0] := DBGEST.Columns[Setor_Est].Title.Caption;
          OEdite[Count - 1, 0] := frmFiltroPgrc.dbcbsetores_est;
          // dbCbCentroContab;

          //Cabecalho[Count - 1, 1] := DBGEST.Columns[Gleba_Est].Title.Caption;
          //OEdite[Count - 1, 1] := DBCBGlebas_est; // dbCbCentroContab;

         { Add('');
          Cabecalho[Count - 1, 0] := DBGEST.Columns[Modelo_Est].Title.Caption;
          OEdite[Count - 1, 0] := frmFiltroPgrc.dbcbmodelo_est;

          Cabecalho[Count - 1, 1] := DBGEST.Columns[Servico_Est].Title.Caption;
          OEdite[Count - 1, 1] := DBCBServicos_Est; // dbCbCentroContab;
          }
          Add('');
          Cabecalho[Count - 1, 0] := DBGEST.Columns[Doc_Est].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(DBGEST.Columns[Doc_Est]);

        end;
    end;
  if Dmadofinan.TipoConta = 2 then

    with EditeVendas do
      begin
        clear;
        Add('');
        Cabecalho[Count - 1, 0] := DBGVendas.Columns[SAFRA_Ven].Title.Caption;
        OEdite[Count - 1, 0] := CrieDBEDit(DBGVendas.Columns[SAFRA_Ven]);
        with OEdite[Count - 1, 0] as TDBEdit do
          width := width + (3 * 6);

        Cabecalho[Count - 1, 1] := DBGVendas.Columns[PROD_Ven].Title.Caption;
        OEdite[Count - 1, 1] := frmFiltroPgrc.dbcbprodutos;

        Add('');
        Cabecalho[Count - 1, 0] := DBGVendas.Columns[FIRMA_Ven].Title.Caption;
        OEdite[Count - 1, 0] := frmFiltroPgrc.dbcbfirmas;

        Add('');
        Cabecalho[Count - 1, 0] := DBGVendas.Columns[QUANT_Ven].Title.Caption;
        OEdite[Count - 1, 0] := CrieDBEDit(DBGVendas.Columns[QUANT_Ven]);

        Cabecalho[Count - 1, 1] := DBGVendas.Columns[VALOR_Ven].Title.Caption;
        OEdite[Count - 1, 1] := CrieDBEDit(DBGVendas.Columns[VALOR_Ven]);
        with OEdite[Count - 1, 1] as TDBEdit do
          begin
            Field.onValidate := Valide_RangeDetalhe;
            Field.onSetText := SetEdit_AtualTotal;
            Field.onChange := Change_AtualTotal;
          end;
        (OEdite[Count - 1, 1] as TDBEdit).width :=
          (OEdite[Count - 1, 1] as TDBEdit).width + 18;

         Add('');
        Cabecalho[Count - 1, 0] := DBGVendas.Columns[Prod_Tp].Title.Caption;
        OEdite[Count - 1, 0] :=  frmFiltroPgrc.dbCbTipoProd;// CrieDBEDit(DBGVendas.Columns[Prod_Tp]);

        Add('');

        Cabecalho[Count - 1, 0] := DBGVendas.Columns[Certif].Title.Caption;
        OEdite[Count - 1, 0] := frmFiltroPgrc.dbCbCertificado;//CrieDBEDit(DBGVendas.Columns[Certif]);

        Cabecalho[Count - 1, 1] := DBGVendas.Columns[Complem].Title.Caption;
        OEdite[Count - 1, 1] := frmFiltroPgrc.dbCbComplemento;//CrieDBEDit(DBGVendas.Columns[Complem]);


      end;

  EditeMestre.ArmeEdicao;

  EditePagar.ArmeEdicao;

  EditeAprop.ArmeEdicao;
  with EditeCentro do
    begin
      ArmeEdicao;

    end;

  if Dmadofinan.TipoConta = 1 Then
    with EditeEst do
      begin
        ArmeEdicao;

      end
  else if Dmadofinan.TipoConta = 2 Then
    with EditeVendas do
      begin
        ArmeEdicao;

      end;
end;


// Navegação entre browses

procedure TFrmpgrc.FormClose(Sender: TObject; var Action: TCloseAction);
var
  i: integer;
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    abort;
  inherited;
{  If ExisteForm(TFrmArvoreLink, FrmArvoreLink) then
    begin
      FrmArvoreLink.Close;
    end;
  If ExisteForm(TFrmFiltroArvLink, FrmFiltroArvLink) then
    begin
      FrmFiltroArvLink.Close;
    end;
 }
end;

procedure TFrmpgrc.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TFrmpgrc.SairUpdate(Sender: TObject);
begin

  if dsDados.DataSet <> nil then
    begin
      if (dsDados.DataSet.state in dsEditModes) then
        (Sender as TAction).enabled := False
      else
        (Sender as TAction).enabled := true;
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmpgrc.ConsultarExecute(Sender: TObject);
begin
  if not(dsDados.DataSet.state in [dsBrowse]) then
    exit;
  if (EditeDados <> nil) and EditeDados.Focused then
    EditeDados.Close;
  frmFiltroPgrc.Show;
end;

procedure TFrmpgrc.ConsultarUpdate(Sender: TObject);
begin
  if (EditeDados <> nil) and (EditeDados.Focused) then
    begin
      (Sender as TAction).enabled := False
    end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmpgrc.Mst_DataExit(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.state in [dsInsert, dsEdit]) and
    (Dmadofinan.oMestre.Otable.FieldbyName('DATA_EMI').asDateTime = 0) and
    (Dmadofinan.oMestre.Otable.FieldbyName('DATA').asDateTime <> 0) then
    Dmadofinan.oMestre.Otable.FieldbyName('DATA_EMI').asDateTime :=
      Dmadofinan.oMestre.Otable.FieldbyName('DATA').asDateTime;
end;

procedure TFrmpgrc.ComboBoxValideConta(Sender: TField);
begin
  with Sender as TStringField do
    begin
      if (frmFiltroPgrc.dbComboConta.Items.IndexOf(Text) = -1) and
        (copy(Text, 1, 1) <> '*') then
        raise EInvalidOp.CreateFmt('campo Invalido', []);
    end;

end;

procedure TFrmpgrc.ComboBoxValideBco(Sender: TField);
var
  i: integer;
  ok: Boolean;
begin
  with Sender as TStringField do
    begin
      if copy(Text, 1, 1) = '*' then
        exit;
      if Text = '00' then
        exit;
      ok := False;
      for i := 0 to DBCBBAncos.Items.Count - 1 do
        if (copy(DBCBBAncos.Items[i], 1, 2) = Text) then
          begin
            ok := true;
            break;
          end;
      if ok = False then
        raise EInvalidOp.CreateFmt('campo banco Invalido', []);
    end;

end;

procedure TFrmpgrc.SetEdit_AtualTotal(Sender: TField; const Text: String);
var
  tvalor: double;
begin
  try
    tvalor := checkstrtofloat(Text);
  except
    raise ERangeError.CreateFmt('Não é um número válido', []);
  end;
  with Sender as TBCDField do
    begin
      if DataSet.Name = 'MMOV_PGRC' then
        IndFuncaoSoma(Dmadofinan.oMestre.Campos, 'VALOR', value, False, False)
      else if DataSet.Name = 'DMOV_FIN' then
        IndFuncaoSoma(Dmadofinan.oDetalhe1.Campos, 'VALOR', value, False, true)
      else if DataSet.Name = 'DMOV_APRO' then
        IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR', value, False, true)
      else if DataSet.Name = 'DCTACENTR' then
        IndFuncaoSoma(Dmadofinan.oDetalheCentro.Campos, 'VALOR', value,
          False, true)
      else if DataSet.Name = 'DMOVEST' then
        IndFuncaoSoma(Dmadofinan.oDetalheEst.Campos, 'VALOR', value,
          False, true)
      else if DataSet.Name = 'DVENDAS' then
        IndFuncaoSoma(Dmadofinan.oVendas.Campos, 'VALOR', value, False, true);

      if DataSet.Name = 'MMOV_PGRC' then
        IndFuncaoSoma(Dmadofinan.oMestre.Campos, 'VALOR', tvalor, true, False)
      else if DataSet.Name = 'DMOV_FIN' then
        IndFuncaoSoma(Dmadofinan.oDetalhe1.Campos, 'VALOR', tvalor, true, true)
      else if DataSet.Name = 'DMOV_APRO' then
        IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR', tvalor, true, true)
      else if DataSet.Name = 'DCTACENTR' then
        IndFuncaoSoma(Dmadofinan.oDetalheCentro.Campos, 'VALOR', tvalor,
          true, true)
      else if DataSet.Name = 'DMOVEST' then
        IndFuncaoSoma(Dmadofinan.oDetalheEst.Campos, 'VALOR', tvalor,
          true, true)
      else if DataSet.Name = 'DVENDAS' then
        IndFuncaoSoma(Dmadofinan.oVendas.Campos, 'VALOR', tvalor, true, true);
      try
        value := tvalor;
      except
        if DataSet.Name = 'MMOV_PGRC' then
          IndFuncaoSoma(Dmadofinan.oMestre.Campos, 'VALOR', value, true, False)
        else if DataSet.Name = 'DMOV_FIN' then
          IndFuncaoSoma(Dmadofinan.oDetalhe1.Campos, 'VALOR', value, true, true)
        else if DataSet.Name = 'DMOV_APRO' then
          IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR', value, true, true)
        else if DataSet.Name = 'DCTACENTR' then
          IndFuncaoSoma(Dmadofinan.oDetalheCentro.Campos, 'VALOR', value,
            true, true)
        else if DataSet.Name = 'DMOVEST' then
          IndFuncaoSoma(Dmadofinan.oDetalheEst.Campos, 'VALOR', value,
            true, true)
        else if DataSet.Name = 'DVENDAS' then
          IndFuncaoSoma(Dmadofinan.oVendas.Campos, 'VALOR', value, true, true);

        if DataSet.Name = 'MMOV_PGRC' then
          IndFuncaoSoma(Dmadofinan.oMestre.Campos, 'VALOR', tvalor,
            False, False)
        else if DataSet.Name = 'DMOV_FIN' then
          IndFuncaoSoma(Dmadofinan.oDetalhe1.Campos, 'VALOR', tvalor,
            False, true)
        else if DataSet.Name = 'DMOV_APRO' then
          IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR', tvalor,
            False, true)
        else if DataSet.Name = 'DCTACENTR' then
          IndFuncaoSoma(Dmadofinan.oDetalheCentro.Campos, 'VALOR', tvalor,
            False, true)
        else if DataSet.Name = 'DMOVEST' then
          IndFuncaoSoma(Dmadofinan.oDetalheEst.Campos, 'VALOR', tvalor,
            False, true)
        else if DataSet.Name = 'DVENDAS' then
          IndFuncaoSoma(Dmadofinan.oVendas.Campos, 'VALOR', tvalor,
            False, true);

      end;
    end;

end;

procedure TFrmpgrc.Change_AtualTotal(Sender: TField);
var
  tvalor: double;
begin
  with Sender as TField do
    begin
      if DataSet.Name = 'MMOV_PGRC' then
        begin
          with Dmadofinan.oMestre do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if DataSet.Name = 'DMOV_FIN' then
        begin
          with Dmadofinan.oDetalhe1 do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if DataSet.Name = 'DMOV_APRO' then
        begin
          with Dmadofinan.oDetalhe2 do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if DataSet.Name = 'DCTACENTR' then
        begin
          with Dmadofinan.oDetalheCentro do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if DataSet.Name = 'DMOVEST' then
        begin
          with Dmadofinan.oDetalheEst do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end
      else if DataSet.Name = 'DVENDAS' then
        begin
          with Dmadofinan.oVendas do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] then
              ColocaTotal;
        end;

    end;

end;

procedure TFrmpgrc.Valide_RangeDetalhe(Sender: TField);
var
  ttotal, tvalor: double;
begin
  with Sender as TField do
    begin
      if DataSet.Name = 'DMOV_FIN' then
        begin
          // if dmAdoFinan.oMestre.otable.Eof then
          // dmAdoFinan.oMestre.otable.GotoAtual; rever
          with Dmadofinan.oDetalhe1 do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] and
              Emaior(Campos.Total[Campos.IndexOf(FieldName)],
              Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat) then
              raise ERangeError.CreateFmt('Número Ultrapassa Valor Mestre',
                [Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat]);

        end
      else if DataSet.Name = 'DMOV_APRO' then
        begin
          // if dmAdoFinan.oMestre.otable.Eof then
          // dmAdoFinan.oMestre.otable.GotoAtual; rever
          with Dmadofinan.oDetalhe2 do
            begin
              if (Campos.IndexOf(FieldName) <> -1) and
                Campos.Soma[Campos.IndexOf(FieldName)] then
                begin
                  ttotal := Campos.Total[Campos.IndexOf(FieldName)];
                  tvalor := Dmadofinan.oMestre.Otable.FieldbyName
                    (FieldName).asFloat;

                  if (Emaior(ttotal, tvalor) = true) then
                    begin
                      raise ERangeError.CreateFmt
                        ('Número Ultrapassa Valor Mestre',
                        [Dmadofinan.oMestre.Otable.FieldbyName(FieldName)
                        .asFloat]);
                    end;
                end;
            end;
        end
      else if DataSet.Name = 'DCTACENTR' then
        begin
          // if dmAdoFinan.oMestre.otable.Eof then
          // dmAdoFinan.oMestre.otable.GotoAtual; rever
          ttotal := 0;
          if Dmadofinan.TipoConta = 1 then
            with Dmadofinan.oDetalheEst do
              begin
                if (Campos.IndexOf(FieldName) <> -1) and
                  Campos.Soma[Campos.IndexOf(FieldName)] then
                  ttotal := Campos.Total[Campos.IndexOf(FieldName)];
              end;

          with Dmadofinan.oDetalheCentro do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] and
              Emaior((Campos.Total[Campos.IndexOf(FieldName)] + ttotal),
              Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat) then
              raise ERangeError.CreateFmt
                ('(Valor Centros + Valor Estoque) > Valor do Mestre',
                [Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat]);
        end
      else if DataSet.Name = 'DMOVEST' then
        begin
          // if dmAdoFinan.oMestre.otable.Eof then  e
          // dmAdoFinan.oMestre.otable.GotoAtual;
          ttotal := 0;
          with Dmadofinan.oDetalheCentro do
            begin
              if (Campos.IndexOf(FieldName) <> -1) and
                Campos.Soma[Campos.IndexOf(FieldName)] then
                ttotal := Campos.Total[Campos.IndexOf(FieldName)];
            end;

          with Dmadofinan.oDetalheEst do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] and
              Emaior((Campos.Total[Campos.IndexOf(FieldName)] + ttotal),
              Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat) then
              raise ERangeError.CreateFmt
                ('(Valor Centros + Valor Estoque) > Valor do Mestre',
                [Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat]);
        end
      else if DataSet.Name = 'DVENDAS' then
        begin
          // if dmAdoFinan.oMestre.otable.Eof then
          // dmAdoFinan.oMestre.otable.GotoAtual;

          with Dmadofinan.oVendas do
            if (Campos.IndexOf(FieldName) <> -1) and
              Campos.Soma[Campos.IndexOf(FieldName)] and
              Emaior(Campos.Total[Campos.IndexOf(FieldName)],
              Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat) then
              raise ERangeError.CreateFmt('Valor Ordem > Valor do Mestre',
                [Dmadofinan.oMestre.Otable.FieldbyName(FieldName).asFloat]);
        end;
    end;

end;

procedure TFrmpgrc.tblServicoCodSerSetText(Sender: TField; const Text: String);
begin
  if DBCbServicos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCbServicos.Items.Objects[DBCbServicos.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblModeloCodSetText(Sender: TField; const Text: String);
begin
  if frmFiltroPgrc.dbcbmodelo.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(frmFiltroPgrc.dbcbmodelo.Items.Objects
      [frmFiltroPgrc.dbcbmodelo.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblSetorSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.tblGlebaSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

// Movest
procedure TFrmpgrc.tblServico2CodSerSetText(Sender: TField; const Text: String);
begin
  if DBCBServicos_Est.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(DBCBServicos_Est.Items.Objects
      [DBCBServicos_Est.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblModelo2CodSetText(Sender: TField; const Text: String);
begin
  if frmFiltroPgrc.dbcbmodelo_est.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(frmFiltroPgrc.dbcbmodelo_est.Items.Objects
      [frmFiltroPgrc.dbcbmodelo_est.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblSetor2SetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_SETOR)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.tblGleba2SetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_GLEBA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.tblBancosSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_BANCOS)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.tblQuadraSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_QUADRA)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.tblMovEstCodSetText(Sender: TField; const Text: String);
begin
  if frmFiltroPgrc.dbCbItemsMat.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(frmFiltroPgrc.dbCbItemsMat.Items.Objects
      [frmFiltroPgrc.dbCbItemsMat.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblVendasProdSetText(Sender: TField; const Text: String);
begin
  if frmFiltroPgrc.dbcbprodutos.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(frmFiltroPgrc.dbcbprodutos.Items.Objects
      [frmFiltroPgrc.dbcbprodutos.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.tblFirmaSetText(Sender: TField; const Text: String);
begin
  if frmFiltroPgrc.dbcbfirmas.Items.IndexOf(Text) <> -1 then
    (Sender as TStringField).value :=
      TObjDoc(frmFiltroPgrc.dbcbfirmas.Items.Objects
      [frmFiltroPgrc.dbcbfirmas.Items.IndexOf(Text)]).tdoc
  else
    (Sender as TStringField).value := Text;

end;

procedure TFrmpgrc.TipoProdSetText(Sender: TField; const Text: String);
var
i : integer;
begin
i := frmFiltroPgrc.dbCbTipoProd.Items.IndexOf(Text);
  if i <> -1 then
    (Sender as TField).value :=
      inttostr(TobjTipoProd(frmFiltroPgrc.dbCbTipoProd.Items.Objects
      [i]).cod)
  else
  begin
    if Text = '' then
       (Sender as TField).value := '0'
    else
       try
         strtoint(text);
        (Sender as TField).value := Text;
       except
         (Sender as TField).value := '0';
       end;

  end;
end;

procedure TFrmpgrc.ComplemSetText(Sender: TField; const Text: String);
var
i : integer;
begin
i := frmFiltroPgrc.dbCbComplemento.Items.IndexOf(Text);

  if i <> -1 then
    (Sender as TField).value :=
      inttostr(TobjTipoProd(frmFiltroPgrc.dbCbComplemento.Items.Objects
      [i]).cod)
  else
  begin
    if Text = '' then
       (Sender as TField).value := '0'
    else
       try
         strtoint(text);
        (Sender as TField).value := Text;
       except
         (Sender as TField).value := '0';
       end;

  end;


end;

procedure TFrmpgrc.CertificadoSetText(Sender: TField; const Text: String);
var
i : integer;
begin
i := frmFiltroPgrc.dbCbCertificado.Items.IndexOf(Text);
  if i <> -1 then
    (Sender as TField).value :=
      inttostr(TobjTipoProd(frmFiltroPgrc.dbCbCertificado.Items.Objects
      [i]).cod)
  else
  begin
    if Text = '' then
       (Sender as TField).value := '0'
    else
       try
         strtoint(text);
        (Sender as TField).value := Text;
       except
         (Sender as TField).value := '0';
       end;

  end;
end;


procedure TFrmpgrc.tblMovEstDEPOSITOSetText(Sender: TField; const Text: String);
begin
  if Text <> '' then
    TStringField(Sender).value := copy(Text, 1, TAM_DEPOSITO)
  else
    TStringField(Sender).value := '';
end;

procedure TFrmpgrc.DBcbModeloChange(Sender: TObject);
var
  i: integer;
begin
  for i := 0 to DBCbServicos.Items.Count - 1 do
    begin
      if DBCbServicos.Items.Objects[i] <> nil then
        TObjDoc(DBCbServicos.Items.Objects[i]).Free;
    end;
  DBCbServicos.Items.clear;
  DBCbServicos.Text := '';
  DBCbServicos.Field.asString := '';
end;

procedure TFrmpgrc.DBCbModeloEnter(Sender: TObject);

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

procedure TFrmpgrc.DBCbServicosEnter(Sender: TObject);
var
  OBJguarde: TObjDoc;
  tnum: string;

begin
  with Sender as TDBComboBox do
    begin
      if (Items.Count > 0) and (Items.Objects[0] <> nil) and
        (Dmadofinan.oDetalheCentro.Otable.FieldbyName('NUM_MOD')
        .asString = TObjDoc(Items.Objects[0]).tnum) then
        exit
      else
        Items.clear;
    end;
  tnum := Dmadofinan.oDetalheCentro.Otable.FieldbyName('NUM_MOD').asString;
  // tnum := TobjDoc(frmfiltropgrc.dbCbModelo.Items.Objects[frmfiltropgrc.dbCbModelo.ItemIndex]).tDoc;
  with Sender as TDBComboBox do
    begin
      if (Items.Count > 0) and (Items.Objects[0] <> nil) and
        (tnum = TObjDoc(Items.Objects[0]).tnum) then
        exit
      else
        Items.clear;
    end;

  with Sender as TDBComboBox do
    begin
      Dmadofinan.QrServicoModelo.Filter := 'NUM = ''' + tnum + '''';
      Dmadofinan.QrServicoModelo.Filtered := true;
      with Dmadofinan.QrServicoModelo do
        begin
          while not eof do
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tnum := tnum;
              // dmAdoFinan.oDetalheCentro.otable.FieldbyName('NUM_MOD').asString;
              OBJguarde.tdoc := FieldbyName('CodServ').asString;
              Items.AddObject(FieldbyName('DescServ').asString, OBJguarde);
              next;
            end;
        end;
      Dmadofinan.QrServicoModelo.Filtered := False;
    end;

end;

procedure TFrmpgrc.DBCBSetoresChange(Sender: TObject);
begin
  DBCBGlebas.clear;
  DBCBGlebas.Text := '';
  DBCBGlebas.Field.asString := '';

  DBCBQuadras.Items.clear;
  DBCBQuadras.Text := '';
  DBCBQuadras.Field.asString := '';
end;

procedure TFrmpgrc.DBCBGlebasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(frmFiltroPgrc.dbcbsetores,
    copy(frmFiltroPgrc.dbcbsetores.Text, 1, TAM_SETOR)) = -1 then
    exit;
  PreenchaServer_CbCentro(TCustomComboBox(Sender),
    TObjDoc(frmFiltroPgrc.dbcbsetores.Items.Objects
    [frmFiltroPgrc.dbcbsetores.ItemIndex]).tdoc);
end;

procedure TFrmpgrc.DBCBGlebasChange(Sender: TObject);
begin
  DBCBQuadras.Items.clear;
  DBCBQuadras.Text := '';
  // DBCBQuadras.Field.asString := '';
end;

procedure TFrmpgrc.DBCBQuadrasEnter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(DBCBGlebas, copy(DBCBGlebas.Text, 1, TAM_GLEBA)) = -1 then
    exit;
  PreenchaServer_CbQuadra(TCustomComboBox(Sender),
    TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tdoc);

end;

// Movest
procedure TFrmpgrc.DBcbModelo2Change(Sender: TObject);
begin
  DBCBServicos_Est.Items.clear;
  DBCBServicos_Est.Text := '';
  DBCBServicos_Est.Field.asString := '';
end;

procedure TFrmpgrc.DBCbServicos2Enter(Sender: TObject);
var
  OBJguarde: TObjDoc;
  tnum: string;
begin
  tnum := Dmadofinan.oDetalheEst.Otable.FieldbyName('NUM_MOD').asString;;

  // TobjDoc(frmfiltropgrc.dbCbModelo_Est.Items.Objects[frmfiltropgrc.dbCbModelo_est.ItemIndex]).tDoc;
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  // if Verifique_Cod(DBCBSetores,Copy(DBCBSetores.text,1,TAM_SETOR)) = -1  then exit;

  with Sender as TDBComboBox do
    begin
      Dmadofinan.QrServicoModelo.Filter := 'NUM = ''' + tnum + '''';
      Dmadofinan.QrServicoModelo.Filtered := true;

      with Dmadofinan.QrServicoModelo do
        begin
          while not eof do
            begin
              OBJguarde := TObjDoc.Create;
              OBJguarde.tdoc := FieldbyName('CodServ').asString;
              Items.AddObject(FieldbyName('DescServ').asString, OBJguarde);
              next;
            end;
          Dmadofinan.QrServicoModelo.Filtered := False;
          // Active := false;
        end;

    end;

end;

procedure TFrmpgrc.DBCBSetores2Change(Sender: TObject);
begin
  DBCBGlebas_est.clear;
  DBCBGlebas_est.Text := '';
  DBCBGlebas_est.Field.asString := '';

end;

procedure TFrmpgrc.DBCBGlebas2Enter(Sender: TObject);
begin
  with Sender as TDBComboBox do
    if (Items.Count > 0) then
      exit;
  if Verifique_Cod(frmFiltroPgrc.dbcbsetores_est,
    copy(frmFiltroPgrc.dbcbsetores_est.Text, 1, TAM_SETOR)) = -1 then
    exit;
  PreenchaServer_CbCentro(TCustomComboBox(Sender),
    TObjDoc(frmFiltroPgrc.dbcbsetores_est.Items.Objects
    [frmFiltroPgrc.dbcbsetores_est.ItemIndex]).tdoc);
end;

procedure TFrmpgrc.Valide_Modelo(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (frmFiltroPgrc.dbcbmodelo.Text = '') then
        exit;
      if frmFiltroPgrc.dbcbmodelo.Items.IndexOf
        (frmFiltroPgrc.dbcbmodelo.Text) = -1 then
        raise ERangeError.CreateFmt('Modelo Invalido', []);
    end;

end;

procedure TFrmpgrc.Valide_Servico(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (DBCbServicos.Text = '') then
        exit;
      if DBCbServicos.Items.IndexOf(DBCbServicos.Text) = -1 then
        raise ERangeError.CreateFmt('Servico Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_Setor(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (frmFiltroPgrc.dbcbsetores.ItemIndex <> -1) and
        (Text = TObjDoc(frmFiltroPgrc.dbcbsetores.Items.Objects
        [frmFiltroPgrc.dbcbsetores.ItemIndex]).tdoc) then
        exit;
      if Verifique_Cod(TCustomComboBox(frmFiltroPgrc.dbcbsetores), Text) = -1
      then
        raise ERangeError.CreateFmt('Setor Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_Deposito(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (DBCBDeposito.Text = '') then
        exit;

      if (DBCBDeposito.ItemIndex <> -1) and
        (Text = TObjDoc(DBCBDeposito.Items.Objects[DBCBDeposito.ItemIndex]).tdoc)
      then
        exit;
      if Verifique_Cod(TCustomComboBox(DBCBDeposito), Text) = -1 then
        raise ERangeError.CreateFmt('Deposito Invalido', []);
    end;

end;

procedure TFrmpgrc.Valide_Gleba(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (DBCBGlebas.ItemIndex <> -1) and
        (Text = TObjDoc(DBCBGlebas.Items.Objects[DBCBGlebas.ItemIndex]).tdoc)
      then
        exit;
      if Verifique_Cod(TCustomComboBox(DBCBGlebas), Text) = -1 then
        raise ERangeError.CreateFmt('Centro Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_Quadra(Sender: TField);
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


// MovEst
procedure TFrmpgrc.Valide_Modelo2(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (frmFiltroPgrc.dbcbmodelo_est.Text = '') then
        exit;
      if frmFiltroPgrc.dbcbmodelo_est.Items.IndexOf
        (frmFiltroPgrc.dbcbmodelo_est.Text) = -1 then
        raise ERangeError.CreateFmt('Modelo Invalido', []);
    end;

end;

procedure TFrmpgrc.Valide_Servico2(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (DBCBServicos_Est.Text = '') then
        exit;
      if DBCBServicos_Est.Items.IndexOf(DBCBServicos_Est.Text) = -1 then
        raise ERangeError.CreateFmt('Servico Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_Setor2(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (frmFiltroPgrc.dbcbsetores_est.ItemIndex <> -1) and
        (Text = TObjDoc(frmFiltroPgrc.dbcbsetores_est.Items.Objects
        [frmFiltroPgrc.dbcbsetores_est.ItemIndex]).tdoc) then
        exit;
      if Verifique_Cod(TCustomComboBox(frmFiltroPgrc.dbcbsetores_est), Text) = -1
      then
        raise ERangeError.CreateFmt('Setor Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_Gleba2(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (DBCBGlebas_est.ItemIndex <> -1) and
        (Text = TObjDoc(DBCBGlebas_est.Items.Objects[DBCBGlebas_est.ItemIndex])
        .tdoc) then
        exit;
      if Verifique_Cod(TCustomComboBox(DBCBGlebas_est), Text) = -1 then
        raise ERangeError.CreateFmt('Centro Invalido', []);
    end;
end;

procedure TFrmpgrc.Valide_TipoMov(Sender: TField);
begin
  with Sender as TField do
    begin
      if Text = '' then
        exit;
      if (DBCBTipo.ItemIndex = -1) then
        raise ERangeError.CreateFmt('Tipo Invalido', []);
    end;
end;

{
procedure TFrmpgrc.Valide_TipoProd(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (frmFiltroPgrc.dbCbTipoProd.Text = '') then
        exit;
      if frmFiltroPgrc.dbCbTipoProd.Items.IndexOf
        (frmFiltroPgrc.dbCbTipoProd.Text) = -1 then
        raise ERangeError.CreateFmt('Tipo Invalido', []);
    end;

end;

procedure TFrmpgrc.Valide_TipoProd(Sender: TField);
begin
  with Sender as TField do
    begin
      if (Text = '') and (frmFiltroPgrc.dbCbTipoProd.Text = '') then
        exit;
      if frmFiltroPgrc.dbCbTipoProd.Items.IndexOf
        (frmFiltroPgrc.dbCbTipoProd.Text) = -1 then
        raise ERangeError.CreateFmt('Tipo Invalido', []);
    end;

end;

 }


/// / NAVEGAÇÃO

procedure TFrmpgrc.DBGMestreEnter(Sender: TObject);
begin
  if (dsDados.DataSet <> nil) and (dsDados.DataSet.state in dsEditModes) and
    (dsDados.Name <> Dmadofinan.dsMestre.Name) then
    abort;

  (Sender as TDBGrid).color := clwhite;
  inherited;
  tbReapropria.ImageIndex := 17;

  EditeDados := EditeMestre;
  dsDados := Dmadofinan.dsMestre;

end;

procedure TFrmpgrc.DBGPAgarEnter(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and Dmadofinan.oMestre.Otable.bof)
  then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  if (dsDados.DataSet <> nil) and (dsDados.DataSet.state in dsEditModes) and
    (dsDados.Name <> Dmadofinan.dsPagar.Name) then
    abort;

  EditeDados := EditePagar;
  dsDados := Dmadofinan.dsPagar;
  (Sender as TDBGrid).color := clwhite;
end;

procedure TFrmpgrc.DBGApropEnter(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and
    Dmadofinan.oMestre.Otable.RecordSet.bof) then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  if (dsDados.DataSet <> nil) and (dsDados.DataSet.state in dsEditModes) and
    (dsDados.Name <> Dmadofinan.dsAprop.Name) then
    begin
      abort;
      exit;
    end;
  EditeDados := EditeAprop;
  dsDados := Dmadofinan.dsAprop;
  (Sender as TDBGrid).color := clwhite;
  // habilitaPaginas;
  // with dsDados.DataSet as TTable do Afterscroll := DepoisdeMudar;
end;

procedure TFrmpgrc.tsMestreEnter(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmpgrc.tsMestreExit(Sender: TObject);
begin

  (Sender as TTabSheet).HighLighted := False;
end;

procedure TFrmpgrc.tsCentrosEnter(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and
    Dmadofinan.oMestre.Otable.RecordSet.bof) then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  { if (dsDados.Dataset <> nil) and(dsDados.Dataset.State in dsEditModes)
    and (dsDados.name <> dmAdoFinan.DsCentros.name) then abort; }

  EditeDados := EditeCentro;
  dsDados := Dmadofinan.dsCentros;
  // HabilitaPaginas;
  (Sender as TTabSheet).HighLighted := true;
end;

procedure TFrmpgrc.tsCentrosExit(Sender: TObject);
var
  curcontrol: TWincontrol;
begin
  (Sender as TTabSheet).HighLighted := False;
  // SelectNext(Sender as TWincontrol,true,true);
  // HabilitaPaginas;

end;

procedure TFrmpgrc.tsEstoqueEnter(Sender: TObject);

begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and
    Dmadofinan.oMestre.Otable.RecordSet.bof) then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  dsDados := Dmadofinan.dsEst;

  EditeDados := EditeEst;

  (Sender as TTabSheet).HighLighted := true;
end;

procedure TFrmpgrc.tsEstoqueExit(Sender: TObject);
var
  // curcontrol : TWinControl;
  i: integer;
begin
  (Sender as TTabSheet).HighLighted := False;

end;

{ procedure TFrmpgrc.DepoisdeMudar(DataSet : TDataSet);
  begin
  with DataSet as TTable do
  if name = 'DMOV_APRO' then
  begin
  dmAdoFinan.FiltroCentros(DataSet);
  // HabilitaPaginas;
  end;
  end; }

{ procedure TFrmpgrc.HabilitaPaginas;
  var
  i : integer;
  begin
  if (dmAdoFinan.oDetalhe2.ListRecord.Count <> 0) and (dmAdoFinan.oDetalheCentro.ListRecord.Count = 0) and
  (dmAdoFinan.oDetalheEst.ListRecord.Count = 0) then
  begin
  tsEstoque.TabVisible := false;
  tsCentros.TabVisible := false;
  if DBGAprop.Focused then
  ToolBar2.Visible := true
  else
  ToolBar2.Visible := false;
  exit;
  end;
  if (dmAdoFinan.oDetalheCentro.ListRecord.Count <> 0) then
  tsCentros.TabVisible := true
  else
  tsCentros.TabVisible := false;

  if dmAdoFinan.tipoConta = 1 then
  begin
  if (dmAdoFinan.oDetalheEst.ListRecord.Count <> 0) then
  tsEstoque.TabVisible := true
  else
  tsEstoque.TabVisible := false;
  end;
  if (tsEstoque.TabVisible = true) or (tsCentros.TabVisible = true) then
  ToolBar2.Visible := false;
  end;


}

procedure TFrmpgrc.DBGMestreKeyPress(Sender: TObject; var Key: Char);
begin

  if (Key in [#32 .. #255]) then
    begin
      ToolButton3.Click;
    end;

end;

procedure TFrmpgrc.ActApropExecute(Sender: TObject);
begin
  tsCentros.TabVisible := true;
  pgGeral.ActivePage := tsCentros;
  EditeDados := EditeCentro;
  dsDados := Dmadofinan.dsCentros;
  ToolInserte.Click;
end;

procedure TFrmpgrc.ActApropUpdate(Sender: TObject);
begin
  (Sender as TAction).enabled := true;

end;

procedure TFrmpgrc.ActEstoqueExecute(Sender: TObject);
begin
  tsEstoque.TabVisible := true;
  pgGeral.ActivePage := tsEstoque;
  // ToolBar2.Visible := false;
  EditeDados := EditeEst;
  dsDados := Dmadofinan.dsEst;
  DBGEST.Refresh;

  // DsDados.Dataset.First;
  ToolInserte.Click;

end;

procedure TFrmpgrc.adoLinkConBeforePost(DataSet: TDataSet);
var
  tablename: string;
  str: string;
  arrayjson: TJSonArray;
  tid: integer;
begin
  tablename := 'LINKCON';
  str := '';
  if DataSet.state in [dsInsert] then
    begin
      tid := 1;

      str := 'Select MAX(ID)  from ' + tablename;
      arrayjson := GenericoPesquisaCampo(str, Dmadofinan.PATH_ESCRITOR);
      if (arrayjson.Size > 0) then
        begin
          tid := strtoint(arrayjson.Get(0).value) + 1;
        end;
      if tid <> 0 then
        with DataSet do
          FieldbyName('ID').asInteger := tid;
      str := ConstruaInclusao((DataSet as TCustomADODataSet), tablename);
    end
  else if DataSet.state in [dsEdit] then
    begin
      str := ConstruaAlteracao((DataSet as TCustomADODataSet), tablename, 'ID');
    end;
  if str <> '' then
    begin
      if not GenericoAdoEdite(str, Dmadofinan.PATH_ESCRITOR) then
        ShowMessage('Problemas na Edição da tabela:' + tablename)
    end;

end;

procedure TFrmpgrc.DesfazLinkUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    ((dsDados.DataSet.Name = 'DMOV_FIN') or (dsDados.DataSet.Name = 'DMOV_APRO')
    ) and (dsDados.DataSet.state in [dsBrowse]) and (not EditeDados.Focused)
  then
    begin
      (Sender as TAction).enabled := true
    end
  else
    (Sender as TAction).enabled := False;

end;

procedure TFrmpgrc.DesfazLinkExecute(Sender: TObject);
begin
  with Dmadofinan do
    begin
      if ((dsDados.DataSet.Name = 'DMOV_FIN') or
        (dsDados.DataSet.Name = 'DMOV_APRO')) then
        begin
          DesfazVinculoPGRC(dsDados.DataSet);
          TFinancFiltro.FiltrosDetalhes(oMestre.Otable);
          exit;
        end
      else if (dsDados.DataSet.Name = 'DCTACENTR') or
        (dsDados.DataSet.Name = 'DMOVEST') or (dsDados.DataSet.Name = 'DVENDAS')
      then
        begin
          DesfazVinculoCentros(dsDados.DataSet);
          TFinancFiltro.FiltroCentros(oMestre.Otable);
          exit;
        end;
    end;
end;

procedure TFrmpgrc.tscontabEnter(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and
    Dmadofinan.oMestre.Otable.RecordSet.bof) then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  dsDados := Dmadofinan.dsAprop;
  EditeDados := EditeAprop;

  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmpgrc.tscontabExit(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := False;
end;

procedure TFrmpgrc.tsVendasEnter(Sender: TObject);
begin
  if (Dmadofinan.oMestre.Otable.RecordSet.eof and
    Dmadofinan.oMestre.Otable.RecordSet.bof) then
    begin
      SelectNext(Sender as TWincontrol, true, true);
      exit;
    end;

  dsDados := Dmadofinan.dsVendas;
  EditeDados := EditeVendas;

  (Sender as TTabSheet).HighLighted := true;

end;

procedure TFrmpgrc.tsVendasExit(Sender: TObject);
begin
  (Sender as TTabSheet).HighLighted := False;

end;

procedure TFrmpgrc.RefazLinkUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    ((dsDados.DataSet.Name = 'DMOV_FIN') or (dsDados.DataSet.Name = 'DMOV_APRO')
    ) and (dsDados.DataSet.state in [dsBrowse]) and (not EditeDados.Focused)
  then
    begin
      (Sender as TAction).enabled := true
    end
  else
    (Sender as TAction).enabled := False;
end;

procedure TFrmpgrc.RefazLinkExecute(Sender: TObject);
var
  tvlrmax: double;
  tdoc, temissor, ttitular: string;
  tdata: TdateTime;
  PesqFiltro: TAdoFiltroEspecial;
  ListaReg: TList;
  tbefore: TDATASetNotifyEvent;
  i: integer;
begin
  // dados para a pesquisa
  // filtro pelo valor ->
  // refazer toda esta rotina
  { tvlrMax  :=  dmAdoFinan.oMestre.oTable.FieldByName('VALOR').asFloat;
    tdoc     :=  dmAdoFinan.oMestre.oTable.FieldByName('DOC_FISC').asString;
    temissor := dmAdoFinan.oMestre.oTable.FieldByName('EMISSOR').asString;
    tdata    := dmAdoFinan.oMestre.oTable.FieldByName('DATA_EMI').asDAteTime;
    if dmAdoFinan.tipoConta = 1 then
    ttitular := dmAdoFinan.oMestre.oTable.FieldByName('CREDITO').asString
    else
    ttitular := dmAdoFinan.oMestre.oTable.FieldByName('DEBITO').asString;

    if (DsDados.DataSet.Name = 'DMOV_FIN') then
    PesqFiltro := dmAdoFinan.oDetalhe1
    else
    if (DsDados.DataSet.Name = 'DMOV_APRO') then
    PesqFiltro := dmAdoFinan.oDetalhe2
    else
    if (DsDados.DataSet.Name = 'DCTACENTR') then
    PesqFiltro := dmAdoFinan.oDetalheCentro
    else
    if (DsDados.DataSet.Name = 'DMOVEST') then
    PesqFiltro := dmAdoFinan.oDetalheEst
    else
    if (DsDados.DataSet.Name = 'DVENDAS') then
    PesqFiltro := dmAdoFinan.oVendas
    else
    exit;
    with PesqFiltro do
    begin
    tvlrMax := tvlrMax - Campos.Total[Campos.IndexOf('VALOR')];
    end;
    ListaReg := InclusaoNoBrowse(DsDados.DataSet,
    tdoc,temissor,ttitular,tdata,tvlrmax);
    if (ListaReg.Count < 1) then exit;
    tbefore := PesqFiltro.oTable.BeforePost;
    PesqFiltro.oTable.BeforePost := nil;

    for i := 0 to ListaReg.Count - 1 do
    begin
    PesqFiltro.ListRecord.Add(ListaReg[i]);
    PesqFiltro.oTable.GotoNreg(LongInt(ListaReg[i]));
    PesqFiltro.oTable.edit;
    if ((DsDados.DataSet as TTable).Name = 'DCTACENTR') then
    PesqFiltro.oTable.FieldByName('MOV_ID').asInteger := dmAdoFinan.oMestre.oTable.FieldbyName('Mov_ID').asInteger
    else
    PesqFiltro.oTable.FieldByName('OUTRO_ID').asInteger := dmAdoFinan.oMestre.oTable.FieldbyName('Mov_ID').asInteger;
    PesqFiltro.oTable.POst;
    IndFuncaoSoma(PesqFiltro.Campos,'VALOR',PesqFiltro.oTable.FieldByName('VALOR').asFloat,true,true);
    end;
    PesqFiltro.oTable.BeforePost := tbefore;
    PesqFiltro.DbGrid.Refresh;
    PesqFiltro.ColocaTotal;
  }

end;

function TFrmpgrc.InclusaoNoBrowse(DataSet: TDataSet;
  tdoc, temissor, ttitular: string; tdata: TdateTime; tvalor: double): TList;

  procedure PegDet1(var oFiltro: TAdoFiltroEspecial;
    tdoc, temissor, ttitular: string; tdata: TdateTime; tvalor: double);
  var
    ano, mes, dia: word;
    final: TdateTime;
  begin
    // financeiro  rever nov/2012
    { decodedate(tdata,ano,mes,dia);
      final := encodeDate(ano,mes+5,dia);
      with oFiltro do
      begin
      oTable.Name := 'TabProvdet1';
      oTable.DatabaseName := dmAdoFinan.tblmov_fin.DataBaseName; // dmAdoFinan.dsTrabCad.DataSet));
      oTable.TableName := dmAdoFinan.tblmov_fin.TableName;
      oTable.IndexDefs.Assign(dmAdoFinan.tblmov_fin.IndexDefs);
      oTable.FieldDefs.Assign(dmAdoFinan.tblmov_fin.FieldDefs);
      oTable.IndexFiles.Assign(dmAdoFinan.tblmov_fin.IndexFiles);
      ListRecord.Clear;
      normal := false;
      end;

      with dmAdoFinan.tblmov_fin do
      begin
      if active = false then active := true;
      indexName := 'IFIN1';
      INdexDefs.Update;
      SetKey;
      FieldbyName('DATA').asDateTime := Trunc(tdata);
      gotonearest;
      while not(Eof = true) and ( trunc(FieldbyName('DATA').asDateTime) >= trunc(tdata)) and
      ( trunc(FieldbyName('DATA').asDateTime) <= final)   do
      begin
      if  not (fieldbyName('OUTRO_ID').isNull or (fieldbyName('OUTRO_ID').asInteger = 0) ) then
      begin
      next;
      continue;
      end;

      if fieldbyName('VALOR').isNull then
      begin
      next;
      continue;
      end;
      if (fieldbyName('VALOR').asFloat > tvalor) then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 1) and  (fieldbyName('TIPO').asString = 'R') then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 2) and  (fieldbyName('TIPO').asString = 'P') then
      begin
      next;
      continue;
      end;

      if (dmAdoFinan.TipoConta = 1) and  (fieldbyName('DEBITO').asString <> ttitular) then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 2) and  (fieldbyName('CREDITO').asString <> ttitular) then
      begin
      next;
      continue;
      end;
      if  (fieldbyName('DOC_FISC').asString <> tdoc) then
      begin
      next;
      continue;
      end;
      oFiltro.ListRecord.Add(pointer(recno));
      next;
      end;
      end; }
  end;

  procedure PegDet2(var oFiltro: TAdoFiltroEspecial;
    tdoc, temissor, ttitular: string; tdata: TdateTime; tvalor: double);
  var
    ano, mes, dia: word;
    final: TdateTime;
  begin
    // financeiro  rever nov/2012
    { decodedate(tdata,ano,mes,dia);
      final := encodeDate(ano,mes+5,dia);
      with oFiltro do
      begin
      oTable.Name := 'TabProvdet2';
      oTable.DatabaseName := dmAdoFinan.tblMov_Aprop.DataBaseName; // dmAdoFinan.dsTrabCad.DataSet));
      oTable.TableName := dmAdoFinan.tblMov_Aprop.TableName;
      oTable.IndexDefs.Assign(dmAdoFinan.tblMov_Aprop.IndexDefs);
      oTable.FieldDefs.Assign(dmAdoFinan.tblMov_Aprop.FieldDefs);
      oTable.IndexFiles.Assign(dmAdoFinan.tblMov_Aprop.IndexFiles);
      ListRecord.Clear;
      normal := false;
      end;

      with dmAdoFinan.tblMov_Aprop do
      begin
      if active = false then active := true;
      indexName := 'IAPRO1';
      INdexDefs.Update;
      SetKey;
      FieldbyName('DATA').asDateTime := Trunc(tdata);
      gotonearest;
      while not(Eof = true) and ( trunc(FieldbyName('DATA').asDateTime) = trunc(tdata))
      do
      begin
      if  not (fieldbyName('OUTRO_ID').isNull or (fieldbyName('OUTRO_ID').asInteger = 0) ) then
      begin
      next;
      continue;
      end;

      if fieldbyName('VALOR').isNull then
      begin
      next;
      continue;
      end;
      if (fieldbyName('VALOR').asFloat > tvalor) then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 1) and  (fieldbyName('DEBITO').asString = '') then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 2) and  (fieldbyName('CREDITO').asString = '') then
      begin
      next;
      continue;
      end;
      if  (fieldbyName('DOC_FISC').asString <> tdoc) then
      begin
      next;
      continue;
      end;
      oFiltro.ListRecord.Add(pointer(recno));
      next;
      end;
      end; }
  end;

  procedure PegCtaCentro(var oFiltro: TAdoFiltroEspecial;
    tdoc, temissor, ttitular: string; tdata: TdateTime; tvalor: double);
  var
    ano, mes, dia: word;
    campo: TField;
    final: TdateTime;
  begin
    // refazer nov/2012
    // financeiro
    { decodedate(tdata,ano,mes,dia);
      final := encodeDate(ano,mes+5,dia);
      with oFiltro do
      begin
      oTable.Name := 'TabProvdetc';
      oTable.DatabaseName := dmAdoFinan.oDetalheCentro.otable.DataBaseName; // dmAdoFinan.dsTrabCad.DataSet));
      oTable.TableName := dmAdoFinan.oDetalheCentro.otable.TableName;
      oTable.IndexDefs.Assign(dmAdoFinan.oDetalheCentro.otable.IndexDefs);
      oTable.FieldDefs.Assign(dmAdoFinan.oDetalheCentro.otable.FieldDefs);
      oTable.IndexFiles.Assign(dmAdoFinan.oDetalheCentro.otable.IndexFiles);
      ListRecord.Clear;
      normal := true;
      otable.Active := true;
      campo := otable.FindField('NUM_MOD');
      if campo <> nil then
      begin
      campo.OnGetText := frmfiltropgrc.tblModeloCodGetText;
      campo.DisplayWidth := 15;
      end;
      campo := otable.FindField('CODSER');
      if campo <> nil then
      begin
      campo.OnGetText := frmfiltropgrc.tblServicoCodSerGetText;
      campo.DisplayWidth := 20;
      // campo.onSetText := nil;
      //campo.DataSize := 20;
      end;


      campo := otable.FindField('ICODSER');
      if campo <> nil then
      begin

      //  campo.OnSetText := tblServicoTpMovSetText;
      campo.OnGetText := frmfiltropgrc.tblServicoTpMovGetText;
      end;

      oTable.active := false;
      normal := false;
      end;

      with dmTRab.tblCTACentro do
      begin
      if active = false then active := true;
      indexName := 'ICTAC2';
      INdexDefs.Update;
      SetKey;
      FieldbyName('DATA').asDateTime := Trunc(tdata);
      gotonearest;
      while not(Eof = true) and ( trunc(FieldbyName('DATA').asDateTime) = trunc(tdata))
      do
      begin
      if  not (fieldbyName('MOV_ID').isNull or (fieldbyName('MOV_ID').asInteger = 0) ) then
      begin
      next;
      continue;
      end;

      if fieldbyName('VALOR').isNull then
      begin
      next;
      continue;
      end;
      if (fieldbyName('VALOR').asFloat > tvalor) then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 1) and  (fieldbyName('DBCR').asString = 'C') then
      begin
      next;
      continue;
      end;
      if (dmAdoFinan.TipoConta = 2) and  (fieldbyName('DBCR').asString = 'D') then
      begin
      next;
      continue;
      end;
      if  (fieldbyName('DOC').asString <> tdoc) then
      begin
      next;
      continue;
      end;
      oFiltro.ListRecord.Add(pointer(recno));
      next;
      end;
      end; }
  end;

var
  Bmark: TBookMark;
  oFiltro: TAdoFiltroEspecial;
  i: integer;
  tret: Boolean;
  onovoDados: TListaNovos;
begin
  { result := Tlist.Create;
    with Dataset  do
    begin
    DisableControls;
    BMark := GetBookMark;
    end;
    oFiltro := TAdoFiltroEspecial.Create(self);
    if (DsDados.DataSet.Name = 'DMOV_FIN') then
    PegDet1(oFiltro,tdoc,temissor,ttitular,tdata,tvalor)
    else
    if (DsDados.DataSet.Name = 'DMOV_APRO') then
    PegDet2(oFiltro,tdoc,temissor,ttitular,tdata,tvalor)
    else
    if (DsDados.DataSet.Name = 'DCTACENTR') then
    PegCtaCentro(oFiltro,tdoc,temissor,ttitular,tdata,tvalor)
    else

    exit;

    if oFiltro.ListRecord.count > 0 then
    begin
    onovoDados := TListaNovos.Create(self);
    onovoDados.cabecalhos.add('Listagem Lançamentos');
    if ((DsDados.DataSet as TTable).Name = 'DMOV_FIN') then
    begin
    onovoDados.cabecalhos.add('Data');
    onovoDados.cabecalhos.add('Valor');
    onovoDados.cabecalhos.add('Bco');
    onovoDados.cabecalhos.add('Fornecedor');
    onovoDados.campos.Add('DATA');
    onovoDados.campos.Add('VALOR');
    if dmAdoFinan.TipoConta = 1 then
    onovoDados.campos.Add('CREDITO')
    else
    onovoDados.campos.Add('DEBITO');

    if dmAdoFinan.TipoConta = 1 then
    onovoDados.campos.Add('DEBITO')
    else
    onovoDados.campos.Add('CREDITO');
    onovoDados.campos.Add('Historico');


    end
    else
    if (DsDados.DataSet.Name = 'DMOV_APRO') then
    begin
    onovoDados.cabecalhos.add('Data');
    onovoDados.cabecalhos.add('Valor');
    onovoDados.cabecalhos.add('Centro de Resultado');
    onovoDados.cabecalhos.add('Historico');
    onovoDados.campos.Add('DATA');
    onovoDados.campos.Add('VALOR');
    if dmAdoFinan.TipoConta = 1 then
    onovoDados.campos.Add('DEBITO')
    else
    onovoDados.campos.Add('CREDITO');
    onovoDados.campos.Add('HIST');
    end
    else
    if (DsDados.DataSet.Name = 'DCTACENTR') then
    begin

    onovoDados.cabecalhos.add('Data');
    onovoDados.cabecalhos.add('Valor');
    onovoDados.cabecalhos.add('Modelo');
    onovoDados.cabecalhos.add('Servico');
    onovoDados.cabecalhos.add('Setor');
    onovoDados.cabecalhos.add('GLeba');

    onovoDados.campos.Add('DATA');
    onovoDados.campos.Add('VALOR');
    onovoDados.campos.Add('NUM_MOD');
    onovoDados.campos.Add('CODSER');
    onovoDados.campos.Add('SETOR');
    onovoDados.campos.Add('GLEBA');
    end;

    result := onovodados.PegDadoFiltro(oFiltro);
    onovoDados.Destroy;
    end
    else
    ShowMessage('Pesquisa Vazia');
    with Dataset do
    begin
    EnableControls;
    GotoBookMark(BMark);
    FreeBookMark(BMark);
    end;
    oFiltro.Destroy;
  }
end;

procedure TFrmpgrc.ImprimeExecute(Sender: TObject);

var
  oImprime: TObjImprime;
begin
  if dsDados.DataSet.Name <> 'MMOV_PGRC' then
    exit;
  oImprime := TObjImprime.Create;
{$IFDEF MLSA}
  oImprime.empresa := dmadofinan.UD_NOMEFIRMA;//'M.Libanio Agric. S.A.';
{$ELSE}
  oImprime.empresa := 'Fazendas Reunidas Vale do Juliana';
{$ENDIF}

  // dtData1.Date := UltimodiaMes(Date); //EncodeDate(Ano,Mes,Dia);

  oImprime.Cabecalho := 'Listagem NFs pela Emissão';
  oImprime.DBGrid := Dmadofinan.oMestre.DBGrid;
  oImprime.TotalImp := Dmadofinan.oMestre.Campos.Total
    [Dmadofinan.oMestre.Campos.IndexOf('VALOR')];

  oImprime.ImprimeDBGrid;
  oImprime.Destroy;

end;

procedure TFrmpgrc.ImprimeUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.Name = 'MMOV_PGRC') and
    (dsDados.DataSet.state in [dsBrowse]) and (not EditeDados.Focused) then
    begin
      (Sender as TAction).enabled := true
    end
  else
    (Sender as TAction).enabled := False;
end;

procedure TFrmpgrc.NovoApropriaUpdate(Sender: TObject);
  function POdeApropiar(tvalor: double): Boolean;
  var
    Total, totcentro, totaprop, totcompare, totestoque: double;
  begin
    result := False;
    if (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC')
      .asString = 'SIST_RURAL') or
      (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC').asString = 'SIST_RESC')
    then
      exit;

    if (Dmadofinan.oDetalheCentro.Otable.RecordSet.eof) then
      exit;
    Total := Dmadofinan.oMestre.Otable.FieldbyName('VALOR').asFloat;
    if Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text <> ''
    then
      totcentro := checkstrtofloat
        (Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text)
    else
      exit;

    if (Dmadofinan.TipoConta = 1) and
      (Dmadofinan.oDetalheEst.sbTotal.Panels.Items[valor_Est].Text <> '') then
      totestoque := checkstrtofloat(Dmadofinan.oDetalheEst.sbTotal.Panels.Items
        [valor_Est].Text)
    else
      totestoque := 0;

    if Dmadofinan.oDetalhe2.sbTotal.Panels.Items[VALOR_det2].Text <> '' then
      totaprop := checkstrtofloat(Dmadofinan.oDetalhe2.sbTotal.Panels.Items
        [VALOR_det2].Text)
    else
      totaprop := 0;
    totcompare := (totcentro + totestoque);
    if (Total < totcompare) then
      exit;

    if (Total <= totcompare) and (totcompare < (totaprop + tvalor)) then
      exit;

    result := true;
  end;

begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.Name = 'DCTACENTR') and
    (dsDados.DataSet.state in [dsBrowse]) and
    not((dsDados.DataSet as TADODataSet).RecordSet.eof and
    (dsDados.DataSet as TADODataSet).bof) and (not EditeDados.Focused) and
    DBGCentros.Focused and (not dsDados.DataSet.FieldbyName('SETOR').IsNull) and
    (not dsDados.DataSet.FieldbyName('NUM_MOD').IsNull) and
    (not dsDados.DataSet.FieldbyName('ICODSER').IsNull) and
    POdeApropiar(dsDados.DataSet.FieldbyName('VALOR').value) then
    begin
      (Sender as TAction).enabled := true
    end
  else
    (Sender as TAction).enabled := False;
  // (Sender as TAction).enabled := true;

end;

procedure TFrmpgrc.NovoApropriaExecute(Sender: TObject);
  function OpcoesApropiar(oAprop: TObjAprop): Boolean;
  var
    icodser: integer;

  begin
    result := true;
    // Verifica se existe um numconta Valido
    adoLinkCon := DevolveQuery('SELECT * FROM linkCon WHERE (SETOR = ''' +
      oAprop.Setor + ''') ' + ' AND (NUM_MOD = ''' + oAprop.num_mod + ''') ' +
      ' AND (CODSER = ''' + oAprop.codser + ''') ' + ' AND (ICODSER = ' +
      inttostr(oAprop.icodser) +
      ') ORDER BY SETOR,NUM_MOD,CODSER,ICODSER,CENTRO,NUMCONTA ',
      Dmadofinan.PATH_ESCRITOR, '', adoLinkCon);

    { with tblLocalLinkCon do begin
      if active = false then    active := true;
      if indexname <> 'ILINK3' then
      begin
      indexname := 'ILINK3';
      IndexDefs.Update;
      end;

      setkey;
      FieldbyName('SETOR').asString := oAprop.setor;
      FieldbyName('NUM_MOD').asString := oAProp.num_mod;
      FieldbyName('CODSER').asString := oAprop.codser;
      FieldbyName('ICODSER').asInteger := oAprop.icodser;
      gotonearest; }
    with adoLinkCon do
      begin
        First;
        while not eof do
          begin
            if FieldbyName('NUMCONTA').IsNull then
              begin
                next;
                continue;
              end;
            if (oAprop.centro = FieldbyName('CENTRO').asString) or
              (FieldbyName('CENTRO').asString = '') or (oAprop.centro = '') then
              begin
                if oAprop.VerifiqueNum.IndexOf(FieldbyName('NUMCONTA').asString)
                  <> -1 then
                  begin
                    next;
                    continue;
                  end;
                oAprop.VerifiqueNum.Add(FieldbyName('NUMCONTA').asString);
              end;
            next;
          end;
      end;
  end;

var
  Form: TForm;
  Inicio: TPoint;
  tnumconta, tasterisco: string;
  checkCentro: TCheckBox;
  oAprop: TObjAprop;
begin
  oAprop := TObjAprop.Create;
  oAprop.VerifiqueNum := TSTringList.Create;
  oAprop.Setor := dsDados.DataSet.FieldbyName('SETOR').asString;
  oAprop.centro := dsDados.DataSet.FieldbyName('GLEBA').asString;
  oAprop.num_mod := dsDados.DataSet.FieldbyName('NUM_MOD').asString;
  oAprop.codser := dsDados.DataSet.FieldbyName('CODSER').asString;
  oAprop.icodser := dsDados.DataSet.FieldbyName('ICODSER').asInteger;
  oAprop.Valor := dsDados.DataSet.FieldbyName('VALOR').asFloat;
  oAprop.data := dsDados.DataSet.FieldbyName('Data').asDateTime;
  oAprop.Historico := dsDados.DataSet.FieldbyName('HIST').asString;
  OpcoesApropiar(oAprop);
  ExecuteNova(oAprop);
  oAprop.VerifiqueNum.Free;
  oAprop.Free;

end;

procedure TFrmpgrc.ReaPropriaUpdate(Sender: TObject);
  Function PodeApropriarEspecifico: Boolean;
  var
    ind, indap, j, i: integer;
    // VerifiqueNum : TStrings;
    oAprop: TObjAprop;
    Bmark: TBookMark;
    Ponteiro: integer;
    totcentro, totestoque, totaprop, totcompare: double;
    tasterisco, tnumconta: String;
    maisdeumaConta: Boolean;
    tcentro: string;
  begin
    result := False;
    if (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC')
      .asString = 'SIST_RURAL') or
      (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC').asString = 'SIST_RESC')
    then
      exit;
    if Dmadofinan.oDetalheCentro.Otable.RecordSet.eof then
      exit;

    if Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text <> ''
    then
      totcentro := checkstrtofloat
        (Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text)
    else
      exit;

    if (Dmadofinan.TipoConta = 1) and
      (Dmadofinan.oDetalheEst.sbTotal.Panels.Items[valor_Est].Text <> '') then
      totestoque := checkstrtofloat(Dmadofinan.oDetalheEst.sbTotal.Panels.Items
        [valor_Est].Text)
    else
      totestoque := 0;

    if Dmadofinan.oDetalhe2.sbTotal.Panels.Items[VALOR_det2].Text <> '' then
      totaprop := checkstrtofloat(Dmadofinan.oDetalhe2.sbTotal.Panels.Items
        [VALOR_det2].Text)
    else
      totaprop := 0;

    totcompare := (totcentro + totestoque);
    if (Dmadofinan.oMestre.Otable.FieldbyName('VALOR').asFloat < totcompare)
    then
      exit;

    result := true;
  end;

begin // para testar
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.Name = 'MMOV_PGRC') then
    if (dsDados.DataSet.state in [dsBrowse]) and
      not(dsDados.DataSet.eof and dsDados.DataSet.bof) and
      (Dmadofinan.dsCentros.DataSet.state in [dsBrowse]) and
      not((Dmadofinan.dsCentros.DataSet as TADODataSet).eof and
      Dmadofinan.dsCentros.DataSet.bof) then
      if (not EditeDados.Focused) and DBGMestre.Focused then
        if PodeApropriarEspecifico then
          begin
            (Sender as TAction).enabled := true
          end
        else
          (Sender as TAction).enabled := False;
  (Sender as TAction).enabled := true;

end;

procedure TFrmpgrc.ReaPropriaExecute(Sender: TObject);
  function PodeApropiarGeral: Boolean;
  var
    ind, indap, j, i: integer;
    // VerifiqueNum : TStrings;
    oAprop: TObjAprop;
    Bmark: TBookMark;
    Ponteiro: integer;
    totcentro, totestoque, totaprop, totcompare: double;
    tasterisco, tnumconta: String;
    maisdeumaConta: Boolean;
    tcentro: string;
  begin
    result := False;
    if (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC')
      .asString = 'SIST_RURAL') or
      (Dmadofinan.oMestre.Otable.FieldbyName('DOC_FISC').asString = 'SIST_RESC')
    then
      exit;
    if Dmadofinan.oDetalheCentro.Otable.RecordSet.eof then
      exit;

    if Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text <> ''
    then
      totcentro := checkstrtofloat
        (Dmadofinan.oDetalheCentro.sbTotal.Panels.Items[valor_centro].Text)
    else
      exit;

    if (Dmadofinan.TipoConta = 1) and
      (Dmadofinan.oDetalheEst.sbTotal.Panels.Items[valor_Est].Text <> '') then
      totestoque := checkstrtofloat(Dmadofinan.oDetalheEst.sbTotal.Panels.Items
        [valor_Est].Text)
    else
      totestoque := 0;

    if Dmadofinan.oDetalhe2.sbTotal.Panels.Items[VALOR_det2].Text <> '' then
      totaprop := checkstrtofloat(Dmadofinan.oDetalhe2.sbTotal.Panels.Items
        [VALOR_det2].Text)
    else
      totaprop := 0;

    totcompare := (totcentro + totestoque);
    if (Dmadofinan.oMestre.Otable.FieldbyName('VALOR').asFloat < totcompare)
    then
      exit;

    // VerifiqueNum := TStringList.Create;
    result := true;
    { with tblLocalLinkCon do begin
      if active = false then    active := true;
      if indexname <> 'ILINK3' then
      begin
      indexname := 'ILINK3';
      IndexDefs.Update;
      end;
      end;
    }

    for ind := 0 to oListaAprop.Count - 1 do
      begin
        if oListaAprop.Objects[ind] <> nil then
          begin
            if (TObjAprop(oListaAprop.Objects[ind]).VerifiqueNum <> nil) then
              TObjAprop(oListaAprop.Objects[ind]).VerifiqueNum.Free;
            TObjAprop(oListaAprop.Objects[ind]).Free;
          end;
      end;
    oListaAprop.clear;
    with Dmadofinan.oDetalheCentro.Otable do
      begin
        Bmark := GetBookMark;
        disableControls;
        First;
        while not eof do
          begin
            // Verifica se existe alguma numvalido para os lançamentos gerenciais
            tcentro := '';
            if Dmadofinan.oDetalheCentro.Otable.FieldbyName('GLEBA').asString <> ''
            then
              begin
                adoLinkCon :=
                  DevolveQuery('SELECT * FROM linkCon WHERE (SETOR = ''' +
                  Dmadofinan.oDetalheCentro.Otable.FieldbyName('SETOR').asString
                  + ''') ' + ' AND (NUM_MOD = ''' +
                  complete(trim(Dmadofinan.oDetalheCentro.Otable.FieldbyName
                  ('NUM_MOD').asString), 2) + ''') ' + ' AND (CODSER = ''' +
                  Dmadofinan.oDetalheCentro.Otable.FieldbyName('CODSER')
                  .asString + ''') ' + ' AND (CENTRO = ''' +
                  Dmadofinan.oDetalheCentro.Otable.FieldbyName('GLEBA').asString
                  + ''') ' + ' AND (ICODSER = ' +
                  inttostr(Dmadofinan.oDetalheCentro.Otable.FieldbyName
                  ('ICODSER').asInteger) +
                  ') ORDER BY SETOR,NUM_MOD,CODSER,ICODSER,CENTRO,NUMCONTA ',
                  Dmadofinan.PATH_ESCRITOR, 'ILINK3', adoLinkCon);
                adoLinkCon.First;
                if not(adoLinkCon.RecordSet.eof) then
                  begin
                    if adoLinkCon.FieldbyName('NUMCONTA').IsNull then
                      ShowMessage('Numconta nulo para Conta Setor' +
                        adoLinkCon.FieldbyName('SETOR').asString + ' Centro' +
                        adoLinkCon.FieldbyName('CENTRO').asString);
                    tcentro := Dmadofinan.oDetalheCentro.Otable.FieldbyName
                      ('GLEBA').asString
                  end
              end;
            // só entrará na lista o tcentro que relaciona uma conta específica
            indap := oListaAprop.IndexOf(FieldbyName('SETOR').asString +
              FieldbyName('NUM_MOD').asString + FieldbyName('CODSER').asString +
              inttostr(FieldbyName('ICODSER').asInteger) + tcentro);
            if indap = -1 then
              begin
                oAprop := TObjAprop.Create;
                oAprop.VerifiqueNum := TSTringList.Create;
                oAprop.Setor := FieldbyName('SETOR').asString;
                oAprop.centro := tcentro;
                oAprop.num_mod := FieldbyName('NUM_MOD').asString;
                oAprop.codser := FieldbyName('CODSER').asString;
                oAprop.icodser := FieldbyName('ICODSER').asInteger;
                // oAprop.desc2 :=      Ache_Desc2(FieldbyName('NUMCONTA').asString);
                oAprop.Valor := FieldbyName('VALOR').asFloat;
                oAprop.data := FieldbyName('DATA').asDateTime;
                oAprop.Historico := trim(FieldbyName('Historico').asString);
                oListaAprop.AddObject(FieldbyName('SETOR').asString +
                  FieldbyName('NUM_MOD').asString + FieldbyName('CODSER')
                  .asString + inttostr(FieldbyName('ICODSER').asInteger) +
                  tcentro, oAprop);
                indap := oListaAprop.Count - 1;
              end
            else
              begin
                oAprop.Valor := oAprop.Valor + FieldbyName('VALOR').asFloat;
                oAprop.Historico := oAprop.Historico + ' // ' +
                  trim(FieldbyName('Historico').asString);
              end;
            result := False;
            adoLinkCon := DevolveQuery('SELECT * FROM linkCon WHERE (SETOR = '''
              + Dmadofinan.oDetalheCentro.Otable.FieldbyName('SETOR').asString +
              ''') ' + ' AND (NUM_MOD = ''' +
              complete(trim(Dmadofinan.oDetalheCentro.Otable.FieldbyName
              ('NUM_MOD').asString), 2) + ''') ' + ' AND (CODSER = ''' +
              Dmadofinan.oDetalheCentro.Otable.FieldbyName('CODSER').asString +
              ''') ' + ' AND (ICODSER = ' +
              inttostr(Dmadofinan.oDetalheCentro.Otable.FieldbyName('ICODSER')
              .asInteger) + ') ORDER BY SETOR,NUM_MOD,CODSER,ICODSER,NUMCONTA ',
              Dmadofinan.PATH_ESCRITOR, 'ILINK3', adoLinkCon);

            // maisdeumaconta := false;
            with adoLinkCon do
              begin
                First;
                while not eof do
                  begin
                    if FieldbyName('NUMCONTA').IsNull then
                      begin
                        next;
                        continue;
                      end;
                    if (FieldbyName('CENTRO').asString = '') or
                      (Dmadofinan.oDetalheCentro.Otable.FieldbyName('GLEBA')
                      .asString = '') or
                      (Dmadofinan.oDetalheCentro.Otable.FieldbyName('GLEBA')
                      .asString = FieldbyName('CENTRO').asString) then
                      begin
                        result := true;
                        ind := oAprop.VerifiqueNum.IndexOf
                          (FieldbyName('NUMCONTA').asString);
                        if ind = -1 then
                          begin
                            oAprop.VerifiqueNum.Add(FieldbyName('NUMCONTA')
                              .asString);
                          end
                      end;
                    next;
                  end;
              end;
            // if not result then continue;
            next;
          end;
        GotoBookMark(Bmark);
        // GotoNreg(LongInt(dmAdoFinan.oDetalheCentro.ListRecord[Ponteiro]));
        /// dmAdoFinan.oDetalheCentro.PointRecord := Ponteiro;
        FreeBookMark(Bmark);
        EnableControls;
      end;
    // Pode ser um Novo

    if oListaAprop.Count < 1 then
      begin
        result := False;
        exit;
      end;

    { if dmAdoFinan.oDetalhe2.ListRecord.Count < 1 then exit;
      if dmAdoFinan.oDetalhe2.sbTotal.Panels.Items[VALOR_det2].Text <> dmAdoFinan.oDetalheCentro.sbTotal.Panels.Items[VALOR_Centro].Text then
      exit; }

    with Dmadofinan.oDetalhe2.Otable do
      begin
        Bmark := GetBookMark;
        disableControls;
        First;
        while not eof and result do
          begin
            if Dmadofinan.TipoConta = 1 then
              begin
                if copy(Dmadofinan.oMestre.Otable.FieldbyName('CREDITO')
                  .asString, 1, 1) = '*' then
                  tnumconta := Ache_Emissor(copy(FieldbyName('DEBITO').asString,
                    2, length(FieldbyName('DEBITO').asString) - 1))
                else
                  tnumconta := Ache_Emissor(FieldbyName('DEBITO').asString);
              end
            else
              begin
                if copy(Dmadofinan.oMestre.Otable.FieldbyName('DEBITO')
                  .asString, 1, 1) = '*' then
                  tnumconta :=
                    Ache_Emissor(copy(FieldbyName('CREDITO').asString, 2,
                    length(FieldbyName('CREDITO').asString) - 1))
                else
                  tnumconta := Ache_Emissor(FieldbyName('CREDITO').asString);
              end;

            for ind := 0 to oListaAprop.Count - 1 do
              begin
                oAprop := TObjAprop(oListaAprop.Objects[ind]);
                if (oAprop.numconta_ap = tnumconta) then
                  begin
                    oAprop.valor_ap := oAprop.valor_ap +
                      FieldbyName('VALOR').asFloat;
                    oListaAprop.Objects[ind] := oAprop;
                    break;
                  end;
                for j := 0 to oAprop.VerifiqueNum.Count - 1 do
                  begin
                    if (oAprop.VerifiqueNum.Strings[j] = tnumconta) then
                      begin
                        oAprop.valor_ap := oAprop.valor_ap +
                          FieldbyName('VALOR').asFloat;
                        oAprop.numconta_ap := tnumconta;
                        oListaAprop.Objects[ind] := oAprop;
                        break;
                      end;
                  end;
                if (oAprop.numconta_ap = tnumconta) then
                  break;
              end;
            next;
          end;
        GotoBookMark(Bmark);
        FreeBookMark(Bmark);
        EnableControls;
      end;
    result := False;
    maisdeumaConta := False;
    for ind := 0 to oListaAprop.Count - 1 do
      begin
        oAprop := TObjAprop(oListaAprop.Objects[ind]);
        if (oAprop.numconta_ap = '') or (oAprop.Valor <> oAprop.valor_ap) then
          begin
            result := true; // precisa reaprop
          end;
        if TObjAprop(oListaAprop.Objects[ind]).VerifiqueNum.Count > 1 then
          maisdeumaConta := true;

      end;
    if maisdeumaConta then
      begin
        result := true;
        tbReapropria.ImageIndex := 15
      end
    else
      tbReapropria.ImageIndex := 17;

  end;

var
  ind, j: integer;
  VerifiqueNum: TStrings;
  oAprop: TObjAprop;
  Bmark: TBookMark;
  totcentro: double;
  tasterisco, tnumconta: String;
  result: Boolean;
begin

  // alterado em junho/2009 . trouxe o podeapropriar para o executivo

  if not PodeApropiarGeral then
    begin
      ShowMessage('Erro Aplicativo.Não Pude Reapropriar');
      exit;
    end;

  if oListaAprop.Count < 1 then
    begin
      ShowMessage('Erro Aplicativo.Não Pude Reapropriar');
      exit;
    end;

  with Dmadofinan.oDetalhe2.Otable do
    begin
      disableControls;
      if (not eof) and (not bof) then
        if not(MessageDlg
          ('As Apropriações Existentes serão Deletadas. Confirma?',
          mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
          begin
            exit;
          end;
      First;
      Dmadofinan.DesligueConfirma := true;
      while not eof do
        begin
          if (Dmadofinan.TipoConta = 1) and
            (Dmadofinan.oDetalheEst.sbTotal.Panels.Items[valor_Est].Text <> '')
            and (pos('ALMOX', FieldbyName('DEBITO').asString) <> 0) then
            begin
              next;
              continue;
            end;
          delete;
        end;
      Dmadofinan.DesligueConfirma := False;
      EnableControls;
      First;
    end;
  for ind := 0 to oListaAprop.Count - 1 do
    begin
      tasterisco := '';
      if Dmadofinan.TipoConta = 1 then
        begin
          if copy(Dmadofinan.oMestre.Otable.FieldbyName('CREDITO').asString, 1,
            1) = '*' then
            tasterisco := '*';
        end
      else
        begin
          if copy(Dmadofinan.oMestre.Otable.FieldbyName('DEBITO').asString, 1,
            1) = '*' then
            tasterisco := '*';
        end;
      oAprop := TObjAprop(oListaAprop.Objects[ind]);
      if oAprop.VerifiqueNum.Count = 1 then
        begin
          Dmadofinan.DesligueConfirma := true;
          with Dmadofinan.oDetalhe2.Otable do
            begin
              append;
              frmFiltroPgrc.DbComboCentro.Text := tasterisco +
                Ache_Desc2(oAprop.VerifiqueNum.Strings[0]);
              frmFiltroPgrc.DbComboCentro.Field.asString := tasterisco +
                Ache_Desc2(oAprop.VerifiqueNum.Strings[0]);
              FieldbyName('DATA').asDateTime := oAprop.data;
              FieldbyName('VALOR').asFloat := oAprop.Valor;
              IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR', oAprop.Valor,
                true, true);
              FieldbyName('HIST').asString := oAprop.Historico;
              try
                post;
                Dmadofinan.oDetalhe2.ColocaTotal;
              except
                IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR',
                  oAprop.Valor, False, true);
              end;
              Dmadofinan.DesligueConfirma := False;
            end;
          oAprop.VerifiqueNum.Free;
          oAprop.Free;
          oListaAprop.Objects[ind] := nil;
        end
      else
        begin
          if oAprop.VerifiqueNum.Count < 1 then
            ExecuteNova(oAprop)
          else
            begin
              ExecuteNova(oAprop);
            end;
          oAprop.VerifiqueNum.Free;
          oAprop.Free;
          oListaAprop.Objects[ind] := nil;
        end;
      Dmadofinan.DesligueConfirma := False;
    end;
  oListaAprop.clear;
  Dmadofinan.oDetalhe2.Otable.EnableControls;
  Dmadofinan.oDetalhe2.ColocaTotal;
end;

Function TFrmpgrc.ExecuteNova(oApro: TObjAprop): Boolean;
var
  Form: TFrmPadraoOk;
  Inicio: TPoint;
  tnumconta, tasterisco: string;
  checkCentro: TCheckBox;
  j: integer;
  LbSetor, lbModelo, lbTipo, lbValor: TLabel;
  sbPesquisa: TSPeedButton;
begin

  result := False;
  Inicio := (self as TWincontrol).ClientOrigin; //

  // Application.CreateForm(TfrmFiltroArvLink,frmFiltroArvLink);
  // frmFiltroArvLink.Campos.Add(oAPro.setor);

  Application.CreateForm(TFrmPadraoOk, Form);
  ListaNum.clear;
  for j := 0 to oApro.VerifiqueNum.Count - 1 do
    ListaNum.Items.Add(Ache_Desc2(oApro.VerifiqueNum.Strings[j]));

  with Form do
    begin
      Caption := '';
      Align := alnone;
      ClientWidth := 400;
      ClientHeight := 220;
      Left := Inicio.x + 250;
      Top := Inicio.y + 150;
    end;
  LbSetor := TLabel.Create(self);
  lbModelo := TLabel.Create(self);
  lbTipo := TLabel.Create(self);
  lbValor := TLabel.Create(self);
  // sbPesquisa := TSpeedButton.Create(self);
  LbSetor.parent := Form;
  lbModelo.parent := Form;
  lbTipo.parent := Form;
  lbValor.parent := Form;

  LbSetor.Top := 03;
  LbSetor.Left := 20;
  lbModelo.Top := 18;
  lbModelo.Left := 20;
  lbTipo.Top := 33;
  lbTipo.Left := 20;
  lbValor.Top := 48;
  lbValor.Left := 20;

  lbTipo.AutoSize := true;
  lbModelo.AutoSize := true;
  LbSetor.AutoSize := true;
  lbValor.AutoSize := true;
  lbTipo.Visible := true;
  lbModelo.Visible := true;
  LbSetor.Visible := true;
  lbValor.Visible := true;

  LbSetor.Caption := oApro.Setor + ' - ' + SetorDesc(oApro.Setor);
  if oApro.centro <> '' then
    LbSetor.Caption := LbSetor.Caption + '       Centro:' + oApro.centro + ' - '
      + GlebaDesc(oApro.centro);
  lbModelo.Caption := ModeloDesc(oApro.num_mod) + '   -   ' +
    ServicoDesc(oApro.codser);
  lbTipo.Caption := TipoMovDesc(oApro.icodser); // + '          ';
  lbValor.Caption := 'R$ ' + checkfloattostr(oApro.Valor) + '   [' +
    trim(oApro.Historico) + ']';

  if ListaNum.Items.Count < 1 then
    begin
      Form.Caption := 'Defina Nova Relação Gerencial -> Aprop.Contábil';
      if oApro.centro <> '' then
        begin
          checkCentro := TCheckBox.Create(Form);
          checkCentro.parent := Form;
          with checkCentro do
            begin
              Name := 'CheckCentro';
              checked := False;
              Caption := 'Apropriaçao Exclusiva para Centro ' + oApro.centro;
              width := 230;
              Height := 17;
              Left := 20;
              Top := 100;
              Visible := true;
            end;
        end
      else
        checkCentro := nil;

      frmFiltroPgrc.cblistanum.parent := Form;
      frmFiltroPgrc.cblistanum.TabOrder := 0;
      frmFiltroPgrc.cblistanum.Top := 80;
      frmFiltroPgrc.cblistanum.Left := 20;
      frmFiltroPgrc.cblistanum.Visible := true;

      if Form.ShowModal = mrOK then
        begin
          if frmFiltroPgrc.cblistanum.ItemIndex <> -1 then
            begin
              tnumconta := Ache_Emissor(frmFiltroPgrc.cblistanum.Items
                [frmFiltroPgrc.cblistanum.ItemIndex]);
              if trim(tnumconta) = '' then
                begin
                  ShowMessage('Conta Plano Escolhida Invalida');
                  frmFiltroPgrc.cblistanum.parent := self;
                  frmFiltroPgrc.cblistanum.Visible := False;
                  if checkCentro <> nil then
                    checkCentro.Free;
                  exit;
                end;
              with adoLinkCon do
                begin
                  append;
                  FieldbyName('SETOR').asString := oApro.Setor;
                  FieldbyName('NUM_MOD').asString := oApro.num_mod;
                  FieldbyName('NUMCONTA').asString := tnumconta;
                  FieldbyName('ICODSER').asInteger := oApro.icodser;
                  FieldbyName('CODSER').asString := oApro.codser;
                  if (checkCentro <> nil) and checkCentro.checked then
                    FieldbyName('CENTRO').asString := oApro.centro;
                  post;
                end;
              // dsDados := dmAdoFinan.DsAprop;

              with Dmadofinan.oDetalhe2.Otable do
                begin
                  insert;
                  tasterisco := '';
                  if Dmadofinan.TipoConta = 1 then
                    begin
                      if copy(Dmadofinan.oMestre.Otable.FieldbyName('CREDITO')
                        .asString, 1, 1) = '*' then
                        tasterisco := '*';
                    end
                  else
                    begin
                      if copy(Dmadofinan.oMestre.Otable.FieldbyName('DEBITO')
                        .asString, 1, 1) = '*' then
                        tasterisco := '*';
                    end;
                  frmFiltroPgrc.DbComboCentro.Text := tasterisco +
                    frmFiltroPgrc.cblistanum.Items
                    [frmFiltroPgrc.cblistanum.ItemIndex];
                  frmFiltroPgrc.DbComboCentro.Field.asString := tasterisco +
                    frmFiltroPgrc.cblistanum.Items
                    [frmFiltroPgrc.cblistanum.ItemIndex];
                  FieldbyName('DATA').asDateTime := oApro.data;
                  FieldbyName('VALOR').asFloat := oApro.Valor;
                  IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR',
                    oApro.Valor, true, true);
                  FieldbyName('HIST').asString := oApro.Historico;
                  try
                    post;
                    Dmadofinan.oDetalhe2.ColocaTotal;

                  except
                    IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR',
                      oApro.Valor, False, true);

                  end;

                end;

              // dsDados := dmAdoFinan.DsCentros;
            end;
          // mSelecao := sgDados.Selection;  // linhas selecionadas
        end;
      frmFiltroPgrc.cblistanum.parent := self;
      frmFiltroPgrc.cblistanum.Visible := False;
      if checkCentro <> nil then
        checkCentro.Free;
    end
  else
    begin

      Form.Caption := 'Edição da Aprop.Contábil';
      ListaNum.parent := Form;
      ListaNum.Top := 80;
      ListaNum.Left := 20;
      ListaNum.TabOrder := 0;
      ListaNum.Visible := true;

      if Form.ShowModal = mrOK then
        begin
          if ListaNum.ItemIndex <> -1 then
            begin
              // dsDados := dmAdoFinan.DsAprop;
              // EditeDados := EditeAprop;
              with Dmadofinan.oDetalhe2.Otable do
                begin
                  Dmadofinan.DesligueConfirma := true;
                  insert;
                  tasterisco := '';
                  if Dmadofinan.TipoConta = 1 then
                    begin
                      if copy(Dmadofinan.oMestre.Otable.FieldbyName('CREDITO')
                        .asString, 1, 1) = '*' then
                        tasterisco := '*';
                    end
                  else
                    begin
                      if copy(Dmadofinan.oMestre.Otable.FieldbyName('DEBITO')
                        .asString, 1, 1) = '*' then
                        tasterisco := '*';
                    end;
                  frmFiltroPgrc.DbComboCentro.Text := tasterisco +
                    ListaNum.Items[ListaNum.ItemIndex];
                  frmFiltroPgrc.DbComboCentro.Field.asString := tasterisco +
                    ListaNum.Items[ListaNum.ItemIndex];
                  FieldbyName('DATA').asDateTime := oApro.data;
                  FieldbyName('VALOR').asFloat := oApro.Valor;
                  IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR',
                    oApro.Valor, true, true);
                  FieldbyName('HIST').asString := oApro.Historico;

                  try
                    post;
                    Dmadofinan.oDetalhe2.ColocaTotal;
                  except
                    IndFuncaoSoma(Dmadofinan.oDetalhe2.Campos, 'VALOR',
                      oApro.Valor, False, true);
                  end;
                  Dmadofinan.DesligueConfirma := False;

                end;

              // dsDados := dmAdoFinan.DsCentros;
            end;
        end;
      ListaNum.parent := self;
      ListaNum.Visible := False;

    end;
  LbSetor.Free;
  lbModelo.Free;
  lbTipo.Free;
  lbValor.Free;
  // sbPesquisa.Free;
  result := true;

end;

procedure TFrmpgrc.PesquisaExecute(Sender: TObject);
var
  i: integer;
begin

 { _OpenWindow(TFrmFiltroArvLink, FrmFiltroArvLink);
  FrmFiltroArvLink.Campos.clear;
  for i := 0 to oListaAprop.Count - 1 do
    begin
      if (oListaAprop.Objects[i] <> nil) then
        FrmFiltroArvLink.Campos.Add(TObjAprop(oListaAprop.Objects[i]).Setor);
    end;
  FrmFiltroArvLink.sbConsulta.Click;
  }
end;

procedure TFrmpgrc.ServicoExecute(Sender: TObject);
begin

  _OpenWindow(TFrmServ, FrmServ);
  if (dsDados.DataSet <> nil) and (dsDados.DataSet.FindField('NUM_MOD') <> nil)
  then
    begin
      FrmServ.FormPadrao := self;
      FrmServ.NumModelo := dsDados.DataSet.FieldbyName('NUM_MOD').asString;
      FrmServ.AdicioneAoModelo := true;

    end;

end;

procedure TFrmpgrc.ServicoUpdate(Sender: TObject);
begin
  inherited;
  if (dsDados.DataSet <> nil) and ((dsDados.DataSet.Name = 'DCTACENTR') or
    (dsDados.DataSet.Name = 'DMOVEST')) then
    (Sender as TAction).enabled := true
  else
    (Sender as TAction).enabled := False;
end;

end.
