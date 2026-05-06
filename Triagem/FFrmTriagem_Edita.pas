unit FFrmTriagem_Edita;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, uFormPad, Vcl.Menus, Vcl.ImgList,
  Vcl.DBActns, System.Actions, Vcl.ActnList, Data.DB, Vcl.StdCtrls,
  Vcl.ComCtrls, Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls, Vcl.ToolWin, funcoes_prev,
  ntableado, ADODB, faltereLoteProduto,
  Vcl.Buttons, funcoes_server, Eventos_SetGet_text, funcoes_uti, funcoes_edite,
  class_configura_adotable, System.ImageList;

type
  TFrmTriagem_Edita = class(TFrmPadrao1)
    Panel1: TPanel;
    RgTipoCacau: TRadioGroup;
    CbSafra: TComboBox;
    PnGrid: TPanel;
    DBGMestre: TDBGrid;
    pcMovimento: TPageControl;
    tsEntrada: TTabSheet;
    dbgEntrada: TDBGrid;
    tsAprove: TTabSheet;
    DBGAprove: TDBGrid;
    tsCatagem: TTabSheet;
    DBGCatagem: TDBGrid;
    Label3: TLabel;
    Label9: TLabel;
    CBSetores: TComboBox;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    SpeedButton1: TSpeedButton;
    tsMofo: TTabSheet;
    DBGMofo: TDBGrid;
    dsMestre: TDataSource;
    dsEntrada: TDataSource;
    dsCatagem: TDataSource;
    dsAprove: TDataSource;
    dsMofo: TDataSource;
    PnEdite: TPanel;
    Recalcule: TDataSetInsert;
    btnOk: TButton;
    btnCancel: TButton;
    ToolBar1: TToolBar;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    ToolButton4: TToolButton;
    ToolButton6: TToolButton;
    ToolButton7: TToolButton;
    ToolButton8: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton12: TToolButton;
    procedure FormCreate(Sender: TObject);
    procedure ConsultaUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure dbgEntradaEnter(Sender: TObject);
    procedure DBGCatagemEnter(Sender: TObject);
    procedure DBGAproveEnter(Sender: TObject);
    procedure DBGMofoEnter(Sender: TObject);
    procedure pcMovimentoEnter(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure DataSetEdit1Update(Sender: TObject);
    procedure DBGMestreEnter(Sender: TObject);
    procedure DataSetInsert1Update(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure RecalculeUpdate(Sender: TObject);
    procedure RecalculeExecute(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    procedure btnOkClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
  private
    { Private declarations }
    oEntrada, oAprove, oCatagem, oMofo: TAdoFiltroEspecial;

    QrMestre, QrEntrada, QrAprove, QrCatagem, QrMofo: TAdoDataset;

    qrTRIAG_MOV: TAdoDataset;

    // ID_Entrada,ID_Apronte,ID_Catagem,ID_Mofo : Integer;

    EditeEntrada, EditeAprove, EditeCatagem, EditeMofo: TArmeEdicao;
    // .Create(self, DBGMestre);

    procedure MonteEdite;
    function CrieTabelasProvisoria(): Boolean;
    procedure Filtro_Lote(DataSet: TDataSet);

    procedure GeralNewRecord(DataSet: TDataSet);
    procedure GeralBeforePost(DataSet: TDataSet);
    procedure TRiag_movBeforeDelete(DataSet: TDataSet);

    procedure ValideData(Sender: TField);
    procedure ValideQuant(Sender: TField);
    procedure DataVaziaSetText(Sender: TField; const Text: String);

  public
    AdoLote, AdoProduto, AdoSegue: TAdoDataset;
    Conversao: double;
    oMestre: TAdoFiltroEspecial;
    So_Um_Registro: Boolean;
    { Public declarations }
  end;

const
  _NOVOID = 'ID_LOTE';

var
  FrmTriagem_Edita: TFrmTriagem_Edita;

implementation

uses u_dmadofinan;
{$R *.dfm}

const
  Tipoprod_mestre = 3;

procedure TFrmTriagem_Edita.btnOkClick(Sender: TObject);
var
  oTrig_conf_tabela: Tconfigura_adoTable;
  oAltere: TAltereLote;
begin

  oTrig_conf_tabela := Tconfigura_adoTable.Create();
  oTrig_conf_tabela.PegTable(oMestre.otable, 'TRIAG_MOV');

  try
    oAltere := TAltereLote.Create;
    oAltere.AltereTodos(oMestre.otable, AdoLote, AdoProduto, AdoSegue, true);
    oAltere.Destroy;
  except
    Showmessage('Erro ao Gravar');
  end;
  oTrig_conf_tabela.DevolveTable(oMestre.otable, 'TRIAG_MOV');

end;

procedure TFrmTriagem_Edita.ConsultaExecute(Sender: TObject);

  function Monte_Registro_TRIAG_MOV(qrTRIAG_MOV: TAdoDataset;
    soUm: Boolean): Boolean;
  var
    oQuery, osegue: TAdoDataset;
    str: string;
    apronte, dta_ent, dta_aprove, dta_Catag, dta_mofo, transp: Tdate;
    dta_bulk, dta_res,dta_po: Tdate;
    kg_faz, kg_ent: double;
    aprove, desaprove: double;
    bom, peq, po,po_bulk: double;
    mofo: double;
    benef, natura: double;
    strwhere: string;
    fim: Boolean;
  begin
    try
      oQuery := AdoLote;
      osegue := TAdoDataset.Create(self);

      strwhere := '(SAFRA = ' + QuotedStr(oQuery.FieldByName('SAFRA').AsString)
        + ') AND ' + '(PROD = ' + QuotedStr(oQuery.FieldByName('PROD').AsString)
        + ') AND ' + '(SETOR = ' + QuotedStr(oQuery.FieldByName('SETOR')
        .AsString) + ') AND ' + '(LOTE = ' +
        QuotedStr(oQuery.FieldByName('LOTE').AsString) + ')';

      str := 'SELECT * FROM SEGUE WHERE ' + strwhere;
      osegue := DevolveQuery(str, dmadofinan.Path_escritor, '', osegue);
      fim := false;
      while (not fim) do
      begin

        qrTRIAG_MOV.Filtered := false;
        qrTRIAG_MOV.Filter := 'ID_LOTE = ' + oQuery.FieldByName
          (_NOVOID).AsString;
        qrTRIAG_MOV.Filtered := true;
        if (qrTRIAG_MOV.RecordCount > 0) then
        begin
          if soUm then
            fim := true
          else
          begin
            oQuery.Next;
            fim := oQuery.eof;

          end;
          continue;
        end;

        transp := oQuery.FieldByName('TRANSP').asDateTime; // data campo

        apronte := oQuery.FieldByName('APRONTE').asDateTime;
        kg_faz := oQuery.FieldByName('BENEF').AsFloat;

        benef := kg_faz;
        natura := oQuery.FieldByName('NATURA').AsFloat;
        kg_ent := kg_faz;

        dta_ent := apronte;

        dta_bulk := DataVazia();
        dta_res := DataVazia();

        dta_aprove := DataVazia();
        dta_Catag := dta_aprove;
        dta_mofo := dta_aprove;

        aprove := 0; // 20 // 10
        desaprove := 0; // codigo 2 / 22
        bom := 0; // 1 / 11
        peq := 0; // 3  / 23
        po := 0; // 4 // 24

        po_bulk := 0;
        dta_po := DataVazia();
        // se for 0 é bulk nao coloca nada
        // se for 21 é vassoura ...não coloca nada

        osegue.Filtered := false;
        osegue.Filter := '(SAFRA = ' + QuotedStr(oQuery.FieldByName('SAFRA')
          .AsString) + ') AND ' + '(PROD = ' +
          QuotedStr(oQuery.FieldByName('PROD').AsString) + ') AND ' +
          '(SETOR = ' + QuotedStr(oQuery.FieldByName('SETOR').AsString) +
          ') AND ' + '(LOTE = ' + QuotedStr(oQuery.FieldByName('LOTE')
          .AsString) + ')';
        osegue.Filtered := true;
        while not osegue.eof do
        begin
          case osegue.FieldByName('TIPOPROD').AsInteger of
            20, 10:
              begin
                aprove := aprove + osegue.FieldByName('QUANT').AsFloat;
                dta_aprove := osegue.FieldByName('DATA').asDateTime;
              end;
            2, 22:
              begin
                desaprove := desaprove + osegue.FieldByName('QUANT').AsFloat;
                dta_aprove := osegue.FieldByName('DATA').asDateTime;
                dta_bulk := dta_aprove;
              end;
            1, 11:
              begin
                bom := bom + osegue.FieldByName('QUANT').AsFloat;
                dta_Catag := osegue.FieldByName('DATA').asDateTime;
              end;
            3, 23:
              begin
                peq := peq + osegue.FieldByName('QUANT').AsFloat;
                dta_Catag := osegue.FieldByName('DATA').asDateTime;
                dta_res := dta_Catag;
              end;
            4, 24:
              begin
                po := po + osegue.FieldByName('QUANT').AsFloat;
                dta_Catag := osegue.FieldByName('DATA').asDateTime;
              end;
            33:
            begin
                po_bulk := po_bulk + osegue.FieldByName('QUANT').AsFloat;
                dta_Po := osegue.FieldByName('DATA').asDateTime;
            end;
            5, 25:
              begin
                mofo := mofo + osegue.FieldByName('QUANT').AsFloat;
                dta_mofo := osegue.FieldByName('DATA').asDateTime;
              end;

          end;
          osegue.Next;
        end;
        if ((bom + po + peq) <> 0) and (aprove = 0) then
        begin
          aprove := (bom + po + peq);
          if dta_aprove = DataVazia() then
          begin
            dta_aprove := dta_Catag;
          end;
        end;

        qrTRIAG_MOV.Filtered := false;
        qrTRIAG_MOV.Append;
        qrTRIAG_MOV.FieldByName('ID_LOTE').AsInteger :=
          oQuery.FieldByName(_NOVOID).AsInteger;
        qrTRIAG_MOV.FieldByName('SAFRA').AsString :=
          oQuery.FieldByName('SAFRA').AsString;
        qrTRIAG_MOV.FieldByName('LOTE').AsString :=
          oQuery.FieldByName('LOTE').AsString;
        qrTRIAG_MOV.FieldByName('PROD').AsString :=
          oQuery.FieldByName('PROD').AsString;
        qrTRIAG_MOV.FieldByName('SETOR').AsString :=
          oQuery.FieldByName('SETOR').AsString;
        qrTRIAG_MOV.FieldByName('TIPOPROD').AsString :=
          oQuery.FieldByName('TIPOPROD').AsString;
        qrTRIAG_MOV.FieldByName('APRONTE').asDateTime := apronte;
        qrTRIAG_MOV.FieldByName('TRANSP').asDateTime := transp;

        qrTRIAG_MOV.FieldByName('DTA_ENT').asDateTime := dta_ent;
        qrTRIAG_MOV.FieldByName('DTA_APROVE').asDateTime := dta_aprove;
        qrTRIAG_MOV.FieldByName('DTA_CATAG').asDateTime := dta_Catag;
        qrTRIAG_MOV.FieldByName('DTA_MOFO').asDateTime := dta_mofo;

        qrTRIAG_MOV.FieldByName('DTA_BULK').asDateTime := dta_bulk;
        qrTRIAG_MOV.FieldByName('DTA_RES').asDateTime := dta_res;

        qrTRIAG_MOV.FieldByName('KG_FAZ').AsFloat := kg_faz;
        qrTRIAG_MOV.FieldByName('KG_ENT').AsFloat := kg_ent;
        qrTRIAG_MOV.FieldByName('APROVE').AsFloat := aprove;
        qrTRIAG_MOV.FieldByName('DESAPROVE').AsFloat := desaprove;
        qrTRIAG_MOV.FieldByName('BOM').AsFloat := bom;
        qrTRIAG_MOV.FieldByName('PEQ').AsFloat := peq;
        qrTRIAG_MOV.FieldByName('PO').AsFloat := po;
        if po_bulk <> 0 then
        begin
           qrTRIAG_MOV.FieldByName('PO').AsFloat := po_bulk;
           qrTRIAG_MOV.FieldByName('DTA_CATAG').asDateTime := dta_po;
        end;
        qrTRIAG_MOV.FieldByName('MOFO').AsFloat := mofo;
        qrTRIAG_MOV.FieldByName('NATURA').AsFloat := natura;
        qrTRIAG_MOV.FieldByName('BENEF').AsFloat := benef;
        qrTRIAG_MOV.FieldByName('EDITADO').AsInteger := -1;
        GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
        qrTRIAG_MOV.Post;

        // alterar classificação do lote em função do segue
        // e incluir vassoura como claass de lote

        if soUm then
          fim := true
        else
        begin
          oQuery.Next;
          fim := oQuery.eof;
        end;
      end;

      // oQuery.Destroy;

    finally
      // oQuery.EnableControls;
      // oQuery.AfterScroll := tafterscroll;
      // oQuery.Filter := tfilter;
      // oQuery.Filtered := tfiltered;
      // oQuery.GotoBookmark(bMark);
      osegue.Destroy;

    end;
  end;

var
  setor, safra: string;
  tipoprod: integer;
  str, strwhere, strtipoprod: string;

begin
  pcMovimento.TabIndex := 0;
  if (oMestre <> nil) then
    oMestre.Destroy;

  if (oEntrada <> nil) then
    oEntrada.Destroy;

  if (oAprove <> nil) then
    oAprove.Destroy;

  if (oCatagem <> nil) then
    oCatagem.Destroy;
  if (oMofo <> nil) then
    oMofo.Destroy;

  if (QrMestre <> nil) then
    QrMestre.Destroy;

  if (qrTRIAG_MOV <> nil) then
    qrTRIAG_MOV.Destroy;

  if EditeEntrada <> nil then
    EditeEntrada.Destroy;

  if (EditeAprove <> nil) then
    EditeAprove.Destroy;
  if (EditeCatagem <> nil) then
    EditeCatagem.Destroy;
  if (EditeMofo <> nil) then
    EditeMofo.Destroy;

  EditeEntrada := TArmeEdicao.Create(self, dbgEntrada);
  EditeAprove := TArmeEdicao.Create(self, DBGAprove);
  EditeCatagem := TArmeEdicao.Create(self, DBGCatagem);
  EditeMofo := TArmeEdicao.Create(self, DBGMofo);

  // if (qrTriag_mov = nil)then
  // begin

  QrMestre := TAdoDataset.Create(self);
  str := 'SELECT * FROM TRIAG_MOV WHERE ID_LOTE = ' +
    AdoLote.FieldByName(_NOVOID).AsString + ' ORDER BY SAFRA,SETOR,LOTE';

  QrMestre := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrMestre);

  if (QrMestre.RecordCount = 0) then
  begin
    Monte_Registro_TRIAG_MOV(QrMestre, So_Um_Registro);
  end;
  // end
  // else
  // begin
  // QrMestre := qrTriag_mov;
  // end;

  QrEntrada.Recordset := nil;
  QrEntrada.CreateDataSet;

  QrAprove.Recordset := nil;
  QrAprove.CreateDataSet;

  QrCatagem.Recordset := nil;
  QrCatagem.CreateDataSet;

  QrMofo.Recordset := nil;
  QrMofo.CreateDataSet;

  oMestre := TAdoFiltroEspecial.Create(self);
  oEntrada := TAdoFiltroEspecial.Create(self);
  oAprove := TAdoFiltroEspecial.Create(self);
  oCatagem := TAdoFiltroEspecial.Create(self);
  oMofo := TAdoFiltroEspecial.Create(self);

  oMestre.otable := QrMestre;
  oMestre.otable.Name := 'TRIAG_MOV';
  oMestre.DbGrid := DBGMestre;
  dsMestre.DataSet := oMestre.otable;
  oMestre.DbGrid.DataSource := dsMestre;
  oMestre.otable.BeforeDelete := TRiag_movBeforeDelete;
  with oMestre do
  begin

    with otable do
    begin
      with FieldByName('NATURA') as TBCDField do
      begin
        EditFormat := '###,##0.00';
        DisplayFormat := '###,##0.00';
      end;

      with FieldByName('BENEF') as TBCDField do
      begin
        EditFormat := '###,##0.00';
        DisplayFormat := '###,##0.00';
      end;
      { with FieldByName('CONVERSAO') as TBCDField do
        begin
        EditFormat := '#,##0.000';
        DisplayFormat := '#,##0.000';
        end; }

      otable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
      otable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    end;

    Campos.Clear;
{$IFDEF MLSA}
    Campos.AddValores('SETOR', 'Setor', 5, false, 0);
{$ENDIF}
    Campos.AddValores('SAFRA', 'Safra', 5, false, 0);

    Campos.AddValores('LOTE', 'Lote', 4, false, 0);

    Campos.AddValores('TIPOPROD', 'Tp Prod.', 10, false, 0);

    Campos.AddValores('TRANSP', 'Colheita', 10, false, 0);
    Campos.AddValores('NATURA', 'Cxs', 7, true, 0);

    Campos.AddValores('APRONTE', 'Secagem', 10, false, 0);
    Campos.AddValores('BENEF', 'Secagem', 7, true, 0);

    Campos.AddValores('DTA_ENT', 'Deposito', 10, false, 0);
    Campos.AddValores('KG_ENT', 'Deposito', 7, true, 0);

    Campos.AddValores('DTA_APROVE', 'Aprove', 10, false, 0);
    Campos.AddValores('APROVE', 'Aprove', 7, true, 0);
    Campos.AddValores('DESAPROVE', 'DesAprove', 7, true, 0);

    Campos.AddValores('DTA_CATAG', 'Catag', 10, false, 0);
    Campos.AddValores('BOM', 'Padrão', 7, true, 0);
    Campos.AddValores('PEQ', 'A.Peq.', 7, true, 0);
    Campos.AddValores('PO', 'Pó ', 7, true, 0);

    Campos.AddValores('DTA_MOFO', 'Mofo(Dta)', 10, false, 0);
    Campos.AddValores('MOFO', 'Mofo/Inset', 7, true, 0);

  end;

  oMestre.ConfigureDBGrid;
  oMestre.otable.AfterScroll := Filtro_Lote;
  oMestre.DbGrid.Columns[Tipoprod_mestre].Title.Alignment := taLeftJustify;
  oMestre.DbGrid.Columns[Tipoprod_mestre].Width :=
    (oMestre.Campos.tamanho[Tipoprod_mestre] * 6);
  oMestre.DbGrid.Columns[Tipoprod_mestre].Alignment := taLeftJustify;

  oEntrada.otable := QrEntrada;
  oEntrada.otable.Name := 'ENTRADA';
  oEntrada.DbGrid := dbgEntrada;
  dsEntrada.DataSet := oEntrada.otable;
  oEntrada.DbGrid.DataSource := dsEntrada;
  oEntrada.otable.OnNewRecord := GeralNewRecord;
  oEntrada.otable.BeforePost := GeralBeforePost;
  with oEntrada do
  begin
    Campos.AddValores('APRONTE', 'Apronte(dta)', 10, false, 0);
    Campos.AddValores('KG_FAZ', 'Fazenda', 8, true, 0);
    Campos.AddValores('DTA_ENT', 'Deposito(dta)', 10, false, 0);
    Campos.AddValores('KG_ENT', 'Deposito', 8, true, 0);
    if AdoLote.FieldbyName('TIPOPROD').asInteger = 0 then
    begin
       Campos.AddValores('DTA_CATAG', ' Pó(dta)', 10, false, 0);
       Campos.AddValores('PO', 'Pó', 8, true, 0);
    end;
  end;

  oEntrada.ConfigureDBGrid;

  oAprove.otable := QrAprove;
  oAprove.otable.Name := 'APROVE';
  oAprove.DbGrid := DBGAprove;
  dsAprove.DataSet := oAprove.otable;
  oAprove.DbGrid.DataSource := dsAprove;
  oAprove.otable.OnNewRecord := GeralNewRecord;
  oAprove.otable.BeforePost := GeralBeforePost;

  with oAprove do
  begin
    Campos.AddValores('DTA_APROVE', 'Aprove(dta)', 10, false, 0);
    Campos.AddValores('APROVE', 'Aprove', 8, true, 0);
    Campos.AddValores('DESAPROVE', 'DesAprove', 8, true, 0);
    Campos.AddValores('DTA_BULK', 'Dep.Bulk(dta)', 10, false, 0);
  end;

  oAprove.ConfigureDBGrid;

  oCatagem.otable := QrCatagem;
  oCatagem.otable.Name := 'CATAGEM';
  oCatagem.DbGrid := DBGCatagem;
  dsCatagem.DataSet := oCatagem.otable;
  oCatagem.DbGrid.DataSource := dsCatagem;
  oCatagem.otable.OnNewRecord := GeralNewRecord;
  oCatagem.otable.BeforePost := GeralBeforePost;
  with oCatagem do
  begin
    Campos.AddValores('DTA_CATAG', 'Catag(dta)', 10, false, 0);
    Campos.AddValores('BOM', 'Padrão', 8, true, 0);
    Campos.AddValores('PEQ', 'A.Peq.', 8, true, 0);
    Campos.AddValores('PO', 'Pó', 8, true, 0);
    Campos.AddValores('DTA_RES', 'Dep.Bulk(dta)', 10, false, 0);
  end;

  oCatagem.ConfigureDBGrid;

  oMofo.otable := QrMofo;
  oMofo.otable.Name := 'MOFO';
  oMofo.DbGrid := DBGMofo;
  dsMofo.DataSet := oMofo.otable;
  oMofo.DbGrid.DataSource := dsMofo;
  oMofo.otable.OnNewRecord := GeralNewRecord;
  oMofo.otable.BeforePost := GeralBeforePost;
  with oMofo do
  begin
    Campos.AddValores('DTA_MOFO', 'Mofo(Dta)', 10, false, 0);
    Campos.AddValores('MOFO', 'Mofo/Inset', 8, true, 0);
  end;

  oMofo.ConfigureDBGrid;

  MonteEdite;

  oMestre.otable.First;
  DsDados := dsMestre;
  // EditeDados := EditeMestre;

  // oMestre.DbGrid.SetFocus;

end;

function TFrmTriagem_Edita.CrieTabelasProvisoria(): Boolean;
begin
  result := true;
  if (QrEntrada <> nil) then
    QrEntrada.Destroy;

  if (QrAprove <> nil) then
    QrAprove.Destroy;

  if (QrCatagem <> nil) then
    QrCatagem.Destroy;

  if (QrMofo <> nil) then
    QrMofo.Destroy;

  QrEntrada := TAdoDataset.Create(self);
  QrAprove := TAdoDataset.Create(self);
  QrCatagem := TAdoDataset.Create(self);
  QrMofo := TAdoDataset.Create(self);

  with QrEntrada do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'APRONTE';
      DataType := ftDate;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_ENT';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_CATAG'; // a catagem do tipo BUlk só pode gerar pó
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'PO';
      DataType := ftFloat;
    end;

  end;

  with QrAprove do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_APROVE';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPROVE';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_BULK';
      DataType := ftDate;
    end;
  end;

  with QrCatagem do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_CATAG';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'BOM';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'PO';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_RES';
      DataType := ftDate;
    end;

  end;
  with QrMofo do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_MOFO';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO';
      DataType := ftFloat;
    end;

  end;
  QrEntrada.CreateDataSet;
  QrAprove.CreateDataSet;
  QrCatagem.CreateDataSet;
  QrMofo.CreateDataSet;
end;

const

  apronte = 0;
  kg_faz = 1;
  dta_ent = 2;
  kg_ent = 3;
  dta_po = 4;
  kg_po = 5;


  dta_aprove = 0;
  aprove = 1;
  desaprove = 2;
  dta_bulk = 3;

  dta_Catag = 0;
  bom = 1;
  peq = 2;
  po = 3;
  dta_res = 4;

  dta_mofo = 0;
  mofo = 1;

procedure TFrmTriagem_Edita.MonteEdite;
begin

  with oAprove do
  begin
    otable.FieldByName('DTA_APROVE').OnValidate := ValideData;
    // otable.FieldByName('DTA_APROVE').onSetText := DataVaziaSetText;
    otable.FieldByName('APROVE').OnValidate := ValideQuant;
    otable.FieldByName('DESAPROVE').OnValidate := ValideQuant;
    otable.FieldByName('DTA_BULK').OnValidate := ValideData;
    // otable.FieldByName('DTA_BULK').onSetText := DataVaziaSetText;
  end;
  with oEntrada do
  begin
    otable.FieldByName('APRONTE').OnValidate := ValideData;
    otable.FieldByName('APRONTE').onSetText := DataVaziaSetText;
    otable.FieldByName('KG_FAZ').OnValidate := ValideQuant;
    otable.FieldByName('DTA_ENT').OnValidate := ValideData;
    otable.FieldByName('DTA_ENT').onSetText := DataVaziaSetText;
    otable.FieldByName('KG_ENT').OnValidate := ValideQuant;
    if (adoLote.FieldByName('TIPOPROD').AsInteger = 0) then
    begin
       otable.FieldByName('DTA_CATAG').OnValidate := ValideData;
       otable.FieldByName('DTA_CATAG').onSetText := DataVaziaSetText;
       otable.FieldByName('PO').OnValidate := ValideQuant;
    end;
  end;
  with oCatagem do
  begin
    otable.FieldByName('DTA_CATAG').OnValidate := ValideData;
    // otable.FieldByName('DTA_CATAG').onSetText := DataVaziaSetText;
    otable.FieldByName('BOM').OnValidate := ValideQuant;
    otable.FieldByName('PEQ').OnValidate := ValideQuant;
    otable.FieldByName('PO').OnValidate := ValideQuant;
    otable.FieldByName('DTA_RES').OnValidate := ValideData;
    // otable.FieldByName('DTA_RES').onSetText := DataVaziaSetText;
  end;
  with oMofo do
  begin
    otable.FieldByName('DTA_MOFO').OnValidate := ValideData;
    // otable.FieldByName('DTA_MOFO').onSetText := DataVaziaSetText;
    otable.FieldByName('MOFO').OnValidate := ValideQuant;
  end;

  with EditeEntrada do
  begin
    Clear;

    Add('');
    Cabecalho[Count - 1, 0] := dbgEntrada.Columns[apronte].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(dbgEntrada.Columns[apronte]);

    Cabecalho[Count - 1, 1] := dbgEntrada.Columns[kg_faz].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(dbgEntrada.Columns[kg_faz]);

    Add('');
    Cabecalho[Count - 1, 0] := dbgEntrada.Columns[dta_ent].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(dbgEntrada.Columns[dta_ent]);

    Cabecalho[Count - 1, 1] := dbgEntrada.Columns[kg_ent].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(dbgEntrada.Columns[kg_ent]);


    if (AdoLote.FieldbyName('TIPOPROD').asInteger = 0) then
    begin
           Add('');
          Cabecalho[Count - 1, 0] := dbgEntrada.Columns[dta_po].Title.Caption;
          OEdite[Count - 1, 0] := CrieDBEDit(dbgEntrada.Columns[dta_po]);

          Cabecalho[Count - 1, 1] := dbgEntrada.Columns[kg_po].Title.Caption;
          OEdite[Count - 1, 1] := CrieDBEDit(dbgEntrada.Columns[kg_po]);
    end;

  end;

  EditeEntrada.ArmeEdicao;

  // linha 0 , posicao 0
  // EditeEntrada.OEdite[0, 0].TabStop := false;
  // linha 1 , posicao 0
  // EditeEntrada.OEdite[0, 1].TabStop := false;
  // linha 1 , posicao 1
  // EditeMateriais.OEdite[1, 1].TabStop := false;
  // EditeMateriais.OEdite[1, 2].TabStop := false;
  // linha 3 , posicao 1
  // EditeMateriais.OEdite[3, 1].TabStop := false;
  // }
  with EditeEntrada do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeAprove do
  begin
    Clear;

    Add('');
    Cabecalho[Count - 1, 0] := DBGAprove.Columns[dta_aprove].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGAprove.Columns[dta_aprove]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGAprove.Columns[aprove].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGAprove.Columns[aprove]);

    Cabecalho[Count - 1, 1] := DBGAprove.Columns[desaprove].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGAprove.Columns[desaprove]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGAprove.Columns[dta_bulk].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGAprove.Columns[dta_bulk]);

  end;

  EditeAprove.ArmeEdicao;
  with EditeAprove do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeCatagem do
  begin
    Clear;

    Add('');
    Cabecalho[Count - 1, 0] := DBGCatagem.Columns[dta_Catag].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGCatagem.Columns[dta_Catag]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGCatagem.Columns[bom].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGCatagem.Columns[bom]);

    Cabecalho[Count - 1, 1] := DBGCatagem.Columns[peq].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGCatagem.Columns[peq]);

    Cabecalho[Count - 1, 2] := DBGCatagem.Columns[po].Title.Caption;
    OEdite[Count - 1, 2] := CrieDBEDit(DBGCatagem.Columns[po]);

    Add('');
    Cabecalho[Count - 1, 0] := DBGCatagem.Columns[dta_res].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGCatagem.Columns[dta_res]);

  end;

  EditeCatagem.ArmeEdicao;
  with EditeCatagem do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

  with EditeMofo do
  begin
    Clear;

    Add('');
    Cabecalho[Count - 1, 0] := DBGMofo.Columns[dta_mofo].Title.Caption;
    OEdite[Count - 1, 0] := CrieDBEDit(DBGMofo.Columns[dta_mofo]);

    Cabecalho[Count - 1, 1] := DBGMofo.Columns[mofo].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(DBGMofo.Columns[mofo]);

  end;

  EditeMofo.ArmeEdicao;
  with EditeMofo do
  begin
    EPanel.parent := PnEdite.parent;
    Top := PnEdite.Top + 5;
    Left := PnEdite.Left + ((PnEdite.Width - EPanel.Width) div 2) - 1;
  end;

end;

procedure TFrmTriagem_Edita.pcMovimentoEnter(Sender: TObject);
begin

  // DsDados := dsMestre;
  // editedados := nil;
end;

procedure TFrmTriagem_Edita.ConsultaUpdate(Sender: TObject);
begin
  inherited;
  if (editedados <> nil) and (editedados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmTriagem_Edita.Filtro_Lote(DataSet: TDataSet);
var
  dbgridfocus: TDBGrid;
begin
  if (DataSet.FieldByName('ID_LOTE').AsString = '') then
  begin

    { lbValor.Caption := '';
      lbFornecedor.Caption := '';
      lbData.Caption := ''; }
    exit;
  end;

  // a tabela qrTRIAG_MOV é a que irá persistir com todas
  // as informações para o lote

  // case DataSet.FieldByName('TIPOPROD').AsInteger
  case DataSet.FieldByName('TIPOPROD').AsInteger of
    1, 11:
      begin
        tsEntrada.TabVisible := true;
        tsAprove.TabVisible := true;
        tsCatagem.TabVisible := true;
        tsMofo.TabVisible := true;
      end;
    -1:
      begin
        tsEntrada.TabVisible := false;
        tsAprove.TabVisible := false;
        tsCatagem.TabVisible := false;
        tsMofo.TabVisible := false;
      end;
    0:
      begin
        tsEntrada.TabVisible := true;
        tsAprove.TabVisible := false;
        tsCatagem.TabVisible := false;
        tsMofo.TabVisible := false;
      end;

  end;

  dbgridfocus := nil;
  oEntrada.otable.Filtered := false;
  oEntrada.otable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oEntrada.otable.Filtered := true;
  if (oEntrada.otable.RecordCount = 0) then
  begin
    oEntrada.otable.Insert;
    oEntrada.otable.Post;
    dbgridfocus := oEntrada.DbGrid;
  end
  else
  begin
    if (dbgridfocus = nil) and (tsEntrada.TabVisible) then
      if (oEntrada.otable.FieldByName('KG_ENT').AsFloat = 0) or
        (oEntrada.otable.FieldByName('KG_FAZ').AsFloat = 0) then
        dbgridfocus := oEntrada.DbGrid;
  end;

  oAprove.otable.Filtered := false;
  oAprove.otable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oAprove.otable.Filtered := true;
  if (oAprove.otable.RecordCount = 0) then
  begin
    if (dbgridfocus = nil) and (tsAprove.TabVisible) then
      dbgridfocus := oAprove.DbGrid;
    oAprove.otable.Insert;
    oAprove.otable.Post;
  end
  else
  begin
    if (dbgridfocus = nil) and (tsAprove.TabVisible) then
    begin
      if (oAprove.otable.FieldByName('APROVE').AsFloat = 0) and
        (oAprove.otable.FieldByName('DESAPROVE').AsFloat = 0) then
        dbgridfocus := oAprove.DbGrid;
    end;
  end;

  // oAprove.oTable.First;

  oCatagem.otable.Filtered := false;
  oCatagem.otable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oCatagem.otable.Filtered := true;
  if (oCatagem.otable.RecordCount = 0) then
  begin
    if (dbgridfocus = nil) and (tsCatagem.TabVisible) then
      dbgridfocus := oCatagem.DbGrid;
    oCatagem.otable.Insert;
    oCatagem.otable.Post;
  end
  else
  begin
    if (dbgridfocus = nil) and (tsCatagem.TabVisible) then
    begin
      if (oCatagem.otable.FieldByName('BOM').AsFloat = 0) then
        dbgridfocus := oCatagem.DbGrid;
    end;

  end;
  // oCatagem.oTable.First;

  oMofo.otable.Filtered := false;
  oMofo.otable.Filter := 'ID_LOTE = ' + DataSet.FieldByName('ID_LOTE').AsString;
  oMofo.otable.Filtered := true;
  if (oMofo.otable.RecordCount = 0) then
  begin
    oMofo.otable.Insert;
    oMofo.otable.Post;
  end;

  if dbgridfocus <> nil then
    dbgridfocus.SetFocus
  else if (tsEntrada.TabVisible) then
    oEntrada.DbGrid.SetFocus;



  // oMofo.oTable.First;

end;

procedure TFrmTriagem_Edita.FormActivate(Sender: TObject);
begin
  // inherited;
  if (AdoLote = nil) then
  begin
    exit;
  end;
  ConsultaExecute(nil);

end;

procedure TFrmTriagem_Edita.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin

  inherited;
  //
end;

procedure TFrmTriagem_Edita.FormCreate(Sender: TObject);
var
  ano, i: integer;
begin
  // configurações
  { RgTipoCacau.Columns := 4;
    RgTipoCacau.ItemIndex := 3;

    RgTipoCacau.Items.Add('ulk');
    RgTipoCacau.Items.Add('Fino');
    RgTipoCacau.Items.Add('Dalton');
    RgTipoCacau.Items.Add('Todos');
  }
  Conversao := 30;
  So_Um_Registro := true;
  DBGMestre.OnEnter := DBGMestreEnter;

  pcMovimento.OnEnter := pcMovimentoEnter;
  tsEntrada.OnEnter := dbgEntradaEnter;
  dbgEntrada.OnEnter := dbgEntradaEnter;

  tsAprove.OnEnter := DBGAproveEnter;
  DBGAprove.OnEnter := DBGAproveEnter;

  tsCatagem.OnEnter := DBGCatagemEnter;
  DBGCatagem.OnEnter := DBGCatagemEnter;

  tsMofo.OnEnter := DBGMofoEnter;
  DBGMofo.OnEnter := DBGMofoEnter;

  pcMovimento.TabIndex := 0;
  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  ano := ano - 12;
  for i := 0 to 20 do
    CbSafra.Items.Add(INTTOSTR(ano + i));
  CbSafra.ItemIndex := CbSafra.Items.IndexOf(INTTOSTR(ano + 12));

  Preencha_CbSetores(TCustomComboBox(CBSetores));

  CrieTabelasProvisoria();

end;

procedure TFrmTriagem_Edita.FormDestroy(Sender: TObject);
begin
  if EditeEntrada <> nil then
    EditeEntrada.Destroy;

  if (EditeAprove <> nil) then
    EditeAprove.Destroy;
  if (EditeCatagem <> nil) then
    EditeCatagem.Destroy;
  if (EditeMofo <> nil) then
    EditeMofo.Destroy;

  if (oMestre <> nil) then
    oMestre.Destroy;

  if (oEntrada <> nil) then
    oEntrada.Destroy;

  if (oAprove <> nil) then
    oAprove.Destroy;

  if (oCatagem <> nil) then
    oCatagem.Destroy;
  if (oMofo <> nil) then
    oMofo.Destroy;

  inherited;

end;

procedure TFrmTriagem_Edita.SairExecute(Sender: TObject);
begin
  inherited;
  Close;
end;

procedure TFrmTriagem_Edita.SairUpdate(Sender: TObject);
begin
  inherited;
  if DsDados.DataSet <> nil then
  begin
    if (DsDados.DataSet.State in dsEditModes) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmTriagem_Edita.DataVaziaSetText(Sender: TField;
  const Text: String);
begin

  if Trim(Text) = '/  /' then
    Sender.Clear
  else
    Sender.AsString := Text;

end;

procedure TFrmTriagem_Edita.ValideData(Sender: TField);
begin
  with (Sender as TDateField) do
  begin
    if (DataSet.State in [dsInsert]) then
      exit;
    if (uppercase(DataSet.Name) <> 'MOFO') and (Value = DataVazia()) then
      exit;

    if (uppercase(DataSet.Name) <> 'MOFO') and (Trim(Text) = '/  /') then
    begin
      Value := DataVazia();
      exit;
    end;

    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin
      if (uppercase(DisplayName) = 'DTA_ENT') then
      begin

        if (DataSet.FieldByName('APRONTE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Apronte', []);
        if (Value < DataSet.FieldByName('APRONTE').asDateTime) then
        begin
          raise EInvalidOp.CreateFmt('DTA_ENT > APRONTE??', []);
        end;
      end
      else
      if (uppercase(DisplayName) = 'APRONTE') then
      begin

        if (DataSet.FieldByName('DTA_ENT').asDateTime <> DataVazia) and
          (Value > DataSet.FieldByName('DTA_ENT').asDateTime) then
          raise EInvalidOp.CreateFmt('APRONTE > DATA_ENT', []);
        if (DataSet.FieldByName('APRONTE').asDateTime <=
          oMestre.otable.FieldByName('TRANSP').asDateTime) then
          raise EInvalidOp.CreateFmt('APRONTE <= DATA COLHEITA??', []);

      end
      else
      if (uppercase(DisplayName) = 'DTA_CATAG') then
      begin
        if (oMestre.otable.FieldByName('DTA_ENT').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Entrada', []);
        if (Value < oMestre.otable.FieldByName('DTA_ENT').asDateTime) then
          raise EInvalidOp.CreateFmt('CATAGEM < Data Entrada??', []);
      end;

    end
    else if (uppercase(DataSet.Name) = 'APROVE') then
    begin
      if (uppercase(DisplayName) = 'DTA_APROVE') then
      begin
        if (oMestre.otable.FieldByName('APRONTE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Apronte', []);
        if (Value < oMestre.otable.FieldByName('APRONTE').asDateTime) then
          raise EInvalidOp.CreateFmt('APROVE > APRONTE??', []);
      end;
      if (uppercase(DisplayName) = 'DTA_BULK') then
      begin
        if (oMestre.otable.FieldByName('APRONTE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Apronte', []);
        if (DataSet.FieldByName('DTA_APROVE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Aprove', []);
        if (DataSet.FieldByName('DESAPROVE').AsFloat = 0) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro quant Desaprove', []);
        if (Value < DataSet.FieldByName('DTA_APROVE').asDateTime) then
          raise EInvalidOp.CreateFmt('Data Dep.Bulk > dta Aprove??', []);
      end;
    end
    else if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
      if (uppercase(DisplayName) = 'DTA_CATAG') then
      begin
        if (oMestre.otable.FieldByName('DTA_APROVE').asDateTime = DataVazia())
        then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Aprove', []);
        if (Value < oMestre.otable.FieldByName('DTA_APROVE').asDateTime) then
          raise EInvalidOp.CreateFmt('CATAG > Data Aprove??', []);
      end;
      if (uppercase(DisplayName) = 'DTA_RES') then
      begin
        if (DataSet.FieldByName('PEQ').AsFloat = 0) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro quant Amend.Peq', []);
        if (Value < DataSet.FieldByName('DTA_CATAG').asDateTime) then
          raise EInvalidOp.CreateFmt('Data Dep.Bulk > dta Catagem??', []);
      end;
    end
    else if (uppercase(DataSet.Name) = 'MOFO') then
    begin
      if (Value <> DataVazia()) then
      begin
        if (uppercase(DisplayName) = 'DTA_MOFO') then
        begin
          if (oMestre.otable.FieldByName('DTA_CATAG').asDateTime = DataVazia())
          then
            raise EInvalidOp.CreateFmt('Preencha Primeiro Data Catagem', []);
          if (Value < oMestre.otable.FieldByName('APRONTE').asDateTime) then
            raise EInvalidOp.CreateFmt('MOFO > DTA CATAG??', []);
        end;
      end;
    end;

  end;

end;

procedure TFrmTriagem_Edita.ValideQuant(Sender: TField);
var
  dif, soma: double;
begin
  with (Sender as TFloatField) do
  begin
    if (DataSet.State in [dsInsert]) then
      exit;
    if (Value = 0) then
      exit;
    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin // kg_faz
      if (uppercase(DisplayName) = 'KG_ENT') then
      begin
        if (DataSet.FieldByName('KG_FAZ').AsFloat = 0) then
          raise EInvalidOp.CreateFmt
            ('Preencha Primeiro Quantidade Apronte', []);
        if (Value = 0) then
          exit;
        dif := ptRound((Value - DataSet.FieldByName('KG_FAZ').AsFloat) /
          DataSet.FieldByName('KG_FAZ').AsFloat, 2);
        if dif < 0 then
          dif := dif * -1;
        if (dif > 0.05) then
          if not(MessageDlg('Diferenca Entre KG_FAZ E KG_ENT > ' +
            floattostr(dif) + ' . Confirma?', mtConfirmation, [mbYes, mbNo], 0)
            = mrYes) then
          begin
            exit;
          end
          else
            raise EInvalidOp.CreateFmt('dif  KG_FAZ E KG_ENT', []);
      end;
      // novo
      if (uppercase(DisplayName) = 'PO') then
      begin
        soma := Value;
        if (soma > oMestre.otable.FieldByName('KG_ENT').AsFloat) then
          raise EInvalidOp.CreateFmt('PO  > ENTRADA ??', []);
      end;

    end;
    if (uppercase(DataSet.Name) = 'APROVE') then
    begin
      if (oMestre.otable.FieldByName('KG_ENT').AsFloat = 0) then
        raise EInvalidOp.CreateFmt
          ('Preencha Primeiro Quant Entrada Deposito', []);
      soma := 0;
      if (uppercase(DisplayName) = 'APROVE') then
      begin
        soma := DataSet.FieldByName('DESAPROVE').AsFloat + Value;
      end;
      if (uppercase(DisplayName) = 'DESAPROVE') then
      begin
        soma := DataSet.FieldByName('APROVE').AsFloat + Value;
      end;
      if (soma > oMestre.otable.FieldByName('KG_ENT').AsFloat) then
        raise EInvalidOp.CreateFmt('APROVE + DESAPROVE > KG_ENT ??', []);
    end;
    if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
      if (oMestre.otable.FieldByName('APROVE').AsFloat = 0) then
        raise EInvalidOp.CreateFmt('Preencha Primeiro Quant Aprovada', []);
      soma := 0;
      if (uppercase(DisplayName) = 'BOM') then
      begin
        soma := DataSet.FieldByName('PO').AsFloat + DataSet.FieldByName('PEQ')
          .AsFloat + Value;
      end;
      if (uppercase(DisplayName) = 'PEQ') then
      begin
        soma := DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PO')
          .AsFloat + Value;
      end;
      if (uppercase(DisplayName) = 'PO') then
      begin
        soma := DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PEQ')
          .AsFloat + Value;
      end;

      if (soma > oMestre.otable.FieldByName('APROVE').AsFloat) then
        raise EInvalidOp.CreateFmt('(PADRAO + AM.PEQ + PO)  > APROVE ??', []);

    end;
    if (uppercase(DataSet.Name) = 'MOFO') then
    begin
      if (uppercase(DisplayName) = 'MOFO') then
      begin
        if (oMestre.otable.FieldByName('BOM').AsFloat = 0) then
          raise EInvalidOp.CreateFmt
            ('Preencha Primeiro (CLASSIFICADO) Quant BOM CATADO ', []);
        soma := Value;
        if (soma > oMestre.otable.FieldByName('BOM').AsFloat) then
          raise EInvalidOp.CreateFmt('MOFO/INSET  > CLASSIFICADO ??', []);

      end;
    end;

  end;

end;

procedure TFrmTriagem_Edita.GeralBeforePost(DataSet: TDataSet);
var
  soma: double;
begin
  if DataSet.State in [dsInsert] then
    exit;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

  if (uppercase(DataSet.Name) = 'ENTRADA') then
  begin
    if (DataSet.FieldByName('APRONTE').asDateTime = DataVazia) and
      (DataSet.FieldByName('KG_FAZ').AsFloat <> 0) then
    begin
      Showmessage('Erro:Data Apronte Vazia');
      DataSet.Cancel;
      Abort;
      exit;
    end;
    if (DataSet.FieldByName('APRONTE').asDateTime <> DataVazia) and
      (DataSet.FieldByName('KG_FAZ').AsFloat = 0) then
    begin
      Showmessage('Erro:Kg_Faz = zeros??');
      DataSet.Cancel;
      Abort;
      exit;
    end;

    if (DataSet.FieldByName('DTA_ENT').asDateTime = DataVazia) and
      (DataSet.FieldByName('KG_ENT').AsFloat <> 0) then
    begin
      Showmessage('Erro:Data Deposito Vazia');
      DataSet.Cancel;
      Abort;
      exit;
    end;
    if (DataSet.FieldByName('DTA_ENT').asDateTime <> DataVazia) and
      (DataSet.FieldByName('KG_ENT').AsFloat = 0) then
    begin
      Showmessage('Erro:Kgs Deposito 0??');
      DataSet.Cancel;
      Abort;
      exit;
    end;

  end
  else if (uppercase(DataSet.Name) = 'APROVE') then
  begin
    // apronte e kg_faz ficaram fora
    soma := DataSet.FieldByName('APROVE').AsFloat +
      DataSet.FieldByName('DESAPROVE').AsFloat;
    if (soma = 0) then
    begin
      DataSet.FieldByName('DTA_APROVE').asDateTime := DataVazia;
      DataSet.FieldByName('DTA_BULK').asDateTime := DataVazia;
    end
    else
    begin
      if (soma > oMestre.otable.FieldByName('KG_ENT').AsFloat) then
      begin
        Showmessage
          ('Erro: Soma Aprove + Desaprove > Kilos Entrada em Deposito');
        DataSet.Cancel;
        Abort;
        exit;
      end;
      if (DataSet.FieldByName('DTA_APROVE').asDateTime = DataVazia) and
        ((DataSet.FieldByName('APROVE').AsFloat + DataSet.FieldByName
        ('DESAPROVE').AsFloat) = 0) then
      begin
        Showmessage('dta Aprove Vazia');
        DataSet.Cancel;
        Abort;
        exit;
      end;
      if (DataSet.FieldByName('DTA_APROVE').asDateTime <> DataVazia) and
        ((DataSet.FieldByName('APROVE').AsFloat + DataSet.FieldByName
        ('DESAPROVE').AsFloat) = 0) then
      begin
        Showmessage
          ('Valores (Aprove e Desaprove) > 0  e DTA APROVE Não Vazio??');
        DataSet.Cancel;
        Abort;
        exit;
      end;
    end;
  end
  else if (uppercase(DataSet.Name) = 'CATAGEM') then
  begin
    soma := DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PEQ')
      .AsFloat + DataSet.FieldByName('PO').AsFloat;
    if (soma = 0) then
    begin
      DataSet.FieldByName('DTA_CATAG').asDateTime := DataVazia;
      DataSet.FieldByName('DTA_RES').asDateTime := DataVazia;
    end
    else
    begin
      if (soma <> oMestre.otable.FieldByName('APROVE').AsFloat) then
      begin
        Showmessage('Erro:Soma Catagem <> kgs Aprove');
        DataSet.Cancel;
        Abort;
        exit;
      end;
      if (DataSet.FieldByName('DTA_CATAG').asDateTime = DataVazia) and
        ((DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PEQ')
        .AsFloat) = 0) then
      begin
        Showmessage('dta CAtagem Vazia??');
        DataSet.Cancel;
        Abort;
        exit;
      end;
      if (DataSet.FieldByName('DTA_CATAG').asDateTime <> DataVazia) and
        ((DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PEQ')
        .AsFloat) = 0) then
      begin
        Showmessage('Valores Padrao + Peq = 0 ??');
        DataSet.Cancel;
        Abort;
        exit;
      end;

    end;
  end
  else if (uppercase(DataSet.Name) = 'MOFO') then
  begin
    // apronte e kg_faz ficaram fora
    soma := DataSet.FieldByName('MOFO').AsFloat;
    if (soma > oMestre.otable.FieldByName('BOM').AsFloat) then
    begin
      Showmessage('Erro:Mofo > kgs Padrao ');
      DataSet.Cancel;
      Abort;
      exit;
    end;

    { if (DataSet.FieldByName('DTA_MOFO').asDateTime <> DataVazia) and
      (DataSet.FieldByName('MOFO').AsFloat = 0) then
      begin
      Showmessage('Erro:Mofo/insetos = zeros??');
      DataSet.Cancel;
      Abort;
      exit;
      end; }

    if (DataSet.FieldByName('DTA_MOFO').asDateTime = DataVazia) and
      (DataSet.FieldByName('MOFO').AsFloat <> 0) then
    begin
      Showmessage('Erro:Data Descarte Vazia');
      DataSet.Cancel;
      Abort;
      exit;
    end;

  end;

  // gravação
  with DataSet do
  begin
    oMestre.otable.Edit;
    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin
      // apronte e kg_faz ficaram fora
      oMestre.otable.FieldByName('APRONTE').asDateTime :=
        DataSet.FieldByName('APRONTE').asDateTime;
      oMestre.otable.FieldByName('KG_FAZ').AsFloat :=
        DataSet.FieldByName('KG_FAZ').AsFloat;
      oMestre.otable.FieldByName('DTA_ENT').asDateTime :=
        DataSet.FieldByName('DTA_ENT').asDateTime;
      oMestre.otable.FieldByName('KG_ENT').AsFloat :=
        DataSet.FieldByName('KG_ENT').AsFloat;
      oMestre.otable.FieldByName('DTA_CATAG').asDateTime :=
        DataSet.FieldByName('DTA_CATAG').asDateTime;
      oMestre.otable.FieldByName('PO').AsFloat :=
        DataSet.FieldByName('PO').AsFloat;

    end
    else if (uppercase(DataSet.Name) = 'APROVE') then
    begin
      // apronte e kg_faz ficaram fora
      oMestre.otable.FieldByName('DTA_APROVE').asDateTime :=
        DataSet.FieldByName('DTA_APROVE').asDateTime;
      oMestre.otable.FieldByName('APROVE').AsFloat :=
        DataSet.FieldByName('APROVE').AsFloat;
      oMestre.otable.FieldByName('DESAPROVE').AsFloat :=
        DataSet.FieldByName('DESAPROVE').AsFloat;
      oMestre.otable.FieldByName('DTA_BULK').asDateTime :=
        DataSet.FieldByName('DTA_BULK').asDateTime;
    end
    else if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
      // apronte e kg_faz ficaram fora
      oMestre.otable.FieldByName('DTA_CATAG').asDateTime :=
        DataSet.FieldByName('DTA_CATAG').asDateTime;
      oMestre.otable.FieldByName('BOM').AsFloat :=
        DataSet.FieldByName('BOM').AsFloat;
      oMestre.otable.FieldByName('PEQ').AsFloat :=
        DataSet.FieldByName('PEQ').AsFloat;
      oMestre.otable.FieldByName('PO').AsFloat :=
        DataSet.FieldByName('PO').AsFloat;
      oMestre.otable.FieldByName('DTA_RES').asDateTime :=
        DataSet.FieldByName('DTA_RES').asDateTime;
    end
    else if (uppercase(DataSet.Name) = 'MOFO') then
    begin
      // apronte e kg_faz ficaram fora
      oMestre.otable.FieldByName('DTA_MOFO').asDateTime :=
        DataSet.FieldByName('DTA_MOFO').asDateTime;
      oMestre.otable.FieldByName('MOFO').AsFloat :=
        DataSet.FieldByName('MOFO').AsFloat;
    end
    else
    begin
      oMestre.otable.Cancel;
      exit;
    end;
    if (oMestre.otable.FieldByName('EDITADO').AsInteger = -1) then
      oMestre.otable.FieldByName('EDITADO').AsInteger := 1
    else
      oMestre.otable.FieldByName('EDITADO').AsInteger :=
        oMestre.otable.FieldByName('EDITADO').AsInteger + 1;

    // GraveRegistro(oMestre.oTable, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
    oMestre.otable.Post;
  end;

end;

procedure TFrmTriagem_Edita.GeralNewRecord(DataSet: TDataSet);
var
  i: integer;
begin
  with DataSet do
  begin
    for i := 0 to DataSet.Fields.Count - 1 do
    begin
      if (oMestre.otable.FieldDefs.IndexOf(DataSet.Fields[i].DisplayName) < 0)
      then
        continue;
      DataSet.FieldByName(DataSet.Fields[i].DisplayName).Value :=
        oMestre.otable.FieldByName(DataSet.Fields[i].DisplayName).Value;
    end;
    FieldByName('ID').AsInteger := 1;
  end;

end;

procedure TFrmTriagem_Edita.TRiag_movBeforeDelete(DataSet: TDataSet);
begin
  if not(MessageDlg('Confirma Delete?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
  if (oEntrada.otable.RecordCount > 0) then
    oEntrada.otable.Delete;
  if (oAprove.otable.RecordCount > 0) then
    oAprove.otable.Delete;
  if (oCatagem.otable.RecordCount > 0) then
    oCatagem.otable.Delete;
  if (oMofo.otable.RecordCount > 0) then
    oMofo.otable.Delete;
  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');

end;

procedure TFrmTriagem_Edita.dbgEntradaEnter(Sender: TObject);
begin
  DsDados := dsEntrada;
  editedados := EditeEntrada;

end;

procedure TFrmTriagem_Edita.DBGMestreEnter(Sender: TObject);
begin

  DsDados := dsMestre;
  editedados := nil;

end;

procedure TFrmTriagem_Edita.DBGMofoEnter(Sender: TObject);
begin
  DsDados := dsMofo;
  editedados := EditeMofo;

end;

procedure TFrmTriagem_Edita.DataSetDelete1Update(Sender: TObject);
begin
  { if (DsDados <> nil) and (DsDados.DataSet <> nil) then
    begin
    if (uppercase(DsDados.DataSet.Name) <> 'TRIAG_MOV') then
    (Sender as TAction).enabled := false
    else
    (Sender as TAction).enabled := DsDados.DataSet.CanModify and
    not(DsDados.DataSet.Bof and DsDados.DataSet.eof) and
    not(DsDados.DataSet.State in [dsEdit, dsInsert])
    end
    else }
  (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem_Edita.DataSetEdit1Update(Sender: TObject);
begin
  if (editedados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := not(DsDados.DataSet.State in [dsEdit])
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem_Edita.DataSetInsert1Update(Sender: TObject);
begin
  (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem_Edita.DBGAproveEnter(Sender: TObject);
begin

  DsDados := dsAprove;
  editedados := EditeAprove;

end;

procedure TFrmTriagem_Edita.DBGCatagemEnter(Sender: TObject);
begin

  DsDados := dsCatagem;
  editedados := EditeCatagem;

end;

procedure TFrmTriagem_Edita.RecalculeExecute(Sender: TObject);
var
  bMark: TBytes;
  strwhere, str: string;
  strtipoprod: string;
  setor: string;
  tipoprod: integer;
  // adoProd, adoSegue, adoLote: TAdoDataset;
  tfiltro_mestre: TDataSetNotifyEvent;
  oAltere: TAltereLote;
begin

  oMestre.otable.DisableControls;
  tfiltro_mestre := oMestre.otable.AfterScroll;
  oMestre.otable.AfterScroll := nil;
  bMark := oMestre.otable.GetBookmark;
  try
    oAltere := TAltereLote.Create;
    oAltere.AltereTodos(oMestre.otable, AdoLote, AdoProduto, AdoSegue);
    oAltere.Destroy;
  finally
    oMestre.otable.AfterScroll := tfiltro_mestre;
    oMestre.otable.GotoBookmark(bMark);
    oMestre.otable.EnableControls;
  end;

end;

procedure TFrmTriagem_Edita.RecalculeUpdate(Sender: TObject);
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) and
    (uppercase(DsDados.DataSet.Name) = 'TRIAG_MOV') and
    (DsDados.DataSet.State in [dsBrowse]) then
  begin
    // if (DsDados.DataSet.FieldbyName('EDITADO').AsInteger <> -1) then
    (Sender as TAction).enabled := true
    // else
    // (Sender as TAction).enabled := false;
  end
  else
    (Sender as TAction).enabled := false;

end;

{ exemplo sql
  SELECT      SUM(iif(tipoprod = 0,quant,(desaprove+peq))) as ulk,
  SUM(iif((tipoprod = 1), bom ,0 )) as fino,SUM(iif((tipoprod = 1),iif(bom =0,aprove,0),0 )) as fino_catar ,
  SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
  FROM            produto
  WHERE       datap between  ctod('04/01/2015') and ctod('07/31/2015')
}

end.
