unit FFrmTriagem;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, uFormPad, Vcl.Menus, Vcl.ImgList,
  Vcl.DBActns, System.Actions, Vcl.ActnList, Data.DB, Vcl.StdCtrls,
  Vcl.ComCtrls, Vcl.Grids, Vcl.DBGrids, Vcl.ExtCtrls, Vcl.ToolWin, funcoes_prev,
  ntableado, ADODB, faltereLoteProduto,
  Vcl.Buttons, funcoes_server, Eventos_SetGet_text, funcoes_uti, funcoes_edite;

type
  TFrmTriagem = class(TFrmPadrao1)
    Panel1: TPanel;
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
  private
    { Private declarations }
    oMestre, oEntrada, oAprove, oCatagem, oMofo: TAdoFiltroEspecial;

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

  public
    { Public declarations }
  end;
const
_NOVOID = 'ID_LOTE';
var
  FrmTriagem: TFrmTriagem;

implementation

uses u_dmadofinan;
{$R *.dfm}
const Tipoprod_mestre = 3;

procedure TFrmTriagem.ConsultaExecute(Sender: TObject);

  function Monte_Tabela_Triag_mov(strwhere, strtipoprod: string): Boolean;
  var
    oQuery, osegue: TAdoDataset;
    str: string;
    apronte, dta_ent, dta_aprove, dta_Catag, dta_mofo, transp: Tdate;
    dta_bulk, dta_res : Tdate;
    kg_faz, kg_ent: double;
    aprove, desaprove: double;
    bom, peq, po: double;
    mofo: double;
    benef, natura: double;
    totdalton,totfino : double;
    tipoprod_lote, tipoprod_novo : integer;
  begin

    oQuery := TAdoDataset.Create(self);
    osegue := TAdoDataset.Create(self);
    str := 'SELECT * FROM SEGUE WHERE ' + strwhere;
    osegue := DevolveQuery(str, dmadofinan.Path_escritor, '', osegue);
    str := 'SELECT * FROM TRIAG_MOV WHERE ' + strwhere;
    qrTRIAG_MOV := DevolveQuery(str, dmadofinan.Path_escritor, '', qrTRIAG_MOV);

    if strtipoprod <> '' then
      strwhere := strwhere + ' AND ' + strtipoprod;

    str := 'SELECT * FROM LOTE WHERE ' + strwhere;

    oQuery := DevolveQuery(str, dmadofinan.Path_escritor, '', oQuery);

    while not oQuery.Eof do
    begin

      qrTRIAG_MOV.Filtered := false;
      qrTRIAG_MOV.Filter := 'ID_LOTE = ' + oQuery.FieldByName(_NOVOID).AsString;
      qrTRIAG_MOV.Filtered := true;
      if (qrTRIAG_MOV.RecordCount > 0) then
      begin
        oQuery.Next;
        continue;
      end;

      tipoprod_lote := oQuery.FieldByName('TIPOPROD').AsInteger;
      tipoprod_novo := -1;//oQuery.FieldByName('TIPOPROD').AsInteger;
     // totdalton := 0;
     // totfino := 0;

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
      // se for 0 é bulk nao coloca nada
      // se for 21 é vassoura ...não coloca nada

      osegue.Filtered := false;
      osegue.Filter := '(SAFRA = ' + QuotedStr(oQuery.FieldByName('SAFRA')
        .AsString) + ') AND ' + '(PROD = ' +
        QuotedStr(oQuery.FieldByName('PROD').AsString) + ') AND ' + '(SETOR = '
        + QuotedStr(oQuery.FieldByName('SETOR').AsString) + ') AND ' +
        '(LOTE = ' + QuotedStr(oQuery.FieldByName('LOTE').AsString) + ')';
      osegue.Filtered := true;
      while not osegue.Eof do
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
              dta_res := dta_catag;
            end;
          4, 24:
            begin
              po := po + osegue.FieldByName('QUANT').AsFloat;
              dta_Catag := osegue.FieldByName('DATA').asDateTime;
            end;
          5, 25:
            begin
              mofo := mofo + osegue.FieldByName('QUANT').AsFloat;
              dta_mofo := osegue.FieldByName('DATA').asDateTime;
            end;
        end;

        case osegue.FieldByName('TIPOPROD').AsInteger of
          11,20,22,23,24,25:
            begin
              if (tipoProd_lote <> 11) then
                   ShowMessage('Incompative DALTON SETOR: '+
                   osegue.FieldByName('SETOR').AsString+ ' SAFRA:'+
                          osegue.FieldByName('SAFRA').AsString +'LOTE:'+
                          osegue.FieldByName('LOTE').AsString);

            end;
          1,10,2,3,4,5:
            begin
              //if (tipoprod_novo <> 11) then
              if (tipoprod_lote <> 1) then
                   ShowMessage('Incompative FINO SETOR: '+
                   osegue.FieldByName('SETOR').AsString+ ' SAFRA:'+
                          osegue.FieldByName('SAFRA').AsString +'LOTE:'+
                          osegue.FieldByName('LOTE').AsString);
                tipoprod_novo := 1; //FINO
                totfino := totfino + osegue.FieldByName('QUANT').AsFloat;
            end;
          21:
            begin
              if (tipoprod_lote <> 21) then
                   ShowMessage('Incompative VASSOURA SETOR: '+
                   osegue.FieldByName('SETOR').AsString+ ' SAFRA:'+
                          osegue.FieldByName('SAFRA').AsString +'LOTE:'+
                          osegue.FieldByName('LOTE').AsString);
              tipoprod_novo := 21; //VASOURA
            end;
          61, 62:
            begin
               tipoprod_novo := osegue.FieldByName('TIPOPROD').AsInteger; //fapesb
            end;
          0:
            begin
              if (tipoprod_lote <> 0) then
                   ShowMessage('Incompative BULK SETOR: '+
                   osegue.FieldByName('SETOR').AsString+ ' SAFRA:'+
                          osegue.FieldByName('SAFRA').AsString +'LOTE:'+
                          osegue.FieldByName('LOTE').AsString);
               tipoprod_novo := 0; //BULK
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

      {if (tipoprod_novo <> tipoprod_lote) then
      begin
         if (tipoprod_novo = 1) or (tipoprod_novo = 11) then
         begin
            if totDalton > totfino then
               tipoprod_novo := 11
            else
               tipoprod_novo := 1;

         end;
         {oQuery.Edit;
         oQuery.FieldByName('TIPOPROD').AsInteger := tipoprod_novo;
         GraveRegistro(oQuery,dmadofinan.PATH_TRABALHO,'LOTE');
         oQuery.Post;
          }
      //end;


      qrTRIAG_MOV.Filtered := false;
      qrTRIAG_MOV.Append;
      qrTRIAG_MOV.FieldByName('ID_LOTE').AsInteger := oQuery.FieldByName(_NOVOID)
        .AsInteger;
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
      qrTRIAG_MOV.FieldByName('MOFO').AsFloat := mofo;
      qrTRIAG_MOV.FieldByName('NATURA').AsFloat := natura;
      qrTRIAG_MOV.FieldByName('BENEF').AsFloat := benef;
      qrTRIAG_MOV.FieldByName('EDITADO').AsInteger := 0;
      GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
      qrTRIAG_MOV.Post;

      // alterar classificação do lote em função do segue
      // e incluir vassoura como claass de lote


      oQuery.Next;

    end;

    oQuery.Destroy;
    osegue.Destroy;
  end;

var
  setor, safra: string;
  tipoprod: integer;
  str, strwhere, strtipoprod: string;

begin
  pcMovimento.TabIndex := 0;
  setor := '';
  if (trim(CBSetores.Text) <> '') then
  begin
    if CBSetores.ItemIndex <> -1 then
      setor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc
    else if (trim(CBSetores.Text) <> '') then
      setor := copy(CBSetores.Text, 1, 2);

  end;

  tipoprod := -1;
  if (RgTipoCacau.ItemIndex = 0) then
    tipoprod := 0 // bulk
  else if (RgTipoCacau.ItemIndex = 1) then
    tipoprod := 1 // fino
  else if (RgTipoCacau.ItemIndex = 2) then
    tipoprod := 11; // dalton

  if CbSafra.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar a Safra na Consulta');
    abort;
  end;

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

  QrMestre := TAdoDataset.Create(self);

  qrTRIAG_MOV := TAdoDataset.Create(self);

  strwhere := ' (safra = ' + QuotedStr(CbSafra.Items[CbSafra.ItemIndex]) +
    ') AND ' + ' (prod = ''  1'') ';
  if trim(setor) <> '' then
    strwhere := strwhere + ' AND ' + '(setor = ' + QuotedStr(setor) + ') ';

  strtipoprod := '';
  if tipoprod <> -1 then
  begin

    strtipoprod := '(TIPOPROD = ' + INTTOSTR(tipoprod) + ') ';
  end;

  Monte_Tabela_Triag_mov(strwhere, strtipoprod);

  if strtipoprod <> '' then
    strwhere := strwhere + ' AND ' + strtipoprod;

  str := 'SELECT * FROM TRIAG_MOV WHERE ' + strwhere +
    ' ORDER BY SAFRA,SETOR,LOTE';

  QrMestre := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', QrMestre);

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

  oMestre.oTable := QrMestre;
  oMestre.oTable.Name := 'TRIAG_MOV';
  oMestre.DbGrid := DBGMestre;
  dsMestre.DataSet := oMestre.oTable;
  oMestre.DbGrid.DataSource := dsMestre;
  oMestre.oTable.BeforeDelete := Triag_MovBeforeDelete;
  with oMestre do
  begin

    with oTable do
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

      oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
      oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    end;

    Campos.Clear;
{$IFDEF MLSA}
    Campos.AddValores('SETOR', 'Setor', 5, false, 0);
{$ENDIF}
    Campos.AddValores('SAFRA', 'Safra', 5, false, 0);

    Campos.AddValores('LOTE', 'Lote', 4, false, 0);

    Campos.AddValores('TIPOPROD', 'Tp Prod.',10 , false, 0);

    Campos.AddValores('TRANSP', 'Colheita', 10, false, 0);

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
  oMestre.oTable.AfterScroll := Filtro_Lote;
  oMestre.DBGrid.Columns[TIPOPROD_MESTRE].Title.Alignment :=
          taLeftJustify;
  oMestre.DBGrid.Columns[TIPOPROD_MESTRE].Width :=
          (oMestre.Campos.tamanho[TIPOPROD_MESTRE] * 6);
  oMestre.DBGrid.Columns[TIPOPROD_MESTRE].Alignment := taLeftJustify;


  oEntrada.oTable := QrEntrada;
  oEntrada.oTable.Name := 'ENTRADA';
  oEntrada.DbGrid := dbgEntrada;
  dsEntrada.DataSet := oEntrada.oTable;
  oEntrada.DbGrid.DataSource := dsEntrada;
  oEntrada.oTable.OnNewRecord := GeralNewRecord;
  oEntrada.oTable.BeforePost := GeralBeforePost;
  with oEntrada do
  begin
    Campos.AddValores('APRONTE', 'Secagem(dta)', 10, false, 0);
    Campos.AddValores('KG_FAZ', 'Secagem', 8, true, 0);
    Campos.AddValores('DTA_ENT', 'Deposito(dta)', 10, false, 0);
    Campos.AddValores('KG_ENT', 'Deposito', 8, true, 0);
  end;

  oEntrada.ConfigureDBGrid;

  oAprove.oTable := QrAprove;
  oAprove.oTable.Name := 'APROVE';
  oAprove.DbGrid := DBGAprove;
  dsAprove.DataSet := oAprove.oTable;
  oAprove.DbGrid.DataSource := dsAprove;
  oAprove.oTable.OnNewRecord := GeralNewRecord;
  oAprove.oTable.BeforePost := GeralBeforePost;

  with oAprove do
  begin
    Campos.AddValores('DTA_APROVE', 'Aprove(dta)', 10, false, 0);
    Campos.AddValores('APROVE', 'Aprove', 8, true, 0);
    Campos.AddValores('DESAPROVE', 'DesAprove', 8, true, 0);
    Campos.AddValores('DTA_BULK', 'Dep.Bulk(dta)', 10, false, 0);
  end;

  oAprove.ConfigureDBGrid;

  oCatagem.oTable := QrCatagem;
  oCatagem.oTable.Name := 'CATAGEM';
  oCatagem.DbGrid := DBGCatagem;
  dsCatagem.DataSet := oCatagem.oTable;
  oCatagem.DbGrid.DataSource := dsCatagem;
  oCatagem.oTable.OnNewRecord := GeralNewRecord;
  oCatagem.oTable.BeforePost := GeralBeforePost;
  with oCatagem do
  begin
    Campos.AddValores('DTA_CATAG', 'Catag(dta)', 10, false, 0);
    Campos.AddValores('BOM', 'Padrão', 8, true, 0);
    Campos.AddValores('PEQ', 'A.Peq.', 8, true, 0);
    Campos.AddValores('PO', 'Pó', 8, true, 0);
    Campos.AddValores('DTA_RES', 'Dep.Bulk(dta)', 10, false, 0);
  end;

  oCatagem.ConfigureDBGrid;

  oMofo.oTable := QrMofo;
  oMofo.oTable.Name := 'MOFO';
  oMofo.DbGrid := DBGMofo;
  dsMofo.DataSet := oMofo.oTable;
  oMofo.DbGrid.DataSource := dsMofo;
  oMofo.oTable.OnNewRecord := GeralNewRecord;
  oMofo.oTable.BeforePost := GeralBeforePost;
  with oMofo do
  begin
    Campos.AddValores('DTA_MOFO', 'Mofo(Dta)', 10, false, 0);
    Campos.AddValores('MOFO', 'Mofo/Inset', 8, true, 0);
  end;

  oMofo.ConfigureDBGrid;

  MonteEdite;

  oMestre.oTable.First;
  DsDados := dsMestre;
  // EditeDados := EditeMestre;

  oMestre.DbGrid.SetFocus;

end;

function TFrmTriagem.CrieTabelasProvisoria(): Boolean;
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

procedure TFrmTriagem.MonteEdite;
begin

  with oAprove do
  begin
    oTable.FieldByName('DTA_APROVE').OnValidate := ValideData;
    oTable.FieldByName('APROVE').OnValidate := ValideQuant;
    oTable.FieldByName('DESAPROVE').OnValidate := ValideQuant;
    oTable.FieldByName('DTA_BULK').OnValidate := ValideData;
  end;
  with oEntrada do
  begin
    oTable.FieldByName('DTA_ENT').OnValidate := ValideData;
    oTable.FieldByName('KG_ENT').OnValidate := ValideQuant;
  end;
  with oCatagem do
  begin
    oTable.FieldByName('DTA_CATAG').OnValidate := ValideData;
    oTable.FieldByName('BOM').OnValidate := ValideQuant;
    oTable.FieldByName('PEQ').OnValidate := ValideQuant;
    oTable.FieldByName('PO').OnValidate := ValideQuant;
    oTable.FieldByName('DTA_RES').OnValidate := ValideData;
  end;
  with oMofo do
  begin
    oTable.FieldByName('DTA_MOFO').OnValidate := ValideData;
    oTable.FieldByName('MOFO').OnValidate := ValideQuant;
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

    Cabecalho[Count - 1, 1] := dbgEntrada.Columns[kg_faz].Title.Caption;
    OEdite[Count - 1, 1] := CrieDBEDit(dbgEntrada.Columns[kg_ent]);
  end;

  EditeEntrada.ArmeEdicao;

  // linha 0 , posicao 0
  // EditeEntrada.OEdite[0, 0].TabStop := false;
    // linha 1 , posicao 0
  //  EditeEntrada.OEdite[0, 1].TabStop := false;
    // linha 1 , posicao 1
//    EditeMateriais.OEdite[1, 1].TabStop := false;
 //   EditeMateriais.OEdite[1, 2].TabStop := false;
    // linha 3 , posicao 1
  //  EditeMateriais.OEdite[3, 1].TabStop := false;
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

procedure TFrmTriagem.pcMovimentoEnter(Sender: TObject);
begin

  //DsDados := dsMestre;
  //editedados := nil;
end;


procedure TFrmTriagem.ConsultaUpdate(Sender: TObject);
begin
  inherited;
  if (editedados <> nil) and (editedados.Focused) then
  begin
    (Sender as TAction).enabled := false
  end
  else
    (Sender as TAction).enabled := true;

end;

procedure TFrmTriagem.Filtro_Lote(DataSet: TDataSet);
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

  oEntrada.oTable.Filtered := false;
  oEntrada.oTable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oEntrada.oTable.Filtered := true;
  if (oEntrada.oTable.RecordCount = 0) then
  begin
    oEntrada.oTable.Insert;
    oEntrada.oTable.Post;
  end;

  oAprove.oTable.Filtered := false;
  oAprove.oTable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oAprove.oTable.Filtered := true;
  if (oAprove.oTable.RecordCount = 0) then
  begin
    oAprove.oTable.Insert;
    oAprove.oTable.Post;
  end;

  // oAprove.oTable.First;

  oCatagem.oTable.Filtered := false;
  oCatagem.oTable.Filter := 'ID_LOTE = ' + DataSet.FieldByName
    ('ID_LOTE').AsString;
  oCatagem.oTable.Filtered := true;
  if (oCatagem.oTable.RecordCount = 0) then
  begin
    oCatagem.oTable.Insert;
    oCatagem.oTable.Post;
  end;

  // oCatagem.oTable.First;

  oMofo.oTable.Filtered := false;
  oMofo.oTable.Filter := 'ID_LOTE = ' + DataSet.FieldByName('ID_LOTE').AsString;
  oMofo.oTable.Filtered := true;
  if (oMofo.oTable.RecordCount = 0) then
  begin
    oMofo.oTable.Insert;
    oMofo.oTable.Post;
  end;

  // oMofo.oTable.First;

end;

procedure TFrmTriagem.FormCreate(Sender: TObject);
var
  ano, i: integer;
begin
// configurações
RgTipoCacau.Columns := 4;
RgTipoCacau.Items.Clear;
RgTipoCacau.Items.Add('Bulk');
RgTipoCacau.Items.Add('Fino');
RgTipoCacau.Items.Add('Dalton');
RgTipoCacau.Items.Add('Todos');
RgTipoCacau.ItemIndex := 3;


DBGMestre.OnEnter := DBGMestreEnter;

pcMovimento.OnEnter := pcMovimentoEnter;
tsEntrada.OnEnter := dbgEntradaEnter;
dbgEntrada.OnEnter := dbgEntradaEnter;

tsAprove.OnEnter := dbgAproveEnter;
dbgAprove.OnEnter := dbgAproveEnter;

tsCatagem.OnEnter := dbgCatagemEnter;
dbgCatagem.OnEnter := dbgCatagemEnter;

tsmofo.OnEnter := dbgmofoEnter;
dbgmofo.OnEnter := dbgmofoEnter;


  pcMovimento.TabIndex := 0;
  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  ano := ano - 12;
  for i := 0 to 20 do
    CbSafra.Items.Add(INTTOSTR(ano + i));
  CbSafra.ItemIndex := CbSafra.Items.IndexOf(INTTOSTR(ano + 12));

  Preencha_CbSetores(TCustomComboBox(CBSetores));


  // oMestre := TAdoFiltroEspecial.Create(self);

  CrieTabelasProvisoria();

end;

procedure TFrmTriagem.FormDestroy(Sender: TObject);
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

procedure TFrmTriagem.SairExecute(Sender: TObject);
begin
  inherited;
  Close;
end;

procedure TFrmTriagem.SairUpdate(Sender: TObject);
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


procedure TFrmTriagem.ValideData(Sender: TField);
begin
  with (Sender as TDateField) do
  begin
    if (DataSet.State in [dsInsert]) then exit;
    if (Value = DataVAzia()) then exit;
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
      begin
         if (Value > DataSet.FieldByName('DTA_ENT').asDateTime) then
             raise EInvalidOp.CreateFmt('APRONTE > DATA_ENT', []);
      end;
    end
    else if (uppercase(DataSet.Name) = 'APROVE') then
    begin
      if (uppercase(DisplayName) = 'DTA_APROVE') then
      begin
        if (oMestre.oTable.FieldByName('APRONTE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Apronte', []);
        if (Value < oMestre.oTable.FieldByName('APRONTE').asDateTime) then
            raise EInvalidOp.CreateFmt('APROVE > APRONTE??', []);
      end;
      if (uppercase(DisplayName) = 'DTA_BULK') then
      begin
        if (oMestre.oTable.FieldByName('APRONTE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Apronte', []);
        if (Dataset.FieldByName('DTA_APROVE').asDateTime = DataVazia()) then
             raise EInvalidOp.CreateFmt('Preencha Primeiro Data Aprove', []);
        if (Dataset.FieldByName('DESAPROVE').asFloat = 0) then
             raise EInvalidOp.CreateFmt('Preencha Primeiro quant Desaprove', []);
        if (Value < Dataset.FieldByName('DTA_APROVE').asDateTime) then
            raise EInvalidOp.CreateFmt('Data Dep.Bulk > dta Aprove??', []);
      end;
    end
    else if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
      if (uppercase(DisplayName) = 'DTA_CATAG') then
      begin
        if (oMestre.oTable.FieldByName('DTA_APROVE').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Aprove', []);
        if (Value < oMestre.oTable.FieldByName('DTA_APROVE').asDateTime) then
            raise EInvalidOp.CreateFmt('CATAG > Data Aprove??', []);
      end;
      if (uppercase(DisplayName) = 'DTA_RES') then
      begin
        if (Dataset.FieldByName('PEQ').asFloat = 0) then
             raise EInvalidOp.CreateFmt('Preencha Primeiro quant Amend.Peq', []);
        if (Value < Dataset.FieldByName('DTA_CATAG').asDateTime) then
            raise EInvalidOp.CreateFmt('Data Dep.Bulk > dta Catagem??', []);
      end;
    end
    else if (uppercase(DataSet.Name) = 'MOFO') then
    begin
      if (uppercase(DisplayName) = 'DTA_MOFO') then
      begin
        if (oMestre.oTable.FieldByName('DTA_CATAG').asDateTime = DataVazia()) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Data Catagem', []);
        if (Value < oMestre.oTable.FieldByName('APRONTE').asDateTime) then
            raise EInvalidOp.CreateFmt('MOFO > DTA CATAG??', []);
      end;
    end;

  end;

end;

procedure TFrmTriagem.ValideQuant(Sender: TField);
var
dif,soma : double;
begin
  with (Sender as TFloatField) do
  begin
     if (DataSet.State in [dsInsert]) then exit;
      if (Value = 0) then exit;
    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin                                  //kg_faz
      if (uppercase(DisplayName) = 'KG_ENT') then
      begin
         if (DataSet.FieldByName('KG_FAZ').asFloat = 0) then
            raise EInvalidOp.CreateFmt('Preencha Primeiro Quantidade Apronte', []);
        if (Value = 0) then exit;
        dif := ptRound((value - DataSet.FieldByName('KG_FAZ').asFloat)/DataSet.FieldByName('KG_FAZ').asFloat,2);
        if dif < 0 then dif := dif * -1;
        if (dif > 0.05) then
         if not(MessageDlg('Diferenca Entre KG_FAZ E KG_ENT > '+floattostr(dif)+' . Confirma?',
             mtConfirmation, [mbYes, mbNo], 0) = mrYes) then
          begin
            exit;
          end
          else
            raise EInvalidOp.CreateFmt('dif  KG_FAZ E KG_ENT', []);
      end;
    end;
    if (uppercase(DataSet.Name) = 'APROVE') then
    begin
      if (oMestre.oTable.FieldByName('KG_ENT').asFloat = 0) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Quant Entrada Deposito', []);
      soma := 0;
      if (uppercase(DisplayName) = 'APROVE') then
      begin
        soma := DAtaSet.FieldByName('DESAPROVE').asFloat + value;
      end;
      if (uppercase(DisplayName) = 'DESAPROVE') then
      begin
        soma := DAtaSet.FieldByName('APROVE').asFloat + value;
      end;
      if (soma > oMestre.oTable.FieldByName('KG_ENT').asFloat) then
            raise EInvalidOp.CreateFmt('APROVE + DESAPROVE > KG_ENT ??', []);
    end;
    if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
      if (oMestre.oTable.FieldByName('APROVE').asFloat = 0) then
          raise EInvalidOp.CreateFmt('Preencha Primeiro Quant Aprovada', []);
      soma := 0;
      if (uppercase(DisplayName) = 'BOM') then
      begin
         soma := DAtaSet.FieldByName('PO').asFloat + DAtaSet.FieldByName('PEQ').asFloat +  value;
      end;
      if (uppercase(DisplayName) = 'PEQ') then
      begin
         soma := DAtaSet.FieldByName('BOM').asFloat + DAtaSet.FieldByName('PO').asFloat +  value;
      end;
      if (uppercase(DisplayName) = 'PO') then
      begin
         soma := DAtaSet.FieldByName('BOM').asFloat + DAtaSet.FieldByName('PEQ').asFloat +  value;
      end;

      if (soma > oMestre.oTable.FieldByName('APROVE').asFloat) then
            raise EInvalidOp.CreateFmt('(PADRAO + AM.PEQ + PO)  > APROVE ??', []);

    end;
    if (uppercase(DataSet.Name) = 'MOFO') then
    begin
      if (uppercase(DisplayName) = 'MOFO') then
      begin
         if (oMestre.oTable.FieldByName('BOM').asFloat = 0) then
             raise EInvalidOp.CreateFmt('Preencha Primeiro (CLASSIFICADO) Quant BOM CATADO ', []);
         soma := value;
         if (soma > oMestre.oTable.FieldByName('BOM').asFloat) then
            raise EInvalidOp.CreateFmt('MOFO/INSET  > CLASSIFICADO ??', []);

      end;
    end;

  end;

end;

procedure TFrmTriagem.GeralBeforePost(DataSet: TDataSet);
var
soma : double;
begin
  if DataSet.State in [dsInsert] then exit;

  if not(MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin

    end
    else if (uppercase(DataSet.Name) = 'APROVE') then
    begin
       // apronte e kg_faz ficaram fora
       soma := DataSet.FieldByName('APROVE').AsFloat + DataSet.FieldByName('DESAPROVE').AsFloat;
       if (soma >  oMestre.oTable.FieldByName('KG_ENT').AsFloat) then
       begin
           ShowMessage('Erro: Soma Aprove + Desaprove > Kilos Entrada em Deposito');
            DataSet.Cancel;
            Abort;
            exit;
       end;
    end
    else if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
       soma := DataSet.FieldByName('BOM').AsFloat + DataSet.FieldByName('PEQ').AsFloat + DataSet.FieldByName('PO').AsFloat;
       if (soma <>  oMestre.oTable.FieldByName('APROVE').AsFloat) then
       begin
           ShowMessage('Erro:Soma Catagem <> kgs Aprove');
            DataSet.Cancel;
            Abort;
            exit;
       end;
    end
    else if (uppercase(DataSet.Name) = 'MOFO') then
    begin
       // apronte e kg_faz ficaram fora
       soma := DataSet.FieldByName('MOFO').AsFloat;
       if (soma >  oMestre.oTable.FieldByName('BOM').AsFloat) then
       begin
           ShowMessage('Erro:Mofo > kgs Padrao ');
            DataSet.Cancel;
            Abort;
            exit;
       end;



    end;




  // gravação
  with DataSet do
  begin
    oMestre.oTable.Edit;
    if (uppercase(DataSet.Name) = 'ENTRADA') then
    begin
       // apronte e kg_faz ficaram fora
       oMestre.oTable.FieldByName('DTA_ENT').AsDateTime := DataSet.FieldByName('DTA_ENT').AsDateTime;
       oMestre.oTable.FieldByName('KG_ENT').AsFloat := DataSet.FieldByName('KG_ENT').AsFloat;
    end
    else if (uppercase(DataSet.Name) = 'APROVE') then
    begin
       // apronte e kg_faz ficaram fora
       oMestre.oTable.FieldByName('DTA_APROVE').AsDateTime := DataSet.FieldByName('DTA_APROVE').AsDateTime;
       oMestre.oTable.FieldByName('APROVE').AsFloat := DataSet.FieldByName('APROVE').AsFloat;
       oMestre.oTable.FieldByName('DESAPROVE').AsFloat := DataSet.FieldByName('DESAPROVE').AsFloat;
    end
    else if (uppercase(DataSet.Name) = 'CATAGEM') then
    begin
       // apronte e kg_faz ficaram fora
       oMestre.oTable.FieldByName('DTA_CATAG').AsDateTime := DataSet.FieldByName('DTA_CATAG').AsDateTime;
       oMestre.oTable.FieldByName('BOM').AsFloat := DataSet.FieldByName('BOM').AsFloat;
       oMestre.oTable.FieldByName('PEQ').AsFloat := DataSet.FieldByName('PEQ').AsFloat;
       oMestre.oTable.FieldByName('PO').AsFloat := DataSet.FieldByName('PO').AsFloat;
    end
    else if (uppercase(DataSet.Name) = 'MOFO') then
    begin
       // apronte e kg_faz ficaram fora
       oMestre.oTable.FieldByName('DTA_MOFO').AsDateTime := DataSet.FieldByName('DTA_MOFO').AsDateTime;
       oMestre.oTable.FieldByName('MOFO').AsFloat := DataSet.FieldByName('MOFO').AsFloat;
    end
    else
    begin
       oMestre.oTable.Cancel;
       Exit;
    end;
    if (oMestre.oTable.FieldByName('EDITADO').AsInteger = -1) then
       oMestre.oTable.FieldByName('EDITADO').AsInteger := 1
    else
       oMestre.oTable.FieldByName('EDITADO').AsInteger := oMestre.oTable.FieldByName('EDITADO').AsInteger + 1;

    GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'TRIAG_MOV');
    oMestre.oTable.Post;
  end;



end;

procedure TFrmTriagem.GeralNewRecord(DataSet: TDataSet);
var
  i: integer;
begin
  with DataSet do
  begin
    for i := 0 to DataSet.Fields.Count - 1 do
    begin
      if (oMestre.oTable.FieldDefs.IndexOf(DataSet.Fields[i].DisplayName) < 0)
      then
        continue;
      DataSet.FieldByName(DataSet.Fields[i].DisplayName).Value :=
        oMestre.oTable.FieldByName(DataSet.Fields[i].DisplayName).Value;
    end;
    FieldByName('ID').AsInteger := 1;
  end;

end;

procedure TFrmTriagem.TRiag_movBeforeDelete(DataSet: TDataSet);
begin
 if not(MessageDlg('Confirma Delete?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;
if (oEntrada.oTable.RecordCount > 0) then
    oEntrada.oTable.Delete;
if (oAprove.oTable.RecordCount > 0) then
    oAprove.oTable.Delete;
if (oCatagem.oTable.RecordCount > 0) then
    oCatagem.oTable.Delete;
if (oMofo.oTable.RecordCount > 0) then
    oMofo.oTable.Delete;
DeleteRegistro(DataSet,dmadofinan.PATH_TRABALHO,'TRIAG_MOV');


end;




procedure TFrmTriagem.dbgEntradaEnter(Sender: TObject);
begin
  DsDados := dsEntrada;
  editedados := EditeEntrada;

end;

procedure TFrmTriagem.DBGMestreEnter(Sender: TObject);
begin

  DsDados := dsMestre;
  editedados := nil;

end;

procedure TFrmTriagem.DBGMofoEnter(Sender: TObject);
begin
  DsDados := dsMofo;
  editedados := EditeMofo;

end;

procedure TFrmTriagem.DataSetDelete1Update(Sender: TObject);
begin
  if (DsDados <> nil) and (DsDados.DataSet <> nil) then
  begin
    if (uppercase(DsDados.DataSet.Name) <> 'TRIAG_MOV') then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := DsDados.DataSet.CanModify and
        not(DsDados.DataSet.Bof and DsDados.DataSet.Eof) and
        not(DsDados.DataSet.State in [dsEdit, dsInsert])
  end
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem.DataSetEdit1Update(Sender: TObject);
begin
  if (editedados <> nil) and (DsDados <> nil) and (DsDados.DataSet <> nil) then
    (Sender as TAction).enabled := DsDados.DataSet.Active and
      DsDados.DataSet.CanModify and not(DsDados.DataSet.State in [dsEdit])
  else
    (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem.DataSetInsert1Update(Sender: TObject);
begin
  (Sender as TAction).enabled := false;

end;

procedure TFrmTriagem.DBGAproveEnter(Sender: TObject);
begin

  DsDados := dsAprove;
  editedados := EditeAprove;

end;

procedure TFrmTriagem.DBGCatagemEnter(Sender: TObject);
begin

  DsDados := dsCatagem;
  editedados := EditeCatagem;

end;

procedure TFrmTriagem.RecalculeExecute(Sender: TObject);
var
bmark : TBytes;
strwhere,str : string;
strtipoprod : string;
setor : string;
tipoprod :integer;
adoProd,adoSegue,adoLote:TAdoDAtaSet;
tfiltro_mestre : TDataSetNotifyEvent;
oaltere : TAltereLote;
oldcursor: TCursor;
begin

  setor := '';
  if (trim(CBSetores.Text) <> '') then
  begin
    if CBSetores.ItemIndex <> -1 then
      setor := TObjDoc(CBSetores.Items.Objects[CBSetores.ItemIndex]).tDoc
    else if (trim(CBSetores.Text) <> '') then
      setor := copy(CBSetores.Text, 1, 2);

  end;

  tipoprod := -1;
  if (RgTipoCacau.ItemIndex = 0) then
    tipoprod := 0 // bulk
  else if (RgTipoCacau.ItemIndex = 1) then
    tipoprod := 1 // fino
  else if (RgTipoCacau.ItemIndex = 2) then
    tipoprod := 11; // dalton

  if CbSafra.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar a Safra na Consulta');
    abort;
  end;

  strwhere := ' (safra = ' + QuotedStr(CbSafra.Items[CbSafra.ItemIndex]) +
    ') AND ' + ' (prod = ''  1'') ';
  if trim(setor) <> '' then
    strwhere := strwhere + ' AND ' + '(setor = ' + QuotedStr(setor) + ') ';

  strtipoprod := '';
  if tipoprod <> -1 then
  begin

    strtipoprod := '(TIPOPROD = ' + INTTOSTR(tipoprod) + ') ';
  end;

 // Monte_Tabela_Triag_mov(strwhere, strtipoprod);

  if strtipoprod <> '' then
    strwhere := strwhere + ' AND ' + strtipoprod;

  adoProd := TAdoDAtaSet.Create(nil);
  adoSegue := TAdoDAtaSet.Create(nil);
  adoLote := TAdoDAtaSet.Create(nil);

  str := 'SELECT * FROM PRODUTO WHERE ' + strwhere +
    ' ORDER BY SAFRA,SETOR,LOTE';
  adoProd := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoProd);

  str := 'SELECT * FROM SEGUE WHERE ' + strwhere +
    ' ORDER BY SAFRA,SETOR,LOTE';
  adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);

  str := 'SELECT * FROM LOTE WHERE ' + strwhere +
    ' ORDER BY SAFRA,SETOR,LOTE';
  adoLote := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoLote);



oMestre.oTable.DisableControls;
tfiltro_mestre := oMestre.oTable.AfterScroll;
oMestre.oTable.AfterScroll := nil;
bMark := oMestre.oTable.GetBookmark;
try
  oldcursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

oaltere := TAltereLote.create;
oaltere.AltereTodos(oMestre.oTable,adoLote,adoprod,adosegue);
oaltere.Destroy;
finally
  Screen.Cursor := oldcursor;
  oMestre.oTable.AfterScroll :=tfiltro_mestre;
  oMestre.oTable.GotoBookmark(bMark);
  oMestre.oTable.EnableControls;

end;
end;

procedure TFrmTriagem.RecalculeUpdate(Sender: TObject);
begin
    if  (DsDados <> nil) and (DsDados.DataSet <> nil)
         and (uppercase(DsDados.DataSet.Name) = 'TRIAG_MOV') and (DsDados.DataSet.State in [dsBrowse]) then
    begin
         //if (DsDados.DataSet.FieldbyName('EDITADO').AsInteger <> -1) then
            (Sender as TAction).enabled := true
         //else
          //  (Sender as TAction).enabled := false;
    end
    else
       (Sender as TAction).enabled := false;


end;








{  exemplo sql
SELECT      SUM(iif(tipoprod = 0,quant,(desaprove+peq))) as ulk,
SUM(iif((tipoprod = 1), bom ,0 )) as fino,SUM(iif((tipoprod = 1),iif(bom =0,aprove,0),0 )) as fino_catar ,
 SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
FROM            produto
WHERE       datap between  ctod('04/01/2015') and ctod('07/31/2015')
}

{
SELECT      SUM(iif(tipoprod = 0,quant, (desaprove+peq))) as ulk,
SUM(iif((tipoprod = 1), bom ,0 )) as fino,                           SUM(iif((tipoprod = 1),  iif(bom =0,aprove,0),iif((aprove =0)and(bom=0) ,kg_ent,0) )) as fino_catar ,
 SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
FROM            produto
WHERE       datap between  ctod('04/01/2015') and ctod('07/31/2015')

}

{
SELECT SUM(iif((tipoprod = 1), bom ,0 )) as fino,
SUM(     iif( (tipoprod = 1) and (bom =0) ,  iif (aprove <>0, aprove,  kg_ent )  ,  0   )    )  as fino_catar
FROM            produto
WHERE       datap between  ctod('04/01/2015') and ctod('07/31/2015')

}



end.

{
SELECT        SUM(quant) AS MLSAPARC
FROM            PFECHA
WHERE        (data BETWEEN ctod('04/01/2012') AND ctod('03/31/2013')) AND (prod = '  1') AND (alltrim(firma) = '01')


SELECT    SUM(iif(tipoprod = 0,(quant_FR),(desaprove+peq))) as ulk,SUM(iif(tipoprod = 21,(quant_fr+quant_ri),0)) as vassoura,
   SUM(iif((tipoprod = 1), bom ,0 )) as fino,SUM(iif((tipoprod = 1),iif(bom =0,aprove,0),0 )) as fino_catar ,
 SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
FROM            produto
WHERE       dataP between  ctod('04/01/2012') and ctod('03/31/2013')
 and prod = '  1'

}


{
em 21/07/2015
SELECT    SUM(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),quant_FR,0)) as ulk,SUM(iif(tipoprod = 21,(quant_fr),0)) as vassoura,
SUM(iif((tipoprod = 61) or (tipoprod = 62),(quant_fr),0)) as fapesb,
SUM(iif((tipoprod = 1)or(tipoprod=11),(desaprove+peq),0)) as bulk_defino,
SUM(quant_fr) as kg_empresa,

   SUM(iif((tipoprod = 1), bom ,0 )) as fino,SUM(iif((tipoprod = 1),iif(((bom+peq+po) =0),aprove,0),0 )) as fino_catar ,
SUM(iif((tipoprod = 1), po ,0 )) as po,
SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
FROM            produto
WHERE       dataP between  ctod('04/01/2011') and ctod('03/31/2012')
 and prod = '  1'


// tirando o do parceiro

SELECT    SUM(iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),quant_FR,0)) as ulk,SUM(iif(tipoprod = 21,(quant_fr),0)) as vassoura,
SUM(iif((tipoprod = 61) or (tipoprod = 62),(quant_fr),0)) as fapesb,
SUM(iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0)) as bulk_defino,
SUM(quant_fr) as kg_empresa,

   SUM(iif((tipoprod = 1), bom ,0 )) as fino,SUM(iif((tipoprod = 1),iif(((bom+peq+po) =0),aprove,0),0 )) as fino_catar ,
SUM(iif((tipoprod = 1), po ,0 )) as po,
SUM(iif((tipoprod = 11), bom ,0 )) as dalton,SUM(iif((tipoprod = 11),iif(bom =0,aprove,0),0 )) as dalton_catar
FROM            produto
WHERE       dataP between  ctod('04/01/2011') and ctod('03/31/2012')
 and prod = '  1'


}
