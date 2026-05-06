unit fComplementoAjustesInternos;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.ToolWin, Vcl.Grids,
  Vcl.DBGrids, Vcl.ExtCtrls, Vcl.ImgList, Data.DB, Vcl.DBActns, System.Actions,
  Vcl.ActnList, funcoes_conversao, ntableAdo, Adodb, funcoes_edite,
  funcoes_server, JSon, fAltereLoteProduto,
  Vcl.StdCtrls, eventos_setget_text, funcoes_novoselecao, funcoes_uti, funcoes_uti_API,
  System.ImageList;


type
  TfrmAjustesInternos = class(TForm)
    ActionList1: TActionList;
    actCalcule: TDataSetEdit;
    DataSetInsert1: TDataSetInsert;
    DataSetDelete1: TDataSetDelete;
    actDescalcule: TDataSetCancel;
    Consulta: TDataSetInsert;
    Sair: TDataSetInsert;
    Imprime: TDataSetInsert;
    dsmestre: TDataSource;
    ImageList1: TImageList;
    pngrid: TPanel;
    DBGMestre: TDBGrid;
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
    ToolButton13: TToolButton;
    ToolButton1: TToolButton;
    pnEdite: TPanel;
    ToolButton11: TToolButton;
    Panel1: TPanel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    dsDados: TDataSource;
    DataSource1: TDataSource;
    rgSituacao: TRadioGroup;
    actInserteOrigem: TDataSetInsert;
    acDesligueOrigem: TDataSetInsert;
    ToolButton12: TToolButton;
    ToolButton14: TToolButton;
    procedure FormCreate(Sender: TObject);
    procedure VendaLinkBeforePost(DataSet: TDataSet);
    procedure VendaLinkBeforeDelete(DataSet: TDataSet);
    procedure DataSetInsert1Execute(Sender: TObject);
    procedure ConsultaExecute(Sender: TObject);
    procedure actInserteOrigemUpdate(Sender: TObject);
    procedure actInserteOrigemExecute(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure FormDestroy(Sender: TObject);
    procedure DataSetDelete1Update(Sender: TObject);
    procedure DataSetDelete1Execute(Sender: TObject);
    procedure acDesligueOrigemExecute(Sender: TObject);
    procedure acDesligueOrigemUpdate(Sender: TObject);
    procedure actCalculeUpdate(Sender: TObject);
    procedure actDescalculeUpdate(Sender: TObject);
    procedure SairUpdate(Sender: TObject);
    procedure SairExecute(Sender: TObject);

    procedure SituacaoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure actCalculeExecute(Sender: TObject);
    procedure actDescalculeExecute(Sender: TObject);

  private

    oAltereLote: TAltereLote;

    adoVendaLink: TAdoDataSet;

    adovendaDisp: TAdoDataSet;
    function InclusaoNoBrowse(DataSet: TDataSet; Tipo: string): TAdoDataSet;
    function CalculeAlteracaoLote: Boolean;
    function DesCalculeAlteracaoLote: Boolean;

    { Private declarations }
  public
    EditeMestre, EditeDados: TArmeEdicao;

    oMestre: TAdoFiltroEspecial;
    procedure FiltroMestre;
    // procedure FiltrosDetalhes(DataSet : TDataSet);
    procedure MonteGrids;
    procedure MonteEdits;

    { Private declarations }
  public
    { Public declarations }
  end;

function SituacaoDesc(tcod: integer): string;
function DESC_NSituacao(tcod: String): integer;

var
  frmAjustesInternos: TfrmAjustesInternos;

const
  _NOVOID = 'ID_LOTE';

{UPDATE       SOBRACALC
SET id_lote = (VAL(safra) - 1980) * 10000000 + VAL(setor) * 100000 + VAL(lote) * 100 + VAL('  1')}


implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TfrmAjustesInternos.FiltroMestre;
begin
  //
end;

{
  compl   original
  10       7
  17       11
  18       15/16
}

procedure TfrmAjustesInternos.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := Cafree;
end;

procedure TfrmAjustesInternos.FormCreate(Sender: TObject);
var
  str: string;
  oquery: TAdoDataSet;
begin
  oAltereLote := TAltereLote.create;

  dtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  dtData2.Date := Date;
  adoVendaLink := TAdoDataSet.create(self);

  adoVendaLink := DevolveQuery
    ('SELECT SOBRA_LINK.*, 0 as complem FROM SOBRA_LINK where DATA_LINK BETWEEN '
    + 'CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date)) + ')' +
    ' and CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', adoVendaLink);

  oquery := TAdoDataSet.create(nil);
  oquery := DevolveQuery('SELECT id_CMP,complem FROM SOBRAS_NOVA  ',
    dmadofinan.PATH_TRABALHO, '', oquery);
  while not adoVendaLink.Eof do
  begin
    oquery.Filter := 'ID_CMP = ' + Inttostr(adoVendaLink.FieldbyName('ID_CMP')
      .AsInteger);
    oquery.Filtered := true;
    if oquery.RecordCount > 0 then
    begin
      adoVendaLink.Edit;
      adoVendaLink.FieldbyName('COMPLEM').AsInteger :=
        oquery.FieldbyName('COMPLEM').AsInteger;
      adoVendaLink.Post;
    end;
    adoVendaLink.Next;
  end;
  adoVendaLink.First;
  oQuery.Destroy;

  oMestre := TAdoFiltroEspecial.create(self);

  with oMestre do
  begin
    oTable := adoVendaLink; // 'TabCultura';

    dsmestre.DataSet := oTable;
    oTable.BeforePost := VendaLinkBeforePost;
    oTable.BeforeDelete := VendaLinkBeforeDelete;

    DbGrid := DBGMestre;
    DbGrid.DataSource := dsmestre;
  end;

  EditeMestre := TArmeEdicao.create(self, DBGMestre);

  MonteGrids;

  oMestre.ConfigureDBGrid;

  FiltroMestre;
  // oMestre.oTable.AfterScroll := FiltrosDetalhes;

  with oMestre do
  begin
    oTable.enablecontrols;
  end;

  oMestre.oTable.First;

  MonteEdits;

  with DBGMestre do
  begin
    if width > DBGMestre.parent.width then
      width := DBGMestre.parent.width - 12;
    Left := ((DBGMestre.parent.width - width) div 2) - 1;
  end;

  with EditeMestre do
  begin
    EPanel.parent := pnEdite.parent;
    Top := pnEdite.Top + 5;
    Left := pnEdite.Left + ((pnEdite.width - EPanel.width) div 2) - 1;
  end;

  oMestre.oTable.First;

  EditeDados := EditeMestre;
  dsDados := dsmestre;

end;

procedure TfrmAjustesInternos.FormDestroy(Sender: TObject);
begin
  adoVendaLink.Destroy;
  EditeMestre.Free;
  oMestre.Destroy;
  oAltereLote.Free;
end;

procedure TfrmAjustesInternos.ConsultaExecute(Sender: TObject);
var
 oquery : TAdoDataSet;
begin

  oMestre.oTable.DisableControls;

  oMestre.oTable := DevolveQuery
    ('SELECT * FROM SOBRA_LINK where DATA_LINK BETWEEN ' + 'CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date)) + ')' + ' and CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', oMestre.oTable);


  oquery := TAdoDataSet.create(nil);
  oquery := DevolveQuery('SELECT id_CMP,complem FROM SOBRAS_NOVA ',
    dmadofinan.PATH_TRABALHO, '', oquery);
  while not oMestre.oTable.Eof do
  begin
    oquery.Filter := 'ID_CMP = ' + Inttostr(oMestre.oTable.FieldbyName('ID_CMP')
      .AsInteger);
    oquery.Filtered := true;
    if oquery.RecordCount > 0 then
    begin
      oMestre.oTable.Edit;
      oMestre.oTable.FieldbyName('COMPLEM').AsInteger :=
        oquery.FieldbyName('COMPLEM').AsInteger;
      oMestre.oTable.Post;
    end;
    oMestre.oTable.Next;
  end;
  oMestre.oTable.First;

  oquery.Destroy;






  oMestre.oTable.enablecontrols;

end;

procedure TfrmAjustesInternos.MonteEdits;
begin
  //
end;

procedure TfrmAjustesInternos.MonteGrids;
begin

  with oMestre do
  begin

    Campos.Clear;
    // 0 - LInk sem Calculo
    // 1 - Calculado
    // 2 - Desligado

    oTable.FindField('Situacao').onGetText := SituacaoGetText;
    Campos.AddValores('Situacao', 'Situação', 15, false, 0);

    Campos.AddValores('DATA_LINK', 'Data Link', 10, false, 0);

    oTable.FindField('FIRMA_CMP').onGetText := TGetSet.PlaconDescricaoGetText;
    Campos.Add('FIRMA_CMP');
    Campos.Cabecalho[Campos.Count - 1] := 'Cliente';
    Campos.Tamanho[Campos.Count - 1] := 30;
    oTable.FindField('PROD_TP').onGetText := TGetSet.TpProdGetText;

    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
    Campos.Tamanho[Campos.Count - 1] := 10;

    oTable.FindField('CERTIF').onGetText := TGetSet.CertificadoGetText;
    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certificado(s)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('DATA_CMP');
    Campos.Cabecalho[Campos.Count - 1] := 'Compl.(dta)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CONT_CMP');
    Campos.Cabecalho[Campos.Count - 1] := 'C(Num.)';
    Campos.Tamanho[Campos.Count - 1] := 6;

    Campos.Add('QUANT_CMP');
    Campos.Cabecalho[Campos.Count - 1] := 'Compl.(Kg)';
    Campos.Tamanho[Campos.Count - 1] := 10;
    Campos.Soma[Campos.Count - 1] := false;

    Campos.Add('DATA_ORG');
    Campos.Cabecalho[Campos.Count - 1] := 'Orig.(dta)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('CONT_ORG');
    Campos.Cabecalho[Campos.Count - 1] := 'O(Num.)';
    Campos.Tamanho[Campos.Count - 1] := 6;

    Campos.Add('QUANT_ORG');
    Campos.Cabecalho[Campos.Count - 1] := 'Orig.(Kg)';
    Campos.Tamanho[Campos.Count - 1] := 10;
    Campos.Soma[Campos.Count - 1] := false;

  end;

end;

procedure TfrmAjustesInternos.VendaLinkBeforeDelete(DataSet: TDataSet);
var
  ttabela: string;
begin
  if DataSet.FieldbyName('Situacao').AsInteger > 1 then
  begin
    ShowMessage('Desfaça Calculos antes de Deletar');
    DataSet.Cancel;
    Abort;
  end;

  ttabela := 'SOBRA_LINK';
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_CAMPO, ttabela);

end;

procedure TfrmAjustesInternos.VendaLinkBeforePost(DataSet: TDataSet);
var
  ttabela: string;
  oExclua: TStrings;
begin
  ttabela := 'SOBRA_LINK';
  oExclua := TStringList.create;
  oExclua.Add('COMPLEM');
  GraveRegistro(DataSet, dmadofinan.PATH_CAMPO, ttabela, oExclua);
end;

function TfrmAjustesInternos.InclusaoNoBrowse(DataSet: TDataSet; Tipo: string)
  : TAdoDataSet;
var
  Bmark: TBookMark;
  oFiltro: TAdoFiltroEspecial;
  i: integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  adovendaDisp: TAdoDataSet;
  quant_sobra: integer;
begin
  // result := TAdoDataSet.Create(self);
  result := nil;
  with DataSet as TAdoDataSet do
  begin
    DisableControls;
    Bmark := GetBookMark;
  end;
  oFiltro := TAdoFiltroEspecial.create(self);
  adovendaDisp := TAdoDataSet.create(self);
  with oFiltro do
  begin
    oTable := adovendaDisp;
  end;

  if Tipo = 'O' then // original
  begin
    // origniais
    if oMestre.oTable.FieldbyName('COMPLEM').AsInteger = 99 then
    begin // ajuste na carga
      quant_sobra := TRUNC(DataSet.FieldbyName('QUANT_CMP').asFloat);


     str := 'SELECT vendas.VENDAS_ID as ID,	vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.CONT, '
      +' vendas.quant, (valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
       +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
      +' vendas.DOC,	vendas.FIRMA,		vendas.PROD_TP,'
      +	'vendas.CERTIF, vendas.COMPLEM '
      +' from VENDAS '
         + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '

       + ' WHERE  (vendas.data BETWEEN ' + 'CTOD(' +
        QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldbyName('DATA_CMP')
        .AsDateTime - 90)) + ')' + ' and CTOD(' +
        QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldbyName('DATA_CMP')
        .AsDateTime)) + ') ) ' + ' AND (vendas.FIRMA = ' +
        QuotedStr(DataSet.FieldbyName('FIRMA_CMP').asString) + ') ' +
        ' AND ((vendas.quant - ' + Inttostr(quant_sobra) +
        ') =  (SELECT        SUM(kg_lote) AS Expr1 ' +
        ' FROM lot_venda lot_venda_1 ' +
        ' WHERE (id_venda = vendas.vendas_id))) AND (NOT EXISTS ' +
        ' (SELECT id  FROM Sobra_link WHERE (id_org = vendas.vendas_id))) and (vendas.complem = 0)'
    end
    else
    begin // ajuste no deposito
      //str := 'SELECT vendas_ID as ID, data, safra, prod, cont, quant, valor, preco, ' +
        //'doc, firma, prod_tp, certif, complem ' + ' FROM  vendas ' +
     str :=  'SELECT vendas.VENDAS_ID as ID,	vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.CONT, '
      +' vendas.quant, (valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
       +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
      +' vendas.DOC,	vendas.FIRMA,		vendas.PROD_TP,'
      +	'vendas.CERTIF, vendas.COMPLEM '
      +' from VENDAS '
         + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
       + ' WHERE  (vendas.data BETWEEN ' + 'CTOD(' +
        QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldbyName('DATA_CMP')
        .AsDateTime - 90)) + ')' + ' and CTOD(' +
        QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldbyName('DATA_CMP')
        .AsDateTime)) + ') ) ' + ' AND (vendas.FIRMA = ' +
        QuotedStr(DataSet.FieldbyName('FIRMA_CMP').asString) + ') ' +
        ' AND ((vendas.quant - ' + Inttostr(quant_sobra) +
        ') =  (SELECT        SUM(kg_lote) AS Expr1 ' +
        ' FROM lot_venda lot_venda_1 ' +
        ' WHERE (id_venda = vendas.vendas_id))) '+
        ' AND  (NOT EXISTS ' +
        ' (SELECT id  FROM Sobra_link WHERE (id_org = vendas.vendas_id))) ';
    end;

  end
  else if Tipo = 'E' then
    // complementos  // EMBARQUES
    str := 'SELECT id, ID_CMP, data, safra, prod, cont, quant, valor, preco, ' +
      'doc, firma, prod_tp, certif, complem ' + ' FROM  sobras_NOVA SOBRAS ' +
      ' WHERE  (data BETWEEN ' + 'CTOD(' +
      QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date - 90)) + ')' +
      ' and CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date))
      + ') ) ' +

      ' AND  (NOT EXISTS ' +
      ' (SELECT id  FROM sobra_link WHERE        (id_cmp = sobras.id_CMP))) '
    // and (complem = 99)'
  else
    exit;

  oFiltro.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oFiltro.oTable);

  if adovendaDisp.RecordCount > 0 then
  begin
    onovoDados := TListaNovos.create(self);
    onovoDados.InibeRadioGroup1 := true;

    onovoDados.cabecalhos.Add('Complementação Vendas Cacau');

    onovoDados.cabecalhos.Add('Data');
    onovoDados.cabecalhos.Add('Cliente');
    onovoDados.cabecalhos.Add('Contrato');
    onovoDados.cabecalhos.Add('Quant');

    onovoDados.Campos.Add('DATA');
    onovoDados.Campos.Add('FIRMA');
    onovoDados.Campos.Add('CONT');

    onovoDados.Campos.Add('QUANT');

    onovoDados.tamanhos.Add('');
    onovoDados.tamanhos.Add('30');
    // onovoDados.tamanhos.Add('');
    // onovoDados.Tamanhos.Add('');

    oFiltro.oTable.FindField('FIRMA').onGetText :=
      TGetSet.PlaconDescricaoGetText;
    // oFiltro.oTable.FindField('FIRMA')

    result := onovoDados.AdoPegComplementaPreco(oFiltro);
    onovoDados.Destroy;
  end
  else
    ShowMessage('Inxiste Novos  inclusao');

  oFiltro.Destroy;
  adovendaDisp.Destroy;
  with DataSet as TAdoDataSet do
  begin
    enablecontrols;
    GotoBookMark(Bmark);
  end;

  //
end;

procedure TfrmAjustesInternos.actInserteOrigemUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldbyName('Situacao').AsInteger = 0) and
    (dsDados.DataSet.FieldbyName('ID_CMP').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else

    (Sender as TAction).Enabled := false;

end;

procedure TfrmAjustesInternos.DataSetDelete1Execute(Sender: TObject);
begin
  //
  dsDados.DataSet.Delete;
end;

procedure TfrmAjustesInternos.DataSetDelete1Update(Sender: TObject);
begin
  //
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    ((dsDados.DataSet.FieldbyName('Situacao').AsInteger = 0) or
    (dsDados.DataSet.FieldbyName('Situacao').AsInteger = 1)) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else

    (Sender as TAction).Enabled := false;

end;

procedure TfrmAjustesInternos.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmAjustesInternos.SairUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.State in [dsEdit, dsInsert]) then
    (Sender as TAction).Enabled := false
  else

    (Sender as TAction).Enabled := true;

end;

procedure TfrmAjustesInternos.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: integer;
  Bmark: TBytes;
  tultatual: TDateTime;
  ocadpesq: TAdoDataSet;
begin
  Bmark := nil;
  if ((oMestre.oTable.RecordCount > 0) and (oMestre.oTable.active)) then
    Bmark := oMestre.oTable.GetBookMark;

  ocadpesq := InclusaoNoBrowse(dsDados.DataSet, 'E');

  if (ocadpesq = nil) then
  begin

    oMestre.oTable.GotoBookMark(Bmark);

    exit;

  end;
  if (ocadpesq.RecordCount > 0) then
  begin
    ocadpesq.First;
    if (ocadpesq.RecordCount > 0) then
    begin
      with oMestre.oTable do
      begin
        // caso do complemento
        Insert;
        FieldbyName('DATA_LINK').AsDateTime := Date;
        FieldbyName('SITUACAO').AsInteger := 0;
        // ocadpesq.FieldByName('SITUACAO').AsInteger;;
        FieldbyName('COMPLEM').AsInteger := ocadpesq.FieldbyName('COMPLEM')
          .AsInteger;

        FieldbyName('ID_CMP').AsInteger := ocadpesq.FieldbyName('ID_CMP').AsInteger;
        FieldbyName('DATA_CMP').AsDateTime := ocadpesq.FieldbyName('DATA')
          .AsDateTime;
        FieldbyName('SAFRA_CMP').asString :=
          ocadpesq.FieldbyName('SAFRA').asString;
        FieldbyName('FIRMA_CMP').asString :=
          ocadpesq.FieldbyName('FIRMA').asString;

        FieldbyName('PROD_CMP').asString :=
          ocadpesq.FieldbyName('PROD').asString;
        FieldbyName('CONT_CMP').asString :=
          ocadpesq.FieldbyName('CONT').asString;
        FieldbyName('PROD_TP').AsInteger := ocadpesq.FieldbyName('PROD_TP')
          .AsInteger;
        FieldbyName('CERTIF').AsInteger := ocadpesq.FieldbyName('CERTIF')
          .AsInteger;
        FieldbyName('QUANT_CMP').asFloat :=
          ocadpesq.FieldbyName('QUANT').asFloat;
        Post;
      end;
    end;
    oMestre.oTable.enablecontrols;
  end;
end;

procedure TfrmAjustesInternos.acDesligueOrigemExecute(Sender: TObject);
begin
  with oMestre.oTable do
  begin
    Edit;
    FieldbyName('SITUACAO').AsInteger := 0;
    FieldbyName('COMPLEM').AsInteger := 0;
    FieldbyName('ID_ORG').AsInteger := 0;
    FieldbyName('DATA_ORG').AsDateTime := Datavazia();
    FieldbyName('SAFRA_ORG').asString := '';
    FieldbyName('FIRMA_ORG').asString := '';
    FieldbyName('PROD_ORG').asString := '';
    FieldbyName('CONT_ORG').asString := '';
    FieldbyName('PRODTP_O').AsInteger := 0;
    FieldbyName('CERTIF_O').AsInteger := 0;
    FieldbyName('QUANT_ORG').asFloat := 0;

    Post;
  end;
  ToolButton11.Click();
end;

procedure TfrmAjustesInternos.acDesligueOrigemUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldbyName('Situacao').AsInteger = 1) and
    (dsDados.DataSet.FieldbyName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmAjustesInternos.actCalculeExecute(Sender: TObject);
var
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    CalculeAlteracaoLote;
  except

  end;
  Screen.Cursor := velhocursor;

end;

function TfrmAjustesInternos.CalculeAlteracaoLote: Boolean;

  function Rateie_Bulk_fino(odataset: TDataSet): Boolean;
  var
    desaprove, peq, mofo, total: double;
  begin
    odataset.Edit;
    odataset.FieldbyName('BENEF_A').asFloat := odataset.FieldbyName('BENEF')
      .asFloat + odataset.FieldbyName('KG_RAT').asFloat;
    odataset.FieldbyName('KG_ENT_A').asFloat := odataset.FieldbyName('KG_ENT')
      .asFloat + odataset.FieldbyName('KG_RAT').asFloat;
    if (odataset.FieldbyName('KG_RAT').asFloat = 0) then
    begin
      odataset.FieldbyName('DESAPR_A').asFloat :=
        odataset.FieldbyName('DESAPR').asFloat;
      odataset.FieldbyName('PEQ_A').asFloat :=
        odataset.FieldbyName('PEQ').asFloat;
      odataset.FieldbyName('MOFO_A').asFloat :=
        odataset.FieldbyName('MOFO').asFloat;

    end
    else
    begin
      if (odataset.FieldbyName('DESAPR').asFloat = 0.0) and
        (odataset.FieldbyName('MOFO').asFloat = 0.0) then
        odataset.FieldbyName('PEQ_A').asFloat := odataset.FieldbyName('PEQ')
          .asFloat + odataset.FieldbyName('KG_RAT').asFloat
      else
      begin
        desaprove := odataset.FieldbyName('DESAPR').asFloat;
        peq := odataset.FieldbyName('peq').asFloat;
        mofo := odataset.FieldbyName('mofo').asFloat;
        total := desaprove + peq + mofo;
        if total <> 0 then
        begin
          desaprove := TRUNC((desaprove / total) * odataset.FieldbyName
            ('KG_RAT').asFloat);
          peq := TRUNC((peq / total) * odataset.FieldbyName('KG_RAT').asFloat);
          mofo := TRUNC((mofo / total) * odataset.FieldbyName('KG_RAT')
            .asFloat);
          total := odataset.FieldbyName('KG_RAT').asFloat -
            (peq + mofo + desaprove);
          if (desaprove > mofo) and (desaprove > peq) then
            desaprove := desaprove + total
          else if (peq > mofo) and (peq > desaprove) then
            peq := peq + total
          else if (mofo > peq) and (mofo > desaprove) then
            mofo := mofo + total;
        end;
        odataset.FieldbyName('DESAPR_A').asFloat :=
          odataset.FieldbyName('DESAPR').asFloat + desaprove;
        odataset.FieldbyName('PEQ_A').asFloat := odataset.FieldbyName('PEQ')
          .asFloat + peq;
        odataset.FieldbyName('MOFO_A').asFloat := odataset.FieldbyName('MOFO')
          .asFloat + mofo;
      end;

    end;
    odataset.Post;

  end;

var
  adolotes: TAdoDataSet;
  adocalc: TAdoDataSet;
  str: string;
  id_venda, id_cmp: integer;
  quant_cmp, quant_org, calculado: double;
  resto, maior: double;
  Bmark: TBytes;
  oArray: TJSONArray;
  maxid: integer;
  adoProduto, adoSegue: TAdoDataSet;
  adoLot_venda_COMP: TAdoDataSet;
  // maxlotevenda: integer;
  baserateio, restorateio, somaresto: double;
  oExclua:TStrings;
    resultado: TJSONArray;
  //i: integer;
  oJson: TJsonArray;
    adoRetorno : TAdoDataSet;

begin
  //
  result := true;
  id_venda := oMestre.oTable.FieldbyName('ID_ORG').AsInteger;
  id_cmp := oMestre.oTable.FieldbyName('ID_CMP').AsInteger;

   oJson := TJsonArray.Create;
      oJson.Add('ID_ORG=' + inttostr(id_venda));
      oJson.Add('ID_CMP=' + inttostr(id_CMP));
    //  oJson.Add('OPERACAO=' + 'S');
      oJson.Add('sp_numero=551'); //[dbo].[Rastrea_CalculeAlteracaoLote]
      adoRetorno := TAdoDataSet.Create(nil);
      adoRetorno := Devolve_SP_SIMPLES(oJson,adoRetorno);
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 1)  THEN
      BEGIN
          oExclua := TStringList.create;
          oExclua.Add('COMPLEM');
          oMestre.oTable.BeforePost := nil;

          oMestre.oTable.Edit;
          oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 2;
          GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'SOBRA_LINK',oExclua);
          oMestre.oTable.Post;
          oMestre.oTable.BeforePost := VendaLinkBeforePost;
          oExclua.Destroy;
        //  ShowMessage('Aproprie LOTE OK!');
      END
      ELSE
         ShowMessage('Não FOI POSSIVEL Apropriar LOTE '+adoRetorno.FieldByName('RETORNO').AsString);

   exit;





  quant_cmp := oMestre.oTable.FieldbyName('QUANT_CMP').asFloat;
  quant_org := oMestre.oTable.FieldbyName('QUANT_ORG').asFloat;

  adolotes := TAdoDataSet.create(self);

  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT * FROM SOBRACALC WHERE ' + '(ID_ORG = ' +
    Inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + Inttostr(id_cmp) + ') ',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  if adocalc.RecordCount <> 0 then
  begin
    ShowMessage('Já Existem Calculos para este registro!!Ação Cancelada!!');
    exit;
  end;
  adocalc.Destroy;

  adocalc := TAdoDataSet.create(self);
  try
    adocalc := DevolveQuery('SELECT MAX(ID) as maxid from SOBRACALC',
      dmadofinan.PATH_TRABALHO, '', adocalc);
  except
    ShowMessage('SOBRACALC não encontrado');
    result := false;
    exit;
  end;
  maxid := 0;
  if adocalc.RecordCount > 0 then
    maxid := adocalc.FieldbyName('MAXID').AsInteger;
  adocalc.Destroy;
  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT * FROM SOBRACALC WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  // str := 'SELECT   *  FROM lot_venda '+
  // ' WHERE (id_venda = '+inttostr(id_venda)+')))';

  str := 'SELECT LOTE.' + _NOVOID +
    ', LOTE.setor, LOTE.prod, LOTE.safra, LOTE.lote,   LOTE.benef, LOTE.transp, '
    + 'LOTE.apronte, ' +
    'LOTE.fecha, LOTE.kg_faz, LOTE.kg_ent, LOTE.aprove, LOTE.desaprove, LOTE.bom, LOTE.b_rateio,'
    + 'LOTE.b_venda, LOTE.tipoprod, LOTE.peq, LOTE.po, LOTE.mofo, ' +
    ' LOTE.conversa, LOTE.kg_resto, LOTE.kg_bulk, LOTE.dta_resto, ' +
    ' lot_venda.dta_venda, lot_venda.dta_dep, lot_venda.tipoprod tipoprodvenda, lot_venda.tipokg, '
    + ' lot_venda.tipovenda, lot_venda.kg_lote, lot_venda.bulk_KG, lot_venda.fino, lot_venda.dalton, lot_venda.vassoura, lot_venda.po AS Expr8, lot_venda.certif,'
    + ' lot_venda.dta_evento' + ' FROM LOTE, lot_venda ' + ' WHERE  LOTE.' +
    _NOVOID + ' = lot_venda.id_lote AND (lot_venda.id_venda = ' +
    Inttostr(id_venda) + ')';

  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);
  // monta os registros para a tabela
  while (not adolotes.Eof) do
  begin
    adocalc.Insert;
    inc(maxid, 1);
    adocalc.FieldbyName('ID').AsInteger := maxid;

    adocalc.FieldbyName('ID_CMP').AsInteger :=
      oMestre.oTable.FieldbyName('ID_CMP').AsInteger;
    adocalc.FieldbyName('ID_ORG').AsInteger :=
      oMestre.oTable.FieldbyName('ID_ORG').AsInteger;
    adocalc.FieldbyName('ID_LOTE').AsInteger := adolotes.FieldbyName(_NOVOID)
      .AsInteger;
    adocalc.FieldbyName('PROD_TP').AsInteger := adolotes.FieldbyName('tipokg')
      .AsInteger;

    adocalc.FieldbyName('SAFRA').asString :=
      adolotes.FieldbyName('SAFRA').asString;
    adocalc.FieldbyName('SETOR').asString :=
      adolotes.FieldbyName('SETOR').asString;
    adocalc.FieldbyName('LOTE').asString :=
      adolotes.FieldbyName('LOTE').asString;

    adocalc.FieldbyName('PROD_TPLOT').AsInteger :=
      adolotes.FieldbyName('tipoprod').AsInteger;

    adocalc.FieldbyName('CERTIF').AsInteger :=
      oMestre.oTable.FieldbyName('CERTIF').AsInteger;

    adocalc.FieldbyName('BENEF').asFloat :=
      adolotes.FieldbyName('BENEF').asFloat;
    adocalc.FieldbyName('KG_FAZ').asFloat :=
      adolotes.FieldbyName('KG_FAZ').asFloat;

    adocalc.FieldbyName('KG_ENT').asFloat :=
         adolotes.FieldbyName('KG_ENT').asFloat;

    adocalc.FieldbyName('APROVE').asFloat :=
      adolotes.FieldbyName('APROVE').asFloat;
    adocalc.FieldbyName('DESAPR').asFloat :=
      adolotes.FieldbyName('DESAPROVE').asFloat;
    adocalc.FieldbyName('BOM').asFloat := adolotes.FieldbyName('BOM').asFloat;
    adocalc.FieldbyName('PEQ').asFloat := adolotes.FieldbyName('PEQ').asFloat;
    adocalc.FieldbyName('MOFO').asFloat := adolotes.FieldbyName('MOFO').asFloat;

    adocalc.FieldbyName('BENEF_A').asFloat :=
      adolotes.FieldbyName('BENEF').asFloat;
    adocalc.FieldbyName('KG_ENT_A').asFloat :=
      adolotes.FieldbyName('KG_ENT').asFloat;
    adocalc.FieldbyName('APROVE_A').asFloat :=
      adolotes.FieldbyName('APROVE').asFloat;
    adocalc.FieldbyName('DESAPR_A').asFloat :=
      adolotes.FieldbyName('DESAPROVE').asFloat;
    adocalc.FieldbyName('BOM_A').asFloat := adolotes.FieldbyName('BOM').asFloat;
    adocalc.FieldbyName('PEQ_A').asFloat := adolotes.FieldbyName('PEQ').asFloat;
    adocalc.FieldbyName('MOFO_A').asFloat :=
      adolotes.FieldbyName('MOFO').asFloat;
    adocalc.FieldbyName('KG_FAZ_A').asFloat :=
      adolotes.FieldbyName('KG_FAZ').asFloat;

    adocalc.FieldbyName('KG_LOTE').asFloat :=
      adolotes.FieldbyName('KG_LOTE').asFloat;

    adocalc.FieldbyName('BULK_KG').asFloat := adolotes.FieldbyName('BULK_KG').asFloat;
    adocalc.FieldbyName('FINO').asFloat := adolotes.FieldbyName('FINO').asFloat;
    adocalc.FieldbyName('DALTON').asFloat :=
      adolotes.FieldbyName('DALTON').asFloat;

    adocalc.Post;
    adolotes.Next;
  end;

  resto := quant_cmp;
  maior := 0.0;
  adocalc.Sort := 'KG_LOTE';
  adocalc.First;
  Bmark := nil;
  somaresto := 0;
  while (not adocalc.Eof) do
  begin
    calculado := Round(((adocalc.FieldbyName('KG_LOTE').asFloat / quant_org) *
      quant_cmp));
    if calculado = 0 then
    begin
      somaresto := somaresto + adocalc.FieldbyName('KG_LOTE').asFloat;
      adocalc.Delete;
      continue;
    end;
    break;
  end;

  adocalc.Sort := 'KG_LOTE DESC';
  adocalc.First;
  Bmark := adocalc.GetBookMark;;
  baserateio := quant_org - somaresto;
  while (not adocalc.Eof) do
  begin

    adocalc.Edit;
    calculado := Round(((adocalc.FieldbyName('KG_LOTE').asFloat / baserateio) *
      quant_cmp));

    adocalc.FieldbyName('KG_RAT').asFloat := calculado;
    resto := resto - adocalc.FieldbyName('KG_RAT').asFloat;

    adocalc.Post;
    adocalc.Next;
  end;

  adocalc.First;


  if (Bmark <> nil) and (resto <> 0.0) then
  begin
    adocalc.GotoBookMark(Bmark);
    adocalc.Edit;
    adocalc.FieldbyName('KG_RAT').asFloat := adocalc.FieldbyName('KG_RAT')
      .asFloat + resto;
    adocalc.Post;
  end;

  adocalc.First;
  while (not adocalc.Eof) do
  begin
    //

    adocalc.Edit;
    adocalc.FieldbyName('KG_LOTE_A').asFloat := adocalc.FieldbyName('KG_LOTE')
      .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;

    adocalc.Post;

    if (adocalc.FieldbyName('prod_tp').AsInteger = 0) then
    // contrato de venda bulk
    begin
      if (adocalc.FieldbyName('PROD_TPLOT').AsInteger = 0) then
      // Lote tipo bulk
      begin
        adocalc.Edit;

        adocalc.FieldbyName('BULK_A').asFloat := adocalc.FieldbyName('BULK_KG')
          .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;

        adocalc.FieldbyName('BENEF_A').asFloat := adocalc.FieldbyName('BENEF')
          .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
        adocalc.FieldbyName('KG_ENT_A').asFloat := adocalc.FieldbyName('KG_ENT')
          .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
        adocalc.Post;
      end
      else
      // para contrato do tipo bulk porém com lote do tipo fino ou dalton (nao bulk)
      begin
        Rateie_Bulk_fino(adocalc);
      end;

    end
    else
    begin // não sendo bulk (fino ou dalton)

      adocalc.Edit;
      if (adocalc.FieldbyName('prod_tp').AsInteger = 11) then
        adocalc.FieldbyName('DALTON_A').asFloat :=
          (adocalc.FieldbyName('DALTON').asFloat + adocalc.FieldbyName
          ('KG_RAT').asFloat)
      else
      begin
        if (adocalc.FieldbyName('prod_tp').AsInteger = 1) then
          adocalc.FieldbyName('FINO_A').asFloat := adocalc.FieldbyName('FINO')
            .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;

      end;
      adocalc.FieldbyName('BENEF_A').asFloat := adocalc.FieldbyName('BENEF')
        .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
      adocalc.FieldbyName('KG_ENT_A').asFloat := adocalc.FieldbyName('KG_ENT')
        .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
      adocalc.FieldbyName('APROVE_A').asFloat := adocalc.FieldbyName('APROVE')
        .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
      adocalc.FieldbyName('BOM_A').asFloat := adocalc.FieldbyName('BOM').asFloat
        + adocalc.FieldbyName('KG_RAT').asFloat;

      adocalc.Post;

    end;
    adocalc.Next;
  end;

  adoLot_venda_COMP := TAdoDataSet.create(self);

  adoLot_venda_COMP := DevolveQuery('SELECT * from LOT_VENDA where (id_venda = '
    + Inttostr(id_venda) + ')', dmadofinan.PATH_ESCRITOR, '',
    adoLot_venda_COMP);

  /// Alterar  lotes
  str := 'SELECT * ' + '   FROM LOTE ' +
    ' WHERE  EXISTS (SELECT id from lot_venda where ' + '(LOTE.' + _NOVOID +
    ' = lot_venda.id_lote) AND (lot_venda.id_venda = ' +
    Inttostr(id_venda) + ') )';
  adolotes.Destroy;
  adolotes := TAdoDataSet.create(self);
  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);

  adocalc.First;
  while not adocalc.Eof do
  begin
    adolotes.Filter := '(' + _NOVOID + ' = ' +
      Inttostr(adocalc.FieldbyName('ID_LOTE').AsInteger) + ')';
    adolotes.Filtered := true;
    adolotes.Edit;

    if (adocalc.FieldbyName('BENEF').asFloat <> adocalc.FieldbyName('BENEF_A')
      .asFloat) then
      adolotes.FieldbyName('BENEF').asFloat :=
        adocalc.FieldbyName('BENEF_A').asFloat;

    if (adocalc.FieldbyName('KG_FAZ').asFloat <> adocalc.FieldbyName('KG_FAZ_A')
      .asFloat) then
      adolotes.FieldbyName('KG_FAZ').asFloat :=
        adocalc.FieldbyName('KG_FAZ_A').asFloat;

    if (adocalc.FieldbyName('KG_ENT').asFloat <> adocalc.FieldbyName('KG_ENT_A')
      .asFloat) then
      adolotes.FieldbyName('KG_ENT').asFloat :=
        adocalc.FieldbyName('KG_ENT_A').asFloat;

    if (adocalc.FieldbyName('APROVE').asFloat <> adocalc.FieldbyName('APROVE_A')
      .asFloat) then
      adolotes.FieldbyName('APROVE').asFloat :=
        adocalc.FieldbyName('APROVE_A').asFloat;

    if (adocalc.FieldbyName('DESAPR').asFloat <> adocalc.FieldbyName('DESAPR_A')
      .asFloat) then
      adolotes.FieldbyName('DESAPROVE').asFloat :=
        adocalc.FieldbyName('DESAPR_A').asFloat;

    if (adocalc.FieldbyName('BOM').asFloat <> adocalc.FieldbyName('BOM_A')
      .asFloat) then
      adolotes.FieldbyName('BOM').asFloat :=
        adocalc.FieldbyName('BOM_A').asFloat;

    if (adocalc.FieldbyName('PEQ').asFloat <> adocalc.FieldbyName('PEQ_A')
      .asFloat) then
      adolotes.FieldbyName('PEQ').asFloat :=
        adocalc.FieldbyName('PEQ_A').asFloat;

    if (adocalc.FieldbyName('MOFO').asFloat <> adocalc.FieldbyName('MOFO_A')
      .asFloat) then
      adolotes.FieldbyName('MOFO').asFloat :=
        adocalc.FieldbyName('MOFO_A').asFloat;

    // adolotes.FieldByName('B_RATEIO').AsBoolean := true;

    adolotes.FieldbyName('KG_RESTO').asFloat := adolotes.FieldbyName('KG_RESTO')
      .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
    // se contrato de venda bulk e o lote é fino ou dalton
    if ((adocalc.FieldbyName('prod_tp').AsInteger = 0) and
      (adocalc.FieldbyName('PROD_TPLOT').AsInteger <> 0)) then
    // contrato de venda bulk
    begin
      adolotes.FieldbyName('KG_BULK').asFloat := adolotes.FieldbyName('KG_BULK')
        .asFloat + adocalc.FieldbyName('KG_RAT').asFloat;
    end;
    adolotes.Post;
    // ajuste de embarque
    if oMestre.oTable.FieldbyName('COMPLEM').AsInteger = 99 then
    begin
      adoLot_venda_COMP.Filter := '(ID_LOTE = ' +
        Inttostr(adocalc.FieldbyName('ID_LOTE').AsInteger) + ')';
      adoLot_venda_COMP.Filtered := true;

      // if  oMestre then

      adoLot_venda_COMP.Edit;
      adoLot_venda_COMP.FieldbyName('KG_LOTE').asFloat :=
        adoLot_venda_COMP.FieldbyName('KG_LOTE').asFloat +
        adocalc.FieldbyName('KG_RAT').asFloat;

      if (adocalc.FieldbyName('prod_tp').AsInteger = 0) then
        adoLot_venda_COMP.FieldbyName('BULK_KG').asFloat :=
          adoLot_venda_COMP.FieldbyName('BULK_KG').asFloat +
          adocalc.FieldbyName('KG_RAT').asFloat
      else
      begin
        if (adocalc.FieldbyName('prod_tpLOT').AsInteger = 1) then
          adoLot_venda_COMP.FieldbyName('FINO').asFloat :=
            adoLot_venda_COMP.FieldbyName('FINO').asFloat +
            adocalc.FieldbyName('KG_RAT').asFloat
        else if (adocalc.FieldbyName('prod_tpLOT').AsInteger = 11) then
          adoLot_venda_COMP.FieldbyName('DALTON').asFloat :=
            adoLot_venda_COMP.FieldbyName('DALTON').asFloat +
            adocalc.FieldbyName('KG_RAT').asFloat;
      end;

      adoLot_venda_COMP.Post;
    end;
    adocalc.Next;
  end;

  // Grave ado_calc
  oArray := TJSONArray.create;
  adocalc.First;
  while not adocalc.Eof do
  begin
    str := ConstruaInclusao(adocalc, 'SOBRACALC');
    oArray.Add(str);
    adocalc.Next;
    try
    if oArray.Count > 3 then
    begin
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);
      oArray := TJSONArray.create;
     end;

    except
      ShowMessage('Erro Gravar AdoCalc!! numero' + Inttostr(oArray.Count) + ' ' +
       oArray.Items[0].Value);
      result := false;
     raise;
    end;

  end;
  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

  except
    ShowMessage('Erro Gravar AdoCalc!! numero' + Inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    result := false;
    raise;
  end;

  adolotes.Filter := '';
  adolotes.Filtered := false;
  // Grave ado_calc
  oArray := TJSONArray.create;
  adolotes.First;
  while not adolotes.Eof do
  begin
    str := ConstruaAlteracao(adolotes, 'LOTE', 'ID');
    oArray.Add(str);
    adolotes.Next;
  end;
  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

  except
    result := false;
    ShowMessage('Erro Gravar LOTE!! numero' + Inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    raise;
  end;

  if oMestre.oTable.FieldbyName('COMPLEM').AsInteger = 99 then
  begin

    // ATENCAO ALTERAR!!!!!

    oArray := TJSONArray.create;
    adoLot_venda_COMP.Filter := '';
    adoLot_venda_COMP.Filtered := false;
    adoLot_venda_COMP.First;
    while not adoLot_venda_COMP.Eof do
    begin
      str := ConstruaAlteracao(adoLot_venda_COMP, 'LOT_VENDA', 'ID');
      oArray.Add(str);
      adoLot_venda_COMP.Next;
    end;
    try
      if oArray.Count > 0 then
        GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

    except
      result := false;
      ShowMessage('Erro Gravar LOT_VENDA!! numero' + Inttostr(oArray.Count) +
        ' ' + oArray.Items[0].Value);
      raise;
    end;

  end;


  // alterar produto e segue em funcão dos lotes alterados

  adolotes.First;
  try
    adoProduto := TAdoDataSet.create(self);
    adoSegue := TAdoDataSet.create(self);
    try
      while not adolotes.Eof do
      begin
        str := 'SELECT *  FROM PRODUTO ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldbyName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldbyName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldbyName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldbyName('PROD').asString) + ') ';
        adoProduto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          adoProduto);

        str := 'SELECT *  FROM SEGUE ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldbyName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldbyName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldbyName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldbyName('PROD').asString) + ') ';
        adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);
        adolotes.Edit;
        oAltereLote.RateieLote(adolotes, adoProduto);
        GraveRegistro(adolotes, dmadofinan.PATH_TRABALHO, 'LOTE');
        adolotes.Post;
        oAltereLote.ReconstruaSegue(adolotes, adoSegue);

        // NovoAltereLoteOperacional(DataSet, adolote, adoProduto, adosegue, Reconstrua);
        adolotes.Next;
      end;
    except
      result := false;
      ShowMessage('Erro Gravar ao atualizar PRODUTO ');
      raise;
    end;
  finally
    adoProduto.Destroy;
    adoSegue.Destroy;
    adolotes.Destroy;
    adocalc.Destroy;
  end;

  oExclua := TStringList.create;
  oExclua.Add('COMPLEM');
  oMestre.oTable.BeforePost := nil;

  oMestre.oTable.Edit;
  oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 2;
  GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'SOBRA_LINK',oExclua);
  oMestre.oTable.Post;
  oMestre.oTable.BeforePost := VendaLinkBeforePost;
  oExclua.Destroy;
end;

function TfrmAjustesInternos.DesCalculeAlteracaoLote: Boolean;

var
  adolotes: TAdoDataSet;
  adocalc: TAdoDataSet;
  str: string;
  id_venda, id_cmp: integer;
  quant_cmp, quant_org, calculado: double;
  diferenca: double;
  Bmark: TBytes;
  oArray: TJSONArray;
  maxid: integer;
  adoProduto, adoSegue: TAdoDataSet;
  adoLot_venda_COMP: TAdoDataSet;
   oExclua: TStrings;
    resultado: TJSONArray;
  //i: integer;
  oJson: TJsonArray;
    adoRetorno : TAdoDataSet;

begin
  //
  result := true;


   id_venda := oMestre.oTable.FieldbyName('ID_ORG').AsInteger;
   id_cmp := oMestre.oTable.FieldbyName('ID_CMP').AsInteger;

   oJson := TJsonArray.Create;
      oJson.Add('ID_ORG=' + inttostr(id_venda));
      oJson.Add('ID_CMP=' + inttostr(id_CMP));
    //  oJson.Add('OPERACAO=' + 'S');
      oJson.Add('sp_numero=552'); //[[dbo].[Rastrea_DesCalculeAlteracaoLote]");
      adoRetorno := TAdoDataSet.Create(nil);
      adoRetorno := Devolve_SP_SIMPLES(oJson,adoRetorno);
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 1)  THEN
      BEGIN
          oExclua := TStringList.create;
          oExclua.Add('COMPLEM');
          oMestre.oTable.BeforePost := nil;

          oMestre.oTable.Edit;
          oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 1;
          GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'SOBRA_LINK',oExclua);
          oMestre.oTable.Post;
          oMestre.oTable.BeforePost := VendaLinkBeforePost;
          oExclua.Destroy;
          //ShowMessage('DesaAproprie LOTE OK!');
      END
      ELSE
         ShowMessage('Não FOI POSSIVEL DesApropriar LOTE '+adoRetorno.FieldByName('RETORNO').AsString);

   exit;










  quant_cmp := oMestre.oTable.FieldbyName('QUANT_CMP').asFloat;
  quant_org := oMestre.oTable.FieldbyName('QUANT_ORG').asFloat;

  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT SUM(KG_RAT) as tot_cmp FROM SOBRACALC WHERE '
    + '(ID_ORG = ' + Inttostr(id_venda) + ') AND ' + '(ID_CMP = ' +
    Inttostr(id_cmp) + ') ', dmadofinan.PATH_ESCRITOR, '', adocalc);

  if adocalc.RecordCount = 0 then
  begin
    ShowMessage('Não Existe Calculos para este registro!!');

    exit;
  end
  else
  begin
    if (adocalc.FieldbyName('tot_cmp').asFloat <> quant_cmp) then
    begin
      ShowMessage('Valores SOBRACalc diferem do Complemento!!Ação Cancelada');
      exit;
    end;
  end;
  adocalc.Destroy;
  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT * FROM SOBRACALC WHERE ' + '(ID_ORG = ' +
    Inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + Inttostr(id_cmp) + ') ',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  /// Alterar  lotes
  str := 'SELECT * ' + '   FROM LOTE ' +
    ' WHERE  EXISTS (SELECT id from sobracalc where ' + '(LOTE.' + _NOVOID +
    ' = sobracalc.id_lote) AND (sobracalc.id_org = ' + Inttostr(id_venda) +
    ') and (sobracalc.id_cmp = ' + Inttostr(id_cmp) + ') )';

  adolotes := TAdoDataSet.create(self);
  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);

  adoLot_venda_COMP := TAdoDataSet.create(self);

  adoLot_venda_COMP := DevolveQuery('SELECT * from LOT_VENDA where (id_venda = '
    + Inttostr(id_venda) + ')', dmadofinan.PATH_ESCRITOR, '',
    adoLot_venda_COMP);

  adocalc.First;
  while not adocalc.Eof do
  begin
    adolotes.Filter := '(' + _NOVOID + ' = ' +
      Inttostr(adocalc.FieldbyName('ID_LOTE').AsInteger) + ')';
    adolotes.Filtered := true;
    adolotes.Edit;

    // adolotes.FieldByName('KG_RESTO').AsFloat := adolotes.FieldByName('KG_RESTO')
    // .AsFloat - adocalc.FieldByName('KG_RAT').AsFloat;
    // se contrato de venda bulk e o lote é fino ou dalton

    if ((adocalc.FieldbyName('prod_tp').AsInteger = 0) and
      (adocalc.FieldbyName('PROD_TPLOT').AsInteger <> 0)) then
    // contrato de venda bulk
    begin
      adolotes.FieldbyName('KG_BULK').asFloat := adolotes.FieldbyName('KG_BULK')
        .asFloat - adocalc.FieldbyName('KG_RAT').asFloat;
    end;

    if (adocalc.FieldbyName('BENEF').asFloat <> adocalc.FieldbyName('BENEF_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('BENEF_A').asFloat -
        adocalc.FieldbyName('BENEF').asFloat;
      adolotes.FieldbyName('BENEF').asFloat := adolotes.FieldbyName('BENEF')
        .asFloat - diferenca;
    end;
    if (adocalc.FieldbyName('KG_FAZ').asFloat <> adocalc.FieldbyName('KG_FAZ_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('KG_FAZ_A').asFloat -
        adocalc.FieldbyName('KG_FAZ').asFloat;
      adolotes.FieldbyName('KG_FAZ').asFloat := adolotes.FieldbyName('KG_FAZ')
        .asFloat - diferenca;
    end;

    if (adocalc.FieldbyName('KG_ENT').asFloat <> adocalc.FieldbyName('KG_ENT_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('KG_ENT_A').asFloat -
        adocalc.FieldbyName('KG_ENT').asFloat;
      adolotes.FieldbyName('KG_ENT').asFloat := adolotes.FieldbyName('KG_ENT')
        .asFloat - diferenca;
    end;
    if (adocalc.FieldbyName('APROVE').asFloat <> adocalc.FieldbyName('APROVE_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('APROVE_A').asFloat -
        adocalc.FieldbyName('APROVE').asFloat;
      adolotes.FieldbyName('APROVE').asFloat := adolotes.FieldbyName('APROVE')
        .asFloat - diferenca;
    end;
    if (adocalc.FieldbyName('DESAPR').asFloat <> adocalc.FieldbyName('DESAPR_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('DESAPR_A').asFloat -
        adocalc.FieldbyName('DESAPR').asFloat;
      adolotes.FieldbyName('DESAPROVE').asFloat :=
        adolotes.FieldbyName('DESAPROVE').asFloat - diferenca;
    end;
    if (adocalc.FieldbyName('BOM').asFloat <> adocalc.FieldbyName('BOM_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('BOM_A').asFloat -
        adocalc.FieldbyName('BOM').asFloat;
      adolotes.FieldbyName('BOM').asFloat := adolotes.FieldbyName('BOM').asFloat
        - diferenca;
    end;

    if (adocalc.FieldbyName('PEQ').asFloat <> adocalc.FieldbyName('PEQ_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('PEQ_A').asFloat -
        adocalc.FieldbyName('PEQ').asFloat;
      adolotes.FieldbyName('PEQ').asFloat := adolotes.FieldbyName('PEQ').asFloat
        - diferenca;
    end;
    if (adocalc.FieldbyName('MOFO').asFloat <> adocalc.FieldbyName('MOFO_A')
      .asFloat) then
    begin
      diferenca := adocalc.FieldbyName('MOFO_A').asFloat -
        adocalc.FieldbyName('MOFO').asFloat;
      adolotes.FieldbyName('MOFO').asFloat := adolotes.FieldbyName('MOFO')
        .asFloat - diferenca;
    end;


    // if (adolotes.FieldByName('KG_RESTO').AsFloat = 0) then
    // adolotes.FieldByName('B_RATEIO').AsBoolean := false;

    adolotes.Post;

    if oMestre.oTable.FieldbyName('COMPLEM').AsInteger = 99 then
    begin

      adoLot_venda_COMP.Filter := '(ID_LOTE = ' +
        Inttostr(adocalc.FieldbyName('ID_LOTE').AsInteger) + ')';
      adoLot_venda_COMP.Filtered := true;

      adoLot_venda_COMP.Edit;

      adoLot_venda_COMP.Edit;
      adoLot_venda_COMP.FieldbyName('KG_LOTE').asFloat :=
        adoLot_venda_COMP.FieldbyName('KG_LOTE').asFloat -
        adocalc.FieldbyName('KG_RAT').asFloat;

      // adoLot_venda_COMP.FieldByName('TIPOKG').AsInteger :=
      // adocalc.FieldByName('PROD_TP').AsInteger;

      if (adocalc.FieldbyName('prod_tp').AsInteger = 0) then
        adoLot_venda_COMP.FieldbyName('BULK_KG').asFloat :=
          adoLot_venda_COMP.FieldbyName('BULK_KG').asFloat -
          adocalc.FieldbyName('KG_RAT').asFloat
      else
      begin
        if (adocalc.FieldbyName('prod_tpLOT').AsInteger = 1) then
          adoLot_venda_COMP.FieldbyName('FINO').asFloat :=
            adoLot_venda_COMP.FieldbyName('FINO').asFloat -
            adocalc.FieldbyName('KG_RAT').asFloat
        else if (adocalc.FieldbyName('prod_tpLOT').AsInteger = 11) then
          adoLot_venda_COMP.FieldbyName('DALTON').asFloat :=
            adoLot_venda_COMP.FieldbyName('DALTON').asFloat -
            adocalc.FieldbyName('KG_RAT').asFloat;
      end;

      adoLot_venda_COMP.Post;

    end;
    adocalc.Next;
  end;

  adolotes.Filter := '';
  adolotes.Filtered := false;
  // Grave ado_calc
  oArray := TJSONArray.create;
  adolotes.First;
  while not adolotes.Eof do
  begin
    str := ConstruaAlteracao(adolotes, 'LOTE', 'ID');
    oArray.Add(str);
    adolotes.Next;
  end;
  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

  except
    result := false;
    ShowMessage('Erro Gravar LOTE!! numero' + Inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    raise;
  end;
  if oMestre.oTable.FieldbyName('COMPLEM').AsInteger = 99 then
  begin

    oArray := TJSONArray.create;
    adoLot_venda_COMP.Filter := '';
    adoLot_venda_COMP.Filtered := false;
    adoLot_venda_COMP.First;
    while not adoLot_venda_COMP.Eof do
    begin
      str := ConstruaAlteracao(adoLot_venda_COMP, 'LOT_VENDA', 'ID');
      oArray.Add(str);
      adoLot_venda_COMP.Next;
    end;
    try
      if oArray.Count > 0 then
        GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

    except
      result := false;
      ShowMessage('Erro Gravar LOT_VENDA!! numero' + Inttostr(oArray.Count) +
        ' ' + oArray.Items[0].Value);
      raise;
    end;
  end;

  try
    GenericoAdoEdite('DELETE FROM SOBRACALC WHERE ' + '(ID_ORG = ' +
      Inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + Inttostr(id_cmp) + ') ',
      dmadofinan.PATH_ESCRITOR);

  except
    ShowMessage('Erro ao deletar vendacalc');
  end;



  // alterar produto e segue em funcão dos lotes alterados

  adolotes.First;
  try
    adoProduto := TAdoDataSet.create(self);
    adoSegue := TAdoDataSet.create(self);
    try
      while not adolotes.Eof do
      begin
        str := 'SELECT *  FROM PRODUTO ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldbyName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldbyName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldbyName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldbyName('PROD').asString) + ') ';
        adoProduto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          adoProduto);

        str := 'SELECT *  FROM SEGUE ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldbyName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldbyName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldbyName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldbyName('PROD').asString) + ') ';
        adoSegue := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSegue);
        adolotes.Edit;
        oAltereLote.RateieLote(adolotes, adoProduto);
        GraveRegistro(adolotes, dmadofinan.PATH_TRABALHO, 'LOTE');
        adolotes.Post;
        oAltereLote.ReconstruaSegue(adolotes, adoSegue);

        // NovoAltereLoteOperacional(DataSet, adolote, adoProduto, adosegue, Reconstrua);
        adolotes.Next;
      end;
    except
      result := false;
      ShowMessage('Erro Gravar ao atualizar PRODUTO ');
      raise;
    end;
  finally
    adoProduto.Destroy;
    adoSegue.Destroy;
    adolotes.Destroy;
    adocalc.Destroy;
  end;
  oExclua := TStringList.create;
  oExclua.Add('COMPLEM');
  oMestre.oTable.BeforePost := nil;
  oMestre.oTable.Edit;
  oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 1;
  GraveRegistro(oMestre.oTable, dmadofinan.PATH_TRABALHO, 'SOBRA_LINK',oExclua);
  oMestre.oTable.Post;
  oExclua.Destroy;
  oMestre.oTable.BeforePost := VendaLinkBeforePost;
end;

procedure TfrmAjustesInternos.actCalculeUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldbyName('Situacao').AsInteger = 1) and
    (dsDados.DataSet.FieldbyName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmAjustesInternos.actDescalculeExecute(Sender: TObject);
var
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    DesCalculeAlteracaoLote;
  except

  end;
  Screen.Cursor := velhocursor;

  //
end;

procedure TfrmAjustesInternos.actDescalculeUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldbyName('Situacao').AsInteger = 2) and
    (dsDados.DataSet.FieldbyName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmAjustesInternos.actInserteOrigemExecute(Sender: TObject);
var
  i, ind: integer;
  Bmark: TBytes;
  tultatual: TDateTime;
  ocadpesq: TAdoDataSet;
begin
  Bmark := nil;
  if ((oMestre.oTable.RecordCount > 0) and (oMestre.oTable.active)) then
    Bmark := oMestre.oTable.GetBookMark;

  ocadpesq := InclusaoNoBrowse(dsDados.DataSet, 'O');
  if (ocadpesq = nil) then
  begin
    oMestre.oTable.GotoBookMark(Bmark);
    exit;
  end;
  if (ocadpesq.RecordCount > 0) then
  begin
    ocadpesq.First;
    if (ocadpesq.RecordCount > 0) then
    begin
      with oMestre.oTable do
      begin
        // caso do Originario
        Edit;
        // FieldbyName('DATA_LINK').AsDateTime := date;
        FieldbyName('SITUACAO').AsInteger := 1;
        FieldbyName('ID_ORG').AsInteger := ocadpesq.FieldbyName('ID').AsInteger;
        FieldbyName('DATA_ORG').AsDateTime := ocadpesq.FieldbyName('DATA')
          .AsDateTime;
        FieldbyName('SAFRA_ORG').asString :=
          ocadpesq.FieldbyName('SAFRA').asString;
        FieldbyName('FIRMA_ORG').asString :=
          ocadpesq.FieldbyName('FIRMA').asString;

        FieldbyName('PROD_ORG').asString :=
          ocadpesq.FieldbyName('PROD').asString;
        FieldbyName('CONT_ORG').asString :=
          ocadpesq.FieldbyName('CONT').asString;
        FieldbyName('PRODTP_O').AsInteger := ocadpesq.FieldbyName('PROD_TP')
          .AsInteger;
        FieldbyName('CERTIF_O').AsInteger := ocadpesq.FieldbyName('CERTIF')
          .AsInteger;
        FieldbyName('QUANT_ORG').asFloat :=
          ocadpesq.FieldbyName('QUANT').asFloat;

        Post;
      end;
    end;

    oMestre.oTable.enablecontrols;

  end;

  //
end;

procedure TfrmAjustesInternos.SituacaoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
begin
  (Sender as TField).Alignment := taLeftJustify;
  if ((Sender as TField).isNull) then
    Text := ''
  else
    Text := trim(Uppercase(SituacaoDesc((Sender as TField).AsInteger)));

end;

{
  procedure CertificadoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin
  (Sender as TField).Alignment := taLeftJustify;
  if ((Sender as TField).isNull) then text := ''
  else
  text := trim(Uppercase(CertificadoDesc((Sender as TField).asInteger)));
  end;

  procedure CertificadoSetText(Sender: TField; const Text: String);
  begin
  (Sender as TINTEGERFIELD).asInteger := DESC_NCERTIF(text);
  end;

}

function SituacaoDesc(tcod: integer): string;
var
  Lista: TStrings;
begin
  result := Inttostr(tcod);
  Lista := TStringList.create;
  Lista.Add('Ajuste Interno  ');
  Lista.Add('+Originario     ');
  Lista.Add('Apropriado Lotes');
  if tcod < 0 then
    exit;
  result := Lista[tcod];
end;

function DESC_NSituacao(tcod: String): integer;
var
  Lista: TStrings;
begin

  Lista := TStringList.create;
  Lista.Add('AJUSTE INTERNO');
  Lista.Add('+ORIGINARIO');
  Lista.Add('APROPRIADO LOTES');
  result := Lista.IndexOf(trim(Uppercase(tcod)));

end;

end.
