unit fComplementoPrecoContrato;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.ToolWin, Vcl.Grids,
  Vcl.DBGrids, Vcl.ExtCtrls, Vcl.ImgList, Data.DB, Vcl.DBActns, System.Actions,
  Vcl.ActnList, funcoes_conversao, ntableAdo, Adodb, funcoes_edite,
  funcoes_server, JSon, fAltereLoteProduto,
  Vcl.StdCtrls, eventos_setget_text, funcoes_novoselecao, funcoes_uti,funcoes_uti_API,
  System.ImageList
  ;

type
  TfrmComplementaPreco = class(TForm)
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
    function Rastrea_ComplementoVenda: Boolean;
    function DesFazComplementoVenda: Boolean;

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

const
  _NOVOID = 'ID_LOTE';

var
  frmComplementaPreco: TfrmComplementaPreco;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TfrmComplementaPreco.FiltroMestre;
begin
  //
end;

{
  compl   original
  10       7
  17       11
  18       15/16
}

procedure TfrmComplementaPreco.FormClose(Sender: TObject;
  var Action: TCloseAction);
begin
  Action := Cafree;
end;

procedure TfrmComplementaPreco.FormCreate(Sender: TObject);
var
  str: string;
begin
  oAltereLote := TAltereLote.create;

  dtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  dtData2.Date := Date;
  adoVendaLink := TAdoDataSet.create(self);

  adoVendaLink := DevolveQuery
    ('SELECT * FROM VENDA_LINK where DATA_LINK BETWEEN ' + 'CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date)) + ')' + ' and CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', adoVendaLink);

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

procedure TfrmComplementaPreco.FormDestroy(Sender: TObject);
begin
  adoVendaLink.Destroy;
  EditeMestre.Free;
  oMestre.Destroy;
  oAltereLote.Free;
end;

procedure TfrmComplementaPreco.ConsultaExecute(Sender: TObject);
begin

  oMestre.oTable.DisableControls;

  oMestre.oTable := DevolveQuery
    ('SELECT * FROM VENDA_LINK where DATA_LINK BETWEEN ' + 'CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date)) + ')' + ' and CTOD(' +
    QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date)) + ')',
    dmadofinan.PATH_TRABALHO, '', oMestre.oTable);

  oMestre.oTable.enablecontrols;

end;

procedure TfrmComplementaPreco.MonteEdits;
begin
  //
end;

procedure TfrmComplementaPreco.MonteGrids;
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

procedure TfrmComplementaPreco.VendaLinkBeforeDelete(DataSet: TDataSet);
var
  ttabela: string;
begin
  if DataSet.FieldByName('Situacao').AsInteger > 1 then
  begin
    ShowMessage('Desfaça Calculos antes de Deletar');
    DataSet.Cancel;
    Abort;
  end;

  ttabela := 'VENDA_LINK';
  if not(MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0)
    = mrYes) then
  begin
    DataSet.Cancel;
    Abort;
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_CAMPO, ttabela);

end;

procedure TfrmComplementaPreco.VendaLinkBeforePost(DataSet: TDataSet);
var
  ttabela: string;
begin
  ttabela := 'VENDA_LINK';
  GraveRegistro(DataSet, dmadofinan.PATH_CAMPO, ttabela);
end;

function TfrmComplementaPreco.InclusaoNoBrowse(DataSet: TDataSet; Tipo: string)
  : TAdoDataSet;
var
  Bmark: TBookMark;
  oFiltro: TAdoFiltroEspecial;
  i: integer;
  tret: Boolean;
  onovoDados: TListaNovos;
  datastring, str: string;
  adovendaDisp: TAdoDataSet;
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

    // cmplementares origniais
    str := 'SELECT vendas.VENDAS_ID, vendas.data, vendas.safra, vendas.prod, vendas.cont, vendas.quant,'
      +' (valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
     + 'vendas.doc, vendas.firma, vendas.prod_tp, vendas.certif, vendas.complem ' + ' FROM  vendas ' +
         ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
      +' WHERE  (vendas.data BETWEEN ' + 'CTOD(' +
      QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldByName('DATA_CMP')
      .AsDateTime - 90)) + ')' + ' and CTOD(' +
      QuotedStr(FormatdateTime('mm/dd/yyyy', DataSet.FieldByName('DATA_CMP')
      .AsDateTime)) + ') ) ' + ' AND (vendas.FIRMA = ' +
      QuotedStr(DataSet.FieldByName('FIRMA_CMP').asString) + ') ' +
      ' AND (quant =  (SELECT        SUM(kg_lote) AS Expr1 ' +
      ' FROM lot_venda lot_venda_1 ' +
      ' WHERE (id_venda = vendas.vendas_id))) AND (NOT EXISTS ' +
      ' (SELECT id  FROM venda_link WHERE        (id_org = vendas.vendas_id))) and (vendas.complem = 0)'

  else if Tipo = 'C' then
    // complementos
    str :=
     'SELECT vendas.VENDAS_ID, vendas.data, vendas.safra, vendas.prod, vendas.cont, vendas.quant,'
      +' (valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
      +'vendas.doc, vendas.firma, vendas.prod_tp, vendas.certif, vendas.complem ' + ' FROM  vendas ' +
      ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
      +' WHERE  (vendas.data BETWEEN ' + 'CTOD(' +
      QuotedStr(FormatdateTime('mm/dd/yyyy', dtData1.Date - 90)) + ')' +
      ' and CTOD(' + QuotedStr(FormatdateTime('mm/dd/yyyy', dtData2.Date))
      + ') ) ' +

      ' AND  (NOT EXISTS ' +
      ' (SELECT id  FROM venda_link WHERE (id_cmp = vendas.vendas_id))) and (vendas.complem = 1)'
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

procedure TfrmComplementaPreco.actInserteOrigemUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldByName('Situacao').AsInteger = 0) and
    (dsDados.DataSet.FieldByName('ID_CMP').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else

    (Sender as TAction).Enabled := false;

end;

procedure TfrmComplementaPreco.DataSetDelete1Execute(Sender: TObject);
begin
  //
  dsDados.DataSet.Delete;
end;

procedure TfrmComplementaPreco.DataSetDelete1Update(Sender: TObject);
begin
  //
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    ((dsDados.DataSet.FieldByName('Situacao').AsInteger = 0) or
    (dsDados.DataSet.FieldByName('Situacao').AsInteger = 1)) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else

    (Sender as TAction).Enabled := false;

end;

procedure TfrmComplementaPreco.SairExecute(Sender: TObject);
begin
  Close;
end;

procedure TfrmComplementaPreco.SairUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.DataSet <> nil) and
    (dsDados.DataSet.State in [dsEdit, dsInsert]) then
    (Sender as TAction).Enabled := false
  else

    (Sender as TAction).Enabled := true;

end;

procedure TfrmComplementaPreco.DataSetInsert1Execute(Sender: TObject);
var
  i, ind: integer;
  Bmark: TBytes;
  tultatual: TDateTime;
  ocadpesq: TAdoDataSet;
begin
  Bmark := nil;
  if ((oMestre.oTable.RecordCount > 0) and (oMestre.oTable.active)) then
    Bmark := oMestre.oTable.GetBookMark;

  ocadpesq := InclusaoNoBrowse(dsDados.DataSet, 'C');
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
        {

          'DATA_LINK'; 'SITUACAO';
          'ID_CMP';
          'DATA_CMP';
          'SAFRA_CMP';
          'PROD_CMP';
          'CONT_CMP';
          'FIRMA_CMP';
          'PROD_TP';
          'CERTIF';
          'ID_ORG';
          'DATA_ORG';
          'SAFRA_ORG';
          'PROD_ORG';
          'CONT_ORG';
          'FIRMA_ORG';
          'PRODTP_O';
          'CERTIF_O';
          'QUANT_CMP';
          'QUANT_ORG';

        }
        Insert;
        FieldByName('DATA_LINK').AsDateTime := Date;
        FieldByName('SITUACAO').AsInteger := 0;
        FieldByName('ID_CMP').AsInteger := ocadpesq.FieldByName('VENDAS_ID').AsInteger;
        FieldByName('DATA_CMP').AsDateTime := ocadpesq.FieldByName('DATA')
          .AsDateTime;
        FieldByName('SAFRA_CMP').asString :=
          ocadpesq.FieldByName('SAFRA').asString;
        FieldByName('FIRMA_CMP').asString :=
          ocadpesq.FieldByName('FIRMA').asString;

        FieldByName('PROD_CMP').asString :=
          ocadpesq.FieldByName('PROD').asString;
        FieldByName('CONT_CMP').asString :=
          ocadpesq.FieldByName('CONT').asString;
        FieldByName('PROD_TP').AsInteger := ocadpesq.FieldByName('PROD_TP')
          .AsInteger;
        FieldByName('CERTIF').AsInteger := ocadpesq.FieldByName('CERTIF')
          .AsInteger;
        FieldByName('QUANT_CMP').AsFloat :=
          ocadpesq.FieldByName('QUANT').AsFloat;
        Post;
      end;
    end;
    oMestre.oTable.enablecontrols;
  end;
end;

procedure TfrmComplementaPreco.acDesligueOrigemExecute(Sender: TObject);
begin
  with oMestre.oTable do
  begin
    Edit;
    FieldByName('SITUACAO').AsInteger := 0;
    FieldByName('ID_ORG').AsInteger := 0;
    FieldByName('DATA_ORG').AsDateTime := Datavazia();
    FieldByName('SAFRA_ORG').asString := '';
    FieldByName('FIRMA_ORG').asString := '';
    FieldByName('PROD_ORG').asString := '';
    FieldByName('CONT_ORG').asString := '';
    FieldByName('PRODTP_O').AsInteger := 0;
    FieldByName('CERTIF_O').AsInteger := 0;
    FieldByName('QUANT_ORG').AsFloat := 0;

    Post;
  end;
end;

procedure TfrmComplementaPreco.acDesligueOrigemUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldByName('Situacao').AsInteger = 1) and
    (dsDados.DataSet.FieldByName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmComplementaPreco.actCalculeExecute(Sender: TObject);
var
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    Rastrea_ComplementoVenda;
  except

  end;
  Screen.Cursor := velhocursor;

end;

function TfrmComplementaPreco.Rastrea_ComplementoVenda: Boolean;

  function Rateie_Bulk_fino(odataset: TDataSet): Boolean;
  var
    desaprove, peq, mofo, total: double;
  begin
    odataset.Edit;
    odataset.FieldByName('BENEF_A').AsFloat := odataset.FieldByName('BENEF')
      .AsFloat + odataset.FieldByName('KG_RAT').AsFloat;
    odataset.FieldByName('KG_ENT_A').AsFloat := odataset.FieldByName('KG_ENT')
      .AsFloat + odataset.FieldByName('KG_RAT').AsFloat;
    if (odataset.FieldByName('KG_RAT').AsFloat = 0) then
    begin
      odataset.FieldByName('DESAPR_A').AsFloat :=
        odataset.FieldByName('DESAPR').AsFloat;
      odataset.FieldByName('PEQ_A').AsFloat :=
        odataset.FieldByName('PEQ').AsFloat;
      odataset.FieldByName('MOFO_A').AsFloat :=
        odataset.FieldByName('MOFO').AsFloat;

    end
    else
    begin
      if (odataset.FieldByName('DESAPR').AsFloat = 0.0) and
        (odataset.FieldByName('MOFO').AsFloat = 0.0) then
        odataset.FieldByName('PEQ_A').AsFloat := odataset.FieldByName('PEQ')
          .AsFloat + odataset.FieldByName('KG_RAT').AsFloat
      else
      begin
        desaprove := odataset.FieldByName('DESAPR').AsFloat;
        peq := odataset.FieldByName('peq').AsFloat;
        mofo := odataset.FieldByName('mofo').AsFloat;
        total := desaprove + peq + mofo;
        if total <> 0 then
        begin
          desaprove := trunc((desaprove / total) * odataset.FieldByName
            ('KG_RAT').AsFloat);
          peq := trunc((peq / total) * odataset.FieldByName('KG_RAT').AsFloat);
          mofo := trunc((mofo / total) * odataset.FieldByName('KG_RAT')
            .AsFloat);
          total := odataset.FieldByName('KG_RAT').AsFloat -
            (peq + mofo + desaprove);
          if (desaprove > mofo) and (desaprove > peq) then
            desaprove := desaprove + total
          else if (peq > mofo) and (peq > desaprove) then
            peq := peq + total
          else if (mofo > peq) and (mofo > desaprove) then
            mofo := mofo + total;
        end;
        odataset.FieldByName('DESAPR_A').AsFloat :=
          odataset.FieldByName('DESAPR').AsFloat + desaprove;
        odataset.FieldByName('PEQ_A').AsFloat := odataset.FieldByName('PEQ')
          .AsFloat + peq;
        odataset.FieldByName('MOFO_A').AsFloat := odataset.FieldByName('MOFO')
          .AsFloat + mofo;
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
  resto, maior, baserateio, restorateio, somaresto: double;
  Bmark: TBytes;
  oArray: TJSONArray;
  maxid, maxlotevenda: integer;
  adoProduto, adoSegue: TAdoDataSet;
  adoLot_venda_COMP: TAdoDataSet;
   oJson: TJsonArray;
    adoRetorno : TAdoDataSet;
begin
  //
  result := true;
  id_venda := oMestre.oTable.FieldByName('ID_ORG').AsInteger;
  id_cmp := oMestre.oTable.FieldByName('ID_CMP').AsInteger;

  oJson := TJsonArray.Create;
      oJson.Add('ID_ORG=' + inttostr(id_venda));
      oJson.Add('ID_CMP=' + inttostr(id_CMP));
      oJson.Add('sp_numero=561'); //[dbo].[Rastrea_ComplementoVenda]
      adoRetorno := TAdoDataSet.Create(nil);
      adoRetorno := Devolve_SP_SIMPLES(oJson,adoRetorno);
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 1)  THEN
      BEGIN

          oMestre.oTable.BeforePost := nil;

          oMestre.oTable.Edit;
          oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 2;
          GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'VENDA_LINK');
          oMestre.oTable.Post;
      END
      ELSE
         ShowMessage('Não FOI POSSIVEL Apropriar '+adoRetorno.FieldByName('RETORNO').AsString);

   exit;



  quant_cmp := oMestre.oTable.FieldByName('QUANT_CMP').AsFloat;
  quant_org := oMestre.oTable.FieldByName('QUANT_ORG').AsFloat;

  adolotes := TAdoDataSet.create(self);

  adocalc := TAdoDataSet.create(self);

  adocalc := DevolveQuery('SELECT * FROM VENDACALC WHERE ' + '(ID_ORG = ' +
    inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + inttostr(id_cmp) + ') ',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  if adocalc.RecordCount <> 0 then
  begin
    ShowMessage('Já Existem Calculos para este registro!!Ação Cancelada!!');
    exit;
  end;
  adocalc.Destroy;

  adoLot_venda_COMP := TAdoDataSet.create(self);
  try
    adoLot_venda_COMP := DevolveQuery('SELECT MAX(ID) as maxid from LOT_VENDA',
      dmadofinan.PATH_TRABALHO, '', adoLot_venda_COMP);
  except
    ShowMessage('LOT_VENDA não encontrado');
    result := false;
    exit;
  end;
  maxlotevenda := 0;
  if adoLot_venda_COMP.RecordCount > 0 then
    maxlotevenda := adoLot_venda_COMP.FieldByName('MAXID').AsInteger;
  adoLot_venda_COMP.Destroy;

  adocalc := TAdoDataSet.create(self);
  try
    adocalc := DevolveQuery('SELECT MAX(ID) as maxid from VENDACALC',
      dmadofinan.PATH_TRABALHO, '', adocalc);
  except
    ShowMessage('VENDACALC não encontrado');
    result := false;
    exit;
  end;
  maxid := 0;

  if adocalc.RecordCount > 0 then
    maxid := adocalc.FieldByName('MAXID').AsInteger;
  adocalc.Destroy;

  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT * FROM VENDACALC WHERE ID = null',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  // str := 'SELECT   *  FROM lot_venda '+
  // ' WHERE (id_venda = '+inttostr(id_venda)+')))';

  str := 'SELECT LOTE.'+  _NOVOID +', LOTE.setor, LOTE.prod, LOTE.safra, LOTE.lote,   LOTE.benef, LOTE.transp, '
    + 'LOTE.apronte, ' +
    'LOTE.fecha, LOTE.kg_faz, LOTE.kg_ent, LOTE.aprove, LOTE.desaprove, LOTE.bom, LOTE.b_rateio,'
    + 'LOTE.b_venda, LOTE.tipoprod, LOTE.peq, LOTE.po, LOTE.mofo, ' +
    ' LOTE.conversa, LOTE.kg_resto, LOTE.kg_bulk, LOTE.dta_resto, LOTE.ID_LOTE,'
    + ' lot_venda.dta_venda, lot_venda.dta_dep, lot_venda.tipoprod tipoprodvenda, lot_venda.tipokg, '
    + ' lot_venda.tipovenda, lot_venda.kg_lote, lot_venda.BULK_KG, lot_venda.fino, lot_venda.dalton, lot_venda.vassoura, lot_venda.po AS Expr8, lot_venda.certif,'
    + ' lot_venda.dta_evento' + ' FROM LOTE, lot_venda ' +
    ' WHERE  LOTE.ID_LOTE = lot_venda.id_lote AND (lot_venda.id_venda = ' +
    inttostr(id_venda) + ')';

  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);
  // monta os registros para a tabela
  while (not adolotes.Eof) do
  begin
    adocalc.Insert;
    inc(maxid, 1);
    adocalc.FieldByName('ID').AsInteger := maxid;

    adocalc.FieldByName('ID_CMP').AsInteger :=
      oMestre.oTable.FieldByName('ID_CMP').AsInteger;
    adocalc.FieldByName('ID_ORG').AsInteger :=
      oMestre.oTable.FieldByName('ID_ORG').AsInteger;
    adocalc.FieldByName('ID_LOTE').AsInteger := adolotes.FieldByName('ID_LOTE')
      .AsInteger;
    adocalc.FieldByName('PROD_TP').AsInteger := adolotes.FieldByName('tipokg')
      .AsInteger;

    adocalc.FieldByName('SAFRA').asString :=
      adolotes.FieldByName('SAFRA').asString;
    adocalc.FieldByName('SETOR').asString :=
      adolotes.FieldByName('SETOR').asString;
    adocalc.FieldByName('LOTE').asString :=
      adolotes.FieldByName('LOTE').asString;

    adocalc.FieldByName('PROD_TPLOT').AsInteger :=
      adolotes.FieldByName('tipoprod').AsInteger;

    adocalc.FieldByName('CERTIF').AsInteger :=
      oMestre.oTable.FieldByName('CERTIF').AsInteger;

    adocalc.FieldByName('BENEF').AsFloat :=
      adolotes.FieldByName('BENEF').AsFloat;
    adocalc.FieldByName('KG_FAZ').AsFloat :=
      adolotes.FieldByName('KG_FAZ').AsFloat;

    adocalc.FieldByName('KG_ENT').AsFloat :=
      adolotes.FieldByName('KG_ENT').AsFloat;
    adocalc.FieldByName('APROVE').AsFloat :=
      adolotes.FieldByName('APROVE').AsFloat;
    adocalc.FieldByName('DESAPR').AsFloat :=
      adolotes.FieldByName('DESAPROVE').AsFloat;
    adocalc.FieldByName('BOM').AsFloat := adolotes.FieldByName('BOM').AsFloat;
    adocalc.FieldByName('PEQ').AsFloat := adolotes.FieldByName('PEQ').AsFloat;
    adocalc.FieldByName('MOFO').AsFloat := adolotes.FieldByName('MOFO').AsFloat;

    adocalc.FieldByName('BENEF_A').AsFloat :=
      adolotes.FieldByName('BENEF').AsFloat;

    adocalc.FieldByName('KG_ENT_A').AsFloat :=
      adolotes.FieldByName('KG_ENT').AsFloat;
    adocalc.FieldByName('APROVE_A').AsFloat :=
      adolotes.FieldByName('APROVE').AsFloat;
    adocalc.FieldByName('DESAPR_A').AsFloat :=
      adolotes.FieldByName('DESAPROVE').AsFloat;
    adocalc.FieldByName('BOM_A').AsFloat := adolotes.FieldByName('BOM').AsFloat;
    adocalc.FieldByName('PEQ_A').AsFloat := adolotes.FieldByName('PEQ').AsFloat;
    adocalc.FieldByName('MOFO_A').AsFloat :=
      adolotes.FieldByName('MOFO').AsFloat;
    adocalc.FieldByName('KG_FAZ_A').AsFloat :=
      adolotes.FieldByName('KG_FAZ').AsFloat;

    adocalc.FieldByName('KG_LOTE').AsFloat :=
      adolotes.FieldByName('KG_LOTE').AsFloat;
    adocalc.FieldByName('BULK_KG').AsFloat := adolotes.FieldByName('BULK_KG').AsFloat;
    adocalc.FieldByName('FINO').AsFloat := adolotes.FieldByName('FINO').AsFloat;
    adocalc.FieldByName('DALTON').AsFloat :=
      adolotes.FieldByName('DALTON').AsFloat;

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
    calculado := Round(((adocalc.FieldByName('KG_LOTE').AsFloat / quant_org) *
      quant_cmp));
    if calculado = 0 then
    begin
       somaresto := somaresto + adocalc.FieldByName('KG_LOTE').AsFloat;
       adocalc.delete;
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
    calculado := Round(((adocalc.FieldByName('KG_LOTE').AsFloat / baserateio) *
      quant_cmp));

    adocalc.FieldByName('KG_RAT').AsFloat := calculado;
    resto := resto - adocalc.FieldByName('KG_RAT').AsFloat;

    adocalc.Post;
    adocalc.Next;
  end;


  adocalc.First;


  if (Bmark <> nil) and (resto <> 0.0) then
  begin
    adocalc.GotoBookMark(Bmark);
    adocalc.Edit;
    adocalc.FieldByName('KG_RAT').AsFloat := adocalc.FieldByName('KG_RAT')
      .AsFloat + resto;
    adocalc.Post;
  end;

  adocalc.First;
  while (not adocalc.Eof) do
  begin
    //
    // coloque
    // no kg_lote e bulk,dalton ou fino as quantidades em funcão do situação do lote

    // se o lote for bulk
    //

    adocalc.Edit;

    adocalc.FieldByName('KG_LOTE_A').AsFloat := adocalc.FieldByName('KG_LOTE')
      .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;

    adocalc.Post;

    if (adocalc.FieldByName('prod_tp').AsInteger = 0) then
    // contrato de venda bulk
    begin
      if (adocalc.FieldByName('PROD_TPLOT').AsInteger = 0) then
      // Lote tipo bulk
      begin
        adocalc.Edit;

        adocalc.FieldByName('BULK_A').AsFloat := adocalc.FieldByName('BULK_KG')
          .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;

        adocalc.FieldByName('BENEF_A').AsFloat := adocalc.FieldByName('BENEF')
          .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
        adocalc.FieldByName('KG_ENT_A').AsFloat := adocalc.FieldByName('KG_ENT')
          .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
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
      if (adocalc.FieldByName('prod_tp').AsInteger = 11) then
        adocalc.FieldByName('DALTON_A').AsFloat :=
          (adocalc.FieldByName('DALTON').AsFloat + adocalc.FieldByName
          ('KG_RAT').AsFloat)
      else
      begin
        if (adocalc.FieldByName('prod_tp').AsInteger = 1) then
          adocalc.FieldByName('FINO_A').AsFloat := adocalc.FieldByName('FINO')
            .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;

      end;
      adocalc.FieldByName('BENEF_A').AsFloat := adocalc.FieldByName('BENEF')
        .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
      adocalc.FieldByName('KG_ENT_A').AsFloat := adocalc.FieldByName('KG_ENT')
        .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
      adocalc.FieldByName('APROVE_A').AsFloat := adocalc.FieldByName('APROVE')
        .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
      adocalc.FieldByName('BOM_A').AsFloat := adocalc.FieldByName('BOM').AsFloat
        + adocalc.FieldByName('KG_RAT').AsFloat;

      adocalc.Post;
    end;

    adocalc.Next;
  end;

  // criar o adoLot_Venda_comp para os novos disponiveis nos lotes
  // ficar linkado com o contrato de venda complentar
  adoLot_venda_COMP := TAdoDataSet.create(self);
  adoLot_venda_COMP := DevolveQuery('SELECT * from LOT_VENDA where id = null',
    dmadofinan.PATH_ESCRITOR, '', adoLot_venda_COMP);

  /// Alterar  lotes
  str := 'SELECT * ' + '   FROM LOTE ' +
    ' WHERE  EXISTS (SELECT id from lot_venda where ' +
    '(LOTE.id_LOTE = lot_venda.id_lote) AND (lot_venda.id_venda = ' +
    inttostr(id_venda) + ') )';
  adolotes.Destroy;
  adolotes := TAdoDataSet.create(self);
  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);

  adocalc.First;
  while not adocalc.Eof do
  begin
    adolotes.Filter := '(ID_LOTE = ' + inttostr(adocalc.FieldByName('ID_LOTE')
      .AsInteger) + ')';
    adolotes.Filtered := true;
    adolotes.Edit;

    if (adocalc.FieldByName('BENEF').AsFloat <> adocalc.FieldByName('BENEF_A')
      .AsFloat) then
      adolotes.FieldByName('BENEF').AsFloat :=
        adocalc.FieldByName('BENEF_A').AsFloat;

    if (adocalc.FieldByName('KG_FAZ').AsFloat <> adocalc.FieldByName('KG_FAZ_A')
      .AsFloat) then
      adolotes.FieldByName('KG_FAZ').AsFloat :=
        adocalc.FieldByName('KG_FAZ_A').AsFloat;

    if (adocalc.FieldByName('KG_ENT').AsFloat <> adocalc.FieldByName('KG_ENT_A')
      .AsFloat) then
      adolotes.FieldByName('KG_ENT').AsFloat :=
        adocalc.FieldByName('KG_ENT_A').AsFloat;

    if (adocalc.FieldByName('APROVE').AsFloat <> adocalc.FieldByName('APROVE_A')
      .AsFloat) then
      adolotes.FieldByName('APROVE').AsFloat :=
        adocalc.FieldByName('APROVE_A').AsFloat;

    if (adocalc.FieldByName('DESAPR').AsFloat <> adocalc.FieldByName('DESAPR_A')
      .AsFloat) then
      adolotes.FieldByName('DESAPROVE').AsFloat :=
        adocalc.FieldByName('DESAPR_A').AsFloat;

    if (adocalc.FieldByName('BOM').AsFloat <> adocalc.FieldByName('BOM_A')
      .AsFloat) then
      adolotes.FieldByName('BOM').AsFloat :=
        adocalc.FieldByName('BOM_A').AsFloat;

    if (adocalc.FieldByName('PEQ').AsFloat <> adocalc.FieldByName('PEQ_A')
      .AsFloat) then
      adolotes.FieldByName('PEQ').AsFloat :=
        adocalc.FieldByName('PEQ_A').AsFloat;

    if (adocalc.FieldByName('MOFO').AsFloat <> adocalc.FieldByName('MOFO_A')
      .AsFloat) then
      adolotes.FieldByName('MOFO').AsFloat :=
        adocalc.FieldByName('MOFO_A').AsFloat;

    // adolotes.FieldByName('B_RATEIO').AsBoolean := true;

    adolotes.FieldByName('KG_RESTO').AsFloat := adolotes.FieldByName('KG_RESTO')
      .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
    // se contrato de venda bulk e o lote é fino ou dalton
    if ((adocalc.FieldByName('prod_tp').AsInteger = 0) and
      (adocalc.FieldByName('PROD_TPLOT').AsInteger <> 0)) then
    // contrato de venda bulk
    begin
      adolotes.FieldByName('KG_BULK').AsFloat := adolotes.FieldByName('KG_BULK')
        .AsFloat + adocalc.FieldByName('KG_RAT').AsFloat;
    end;
    adolotes.Post;

    // cria o novo registro para o adoLot_venda_complentar...

    adoLot_venda_COMP.Insert;
    inc(maxlotevenda, 1);
    adoLot_venda_COMP.FieldByName('ID').AsInteger := maxlotevenda;
    adoLot_venda_COMP.FieldByName('ID_VENDA').AsInteger := id_cmp;
    adoLot_venda_COMP.FieldByName('ID_LOTE').AsInteger :=
      adocalc.FieldByName('ID_LOTE').AsInteger;
    adoLot_venda_COMP.FieldByName('SAFRA').asString :=
      adolotes.FieldByName('SAFRA').asString;
    adoLot_venda_COMP.FieldByName('PROD').asString :=
      adolotes.FieldByName('PROD').asString;

    adoLot_venda_COMP.FieldByName('SETOR').asString :=
      adolotes.FieldByName('SETOR').asString;
    adoLot_venda_COMP.FieldByName('DTA_DEP').AsDateTime :=
      adolotes.FieldByName('DTA_ENT').AsDateTime;

    adoLot_venda_COMP.FieldByName('APRONTE').AsDateTime :=
      adolotes.FieldByName('APRONTE').AsDateTime;

    adoLot_venda_COMP.FieldByName('LOTE').asString :=
      adolotes.FieldByName('LOTE').asString;

    adoLot_venda_COMP.FieldByName('CONT').asString :=
      oMestre.oTable.FieldByName('CONT_CMP').asString;
    adoLot_venda_COMP.FieldByName('dta_venda').AsDateTime :=
      oMestre.oTable.FieldByName('DATA_CMP').AsDateTime;
    // prodtipo da venda
    adoLot_venda_COMP.FieldByName('TIPOVENDA').AsInteger :=
      adocalc.FieldByName('PROD_TP').AsInteger;
    adoLot_venda_COMP.FieldByName('TIPOPROD').AsInteger :=
      adocalc.FieldByName('PROD_TPLOT').AsInteger;

    adoLot_venda_COMP.FieldByName('CERTIF').AsInteger :=
      oMestre.oTable.FieldByName('CERTIF').AsInteger;
    adoLot_venda_COMP.FieldByName('FIRMA').asString :=
      oMestre.oTable.FieldByName('FIRMA_CMP').asString;

    adoLot_venda_COMP.FieldByName('KG_LOTE').AsFloat :=
      adocalc.FieldByName('KG_RAT').AsFloat;

    adoLot_venda_COMP.FieldByName('TIPOKG').AsInteger :=
      adocalc.FieldByName('PROD_TP').AsInteger;

    if (adocalc.FieldByName('prod_tp').AsInteger = 0) then
      adoLot_venda_COMP.FieldByName('BULK_KG').AsFloat :=
        adocalc.FieldByName('KG_RAT').AsFloat
    else
    begin
      if (adocalc.FieldByName('prod_tpLOT').AsInteger = 1) then
        adoLot_venda_COMP.FieldByName('FINO').AsFloat :=
          adocalc.FieldByName('KG_RAT').AsFloat
      else if (adocalc.FieldByName('prod_tpLOT').AsInteger = 11) then
        adoLot_venda_COMP.FieldByName('DALTON').AsFloat :=
          adocalc.FieldByName('KG_RAT').AsFloat;
    end;

    adoLot_venda_COMP.Post;

    adocalc.Next;
  end;

  // Grave ado_calc
  oArray := TJSONArray.create;
  adocalc.First;
  while not adocalc.Eof do
  begin
    str := ConstruaInclusao(adocalc, 'VENDACALC');
    oArray.Add(str);
    adocalc.Next;
  end;
  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

  except
    ShowMessage('Erro Gravar AdoCalc!! numero' + inttostr(oArray.Count) + ' ' +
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
    ShowMessage('Erro Gravar LOTE!! numero' + inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    raise;
  end;

  // Grave ado_calc
  oArray := TJSONArray.create;
  adoLot_venda_COMP.First;
  while not adoLot_venda_COMP.Eof do
  begin
    str := ConstruaInclusao(adoLot_venda_COMP, 'LOT_VENDA');
    oArray.Add(str);
    adoLot_venda_COMP.Next;
  end;
  try
    if oArray.Count > 0 then
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

  except
    result := false;
    ShowMessage('Erro Gravar LOT_VENDA!! numero' + inttostr(oArray.Count) + ' '
      + oArray.Items[0].Value);
    raise;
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
          QuotedStr(adolotes.FieldByName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldByName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldByName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldByName('PROD').asString) + ') ';
        adoProduto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          adoProduto);

        str := 'SELECT *  FROM SEGUE ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldByName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldByName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldByName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldByName('PROD').asString) + ') ';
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

  oMestre.oTable.Edit;
  oMestre.oTable.FieldByName('SITUACAO').AsInteger := 2;
  GraveRegistro(oMestre.oTable, dmadofinan.PATH_TRABALHO, 'VENDA_LINK');
  oMestre.oTable.Post;
end;

function TfrmComplementaPreco.DesFazComplementoVenda: Boolean;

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
   oJson: TJsonArray;
    adoRetorno : TAdoDataSet;
begin
  //
  result := true;
  id_venda := oMestre.oTable.FieldByName('ID_ORG').AsInteger;
  id_cmp := oMestre.oTable.FieldByName('ID_CMP').AsInteger;



  oJson := TJsonArray.Create;
      oJson.Add('ID_ORG=' + inttostr(id_venda));
      oJson.Add('ID_CMP=' + inttostr(id_CMP));
      oJson.Add('sp_numero=562'); //[dbo].[Rastrea_DesfazComplementoVenda]
      adoRetorno := TAdoDataSet.Create(nil);
      adoRetorno := Devolve_SP_SIMPLES(oJson,adoRetorno);
      IF (adoRetorno.FieldByName('RETORNO').AsInteger = 1)  THEN
      BEGIN

          oMestre.oTable.BeforePost := nil;

          oMestre.oTable.Edit;
          oMestre.oTable.FieldbyName('SITUACAO').AsInteger := 1;
          GraveRegistro(oMestre.oTable,dmadofinan.PATH_TRABALHO,'VENDA_LINK');
          oMestre.oTable.Post;
      END
      ELSE
         ShowMessage('Não FOI POSSIVEL DesApropriar '+adoRetorno.FieldByName('RETORNO').AsString);

   exit;













  quant_cmp := oMestre.oTable.FieldByName('QUANT_CMP').AsFloat;
  quant_org := oMestre.oTable.FieldByName('QUANT_ORG').AsFloat;

  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT SUM(KG_RAT) as tot_cmp FROM VENDACALC WHERE '
    + '(ID_ORG = ' + inttostr(id_venda) + ') AND ' + '(ID_CMP = ' +
    inttostr(id_cmp) + ') ', dmadofinan.PATH_ESCRITOR, '', adocalc);

  if adocalc.RecordCount = 0 then
  begin
    ShowMessage('Não Existe Calculos para este registro!!');

    exit;
  end
  else
  begin
    if (adocalc.FieldByName('tot_cmp').AsFloat <> quant_cmp) then
    begin
      ShowMessage('Valores VandaCalc diferem do Complemento!!Ação Cancelada');
      exit;
    end;
  end;
  adocalc.Destroy;
  adocalc := TAdoDataSet.create(self);
  adocalc := DevolveQuery('SELECT * FROM VENDACALC WHERE ' + '(ID_ORG = ' +
    inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + inttostr(id_cmp) + ') ',
    dmadofinan.PATH_ESCRITOR, '', adocalc);

  /// Alterar  lotes
  str := 'SELECT * ' + '   FROM LOTE ' +
    ' WHERE  EXISTS (SELECT id from vendacalc where ' +
    '(LOTE.id_LOTE = vendacalc.id_lote) AND (vendacalc.id_org = ' +
    inttostr(id_venda) + ') and (vendacalc.id_cmp = ' +
    inttostr(id_cmp) + ') )';

  adolotes := TAdoDataSet.create(self);
  adolotes := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '', adolotes);

  adocalc.First;
  while not adocalc.Eof do
  begin
    adolotes.Filter := '(ID_LOTE = ' + inttostr(adocalc.FieldByName('ID_LOTE')
      .AsInteger) + ')';
    adolotes.Filtered := true;

    adolotes.Edit;

    // adolotes.FieldByName('KG_RESTO').AsFloat := adolotes.FieldByName('KG_RESTO')
    // .AsFloat - adocalc.FieldByName('KG_RAT').AsFloat;
    // se contrato de venda bulk e o lote é fino ou dalton
    if ((adocalc.FieldByName('prod_tp').AsInteger = 0) and
      (adocalc.FieldByName('PROD_TPLOT').AsInteger <> 0)) then
    // contrato de venda bulk
    begin
      adolotes.FieldByName('KG_BULK').AsFloat := adolotes.FieldByName('KG_BULK')
        .AsFloat - adocalc.FieldByName('KG_RAT').AsFloat;
    end;

    if (adocalc.FieldByName('BENEF').AsFloat <> adocalc.FieldByName('BENEF_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('BENEF_A').AsFloat -
        adocalc.FieldByName('BENEF').AsFloat;
      adolotes.FieldByName('BENEF').AsFloat := adolotes.FieldByName('BENEF')
        .AsFloat - diferenca;
    end;
    if (adocalc.FieldByName('KG_FAZ').AsFloat <> adocalc.FieldByName('KG_FAZ_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('KG_FAZ_A').AsFloat -
        adocalc.FieldByName('KG_FAZ').AsFloat;
      adolotes.FieldByName('KG_FAZ').AsFloat := adolotes.FieldByName('KG_FAZ')
        .AsFloat - diferenca;
    end;

    if (adocalc.FieldByName('KG_ENT').AsFloat <> adocalc.FieldByName('KG_ENT_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('KG_ENT_A').AsFloat -
        adocalc.FieldByName('KG_ENT').AsFloat;
      adolotes.FieldByName('KG_ENT').AsFloat := adolotes.FieldByName('KG_ENT')
        .AsFloat - diferenca;
    end;
    if (adocalc.FieldByName('APROVE').AsFloat <> adocalc.FieldByName('APROVE_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('APROVE_A').AsFloat -
        adocalc.FieldByName('APROVE').AsFloat;
      adolotes.FieldByName('APROVE').AsFloat := adolotes.FieldByName('APROVE')
        .AsFloat - diferenca;
    end;
    if (adocalc.FieldByName('DESAPR').AsFloat <> adocalc.FieldByName('DESAPR_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('DESAPR_A').AsFloat -
        adocalc.FieldByName('DESAPR').AsFloat;
      adolotes.FieldByName('DESAPROVE').AsFloat :=
        adolotes.FieldByName('DESAPROVE').AsFloat - diferenca;
    end;
    if (adocalc.FieldByName('BOM').AsFloat <> adocalc.FieldByName('BOM_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('BOM_A').AsFloat -
        adocalc.FieldByName('BOM').AsFloat;
      adolotes.FieldByName('BOM').AsFloat := adolotes.FieldByName('BOM').AsFloat
        - diferenca;
    end;

    if (adocalc.FieldByName('PEQ').AsFloat <> adocalc.FieldByName('PEQ_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('PEQ_A').AsFloat -
        adocalc.FieldByName('PEQ').AsFloat;
      adolotes.FieldByName('PEQ').AsFloat := adolotes.FieldByName('PEQ').AsFloat
        - diferenca;
    end;
    if (adocalc.FieldByName('MOFO').AsFloat <> adocalc.FieldByName('MOFO_A')
      .AsFloat) then
    begin
      diferenca := adocalc.FieldByName('MOFO_A').AsFloat -
        adocalc.FieldByName('MOFO').AsFloat;
      adolotes.FieldByName('MOFO').AsFloat := adolotes.FieldByName('MOFO')
        .AsFloat - diferenca;
    end;

    adolotes.Post;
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
    ShowMessage('Erro Gravar LOTE!! numero' + inttostr(oArray.Count) + ' ' +
      oArray.Items[0].Value);
    raise;
  end;

  try
    GenericoAdoEdite('DELETE FROM VENDACALC WHERE ' + '(ID_ORG = ' +
      inttostr(id_venda) + ') AND ' + '(ID_CMP = ' + inttostr(id_cmp) + ') ',
      dmadofinan.PATH_ESCRITOR);

  except
    ShowMessage('Erro ao deletar vendacalc');
  end;

  try
    GenericoAdoEdite('DELETE FROM LOT_VENDA WHERE ' + '(ID_VENDA = ' +
      inttostr(id_cmp) + ') ', dmadofinan.PATH_ESCRITOR);

  except
    ShowMessage('Erro ao deletar LOT_VENDA');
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
          QuotedStr(adolotes.FieldByName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldByName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldByName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldByName('PROD').asString) + ') ';
        adoProduto := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
          adoProduto);

        str := 'SELECT *  FROM SEGUE ' + 'WHERE (LOTE = ' +
          QuotedStr(adolotes.FieldByName('LOTE').asString) + ') ' +
          ' AND (SETOR = ' + QuotedStr(adolotes.FieldByName('SETOR').asString) +
          ') ' + ' AND (SAFRA = ' + QuotedStr(adolotes.FieldByName('SAFRA')
          .asString) + ') ' + ' AND (PROD = ' +
          QuotedStr(adolotes.FieldByName('PROD').asString) + ') ';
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
  oMestre.oTable.Edit;
  oMestre.oTable.FieldByName('SITUACAO').AsInteger := 1;
  GraveRegistro(oMestre.oTable, dmadofinan.PATH_TRABALHO, 'VENDA_LINK');
  oMestre.oTable.Post;
end;

procedure TfrmComplementaPreco.actCalculeUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldByName('Situacao').AsInteger = 1) and
    (dsDados.DataSet.FieldByName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmComplementaPreco.actDescalculeExecute(Sender: TObject);
var
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;
  try
    DesFazComplementoVenda;
  except

  end;
  Screen.Cursor := velhocursor;

  //
end;

procedure TfrmComplementaPreco.actDescalculeUpdate(Sender: TObject);
begin
  if (dsDados <> nil) and (dsDados.State in [dsBrowse]) and
    (dsDados.DataSet.RecordCount > 0) and
    (dsDados.DataSet.FieldByName('Situacao').AsInteger = 2) and
    (dsDados.DataSet.FieldByName('ID_ORG').AsInteger <> 0) then
  begin
    (Sender as TAction).Enabled := true;
  end
  else
    (Sender as TAction).Enabled := false;

end;

procedure TfrmComplementaPreco.actInserteOrigemExecute(Sender: TObject);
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
        FieldByName('SITUACAO').AsInteger := 1;
        FieldByName('ID_ORG').AsInteger := ocadpesq.FieldByName('VENDAS_ID').AsInteger;
        FieldByName('DATA_ORG').AsDateTime := ocadpesq.FieldByName('DATA')
          .AsDateTime;
        FieldByName('SAFRA_ORG').asString :=
          ocadpesq.FieldByName('SAFRA').asString;
        FieldByName('FIRMA_ORG').asString :=
          ocadpesq.FieldByName('FIRMA').asString;

        FieldByName('PROD_ORG').asString :=
          ocadpesq.FieldByName('PROD').asString;
        FieldByName('CONT_ORG').asString :=
          ocadpesq.FieldByName('CONT').asString;
        FieldByName('PRODTP_O').AsInteger := ocadpesq.FieldByName('PROD_TP')
          .AsInteger;
        FieldByName('CERTIF_O').AsInteger := ocadpesq.FieldByName('CERTIF')
          .AsInteger;
        FieldByName('QUANT_ORG').AsFloat :=
          ocadpesq.FieldByName('QUANT').AsFloat;

        Post;
      end;
    end;

    oMestre.oTable.enablecontrols;

  end;

  //
end;

procedure TfrmComplementaPreco.SituacaoGetText(Sender: TField; var Text: String;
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
  result := inttostr(tcod);
  Lista := TStringList.create;
  Lista.Add('Complemento     ');
  Lista.Add('+Originario     ');
  Lista.Add('Apropriado Lotes');
  if tcod < 0 then
    exit;
  // if tcod = 99 then
  // tcod := (Lista.Count-1);
  result := Lista[tcod];
end;

function DESC_NSituacao(tcod: String): integer;
var
  Lista: TStrings;
begin

  Lista := TStringList.create;
  Lista.Add('COMPLEMENTO');
  Lista.Add('+ORIGINARIO');
  Lista.Add('APROPRIADO LOTES');
  result := Lista.IndexOf(trim(Uppercase(tcod)));
  // if result = (Lista.Count - 1)  then
  // result := 99;

end;

end.
