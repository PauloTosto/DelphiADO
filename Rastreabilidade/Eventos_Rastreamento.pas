unit Eventos_Rastreamento;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient, funcoes_conversao,
  Data.DBXDataSnap,  Data.DBXCommon, Data.SqlExpr, DBXJSON,
  funcoes_parceria, vcl.Mask, NumEdit, MetodoExposto, AdoParsePt,
  funcoes_server, class_configura_adotable, faltereLoteProduto,
  Eventos_SetGet_text, funcoes_check, fdisponiveisLotes; //
                    //IndyPeerImpl,
{
  // Protótipo de uma class
}

type

  TRastreaLoteVenda = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    FdtData1: TDateTimePicker;
    FdtData2: TDateTimePicker;
    FcbPesquiseAvancado: TCheckBox;
    FRgSelecao: TRadioGroup;
    FEdFazenda: TEdit;
    FEdCFOP: TEdit;

    FiltroFazenda: string;

    adocertificado: TadoDataSet;

    function GetPesquiseChecked(): boolean;
    function GetPeriodo(): String;

    procedure Valide_Quant(Sender: TField);
    procedure NFeLoteBeforePost(DataSet: TDataSet);
    procedure NFeLoteAfterPost(DataSet: TDataSet);
    procedure NFeLoteBeforeDelete(DataSet: TDataSet);
    procedure NFeLoteAfterDelete(DataSet: TDataSet);

    Procedure Recarregue_Disponivel();
    procedure IncluaNoLoteDisp(LocalLoteDisp: TadoDataSet; idlote: integer);

    Procedure Recarregue_LoteDisponivel();
    // procedure BusqueContaPlacon;

    procedure FiltroLoteDisp(DataSet: TDataSet);




    // procedure Lerconfiguracao;

    // procedure SelecaoIndex(index: Integer; fazenda, cfop: String);
    // procedure VendaDisp_to_NFeVenda;
  public
    // datasources

    VENDAS_ID : string;

    FFormDisponivel: TfrmDisponiveisLotes;
    oPesquisa: TPesquisa;

    dsVenda: TDataSource;

    dsLot_Venda: TDataSource;
    dsLoteDisp: TDataSource;

    oVenda: TAdoFiltroEspecial;

    oLoteDisp, oLot_Venda: TAdoFiltroEspecial;

    adoVenda: TadoDataSet;

    adoLot_Venda: TadoDataSet;
    adoLote_Disp: TadoDataSet;

    adoSomaLote, AdoLoteDisponivel: TadoDataSet;

    dbcbTipoProdItens: TDbCombobox;

    constructor Create(AOwner: TComponent; oFormPesq: TForm; oForm: TForm;
      dtData1, dtData2: TDateTimePicker; oEdFazenda: TEdit);

    destructor Destroy; override;

    procedure MonteGrids;
    procedure FiltroMestre(tdata1, tdata2: TDateTime);

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);
    procedure LoteDisp_to_Lot_Venda;

    // procedure CrieTabelas;

    // procedure CarregarClientesXML;

    property PesquiseChecked: boolean read GetPesquiseChecked;
    property Periodo: string read GetPeriodo;

    procedure MostreDisponivel();

    procedure Selecao_AtiveFiltro;

  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
    tipo, certif: integer;
    sdoquant: double;
    sdoValor: double;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

function PegCertificado(tsetor: string; Data_Ent: Tdate;
  OCertificado: TadoDataSet): integer;

const
  _NOVOID = 'ID_LOTE';

implementation

uses u_dmadofinan;

{ TRastreaLoteVenda }
const
  CACAU_ = '  1';

destructor TRastreaLoteVenda.Destroy;
begin

  adoLote_Disp.Destroy;
  adoLot_Venda.Destroy;
  adoVenda.Destroy;
  adocertificado.Destroy;
  inherited;
end;

constructor TRastreaLoteVenda.Create(AOwner: TComponent;
  oFormPesq, oForm: TForm; dtData1, dtData2: TDateTimePicker;
  oEdFazenda: TEdit);
var
  str: string;
  // oQuery :TAdoDataset;
begin
  inherited Create(AOwner);

  if dmadofinan.UD_APIMODO then
     VENDAS_ID := 'VENDAS_ID'
  ELSE
      VENDAS_ID := 'ID';

  adocertificado := TadoDataSet.Create(self);
  adocertificado := TadoDataSet.Create(self);
  adocertificado := DevolveQuery
    ('SELECT linkcert.setor, linkcert.inicio, linkcert.fim, certific.ncertif' +
    ' FROM linkcert, certific WHERE linkcert.id_certif = certific.id ',
    dmadofinan.PATH_TRABALHO, '', adocertificado);

  adoLot_Venda := TadoDataSet.Create(self);

  adoLote_Disp := TadoDataSet.Create(self);

  adoVenda := TadoDataSet.Create(self);

  dsVenda := TDataSource.Create(self);

  dsLot_Venda := TDataSource.Create(self);
  dsLoteDisp := TDataSource.Create(self);

  oVenda := TAdoFiltroEspecial.Create(self);
  oLoteDisp := TAdoFiltroEspecial.Create(self);

  oLot_Venda := TAdoFiltroEspecial.Create(self);

  // pega os lotes que ainda não foram linkados a NFes de entrada e/ou os saldos de lotes ainda não linkados
  Recarregue_Disponivel;

  adoVenda := DevolveQuery('SELECT * FROM VENDAS WHERE ID = null',
    dmadofinan.PATH_TRABALHO, '', adoVenda);

  FFormPesq := oFormPesq;
  FForm := oForm;

  FdtData1 := dtData1;
  FdtData2 := dtData2;

  FEdFazenda := oEdFazenda;
  // FcbPesquiseAvancado := cbPesquiseAvancado;

  // FRgSelecao := oRgSelecao;
  // FEdFazenda := oEdFazenda;
  // FEdCFOP := oEdCFOP;

  // FiltroFazenda := oEdFazenda.Text;

  FdtData1.Date := PrimeiroDiaMes(Date); // EncodeDate(Ano,Mes,Dia);
  FdtData2.Date := Date;

  with oVenda do
  begin
    oTable := adoVenda; // contratos
    oTable.Name := 'TabContratos';
    dsVenda.DataSet := oTable;
  end;

  with oLoteDisp do
  begin
    oTable := adoLote_Disp;
    oTable.Name := 'TabLoteDisp';
    dsLoteDisp.DataSet := oTable;
  end;

  with oLot_Venda do
  begin
    oTable := adoLot_Venda;
    oTable.Name := 'TabLot_Venda';
    dsLot_Venda.DataSet := oTable;

  end;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

  MonteGrids;

end;

//
procedure TRastreaLoteVenda.Consulte;
begin
  oVenda.oTable.DisableControls;

  oVenda.oTable.AfterScroll := nil;

  FiltroMestre(FdtData1.Date, FdtData2.Date);

  oVenda.oTable.AfterScroll := FiltroLoteDisp;

  dsVenda.DataSet := oVenda.oTable;
  oVenda.oTable.First;

  oVenda.oTable.EnableControls;
end;

procedure TRastreaLoteVenda.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
var
  otipo: TobjTipoProd;
begin
  if (cbTipoProd <> nil) then
  begin
    cbTipoProd.clear;
    otipo := TobjTipoProd.Create;
    otipo.cod := -1;
    cbTipoProd.Items.AddObject('TODOS', otipo);

  end;
  dmadofinan.AtualQuery('TIPOPROD');
  with dmadofinan.QrTipoProd do
  begin
    Filtered := false;
    sort := 'cod';
    First;
    while not Eof do
    begin
      otipo := TobjTipoProd.Create;
      otipo.cod := FieldByName('COD').asInteger;
      // dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
      then
      begin
        dbcbTipoProdItens.Items.AddObject(FieldByName('DESCRICAO')
          .AsString, otipo);
        if (cbTipoProd <> nil) then
          cbTipoProd.Items.AddObject(FieldByName('DESCRICAO').AsString, otipo);
      end;
      Next;
    end;
    First;
    // active := false;
  end;
  if (cbTipoProd <> nil) then
    if cbTipoProd.Items.Count > 0 then
      cbTipoProd.ItemIndex := 0;

end;

procedure TRastreaLoteVenda.Recarregue_Disponivel;

var
  str: string;
  oQuery: TadoDataSet;
  i: integer;
  ncertificado: integer;
  idlotedisp: integer;
  oJson: TJsonArray;
begin
  oQuery := TadoDataSet.Create(self);

  if dmadofinan.UD_APIMODO then
  begin
    oJson := TJsonArray.Create;
   // oJson.Add('FILTRO=1'); // retorna os   (BULK_KG <> 0.0) OR (FINO <> 0.0) OR (DALTON <> 0.0)
    oJson.Add('sp_numero=216'); //      [dbo].[cacau.sp_RecarregueDisponivel]
    oQuery := Devolve_SP_Simples(oJson, oQuery);

  end;
  oQuery.Filter := '';
  oQuery.Filtered := false;
  oQuery.First;

  adoLote_Disp.Destroy;
  adoLote_Disp := TadoDataSet.Create(self);
  adoLote_Disp.Clone(oQuery);
  adoLote_Disp.Recordset := nil;
  adoLote_Disp.Fields.clear;
  // adoremunera.FieldDefs.Delete(0);
  with adoLote_Disp.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  with adoLote_Disp.FieldDefs.AddFieldDef do
  begin
    Name := 'CERTIF';
    DataType := ftInteger;
  end;
  with adoLote_Disp.FieldDefs.AddFieldDef do
  begin
    Name := 'TIPOKG';
    DataType := ftInteger;
  end;
  with adoLote_Disp.FieldDefs.AddFieldDef do
  begin
    Name := 'KG_LOTE';
    DataType := ftFloat;
  end;

  adoLote_Disp.CreateDataSet;
  oLoteDisp.oTable := adoLote_Disp;
  oLoteDisp.oTable.DisableControls;
  idlotedisp := 0;
  oQuery.First;
  while not oQuery.Eof do
  begin

    ncertificado := PegCertificado(oQuery.FieldByName('SETOR').AsString,
      oQuery.FieldByName('DTA_ENT').AsDateTime, adocertificado);
    if ncertificado = 0 then
      i := -1;

    if (oQuery.FieldByName('BULK_KG').AsFloat <> 0.0) then
    begin
      adoLote_Disp.Insert;
      inc(idlotedisp, 1);
      adoLote_Disp.FieldByName('ID').asInteger := idlotedisp;
      adoLote_Disp.FieldByName('CERTIF').asInteger := ncertificado;
      adoLote_Disp.FieldByName('TIPOKG').asInteger := 0;
      adoLote_Disp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('BULK_KG').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (adoLote_Disp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          adoLote_Disp.FieldByName(adoLote_Disp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          adoLote_Disp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      adoLote_Disp.Post;
    end;

    if (oQuery.FieldByName('FINO').AsFloat <> 0.0) then
    begin
      adoLote_Disp.Insert;
      inc(idlotedisp, 1);
      adoLote_Disp.FieldByName('ID').asInteger := idlotedisp;

      adoLote_Disp.FieldByName('CERTIF').asInteger := ncertificado;

      adoLote_Disp.FieldByName('TIPOKG').asInteger := 1;
      adoLote_Disp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('FINO').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (adoLote_Disp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          adoLote_Disp.FieldByName(adoLote_Disp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          adoLote_Disp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      adoLote_Disp.Post;
    end;
    if (oQuery.FieldByName('DALTON').AsFloat <> 0.0) then
    begin
      adoLote_Disp.Insert;
      inc(idlotedisp, 1);
      adoLote_Disp.FieldByName('ID').asInteger := idlotedisp;

      adoLote_Disp.FieldByName('CERTIF').asInteger := ncertificado;

      adoLote_Disp.FieldByName('TIPOKG').asInteger := 11;
      adoLote_Disp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('DALTON').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (adoLote_Disp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          adoLote_Disp.FieldByName(adoLote_Disp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          adoLote_Disp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      adoLote_Disp.Post;
    end;
    oQuery.Next;
  end;
  oQuery.Destroy;

  oLoteDisp.oTable.EnableControls;


  // oLot_venda.oTable.FieldByName('KG_LOTE').OnValidate := nil;
  // oLot_venda.oTable.BeforePost := nil;
  // oLot_venda.oTable.AfterPost := nil;
  // oLot_venda.oTable.BeforeDelete := nil;
  // oLot_venda.oTable.AfterDelete := nil;

  adoLot_Venda := DevolveQuery
    ('SELECT id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep,'
    + ' apronte, tipoprod, tipokg, tipovenda, kg_lote, bulk_KG, fino, dalton, vassoura, '
    + 'po, certif, firma, cnpj, dta_evento,kg_lote as kg_lote_ant ' +
    ' FROM LOT_VENDA Where (id_venda < 9999997) ', dmadofinan.PATH_TRABALHO,
    '', adoLot_Venda);

  adoLot_Venda.FieldByName('KG_LOTE').OnValidate := Valide_Quant;
  adoLot_Venda.BeforePost := NFeLoteBeforePost;
  adoLot_Venda.AfterPost := NFeLoteAfterPost;

  adoLot_Venda.BeforeDelete := NFeLoteBeforeDelete;
  adoLot_Venda.AfterDelete := NFeLoteAfterDelete;

end;

procedure TRastreaLoteVenda.FiltroMestre(tdata1, tdata2: TDateTime);

var
  tmestre: integer;

  i, j: integer;
  tret, tret1: boolean;
  BMark: TBytes;
  detal1, datastring, str, sqlstring: string;
  _beforedelete, _afterdelete: TDataSetNotifyEvent;
begin
  with oVenda do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  detal1 := oPesquisa.Criterio['Itens1'].dump;
  tret := false;

  sqlstring := '';
  sqlstring := ' (vendas.DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata1) +
    ''') ) AND (vendas.DATA <= CTOD(''' + FormatDateTime('mm/dd/yyyy', tdata2)
    + ''') ) ';

  datastring := oPesquisa.Criterio['Mestre'].dump;
  if (datastring <> '') then
    sqlstring := sqlstring + ' AND ' + datastring;
  // id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif


  str:='SELECT vendas.Id, 	vendas.VENDAS_ID,	vendas.DATA,vendas.SAFRA,vendas.PROD,vendas.CONT, '
    +' vendas.quant, (valor + ISNULL(compl.VALOR_COMPLEM,0)) valor  ,'
     +'  CAST(ROUND((valor + ISNULL(compl.VALOR_COMPLEM,0))/ quant,2) as float) preco, '
  	+' vendas.DOC,	vendas.FIRMA,	vendas.MOV_ID,	vendas.OUTRO_ID, vendas.MUDA_INT,	vendas.PROD_TP,'
    +	'vendas.CERTIF, vendas.COMPLEM,'
    +'ISNULL(lk.ID_CMP,0) as ID_CMP , ISNULL(sobra.ID_CMP,0) as ID_CMP_Sobra from VENDAS '
       + ' LEFT JOIN  VENDAS_COMPLEM compl ON compl.SAFRA = vendas.safra and compl.PROD = vendas.PROD and compl.CONT = vendas.CONT '
       + ' LEFT JOIN  SOBRA_LINK sobra  ON (sobra.ID_ORG = VENDAS.VENDAS_ID)'
       + ' LEFT JOIN VENDA_LINK lk ON (lk.ID_ORG = VENDAS.VENDAS_ID) '
     +' where ' + sqlstring + ' order by vendas.data';


  oVenda.oTable := DevolveQuery(str, dmadofinan.PATH_ESCRITOR, '',
    oVenda.oTable);

  with (oVenda.oTable as TadoDataSet) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oVenda.Campos, oVenda.oTable, false);
      Next;
    end;

    EnableControls;
  end;
  oVenda.ColocaTotal;

end;

procedure TRastreaLoteVenda.FiltroLoteDisp(DataSet: TDataSet);
var
  tsetor: string;
  tdata: TDateTime;
  quant: double;
  i: integer;
  prod_tp, certif: string;
begin
  // id, data, safra, prod, cont,
  // quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif
  if DataSet.RecordCount = 0 then
  begin
    prod_tp := '-1';
    certif := '-1'
  end
  else
  begin
    prod_tp := DataSet.FieldByName('PROD_TP').AsString;
    certif := DataSet.FieldByName('CERTIF').AsString;
  end;
  // quant := DataSet.FieldByName('Quant').AsFloat;
  // tdata := DataSet.FieldByName('Data').AsDateTIme;

  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;

  FiltroFazenda := '';
  if (FEdFazenda <> nil) then
  begin
    if (FEdFazenda.Text <> '') then
    begin
      FiltroFazenda := ' AND (SETOR = ' + QuotedStr(FEdFazenda.Text) + ') '
    end;
  end;

  // oLoteDisp.oTable.Filter := '(SETOR = ' + QuotedStr(tsetor) + ') AND ' +
  if ((certif = '0') or (certif = '3') or (certif = '-1')) then
  begin
    oLoteDisp.oTable.Filter := '(TIPOKG = ' + prod_tp + ') AND ' +
      ' (KG_LOTE <> 0) AND (CERTIF = ' + certif + '   ) ' + FiltroFazenda;
  end
  else if (certif = '99') then
  begin
    oLoteDisp.oTable.Filter := '(TIPOKG = ' + prod_tp + ') AND ' +
      ' (KG_LOTE <> 0)  ' + FiltroFazenda;
  end
  else
    oLoteDisp.oTable.Filter := '((TIPOKG = ' + prod_tp + ') AND ' +
      ' (KG_LOTE <> 0) AND (CERTIF = ' + certif + ') ' + FiltroFazenda +
      ') OR ((TIPOKG = ' + prod_tp + ') AND ' +
      ' (KG_LOTE <> 0) AND (CERTIF = 3 ) ' + FiltroFazenda + ' )';

  oLoteDisp.oTable.sort := 'DTA_ENT';
  oLoteDisp.oTable.Filtered := true;

  with (oLoteDisp.oTable as TadoDataSet) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      Next;
    end;

  end;

  with oLoteDisp do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oLoteDisp.oTable.ControlsDisabled) then
    oLoteDisp.ColocaTotal;

  with oLot_Venda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLot_Venda.oTable.DisableControls;

  if DataSet.RecordCount > 0 then
  oLot_Venda.oTable.Filter := '(ID_VENDA = ' + DataSet.FieldByName('VENDAS_ID')
      .AsString + ')'
  else
    oLot_Venda.oTable.Filter := '(ID_VENDA = 0)';

  oLot_Venda.oTable.Filtered := true;

  with (oLot_Venda.oTable as TadoDataSet) do
  begin

    while not Eof do
    begin
      FuncaoSoma(oLot_Venda.Campos, oLot_Venda.oTable, false);
      Next;
    end;

  end;

  with oLot_Venda do
  begin

    oTable.First;
    oTable.EnableControls;
  end;

  // coloque os totais
  if not(oLot_Venda.oTable.ControlsDisabled) then
    oLot_Venda.ColocaTotal;

end;

function TRastreaLoteVenda.GetPeriodo: String;
begin
  if (FFormPesq <> nil) and (FdtData1 <> nil) and (FdtData2 <> nil) then
  begin
    result := datetostr(FdtData1.Date) + ' a ' + datetostr(FdtData2.Date)
  end
  else
    result := '';

end;

function TRastreaLoteVenda.GetPesquiseChecked: boolean;
begin
  if (FFormPesq <> nil) and (FcbPesquiseAvancado <> nil) then
  begin
    result := FcbPesquiseAvancado.Checked;
  end
  else
    result := false;

end;

procedure TRastreaLoteVenda.MonteGrids;
var
  campo: TField;
begin
  // id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif

  with oVenda do
  begin
    Campos.clear;

    Campos.Add('DATA');
    Campos.Cabecalho[Campos.Count - 1] := 'Data';

    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';

    Campos.Add('PROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Produto';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.Add('CONT');
    Campos.Cabecalho[Campos.Count - 1] := 'Contrato';
    Campos.Tamanho[Campos.Count - 1] := 12;

    oTable.FindField('FIRMA').onGetText := TGetSet.PlaconDescricaoGetText;
    Campos.Add('FIRMA');
    Campos.Cabecalho[Campos.Count - 1] := 'Cliente';
    Campos.Tamanho[Campos.Count - 1] := 30;

    oTable.FindField('PROD_TP').onGetText := TGetSet.TpProdGetText;

    Campos.Add('PROD_TP');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
    Campos.Tamanho[Campos.Count - 1] := 12;

    oTable.FindField('CERTIF').onGetText := TGetSet.CertificadoGetText;
    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certificado(s)';
    Campos.Tamanho[Campos.Count - 1] := 20;

    Campos.Add('QUANT');
    Campos.Cabecalho[Campos.Count - 1] := 'Quant(Kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('VALOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Vlr (R$)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('PRECO');
    Campos.Cabecalho[Campos.Count - 1] := 'P.Unit. (R$)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    oTable.FindField('COMPLEM').onGetText := TGetSet.VendaComplementoGetText;
    Campos.Add('COMPLEM');
    Campos.Cabecalho[Campos.Count - 1] := 'Tp Contrato';
    Campos.Tamanho[Campos.Count - 1] := 12;

  end;

  with oLot_Venda do
  begin
    Campos.clear;

    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    Campos.Add('TIPOPROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Colhido';
    Campos.Tamanho[Campos.Count - 1] := 8;

    oTable.FindField('CERTIF').onGetText := TGetSet.CertificadoGetText;
    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif';
    Campos.Tamanho[Campos.Count - 1] := 20;

    oTable.FindField('TIPOKG').onGetText := TGetSet.TpProdGetText;

    Campos.Add('TIPOKG');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('APRONTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Apronte';

    Campos.Add('DTA_DEP');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Depos';

    Campos.Add('DTA_EVENTO');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Evento';

    Campos.AddValores('KG_LOTE', 'Quant Link', 0, true, 0);
  end;

  with oLoteDisp do
  begin

    // id,  safra, prod, lote, setor,'+
    // ' dta_ent,apronte, tipoprod,'+
    // ' iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento
    //

    Campos.clear;

    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    Campos.Add('TIPOPROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Colhido';
    Campos.Tamanho[Campos.Count - 1] := 8;

    oTable.FindField('CERTIF').onGetText := TGetSet.CertificadoGetText;
    Campos.Add('CERTIF');
    Campos.Cabecalho[Campos.Count - 1] := 'Certif';
    Campos.Tamanho[Campos.Count - 1] := 20;

    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 4;

    Campos.Add('DTA_ENT');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Dep.';

    Campos.Add('DTA_EVENTO');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Evento';

    oTable.FindField('TIPOKG').onGetText := TGetSet.TpProdGetText;

    Campos.Add('TIPOKG');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
    Campos.Tamanho[Campos.Count - 1] := 8;

    Campos.AddValores('KG_LOTE', 'Kilos', 0, true, 0);

  end;

end;

procedure TRastreaLoteVenda.Recarregue_LoteDisponivel;
var
  str, tsetor, ss: string;
  // adoLoteFazenda:TAdoDataSet;
  idsetor: integer;
  oJson: TJsonArray;
begin

  // adoSomaLote,AdoLoteDisponivel

  adoSomaLote := TadoDataSet.Create(self);
  with adoSomaLote do
  begin
    with FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'Setor';
      DataType := ftString;
      size := 2;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftString;
      size := 12;
    end;

    with FieldDefs.AddFieldDef do
    begin
      Name := 'Inicio';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'Fim';
      DataType := ftDate;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'BULK_KG';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'FINO';
      DataType := ftFloat;
    end;
    with FieldDefs.AddFieldDef do
    begin
      Name := 'DALTON';
      DataType := ftFloat;
    end;

  end;
  adoSomaLote.CreateDataSet;

  AdoLoteDisponivel := TadoDataSet.Create(self);
  if dmadofinan.UD_APIMODO then
  begin
    oJson := TJsonArray.Create;
   // oJson.Add('FILTRO=2'); // retorna os   (ACUM_BULK <> 0.0) OR (ACUM_FINO <> 0.0) OR (ACUM_DALTON <> 0.0)
    oJson.Add('sp_numero=216'); // recarregue
    AdoLoteDisponivel := Devolve_SP_Simples(oJson, AdoLoteDisponivel);

  end
  else
  begin

    str := 'SELECT ' + _NOVOID + ',  safra, prod, lote, setor,' +
      ' dta_ent,apronte, tipoprod,' +
      ' iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento, '
      + ' SUM((iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +'
      + '    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +'
      + 'iif((tipoprod = 1)or(tipoprod=11),MOFO,0) - iif(tipoprod = 0,PO,0) )) as bulk_KG,'
      +
    // retirei o pó do bulk  2016 .. setembro
      'SUM((SELECT SUM(bulk_KG) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote) and (id_venda<>9999999) )) as ACUM_BULK,  ' +
      ' SUM(iif((tipoprod = 1), (bom-mofo) ,0 )) as fino,' +
      'SUM((SELECT  SUM(fino) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote) and ' + '(id_venda<>9999999) )) AS ACUM_FINO ,' +
      ' SUM(    iif((tipoprod = 11), (bom-mofo) ,0 )) as dalton,' +
      'SUM((SELECT  SUM(dalton) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote) ' + ' and (id_venda<>9999999) )) AS ACUM_dalton ' +
      ' from lote ' + ' WHERE ' +
      ' EXISTS (SELECT 1 AS Expr1  FROM  lot_venda  WHERE (id_lote = lote.' +
      _NOVOID + ') AND (id_venda <> 9999999)) ' +
      '  AND (prod = ''  1'') AND (kg_ent <> 0) or ' +
      '  (prod = ''  1'') AND (kg_ent <> 0) and (NOT EXISTS ' +
      ' (SELECT 1 AS Expr1 FROM lot_venda   WHERE (id_lote = lote.' + _NOVOID +
      '))) ' + ' GROUP BY ' + _NOVOID + ',  safra, prod, lote, setor,' +
      ' dta_ent,apronte, tipoprod,dta_evento';

    AdoLoteDisponivel := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      AdoLoteDisponivel);


    // AdoLoteDisponivel.Filter :=
    // '(ACUM_BULK <> 0.0) or (ACUM_DALTON <> 0.0) or (ACUM_FINO <> 0.0) ';
    // AdoLoteDisponivel.Filtered := true;

    AdoLoteDisponivel.First;
    while not AdoLoteDisponivel.Eof do
    begin

      { if (AdoLoteDisponivel.FieldByName('SETOR').AsString = ' 9') and
        (AdoLoteDisponivel.FieldByName('SAFRA').AsString = '2016') and
        (trim(AdoLoteDisponivel.FieldByName('LOTE').AsString) = '7') then
        ss := ''; }

      AdoLoteDisponivel.Edit;

      if (AdoLoteDisponivel.FieldByName('ACUM_BULK').AsFloat <> 0.0) then
      begin
        AdoLoteDisponivel.FieldByName('BULK_KG').AsFloat :=
          AdoLoteDisponivel.FieldByName('BULK_KG').AsFloat -
          AdoLoteDisponivel.FieldByName('ACUM_BULK').AsFloat;
      end;
      if (AdoLoteDisponivel.FieldByName('ACUM_FINO').AsFloat <> 0.0) then
      begin
        AdoLoteDisponivel.FieldByName('FINO').AsFloat :=
          AdoLoteDisponivel.FieldByName('FINO').AsFloat -
          AdoLoteDisponivel.FieldByName('ACUM_FINO').AsFloat;

      end;
      if (AdoLoteDisponivel.FieldByName('ACUM_DALTON').AsFloat <> 0.0) then
      begin
        AdoLoteDisponivel.FieldByName('DALTON').AsFloat :=
          AdoLoteDisponivel.FieldByName('DALTON').AsFloat -
          AdoLoteDisponivel.FieldByName('ACUM_DALTON').AsFloat;

      end;
      AdoLoteDisponivel.Post;

      { if (AdoLoteDisponivel.FieldByName('DALTON').AsFloat = 0.0) and
        (AdoLoteDisponivel.').AsFloat = 0.0)  and
        (AdoLoteDisponivel.FieldByName('FINO').AsFloat = 0.0)  then
        begin
        AdoLoteDisponivel.delete;
        continue;
        end; }
      AdoLoteDisponivel.Next;
    end;

  end;

  AdoLoteDisponivel.Filter := '(DALTON = 0) and (BULK_KG = 0) and (FINO = 0)';
  AdoLoteDisponivel.Filtered := true;
  AdoLoteDisponivel.First;
  while not AdoLoteDisponivel.Eof do
    AdoLoteDisponivel.Delete;

  AdoLoteDisponivel.Filter := '';
  AdoLoteDisponivel.Filtered := false;
  AdoLoteDisponivel.sort := 'SETOR,dta_evento';

  AdoLoteDisponivel.First;
  while (not AdoLoteDisponivel.Eof) do
  begin
    tsetor := AdoLoteDisponivel.FieldByName('SETOR').AsString;
    // if tsetor = ' 1' then
    // tsetor := ' 2';
    adoSomaLote.Filter := '(SETOR = ' + QuotedStr(tsetor) + ')';
    adoSomaLote.Filtered := true;
    if (adoSomaLote.RecordCount = 0) then
    begin
      // inc(idsetor,1);
      adoSomaLote.Insert;
      // adoSomaLote.FieldByName('ID').AsInteger := idSetor;
      adoSomaLote.FieldByName('SETOR').AsString := tsetor;
      // adoSomaLote.FieldByName('TIPO').AsString := 'BULK';

      adoSomaLote.FieldByName('BULK_KG').AsFloat :=
        AdoLoteDisponivel.FieldByName('BULK_KG').AsFloat;
      adoSomaLote.FieldByName('FINO').AsFloat := AdoLoteDisponivel.FieldByName
        ('FINO').AsFloat;
      adoSomaLote.FieldByName('DALTON').AsFloat := AdoLoteDisponivel.FieldByName
        ('DALTON').AsFloat;

      adoSomaLote.FieldByName('INICIO').AsDateTime :=
        AdoLoteDisponivel.FieldByName('dta_EVento').AsDateTime;
      adoSomaLote.FieldByName('FIM').AsDateTime := AdoLoteDisponivel.FieldByName
        ('dta_Evento').AsDateTime;
      adoSomaLote.Post;
    end
    else
    begin
      adoSomaLote.Edit;
      // adoSomaLote.FieldByName('SETOR').AsString := tsetor;
      adoSomaLote.FieldByName('BULK_KG').AsFloat :=
        adoSomaLote.FieldByName('BULK_KG').AsFloat +
        AdoLoteDisponivel.FieldByName('BULK_KG').AsFloat;
      adoSomaLote.FieldByName('FINO').AsFloat := adoSomaLote.FieldByName('FINO')
        .AsFloat + AdoLoteDisponivel.FieldByName('FINO').AsFloat;

      adoSomaLote.FieldByName('DALTON').AsFloat :=
        adoSomaLote.FieldByName('DALTON').AsFloat +
        AdoLoteDisponivel.FieldByName('DALTON').AsFloat;

      if adoSomaLote.FieldByName('INICIO').AsDateTime >
        AdoLoteDisponivel.FieldByName('dta_Evento').AsDateTime then
        adoSomaLote.FieldByName('INICIO').AsDateTime :=
          AdoLoteDisponivel.FieldByName('dta_Evento').AsDateTime;
      if adoSomaLote.FieldByName('FIM').AsDateTime <
        AdoLoteDisponivel.FieldByName('dta_Evento').AsDateTime then
        adoSomaLote.FieldByName('FIM').AsDateTime :=
          AdoLoteDisponivel.FieldByName('dta_Evento').AsDateTime;
      adoSomaLote.Post;
    end;
    { adolotedisponivel.Edit;
      adolotedisponivel.FieldbyName('ID_MESTRE').AsInteger := adosomalote.FieldByName('ID').AsInteger;
      adolotedisponivel.Post; }
    AdoLoteDisponivel.Next;
  end;






  // AdoLoteFazenda.Destroy;

end;

procedure TRastreaLoteVenda.MostreDisponivel;
begin

  Recarregue_LoteDisponivel;

  Application.CreateForm(TfrmDisponiveisLotes, FFormDisponivel);

  FFormDisponivel.Caption := 'LOTES DISPONIVEIS PARA VENDA';
  adoSomaLote.Filtered := false;
  adoSomaLote.First;
  FFormDisponivel.oFrmFiltro := TAdoFiltroEspecial.Create(FFormDisponivel);

  FFormDisponivel.oFrmDetalhes := TAdoFiltroEspecial.Create(FFormDisponivel);

  with FFormDisponivel.oFrmFiltro do
  begin
    oTable := adoSomaLote;
    oTable.Name := 'TabDisp';
    FFormDisponivel.dsDisponivel.DataSet := oTable;
    DBGrid := FFormDisponivel.DBGDisponivel;
    sbTotal := FFormDisponivel.sbDisponivel;
    FFormDisponivel.DBGDisponivel.DataSource := FFormDisponivel.dsDisponivel;

  end;

  with FFormDisponivel.oFrmDetalhes do
  begin
    oTable := AdoLoteDisponivel;
    oTable.Name := 'TabFaz';
    FFormDisponivel.dsDetalhes.DataSet := oTable;
    DBGrid := FFormDisponivel.DBGDetalhes;
    FFormDisponivel.DBGDetalhes.DataSource := FFormDisponivel.dsDetalhes;
  end;

  with FFormDisponivel.oFrmFiltro do
  begin
    Campos.clear;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;

    { Campos.Add('TIPO');
      Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
      Campos.Tamanho[Campos.Count - 1] := 12;
    }

    Campos.Add('INICIO');
    Campos.Cabecalho[Campos.Count - 1] := 'Inicio';

    Campos.Add('FIM');
    Campos.Cabecalho[Campos.Count - 1] := 'Fim';

    Campos.Add('BULK_KG');
    Campos.Cabecalho[Campos.Count - 1] := 'BULK(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('FINO');
    Campos.Cabecalho[Campos.Count - 1] := 'FINO(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    Campos.Soma[Campos.Count - 1] := true;

    Campos.Add('DALTON');
    Campos.Cabecalho[Campos.Count - 1] := 'DALTON(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;
    Campos.Soma[Campos.Count - 1] := true;
    ConfigureDbGrid;
  end;

  with FFormDisponivel.oFrmDetalhes do
  begin
    Campos.clear;
    // tippProd,setor, prod, safra, lote, apronte,dta_ent, benef, kg_ent,iif(dta_ent<>ctod(''''),dta_ent,apronte) as dta_informe, '+
    // 'iif(kg_ent=0,benef,kg_ent) as SDOKG_ENT,'
    Campos.Add('SAFRA');
    Campos.Cabecalho[Campos.Count - 1] := 'Safra';
    Campos.Tamanho[Campos.Count - 1] := 5;

    Campos.Add('SETOR');
    Campos.Cabecalho[Campos.Count - 1] := 'Setor';
    Campos.Tamanho[Campos.Count - 1] := 5;
    Campos.Add('LOTE');
    Campos.Cabecalho[Campos.Count - 1] := 'Lote';
    Campos.Tamanho[Campos.Count - 1] := 5;

    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    Campos.Add('TIPOPROD');
    Campos.Cabecalho[Campos.Count - 1] := 'Tipo Lote';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('dta_ent');
    Campos.Cabecalho[Campos.Count - 1] := 'Dta Dep';
    Campos.Tamanho[Campos.Count - 1] := 10;

    Campos.Add('BULK_KG');
    Campos.Cabecalho[Campos.Count - 1] := 'Bulk(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('FINO');
    Campos.Cabecalho[Campos.Count - 1] := 'Fino(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    Campos.Add('DALTON');
    Campos.Cabecalho[Campos.Count - 1] := 'Dalton(kg)';
    Campos.Tamanho[Campos.Count - 1] := 12;

    ConfigureDbGrid;
  end;

  FFormDisponivel.oFrmFiltro.oTable.First;
  while not FFormDisponivel.oFrmFiltro.oTable.Eof do
  begin
    FuncaoSoma(FFormDisponivel.oFrmFiltro.Campos,
      FFormDisponivel.oFrmFiltro.oTable, false);
    FFormDisponivel.oFrmFiltro.oTable.Next;
  end;
  FFormDisponivel.oFrmFiltro.oTable.First;
  FFormDisponivel.ShowModal();

end;

procedure TRastreaLoteVenda.IncluaNoLoteDisp(LocalLoteDisp: TadoDataSet;
  idlote: integer);

var
  str: string;
  oQuery: TadoDataSet;

  // ConnStr: WideString;
  // ojson: ClassAdoParse;
  i: integer;
  ncertificado, idlotedisp: integer;
  oJson: TJsonArray;
begin

  oQuery := TadoDataSet.Create(self);

  if dmadofinan.UD_APIMODO then
  begin
    oJson := TJsonArray.Create;
    oJson.Add('@Incluanolote=' + inttostr(idlote)); // recarregue
 //   oJson.Add('FILTRO=2'); // retorna os   (ACUM_BULK <> 0.0) OR (ACUM_FINO <> 0.0) OR (ACUM_DALTON <> 0.0)
    oJson.Add('sp_numero=216'); // recarregue

    oQuery := Devolve_SP_Simples(oJson, oQuery);

  end
  else
  begin

    str := 'SELECT ' + _NOVOID + ' as ID_LOTEDBF,  safra, prod, lote, setor,' +
      ' dta_ent,apronte, tipoprod,' +
      ' iif(dta_res <> ctod(''''),dta_res,iif(desaprove<>0,dta_aprove,dta_ent)) as dta_evento, '
      + ' SUM((iif((tipoprod = 0)or(tipoprod=21) or (tipoprod=61) or (tipoprod = 62),KG_ENT,0) +'
      + '    iif((tipoprod = 1)or(tipoprod=11),((desaprove+peq) -(quant_Pa+quant_ri)),0) +'
      + 'iif((tipoprod = 1)or(tipoprod=11),MOFO,0) - iif(tipoprod = 0,PO,0)  )) as bulk_KG,'
      +
    // retirei o po do bulk 2016 setembro
      'SUM((SELECT SUM(bulk_KG) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote)  and (id_venda<>9999999)   )) as ACUM_BULK,  ' +
      ' SUM(iif((tipoprod = 1), (bom-mofo) ,0 )) as fino,' +
      'SUM((SELECT  SUM(fino) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote) and ' + '(id_venda<>9999999) )) AS ACUM_FINO ,' +
      ' SUM(    iif((tipoprod = 11), (bom-mofo) ,0 )) as dalton,' +
      'SUM((SELECT  SUM(dalton) from lot_venda where (lote.' + _NOVOID +
      ' = id_lote) ' + ' and ((id_venda<>9999999) ))) AS ACUM_dalton ' +
      ' from lote ' + ' WHERE ' + ' (lote.' + _NOVOID + ' = ' + inttostr(idlote)
      + ') and (' +
      ' EXISTS (SELECT 1 AS Expr1  FROM  lot_venda  WHERE (id_lote = lote.' +
      _NOVOID + ') AND (id_venda <> 9999999)) ' +
      '  AND (prod = ''  1'') AND (kg_ent <> 0) or ' +
      '  (prod = ''  1'') AND (kg_ent <> 0) and (NOT EXISTS ' +
      ' (SELECT 1 AS Expr1 FROM lot_venda   WHERE (id_lote = lote.' + _NOVOID +
      '))) ) ' + ' GROUP BY ' + _NOVOID + ',  safra, prod, lote, setor,' +
      ' dta_ent,apronte, tipoprod,dta_evento';

    oQuery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oQuery);

    oQuery.Filter := // '(id_LOTEDBF = '+inttostr(idlote)+ ')';
      '(ACUM_BULK <> 0) or (ACUM_DALTON <> 0) or (ACUM_FINO <> 0) ';
    oQuery.Filtered := true;

    while not oQuery.Eof do
    begin
      oQuery.Edit;

      if (oQuery.FieldByName('ACUM_BULK').AsFloat <> 0) then
      begin
        oQuery.FieldByName('BULK_KG').AsFloat := oQuery.FieldByName('BULK_KG')
          .AsFloat - oQuery.FieldByName('ACUM_BULK').AsFloat;
      end;
      if (oQuery.FieldByName('ACUM_FINO').AsFloat <> 0) then
      begin
        oQuery.FieldByName('FINO').AsFloat := oQuery.FieldByName('FINO').AsFloat
          - oQuery.FieldByName('ACUM_FINO').AsFloat;
      end;
      if (oQuery.FieldByName('ACUM_DALTON').AsFloat <> 0) then
      begin
        oQuery.FieldByName('DALTON').AsFloat := oQuery.FieldByName('DALTON')
          .AsFloat - oQuery.FieldByName('ACUM_DALTON').AsFloat;
      end;
      oQuery.Post;
      oQuery.Next;
    end;

  end;

  oQuery.Filter := '';
  oQuery.Filtered := false;
  oQuery.First;

  if LocalLoteDisp.RecordCount > 0 then
  begin
    LocalLoteDisp.sort := 'ID';
    LocalLoteDisp.Last;
    idlotedisp := LocalLoteDisp.FieldByName('ID').asInteger;
  end
  else
    idlotedisp := 0;

  oQuery.First;
  while not oQuery.Eof do
  begin
    ncertificado := PegCertificado(oQuery.FieldByName('SETOR').AsString,
      oQuery.FieldByName('DTA_ENT').AsDateTime, adocertificado);
    if ncertificado = 0 then
      i := -1;
    if (oQuery.FieldByName('BULK_KG').AsFloat <> 0) then
    begin
      LocalLoteDisp.Insert;
      inc(idlotedisp, 1);
      LocalLoteDisp.FieldByName('ID').asInteger := idlotedisp;
      LocalLoteDisp.FieldByName('CERTIF').asInteger := ncertificado;
      LocalLoteDisp.FieldByName('TIPOKG').asInteger := 0;
      LocalLoteDisp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('BULK_KG').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (LocalLoteDisp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          LocalLoteDisp.FieldByName(LocalLoteDisp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          LocalLoteDisp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      LocalLoteDisp.Post;
    end;
    if (oQuery.FieldByName('FINO').AsFloat <> 0) then
    begin
      LocalLoteDisp.Insert;
      inc(idlotedisp, 1);
      LocalLoteDisp.FieldByName('ID').asInteger := idlotedisp;

      LocalLoteDisp.FieldByName('CERTIF').asInteger := ncertificado;

      LocalLoteDisp.FieldByName('TIPOKG').asInteger := 1;
      LocalLoteDisp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('FINO').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (LocalLoteDisp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          LocalLoteDisp.FieldByName(LocalLoteDisp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          LocalLoteDisp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      LocalLoteDisp.Post;
    end;
    if (oQuery.FieldByName('DALTON').AsFloat <> 0) then
    begin
      LocalLoteDisp.Insert;
      inc(idlotedisp, 1);
      LocalLoteDisp.FieldByName('ID').asInteger := idlotedisp;

      LocalLoteDisp.FieldByName('CERTIF').asInteger := ncertificado;

      LocalLoteDisp.FieldByName('TIPOKG').asInteger := 11;
      LocalLoteDisp.FieldByName('KG_LOTE').AsFloat :=
        oQuery.FieldByName('DALTON').AsFloat;
      for i := 0 to oQuery.FieldCount - 1 do
      begin
        if (LocalLoteDisp.FieldDefs.IndexOf(oQuery.Fields[i].DisplayName) < 0)
        then
          continue;
        if (oQuery.FieldDefs[i].DataType = ftBCD) then
          LocalLoteDisp.FieldByName(LocalLoteDisp.Fields[i].DisplayName).AsFloat
            := oQuery.Fields[i].AsFloat
        else
          LocalLoteDisp.FieldByName(oQuery.Fields[i].DisplayName).Value :=
            oQuery.Fields[i].Value;
      end;
      LocalLoteDisp.Post;
    end;
    oQuery.Next;
  end;
  oQuery.Destroy;

end;

procedure TRastreaLoteVenda.NFeLoteBeforeDelete(DataSet: TDataSet);
var
  id_item_nf: integer;
  adodataset: TadoDataSet;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  Filtered: boolean;
  id_lote, tipokg: integer;
  NecessarioIncluir: boolean;
begin
  //
  adodataset := oLoteDisp.oTable;

  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;

  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  Filtered := adodataset.Filtered;
  adodataset.Filtered := false;

  NecessarioIncluir := false;

  id_lote := DataSet.FieldByName('ID_LOTE').asInteger;
  tipokg := DataSet.FieldByName('TIPOKG').asInteger;

  // recompoe os saldos do lote display...se o record correspondente tiver sido carregado..
  adodataset.Filter := '(ID_LOTEDBF = ' + inttostr(id_lote) + ') AND (tipokg = '
    + inttostr(tipokg) + ') ';
  adodataset.Filtered := true;

  if (adodataset.RecordCount > 0) then
  begin
    adodataset.Edit;
    adodataset.FieldByName('KG_LOTE').AsFloat :=
      adodataset.FieldByName('KG_LOTE').AsFloat + DataSet.FieldByName
      ('KG_LOTE').AsFloat;

    if (tipokg = 0) then
    begin
      adodataset.FieldByName('BULK_KG').AsFloat :=
        adodataset.FieldByName('BULK_KG').AsFloat +
        DataSet.FieldByName('BULK_KG').AsFloat;
    end
    else if (tipokg = 1) then
    begin
      adodataset.FieldByName('FINO').AsFloat := adodataset.FieldByName('FINO')
        .AsFloat + DataSet.FieldByName('FINO').AsFloat;
    end
    else if (tipokg = 11) then
    begin
      adodataset.FieldByName('DALTON').AsFloat :=
        adodataset.FieldByName('DALTON').AsFloat + DataSet.FieldByName
        ('DALTON').AsFloat;
    end;
    adodataset.Post;
  end
  else
  begin
    NecessarioIncluir := true;

    // caso em que o lotedisp não estava na carga inicial porque tinha sido linkado totalmente anteriormente....

  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOT_VENDA');

  // quando necessario incluir na tabela virtual LOTEDISP
  // caso de link totalmente utilizado pelo contrato de venda e
  // deletado nesta ocasião
  if NecessarioIncluir then
  begin
    try
      adodataset.Filter := '(ID_LOTEDBF = ' + inttostr(id_lote) + ')';
      adodataset.Filtered := true;
      if adodataset.RecordCount > 0 then
      begin
        while adodataset.RecordCount <> 0 do
        begin
          adodataset.Delete;
        end;
      end;
      adodataset.Filter := '';
      adodataset.Filtered := false;

      IncluaNoLoteDisp(adodataset, id_lote);
    except
      ShowMessage('Erro ao Incluir registro em Tabela Virtual LOTEDISP')
    end;
  end;

  adodataset.Filter := tfilter;
  adodataset.Filtered := Filtered;
  adodataset.GotoBookMark(BMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;

  // valor que irá entrar no sdo das nfs
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
end;

procedure TRastreaLoteVenda.NFeLoteAfterDelete(DataSet: TDataSet);
var
  oBook: TBytes;
  i: integer;
begin
  oBook := DataSet.GetBookmark;
  with oLot_Venda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oLot_Venda.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookMark(oBook);
  end;
  DataSet.EnableControls;
  oLot_Venda.ColocaTotal;

  // altera totais do lote também
  oBook := oLoteDisp.oTable.GetBookmark;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;
  if oLoteDisp.oTable.RecordCount > 0 then
  begin
    oLoteDisp.oTable.First;
    while not oLoteDisp.oTable.Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      oLoteDisp.oTable.Next;
    end;
    oLoteDisp.oTable.GotoBookMark(oBook);
  end;
  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;

end;

procedure TRastreaLoteVenda.NFeLoteAfterPost(DataSet: TDataSet);
var
  oBook: TBytes;
  i: integer;
begin
  if dsVenda.DataSet.FieldByName('COMPLEM').asInteger = 1 then
  begin
    exit;
  end;

  oBook := DataSet.GetBookmark;
  with oLot_Venda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  DataSet.DisableControls;
  if DataSet.RecordCount > 0 then
  begin
    DataSet.First;
    while not DataSet.Eof do
    begin
      FuncaoSoma(oLot_Venda.Campos, DataSet, false);
      DataSet.Next;
    end;
    DataSet.GotoBookMark(oBook);
  end;
  DataSet.EnableControls;
  oLot_Venda.ColocaTotal;

  // altera totais do lote também
  oBook := oLoteDisp.oTable.GetBookmark;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  oLoteDisp.oTable.DisableControls;
  if oLoteDisp.oTable.RecordCount > 0 then
  begin
    oLoteDisp.oTable.First;
    while not oLoteDisp.oTable.Eof do
    begin
      FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
      oLoteDisp.oTable.Next;
    end;
    oLoteDisp.oTable.GotoBookMark(oBook);
  end;
  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;
end;

procedure TRastreaLoteVenda.NFeLoteBeforePost(DataSet: TDataSet);
var
  id_item_nf: integer;
  adodataset: TadoDataSet;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  Filtered: boolean;
  totquant: double;
  sdo_item: double;
  oExclua: TStrings;
  id_lote, tipokg: integer;
  incluanobrowse: boolean;
begin
  //
  if (DataSet.State in [dsEdit]) then
  begin

    if dsVenda.DataSet.FieldByName('COMPLEM').asInteger = 1 then
    begin
      ShowMessage('Nota de Complemento Não Pode ser Editada!!!');
      DataSet.Cancel;
      Abort;
    end;

    // valor que irá entrar no sdo das nfs
    // se for positivo soma ao saldo
    // se for negativo abate do saldo //
    totquant := DataSet.FieldByName('KG_LOTE_ANT').AsFloat -
      DataSet.FieldByName('KG_LOTE').AsFloat;
    // id_item_nf := DataSet.FieldByName('ID_LOTEDISP').asInteger;
    id_lote := DataSet.FieldByName('ID_LOTE').asInteger;
    tipokg := DataSet.FieldByName('TIPOKG').asInteger;

    adodataset := oLoteDisp.oTable;

    adodataset.DisableControls;
    BeforePost := adodataset.BeforePost;
    AfterPost := adodataset.AfterPost;
    adodataset.BeforePost := nil;
    adodataset.AfterPost := nil;

    BMark := adodataset.GetBookmark;
    tfilter := adodataset.Filter;
    Filtered := adodataset.Filtered;
    adodataset.Filtered := false;
    // adodataset.Filter := 'ID = ' + inttostr(id_item_nf);
    adodataset.Filter := '(ID_LOTEDBF = ' + inttostr(id_lote) +
      ') AND (tipokg = ' + inttostr(tipokg) + ') ';
    adodataset.Filtered := true;
    incluanobrowse := false;
    if (adodataset.RecordCount > 0) then
    begin
      sdo_item := adodataset.FieldByName('KG_LOTE').AsFloat;
      sdo_item := sdo_item + totquant;
      if (sdo_item < 0) then
      begin
        ShowMessage('Saldo Resultante Negativo!!!');
        adodataset.Filter := tfilter;
        adodataset.Filtered := Filtered;
        adodataset.GotoBookMark(BMark);
        adodataset.EnableControls;
        adodataset.BeforePost := BeforePost;
        adodataset.AfterPost := AfterPost;
        DataSet.Cancel;
        Abort;
      end;
      adodataset.Edit;
      // adodataset.FieldbyName('SDOKG_ENT').asFloat := 0;
      adodataset.FieldByName('KG_LOTE').AsFloat := sdo_item;
      if (adodataset.FieldByName('TIPOKG').asInteger = 0) then
        adodataset.FieldByName('BULK_KG').AsFloat := sdo_item
      else if (adodataset.FieldByName('TIPOKG').asInteger = 1) then
        adodataset.FieldByName('FINO').AsFloat := sdo_item
      else if (adodataset.FieldByName('TIPOKG').asInteger = 11) then
        adodataset.FieldByName('DALTON').AsFloat := sdo_item;

      adodataset.Post;
    end
    else
    begin
      incluanobrowse := true;
    end;

    DataSet.FieldByName('KG_LOTE_ANT').AsFloat :=
      DataSet.FieldByName('KG_LOTE').AsFloat;
    if (DataSet.FieldByName('TIPOKG').asInteger = 0) then
      DataSet.FieldByName('BULK_KG').AsFloat :=
        DataSet.FieldByName('KG_LOTE').AsFloat
    else if (DataSet.FieldByName('TIPOKG').asInteger = 1) then
      DataSet.FieldByName('FINO').AsFloat :=
        DataSet.FieldByName('KG_LOTE').AsFloat
    else if (DataSet.FieldByName('TIPOKG').asInteger = 11) then
      DataSet.FieldByName('DALTON').AsFloat :=
        DataSet.FieldByName('KG_LOTE').AsFloat;

    oExclua := TStringList.Create;
    oExclua.Add('KG_LOTE_ANT');
    // oExclua.Add('ID_LOTEDISP');
    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOT_VENDA', oExclua);
    oExclua.Destroy;

    if incluanobrowse then
    begin
      adodataset.Filter := '';
      adodataset.Filtered := false;
      try
        IncluaNoLoteDisp(adodataset, id_lote);
      except
        ShowMessage('Erro ao Incluir registro em Tabela Virtual LOTEDISP')
      end;

    end;

    adodataset.Filter := tfilter;
    adodataset.Filtered := Filtered;
    adodataset.GotoBookMark(BMark);
    adodataset.EnableControls;
    adodataset.BeforePost := BeforePost;
    adodataset.AfterPost := AfterPost;

  end;

end;

procedure TRastreaLoteVenda.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin

  if oPesquisa.Pagina['Mestre'] = nil then
    exit;

  with oPesquisa.Pagina['Mestre'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe1'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Detalhe2'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
        begin
          TWinControl(OEdite[i, j]).parent := FForm;
          TWinControl(OEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TRastreaLoteVenda.Selecao_AtiveFiltro;
begin
  FiltroLoteDisp(oVenda.oTable);
end;

procedure TRastreaLoteVenda.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  // ind, indcontrol, ind2: integer;
  Ano, Mes, Dia: word;
  MaskEdit1, MaskEdit2, MaskEdit3, MaskEdit4, MaskEdit5, MaskEdit6: TMaskEdit;
begin
  // with oEncapsulaProduto do
  // begin

  MaskEdit1 := TMaskEdit.Create(FForm);
  with MaskEdit1 do
  begin
    Left := 98;
    Top := 156;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    MaxLength := 60;
    TabOrder := 1;
    Text := '';
  end;
  MaskEdit2 := TMaskEdit.Create(FForm);
  with MaskEdit2 do
  begin
    Left := 98;
    Top := 183;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 2;
    Text := '';
  end;
  MaskEdit3 := TMaskEdit.Create(FForm);
  with MaskEdit3 do
  begin
    Left := 101;
    Top := 213;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 3;
    Text := '';
  end;
  MaskEdit4 := TMaskEdit.Create(FForm);
  with MaskEdit4 do
  begin
    Left := 101;
    Top := 250;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 7;
    Text := '';
  end;
  MaskEdit5 := TMaskEdit.Create(FForm);
  with MaskEdit5 do
  begin
    Left := 101;
    Top := 279;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;
  MaskEdit6 := TMaskEdit.Create(FForm);
  with MaskEdit6 do
  begin
    Left := 101;
    Top := 301;
    Width := 277;
    Height := 21;
    TabStop := false;
    CharCase := ecUpperCase;
    TabOrder := 8;
    Text := '';
  end;

  if oPesquisa.Pagina['Mestre'] <> nil then
    exit;

  oPesquisa.linhas.clear;
  oPesquisa.linhas.Add('E_ORIG');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Origem';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.linhas.Add('FORN_CLI');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Destino';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('DOC');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Doc.Fiscal';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

  oPesquisa.linhas.Add('CODIGOF');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Codigo Fiscal:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;

  oPesquisa.NovaPagina('Mestre');
  oPesquisa.Pagina['Mestre'].Caption := '&1) Notas Fiscais';

  oPesquisa.linhas.clear;
  oPesquisa.linhas.Add('CONT');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Contrato';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;
  // pesquise(

  oPesquisa.linhas.Add('PROD');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Produto:';
  oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit6;
  oPesquisa.NovaPagina('Itens1');
  oPesquisa.Pagina['Itens1'].Caption := '&2) Itens';

  oPesquisa.ActivePageIndex := 0;

  //
end;

procedure TRastreaLoteVenda.Valide_Quant(Sender: TField);
var
  id_lote, tipokg: integer;
  adodataset: TadoDataSet;
  BMark: TBytes;
  BeforePost, AfterPost: TDataSetNotifyEvent;
  tfilter: string;
  Filtered: boolean;
  totquant: double;
  sdo_item: double;
  oDataSet: TDataSet;
  mensagemerro: boolean;
  oQuery: TadoDataSet;
  str: string;
  i: integer;
  novototal: double;
begin
  //
  if TFloatField(Sender).Value < 0 then
    raise EInvalidOp.CreateFmt('Numero Negativo???', []);

  if TFloatField(Sender).Value = 0 then
    raise EInvalidOp.CreateFmt('Quant ZERO???', []);

  // LOT_VENDA
  oDataSet := (Sender as TField).DataSet;
  // valor que irá entrar no sdo dos lotes
  // se for positivo soma ao saldo
  // se for negativo abate do saldo //
  totquant := oDataSet.FieldByName('KG_LOTE_ANT').AsFloat -
    TFloatField(Sender).Value;

  novototal := oLot_Venda.Campos.total[oLot_Venda.Campos.Count - 1] -
    oDataSet.FieldByName('KG_LOTE_ANT').AsFloat + TFloatField(Sender).Value;

  if novototal > oVenda.oTable.FieldByName('QUANT').AsFloat then
  begin
    raise EInvalidOp.CreateFmt('Novo valor excede Venda?', []);
    exit;
  end;

  id_lote := oDataSet.FieldByName('ID_LOTE').asInteger;
  tipokg := oDataSet.FieldByName('TIPOKG').asInteger;

  adodataset := oLoteDisp.oTable;
  adodataset.DisableControls;
  BeforePost := adodataset.BeforePost;
  AfterPost := adodataset.AfterPost;
  adodataset.BeforePost := nil;
  adodataset.AfterPost := nil;
  mensagemerro := false;
  BMark := adodataset.GetBookmark;
  tfilter := adodataset.Filter;
  Filtered := adodataset.Filtered;
  adodataset.Filtered := false;
  // adodataset.Filter := 'ID = ' + inttostr(id_lotedisp);
  adodataset.Filter := '(ID_LOTEDBF = ' + inttostr(id_lote) + ') AND (tipokg = '
    + inttostr(tipokg) + ') ';

  adodataset.Filtered := true;
  if (adodataset.RecordCount > 0) then
  begin
    sdo_item := adodataset.FieldByName('KG_LOTE').AsFloat;

    sdo_item := sdo_item + totquant;
    if (sdo_item < 0) then
    begin
      mensagemerro := true;
    end;
  end;
  // verificar sentido disto...
  { else
    begin
    oQuery := TadoDataSet.Create(self);

    str := ' SELECT id, setor, prod, safra, lote,  dta_ent, benef,   ' +
    ' kg_ent, kg_ent as SDOKG_ENT ' + ' FROM lote WHERE ' + ' ID =  ' +
    inttostr(id_item_nf);
    oQuery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oQuery);
    if (oQuery.RecordCount > 0) then
    begin
    adodataset.Insert;
    for i := 0 to adodataset.FieldDefs.Count - 1 do
    begin
    if (oQuery.Fields.FindField(adodataset.Fields[i].FieldName) <> nil) then
    adodataset.FieldByName(adodataset.Fields[i].FieldName).Value :=
    oQuery.FieldByName(adodataset.FieldDefs[i].Name).Value;
    end;
    adodataset.Post;
    end;
    end; }
  adodataset.Filter := tfilter;
  adodataset.Filtered := Filtered;
  adodataset.GotoBookMark(BMark);
  adodataset.EnableControls;
  adodataset.BeforePost := BeforePost;
  adodataset.AfterPost := AfterPost;
  if mensagemerro then
    raise EInvalidOp.CreateFmt('Quant > Saldo Lote ?', []);

end;

/// //
///
///

procedure TRastreaLoteVenda.LoteDisp_to_Lot_Venda;

var
  // adodataset: TAdoDataset;
  BMark: TBytes;
  fieldNotify: TFieldNotifyEvent;
  BeforePost, BeforeDelete: TDataSetNotifyEvent;
  AfterPost, AfterDelete: TDataSetNotifyEvent;
  tfilter: string;
  Filtered: boolean;
  Lista: TStrings;
  i: integer;
  totlancado, totalancar, quant: double;
  arrayjson: TJsonArray;
  tid: integer;
  oArray: TJsonArray;
  str: string;
  oExclua: TStrings;
begin

  // with oEncapsulaFiscais do
  // begin

  if dsVenda.DataSet.FieldByName('COMPLEM').asInteger = 1 then
  begin
    ShowMessage('Nota de Complemento Operação não Permitida!');
    exit;
  end;

  if (oLoteDisp.oTable.RecordCount = 0) then
    exit;

  totalancar := oVenda.oTable.FieldByName('Quant').AsFloat;

  totlancado := 0; // oNfeLote.Campos.Total;
  if (oLot_Venda.oTable.RecordCount > 0) then
  begin
    BMark := oLot_Venda.oTable.GetBookmark;
    oLot_Venda.oTable.DisableControls;
    oLot_Venda.oTable.First;
    while (not oLot_Venda.oTable.Eof) do
    begin
      totlancado := totlancado + oLot_Venda.oTable.FieldByName
        ('KG_LOTE').AsFloat;
      oLot_Venda.oTable.Next;
    end;
    oLot_Venda.oTable.GotoBookMark(BMark);
    oLot_Venda.oTable.EnableControls;
  end;
  if (totlancado = totalancar) then
  begin
    ShowMessage('Não Há Sdo Quant a Ligar');
    exit;
  end;
  if (totlancado > totalancar) then
  begin
    ShowMessage('Erro Total Lançado Maior que do Item');
    exit;
  end;

  oLoteDisp.oTable.DisableControls;
  BMark := oLoteDisp.oTable.GetBookmark;
  tfilter := oLoteDisp.oTable.Filter;
  Filtered := oLoteDisp.oTable.Filtered;

  Lista := TStringList.Create();
  for i := 0 to oLoteDisp.DBGrid.SelectedRows.Count - 1 do
  begin
    try
      oLoteDisp.oTable.GotoBookMark(oLoteDisp.DBGrid.SelectedRows.Items[i]);
    except
      continue;
    end;
    Lista.Add(oLoteDisp.oTable.FieldByName('ID').AsString);
  end;

  if Lista.Count = 0 then
  begin
    oLoteDisp.oTable.First;

    while (not oLoteDisp.oTable.Eof) do
    begin
      Lista.Add(oLoteDisp.oTable.FieldByName('ID').AsString);
      oLoteDisp.oTable.Next;
    end;
  end;

  //
  fieldNotify := oLot_Venda.oTable.FindField('KG_LOTE').OnValidate;
  oLot_Venda.oTable.FindField('KG_LOTE').OnValidate := nil;
  BeforePost := oLot_Venda.oTable.BeforePost;
  BeforeDelete := oLot_Venda.oTable.BeforeDelete;
  AfterPost := oLot_Venda.oTable.AfterPost;
  AfterDelete := oLot_Venda.oTable.AfterDelete;

  oLot_Venda.oTable.BeforePost := nil;
  oLot_Venda.oTable.BeforeDelete := nil;
  oLot_Venda.oTable.AfterPost := nil;
  oLot_Venda.oTable.AfterDelete := nil;

  oExclua := TStringList.Create;
  oExclua.Add('KG_LOTE_ANT');
  // oExclua.Add('ID_LOTEDISP');

  oLot_Venda.oTable.DisableControls;
  tid := 1;
  str := 'Select MAX(ID)  from LOT_VENDA';
  arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_ESCRITOR);
  if (arrayjson.size > 0) then
  begin
    tid := strtoInt(arrayjson.Get(0).Value) + 1;
  end;
  totalancar := totalancar - totlancado;
  for i := 0 to Lista.Count - 1 do
  begin
    if (totalancar = 0) then
      break;

    oLoteDisp.oTable.Filtered := false;
    if oLoteDisp.oTable.RecordCount = 0 then
      break;
    oLoteDisp.oTable.Filter := 'ID = ' + Lista[i];
    oLoteDisp.oTable.Filtered := true;

    if (oLoteDisp.oTable.FieldByName('KG_LOTE').AsFloat > 0) then
    begin
      quant := oLoteDisp.oTable.FieldByName('KG_LOTE').AsFloat;

      if (quant > totalancar) then
      begin
        quant := totalancar;
        // totalancar := 0;
      end;

      with oLot_Venda.oTable do
      begin
        try
          Append;

          FieldByName('ID').asInteger := tid;
          inc(tid, 1);

          FieldByName('ID_LOTE').asInteger := oLoteDisp.oTable.FieldByName
            ('ID_LOTEDBF').asInteger;

          // FieldByName('ID_LOTEDISP').asInteger :=
          // oLoteDisp.oTable.FieldByName('ID').asInteger;

          FieldByName('ID_VENDA').asInteger := oVenda.oTable.FieldByName('VENDAS_ID')
            .asInteger;

          FieldByName('DTA_DEP').AsDateTime := oLoteDisp.oTable.FieldByName
            ('DTA_ENT').AsDateTime;

          // vendas
          // id, data, safra, prod, cont, quant, valor, preco, doc, firma, mov_id, outro_id, muda_int, prod_tp, certif
          //
          // ('SELECT id, id_venda, id_lote, safra, cont, prod, lote, setor, dta_venda, dta_dep,'
          // + ' apronte, tipoprod, tipokg, tipovenda, kg_lote, bulk, fino, dalton, vassoura, '
          // + 'po, certif, firma, cnpj, dta_evento,0 as kg_lote_ant ' +
          // ' FROM LOT_VENDA Where id = null

          FieldByName('DTA_VENDA').AsDateTime :=
            oVenda.oTable.FieldByName('Data').AsDateTime;
          FieldByName('CONT').AsString := oVenda.oTable.FieldByName
            ('CONT').AsString;
          FieldByName('FIRMA').AsString := oVenda.oTable.FieldByName
            ('FIRMA').AsString;

          FieldByName('TIPOVENDA').AsString :=
            oVenda.oTable.FieldByName('PROD_TP').AsString;

          FieldByName('CERTIF').AsString := oVenda.oTable.FieldByName
            ('CERTIF').AsString;

          FieldByName('BULK_KG').AsFloat := 0;
          FieldByName('FINO').AsFloat := 0;
          FieldByName('DALTON').AsFloat := 0;
          FieldByName('VASSOURA').AsFloat := 0;
          FieldByName('PO').AsFloat := 0;
          FieldByName('TIPOKG').asInteger := oLoteDisp.oTable.FieldByName
            ('TIPOKG').asInteger;
          FieldByName('TIPOPROD').asInteger := oLoteDisp.oTable.FieldByName
            ('TIPOPROD').asInteger;
          FieldByName('CERTIF').asInteger := oLoteDisp.oTable.FieldByName
            ('CERTIF').asInteger;

          if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 0) then
            FieldByName('BULK_KG').AsFloat := quant
          else if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 1) then
            FieldByName('FINO').AsFloat := quant
          else if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 11) then
            FieldByName('DALTON').AsFloat := quant;

          FieldByName('DTA_EVENTO').AsDateTime :=
            oLoteDisp.oTable.FieldByName('DTA_EVENTO').AsDateTime;

          FieldByName('APRONTE').AsDateTime := oLoteDisp.oTable.FieldByName
            ('APRONTE').AsDateTime;

          FieldByName('PROD').AsString := oLoteDisp.oTable.FieldByName
            ('PROD').AsString;

          FieldByName('LOTE').AsString := oLoteDisp.oTable.FieldByName
            ('LOTE').AsString;
          FieldByName('SETOR').AsString := oLoteDisp.oTable.FieldByName
            ('SETOR').AsString;
          FieldByName('SAFRA').AsString := oLoteDisp.oTable.FieldByName
            ('SAFRA').AsString;

          FieldByName('KG_LOTE').AsFloat := quant;
          FieldByName('KG_LOTE_ANT').AsFloat := quant;

          totalancar := totalancar - quant;

          // para combatibilizar com o itensfis..
          GraveRegistro(oLot_Venda.oTable, dmadofinan.PATH_TRABALHO,
            'LOT_VENDA', oExclua);
          Post;
        finally
        end;
      end;

      oLoteDisp.oTable.Edit;
      oLoteDisp.oTable.FieldByName('KG_LOTE').AsFloat :=
        oLoteDisp.oTable.FieldByName('KG_LOTE').AsFloat - quant;
      if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 0) then
        oLoteDisp.oTable.FieldByName('BULK_KG').AsFloat :=
          oLoteDisp.oTable.FieldByName('BULK_KG').AsFloat - quant
      else if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 1) then
        oLoteDisp.oTable.FieldByName('FINO').AsFloat :=
          oLoteDisp.oTable.FieldByName('FINO').AsFloat - quant
      else if (oLoteDisp.oTable.FieldByName('TIPOKG').asInteger = 11) then
        oLoteDisp.oTable.FieldByName('DALTON').AsFloat :=
          oLoteDisp.oTable.FieldByName('DALTON').AsFloat - quant;

      oLoteDisp.oTable.Post;
    end;
  end;

  // construa gravação em bloco e soma totais browse
  with oLot_Venda do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  oLot_Venda.oTable.FindField('KG_LOTE').OnValidate := fieldNotify;
  oLot_Venda.oTable.BeforePost := BeforePost;
  oLot_Venda.oTable.BeforeDelete := BeforeDelete;
  oLot_Venda.oTable.AfterPost := AfterPost;
  oLot_Venda.oTable.AfterDelete := AfterDelete;

  oLoteDisp.oTable.Filter := tfilter;
  oLoteDisp.oTable.Filtered := Filtered;
  with oLoteDisp do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;
  with oLoteDisp.oTable do
  begin
    if RecordCount > 0 then
    begin
      First;
      while not Eof do
      begin
        FuncaoSoma(oLoteDisp.Campos, oLoteDisp.oTable, false);
        Next;
      end;
      try
        if oLoteDisp.oTable.BookmarkValid(BMark) then
          oLoteDisp.oTable.GotoBookMark(BMark);
      except
      end;
    end;
  end;

  oLoteDisp.oTable.EnableControls;
  oLoteDisp.ColocaTotal;

  with oLot_Venda.oTable do
  begin
    First;
    while not Eof do
    begin
      FuncaoSoma(oLot_Venda.Campos, oLot_Venda.oTable, false);
      Next;
    end;
  end;

  with oLot_Venda.oTable do
  begin
    First;
    EnableControls;
  end;
  oLot_Venda.ColocaTotal;
  // end;

end;

function PegCertificado(tsetor: string; Data_Ent: Tdate;
  OCertificado: TadoDataSet): integer;
begin
  result := 0;
  OCertificado.Filter := '(SETOR = ' + QuotedStr(tsetor) + ' )';
  OCertificado.Filtered := true;
  if (OCertificado.RecordCount > 0) then
  begin
    OCertificado.First;
    while (not OCertificado.Eof) do
    begin
      if (Data_Ent >= OCertificado.FieldByName('INICIO').AsDateTime) and
        (Data_Ent <= OCertificado.FieldByName('FIM').AsDateTime) then
        result := result + OCertificado.FieldByName('nCERTIF').asInteger;
      OCertificado.Next;
    end;
  end;
  OCertificado.Filtered := false;
end;

end.
