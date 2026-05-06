unit Eventos_Produto;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient, Vcl.Samples.Spin,
  Data.DBXDataSnap
  //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON,
  funcoes_parceria, Vcl.Mask, NumEdit,
  funcoes_server, class_configura_adotable, faltereLoteProduto,
  Eventos_SetGet_text, funcoes_check, fThreadAtividade,
  fAtividade_CltPonto, funcoes_trab_cliente, Funcoes_linq;

{
  // Protótipo de uma class
}

type

  TProdutoMethodo = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    safra_ant, produto_ant, safrafim_ant: string;
    contratosvenda_ant: string;
    indexrgVendas_ant: integer;

    FCbSafra, FCbProdutos, FCbTipoProd: TComboBox;
    FedContratos: TEdit;
    FRgEstagio, FRgDestinos, FrgVendas: TRadioGroup;
    FseAnos: TSpinEdit;
    FtbRecalcula: TToolButton;
    FTipoRelatorio: Boolean;
    FTsFruta: TTabSheet;
    FTsDestino: TTabSheet;
    FTsSobra: TTabSheet;
    function GetCbProduto(): TComboBox;
    function GetIndexEstagio(): integer;
    function GetIndexDestinos(): integer;
    function GetTipoRelatorio(): Boolean;
    procedure SetTipoRelatorio(lValue: Boolean);

    function VerifiqueRecalcula(DataSet: TDataSet): Boolean;

  public
    // datasources

    // conversao : double;
    ListaCodigo: TStrings;

    DsProdLote: TDataSource;
    dsProdMov: TDataSource;
    dsProdRec: TDataSource;
    dsFruta: TDataSource;
    dsDestino, dsSobra: TDataSource;

    // adodataset
    ADOProdLote: TADODataSet;
    ADOProdMov: TADODataSet;
    ADOProdRec: TADODataSet;
    qrTRIAG_MOV: TADODataSet;

    ADOFruta: TADODataSet;
    ADODestino: TADODataSet;
    adoSobra: TADODataSet;

    // adofiltro
    oProdLote, oProdMov, oProdRec, oProdFruta, oProdDestino,
      oProdSobra: TAdoFiltroEspecial;

    oParceria: TdadosParceiro;

    oPesquisa: TPesquisa;

    ListaLote: TStrings;
    inicio: TDateTime;
    Lig_mensagem: Boolean;

    DBCBSafra, dbcbTipoProdLote, dbcbTipoProdLote_edita,
      dbcbTipoProd: TDbCombobox;

    constructor Create(AOwner: TComponent; oFormPesq, oForm: TForm;
      oTsFruta, oTsDestino, oTsSobra: TTabSheet);

    destructor Destroy; override;

    procedure ProdMovBeforePost(DataSet: TDataSet);
    procedure ProdMovAfterPost(DataSet: TDataSet);
    procedure ProdMovBeforeDelete(DataSet: TDataSet);
    procedure ProdMovAfterDelete(DataSet: TDataSet);
    procedure ProdMovAfterCancel(DataSet: TDataSet);
    procedure ProdMovBeforeCancel(DataSet: TDataSet);

    procedure ProdLoteBeforePost(DataSet: TDataSet);
    procedure ProdLoteonNewRecord(DataSet: TDataSet);
    procedure ProdLoteBeforeDelete(DataSet: TDataSet);

    function GraveTriag_Mov(DataSet, qrTRIAG_MOV: TDataSet): Boolean;
    function AltereTriag_Mov(DataSet, qrTRIAG_MOV: TDataSet): Boolean;

    procedure AltereLote(DataSet: TDataSet);
    procedure RateieNatura(DataSet: TDataSet);
    procedure NovoRateieLote(DataSet: TDataSet);

    function Reconstrua_Editados: Boolean;
    procedure FiltroProdMov_Recalcula(DataSet: TDataSet);

    procedure FiltroMestre;
    procedure FiltroProdMov(DataSet: TDataSet);
    procedure MonteGrids;

    Procedure Preencha_ComboProdutos(cbProdutos: TComboBox);
    Procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);
    procedure Preencha_CompoSafra(cbSafra: TCustomComboBox);

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    property cbProduto: TComboBox read GetCbProduto;
    property IndexEstagio: integer read GetIndexEstagio;
    property IndexDestinos: integer read GetIndexDestinos;

    property TipoRelatorio: Boolean read GetTipoRelatorio
      write SetTipoRelatorio;

  end;

  TobjProd = Class(TObject)
    cod: string;
    Natura: string;
    Unid_bene: string;
    Conversao: double;
    Parceria: double;
    Reinvest: double;
  end;

  TRegProd = Class(TObject)
    transp: TDateTime; // maior data campo do lote
    apronte: TDateTime; // data da chegada do lote cacau seco
    Natura: double;
    Benef: double;
    mudou: Boolean;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

const
  _NOVOID = 'ID_LOTE';

function IntSafraSetorLoteProd(Safra, Setor, Lote, Prod: String): integer;

function StrSafraSetorLoteProd(id_safrasetorloteprod: integer): String;

implementation

uses u_dmadofinan, ffiltroNewProd, FnewProd;
{ TProdutoMethodo }

constructor TProdutoMethodo.Create(AOwner: TComponent; oFormPesq, oForm: TForm;
  oTsFruta, oTsDestino, oTsSobra: TTabSheet);
var

  oProd: TobjProd;
  oObj: TObjDoc;
  i: integer;
  ano: integer;
  otipo: TobjTipoProd;
  str: string;
begin
  inherited Create(AOwner);

  FTipoRelatorio := false;
  safra_ant := '';
  produto_ant := '';
  indexrgVendas_ant := 0;
  contratosvenda_ant := '';

  FFormPesq := oFormPesq;
  FForm := oForm;
  //
  FtbRecalcula := (oForm as TFrmNewProd).tbRecalcula;
  dbcbTipoProdLote := TDbCombobox.Create(self);
  with dbcbTipoProdLote do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 75;
    Width := 250;
    Height := 21;
  end;

  dbcbTipoProd := TDbCombobox.Create(self);
  with dbcbTipoProd do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 150;
    Width := 250;
    Height := 21;
  end;

  dbcbTipoProdLote_edita := TDbCombobox.Create(self);
  with dbcbTipoProdLote_edita do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 150;
    Width := 250;
    Height := 21;
  end;

  DBCBSafra := TDbCombobox.Create(self);
  with DBCBSafra do
  begin
    parent := oForm;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 75;
    Width := 100;
    Height := 21;
  end;

  FCbProdutos := (oFormPesq as TfrmFiltroNewProd).cbProdutos;
  FCbTipoProd := (oFormPesq as TfrmFiltroNewProd).cbTipoProd;
  FCbSafra := (oFormPesq as TfrmFiltroNewProd).cbSafra;
  FRgEstagio := (oFormPesq as TfrmFiltroNewProd).RgEstagio;
  FRgDestinos := (oFormPesq as TfrmFiltroNewProd).rgDestinos;
  FedContratos := (oFormPesq as TfrmFiltroNewProd).EdContratos;
  FrgVendas := (oFormPesq as TfrmFiltroNewProd).RgVendas;
  FseAnos := (oFormPesq as TfrmFiltroNewProd).seAnos;

  FTsFruta := oTsFruta;
  FTsDestino := oTsDestino;
  FTsSobra := oTsSobra;

  Preencha_ComboProdutos(cbProduto);
  Preencha_ComboTipoProd(FCbTipoProd);
  Preencha_CompoSafra(FCbSafra);
  Preencha_CompoSafra(DBCBSafra);

  { ofrmFiltro.cbSafra, ofrmFiltro.cbProdutos, ofrmFiltro.cbTipoProd,ofrmFiltro.edContratos,
    ofrmFiltro.rgEstagio, ofrmFiltro.rgDestinos }


  // dbcbcompobs de edição

  DsProdLote := TDataSource.Create(self);
  dsProdMov := TDataSource.Create(self);
  dsProdRec := TDataSource.Create(self);
  dsFruta := TDataSource.Create(self);
  dsDestino := TDataSource.Create(self);
  dsSobra := TDataSource.Create(self);
  // adodataset
  ADOProdLote := TADODataSet.Create(self);
  ADOProdMov := TADODataSet.Create(self);
  ADOProdRec := TADODataSet.Create(self);
  ADOFruta := TADODataSet.Create(self);
  ADODestino := TADODataSet.Create(self);
  adoSobra := TADODataSet.Create(self);

  qrTRIAG_MOV := TADODataSet.Create(self);
  qrTRIAG_MOV := DevolveQuery('Select *  from Triag_MOV where id = null',
    dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV);
  ADOProdLote := DevolveQuery('Select *  from Lote where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdLote);

  ADOProdMov := DevolveQuery
    ('Select *,0.0000 as QUANT_PA_RI  from Produto where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdMov);

  ADOProdRec := DevolveQuery('Select * from Segue where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdRec);

  ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
  ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

  ADOFruta := DevolveQuery('Select * from FrutaDlt where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOFruta);

  ADOFruta.FindField('CODPROD').onGetText := TGetSet.ProdutoDescGetText;

  str := 'SELECT  LOTE.id_lote, lot_venda.dta_venda, lot_venda.bulk_KG as BULK_KG, lot_venda.fino as FINO, '
    + 'lot_venda.dalton as DALTON, lot_venda.vassoura, lot_venda.po AS PO, lot_venda.certif,'
    + ' lot_venda.Cont as contrato, vendas.firma, vendas.complem ' +
    ' FROM  LOTE, lot_venda, vendas ' +
    ' WHERE LOTE.id_lote = lot_venda.id_lote AND lot_venda.id_venda = vendas.vendas_id AND '
    + ' lote.id = null';

  ADODestino := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', ADODestino);

  str := 'SELECT LOTE.id_lote, SOBRA_LINK.DATA_ORG as DTA_VENDA,SOBRAS.firma, SOBRAS.complem, '
    + ' iif(sobracalc.prod_tp = 0,KG_RAT,0.0) as BULK_KG, ' +
    ' iif(sobracalc.prod_tp = 1,KG_RAT,0.0) as FINO, ' +
    ' iif(sobracalc.prod_tp = 11,KG_RAT,0.0) as DALTON ' +
    ' FROM SOBRA_LINK, SOBRACALC, LOTE, SOBRAS_NOVA SOBRAS ' +
    ' WHERE  SOBRA_LINK.id_org = SOBRACALC.id_org AND SOBRA_LINK.id_cmp = SOBRACALC.id_cmp '
    + ' AND SOBRACALC.id_lote = LOTE.id_lote AND SOBRA_LINK.id_cmp = SOBRAS.id_CMP '
    + ' AND lote.id = null';

  adoSobra := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoSobra);

  oParceria := TdadosParceiro.Create();

  Lig_mensagem := true;

  ListaLote := TStringList.Create;

  oProdLote := TAdoFiltroEspecial.Create(self);

  oProdMov := TAdoFiltroEspecial.Create(self);

  oProdRec := TAdoFiltroEspecial.Create(self);

  oProdFruta := TAdoFiltroEspecial.Create(self);

  oProdDestino := TAdoFiltroEspecial.Create(self);

  oProdSobra := TAdoFiltroEspecial.Create(self);

  with oProdLote do
  begin
    oTable := ADOProdLote;
    oTable.Name := 'TABPRODLOTE';
    DsProdLote.DataSet := oTable;
    oTable.OnNewRecord := ProdLoteonNewRecord;
    oTable.BeforePost := ProdLoteBeforePost;
    oTable.BeforeDelete := ProdLoteBeforeDelete;
  end;

  with oProdMov do
  begin
    oTable := ADOProdMov;
    oTable.Name := 'TABPRODMOV';

    dsProdMov.DataSet := oTable;
    oTable.BeforePost := ProdMovBeforePost;
    // tblProdMovBeforePost;
    oTable.AfterPost := ProdMovAfterPost;
    oTable.BeforeDelete := ProdMovBeforeDelete;
    oTable.AfterDelete := ProdMovAfterDelete;
    oTable.BeforeCancel := ProdMovBeforeCancel;
    oTable.AfterCancel := ProdMovAfterCancel;
  end;

  with oProdRec do
  begin
    oTable := ADOProdRec;
    oTable.Name := 'TABPRODREC';

    oTable.BeforePost := ProdMovBeforePost;
    oTable.AfterPost := ProdMovAfterPost;
    oTable.BeforeDelete := ProdMovBeforeDelete;
    oTable.BeforeCancel := ProdMovBeforeCancel;
    oTable.AfterCancel := ProdMovAfterCancel;
    oTable.AfterDelete := ProdMovAfterDelete;
    oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;
    dsProdRec.DataSet := oTable;
    with oTable do
    begin
      with FieldByName('SETOR') as TStringField do
        EditMask := '99;1; ';
      with FieldByName('QUANT') as TBCDField do
      begin
        EditFormat := '####,##0.00';
        DisplayFormat := '####,##0.00';
      end;
    end;

  end;

  with oProdFruta do
  begin
    oTable := ADOFruta;
    oTable.Name := 'TABFRUTA';
    oTable.BeforePost := ProdMovBeforePost;
    oTable.BeforeDelete := ProdMovBeforeDelete;
    dsFruta.DataSet := oTable;
  end;

  with oProdDestino do
  begin
    oTable := ADODestino;
    oTable.Name := 'TABDESTINO';
    dsDestino.DataSet := oTable;
  end;

  with oProdSobra do
  begin
    oTable := adoSobra;
    oTable.Name := 'TABSOBRA';
    dsSobra.DataSet := oTable;
  end;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

end;

destructor TProdutoMethodo.Destroy;
begin
  ListaLote.Destroy;
  if (oPesquisa <> nil) then
    oPesquisa.Destroy;
  oProdLote.Destroy;
  oProdMov.Destroy;
  oProdFruta.Destroy;
  oProdRec.Destroy;
  oProdDestino.Destroy;
  oProdSobra.Destroy;

  oParceria.Free;
  inherited;
end;

procedure TProdutoMethodo.ProdMovBeforePost(DataSet: TDataSet);
var
  i: integer;
  nometabela: string;
  oexclua: TStrings;
begin
  if MessageDlg('Confirma Edição?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin

    abort;
  end;
  nometabela := '';
  with DataSet do
  begin
    if State in [dsInsert] then
    begin
      FieldByName('LOTE').asString := oProdLote.oTable.FieldByName
        ('LOTE').asString;
      FieldByName('SAFRA').asString := oProdLote.oTable.FieldByName
        ('SAFRA').asString;
      FieldByName('PROD').asString := oProdLote.oTable.FieldByName
        ('PROD').asString;
    end;
    if (uppercase(Name) = 'TABPRODMOV') then
    begin
      nometabela := 'PRODUTO';
      FieldByName('TIPO').asString := 'E'; // entrega
      FieldByName('GLEBA').asString :=
        Gleba_pela_data(FieldByName('QUA').asString,
        FieldByName('DATAE').asDateTime);

      FieldByName('SETOR').asString :=
        SetorAtual(FieldByName('GLEBA').asString);
    end
    else if (uppercase(Name) = 'TABPRODREC') then
    begin
      nometabela := 'SEGUE';
      FieldByName('SETOR').asString := oProdLote.oTable.FieldByName
        ('SETOR').asString;
      FieldByName('SCS').asFloat := FieldByName('TIPOPROD').asInteger;

    end
    else if (uppercase(Name) = 'TABFRUTA') then
    begin
      nometabela := 'FRUTADLT';
      FieldByName('ID_LOTE').asInteger := oProdLote.oTable.FieldByName(_NOVOID)
        .asInteger;
    end;

  end;

  if nometabela <> '' then
  begin
    if (nometabela = 'PRODUTO') then
    begin
      oexclua := TStringList.Create;
      oexclua.Add('QUANT_PA_RI');
      oexclua.Add('HEFETIVAS');
      oexclua.Add('HCUSTO');
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
    end
    else

      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
  end;
  if nometabela = 'SEGUE' then
  begin

    exit;
  end;
end;

procedure TProdutoMethodo.ProdMovAfterPost(DataSet: TDataSet);
var
  ind: integer;
  bMark: TBytes;
begin
  with DataSet do
  begin
    // with frmFiltroNovoProd do
    // begin
    if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      with oProdLote.oTable do
        ind := ListaLote.IndexOf(FieldByName('PROD').asString +
          FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
          FieldByName('SETOR').asString);
      if TRegProd(ListaLote.Objects[ind]).mudou then
      begin
        bMark := GetBookMark;
        Lig_mensagem := false;
        DisableControls;
        oProdMov.oTable.DisableControls;
        dsProdMov.DataSet := nil;
        oProdRec.oTable.DisableControls;
        AltereLote(oProdLote.oTable);
        EnableControls;
        oProdMov.oTable.EnableControls;
        dsProdMov.DataSet := oProdMov.oTable;
        oProdRec.oTable.EnableControls;

        Lig_mensagem := true;
        GotoBookMark(bMark);

      end;
    end
    else
    begin
      with oProdLote.oTable do
        ind := ListaLote.IndexOf(FieldByName('PROD').asString +
          FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
          FieldByName('SETOR').asString);
      if TRegProd(ListaLote.Objects[ind]).mudou then
      begin
        bMark := GetBookMark;
        Lig_mensagem := false;
        DisableControls;
        oProdMov.oTable.DisableControls;
        dsProdMov.DataSet := nil;
        oProdRec.oTable.DisableControls;

        AltereLote(oProdLote.oTable);
        oProdMov.oTable.EnableControls;
        oProdRec.oTable.EnableControls;
        dsProdMov.DataSet := oProdMov.oTable;

        EnableControls;
        Lig_mensagem := true;
        GotoBookMark(bMark);
      end;
    end;
  end;
  // end;

end;

procedure TProdutoMethodo.ProdMovBeforeDelete(DataSet: TDataSet);
var
  // tid: string;
  nometabela: string;
begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    DataSet.Cancel;
    abort;
  end;
  if (DataSet.Name = 'TABPRODMOV') then
  begin
    // tid := DataSet.FieldByName('ID').asString;
    nometabela := 'PRODUTO';
  end
  else if (DataSet.Name = 'TABPRODREC') then
  begin
    nometabela := 'SEGUE';
  end
  else if (DataSet.Name = 'TABFRUTA') then
  begin
    nometabela := 'FRUTADLT';
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
end;

procedure TProdutoMethodo.ProdMovAfterDelete(DataSet: TDataSet);
begin
  // with frmFiltroNovoProd do
  // begin
  AltereLote(oProdLote.oTable);
  oProdMov.ColocaTotal;
  oProdLote.ColocaTotal;
  // end;
end;

procedure TProdutoMethodo.ProdMovBeforeCancel(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegProd;
begin
  // with frmFiltroNovoProd do
  // begin

  with oProdLote.oTable do
    ind := ListaLote.IndexOf(FieldByName('PROD').asString + FieldByName('SAFRA')
      .asString + FieldByName('LOTE').asString + FieldByName('SETOR').asString);
  with DataSet do
    if ind <> -1 then
    begin
      oListaReg := TRegProd(ListaLote.Objects[ind]);
      if uppercase(Name) = uppercase('TabProdMov') then
      begin
        if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .Conversao <> 0 then
          oListaReg.Natura := oListaReg.Natura - FieldByName('NQUANT').asFloat
        else
          oListaReg.Benef := oListaReg.Benef - FieldByName('QUANT').asFloat;
      end
      else if uppercase(Name) = uppercase('TabProdRec') then
        oListaReg.Benef := oListaReg.Benef - FieldByName('QUANT').asFloat;

      ListaLote.Objects[ind] := oListaReg;

    end;

  // end;
end;

procedure TProdutoMethodo.ProdMovAfterCancel(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegProd;
begin
  // with frmFiltroNovoProd do
  // begin

  with oProdLote.oTable do
    ind := ListaLote.IndexOf(FieldByName('PROD').asString + FieldByName('SAFRA')
      .asString + FieldByName('LOTE').asString + FieldByName('SETOR').asString);
  with DataSet do
    if ind <> -1 then
    begin
      oListaReg := TRegProd(ListaLote.Objects[ind]);

      if uppercase(Name) = uppercase('TabProdMov') then
      begin
        if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .Conversao <> 0 then
          oListaReg.Natura := oListaReg.Natura + FieldByName('NQUANT').asFloat
        else
          oListaReg.Benef := oListaReg.Benef + FieldByName('QUANT').asFloat;
      end
      else if uppercase(Name) = uppercase('TabProdRec') then
        oListaReg.Benef := oListaReg.Benef + FieldByName('QUANT').asFloat;

      ListaLote.Objects[ind] := oListaReg;

    end;

  // end;
end;

procedure TProdutoMethodo.ProdLoteBeforePost(DataSet: TDataSet);
  function UltimoLote(DataSet: TDataSet): integer;
  var
    PesqTable: TADODataSet;
    tsetor, tsafra: string;
    numlote: integer;
    str: string;
    arrayjson: TJSONArray;
  begin
    result := 0;

    if FCbSafra.ItemIndex = -1 then
    begin
      ShowMessage('Necessario especificar a Safra na Consulta');
      exit;
    end;
    with DataSet do
    begin
      if FieldByName('SETOR').isnull then
        tsetor := ''
      else
        tsetor := FieldByName('SETOR').asString;

      if (trim(FieldByName('SAFRA').asString) <> '') then
        tsafra := FieldByName('SAFRA').asString
      else
        tsafra := FCbSafra.Items[FCbSafra.ItemIndex];

      if tsetor <> '' then

        str := 'SELECT MAX(lote) AS Expr1 FROM lote WHERE ' +
          ' SUBSTR(LOTE,1,1) <> ''7'' AND ' + ' (safra = ''' + tsafra +
          ''') AND ' + '(prod = ''' +
          TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod +
          ''') AND ' + '(setor = ''' + tsetor + ''') '
      else
        str := 'SELECT MAX(lote) AS Expr1 FROM lote WHERE ' +
          ' SUBSTR(LOTE,1,1) <> ''7'' AND ' + ' (safra = ''' + tsafra +
          ''') AND ' + '(prod = ''' +
          TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .cod + ''')';

      arrayjson := GenericoPesquisaCampo(str, dmadofinan.PATH_TRABALHO);
      numlote := 1;

      if (arrayjson.Size > 0) then
      begin
        try
          numlote := strtoint(arrayjson.Get(0).Value) + 1;
        except

        end;
      end;
      result := numlote;
    end;

  end;

var
  oListaReg: TRegProd;
  ind: integer;
  numlote: integer;
  oexclua: TStrings;
  tmensagem: string;
begin

  if DataSet.State in [dsInsert] then
    tmensagem := 'Confirma Novo Lote?'
  else
    tmensagem := 'Altera Tipo Produto Lote Cacau?';

  if MessageDlg(tmensagem, mtConfirmation, [mbYes, mbNo], 0) = mrNo then
  begin
    DataSet.Cancel;
    abort;
  end;

  with DataSet do
    if State in [dsInsert] then
    begin
      numlote := UltimoLote(DataSet);

    end
    else
    begin
      oexclua := TStringList.Create;
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE');
      AltereTriag_Mov(DataSet, qrTRIAG_MOV);
      exit;
    end;

  if numlote = 0 then
  begin
    ShowMessage('Erro no Novo Lote');
    DataSet.Cancel;
    abort;
  end;
  try
    with DataSet do
    begin
      FieldByName('PROD').asString :=
        TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod;
      // FieldByName('SAFRA').asString := FCbSafra.Items[FCbSafra.ItemIndex];
      FieldByName('LOTE').asString := Complete(inttostr(numlote), 3);
    end;

  except
    ShowMessage('Erro no Novo Lote');
    DataSet.Cancel;
    abort;
  end;

  with DataSet do
  begin
    if State in [dsInsert] then
    begin
      if ((trim(FieldByName('SAFRA').asString) = '') or
        (trim(FieldByName('LOTE').asString) = '') or
        (trim(FieldByName('PROD').asString) = '') or
        (trim(FieldByName('SETOR').asString) = '')) then

      begin
        ShowMessage('SAFRA ou LOTE ou SETOR ou PRODUTO Vazio');
        DataSet.Cancel;
        abort;
      end;

      FieldByName('ID_LOTE').asInteger :=
        IntSafraSetorLoteProd(FieldByName('SAFRA').asString,
        FieldByName('SETOR').asString, FieldByName('LOTE').asString,
        FieldByName('PROD').asString);

      ind := ListaLote.IndexOf(FieldByName('PROD').asString +
        FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
        FieldByName('SETOR').asString);
      if (ind <> -1) then
      begin
        oListaReg := TRegProd(ListaLote.Objects[ind]);
      end
      else
        oListaReg := TRegProd.Create;

      oListaReg.transp := FieldByName('TRANSP').asDateTime;
      oListaReg.apronte := FieldByName('APRONTE').asDateTime;
      oListaReg.Benef := FieldByName('BENEF').asFloat;
      oListaReg.Natura := FieldByName('Natura').asFloat;
      oListaReg.mudou := false;
      ListaLote.AddObject(FieldByName('PROD').asString + FieldByName('SAFRA')
        .asString + FieldByName('LOTE').asString + FieldByName('SETOR')
        .asString, oListaReg);
    end;
  end;
  oexclua := TStringList.Create;
  oexclua.Add('CONVERSAO');
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
  if ((TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <>
    0) or (DataSet.FieldByName('PROD').asString = PROD_CACAU)) then
  begin
    if DataSet.State in [dsInsert] then
      GraveTriag_Mov(DataSet, qrTRIAG_MOV)
    else
    begin
      AltereTriag_Mov(DataSet, qrTRIAG_MOV);
    end;

  end;

end;

procedure TProdutoMethodo.ProdLoteonNewRecord(DataSet: TDataSet);
begin
  if FCbSafra.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar a Safra na Consulta');
    abort;
  end;
  if FCbProdutos.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar o Produto na Consulta');
    abort;
  end;
  with DataSet do
  begin
    FieldByName('PROD').asString :=
      TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod;
    FieldByName('SAFRA').asString := FCbSafra.Items[FCbSafra.ItemIndex];
    FieldByName('TIPOPROD').asInteger := -1;
  end;
end;

procedure TProdutoMethodo.Preencha_ComboProdutos(cbProdutos: TComboBox);
var
  oProd: TobjProd;
begin
  cbProdutos.Clear;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatProd do
  begin
    first;
    while not eof do
    begin
      oProd := TobjProd.Create;
      oProd.cod := FieldByName('COD').asString;
      oProd.Natura := FieldByName('NATURA').asString;
      oProd.Unid_bene := FieldByName('Unid_Bene').asString;
      oProd.Conversao := FieldByName('Conversao').asFloat;
      oProd.Parceria := FieldByName('Parceria').asFloat;
      oProd.Reinvest := FieldByName('Reinvest').asFloat;
      cbProdutos.Items.AddObject(FieldByName('DESCRI').asString, oProd);
      next;
    end;
    first;
  end;
  if cbProdutos.Items.Count > 0 then
    cbProdutos.ItemIndex := 0;

end;

procedure TProdutoMethodo.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
var
  otipo: TobjTipoProd;
begin
  cbTipoProd.Clear;
  otipo := TobjTipoProd.Create;
  otipo.cod := -1;
  cbTipoProd.Items.AddObject('TODOS', otipo);

  dmadofinan.AtualQuery('TIPOPROD');
  with dmadofinan.QrTipoProd do
  begin
    filtered := false;
    sort := 'cod';
    first;
    while not eof do
    begin
      otipo := TobjTipoProd.Create;
      otipo.cod := FieldByName('COD').asInteger;
      dbcbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
      then
      begin
        dbcbTipoProdLote.Items.AddObject(FieldByName('DESCRICAO')
          .asString, otipo);
        dbcbTipoProdLote_edita.Items.AddObject(FieldByName('DESCRICAO')
          .asString, otipo);
        cbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      end;
      next;
    end;
    first;
    // active := false;
  end;

  if cbTipoProd.Items.Count > 0 then
    cbTipoProd.ItemIndex := 0;
end;

procedure TProdutoMethodo.Preencha_CompoSafra(cbSafra: TCustomComboBox);
var
  ano, i: integer;
  mes : integer;
begin
  cbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));
  mes := strtoint(FormatDateTime('mm', Date));

  ano := ano - 15;
  for i := 0 to 23 do
    cbSafra.Items.Add(inttostr(ano + i));

  if (mes < 4) then
  begin
      ano := ano -1;
  end;

  cbSafra.ItemIndex := cbSafra.Items.IndexOf(inttostr(ano + 15));

end;

procedure TProdutoMethodo.ProdLoteBeforeDelete(DataSet: TDataSet);
begin
  // with frmFiltroNovoProd do
  // begin

  if oProdMov.oTable.RecordCount > 0 then
  begin
    ShowMessage('Delete Primeiro Lançamentos do Lote!!!');
    DataSet.Cancel;
    abort;
  end;

  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    DataSet.Cancel;
    abort;
  end;
  try
    qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
    qrTRIAG_MOV.filtered := true;
    if qrTRIAG_MOV.RecordCount > 0 then
      DeleteRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
    qrTRIAG_MOV.filtered := false;
  except
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE');

  // end;
end;

function TProdutoMethodo.GetCbProduto: TComboBox;
begin
  if (FFormPesq <> nil) and (FCbProdutos <> nil) then
  begin
    result := FCbProdutos;
  end
  else
    result := nil;

end;

function TProdutoMethodo.GetIndexDestinos: integer;
begin
  if (FFormPesq <> nil) and (FRgDestinos <> nil) then
  begin
    result := FRgDestinos.ItemIndex;
  end
  else
    result := -1;

end;

function TProdutoMethodo.GetIndexEstagio: integer;
begin
  if (FFormPesq <> nil) and (FRgEstagio <> nil) then
  begin
    result := FRgEstagio.ItemIndex;
  end
  else
    result := -1;

end;

function TProdutoMethodo.GetTipoRelatorio: Boolean;
begin
  result := FTipoRelatorio;
end;

function TProdutoMethodo.GraveTriag_Mov(DataSet, qrTRIAG_MOV: TDataSet)
  : Boolean;
var
  str: string;
  apronte, dta_ent, dta_aprove, dta_Catag, dta_mofo, transp: Tdate;
  dta_bulk, dta_res: Tdate;
  kg_faz, kg_ent: double;
  aprove, desaprove: double;
  bom, peq, po: double;
  mofo: double;
  Benef, Natura: double;
  strwhere: string;
  tfilter: string;
  filtered: Boolean;
  oexclua: TStrings;
begin
  result := false;
  // tfilter := qrTRIAG_MOV.filter;
  // filtered := qrTRIAG_MOV.filtered;
  if DataSet.RecordCount = 0 then
  begin
    qrTRIAG_MOV.filtered := false;
    qrTRIAG_MOV.filter := 'ID_LOTE = null';
    qrTRIAG_MOV.filtered := true;
    exit;
  end;

  qrTRIAG_MOV.filtered := false;
  qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
  qrTRIAG_MOV.filtered := true;
  if qrTRIAG_MOV.RecordCount > 0 then
  begin
    // qrTRIAG_MOV.filter := tfilter;
    // qrTRIAG_MOV.filtered := filtered;
    exit;
  end;
  result := true;
  transp := DataSet.FieldByName('TRANSP').asDateTime; // data campo
  apronte := DataSet.FieldByName('APRONTE').asDateTime;
  kg_faz := DataSet.FieldByName('BENEF').asFloat;
  Benef := kg_faz;
  Natura := DataSet.FieldByName('NATURA').asFloat;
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

  { if ((bom + po + peq) <> 0) and (aprove = 0) then
    begin
    aprove := (bom + po + peq);
    if dta_aprove = DataVazia() then
    begin
    dta_aprove := dta_Catag;
    end;
    end;
  }
  qrTRIAG_MOV.filtered := false;

  qrTRIAG_MOV.Append;
  qrTRIAG_MOV.FieldByName('ID_LOTE').asInteger := DataSet.FieldByName(_NOVOID)
    .asInteger;
  qrTRIAG_MOV.FieldByName('SAFRA').asString :=
    DataSet.FieldByName('SAFRA').asString;
  qrTRIAG_MOV.FieldByName('LOTE').asString :=
    DataSet.FieldByName('LOTE').asString;
  qrTRIAG_MOV.FieldByName('PROD').asString :=
    DataSet.FieldByName('PROD').asString;
  qrTRIAG_MOV.FieldByName('SETOR').asString :=
    DataSet.FieldByName('SETOR').asString;
  qrTRIAG_MOV.FieldByName('TIPOPROD').asString :=
    DataSet.FieldByName('TIPOPROD').asString;
  qrTRIAG_MOV.FieldByName('APRONTE').asDateTime := apronte;
  qrTRIAG_MOV.FieldByName('TRANSP').asDateTime := transp;

  qrTRIAG_MOV.FieldByName('DTA_ENT').asDateTime := dta_ent;
  qrTRIAG_MOV.FieldByName('DTA_APROVE').asDateTime := dta_aprove;
  qrTRIAG_MOV.FieldByName('DTA_CATAG').asDateTime := dta_Catag;
  qrTRIAG_MOV.FieldByName('DTA_MOFO').asDateTime := dta_mofo;

  qrTRIAG_MOV.FieldByName('DTA_BULK').asDateTime := dta_bulk;
  qrTRIAG_MOV.FieldByName('DTA_RES').asDateTime := dta_res;

  qrTRIAG_MOV.FieldByName('KG_FAZ').asFloat := kg_faz;
  qrTRIAG_MOV.FieldByName('KG_ENT').asFloat := kg_ent;
  qrTRIAG_MOV.FieldByName('APROVE').asFloat := aprove;
  qrTRIAG_MOV.FieldByName('DESAPROVE').asFloat := desaprove;
  qrTRIAG_MOV.FieldByName('BOM').asFloat := bom;
  qrTRIAG_MOV.FieldByName('PEQ').asFloat := peq;
  qrTRIAG_MOV.FieldByName('PO').asFloat := po;
  qrTRIAG_MOV.FieldByName('MOFO').asFloat := mofo;
  qrTRIAG_MOV.FieldByName('NATURA').asFloat := Natura;
  qrTRIAG_MOV.FieldByName('BENEF').asFloat := Benef;
  qrTRIAG_MOV.FieldByName('EDITADO').asInteger := -1;
  // oexclua := TStringList.Create;
  // oexclua.Add('HEFETIVAS');

  GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
  // ,oExclua);
  qrTRIAG_MOV.Post;
  qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
  qrTRIAG_MOV.filtered := true;

end;

function TProdutoMethodo.AltereTriag_Mov(DataSet,
  qrTRIAG_MOV: TDataSet): Boolean;
var
  str: string;
  apronte, dta_ent, dta_aprove, dta_Catag, dta_mofo, transp: Tdate;
  dta_bulk, dta_res: Tdate;
  kg_faz, kg_ent: double;
  aprove, desaprove: double;
  bom, peq, po: double;
  mofo: double;
  Benef, Natura: double;
  strwhere: string;
  // tfilter: string;
  // filtered: boolean;
  // oExclua : TStrings;
begin

  result := false;
  if (qrTRIAG_MOV.FieldByName('ID_LOTE').asInteger <>
    DataSet.FieldByName(_NOVOID).asInteger) then
  begin
    // tfilter := qrTRIAG_MOV.filter;
    // iltered := qrTRIAG_MOV.filtered;
    qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
    qrTRIAG_MOV.filtered := true;
    if qrTRIAG_MOV.RecordCount = 0 then
    begin
      ShowMessage('Erro Falta TRIAG_MOV ' + 'EM: Safra' +
        DataSet.FieldByName('SAFRA').asString + ' setor' +
        DataSet.FieldByName('SETOR').asString + ' Lote:' +
        DataSet.FieldByName('LOTE').asString);
      // qrTRIAG_MOV.filter := tfilter;
      // qrTRIAG_MOV.filtered := filtered;
      exit;
    end;

  end;

  if (qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = DataSet.FieldByName
    ('TIPOPROD').asInteger) then
    exit;

  // oexclua := TStringList.Create;
  // oexclua.Add('HEFETIVAS');

  result := true;
  // se o anterior era bulk ou sem informar ou vassoura
  if (qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = -1) or
    (qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = 21) or
    (qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = 0) then
  begin
    qrTRIAG_MOV.Edit;
    qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger :=
      DataSet.FieldByName('TIPOPROD').asInteger;
    qrTRIAG_MOV.FieldByName('EDITADO').asInteger := 0;
    GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
    // ,oExclua);
    qrTRIAG_MOV.Post;
    exit;
  end;
  // se o novo NÃO é bulk// (mudança de dalton para fino ou vice versa
  if not((DataSet.FieldByName('TIPOPROD').asInteger = -1) or
    (DataSet.FieldByName('TIPOPROD').asInteger = 21) or
    (DataSet.FieldByName('TIPOPROD').asInteger = 0)) then
  begin
    qrTRIAG_MOV.Edit;
    qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger :=
      DataSet.FieldByName('TIPOPROD').asInteger;
    qrTRIAG_MOV.FieldByName('EDITADO').asInteger := 0;
    GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
    // ,oExclua);
    qrTRIAG_MOV.Post;
    exit;
  end;

  transp := DataSet.FieldByName('TRANSP').asDateTime; // data campo
  apronte := DataSet.FieldByName('APRONTE').asDateTime;
  kg_faz := DataSet.FieldByName('BENEF').asFloat;
  Benef := kg_faz;
  Natura := DataSet.FieldByName('NATURA').asFloat;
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
  qrTRIAG_MOV.Edit;
  // qrTRIAG_MOV.FieldByName('ID_LOTE').asInteger := DataSet.FieldByName('ID')
  // .asInteger;
  qrTRIAG_MOV.FieldByName('SAFRA').asString :=
    DataSet.FieldByName('SAFRA').asString;
  qrTRIAG_MOV.FieldByName('LOTE').asString :=
    DataSet.FieldByName('LOTE').asString;
  qrTRIAG_MOV.FieldByName('PROD').asString :=
    DataSet.FieldByName('PROD').asString;
  qrTRIAG_MOV.FieldByName('SETOR').asString :=
    DataSet.FieldByName('SETOR').asString;
  qrTRIAG_MOV.FieldByName('TIPOPROD').asString :=
    DataSet.FieldByName('TIPOPROD').asString;
  qrTRIAG_MOV.FieldByName('APRONTE').asDateTime := apronte;
  qrTRIAG_MOV.FieldByName('TRANSP').asDateTime := transp;

  qrTRIAG_MOV.FieldByName('DTA_ENT').asDateTime := dta_ent;
  qrTRIAG_MOV.FieldByName('DTA_APROVE').asDateTime := dta_aprove;
  qrTRIAG_MOV.FieldByName('DTA_CATAG').asDateTime := dta_Catag;
  qrTRIAG_MOV.FieldByName('DTA_MOFO').asDateTime := dta_mofo;

  qrTRIAG_MOV.FieldByName('DTA_BULK').asDateTime := dta_bulk;
  qrTRIAG_MOV.FieldByName('DTA_RES').asDateTime := dta_res;

  qrTRIAG_MOV.FieldByName('KG_FAZ').asFloat := kg_faz;
  qrTRIAG_MOV.FieldByName('KG_ENT').asFloat := kg_ent;
  qrTRIAG_MOV.FieldByName('APROVE').asFloat := aprove;
  qrTRIAG_MOV.FieldByName('DESAPROVE').asFloat := desaprove;
  qrTRIAG_MOV.FieldByName('BOM').asFloat := bom;
  qrTRIAG_MOV.FieldByName('PEQ').asFloat := peq;
  qrTRIAG_MOV.FieldByName('PO').asFloat := po;
  qrTRIAG_MOV.FieldByName('MOFO').asFloat := mofo;
  qrTRIAG_MOV.FieldByName('NATURA').asFloat := Natura;
  qrTRIAG_MOV.FieldByName('BENEF').asFloat := Benef;
  qrTRIAG_MOV.FieldByName('EDITADO').asInteger := 0;
  GraveRegistro(qrTRIAG_MOV, dmadofinan.PATH_TRABALHO, 'TRIAG_MOV');
  qrTRIAG_MOV.Post;
  qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
  qrTRIAG_MOV.filtered := true;
end;

// rotina que altera o arquivo LOTE (capa) e chama para os
// que possuem conversão o RATEIELOTE
procedure TProdutoMethodo.AltereLote(DataSet: TDataSet);
var
  data_apronte, data_campo: TDateTime;
  tbenef, tnatura: double;
  bMark: TBytes;
  tbeforepost: TDataSetNotifyEvent;
  nreg: LongInt;
  ind, i: integer;
  oexclua: TStrings;
begin
  // with frmFiltroNovoProd do
  // begin

  with DataSet do
    ind := ListaLote.IndexOf(FieldByName('PROD').asString + FieldByName('SAFRA')
      .asString + FieldByName('LOTE').asString + FieldByName('SETOR').asString);
  if ind = -1 then
    exit;
  tbenef := 0;
  tnatura := 0;
  data_apronte := 0;
  data_campo := 0;
  with oProdMov.oTable do
  begin
    if oProdMov.oTable.RecordCount > 0 then
    begin
      bMark := GetBookMark;
      if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao = 0
      then
        with oProdMov do
          for i := 0 to Campos.Count - 1 do
            if Campos.Soma[i] then
              Campos.Total[i] := 0;
      // rateia os que são isentos de conversão e
      // soma o total do lote (quant) in natura dos que serão convertidos...
      first;
      while not eof do
      begin
        if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .Conversao = 0 then
          RateieNatura(oProdMov.oTable);

        if (data_campo < FieldByName('DATAE').asDateTime) then
          data_campo := FieldByName('DATAE').asDateTime;

        if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .Conversao <> 0 then
          tnatura := tnatura + FieldByName('NQUANT').asFloat
        else
          tbenef := tbenef + FieldByName('QUANT').asFloat;

        if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
          .Conversao = 0 then
          for i := 0 to oProdMov.Campos.Count - 1 do
          begin
            if oProdMov.Campos.Soma[i] then
              oProdMov.Campos.Total[i] := oProdMov.Campos.Total[i] +
                FieldByName(oProdMov.Campos.Strings[i]).asFloat;
          end;
        next;
      end;
      GotoBookMark(bMark);
      FreeBookMark(bMark);
    end;

  end;
  // isola segue

  if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
    // confere se o triag_mov está alinhado com o lote
    if (qrTRIAG_MOV.FieldByName('ID_LOTE').asInteger <>
      DataSet.FieldByName(_NOVOID).asInteger) then
    begin
      // qrtriag_mov.FIlter := 'ID_LOTE = '+dataset.FieldByName('ID').asString;
      // qrtriag_mov.FIltered := true;
      // if qrtriag_mov.RecordCount = 0 then
      // begin  // inclue
      GraveTriag_Mov(DataSet, qrTRIAG_MOV);
      // end;
    end;

    if (qrTRIAG_MOV.FieldByName('NATURA').asFloat <> tnatura) then
    begin
      qrTRIAG_MOV.Edit;
      qrTRIAG_MOV.FieldByName('NATURA').asFloat := tnatura;
      if data_campo < qrTRIAG_MOV.FieldByName('TRANSP').asDateTime then
        qrTRIAG_MOV.FieldByName('TRANSP').asDateTime := data_campo;
      qrTRIAG_MOV.FieldByName('EDITADO').asInteger := 0;
      qrTRIAG_MOV.Post;
    end;
    NovoRateieLote(DataSet); // lote
  end
  else
  begin
    with DataSet do
    begin
      tbeforepost := BeforePost;
      BeforePost := nil;
      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] -
              FieldByName(Campos.Strings[i]).asFloat;
        end;

      if (data_campo <> FieldByName('TRANSP').asDateTime) then
      begin
        Edit;
        FieldByName('TRANSP').asDateTime := data_campo;
        // oexclua := TStringList.Create;
        // oexclua.Add('CONVERSAO');
        GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE');
        // GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
        Post;
      end;
      if (tbenef <> FieldByName('BENEF').asFloat) then
      begin
        Edit;
        FieldByName('BENEF').asFloat := tbenef;
        // oexclua := TStringList.Create;
        // oexclua.Add('CONVERSAO');
        // GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
        GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE');
        Post;
      end;

      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] +
              FieldByName(Campos.Strings[i]).asFloat;
        end;
      BeforePost := tbeforepost;
    end;
  end;
  TRegProd(ListaLote.Objects[ind]).mudou := false;
  // end;
end;

procedure TProdutoMethodo.RateieNatura(DataSet: TDataSet);
var
  i: integer;
  bMark: TBytes;

  oexclua: TStrings;
begin
  // with frmFiltroNovoProd do
  // begin

  with DataSet do
  begin
    BeforePost := nil;
    AfterPost := nil;
    Edit;
    FieldByName('DATAP').asDateTime := FieldByName('DATAE').asDateTime;
    FieldByName('QUANT_PA').asFloat := 0;
    FieldByName('QUANT_RI').asFloat := 0;

    oParceria.VerifiqueParceria(FieldByName('QUA').asString,
      FieldByName('GLEBA').asString, FieldByName('PROD').asString,
      FieldByName('DATAE').asDateTime); // alterado em out/2007
    if oParceria.EParceiro then
    begin
      if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Parceria <> 0
      then
      begin
        FieldByName('QUANT_PA').asFloat :=
          ptRound(FieldByName('QUANT').asFloat *
          (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Parceria
          / 100), 3);
        FieldByName('CODPARC').asString := oParceria.codParc;
        FieldByName('NCONTRA').asString := oParceria.nContra;

      end;
      FieldByName('QUANT_FR').asFloat := FieldByName('QUANT').asFloat -
        FieldByName('QUANT_PA').asFloat;

      if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Reinvest <> 0
      then
      begin
        FieldByName('QUANT_RI').asFloat :=
          ptRound(FieldByName('QUANT_PA').asFloat *
          (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Reinvest
          / 100), 3);
        FieldByName('QUANT_PA').asFloat := FieldByName('QUANT_PA').asFloat -
          FieldByName('QUANT_RI').asFloat;
      end;
    end
    else
      FieldByName('QUANT_FR').asFloat := FieldByName('QUANT').asFloat;

    oexclua := TStringList.Create;
    oexclua.Add('QUANT_PA_RI');
    oexclua.Add('HEFETIVAS');
    oexclua.Add('HCUSTO');

    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PRODUTO', oexclua);
    Post;
    BeforePost := ProdMovBeforePost; // tblProdMovBeforePost;
    AfterPost := ProdMovAfterPost; // tblProdMovAfterPost;
    // oParceria.Free;

  end;

  // end;
end;

procedure TProdutoMethodo.NovoRateieLote(DataSet: TDataSet);

var
  objguarde: TObjDoc;
  lvlwidthmain, lvlwidthwind: integer;
  lvlheightmain, lvlheightwind: integer;
  result: integer;
  obeforepost: TDataSetNotifyEvent;
  oProdconf, oloteconf, osegueconf: Tconfigura_adoTable;
  i: integer;
  tafterscroll: TDataSetNotifyEvent;
  bMark: TBytes;
  oAltere: TAltereLote;
begin
  // with frmFiltroNovoProd do
  // begin

  oProdconf := Tconfigura_adoTable.Create;
  oProdconf.PegTable(oProdMov.oTable, 'PRODUTO');
  oloteconf := Tconfigura_adoTable.Create;
  oloteconf.PegTable(oProdLote.oTable, 'LOTE');

  osegueconf := Tconfigura_adoTable.Create;
  osegueconf.PegTable(oProdRec.oTable, 'SEGUE');

  try
    oAltere := TAltereLote.Create;
    oAltere.AltereUm(qrTRIAG_MOV, oProdLote.oTable, oProdMov.oTable,
      oProdRec.oTable);
    oAltere.Destroy;
  except
    ShowMessage('Erro ao Gravar');
  end;
  // oTrig_conf_tabela.DevolveTable(oMestre.otable, 'TRIAG_MOV');

  oProdconf.DevolveTable(oProdMov.oTable, 'PRODUTO');
  oloteconf.DevolveTable(oProdLote.oTable, 'LOTE');
  osegueconf.DevolveTable(oProdRec.oTable, 'SEGUE');

  with oProdLote do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;

  with oProdLote do
  begin
    oTable.DisableControls;
    tafterscroll := oTable.AfterScroll;
    oTable.AfterScroll := nil;
    bMark := oTable.GetBookMark;
    oTable.first;
    while not oTable.eof do
    begin
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
          Campos.Total[i] := Campos.Total[i] + oTable.FieldByName
            (Campos.Strings[i]).asFloat;
      end;
      oTable.next;
    end;
    oTable.first;
    oTable.AfterScroll := tafterscroll;
    oProdLote.oTable.GotoBookMark(bMark);
    // tblAssocCalcFields(frmFiltroNovoProd.oProdLote.oTable);
    ColocaTotal;
    oTable.EnableControls;
  end;

  with oProdMov do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;

  with oProdMov do
  begin
    oTable.DisableControls;
    bMark := oTable.GetBookMark;
    oTable.first;
    while not oTable.eof do
    begin
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
          Campos.Total[i] := Campos.Total[i] + oTable.FieldByName
            (Campos.Strings[i]).asFloat;
      end;
      oTable.next;
    end;
    oTable.EnableControls;
    oTable.first;
    oTable.GotoBookMark(bMark);
    ColocaTotal;
  end;

  // end;
end;

function TProdutoMethodo.Reconstrua_Editados: Boolean;
  function Rateie_Bulk_fino(adoClone: TADODataSet; odataset: TDataSet): Boolean;
  var
    desaprove, peq, mofo, Total, resto: double;
  begin
    adoClone.Edit;

    adoClone.FieldByName('BENEF').asFloat := adoClone.FieldByName('BENEF')
      .asFloat + odataset.FieldByName('KG_RAT').asFloat;
    adoClone.FieldByName('KG_ENT').asFloat := adoClone.FieldByName('KG_ENT')
      .asFloat + odataset.FieldByName('KG_RAT').asFloat;

    if (adoClone.FieldByName('DESAPROVE').asFloat = 0.0) and
      (adoClone.FieldByName('MOFO').asFloat = 0.0) then

      adoClone.FieldByName('PEQ').asFloat := adoClone.FieldByName('PEQ').asFloat
        + odataset.FieldByName('KG_RAT').asFloat
    else
    begin
      desaprove := adoClone.FieldByName('DESAPROVE').asFloat;
      peq := adoClone.FieldByName('peq').asFloat;
      mofo := adoClone.FieldByName('mofo').asFloat;

      Total := desaprove + peq + mofo;
      if Total <> 0 then
      begin
        desaprove := trunc((desaprove / Total) * odataset.FieldByName
          ('KG_RAT').asFloat);
        peq := trunc((peq / Total) * odataset.FieldByName('KG_RAT').asFloat);
        mofo := trunc((mofo / Total) * odataset.FieldByName('KG_RAT').asFloat);

        resto := odataset.FieldByName('KG_RAT').asFloat -
          (peq + mofo + desaprove);
        if (adoClone.FieldByName('DESAPROVE').asFloat >
          adoClone.FieldByName('MOFO').asFloat) and
          (adoClone.FieldByName('DESAPROVE').asFloat >
          adoClone.FieldByName('peq').asFloat) then
          desaprove := desaprove + resto
        else if (adoClone.FieldByName('peq').asFloat >
          adoClone.FieldByName('MOFO').asFloat) and
          (adoClone.FieldByName('peq').asFloat > adoClone.FieldByName
          ('DESAPROVE').asFloat) then
          peq := peq + resto
        else if (adoClone.FieldByName('MOFO').asFloat >
          adoClone.FieldByName('peq').asFloat) and
          (adoClone.FieldByName('MOFO').asFloat > adoClone.FieldByName
          ('DESAPROVE').asFloat) then
          mofo := mofo + resto;
      end;
      adoClone.FieldByName('DESAPROVE').asFloat :=
        adoClone.FieldByName('DESAPROVE').asFloat + desaprove;
      adoClone.FieldByName('PEQ').asFloat := adoClone.FieldByName('PEQ')
        .asFloat + peq;

      adoClone.FieldByName('MOFO').asFloat := adoClone.FieldByName('MOFO')
        .asFloat + mofo;
      if (peq + mofo) <> 0 then
      begin
        adoClone.FieldByName('APROVE').asFloat := adoClone.FieldByName('APROVE')
          .asFloat + peq + mofo;

      end;

      if (mofo) <> 0 then
      begin
        adoClone.FieldByName('BOM').asFloat := adoClone.FieldByName('BOM')
          .asFloat + mofo;

      end;

    end;
    adoClone.Post;

  end;

  function Peg_Vendas_sobras(adoClone: TADODataSet; str: string): Boolean;
  var
    adoCalc: TADODataSet;
  begin
    adoCalc := TADODataSet.Create(nil);
    adoCalc := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', adoCalc);
    if (adoCalc.RecordCount > 0) then
    begin
      while not adoCalc.eof do
      begin
        if (adoCalc.FieldByName('prod_tp').asInteger = 0) then
        // contrato de venda bulk
        begin
          if (adoCalc.FieldByName('PROD_TPLOT').asInteger = 0) then
          // Lote tipo bulk
          begin
            adoClone.Edit;

            adoClone.FieldByName('BENEF').asFloat :=
              adoClone.FieldByName('BENEF').asFloat +
              adoCalc.FieldByName('KG_RAT').asFloat;
            adoClone.FieldByName('KG_ENT').asFloat :=
              adoClone.FieldByName('KG_ENT').asFloat +
              adoCalc.FieldByName('KG_RAT').asFloat;
            adoClone.Post;
          end
          else
          // para contrato do tipo bulk porém com lote do tipo fino ou dalton (nao bulk)
          begin
            Rateie_Bulk_fino(adoClone, adoCalc);
          end;

        end
        else
        begin // não sendo bulk (fino ou dalton)
          adoClone.Edit;
          adoClone.FieldByName('BENEF').asFloat := adoClone.FieldByName('BENEF')
            .asFloat + adoCalc.FieldByName('KG_RAT').asFloat;
          adoClone.FieldByName('KG_ENT').asFloat :=
            adoClone.FieldByName('KG_ENT').asFloat +
            adoCalc.FieldByName('KG_RAT').asFloat;
          adoClone.FieldByName('APROVE').asFloat :=
            adoClone.FieldByName('APROVE').asFloat +
            adoCalc.FieldByName('KG_RAT').asFloat;
          adoClone.FieldByName('BOM').asFloat := adoClone.FieldByName('BOM')
            .asFloat + adoCalc.FieldByName('KG_RAT').asFloat;

          adoClone.Post;

        end;
        adoCalc.next;
      end;
      adoCalc.Destroy;

    end;

  end;

var
  i: integer;
  oProdconf, oloteconf, osegueconf: Tconfigura_adoTable;
  bMark: TBytes;
  tafterscroll: TDataSetNotifyEvent;
  oTrig_conf_tabela: Tconfigura_adoTable;
  oTrig_Sobra, oTrig_Vendas: Tconfigura_adoTable;
  oAltere: TAltereLote;
  str: string;
  // adoCalc: TDataSet;
  adoClone: TADODataSet;
begin

  if (oProdLote.oTable.FieldByName('ID_LOTE').asInteger <>
    qrTRIAG_MOV.FieldByName('ID_LOTE').asInteger) then
  begin
    ShowMessage('TRIAG_MOV não compativel com LOTE');
    exit;
  end;

  adoClone := TADODataSet.Create(nil);
  adoClone.Clone(qrTRIAG_MOV);
  adoClone.recordSet := nil;
  adoClone.CreateDataset;

  oProdconf := Tconfigura_adoTable.Create;
  oProdconf.PegTable(oProdMov.oTable, 'PRODUTO');

  oloteconf := Tconfigura_adoTable.Create;
  oloteconf.PegTable(oProdLote.oTable, 'LOTE');

  osegueconf := Tconfigura_adoTable.Create;
  osegueconf.PegTable(oProdRec.oTable, 'SEGUE');

  oTrig_conf_tabela := Tconfigura_adoTable.Create();
  oTrig_conf_tabela.PegTable(qrTRIAG_MOV, 'TRIAG_MOV');

  oTrig_Vendas := Tconfigura_adoTable.Create();
  oTrig_Vendas.PegTable(oProdDestino.oTable, 'VENDACALC');
  oTrig_Sobra := Tconfigura_adoTable.Create();
  oTrig_Sobra.PegTable(oProdSobra.oTable, 'SOBRACALC');
  // altera o lote com o valor do triag_mov (que é o espelho do lote sem os ajustes)

  adoClone.Edit;
  for i := 0 to adoClone.Fields.Count - 1 do
  begin
    if (adoClone.Fields[i].DisplayName = 'ID') or
      (adoClone.Fields[i].DisplayName = 'ID_LOTE') then
      continue;
    if (qrTRIAG_MOV.FieldDefs.IndexOf(adoClone.Fields[i].DisplayName) < 0) then
      continue;
    adoClone.FieldByName(adoClone.Fields[i].DisplayName).Value :=
      qrTRIAG_MOV.FieldByName(adoClone.Fields[i].DisplayName).Value;
  end;
  adoClone.FieldByName('EDITADO').asInteger := 0;
  adoClone.Post;

  str := 'SELECT * FROM VENDACALC WHERE ID_LOTE = ' +
    oProdLote.oTable.FieldByName('ID_LOTE').asString + ' AND (kg_rat <> 0) ';
  Peg_Vendas_sobras(adoClone, str);

  str := 'SELECT * FROM SOBRACALC WHERE ID_LOTE = ' +
    oProdLote.oTable.FieldByName('ID_LOTE').asString + ' AND (kg_rat <> 0) ';
  Peg_Vendas_sobras(adoClone, str);
  //
  //
  try
    oAltere := TAltereLote.Create;
    oAltere.AltereLote_Um(adoClone, oProdLote.oTable, oProdMov.oTable,
      oProdRec.oTable, true);
    oAltere.Destroy;
  except
    ShowMessage('Erro ao Gravar');
  end;

  oTrig_conf_tabela.DevolveTable(qrTRIAG_MOV, 'TRIAG_MOV');

  oProdconf.DevolveTable(oProdMov.oTable, 'PRODUTO');
  oloteconf.DevolveTable(oProdLote.oTable, 'LOTE');
  osegueconf.DevolveTable(oProdRec.oTable, 'SEGUE');

  oTrig_Vendas.DevolveTable(oProdDestino.oTable, 'VENDACALC');
  oTrig_Sobra.DevolveTable(oProdSobra.oTable, 'SOBRACALC');

  with oProdLote do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;

  with oProdLote do
  begin
    bMark := oTable.GetBookMark;
    oTable.DisableControls;
    tafterscroll := oTable.AfterScroll;
    oTable.AfterScroll := nil;
    oTable.first;
    while not oTable.eof do
    begin
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
          Campos.Total[i] := Campos.Total[i] + oTable.FieldByName
            (Campos.Strings[i]).asFloat;
      end;
      oTable.next;
    end;

    oTable.AfterScroll := tafterscroll;
    oTable.GotoBookMark(bMark);
    oTable.EnableControls;

    // frmFiltroNovoProd.tblAssocCalcFields(frmFiltroNovoProd.oProdLote.oTable);
    ColocaTotal;
  end;

  with oProdMov do
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;

  with oProdMov do
  begin
    oTable.DisableControls;
    bMark := oTable.GetBookMark;
    oTable.first;
    while not oTable.eof do
    begin
      for i := 0 to Campos.Count - 1 do
      begin
        if Campos.Soma[i] then
          Campos.Total[i] := Campos.Total[i] + oTable.FieldByName
            (Campos.Strings[i]).asFloat;
      end;
      oTable.next;
    end;
    oTable.EnableControls;
    oTable.first;
    oTable.GotoBookMark(bMark);
    ColocaTotal;
  end;

end;

procedure TProdutoMethodo.FiltroProdMov_Recalcula(DataSet: TDataSet);
var
  tmestre: integer;
  treg: LongInt;
  i: integer;
  tret: Boolean;
  PegDados: Boolean;
  datastring, str: string;
  // oexclua : TStrings;
begin
  // with frmFiltroNovoProd do
  // begin
  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  str := '( LOTE = ' + QuotedStr(DataSet.FieldByName('LOTE').asString) + ' ) ' +
    'AND ( SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').asString) + ' ) ';

  oProdMov.oTable.filtered := false;
  oProdMov.oTable.filter := datastring + str;
  oProdMov.oTable.filtered := true;

  // oProdMov.oTable.RecordSet := CloneRecordSet(adoGeralProd.RecordSet);

  if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
    GraveTriag_Mov(DataSet, qrTRIAG_MOV);

    str := '( LOTE = ' + QuotedStr(DataSet.FieldByName('LOTE').asString) + ' ) '
      + ' AND ( SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').asString) +
      ' ) ' + ' AND ( SAFRA = ' + QuotedStr(DataSet.FieldByName('SAFRA')
      .asString) + ' ) ' + ' AND ( PROD = ' +
      QuotedStr(DataSet.FieldByName('PROD').asString) + ' ) ';

    str := 'Select * From Segue WHERE ' + str +
      ' ORDER BY PROD,SAFRA,LOTE,SETOR';

    oProdRec.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oProdRec.oTable);

    oProdRec.oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oProdRec.oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

  end;

  // end;
end;

/// pega geral
procedure TProdutoMethodo.FiltroMestre;
var
  tmestre: integer;

  i, j, ind: integer;
  tret, tret1, tret2: Boolean;
  bMark: TBookMark;
  tvalor: double;
  oListaReg: TRegProd;
  tultAtual: TDateTime;
  str, strtipoprod, datastring, strprodsafra, datalanc, strVendas: string;
  natura_ja_benef: double;
  strestagio: string;
  strdestinos, strOR: string;
  oloteconf: Tconfigura_adoTable;
  beforeinsert: TDataSetNotifyEvent;
  totefetivas: double;
  pesquisedenovo: Boolean;
  cont_venda, safra_venda: string;
  safrafim: string;

begin

  // Pegue os Dados Do Filtro e Classifique para a PEsquisa
  // CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);
  // with frmFiltroNovoProd do
  // begin

  // if FTipoRelatorio then
  // begin
  // oloteconf := Tconfigura_adoTable.Create;
  // oloteconf.PegTable(oProdLote.oTable, 'LOTE');
  // end;

  ListaLote.Clear;
  with oProdLote do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  safrafim := FCbSafra.Items[FCbSafra.ItemIndex];
  if (FseAnos.Value > 1) then
  begin
    try
      safrafim := inttostr(strtoint(safrafim) + FseAnos.Value);
    except
      safrafim := FCbSafra.Items[FCbSafra.ItemIndex];
    end;

  end;
  strprodsafra := ' (PROD = ''' +
    TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod + ''')' +
    ' AND (SAFRA BETWEEN ' + QuotedStr(FCbSafra.Items[FCbSafra.ItemIndex]) +
    ' AND ' + QuotedStr(safrafim) + ') ';

  pesquisedenovo := false;
  strVendas := '';
  if (indexrgVendas_ant <> FrgVendas.ItemIndex) or
    (trim(contratosvenda_ant) <> trim(FedContratos.text)) then
  begin
    pesquisedenovo := true;
    indexrgVendas_ant := FrgVendas.ItemIndex;
    contratosvenda_ant := FedContratos.text;
    if indexrgVendas_ant = 1 then
    begin
      if trim(FedContratos.text) = '' then
      begin
        strVendas := ' AND ( EXISTS (SELECT Lot_venda.id_lote ' +
          ' FROM lot_venda ' +
          ' WHERE  (lot_venda.id_lote = LOTE.id_lote)' + ') ) ';
      end
      else
      begin
        cont_venda := copy(trim(FedContratos.text), 6);
        safra_venda := copy(trim(FedContratos.text), 1, 4);
        strVendas := ' AND (EXISTS (SELECT Lot_venda.id_lote ' +
          ' FROM lot_venda ' + ' WHERE (lot_venda.id_lote = LOTE.id_lote)' +
          ' AND (alltrim(lot_venda.cont) = ' + QuotedStr(trim(cont_venda)) +
          ') AND ' + ' (lot_VENDA.PROD = ''' +
          TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod + ''')'
          + ' AND (lot_VENDA.SAFRA = ''' + safra_venda + ''') ) ) ';
      end;
    end
    else if indexrgVendas_ant = 2 then
    begin
      strVendas := ' AND ( NOT EXISTS (SELECT Lot_venda.id_lote ' +
        ' FROM lot_venda ' + ' WHERE  (lot_venda.id_lote = LOTE.id_lote)'

        + ') ) ';
    end;
  end;

  if (safra_ant <> FCbSafra.Items[FCbSafra.ItemIndex]) or
    (safrafim_ant <> safrafim) or
    (produto_ant <> TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
    .cod) or pesquisedenovo then
  begin

    produto_ant := TobjProd(FCbProdutos.Items.Objects
      [FCbProdutos.ItemIndex]).cod;
    safra_ant := FCbSafra.Items[FCbSafra.ItemIndex];
    safrafim_ant := safrafim;

    oProdFruta.oTable := DevolveQuery('SELECT * FROM FRUTADLT ',
      // WHERE ' +
      // ' (SAFRA = ''' + FCbSafra.Items[FCbSafra.ItemIndex] + ''') ',
      dmadofinan.PATH_TRABALHO, '', oProdFruta.oTable);

    oProdFruta.oTable.filter := 'ID_LOTE = 0';
    oProdFruta.oTable.filtered := true;

    str := 'SELECT  LOTE.id_lote, lot_venda.dta_venda, lot_venda.bulk_KG as BULK_KG, lot_venda.fino as FINO, '
      + 'lot_venda.dalton as DALTON, lot_venda.vassoura, lot_venda.po AS PO, lot_venda.certif,'
      + ' lot_venda.Cont as contrato, vendas.firma, vendas.complem ' +
      ' FROM  LOTE, lot_venda, vendas ' +
      ' WHERE LOTE.id_lote = lot_venda.id_lote AND lot_venda.id_venda = vendas.vendas_id AND '
      + ' (LOTE.SAFRA BETWEEN ' + QuotedStr(FCbSafra.Items[FCbSafra.ItemIndex])
      + ' AND ' + QuotedStr(safrafim) + ')  ';

    oProdDestino.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oProdDestino.oTable);

    str := 'SELECT LOTE.id_lote, SOBRA_LINK.DATA_ORG as DTA_VENDA,SOBRAS.firma,SOBRA_LINK.CONT_ORG as CONTRATO, SOBRAS.complem, '
      + ' iif(sobracalc.prod_tp = 0,KG_RAT,000.00) as BULK_KG, ' +
      ' iif(sobracalc.prod_tp = 1,KG_RAT,000.00) as FINO, ' +
      ' iif(sobracalc.prod_tp = 11,KG_RAT,000.00) as DALTON ' +
      ' FROM SOBRA_LINK, SOBRACALC, LOTE, SOBRAS_NOVA  SOBRAS ' +
      ' WHERE  SOBRA_LINK.id_org = SOBRACALC.id_org AND SOBRA_LINK.id_cmp = SOBRACALC.id_cmp '
      + ' AND SOBRACALC.id_lote = LOTE.id_lote AND SOBRA_LINK.id_cmp = SOBRAS.id_CMP '
      + ' AND (LOTE.SAFRA BETWEEN ' +
      QuotedStr(FCbSafra.Items[FCbSafra.ItemIndex]) + ' AND ' +
      QuotedStr(safrafim) + ')  AND (SOBRACALC.kg_rat <> 0) ';

    try
      oProdSobra.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
        oProdSobra.oTable);
     
    except
    end;
    // adoSobra.Destroy;

    oProdDestino.oTable.filter := 'ID_LOTE = 0';
    oProdDestino.oTable.filtered := true;

    oProdSobra.oTable.filter := 'ID_LOTE = 0';
    oProdSobra.oTable.filtered := true;

    // Geral de Produto
    oProdMov.oTable :=
      DevolveQuery('SELECT Produto.*,0.0000 as QUANT_PA_RI FROM PRODUTO WHERE '
      + strprodsafra + ' ORDER BY PROD,SAFRA,LOTE,SETOR',
      dmadofinan.PATH_TRABALHO, '', oProdMov.oTable);

    str := 'SELECT * FROM LOTE WHERE ' + // datastring +
      '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
      '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra + strVendas +
      ' ORDER BY  SETOR,PROD,SAFRA,LOTE';

    oProdLote.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oProdLote.oTable);

    str := 'SELECT * FROM TRIAG_MOV WHERE ' + // datastring +
      '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
      '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra +
      ' ORDER BY  SETOR,PROD,SAFRA,LOTE';
    qrTRIAG_MOV := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV);

  end;

  oPesquisa.Linguagem := 'F';
  datastring := oPesquisa.Criterio['Lotes'].dump;

  strtipoprod := '';
  if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod = '  1')
  then
  begin
    if (TobjTipoProd(FCbTipoProd.Items.Objects[FCbTipoProd.ItemIndex]).cod <> -1)
    then
    begin
      strtipoprod := ' (TIPOPROD = ' +
        inttostr(TobjTipoProd(FCbTipoProd.Items.Objects[FCbTipoProd.ItemIndex])
        .cod) + ') ';
      if (datastring <> '') then
        datastring := datastring + ' AND ' + strtipoprod
      else
        datastring := strtipoprod;

    end;
    strestagio := '';
    case IndexEstagio of
      - 1, 0:
        begin
        end;
      1: // cocho fermentação
        begin
          strestagio := ' (APRONTE = #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) ';
        end;
      2: // Fazenda
        begin
          strestagio := ' (APRONTE > #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) AND ' + ' (DTA_ENT = #' +
            FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ';
        end;
      3: // Data Deposito
        begin
          strestagio := ' (DTA_ENT > #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) AND ' + ' (DTA_APROVE = #' +
            FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ';
        end;
      4: // Data Aprove
        begin
          strestagio := ' (DTA_APROVE > #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) AND ' + ' (DTA_CATAG = #' +
            FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ';
        end;
      5: // Data Catagem
        begin
          strestagio := ' (DTA_CATAG > #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) ';

        end;

    end;
    if (strestagio <> '') then
    begin
      if (datastring <> '') then
        datastring := datastring + ' AND ' + strestagio
      else
        datastring := strestagio;

    end;

    strdestinos := '';
    case IndexDestinos of
      - 1, 0:
        begin
        end;
      1: // fazenda
        begin
          strdestinos := ' (DTA_ENT = #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) ';
          if (datastring <> '') then
            datastring := datastring + ' AND ' + strdestinos
          else
            datastring := strdestinos;

        end;
      2: // triagem
        begin

          if (datastring <> '') then
          begin
            strOR := '';
            // se DESAPROVE <> 0 e DTA_BULK = vazio
            strdestinos := '( (DESAPROVE > 0 ) AND ' + ' (DTA_BULK = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ) ';
            strdestinos := ' ( ' + strdestinos + ' AND ' + datastring + ' ) ';
            strOR := strdestinos + ' OR ';
            // se PEQ <> 0 e DTA_RES = vazio
            strdestinos := ' ( (PEQ > 0 ) AND ' + ' (DTA_RES = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ) ';
            strdestinos := ' ( ' + strdestinos + ' AND ' + datastring + ' ) ';
            strOR := strOR + strdestinos + ' OR ';
            // se MOFO <> 0 e DTA_MOFO = vazio
            strdestinos := ' ( (MOFO > 0 ) AND ' + ' (DTA_MOFO = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ) ';
            strdestinos := ' ( ' + strdestinos + ' AND ' + datastring + ' ) ';
            strOR := strOR + strdestinos;

            datastring := strOR;
          end
          else
            datastring := '(  (DESAPROVE > 0 ) AND ' + ' (DTA_BULK = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#)  ' + ' OR ' +
              ' ( (PEQ > 0 ) AND ' + ' (DTA_RES = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ) ' + ' OR ' +
              ' ( (MOFO > 0 ) AND ' + ' (DTA_MOFO = #' +
              FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ) ';

        end;
      3: // Deposito
        begin
          strdestinos := ' (DTA_ENT > #' + FormatDateTime('dd/mm/yyyy',
            DataVazia()) + '#) AND ' + ' (DTA_APROVE = #' +
            FormatDateTime('dd/mm/yyyy', DataVazia()) + '#) ';
          if (datastring <> '') then
            datastring := datastring + ' AND ' + strdestinos
          else
            datastring := strdestinos;

        end;
    end;

  end;

  oProdLote.oTable.filtered := false;
  // qrTRIAG_MOV.filtered := false;
  if (datastring <> '') then
  begin
    oProdLote.oTable.filter := datastring;
    oProdLote.oTable.filtered := true;

    // qrTRIAG_MOV.filter := datastring;
    // qrTRIAG_MOV.filtered := true;
  end;
  // separo neste campo os naturas já com os kgs beneficiados
  natura_ja_benef := 0;

  with oProdLote.oTable do
  begin
    first;
    while not(eof = true) do
    begin
      oListaReg := TRegProd.Create;
      oListaReg.transp := FieldByName('TRANSP').asDateTime;
      oListaReg.apronte := FieldByName('APRONTE').asDateTime;
      oListaReg.Benef := FieldByName('BENEF').asFloat;
      oListaReg.Natura := FieldByName('Natura').asFloat;
      oListaReg.mudou := false;

      ListaLote.AddObject(FieldByName('PROD').asString + FieldByName('SAFRA')
        .asString + FieldByName('LOTE').asString + FieldByName('SETOR')
        .asString, oListaReg);
      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            if (uppercase(oProdLote.Campos.Strings[i]) <> 'CONVERSA') then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;
        end;
      if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao
        <> 0) then
      begin
        if (FieldByName('BENEF').asFloat <> 0) then
          natura_ja_benef := natura_ja_benef + FieldByName('NATURA').asFloat;

      end;

      next;
    end;
  end;

  with oProdLote do
  begin
    // total especial para conversao
    if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao
      <> 0) then
      if (Campos.Total[Campos.IndexOf('BENEF')] <> 0) and (natura_ja_benef <> 0)
      then
        Campos.Total[Campos.IndexOf('CONVERSA')] :=
          Campos.Total[Campos.IndexOf('BENEF')] / natura_ja_benef;
    oTable.EnableControls;
    oTable.first;
  end;

end;

procedure TProdutoMethodo.FiltroProdMov(DataSet: TDataSet);
var
  tmestre: integer;
  treg: LongInt;
  i: integer;
  tret: Boolean;
  PegDados: Boolean;
  datastring, str: string;
  // oexclua : TStrings;
begin

  if DataSet.State in [dsInsert] then
    exit;
  FtbRecalcula.Enabled := false;
  // with frmFiltroNovoProd do
  // begin

  with oProdMov do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  with oProdRec do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  str := '( LOTE = ' + QuotedStr(DataSet.FieldByName('LOTE').asString) + ' ) ' +
    'AND ( SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').asString) + ' ) ';

  oProdMov.oTable.filtered := false;
  oProdMov.oTable.filter := datastring + str;
  oProdMov.oTable.filtered := true;

  // oProdMov.oTable.RecordSet := CloneRecordSet(adoGeralProd.RecordSet);
  WITH oProdMov.oTable do
  begin
    with FieldByName('NQUANT') as TBCDField do
    begin
      EditFormat := '##,##0.00';
      DisplayFormat := '##,##0.00';
    end;
    with FieldByName('QUANT') as TBCDField do
    begin
      EditFormat := '##,##0.00';
      DisplayFormat := '##,##0.00';
    end;
    with FieldByName('DATAE') as TDateField do
    begin
      EditMask := '99/99/9999;1; '
    end;
  end;

  with oProdMov.oTable do
  begin
    first;
    while not(eof = true) do
    begin
      with oProdMov do
      begin
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] +
              FieldByName(oProdMov.Campos.Strings[i]).asFloat;
        end;
      end;
      next;
    end;
  end;

  with oProdMov do
  begin
    oTable.first;
    if not oTable.ControlsDisabled then
      ColocaTotal;
    oTable.EnableControls;
  end;

  if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0)
  then
  begin

    GraveTriag_Mov(DataSet, qrTRIAG_MOV);
    str := '( LOTE = ' + QuotedStr(DataSet.FieldByName('LOTE').asString) + ' ) '
      + ' AND ( SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').asString) +
      ' ) ' + ' AND ( SAFRA = ' + QuotedStr(DataSet.FieldByName('SAFRA')
      .asString) + ' ) ' + ' AND ( PROD = ' +
      QuotedStr(DataSet.FieldByName('PROD').asString) + ' ) ';

    str := 'Select * From Segue WHERE ' + str +
      ' ORDER BY PROD,SAFRA,LOTE,SETOR';

    oProdRec.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oProdRec.oTable);
    oProdRec.oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oProdRec.oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    with oProdRec.oTable do
    begin
      first;
      while not eof do
      begin
        with oProdRec do
        begin
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(oProdRec.Campos.Strings[i]).asFloat;
          end;
        end;
        next;
      end;
    end;
    with oProdRec do
    begin
      oTable.first;
      oTable.EnableControls;

    end;

    if DataSet.FieldByName('TIPOPROD').asInteger = 11 then
    begin
      FTsFruta.TabVisible := true;
      oProdFruta.oTable.filtered := false;
      if oProdFruta.oTable.RecordCount > 0 then
      begin
        oProdFruta.oTable.filter := 'ID_LOTE = ' + DataSet.FieldByName
          (_NOVOID).asString;
        oProdFruta.oTable.filtered := true;

      end;

    end
    else
    begin
      FTsFruta.TabVisible := false;
      oProdFruta.oTable.filtered := false;
      oProdFruta.oTable.filter := 'ID_LOTE = 0';
      oProdFruta.oTable.filtered := true;

    end;

    FTsDestino.TabVisible := false;
    oProdDestino.oTable.filtered := false;
    if (oProdDestino.oTable.RecordCount > 0) then
    begin
      if (DataSet.FieldByName(_NOVOID).asString <> '') then
        oProdDestino.oTable.filter := 'ID_LOTE = ' +
          DataSet.FieldByName(_NOVOID).asString
      else
        oProdDestino.oTable.filter := 'ID_LOTE = 0';
      oProdDestino.oTable.filtered := true;

    end;
    if (oProdDestino.oTable.RecordCount > 0) then
    begin
      FTsDestino.TabVisible := true;
      oProdDestino.oTable.first;

    end;

    FTsSobra.TabVisible := false;
    oProdSobra.oTable.filtered := false;
    if (oProdSobra.oTable.RecordCount > 0) then
    begin
      if (DataSet.FieldByName(_NOVOID).asString <> '') then
        oProdSobra.oTable.filter := 'ID_LOTE = ' + DataSet.FieldByName
          (_NOVOID).asString
      else
        oProdSobra.oTable.filter := 'ID_LOTE = 0';

      oProdSobra.oTable.filtered := true;
    end;
    if (oProdSobra.oTable.RecordCount > 0) then
    begin
      FTsSobra.TabVisible := true;
      oProdSobra.oTable.first;

    end;
    FtbRecalcula.Enabled := VerifiqueRecalcula(DataSet); // then
    // ShowMessage('Recalcule');
  end;

  // end;
end;

function TProdutoMethodo.VerifiqueRecalcula(DataSet: TDataSet): Boolean;
var
  quant_benef: double;
  bulk_dest, fino_dest, dalton_dest: double;
  bulk_triag, fino_triag, dalton_triag: double;
  bulk_lote, fino_lote, dalton_lote: double;
  mofo_fino_DEST, mofo_dalton_DEST: double;
begin
  result := false;
  if ((oProdDestino.oTable.RecordCount = 0) and
    (oProdSobra.oTable.RecordCount = 0)) then
    exit;
  if DataSet.FieldByName(_NOVOID).asString = '' then
    exit;
  if (DataSet.FieldByName('TIPOPROD').asInteger <> 0) and
    (DataSet.FieldByName('TIPOPROD').asInteger <> 1) and
    (DataSet.FieldByName('TIPOPROD').asInteger <> 11) then
    exit;

  quant_benef := 0;
  bulk_triag := 0;
  dalton_triag := 0;
  fino_triag := 0;
  bulk_dest := 0;
  dalton_dest := 0;
  fino_dest := 0;
  bulk_lote := 0;
  dalton_lote := 0;
  fino_lote := 0;

  while (not oProdDestino.oTable.eof) do
  begin
    if (oProdDestino.oTable.FieldByName('COMPLEM').asInteger <> 0) then
    begin
      bulk_dest := bulk_dest + oProdDestino.oTable.FieldByName('BULK_KG').asFloat;
      fino_dest := fino_dest + oProdDestino.oTable.FieldByName('FINO').asFloat;
      dalton_dest := dalton_dest + oProdDestino.oTable.FieldByName
        ('DALTON').asFloat;
    end;
    oProdDestino.oTable.next;
  end;
  oProdDestino.oTable.first;

  while (not oProdSobra.oTable.eof) do
  begin
    if (oProdSobra.oTable.FieldByName('COMPLEM').asInteger <> 0) then
    begin
      bulk_dest := bulk_dest + oProdSobra.oTable.FieldByName('BULK_KG').asFloat;
      fino_dest := fino_dest + oProdSobra.oTable.FieldByName('FINO').asFloat;
      dalton_dest := dalton_dest + oProdSobra.oTable.FieldByName
        ('DALTON').asFloat;
    end;
    oProdSobra.oTable.next;
  end;
  oProdSobra.oTable.first;

  qrTRIAG_MOV.filter := 'ID_LOTE = ' + DataSet.FieldByName(_NOVOID).asString;
  qrTRIAG_MOV.filtered := true;
  quant_benef := qrTRIAG_MOV.FieldByName('KG_ENT').asFloat;
  if (qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger <> 0) then
    bulk_triag := qrTRIAG_MOV.FieldByName('DESAPROVE').asFloat +
      qrTRIAG_MOV.FieldByName('PEQ').asFloat + qrTRIAG_MOV.FieldByName
      ('MOFO').asFloat
  else
    bulk_triag := qrTRIAG_MOV.FieldByName('KG_ENT').asFloat;

  if qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = 1 then
    fino_triag := (qrTRIAG_MOV.FieldByName('BOM').asFloat -qrTRIAG_MOV.FieldByName('MOFO').asFloat)
  else if qrTRIAG_MOV.FieldByName('TIPOPROD').asInteger = 11 then
    dalton_triag := qrTRIAG_MOV.FieldByName('BOM').asFloat-qrTRIAG_MOV.FieldByName('MOFO').asFloat;

  if (bulk_dest <> 0) or (fino_dest <> 0) or (dalton_dest <> 0) then
  begin
    // quant_benef := DataSet.FieldByName('KG_ENT').asFloat;
    if (DataSet.FieldByName('TIPOPROD').asInteger <> 0) then
      bulk_lote := DataSet.FieldByName('DESAPROVE').asFloat +
        DataSet.FieldByName('PEQ').asFloat + DataSet.FieldByName('MOFO').asFloat
    else
      bulk_lote := DataSet.FieldByName('KG_ENT').asFloat;
    if DataSet.FieldByName('TIPOPROD').asInteger = 1 then
      fino_lote := (DataSet.FieldByName('BOM').asFloat - DataSet.FieldByName('MOFO').asFloat)
    else if DataSet.FieldByName('TIPOPROD').asInteger = 11 then
      dalton_lote := (DataSet.FieldByName('BOM').asFloat- DataSet.FieldByName('MOFO').asFloat);
    //if ((fino_triag + fino_dest) <> fino_lote) or
    if ((fino_triag + fino_dest) <> fino_lote) or
      ((dalton_triag + dalton_dest) <> dalton_lote) or
      ((bulk_triag + bulk_dest) <> bulk_lote) then
      result := true;

  end;

end;

procedure TProdutoMethodo.MonteGrids;
var
  campo: TField;
  i: integer;
begin
  with oProdFruta do
  begin
    with oTable do
    begin
      with FieldByName('QUANT') as TBCDField do
      begin
        EditFormat := '###,##0.000';
        DisplayFormat := '###,##0.000';
      end;
      with FieldByName('POLPA') as TBCDField do
      begin
        EditFormat := '###,##0.000';
        DisplayFormat := '###,##0.000';
      end;

      with FieldByName('VALOR') as TBCDField do
      begin
        EditFormat := '###,##0.00';
        DisplayFormat := '###,##0.00';
      end;
      with FieldByName('DTACOMPRA') as TDateField do
      begin
        EditMask := '99/99/9999;1; '
      end;

    end;

  end;

  with oProdLote do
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
      with FieldByName('CONVERSA') as TBCDField do
      begin
        EditFormat := '###0.00';
        DisplayFormat := '###0.00';
      end;

      oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
      oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    end;

    Campos.Clear;
{$IFDEF MLSA}
    Campos.AddValores('SETOR', 'Setor', 4, false, 0);
{$ENDIF}
    Campos.AddValores('SAFRA', 'Safra', 5, false, 0);

    Campos.AddValores('LOTE', 'Lote', 4, false, 0);

    if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      Campos.AddValores('TIPOPROD', 'Tp Prod.', 10, false, 0);
      Campos.AddValores('TRANSP', 'Dta Campo', 10, false, 0);

      Campos.AddValores('NATURA',
        TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Natura,
        8, true, 0);
      Campos.AddValores('APRONTE', 'Dta Apronte', 10, false, 0);

      Campos.AddValores('BENEF',
        TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Unid_bene, 9,
        true, 0); // 999.999,99

      { if FTipoRelatorio then
        begin
        Campos.AddValores('HEFETIVAS', 'H.Trab', 10, true, 0);
        Campos.AddValores('KGHORAS', 'Horas/caixa', 10, false, 0);
        end;
      }
      Campos.AddValores('Conversa',
        trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
        .Unid_bene) + '/' + trim(TobjProd(FCbProdutos.Items.Objects
        [FCbProdutos.ItemIndex]).Natura), 6, true, 0); // 9999.999
      // Campos.AddValores('U_BENEF', 'U', 1, false, 0);

      Campos.AddValores('DTA_ENT', 'Deposito', 9, false, 0);
      Campos.AddValores('KG_ENT', 'Deposito', 9, true, 0);

      Campos.AddValores('DTA_APROVE', 'Aprove', 9, false, 0);
      Campos.AddValores('APROVE', 'Aprove', 9, true, 0);
      Campos.AddValores('DESAPROVE', 'DesAprove', 9, true, 0);
      Campos.AddValores('DTA_BULK', 'Dta_Bulk', 9, false, 0);

      Campos.AddValores('DTA_CATAG', 'Catag', 10, false, 0);
      Campos.AddValores('BOM', 'Padrão', 8, true, 0);
      Campos.AddValores('PEQ', 'A.Peq.', 8, true, 0);
      Campos.AddValores('PO', 'Pó ', 8, true, 0);
      Campos.AddValores('DTA_RES', 'Dta_Res', 9, false, 0);

      Campos.AddValores('MOFO', 'Mofo/Inset', 7, true, 0);
      Campos.AddValores('DTA_MOFO', 'Mofo(Dta)', 9, false, 0);

    end
    else
    begin
      Campos.AddValores('BENEF',
        TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Unid_bene,
        12, true, 0); // 999.999,99
      Campos.AddValores('TRANSP', 'Dta Campo', 10, false, 0);
    end;

  end;

  with oProdMov do
  begin

    Campos.Clear;

    Campos.AddValores('DATAE', 'Data', 12, false, 0);

    Campos.Add('QUA');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra'; // 999

    if TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      Campos.AddValores('NQUANT',
        trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Natura),
        9, true, 0); // 999999.99
      Campos.AddValores('QUANT', 'Tot.Benef.', 10, true, 0); // 999999.999

      Campos.AddValores('QUANT_FR',
        'Empresa(' + trim(TobjProd(FCbProdutos.Items.Objects
        [FCbProdutos.ItemIndex]).Unid_bene) + ')', 10, true, 0);
      // 999999.999
      Campos.AddValores('QUANT_PA_RI',
        'Tot.Parc.(' + trim(TobjProd(FCbProdutos.Items.Objects
        [FCbProdutos.ItemIndex]).Unid_bene) + ')', 10, true, 0);
      // 999999.999
      Campos.AddValores('QUANT_PA',
        'Parc(' + trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]
        ).Unid_bene) + ')', 10, true, 0);
      // 999999.999
      Campos.AddValores('QUANT_RI',
        'R.I.(' + trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]
        ).Unid_bene) + ')', 10, true, 0);
      // 999999.999
    end
    else
    begin
      Campos.AddValores('QUANT',
        trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Natura),
        9, true, 0); // 999999.999
      Campos.AddValores('QUANT_FR',
        'Empresa(' + trim(TobjProd(FCbProdutos.Items.Objects
        [FCbProdutos.ItemIndex]).Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA_RI',
        'Tot.Parc.(' + trim(TobjProd(FCbProdutos.Items.Objects
        [FCbProdutos.ItemIndex]).Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA',
        'Parc(' + trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]
        ).Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_RI',
        'R.I.(' + trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]
        ).Natura) + ')', 10, true, 0); // 999999.999
    end;
  end;

  with oProdRec do
  begin
    oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    Campos.Clear;

    Campos.AddValores('DATA', 'Data', 12, false, 0);

    Campos.AddValores('QUANT',
      trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
      .Unid_bene), 9, true, 0); // 999999.99

    Campos.AddValores('TIPOPROD', 'Tp Prod.   ', 20, false, 0);

  end;
  with oProdFruta do
  begin

    Campos.Clear;

    Campos.AddValores('DTACOMPRA', 'Data', 10, false, 0);

    Campos.AddValores('CODPROD', 'Fruta', 25, false, 0);

    Campos.AddValores('QUANT', 'Quant(kg)', 12, true, 0); // 999999.99
    Campos.AddValores('POLPA', 'Polpa(kg)', 12, true, 0); // 999999.99

    Campos.AddValores('VALOR', 'Valor R$', 12, true, 0); // 999999.99
  end;

  with oProdDestino do
  begin

    Campos.Clear;

    Campos.AddValores('DTA_VENDA', 'Data', 10, false, 0);

    Campos.AddValores('FIRMA', 'Firma', 40, false, 0);
    Campos.AddValores('CONTRATO', 'Contrato', 8, false, 0);
    Campos.AddValores('COMPLEM', 'Tipo', 15, false, 0);

    Campos.AddValores('BULK_KG', 'Bulk(kg)', 10, true, 0); // 999999.99
    Campos.AddValores('FINO', 'Fino(kg)', 10, true, 0); // 999999.99

    Campos.AddValores('DALTON', 'Dalton(kg)', 10, true, 0); // 999999.99
  end;

  with oProdSobra do
  begin

    Campos.Clear;
    Campos.AddValores('DTA_VENDA', 'Data', 10, false, 0);
    Campos.AddValores('FIRMA', 'Firma', 40, false, 0);
    Campos.AddValores('CONTRATO', 'Contrato', 8, false, 0);
    Campos.AddValores('COMPLEM', 'Tipo', 15, false, 0);

    Campos.AddValores('BULK_KG', 'Bulk(kg)', 10, true, 0); // 999999.99
    Campos.AddValores('FINO', 'Fino(kg)', 10, true, 0); // 999999.99

    Campos.AddValores('DALTON', 'Dalton(kg)', 10, true, 0); // 999999.99
  end;

end;

procedure TProdutoMethodo.Consulte;
var
  velhoCursor: TCursor;
begin

  if FCbProdutos.ItemIndex = -1 then
  begin
    ShowMessage('Defina Produto');
    exit;
  end;
  try
    velhoCursor := Screen.Cursor;

    Screen.Cursor := crHourGlass;

    oProdLote.oTable.DisableControls;
    oProdMov.oTable.DisableControls;
    oProdRec.oTable.DisableControls;

    oProdLote.oTable.AfterScroll := nil;

    MonteGrids;

    FiltroMestre;

    oProdLote.oTable.AfterScroll := FiltroProdMov;
    oProdLote.oTable.first;

    oProdLote.oTable.EnableControls;
    oProdMov.oTable.EnableControls;
    oProdRec.oTable.EnableControls;
    dsProdMov.DataSet := oProdMov.oTable;

  finally
    Screen.Cursor := velhoCursor;
  end;

end;

procedure TProdutoMethodo.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;
  ano, mes, dia: word;
  MaskEdit1, MaskEdit2, MaskEdit3, MaskEdit4, MaskEdit5: TMaskEdit;
  CBValor, cbTransferencia, cbIndica: TComboBox;
  EDValor: TEditNum;
  periodo1, periodo2: TDateTimePicker;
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
    text := '';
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
    text := '';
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
    text := '';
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
    text := '';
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
    text := '';
  end;

  EDValor := TEditNum.Create(FForm);
  with EDValor do
  begin
    Left := 249;
    Top := 336;
    Width := 121;
    Height := 21;
    TabStop := false;
    Decimal := 2;
    Format := ffFixed;
    TabOrder := 5;
  end;

  CBValor := TComboBox.Create(self);
  with CBValor do
  begin
    parent := FForm;
    Left := 154;
    Top := 336;
    Width := 77;
    Height := 21;
    TabOrder := 4;
    TabStop := false;
    Visible := false;
    Items.Clear;
    Items.Add('> Maior');
    Items.Add('< Menor');
    Items.Add('= Igual');
  end;

  cbTransferencia := TComboBox.Create(self);
  with cbTransferencia do
  begin
    parent := FForm;
    Left := 154;
    Top := 336;
    Width := 77;
    Height := 21;
    TabOrder := 4;
    TabStop := false;
    Visible := false;
    Items.Clear;
    Items.Add('* Normal');
    Items.Add('- Sem Transferencias');
    Items.Add('= S'#243' as Transferencias');
  end;
  cbIndica := TComboBox.Create(self);
  with cbIndica do
  begin
    parent := FForm;
    Left := 144;
    Top := 141;
    Width := 92;
    Height := 21;
    TabOrder := 11;
    Visible := false;
    Items.Clear;
    Items.Add('1-Apronte');
    Items.Add('2-Campo');
  end;
  periodo1 := TDateTimePicker.Create(FForm);
  with periodo1 do
  begin
    Left := 24;
    Top := 332;
    Width := 87;
    Height := 21;
    Date := 37298.000000000000000000;
    Time := 37298.000000000000000000;
    TabOrder := 9;
    TabStop := false;
    Visible := false;
  end;
  periodo2 := TDateTimePicker.Create(FForm);
  with periodo2 do
  begin
    Left := 24;
    Top := 332;
    Width := 87;
    Height := 21;
    Date := 37298.000000000000000000;
    Time := 37298.000000000000000000;
    TabOrder := 9;
    TabStop := false;
    Visible := false;
  end;

  if oPesquisa.Pagina['Geral'] <> nil then
    exit;
  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('LOTE');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Lote:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @CompareIgualdade;

{$IFDEF MLSA}
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa(Setor):';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;
{$ENDIF}
  oPesquisa.linhas.Add('APRONTE/DATAINI/DATAFIN');
  decodeDAte(Date, ano, mes, dia);
  periodo1.DateTime := EncodeDate(ano, mes, 01);
  periodo2.DateTime := UltimodiaMes(Date);
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Periodo:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbIndica;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @ComparePeriodoLote;
  // funcoes_check
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 1] := periodo1;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 2] := periodo2;

  oPesquisa.NovaPagina('Lotes');
  oPesquisa.Pagina['Lotes'].Caption := '&1) Lotes';

  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('VALOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Valor:';
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @AdoCompareValor;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := CBValor;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 1] := EDValor;

{$IFNDEF MLSA}
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;
{$ENDIF}
  oPesquisa.linhas.Add('GLEBA');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Centro Resultado:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

  oPesquisa.linhas.Add('QUA');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Quadra:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;

  oPesquisa.NovaPagina('Geral');
  oPesquisa.Pagina['Geral'].Caption := '&2) Lançamentos';

  oPesquisa.ActivePageIndex := 0;

end;

procedure TProdutoMethodo.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin
  if oPesquisa.Pagina['Geral'] = nil then
    exit;

  with oPesquisa.Pagina['Geral'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).parent := FForm;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Lotes'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).parent := FForm;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TProdutoMethodo.SetTipoRelatorio(lValue: Boolean);
var
  ofolhaAtual: TAtualizaFolha_Cliente;
begin
  FTipoRelatorio := lValue;

  if lValue then
  begin
    ListaCodigo := TStringList.Create;
    ofolhaAtual := TAtualizaFolha_Cliente.Create(self);
    ofolhaAtual.diretoriobase := dmadofinan.PATH_BASICO;
    ofolhaAtual.Gera_Arquivo;
    ListaCodigo := ofolhaAtual.Enche_TabCodigo();

  end;

end;

function IntSafraSetorLoteProd(Safra, Setor, Lote, Prod: String): integer;
begin
  result := -1;
  // str((VAL(safra) - 1980) * 10000000 + VAL(setor) * 100000 + VAL(lote) * 100 + VAL(prod)) AS Expr1
  try
    result := (strtoint(trim(Safra)) - 1980) * 10000000 + strtoint(trim(Setor))
      * 100000 + strtoint(trim(Lote)) * 100 + strtoint(trim(Prod));

  finally

  end;
end;

function StrSafraSetorLoteProd(id_safrasetorloteprod: integer): String;
var
  Safra, Setor, Lote, Prod: string;
  val: double;
begin

  

  result := '';

  Safra := Complete(inttostr((id_safrasetorloteprod div 10000000) + 1980), 4);
  Setor := Complete(inttostr((id_safrasetorloteprod mod 10000000)
    div 100000), 2);
  Lote := Complete(inttostr(((id_safrasetorloteprod mod 10000000) mod 100000)
    div 100), 3);
  Prod := Complete(inttostr(((id_safrasetorloteprod mod 10000000) mod 100000)
    mod 100), 3);
  result := Safra + Setor + Lote + Prod;

  

end;

end.
