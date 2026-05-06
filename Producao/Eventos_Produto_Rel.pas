unit Eventos_Produto_Rel;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient,
  Data.DBXDataSnap
  //, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON,
  funcoes_parceria, vcl.Mask, NumEdit,
  funcoes_server, class_configura_adotable, faltereLoteProduto,
  Eventos_SetGet_text, funcoes_check, fThreadAtividade,
  fAtividade_CltPonto, funcoes_trab_cliente, Funcoes_linq;

{
  // Protótipo de uma class
}

type

  TProdutoRel = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    safra_ant, produto_ant: string;
    FCbSafra, FCbProdutos, FCbTipoProd: TComboBox;
    FRgEstagio, FRgDestinos: TRadioGroup;
    FTipoRelatorio: Boolean;

    function GetCbProduto(): TComboBox;
    function GetIndexEstagio(): integer;
    function GetIndexDestinos(): integer;
    function GetTipoRelatorio(): Boolean;
    procedure SetTipoRelatorio(lValue: Boolean);
  public
    // datasources

    // conversao : double;
    ListaCodigo: TStrings;

    DsProdLote: TDataSource;
    dsProdMov: TDataSource;
    dsGrupo: TDataSource;
    dsAtividade: TDataSource;
    // adodataset
    ADOProdLote: TADODataSet;
    ADOProdMov: TADODataSet;
    ADOGrupo: TADODataSet;

    ADOAtividade: TADODataSet;
    qrTRIAG_MOV: TADODataSet;

    // adofiltro
    oProdLote, oProdMov, oProdCltPonto, oProdAtividade: TAdoFiltroEspecial;

    oParceria: TdadosParceiro;

    oPesquisa: TPesquisa;

    ListaLote: TStrings;
    inicio: TDateTime;
    Lig_mensagem: Boolean;

    dbcbTipoProdLote, dbcbTipoProdLote_edita, dbcbTipoProd: TDbCombobox;

    constructor Create(AOwner: TComponent; oFormPesq, oForm: TForm;
      cbSafra, cbProduto, cbTipoProduto: TComboBox;
      RgEstagio, rgDestinos: TRadioGroup);
    destructor Destroy; override;

    procedure FiltroMestre;
    procedure FiltroProdMov(DataSet: TDataSet);
    procedure MonteGrids;

    procedure FiltroTrabMovRapidoNovo;
    function ConstruaAdoGrupo(adoCriado: TADODataSet): TADODataSet;
    function ConstruaAdoAtividade(DataSet: TDataSet; adoCriado: TADODataSet)
      : TADODataSet;

    Procedure Preencha_ComboProdutos(cbProdutos: TComboBox);
    Procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);
    procedure Preencha_CompoSafra(cbSafra: TComboBox);

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    procedure ConsulteTipoRelatorio;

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

implementation

uses u_dmadofinan;
{ TPRodutoRel }

constructor TProdutoRel.Create(AOwner: TComponent; oFormPesq, oForm: TForm;
  cbSafra, cbProduto, cbTipoProduto: TComboBox;
  RgEstagio, rgDestinos: TRadioGroup);
var

  oProd: TobjProd;
  oObj: TObjDoc;
  i: integer;
  ano: integer;
  otipo: TobjTipoProd;

begin
  inherited Create(AOwner);

  FTipoRelatorio := false;
  safra_ant := '';
  produto_ant := '';

  FFormPesq := oFormPesq;
  FForm := oForm;
  //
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

  Preencha_ComboProdutos(cbProduto);
  Preencha_ComboTipoProd(cbTipoProduto);
  Preencha_CompoSafra(cbSafra);

  FCbProdutos := cbProduto;
  FCbTipoProd := cbTipoProduto;
  FCbSafra := cbSafra;
  FRgEstagio := RgEstagio;
  FRgDestinos := rgDestinos;


  // dbcbcompobs de edição

  DsProdLote := TDataSource.Create(self);
  dsProdMov := TDataSource.Create(self);
  dsGrupo := TDataSource.Create(self);
  dsAtividade := TDataSource.Create(self);
  // adodataset
  ADOProdLote := TADODataSet.Create(self);
  ADOProdMov := TADODataSet.Create(self);
  ADOGrupo := TADODataSet.Create(self);
  ADOAtividade := TADODataSet.Create(self);

  qrTRIAG_MOV := TADODataSet.Create(self);
  if FTipoRelatorio then
    qrTRIAG_MOV := DevolveQuery
      ('Select * ,0.0000 as HEFETIVAS from Triag_MOV where id = null',
      dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV)
  else
    qrTRIAG_MOV := DevolveQuery('Select *  from Triag_MOV where id = null',
      dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV);

  if not FTipoRelatorio then
    ADOProdLote := DevolveQuery('Select * from Lote where id = null',
      dmadofinan.PATH_TRABALHO, '', ADOProdLote)

  else
    ADOProdLote := DevolveQuery
      ('Select * ,0.0000 as HEFETIVAS,0.0000 as KGHORAS from Lote where id = null',
      dmadofinan.PATH_TRABALHO, '', ADOProdLote);

  if not FTipoRelatorio then
    ADOProdMov := DevolveQuery
      ('Select *,0.0000 as QUANT_PA_RI ,0.0000 as HEFETIVAS,0.0000 as HCUSTO, 0.0000 as KGHORAS,0 as ID_GRUPO from Produto where id = null',
      dmadofinan.PATH_TRABALHO, '', ADOProdMov)
  else
    ADOProdMov := DevolveQuery
      ('Select *,0.0000 as QUANT_PA_RI  from Produto where id = null',
      dmadofinan.PATH_TRABALHO, '', ADOProdMov);

  ADOGrupo := ConstruaAdoGrupo(ADOGrupo);
  // adoAtividade := ConstruaAdoAtividade(ADOGrupo);
  // ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
  // ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

  oParceria := TdadosParceiro.Create();

  Lig_mensagem := true;

  ListaLote := TStringList.Create;

  oProdLote := TAdoFiltroEspecial.Create(self);

  oProdMov := TAdoFiltroEspecial.Create(self);

  oProdCltPonto := TAdoFiltroEspecial.Create(self);
  oProdAtividade := TAdoFiltroEspecial.Create(self);

  with oProdLote do
  begin
    oTable := ADOProdLote;
    oTable.Name := 'TABPRODLOTE';
    DsProdLote.DataSet := oTable;
    // oTable.OnNewRecord := ProdLoteonNewRecord;
    // oTable.BeforePost := ProdLoteBeforePost;
    // oTable.BeforeDelete := ProdLoteBeforeDelete;
  end;

  with oProdMov do
  begin
    oTable := ADOProdMov;
    oTable.Name := 'TABPRODMOV';

    dsProdMov.DataSet := oTable;
    { oTable.BeforePost := ProdMovBeforePost;
      oTable.AfterPost := ProdMovAfterPost;
      oTable.BeforeDelete := ProdMovBeforeDelete;
      oTable.AfterDelete := ProdMovAfterDelete;
      oTable.BeforeCancel := ProdMovBeforeCancel;
      oTable.AfterCancel := ProdMovAfterCancel; }
  end;

  with oProdCltPonto do
  begin
    oTable := ADOGrupo;
    oTable.Name := 'TABCLTPONTO';

    dsGrupo.DataSet := oTable;
  end;


  // with oProdAtividade do
  // begin
  // oTable := ADOAtividade;
  // dsAtividade.DataSet := oTable;
  // end;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

end;

destructor TProdutoRel.Destroy;
begin
  ListaLote.Destroy;
  if (oPesquisa <> nil) then
    oPesquisa.Destroy;
  oProdLote.Destroy;
  oProdMov.Destroy;
  oProdCltPonto.Destroy;
  oProdAtividade.Destroy;
  oParceria.Free;
  inherited;
end;

procedure TProdutoRel.Preencha_ComboProdutos(cbProdutos: TComboBox);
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

procedure TProdutoRel.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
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

procedure TProdutoRel.Preencha_CompoSafra(cbSafra: TComboBox);
var
  ano, i: integer;
begin
  cbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  ano := ano - 12;
  for i := 0 to 20 do
    cbSafra.Items.Add(inttostr(ano + i));
  cbSafra.ItemIndex := cbSafra.Items.IndexOf(inttostr(ano + 12));

end;

function TProdutoRel.GetCbProduto: TComboBox;
begin
  if (FFormPesq <> nil) and (FCbProdutos <> nil) then
  begin
    result := FCbProdutos;
  end
  else
    result := nil;

end;

function TProdutoRel.GetIndexDestinos: integer;
begin
  if (FFormPesq <> nil) and (FRgDestinos <> nil) then
  begin
    result := FRgDestinos.ItemIndex;
  end
  else
    result := -1;

end;

function TProdutoRel.GetIndexEstagio: integer;
begin
  if (FFormPesq <> nil) and (FRgEstagio <> nil) then
  begin
    result := FRgEstagio.ItemIndex;
  end
  else
    result := -1;

end;

function TProdutoRel.GetTipoRelatorio: Boolean;
begin
  result := FTipoRelatorio;
end;

/// pega geral
procedure TProdutoRel.FiltroMestre;
var
  tmestre: integer;

  i, j, ind: integer;
  tret, tret1, tret2: Boolean;
  bMark: TBookMark;
  tvalor: double;
  oListaReg: TRegProd;
  tultAtual: TDateTime;
  str, strtipoprod, datastring, strprodsafra, datalanc: string;
  natura_ja_benef: double;
  strestagio: string;
  strdestinos, strOR: string;
  oloteconf: Tconfigura_adoTable;
  beforeinsert: TDataSetNotifyEvent;
  totefetivas: double;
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

  strprodsafra := ' (PROD = ''' +
    TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).cod + ''')' +
    ' AND (SAFRA = ''' + FCbSafra.Items[FCbSafra.ItemIndex] + ''') ';


  if (safra_ant <> FCbSafra.Items[FCbSafra.ItemIndex]) or
    (produto_ant <> TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]
    ).cod) then
  begin

    produto_ant := TobjProd(FCbProdutos.Items.Objects
      [FCbProdutos.ItemIndex]).cod;
    safra_ant := FCbSafra.Items[FCbSafra.ItemIndex];
    // Geral de Produto
    if FTipoRelatorio then
      oProdMov.oTable :=
        DevolveQuery
        ('SELECT Produto.*,0.0000 as QUANT_PA_RI,0.0000 as HEFETIVAS,0.0000 as HCUSTO,0.0000 as KGHORAS,0 as ID_GRUPO FROM PRODUTO WHERE '
        + strprodsafra +' AND (qua <> '''') AND (prod = ''  1'') '+
        ' ORDER BY PROD,SAFRA,LOTE,SETOR',
        dmadofinan.PATH_TRABALHO, '', oProdMov.oTable)
    else
      oProdMov.oTable :=
        DevolveQuery
        ('SELECT Produto.*,0.0000 as QUANT_PA_RI FROM PRODUTO WHERE ' +
        strprodsafra + ' ORDER BY PROD,SAFRA,LOTE,SETOR',
        dmadofinan.PATH_TRABALHO, '', oProdMov.oTable);

    if FTipoRelatorio then
    begin
      FiltroTrabMovRapidoNovo;
      str := 'SELECT *, 0.0000 AS HEFETIVAS, 0.0000 AS KGHORAS FROM LOTE WHERE '
        + // datastring +
        '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
        '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra +
        ' ORDER BY  SETOR,PROD,SAFRA,LOTE';

    end
    else
      str := 'SELECT * FROM LOTE WHERE ' + // datastring +
        '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
        '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra +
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

  // if (datastring <> '') then
  // datastring := datastring + ' AND ';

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

  if FTipoRelatorio then
  begin
    datastring := oPesquisa.Criterio['Geral'].dump;
    if (datastring <> '') then
      datastring := datastring + ' AND ';
    beforeinsert := oProdLote.oTable.BeforePost;
    oProdLote.oTable.BeforePost := nil;
  end;

  with oProdLote.oTable do
  begin
    first;
    while not(eof = true) do
    begin
      // FiltroProdMov(oProdLote.oTable);  // colocar at'e os lotes sem registros
      // tblAssocCalcFields(oProdLote.oTable);

      if FTipoRelatorio then
      begin

        str := '( LOTE = ' + QuotedStr(FieldByName('LOTE').asString) + ' ) ' +
          'AND ( SETOR = ' + QuotedStr(FieldByName('SETOR').asString) + ' ) ';

        oProdMov.oTable.filtered := false;
        oProdMov.oTable.filter := datastring + str;
        oProdMov.oTable.filtered := true;
        totefetivas := 0;
        oProdMov.oTable.first;

        while not(oProdMov.oTable.eof = true) do
        begin
          totefetivas := totefetivas + oProdMov.oTable.FieldByName
            ('HEfetivas').asFloat;
          oProdMov.oTable.next;
        end;
        Edit;
        FieldByName('HEfetivas').asFloat := totefetivas;

        if (totefetivas <> 0) and (FieldByName('NATURA').asFloat <> 0) then
          FieldByName('KGHORAS').asFloat :=
            ptRound((totefetivas / FieldByName('NATURA').asFloat), 2)
        else
          FieldByName('KGHORAS').asFloat := 0;
        // FieldByName('HEfetivas').asFloat :=
        // ptRound(FieldByName('HEfetivas').asFloat / 8, 3);
        Post;
      end;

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

  if FTipoRelatorio then
  begin
    oProdLote.oTable.BeforePost := beforeinsert;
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
  // end;
end;

procedure TProdutoRel.FiltroProdMov(DataSet: TDataSet);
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

  // with frmFiltroNovoProd do
  // begin

  with oProdMov do
  begin
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;

  with oProdCltPonto do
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

  end;

  // end;
end;

procedure TProdutoRel.MonteGrids;
var
  campo: TField;
  i: integer;
begin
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

      if FTipoRelatorio then
      begin
        Campos.AddValores('HEFETIVAS', 'H.Trab', 10, true, 0);
        Campos.AddValores('KGHORAS', 'Horas/caixa', 10, false, 0);
      end;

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

      if FTipoRelatorio then
      begin
        Campos.AddValores('HEFETIVAS', 'Horas Trab.', 10, true, 0);
        Campos.AddValores('KGHORAS', 'Horas/Cx', 10, false, 0);
        // 999999.999

      end;
    end
    else
    begin
      Campos.AddValores('QUANT',
        trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Natura),
        9, true, 0); // 999999.999
    end;
  end;

  with oProdCltPonto do
  begin
    Campos.Clear;
  end;
  // with oProdAtividade do
  // begin
  // Campos.Clear;
  // end;

end;

procedure TProdutoRel.Consulte;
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
    oProdCltPonto.oTable.DisableControls;
    oProdAtividade.oTable.DisableControls;

    oProdLote.oTable.AfterScroll := nil;

    MonteGrids;

    FiltroMestre;

    oProdLote.oTable.AfterScroll := FiltroProdMov;
    oProdLote.oTable.first;

    oProdLote.oTable.EnableControls;
    oProdMov.oTable.EnableControls;
    oProdCltPonto.oTable.EnableControls;
    oProdAtividade.oTable.EnableControls;
    dsProdMov.DataSet := oProdMov.oTable;

  finally
    Screen.Cursor := velhoCursor;
  end;

  { if frmnewprod <> nil then
    frmnewprod.recomece := true;

    _OpenWindow(TFrmnewProd, frmnewprod);
  }
end;

procedure TProdutoRel.ConsulteTipoRelatorio;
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
    oProdCltPonto.oTable.DisableControls;

    oProdLote.oTable.AfterScroll := nil;

    MonteGrids;

    FiltroMestre;

    oProdLote.oTable.AfterScroll := FiltroProdMov;
    oProdLote.oTable.first;

    oProdLote.oTable.EnableControls;
    oProdMov.oTable.EnableControls;
    oProdCltPonto.oTable.EnableControls;
    dsProdMov.DataSet := oProdMov.oTable;

  finally
    Screen.Cursor := velhoCursor;
  end;

end;

function TProdutoRel.ConstruaAdoAtividade(DataSet: TDataSet;
  adoCriado: TADODataSet): TADODataSet;
var
  i: integer;
begin

  // adoAtividade := TADODataSet.Create(self);
  adoCriado.Recordset := nil;
  adoCriado.FieldDefs.Clear;
  adoCriado.Fields.Clear;
  for i := 0 to DataSet.FieldDefs.Count - 1 do
  begin
    adoCriado.FieldDefs.Add(DataSet.FieldDefs[i].Name,
      DataSet.FieldDefs[i].DataType, DataSet.FieldDefs[i].Size);

  end;
  // acrescentei ID para permitir a exclusao...

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS_EFETIVA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'DIARIAS';
    DataType := ftBCD;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas_extra';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_REAL';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIO';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FIM';
    DataType := ftdate;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'ID_GRUPO';
    DataType := ftInteger;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'DATAX';
    DataType := ftdate;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'X_PT';
    DataType := ftString;
    Size := 1;
  end;

  adoCriado.CreateDataset;
  result := adoCriado;

end;

function TProdutoRel.ConstruaAdoGrupo(adoCriado: TADODataSet): TADODataSet;
var
  i: integer;
begin

  // adoAtividade := TADODataSet.Create(self);
  adoCriado.Recordset := nil;
  adoCriado.FieldDefs.Clear;
  adoCriado.Fields.Clear;
  // acrescentei ID para permitir a exclusao...

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'ID';
    DataType := ftInteger;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'BL';
    DataType := ftString;
    Size := 3;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'CODSER';
    DataType := ftString;
    Size := 3;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'SETOR';
    DataType := ftString;
    Size := 2;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FAZMOV';
    DataType := ftString;
    Size := 4;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'NUM_MOD';
    DataType := ftString;
    Size := 2;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'OK';
    DataType := ftString;
    Size := 1;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'HORAS_EFETIVA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'DIARIAS';
    DataType := ftBCD;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'Horas_extra';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'TOTCAIXA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'PRODUTIV';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'AREA';
    DataType := ftBCD;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FATORAREA';
    DataType := ftBCD;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'NTRAB';
    DataType := ftInteger;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'INICIO';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'FIM';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'INIPONTO';
    DataType := ftdate;
  end;

  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'ULTIMOX';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'ocorrencia';
    DataType := ftInteger;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'PROXIMOX';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'DATAX';
    DataType := ftdate;
  end;
  with adoCriado.FieldDefs.AddFieldDef do
  begin
    Name := 'NO_CX';
    DataType := ftString;
    Size := 1;
  end;

  adoCriado.CreateDataset;
  result := adoCriado;

end;

procedure TProdutoRel.FiltroTrabMovRapidoNovo;

  function COnstruaAgrupamento(ADOAtividade, ADOGrupo: TADODataSet): Boolean;
  var
    tbl: string;
    tinicio, tfim, tultimox, tdataponto: Tdate;
    ocorrencia, num_id: integer;
    tfiltro: string;
    X, houveX: Boolean;
    bMark, bMarkAnterior, bMark_fim: TBytes;
    ListaTrab: TStrings;
  begin

    // verificar a cada corte em cada bloco se a datax é realmente no
    // ultimo dia de trabalho daquela semana
    ADOAtividade.filter := '';
    ADOAtividade.filtered := false;
    ADOAtividade.sort := 'BL,DATA';
    ADOAtividade.first;
    while not ADOAtividade.eof do
    begin
      tbl := ADOAtividade.FieldByName('BL').asString;
      tdataponto := ADOAtividade.FieldByName('DATA').asDateTime;
      tfim := ADOAtividade.FieldByName('FIM').asDateTime;
      X := false;
      houveX := false;
      bMarkAnterior := ADOAtividade.GetBookmark;
      while not ADOAtividade.eof and
        (tbl = ADOAtividade.FieldByName('BL').asString) and
        (tdataponto = ADOAtividade.FieldByName('DATA').asDateTime) do
      begin
        if ADOAtividade.FieldByName('OK').asString = 'X' then
          houveX := true;
        if (ADOAtividade.FieldByName('FIM').asDateTime > tfim) then
        begin
          tfim := ADOAtividade.FieldByName('FIM').asDateTime;
          if ADOAtividade.FieldByName('OK').asString = 'X' then
            X := false
          else
          begin
            bMark_fim := ADOAtividade.GetBookmark;
            X := true;
          end;
        end;
        ADOAtividade.next;
      end;
      if (houveX) and (X) then
      begin
        ADOAtividade.GotoBookmark(bMarkAnterior);
        while not ADOAtividade.eof and
          (tbl = ADOAtividade.FieldByName('BL').asString) and
          (tdataponto = ADOAtividade.FieldByName('DATA').asDateTime) do
        begin
          if (ADOAtividade.GetBookmark = bMark_fim) then
          begin
            ADOAtividade.Edit;
            ADOAtividade.FieldByName('DATAX').asDateTime :=
              ADOAtividade.FieldByName('FIM').asDateTime;
            ADOAtividade.FieldByName('OK').asString := 'X';
            ADOAtividade.FieldByName('X_PT').asString := 'X';
            ADOAtividade.Post;
          end;
          ADOAtividade.next;
        end;
      end;

    end;




    // agrupar os cortes por bloco e numera-los

    // Retire os x duplicados...
    ADOAtividade.filter := 'OK = ' + QuotedStr('X');
    ADOAtividade.filtered := true;
    ADOAtividade.sort := 'BL,DATAX DESC';
    ADOAtividade.first;
    while not ADOAtividade.eof do
    begin
      tbl := ADOAtividade.FieldByName('BL').asString;
      tfim := 0;
      while not ADOAtividade.eof and
        (tbl = ADOAtividade.FieldByName('BL').asString) do
      begin
        if (tfim <> 0) then
        begin
          if (tfim = ADOAtividade.FieldByName('DATAX').asDateTime) or
            (tfim <= (ADOAtividade.FieldByName('DATAX').asDateTime + 6)) then
          begin
            ADOAtividade.Edit;
            ADOAtividade.FieldByName('OK').asString := 'Z';
            ADOAtividade.Post;
            continue;
          end;
        end;
        tfim := ADOAtividade.FieldByName('DATAX').asDateTime;
        ADOAtividade.next;
      end;
    end;

    // verifica se falta "x"
    // Coloque os x ausentes
    // AdoAtividade.filter := 'OK = ' + QuotedStr('X');
    ADOAtividade.filtered := false;
    ADOAtividade.sort := 'BL,FIM';
    ADOAtividade.first;
    while not ADOAtividade.eof do
    begin
      tbl := ADOAtividade.FieldByName('BL').asString;
      while not ADOAtividade.eof and
        (tbl = ADOAtividade.FieldByName('BL').asString) do
      begin
        tfim := ADOAtividade.FieldByName('FIM').asDateTime;
        X := false;

        while not ADOAtividade.eof and
          (tbl = ADOAtividade.FieldByName('BL').asString) and
          ((tfim + 10) > ADOAtividade.FieldByName('INICIO').asDateTime) do
        begin
          if trim(ADOAtividade.FieldByName('OK').asString) <> '' then
            X := true;
          bMarkAnterior := ADOAtividade.GetBookmark;

          tfim := ADOAtividade.FieldByName('FIM').asDateTime;
          ADOAtividade.next;
        end;

        if (not X) then
        begin
          ADOAtividade.GotoBookmark(bMarkAnterior);
          ADOAtividade.Edit;
          ADOAtividade.FieldByName('OK').asString := 'X';
          ADOAtividade.FieldByName('X_PT').asString := 'X';
          ADOAtividade.FieldByName('DATAX').asDateTime :=
            ADOAtividade.FieldByName('FIM').asDateTime;
          ADOAtividade.Post;
          ADOAtividade.next;
        end;
      end;
    end;

    // cria o adogrupo
    ADOAtividade.filter := 'OK = ' + QuotedStr('X');
    ADOAtividade.filtered := true;
    ADOAtividade.sort := 'BL,FIM';
    ADOAtividade.first;

    num_id := 0;
    while not ADOAtividade.eof do
    begin
      tbl := ADOAtividade.FieldByName('BL').asString;
      // tinicio := Adoatividade.FieldbyName('INICIO').AsDateTime;
      tultimox := 0;

      tinicio := 0;
      ocorrencia := 0;
      while not ADOAtividade.eof and
        (tbl = ADOAtividade.FieldByName('BL').asString) do
      begin
        INC(num_id, 1);
        ADOGrupo.Insert;
        ADOGrupo.FieldByName('ID').asInteger := num_id;
        ADOGrupo.FieldByName('NO_CX').asString := '';
        ADOGrupo.FieldByName('BL').asString :=
          ADOAtividade.FieldByName('BL').asString;
        ADOGrupo.FieldByName('SETOR').asString :=
          ADOAtividade.FieldByName('SETOR').asString;
        ADOGrupo.FieldByName('NUM_MOD').asString :=
          ADOAtividade.FieldByName('NUM_MOD').asString;
        ADOGrupo.FieldByName('CODSER').asString :=
          ADOAtividade.FieldByName('CODSER').asString;
        ADOGrupo.FieldByName('INICIO').asDateTime :=
          ADOAtividade.FieldByName('INICIO').asDateTime;

        ADOGrupo.FieldByName('DATAX').asDateTime :=
          ADOAtividade.FieldByName('DATAX').asDateTime;

        ADOGrupo.FieldByName('FIM').asDateTime :=
          ADOAtividade.FieldByName('FIM').asDateTime;;
        // será zero se for a primeira ocorrencia do grupo
        ADOGrupo.FieldByName('ULTIMOX').asDateTime := tultimox;

        INC(ocorrencia, 1);
        ADOGrupo.FieldByName('OCORRENCIA').asInteger := ocorrencia;
        ADOGrupo.Post;
        tultimox := ADOAtividade.FieldByName('FIM').asDateTime;
        ADOAtividade.next;
      end;
    end;
    ADOAtividade.filtered := false;

    // descobrir inicio do lote nas ocorrencias 1
    ADOGrupo.filter := 'OCORRENCIA = 1';
    ADOGrupo.sort := 'BL';
    ADOGrupo.filtered := true;
    while not ADOGrupo.eof do
    begin
      tfiltro := '(BL = ' + QuotedStr(ADOGrupo.FieldByName('BL').asString)
        + ') AND ';
      tfiltro := tfiltro + ' (INICIO <= #' + FormatDateTime('dd/mm/yyyy',
        ADOGrupo.FieldByName('FIM').asDateTime) + '#) ';
      ADOAtividade.filter := tfiltro;
      ADOAtividade.filtered := true;
      ADOAtividade.sort := 'INICIO';
      ADOAtividade.first;
      ADOGrupo.Edit;
      ADOGrupo.FieldByName('ULTIMOX').asDateTime :=
        ADOAtividade.FieldByName('INICIO').asDateTime - 1;
      ADOGrupo.Post;
      ADOGrupo.next;
    end;

    ADOGrupo.filtered := false;

    ADOGrupo.sort := 'BL,ocorrencia';
    ADOGrupo.first;

    ListaTrab := TStringList.Create;

    while not ADOGrupo.eof do
    begin
      tfiltro := '(BL = ' + QuotedStr(ADOGrupo.FieldByName('BL').asString)
        + ') AND ';
      tfiltro := tfiltro + ' (INICIO > #' + FormatDateTime('dd/mm/yyyy',
        ADOGrupo.FieldByName('ULTIMOX').asDateTime) + '#) ' + ' AND (FIM <= #' +
        FormatDateTime('dd/mm/yyyy', ADOGrupo.FieldByName('FIM')
        .asDateTime) + '#) ';

      ADOAtividade.filter := tfiltro;
      ADOAtividade.filtered := true;
      ADOGrupo.Edit;
      tinicio := MaxDateTime;
      ListaTrab.Clear;
      while (not ADOAtividade.eof) do
      begin
        if (ADOAtividade.FieldByName('HORAS_EFETIVA').asFloat > 0) then
        begin
          if (ListaTrab.IndexOf(ADOAtividade.FieldByName('TRAB').asString) = -1)
          then
          begin
            ListaTrab.Add(ADOAtividade.FieldByName('TRAB').asString);
            ADOGrupo.FieldByName('NTRAB').asInteger :=
              ADOGrupo.FieldByName('NTRAB').asInteger + 1;
          end;
        end;
        // ADOGrupo.FieldByName('DIARIAS').asFloat :=
        // ADOGrupo.FieldByName('DIARIAS').asFloat + ADOAtividade.FieldByName
        // ('DIARIAS').asFloat;
        // ADOGrupo.FieldByName('HORAS_EXTRA').asFloat :=
        // ADOGrupo.FieldByName('HORAS_EXTRA').asFloat + ADOAtividade.FieldByName
        // ('HORAS_EXTRA').asFloat;

        ADOGrupo.FieldByName('HORAS_EFETIVA').asFloat :=
          ADOGrupo.FieldByName('HORAS_EFETIVA').asFloat +
          ADOAtividade.FieldByName('HORAS_EFETIVA').asFloat;
        if tinicio > ADOAtividade.FieldByName('INICIO').asDateTime then
        begin
          tinicio := ADOAtividade.FieldByName('INICIO').asDateTime;
          tdataponto := ADOAtividade.FieldByName('DATA').asDateTime;
        end;

        ADOAtividade.Edit;
        ADOAtividade.FieldByName('ID_GRUPO').asInteger :=
          ADOGrupo.FieldByName('ID').asInteger;
        ADOAtividade.Post;

        ADOAtividade.next;
      end;
      if (tinicio <> MaxDateTime) then
      begin
        ADOGrupo.FieldByName('INICIO').asDateTime := tinicio;
        ADOGrupo.FieldByName('INIPONTO').asDateTime := tdataponto;
      end;

      ADOGrupo.Post;
      ADOGrupo.next;
    end;

    // determinar a primeira data da prox. ocorrencia
    ADOGrupo.filtered := false;

    ADOGrupo.sort := 'BL,OCORRENCIA DESC';
    ADOGrupo.first;

    while not ADOGrupo.eof do
    begin
      tbl := ADOGrupo.FieldByName('BL').asString;
      tinicio := MaxDateTime;
      while not ADOGrupo.eof and (tbl = ADOGrupo.FieldByName('BL').asString) do
      begin
        ADOGrupo.Edit;
        ADOGrupo.FieldByName('PROXIMOX').asDateTime := tinicio;
        ADOGrupo.Post;
        tinicio := ADOGrupo.FieldByName('INICIO').asDateTime;
        ADOGrupo.next;
      end;
    end;

  end;

const
  Dias_aMais = 6;
  SEMANAS_ANT = 30;

  function COnstruaLink(ADOGrupo, adoproduto: TADODataSet): Boolean;
  var
    tbl: string;
    tinicio, tfim, tultimox: Tdate;
    ocorrencia, num_id: integer;
    tfiltro: string;
    totcaixas, totefetiva, totextras, totdiarias: double;
    restoefetiva, maior: double;
    BMarkMaior: TBytes;
    tarea: double;
    ocorr: integer;
    limitedata: Tdate;
  begin

    dmadofinan.AtualQuery('AREAS');

    ADOGrupo.filtered := false;
    ADOGrupo.sort := 'BL,ocorrencia';
    ADOGrupo.first;
    tbl := '';
    tarea := 0;
    ocorr := 0;
    while not ADOGrupo.eof do
    begin

      if (tbl <> ADOGrupo.FieldByName('BL').asString) then
      begin
        tbl := ADOGrupo.FieldByName('BL').asString;
        dmadofinan.qrAreas.filter := 'QUA = ''' + tbl + '''';
        dmadofinan.qrAreas.filtered := true;
        tarea := ((dmadofinan.qrAreas.FieldByName('HA').asFloat * 10000) +
          (dmadofinan.qrAreas.FieldByName('AIR').asFloat * 100) +
          dmadofinan.qrAreas.FieldByName('CENT').asFloat) / 10000;
        ocorr := 0;
      end;
      INC(ocorr, 1);

      tfiltro := '(QUA = ' + QuotedStr(tbl) + ') AND ';

      limitedata := ADOGrupo.FieldByName('PROXIMOX').asDateTime - 1;

      if (ADOGrupo.FieldByName('FIM').asDateTime + 15) < limitedata then
        limitedata := ADOGrupo.FieldByName('FIM').asDateTime + 15;

      tfiltro := tfiltro + ' (DATAE >= #' + FormatDateTime('dd/mm/yyyy',
        ADOGrupo.FieldByName('INIPONTO').asDateTime) + '#) ' + ' AND (DATAE < #'
        + FormatDateTime('dd/mm/yyyy', limitedata) + '#) ';

      { tfiltro := tfiltro + ' (DATAE >= #' + FormatDateTime('dd/mm/yyyy',
        ADOGrupo.FieldByName('FIM').asDateTime) + '#) ' + ' AND (DATAE < #' +
        FormatDateTime('dd/mm/yyyy', ADOGrupo.FieldByName('PROXIMOX')
        .asDateTime) + '#)  ';
      }

      adoproduto.filter := tfiltro;
      adoproduto.filtered := true;

      adoproduto.sort := 'DATAE';
      totcaixas := 0;

      totefetiva :=  ADOGrupo.FieldByName('Horas_efetiva').asFloat;
      totdiarias := ADOGrupo.FieldByName('DIARIAS').asFloat;
      totextras := ADOGrupo.FieldByName('Horas_EXTRA').asFloat;

      if (adoproduto.RecordCount = 0) then // and
      // (ADOGrupo.FieldByName('OCORRENCIA').asInteger = 1) then
      begin
        if (ADOGrupo.FieldByName('OCORRENCIA').asInteger = 1) then
        begin
          ADOGrupo.Delete;
          ocorr := 0;
          continue;
        end;
        ADOGrupo.Edit;
        ADOGrupo.FieldByName('NO_CX').asString := 'X';
        ADOGrupo.FieldByName('OCORRENCIA').asInteger := ocorr;

        ADOGrupo.Post;
        ADOGrupo.next;
        continue;
      end;

      adoproduto.first;

      while (not adoproduto.eof) do
      begin
        if (adoproduto.FieldByName('ID_GRUPO').asInteger <> 0) then
        begin
          adoproduto.next;
          continue;
        end;
        adoproduto.Edit;
        adoproduto.FieldByName('ID_GRUPO').asInteger :=
          ADOGrupo.FieldByName('ID').asInteger;
        adoproduto.Post;
        totcaixas := totcaixas + adoproduto.FieldByName('NQUANT').asFloat;
        adoproduto.next;
      end;

      if (totcaixas <> 0) then
      begin
        ADOGrupo.Edit;
        ADOGrupo.FieldByName('TOTCAIXA').asFloat := totcaixas;
        ADOGrupo.FieldByName('PRODUTIV').asFloat :=
          ptRound(totefetiva / totcaixas, 3);
        if tarea <> 0 then
        begin
          ADOGrupo.FieldByName('AREA').asFloat := tarea;
          ADOGrupo.FieldByName('FATORAREA').asFloat :=
            ptRound((totcaixas / tarea), 4);
        end;
        ADOGrupo.FieldByName('OCORRENCIA').asInteger := ocorr;
        ADOGrupo.Post;

        BMarkMaior := nil;

        restoefetiva := totefetiva;

        maior := 0;
        adoproduto.first;
        while not adoproduto.eof do
        begin
          if (adoproduto.FieldByName('ID_GRUPO').asInteger <>
              ADOGrupo.FieldByName('ID').asInteger) then
          begin
             adoproduto.Next;
             Continue;
          end;
          adoproduto.Edit;
          adoproduto.FieldByName('HEFETIVAS').asFloat :=
            ptRound(totefetiva * (adoproduto.FieldByName('NQUANT').asFloat /
            totcaixas), 1);
          adoproduto.Post;
          if (maior < adoproduto.FieldByName('HEFETIVAS').asFloat) then
          begin
            maior := adoproduto.FieldByName('HEFETIVAS').asFloat;
            BMarkMaior := adoproduto.GetBookmark;
          end;
          restoefetiva := restoefetiva - adoproduto.FieldByName
            ('HEFETIVAS').asFloat;
          adoproduto.next;
        end;
        if (BMarkMaior <> nil) and (restoefetiva <> 0) then
        begin
          adoproduto.GotoBookmark(BMarkMaior);
          adoproduto.Edit;
          adoproduto.FieldByName('HEFETIVAS').asFloat :=
            adoproduto.FieldByName('HEFETIVAS').asFloat + restoefetiva;
          adoproduto.Post;
          if (adoproduto.FieldByName('HEFETIVAS').asFloat < 0) then
             tfiltro := '';

        end;
        adoproduto.first;
        while not adoproduto.eof do
        begin
        if (adoproduto.FieldByName('ID_GRUPO').asInteger <>
              ADOGrupo.FieldByName('ID').asInteger)  then
          begin
             adoproduto.Next;
             Continue;
          end;

          adoproduto.Edit;
          adoproduto.FieldByName('KGHORAS').asFloat :=
            ptRound((adoproduto.FieldByName('HEFETIVAS').asFloat /
            adoproduto.FieldByName('NQUANT').asFloat), 2);
          adoproduto.Post;
          adoproduto.next;
        end;

      end
      else
      begin
        totcaixas := 0;
        ADOGrupo.Edit;
        ADOGrupo.FieldByName('NO_CX').asString := 'X';
        ADOGrupo.FieldByName('OCORRENCIA').asInteger := ocorr;
        ADOGrupo.Post;
      end;

      ADOGrupo.next;
    end;

  end;

var
  i: integer;
  tret: Boolean;
  PegDados: Boolean;
  datastring, str, ttrab, str_longoperiodo: string;
  DiaCodigo: TDiaCodigoExt;
  bMark: TBytes;
  tfilter, tsort: string;
  inicio, fim: Tdate;
  adoGeralMov, AdoLink: TADODataSet;
  oProdconf: Tconfigura_adoTable;
  zoada: Boolean;
begin

//  zoada := false;
  oProdconf := Tconfigura_adoTable.Create;
  oProdconf.PegTable(oProdMov.oTable, 'PRODUTO');

  adoGeralMov := TADODataSet.Create(self);
  datastring := ' (num_mod = MODELO.NUM) AND ' + '(codser = ''  8'' OR ' +
    ' codser = ''117'' OR ' + ' codser = ''118'' OR ' +
    ' codser = ''119'') AND (MODELO.prod = ''  1'') AND (MODELO.DESCRI <> '''') ';

  // oPesquisa.Criterio['Geral'].dump;

  if (datastring <> '') then
    datastring := datastring + ' AND ';

  oProdMov.oTable.filtered := false;
  oProdMov.oTable.sort := 'DATAE';
  oProdMov.oTable.first;
  inicio := oProdMov.oTable.FieldByName('DATAE').asDateTime;

  oProdMov.oTable.LAST;
  fim := oProdMov.oTable.FieldByName('DATAE').asDateTime;

  str := ' (DATA >= CTOD(''' + FormatDateTime('mm/dd/yyyy',
    inicio - SEMANAS_ANT) + ''')) AND ' + ' (DATA <= CTOD(''' +
    FormatDateTime('mm/dd/yyyy', fim) + ''')) ORDER BY BL,DATA';

  datastring := datastring + str;
 // if not zoada then
 // begin
    adoGeralMov := DevolveQuery
      ('SElect  data, cltponto.setor, fazmov, trab, tipomov, num_mod, codser,' +
      ' quant, semana, noturno, valor, bl, ok, diaria, dia1, dia2, dia3, dia4, dia5, dia6, dia7, dta_ini,'
      + ' dta_fim  FROM CLTPONTO,modelo WHERE  (TIPOMOV = ' + QuotedStr('D') +
      ')  AND ' + datastring, dmadofinan.PATH_TRABALHO, '', adoGeralMov);

    adoGeralMov.first;
    ADOAtividade := TADODataSet.Create(self);

    ADOAtividade := ConstruaAdoAtividade(adoGeralMov, ADOAtividade);
    // alternativa
    while not adoGeralMov.eof do
    begin
      ADOAtividade.Insert;
      for i := 0 to adoGeralMov.FieldCount - 1 do
      begin
        if (ADOAtividade.FieldDefs.IndexOf(adoGeralMov.Fields[i].DisplayName)
          < 0) then
          continue;
        if (adoGeralMov.Fields[i].FieldKind = fkdata) then
        begin
          if (adoGeralMov.Fields[i].DataType = ftString) then
            ADOAtividade.FieldByName(adoGeralMov.Fields[i].DisplayName).asString
              := adoGeralMov.Fields[i].asString
          else
            ADOAtividade.FieldByName(adoGeralMov.Fields[i].DisplayName).Value :=
              adoGeralMov.Fields[i].Value;
        end;
      end;
      DiaCodigo := RetornePonto(adoGeralMov, ListaCodigo);
      if DiaCodigo.inicio <> 0 then
        ADOAtividade.FieldByName('INICIO').asDateTime := DiaCodigo.inicio;
      if DiaCodigo.fim <> 0 then
        ADOAtividade.FieldByName('FIM').asDateTime := DiaCodigo.fim;
      if ADOAtividade.FieldByName('OK').asString <> '' then
        ADOAtividade.FieldByName('DATAX').asDateTime :=
          ADOAtividade.FieldByName('FIM').asDateTime;
      ADOAtividade.FieldByName('DIARIAS').asFloat := DiaCodigo.Diarias;
      ADOAtividade.FieldByName('Horas_extra').asFloat := DiaCodigo.HorasFe +
        DiaCodigo.Horas50;
      ADOAtividade.FieldByName('Horas_Efetiva').asFloat :=
        DiaCodigo.Horas_Efetivas;
      ADOAtividade.Post;

      adoGeralMov.next;
    end;
    adoGeralMov.Destroy;

  {end
  else
  begin

    str := 'SELECT data, cltponto.setor, fazmov, trab, tipomov, num_mod, codser,'
      + '  bl, ok, ' +
      'iif(ok=''X'',iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,iif(dia5 <> '''',data+4,'
      + 'iif(dia4 <> '''',data+3,iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data)))))),ctod('''')) as DATAX,'
      + '(iif(dia1 <> '''',data,iif(dia2 <> '''',data+1,iif(dia3 <> '''',data+2,iif(dia4 <> '''',data+3,iif(dia5 <> '''',data+4,iif(dia6 <> '''',data+5,data+6))))))) as inicio,'
      + ' (iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,iif(dia5 <> '''',data+4,iif(dia4 <> '''',data+3,'
      + 'iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data))))))) as FIM, ' +
      ' round(iif(dia1<>'''', (Select HORAS from cltcodig where (dia1 = indcod)),0.0 ) + '
      + '     iif(dia2<>'''', (Select HORAS from cltcodig where (dia2 = indcod)),0.0 ) + '
      + '    iif(dia3<>'''',(Select HORAS from cltcodig where (dia3 = indcod)),0.0    ) + '
      + ' iif(dia4<>'''',(Select HORAS from cltcodig where (dia4 = indcod)),0.0    ) + '
      + '   iif(dia5<>'''',(Select HORAS from cltcodig where (dia5 = indcod)),0.0    ) +  '
      + '   iif(dia6<>'''',(Select HORAS from cltcodig where (dia6 = indcod)),0.0    ) + '
      + '   iif(dia7<>'''',(Select HORAS from cltcodig where (dia7 = indcod)),0.0    ),1 ) as Horas_EFETIVA , 0 as ID_GRUPO, '' '' as X_PT '
      + ' FROM   CLTPONTO,MODELO ' + ' where  ' + ' (num_mod = MODELO.NUM) AND '
      + '(codser = ''  8'' OR ' + ' codser = ''117'' OR ' +
      ' codser = ''118'' OR ' +
      ' codser = ''119'') AND (MODELO.prod = ''  1'') AND (MODELO.SC <> '''') and '
      + ' (iif(dia1 <> '''',data,iif(dia2 <> '''',data+1,iif(dia3 <> '''',data+2,iif(dia4 <> '''',data+3,iif(dia5 <> '''',data+4,iif(dia6 <> '''',data+5,data+6))))))) >= ctod('''
      + FormatDateTime('mm/dd/yyyy', inicio - SEMANAS_ANT) + ''')  and ' +
      ' (iif(dia7 <> '''',data+6,iif(dia6 <> '''',data+5,iif(dia5 <> '''',data+4,iif(dia4 <> '''',data+3,'
      + 'iif(dia3 <> '''',data+2,iif(dia2 <> '''',data+1,data))))))) ' +
      ' <= ctod(''' + FormatDateTime('mm/dd/yyyy', fim) + ''') ' + '   and' +
      '  (dia1<>'''' or dia2<>'''' or dia3<>'''' or dia4<>'''' or dia5<>'''' or dia6<> '''' or dia7<>'''') '
      + ' ORDER BY BL,INICIO';

    ADOAtividade := TADODataSet.Create(self);

    ADOAtividade := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      ADOAtividade);

  end;
   }
  ADOGrupo := TADODataSet.Create(self);

  ADOGrupo := ConstruaAdoGrupo(ADOGrupo);




  // Agrupe adoatividade pelo periodo que durou a transação

  COnstruaAgrupamento(ADOAtividade, ADOGrupo);

  COnstruaLink(ADOGrupo, oProdMov.oTable);

  // DadosLote_CustoMO(adoAtividadeGrupo, oProdMov.oTable);

  oProdconf.DevolveTable(oProdMov.oTable, 'PRODUTO');

  with oProdCltPonto do
  begin
    oTable := ADOGrupo;
    dsGrupo.DataSet := oTable;
  end;

  with oProdAtividade do
  begin
    oTable := ADOAtividade;
    dsAtividade.DataSet := oTable;
  end;



end;

procedure TProdutoRel.spMontaClick(Sender: TObject);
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



  // DataSource1.Dataset.Active := true;

end;

procedure TProdutoRel.sbLimpaFiltroClick(Sender: TObject);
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

procedure TProdutoRel.SetTipoRelatorio(lValue: Boolean);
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

end.
