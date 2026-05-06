unit Eventos_QualificaCacau;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, System.JSon, funcoes_obj,
  variants, ntableAdo,
  ADODB, criteriaclass, OleDB, funcoes_uti, Datasnap.Provider,
  Datasnap.DBClient,
  Data.DBXDataSnap//, IndyPeerImpl
  , Data.DBXCommon, Data.SqlExpr, DBXJSON,
  vcl.Mask, NumEdit,
  funcoes_server, class_configura_adotable,
  Eventos_SetGet_text, funcoes_check;

{
  // Protótipo de uma class
}

type

  TQualificaCacau = class(TComponent)
  private
    FForm: TForm;
    FFormPesq: TForm;
    safra_ant, produto_ant: string;
    FCbSafra, FCbProdutos, FCbTipoProd: TComboBox;

    FRgEstagio, FRgDestinos: TRadioGroup;
    // function GetCbProduto(): TComboBox;
    function GetIndexEstagio(): integer;
    function GetIndexDestinos(): integer;
    // function GetTipoRelatorio(): Boolean;
    // procedure SetTipoRelatorio(lValue: Boolean);
  public
    // datasources

    // conversao : double;
    ListaEvento: TStrings;

    DsProdLote: TDataSource;
    dsFerGeral: TDataSource;
    dsFerDados: TDataSource;
    // dsFruta: TDataSource;
    // adodataset
    ADOProdLote: TADODataSet;
    ADOFerGeral: TADODataSet;
    ADOFerDados: TADODataSet;
    // qrTRIAG_MOV: TADODataSet;

    // ADOFruta: TADODataSet;
    // adofiltro
    oProdLote, oFerGeral, oFerDados: TAdoFiltroEspecial;

    oPesquisa: TPesquisa;

    ListaLote: TStrings;
    inicio: TDateTime;
    Lig_mensagem: Boolean;
    ferdados_UltimaData: TDateTime;
    ferdados_UltimaHora: double;

    dbcbTipoProdLote, dbcbTipoProdLote_edita, dbcbTipoProd: TDbCombobox;

    constructor Create(AOwner: TComponent; oFormPesq, oForm: TForm;
      cbSafra, cbProduto, cbTipoProduto: TComboBox;
      RgEstagio, rgDestinos: TRadioGroup);
    destructor Destroy; override;

    procedure ProdMovBeforePost(DataSet: TDataSet);
    procedure ProdMovAfterPost(DataSet: TDataSet);
    procedure ProdMovBeforeDelete(DataSet: TDataSet);

    procedure FerDadosNewRecord(DataSet: TDataSet);
    procedure FerGeralNewRecord(DataSet: TDataSet);

    procedure EventoGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

    procedure EventoSetText(Sender: TField; const Text: String);

    procedure TimeData_Get(Sender: TField; var Text: String;
      DisplayText: Boolean);
    procedure TimeData_Set(Sender: TField; const Text: String);
    procedure TimeData_Valide(Sender: TField);

    function PegDataHora(DataSet: TDataSet): TDateTime;

    procedure FiltroMestre;
    procedure FiltroProdMov(DataSet: TDataSet);
    procedure FiltroDetalheFerdados(DataSet: TDataSet);

    procedure MonteGrids;

    Procedure Preencha_ComboProdutos(cbProdutos: TComboBox);
    Procedure Preencha_ComboTipoProd(cbTipoProd: TComboBox);
    procedure Preencha_CompoSafra(cbSafra: TComboBox);

    procedure spMontaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);

    procedure Consulte;

    property IndexEstagio: integer read GetIndexEstagio;
    property IndexDestinos: integer read GetIndexDestinos;

    procedure FerDadosGuardeDataAnterior;

    procedure Valide_DataCocho(Sender: TField);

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

  TObjEvento = Class(TObject)
    evento: string;
    Descr: string;
  End;

const
  CACAU_ = '  1';

  _NOVOID = 'ID_LOTE';

implementation

uses u_dmadofinan,frastrealote;
{ TQualificaCacau }

constructor TQualificaCacau.Create(AOwner: TComponent; oFormPesq, oForm: TForm;
  cbSafra, cbProduto, cbTipoProduto: TComboBox;
  RgEstagio, rgDestinos: TRadioGroup);
var

  oObj: TObjDoc;
  i: integer;
  ano: integer;
  otipo: TobjTipoProd;
  oevento: TObjEvento;
begin
  inherited Create(AOwner);

  ListaEvento := TStringList.Create;
  ListaEvento.Clear;
  oevento := TObjEvento.Create;
  oevento.evento := ' ';
  oevento.Descr := '          ';
  ListaEvento.AddObject(oevento.Descr, oevento);
  oevento := TObjEvento.Create;
  oevento.evento := 'X';
  oevento.Descr := 'Vira      ';
  ListaEvento.AddObject(oevento.Descr, oevento);
  oevento := TObjEvento.Create;
  oevento.evento := 'S';
  oevento.Descr := 'Substancia';
  ListaEvento.AddObject(oevento.Descr, oevento);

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

  // dbcbcompobs de edição

  DsProdLote := TDataSource.Create(self);

  dsFerGeral := TDataSource.Create(self);
  dsFerDados := TDataSource.Create(self);
  // adodataset
  ADOProdLote := TADODataSet.Create(self);
  ADOFerGeral := TADODataSet.Create(self);
  ADOFerDados := TADODataSet.Create(self);

  // qrTRIAG_MOV := DevolveQuery('Select *  from Triag_MOV where id = null',
  // dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV);

  ADOProdLote := DevolveQuery('Select *  from Lote where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdLote);

  ADOFerGeral := DevolveQuery('Select *  from FerGeral where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOFerGeral);

  ADOFerDados := DevolveQuery('Select * from FerDados where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOFerDados);

  { ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    ADOFruta := DevolveQuery('Select * from FrutaDlt where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOFruta);

    ADOFRUTA.FindField('CODPROD').onGetText := TGetSet.ProdutoDescGetText;



    oParceria := TdadosParceiro.Create();
  }
  Lig_mensagem := true;

  ListaLote := TStringList.Create;

  oProdLote := TAdoFiltroEspecial.Create(self);

  oFerGeral := TAdoFiltroEspecial.Create(self);

  oFerDados := TAdoFiltroEspecial.Create(self);

  // oProdFruta := TAdoFiltroEspecial.Create(self);

  with oProdLote do
  begin
    oTable := ADOProdLote;
    oTable.Name := 'TABPRODLOTE';
    DsProdLote.DataSet := oTable;
    // oTable.OnNewRecord := ProdLoteonNewRecord;
    // oTable.BeforePost := ProdLoteBeforePost;
    // oTable.BeforeDelete := ProdLoteBeforeDelete;
  end;

  with oFerGeral do
  begin
    oTable := ADOFerGeral;
    oTable.Name := 'TABFERGERAL';

    dsFerGeral.DataSet := oTable;
    oTable.BeforePost := ProdMovBeforePost;
    // tblProdMovBeforePost;
    // oTable.AfterPost := ProdMovAfterPost;
    oTable.BeforeDelete := ProdMovBeforeDelete;
     oTable.OnNewRecord := FerGeralNewRecord;
    // oTable.AfterDelete := ProdMovAfterDelete;
    // oTable.BeforeCancel := ProdMovBeforeCancel;
    // oTable.AfterCancel := ProdMovAfterCancel;
  end;

  with oFerDados do
  begin
    oTable := ADOFerDados;
    oTable.Name := 'TABFERDADOS';

    oTable.BeforePost := ProdMovBeforePost;
    oTable.AfterPost := ProdMovAfterPost;
    oTable.BeforeDelete := ProdMovBeforeDelete;
    oTable.OnNewRecord := FerDadosNewRecord;
    // ProdMovAfterPost;
    // oTable.BeforeCancel := ProdMovBeforeCancel;
    // oTable.AfterCancel := ProdMovAfterCancel;
    // oTable.AfterDelete := ProdMovAfterDelete;
    oTable.FindField('EVENTO').onSetText := EventoSetText;
    oTable.FindField('EVENTO').onGetText := EventoGetText;
    dsFerDados.DataSet := oTable;
    { with oTable do
      begin
      with FieldByName('SETOR') as TStringField do
      EditMask := '99;1; ';
      with FieldByName('QUANT') as TBCDField do
      begin
      EditFormat := '####,##0.00';
      DisplayFormat := '####,##0.00';
      end;
      end;
    }
  end;

  oPesquisa := TPesquisa.Create(self);
  oPesquisa.parent := FFormPesq;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;

end;

destructor TQualificaCacau.Destroy;
begin
  ListaLote.Destroy;
  ListaEvento.Destroy;
  if (oPesquisa <> nil) then
    oPesquisa.Destroy;
  oProdLote.Destroy;
  oFerGeral.Destroy;
  oFerDados.Destroy;
  inherited;
end;

procedure TQualificaCacau.ProdMovBeforePost(DataSet: TDataSet);
var
  i: integer;
  nometabela: string;
  oexclua: TStrings;
  total: double;
  divisor: integer;

begin

  if (uppercase(Name) = 'TABFERDADOS') then
  begin
    if ((DataSet.FieldbyName('SUPERFICIE').AsFloat = 0) or
      (DataSet.FieldbyName('MEIO').AsFloat = 0)) then
    begin
      ShowMessage('Temperatura Superficie ou Meio = 0!!Preencha');
      abort;
    end;
  end;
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
      FieldbyName('LOTE').asString := oProdLote.oTable.FieldbyName
        ('LOTE').asString;
      FieldbyName('SETOR').asString := oProdLote.oTable.FieldbyName
        ('SETOR').asString;

      FieldbyName('SAFRA').asString := oProdLote.oTable.FieldbyName
        ('SAFRA').asString;
      FieldbyName('PROD').asString := oProdLote.oTable.FieldbyName
        ('PROD').asString;
    end;
    if (uppercase(Name) = 'TABFERGERAL') then
    begin
      nometabela := 'FERGERAL';
      FieldbyName('ID_LOTE').asInteger := oProdLote.oTable.FieldbyName(_NOVOID)
        .asInteger; // entrega
    end
    else if (uppercase(Name) = 'TABFERDADOS') then
    begin
      nometabela := 'FERDADOS';
      FieldbyName('ID_LOTE').asInteger := oProdLote.oTable.FieldbyName(_NOVOID)
        .asInteger; // entrega

      total := 0;
      divisor := 0;
      if (FieldbyName('SUP1').AsFloat <> 0) then
      begin
        total := total + FieldbyName('SUP1').AsFloat;
        divisor := divisor + 1;
      end;
      if (FieldbyName('SUP2').AsFloat <> 0) then
      begin
        total := total + FieldbyName('SUP2').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('SUP3').AsFloat <> 0) then
      begin
        total := total + FieldbyName('SUP3').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('SUP4').AsFloat <> 0) then
      begin
        total := total + FieldbyName('SUP4').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('SUP5').AsFloat <> 0) then
      begin
        total := total + FieldbyName('SUP5').AsFloat;
        inc(divisor, 1);
      end;

      if divisor > 0 then

        FieldbyName('SUPERFICIE').AsFloat := ptRound((total / divisor), 1)
      else
        FieldbyName('SUPERFICIE').AsFloat := 0;

      total := 0;
      divisor := 0;
      if (FieldbyName('MEIO1').AsFloat <> 0) then
      begin
        total := total + FieldbyName('MEIO1').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('MEIO2').AsFloat <> 0) then
      begin
        total := total + FieldbyName('MEIO2').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('MEIO3').AsFloat <> 0) then
      begin
        total := total + FieldbyName('MEIO3').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('MEIO4').AsFloat <> 0) then
      begin
        total := total + FieldbyName('MEIO4').AsFloat;
        inc(divisor, 1);
      end;
      if (FieldbyName('MEIO5').AsFloat <> 0) then
      begin
        total := total + FieldbyName('MEIO5').AsFloat;
        inc(divisor, 1);
      end;
      if divisor > 0 then
        FieldbyName('MEIO').AsFloat := ptRound((total / divisor), 1)
      else
        FieldbyName('MEIO').AsFloat := 0;

      FieldbyName('MEDIA').AsFloat :=
        ptRound(((FieldbyName('SUPERFICIE').AsFloat + FieldbyName('MEIO')
        .AsFloat) / 2), 2);

      // if State in [dsInsert]
      FieldbyName('DTA_COCHO').asDateTime := oFerGeral.oTable.FieldbyName
        ('DTA_COCHO').asDateTime;

    end;

  end;

  if nometabela <> '' then
  begin
    if (nometabela = 'FERGERAL') then
    begin
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
    end
    else

      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
  end;

end;

procedure TQualificaCacau.ProdMovAfterPost(DataSet: TDataSet);
var
  oconf_tabela: Tconfigura_adoTable;
begin
  if (uppercase(DataSet.Name) = 'TABFERDADOS') then
  begin
    FerDadosGuardeDataAnterior;
  end
  else if (uppercase(DataSet.Name) = 'FERGERAL') then
  begin
    // if True then

  end;

end;

{
  var
  oTrig_conf_tabela: Tconfigura_adoTable;
  oAltere :TAltereLote;
  begin

  oTrig_conf_tabela := Tconfigura_adoTable.Create();
  oTrig_conf_tabela.PegTable(oMestre.otable, 'TRIAG_MOV');
  oTrig_conf_tabela.DevolveTable(oMestre.otable, 'TRIAG_MOV');
}

procedure TQualificaCacau.ProdMovBeforeDelete(DataSet: TDataSet);
var
  tid: string;
  nometabela: string;
begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    DataSet.Cancel;
    abort;
  end;
  if (DataSet.Name = 'TABFERGERAL') then
  begin
    if oFerDados.oTable.RecordCount > 0 then
    begin
      ShowMessage('Exclua Primeiro os Dados do Detalhe');
      DataSet.Cancel;
      abort;
      exit;
    end;
    nometabela := 'FERGERAL';
  end
  else if (DataSet.Name = 'TABFERDADOS') then
  begin
    nometabela := 'FERDADOS';
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
end;

procedure TQualificaCacau.Preencha_ComboProdutos(cbProdutos: TComboBox);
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
      oProd.cod := FieldbyName('COD').asString;
      oProd.Natura := FieldbyName('NATURA').asString;
      oProd.Unid_bene := FieldbyName('Unid_Bene').asString;
      oProd.Conversao := FieldbyName('Conversao').AsFloat;
      oProd.Parceria := FieldbyName('Parceria').AsFloat;
      oProd.Reinvest := FieldbyName('Reinvest').AsFloat;
      cbProdutos.Items.AddObject(FieldbyName('DESCRI').asString, oProd);
      next;
    end;
    first;
  end;
  if cbProdutos.Items.Count > 0 then
    cbProdutos.ItemIndex := 0;

end;

procedure TQualificaCacau.Preencha_ComboTipoProd(cbTipoProd: TComboBox);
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
      otipo.cod := FieldbyName('COD').asInteger;
      dbcbTipoProd.Items.AddObject(FieldbyName('DESCRICAO').asString, otipo);
      if (FieldbyName('COD').asInteger = 0) or
        (FieldbyName('COD').asInteger = 11) or
        (FieldbyName('COD').asInteger = 1) or (FieldbyName('COD').asInteger = 21)
      then
      begin
        dbcbTipoProdLote.Items.AddObject(FieldbyName('DESCRICAO')
          .asString, otipo);
        dbcbTipoProdLote_edita.Items.AddObject(FieldbyName('DESCRICAO')
          .asString, otipo);
        cbTipoProd.Items.AddObject(FieldbyName('DESCRICAO').asString, otipo);
      end;
      next;
    end;
    first;
    // active := false;
  end;

  if cbTipoProd.Items.Count > 0 then
    cbTipoProd.ItemIndex := 0;

end;

procedure TQualificaCacau.Preencha_CompoSafra(cbSafra: TComboBox);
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

/// pega geral


procedure TQualificaCacau.FiltroMestre;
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

  ListaLote.Clear;
  with oProdLote do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.total[i] := 0;
  end;

  strprodsafra := ' (SAFRA = ''' + FCbSafra.Items[FCbSafra.ItemIndex] + ''') ' +
    ' AND (PROD = ' + QuotedStr(CACAU_) + ')';

  if (safra_ant <> FCbSafra.Items[FCbSafra.ItemIndex]) then
  begin

    produto_ant := CACAU_;
    // TobjProd(FCbProdutos.Items.Objects
    // [FCbProdutos.ItemIndex]).cod;
    safra_ant := FCbSafra.Items[FCbSafra.ItemIndex];

    oFerGeral.oTable := DevolveQuery('SELECT * FROM FERGERAL WHERE ' +
      strprodsafra + ' ORDER BY SAFRA,SETOR,LOTE', dmadofinan.PATH_TRABALHO, '',
      oFerGeral.oTable);

    oFerDados.oTable := DevolveQuery('SELECT * FROM FERDADOS WHERE ' +
      strprodsafra + ' ORDER BY ID_LOTE,ID_GERAL,DATA,HORA',
      dmadofinan.PATH_TRABALHO, '', oFerDados.oTable);

    str := 'SELECT * FROM LOTE WHERE ' + // datastring +
      '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
      '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra +
      ' ORDER BY  SETOR,PROD,SAFRA,LOTE';

    oProdLote.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
      oProdLote.oTable);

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

  with oProdLote.oTable do
  begin
    first;
    while not(eof = true) do
    begin
      oListaReg := TRegProd.Create;
      oListaReg.transp := FieldbyName('TRANSP').asDateTime;
      oListaReg.apronte := FieldbyName('APRONTE').asDateTime;
      oListaReg.Benef := FieldbyName('BENEF').AsFloat;
      oListaReg.Natura := FieldbyName('Natura').AsFloat;
      oListaReg.mudou := false;

      ListaLote.AddObject(FieldbyName('PROD').asString + FieldbyName('SAFRA')
        .asString + FieldbyName('LOTE').asString + FieldbyName('SETOR')
        .asString, oListaReg);
      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            if (uppercase(oProdLote.Campos.Strings[i]) <> 'CONVERSA') then
              Campos.total[i] := Campos.total[i] +
                FieldbyName(Campos.Strings[i]).AsFloat;
        end;
      if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao
        <> 0) then
      begin
        if (FieldbyName('BENEF').AsFloat <> 0) then
          natura_ja_benef := natura_ja_benef + FieldbyName('NATURA').AsFloat;

      end;

      next;
    end;
  end;

  with oProdLote do
  begin
    // total especial para conversao
    if (TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Conversao
      <> 0) then
      if (Campos.total[Campos.IndexOf('BENEF')] <> 0) and (natura_ja_benef <> 0)
      then
        Campos.total[Campos.IndexOf('CONVERSA')] :=
          Campos.total[Campos.IndexOf('BENEF')] / natura_ja_benef;
    oTable.EnableControls;
    oTable.first;
  end;

  // end;
end;

procedure TQualificaCacau.FiltroProdMov(DataSet: TDataSet);
var
  datastring, str: string;
  // oexclua : TStrings;
begin

  if DataSet.State in [dsInsert] then
    exit;

  oFerGeral.oTable.AfterScroll := nil;

  str := '( ID_LOTE = ' + inttostr(DataSet.FieldbyName(_NOVOID)
    .asInteger) + ' ) ';

  oFerGeral.oTable.filter := datastring + str;

  oFerGeral.oTable.filtered := true;

  oFerGeral.oTable.AfterScroll := FiltroDetalheFerdados;

  with oFerGeral do
  begin
    oTable.first;
    if not oTable.ControlsDisabled then
      ColocaTotal;
    oTable.EnableControls;
  end;

end;


procedure TQualificaCacau.FiltroDetalheFerdados(DataSet: TDataSet);
var
  datastring, str: string;
  // oexclua : TStrings;
begin

  if DataSet.State in [dsInsert] then
    exit;

  str := '( ID_LOTE = ' + inttostr(oFerGeral.oTable.FieldbyName('ID_LOTE')
    .asInteger) + ' ) ';


  oFerDados.oTable.filter :=  str + ' and (id_geral = ' +
    inttostr(oFerGeral.oTable.FieldbyName('ID_COCHO').asInteger) + ')';

  oFerDados.oTable.filtered := true;
  oFerDados.oTable.sort := 'DATA,HORA';

  with oFerDados do
  begin
    oTable.first;
    if not oTable.ControlsDisabled then
      ColocaTotal;
    oTable.EnableControls;
  end;
  (FForm as TFrmRastreaLote).AtiveGrafico;

end;




procedure TQualificaCacau.MonteGrids;
var
  campo: TField;
  i: integer;
begin
  with oProdLote do
  begin
    with oTable do
    begin
      with FieldbyName('NATURA') as TBCDField do
      begin
        EditFormat := '###,##0.00';
        DisplayFormat := '###,##0.00';
      end;

      with FieldbyName('BENEF') as TBCDField do
      begin
        EditFormat := '###,##0.00';
        DisplayFormat := '###,##0.00';
      end;
      with FieldbyName('CONVERSA') as TBCDField do
      begin
        EditFormat := '###0.00';
        DisplayFormat := '###0.00';
      end;

      oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
      oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    end;

    Campos.Clear;

    Campos.AddValores('SETOR', 'Setor', 4, false, 0);

    Campos.AddValores('SAFRA', 'Safra', 5, false, 0);

    Campos.AddValores('LOTE', 'Lote', 4, false, 0);

    Campos.AddValores('TIPOPROD', 'Tp Prod.', 10, false, 0);
    Campos.AddValores('TRANSP', 'Dta Colheita', 10, false, 0);

    Campos.AddValores('NATURA',
      TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Natura,
      8, true, 0);
    Campos.AddValores('APRONTE', 'Dta Apronte', 10, false, 0);

    Campos.AddValores('BENEF',
      TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Unid_bene, 9,
      true, 0); // 999.999,99

    Campos.AddValores('Conversa',
      trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex]).Unid_bene)
      + '/' + trim(TobjProd(FCbProdutos.Items.Objects[FCbProdutos.ItemIndex])
      .Natura), 6, true, 0); // 9999.999
    // Campos.AddValores('U_BENEF', 'U', 1, false, 0);

    // Campos.AddValores('DTA_ENT', 'Deposito', 9, false, 0);
    // Campos.AddValores('KG_ENT', 'Deposito', 9, true, 0);

    { Campos.AddValores('DTA_APROVE', 'Aprove', 9, false, 0);
      Campos.AddValores('APROVE', 'Aprove', 9, true, 0);
      Campos.AddValores('DESAPROVE', 'DesAprove', 9, true, 0);
      // Campos.AddValores('DTA_BULK', 'Dta_Bulk', 9, false, 0);

      Campos.AddValores('DTA_CATAG', 'Catag', 10, false, 0);
      Campos.AddValores('BOM', 'Padrão', 8, true, 0);
      Campos.AddValores('PEQ', 'A.Peq.', 8, true, 0);
      Campos.AddValores('PO', 'Pó ', 8, true, 0);
    }
  end;

  with oFerGeral do
  begin

    //

    with oTable.FieldbyName('ALT_MASS') as TBCDField do
    begin
      EditFormat := '##0.00';
      DisplayFormat := '##0.00';
    end;

    with oTable.FieldbyName('TEM_AMB') as TBCDField do
    begin
      EditFormat := '##0.00';
      DisplayFormat := '##0.00';
    end;

    Campos.Clear;

    Campos.AddValores('ID_COCHO', 'Cocho N.', 8, false, 0);

    Campos.AddValores('DTA_COCHO', 'Data Cocho', 12, false, 0);

    Campos.AddValores('ALT_MASS', 'Alt.Massa(cm)', 15, false, 0); //

    Campos.AddValores('TEM_AMB', 'Temperatura(C)', 15, false, 0); //

  end;

  with oFerDados do

  begin
    oTable.FindField('EVENTO').onSetText := EventoSetText;
    oTable.FindField('EVENTO').onGetText := EventoGetText;

    Campos.Clear;

    Campos.AddValores('DATA', 'Data', 10, false, 0);
    Campos.AddValores('HORA', 'Hora', 8, false, 0);
    Campos.AddValores('EVENTO', 'Evento', 12, false, 0);

    Campos.AddValores('SUPERFICIE', 'Superficie', 8, false, 0); //

    Campos.AddValores('MEIO', ' Meio', 8, false, 0); //

    Campos.AddValores('MEDIA', ' Media', 8, false, 0); //

    Campos.AddValores('SUP1', 'super_1', 8, false, 0); //
    Campos.AddValores('SUP2', 'super_2', 8, false, 0); //
    Campos.AddValores('SUP3', 'super_3', 8, false, 0); //
    Campos.AddValores('SUP4', 'super_4', 8, false, 0); //
    Campos.AddValores('SUP5', '<centro>', 8, false, 0); //

    Campos.AddValores('MEIO1', 'meio_1', 8, false, 0); //
    Campos.AddValores('MEIO2', 'meio_2', 8, false, 0); //
    Campos.AddValores('MEIO3', 'meio_3', 8, false, 0); //
    Campos.AddValores('MEIO4', 'meio_4', 8, false, 0); //
    Campos.AddValores('MEIO5', '<centro>', 8, false, 0); //

  end;
end;

procedure TQualificaCacau.EventoGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  i: integer;
  evento: string;
begin
  evento := (Sender as TStringField).value;
  Text := '????';
  for i := 0 to ListaEvento.Count - 1 do
  begin
    if trim(TObjEvento(ListaEvento.Objects[i]).evento) = trim(evento) then
    begin
      Text := TObjEvento(ListaEvento.Objects[i]).Descr;
      break;
    end;
  end;

end;

procedure TQualificaCacau.EventoSetText(Sender: TField; const Text: String);
var
  i: integer;
  evento: string;

begin
  evento := Text;
  for i := 0 to ListaEvento.Count - 1 do
  begin
    if uppercase(trim(TObjEvento(ListaEvento.Objects[i]).Descr))
      = uppercase(trim(Text)) then
    begin
      evento := TObjEvento(ListaEvento.Objects[i]).evento;
      break;
    end;
  end;

  (Sender as TStringField).value := evento;

end;

procedure TQualificaCacau.Consulte;
var
  velhoCursor: TCursor;
begin

  FCbProdutos.ItemIndex := 0;
  try
    velhoCursor := Screen.Cursor;

    Screen.Cursor := crHourGlass;

    oProdLote.oTable.DisableControls;
    oFerGeral.oTable.DisableControls;
    oFerDados.oTable.DisableControls;

    oProdLote.oTable.AfterScroll := nil;
    oFerGeral.oTable.AfterScroll := nil;
    MonteGrids;

    FiltroMestre;

    oProdLote.oTable.AfterScroll := FiltroProdMov;
    oFerGeral.oTable.AfterScroll := FiltroDetalheFerdados;
    oProdLote.oTable.first;

    oProdLote.oTable.EnableControls;
    oFerGeral.oTable.EnableControls;
    oFerDados.oTable.EnableControls;
    // dsProdMov.DataSet := oProdMov.oTable;

  finally
    Screen.Cursor := velhoCursor;
  end;

end;

procedure TQualificaCacau.FerDadosGuardeDataAnterior;
var
  bMark: Tbytes;

begin
  if (oFerDados.oTable.RecordCount = 0) then
  begin
    ferdados_UltimaData := oFerGeral.oTable.FieldbyName('DTA_COCHO').asDateTime;
    ferdados_UltimaHora := 0;
  end
  else
  begin
    bMark := oFerDados.oTable.GetBookmark;
    oFerDados.oTable.DisableControls;
    oFerDados.oTable.Last;
    ferdados_UltimaData := oFerDados.oTable.FieldbyName('DATA').asDateTime;
    ferdados_UltimaHora := oFerDados.oTable.FieldbyName('HORA').AsFloat;;

    oFerDados.oTable.GotoBookmark(bMark);
    oFerDados.oTable.EnableControls;
  end;

end;

procedure TQualificaCacau.FerDadosNewRecord(DataSet: TDataSet);
begin
  //

  if (trunc(int(ferdados_UltimaHora)) > 12) then
  begin
    DataSet.FieldbyName('DATA').asDateTime := ferdados_UltimaData + 1;
    DataSet.FieldbyName('HORA').AsFloat := 7;
  end
  else
  begin
    DataSet.FieldbyName('DATA').asDateTime := ferdados_UltimaData;
    DataSet.FieldbyName('HORA').AsFloat := 14;
  end;
  DataSet.FieldbyName('ID_GERAL').asInteger := oFerGeral.oTable.FieldbyName
    ('ID_COCHO').asInteger;

end;

procedure TQualificaCacau.FerGeralNewRecord(DataSet: TDataSet);
var
  oQuery: TADODataSet;
  str: String;
  id_cocho: integer;
begin
  oQuery := TADODataSet.Create(self);
  str := 'SELECT MAX(ID_COCHO) as maxcocho FROM FERGERAL WHERE ID_LOTE = ' +
    oProdLote.oTable.FieldbyName('ID_LOTE').asString;
  oQuery := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '', oQuery);
  id_cocho := 0;
  if oQuery.RecordCount > 0 then
    id_cocho := oQuery.FieldbyName('maxcocho').asInteger;
  id_cocho := id_cocho + 1;
  DataSet.FieldbyName('ID_COCHO').asInteger := id_cocho;

end;

procedure TQualificaCacau.spMontaClick(Sender: TObject);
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

procedure TQualificaCacau.TimeData_Get(Sender: TField; var Text: String;
  DisplayText: Boolean);
var
  hora, minuto: integer;
begin
  { if (Sender as TDateTimeField).Value <> strtodate('30/12/1899') then

    Text := FormatDateTime('hh:nn', Sender.Value)
    else
    Text := ''; }

  // if (Sender as TBCDField).Value <> 0 then
  // begin
  hora := trunc(int((Sender as TBCDField).value));
  minuto := trunc(Frac((Sender as TBCDField).value) * 100);
  Text := CompleteZero(inttostr(hora), 2) + ':' +
    CompleteZero(inttostr(minuto), 2)

  // end

  // else
  // Text := '';

end;

function TQualificaCacau.PegDataHora(DataSet: TDataSet): TDateTime;
var
  hora, Min: word;
  newtime, novodata: TDateTime;
begin
  novodata := DataSet.FieldbyName('DATA').asDateTime;
  hora := trunc(int(DataSet.FieldbyName('HORA').AsFloat));
  Min := trunc(Frac(DataSet.FieldbyName('HORA').AsFloat) * 100);
  newtime := encodeTime(hora, Min, 0, 0);
  Replacetime(novodata, newtime);
  result := novodata;
end;

procedure TQualificaCacau.TimeData_Set(Sender: TField; const Text: String);
{ var
  ofielddata : TField;
  Hora,Min,Sec,MSec:Word;
  newtime, novodata : TdateTime;
  begin
  MSec := 0;
  sec := 0;

  ofielddata :=(Sender as TField).DataSet.FieldByName('DATA');
  novodata :=  ofielddata.Value;
  hora := 0;
  min := 0;
  try
  hora := strtoint(copy(Text,1,2));
  min := strtoint(copy(Text,3,2));
  except

  end;
  newtime := encodeTime(Hora,Min,Sec,Msec);
  Replacetime(novodata,newtime);
  // (Sender as TDateTimeField).Value
  (Sender as TDateTimeField).Value := novodata;
}
var
  numero: double;
  hora, Min: integer;
begin
  hora := 0;
  Min := 0;
  try
    hora := strtoint(copy(Text, 1, 2));
    Min := strtoint(copy(Text, 3, 2));
  except

  end;
  numero := hora + (Min / 100);
  // (Sender as TDateTimeField).Value
  (Sender as TBCDField).value := numero;

end;

procedure TQualificaCacau.TimeData_Valide(Sender: TField);
var
  hora, Min: integer;
begin
  hora := trunc(int((Sender as TBCDField).value));
  Min := trunc(Frac((Sender as TBCDField).value) * 100);

  if (hora > 23) or (hora < 0) or (Min < 0) or (Min > 59) then
    raise ERangeError.CreateFmt('Hora Invalida', []);

end;

procedure TQualificaCacau.Valide_DataCocho(Sender: TField);
begin

end;

procedure TQualificaCacau.sbLimpaFiltroClick(Sender: TObject);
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

function TQualificaCacau.GetIndexEstagio: integer;
begin
  if (FFormPesq <> nil) and (FRgEstagio <> nil) then
  begin
    result := FRgEstagio.ItemIndex;
  end
  else
    result := -1;

end;

function TQualificaCacau.GetIndexDestinos: integer;
begin
  if (FFormPesq <> nil) and (FRgDestinos <> nil) then
  begin
    result := FRgDestinos.ItemIndex;
  end
  else
    result := -1;

end;

end.
