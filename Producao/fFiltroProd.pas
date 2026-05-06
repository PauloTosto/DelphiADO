unit fFiltroProd;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  DBCtrls, NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Db, DBGrids, funcoes_obj,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  funcoes_trab_cliente, ADODB, funcoes_server, NTableAdo,
  ComCtrls, DBXJSON, funcoes_uti, funcoes_parceria, System.JSON,
  Eventos_SetGet_text;
// funcoes,funcoes_aux,

type
  TfrmFiltroProd = class(TForm)
    Panel1: TPanel;
    spMonta: TSpeedButton;
    sbLimpaFiltro: TSpeedButton;
    sbSaida: TSpeedButton;
    sbConsulta: TSpeedButton;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    CBValor: TComboBox;
    EDValor: TEditNum;
    cbTransferencia: TComboBox;
    MaskEdit4: TMaskEdit;
    DsProdLote: TDataSource;
    dsProdMov: TDataSource;
    CbProdutos: TComboBox;
    Label1: TLabel;
    dsProdRec: TDataSource;
    Label3: TLabel;
    CbSafra: TComboBox;
    MaskEdit5: TMaskEdit;
    periodo1: TDateTimePicker;
    Periodo2: TDateTimePicker;
    cbIndica: TComboBox;
    ADOProdLote: TADODataSet;
    ADOProdMov: TADODataSet;
    ADOProdRec: TADODataSet;
    Label2: TLabel;
    cbTipoProd: TComboBox;
    procedure FormCreate(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

    procedure MonteGrids;

    procedure tblAssocCalcFields(DataSet: TDataSet);
    // procedure tblProdMovCalcFields(DataSet: TDataSet);

    procedure tblProdMovBeforePost(DataSet: TDataSet);
    procedure tblProdMovAfterPost(DataSet: TDataSet);
    procedure tblProdMovBeforeDelete(DataSet: TDataSet);
    procedure tblProdMovAfterDelete(DataSet: TDataSet);
    procedure tblProdMovBeforeCancel(DataSet: TDataSet);
    procedure tblProdMovAfterCancel(DataSet: TDataSet);

    procedure tblProdLoteBeforeDelete(DataSet: TDataSet);

    procedure tblProdLoteBeforePost(DataSet: TDataSet);
    procedure tblProdLoteonNewRecord(DataSet: TDataSet);

    procedure RateieNatura(DataSet: TDataSet);
    procedure RateieLote(DataSet: TDataSet);

    // function AdoEditeArray(diretorio: String; strselect: TJSONArray)
    // : TJSONArray;

    { Private declarations }

    // function Horas_Valores(DataSet:TDataSet):integer;
    // function Zere_Horas_Valores(DataSet:TDataSet):integer;

  public
    { Public declarations }
    oParceria: TdadosParceiro;
    oPesquisa: TPesquisa;
    oProdLote, oProdMov, oProdRec: TAdoFiltroEspecial;
    ListaLote: TStrings;
    inicio: TDateTime;
    Lig_mensagem: boolean;
    adoGeralProd: TADODataSet;

    dbcbTipoProdLote, dbcbTipoProdLote_edita, dbcbTipoProd: TDbCombobox;

    procedure FiltroMestre;
    procedure FiltroProdMov(DataSet: TDataSet);
    procedure AltereLote(DataSet: TDataSet);
    // function PegLote(tcod:String):integer;
    procedure FiltroProdMov_Recalcula(DataSet: TDataSet);
  end;

  ffuncao_Filtro = function(Pagina_Pesq: TTabSheet1; linha: integer;
    DataSet: TDataSet): boolean;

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
    mudou: boolean;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

  { TObjDoc = class(TObject)
    tDoc: string;
    tunid: string;
    ttp: string;
    ttipo: string;
    tprod: string;
    tnum : string;
    end;
  }
const
  PAD_DIF = 35;


  // const

var
  frmFiltroProd: TfrmFiltroProd;

implementation

uses u_dmadofinan, fprod; // ftrab

{$R *.DFM}

procedure TfrmFiltroProd.FormCreate(Sender: TObject);
var

  oProd: TobjProd;
  oObj: TObjDoc;
  i: integer;
  ano: integer;
  // adotipoprod : TAdoDataset;
  otipo: TobjTipoProd;
begin

  ADOProdLote := DevolveQuery('Select * from Lote where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdLote);
  ADOProdLote.RecordSet := nil;
  ADOProdLote.Fields.Clear;
  with ADOProdLote.FieldDefs.AddFieldDef do
  begin
    Name := 'CONVERSAO';
    DataType := ftBCD;
  end;

  ADOProdLote.CreateDataSet;

  ADOProdMov := DevolveQuery('Select * from Produto where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdMov);
  ADOProdMov.RecordSet := nil;
  ADOProdMov.Fields.Clear;
  with ADOProdMov.FieldDefs.AddFieldDef do
  begin
    Name := 'QUANT_PA_RI';
    DataType := ftBCD;
  end;

  ADOProdMov.CreateDataSet;

  ADOProdRec := DevolveQuery('Select * from Segue where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdRec);

  ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
  ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

  oParceria := TdadosParceiro.create();

  adoGeralProd := TADODataSet.create(self);
  Lig_mensagem := true;
  // with dmTrab.tblPrgArea do active := true;
  // dmadofinan.QrP
  CbProdutos.Clear;
  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.QrCatProd do
  begin
    first;
    while not eof do
    begin
      { if FieldByName('COD').isnull then
        begin
        next;
        continue;
        end; }
      oProd := TobjProd.create;
      oProd.cod := FieldByName('COD').asString;
      oProd.Natura := FieldByName('NATURA').asString;
      oProd.Unid_bene := FieldByName('Unid_Bene').asString;
      oProd.Conversao := FieldByName('Conversao').asFloat;
      oProd.Parceria := FieldByName('Parceria').asFloat;
      oProd.Reinvest := FieldByName('Reinvest').asFloat;
      CbProdutos.Items.AddObject(FieldByName('DESC').asString, oProd);
      next;
    end;
    first;
    // active := false;
  end;
  if CbProdutos.Items.Count > 0 then
    CbProdutos.ItemIndex := 0;

  dbcbTipoProdLote := TDbCombobox.create(self);
  with dbcbTipoProdLote do
  begin
    parent := self;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 75;
    Width := 250;
    Height := 21;
  end;

  dbcbTipoProd := TDbCombobox.create(self);
  with dbcbTipoProd do
  begin
    parent := self;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 150;
    Width := 250;
    Height := 21;
  end;

  dbcbTipoProdLote_edita := TDbCombobox.create(self);
  with dbcbTipoProdLote_edita do
  begin
    parent := self;
    Visible := false;
    sorted := true;
    Left := 0;
    Top := 150;
    Width := 250;
    Height := 21;
  end;

  cbTipoProd.Clear;
  otipo := TobjTipoProd.create;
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
      otipo := TobjTipoProd.create;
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

  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  ano := ano - 12;
  for i := 0 to 20 do
    CbSafra.Items.Add(inttostr(ano + i));
  CbSafra.ItemIndex := CbSafra.Items.IndexOf(inttostr(ano + 12));

  ListaLote := TStringList.create;

  oProdLote := TAdoFiltroEspecial.create(self);

  oProdMov := TAdoFiltroEspecial.create(self);

  oProdRec := TAdoFiltroEspecial.create(self);

  with oProdLote do
  begin
    oTable := ADOProdLote;
    oTable.Name := 'TABPRODLOTE';
    DsProdLote.DataSet := oTable;
    oTable.OnNewRecord := tblProdLoteonNewRecord;
    oTable.BeforePost := tblProdLoteBeforePost;
    oTable.BeforeDelete := tblProdLoteBeforeDelete;
    // oTable.OnCalcFields := tblAssocCalcFields;
  end;

  with oProdMov do
  begin
    oTable := ADOProdMov;
    oTable.Name := 'TABPRODMOV';

    dsProdMov.DataSet := oTable;
    // oTable.OnCalcFields := tblProdMovCalcFields;
    oTable.BeforePost := tblProdMovBeforePost;
    oTable.AfterPost := tblProdMovAfterPost;
    oTable.BeforeDelete := tblProdMovBeforeDelete;
    oTable.AfterDelete := tblProdMovAfterDelete;
    oTable.BeforeCancel := tblProdMovBeforeCancel;
    oTable.AfterCancel := tblProdMovAfterCancel;
    // oTable.OnCalcFields := tblProdMovCalcFields;
  end;

  with oProdRec do
  begin
    oTable := ADOProdRec;
    oTable.Name := 'TABPRODREC';

    oTable.BeforePost := tblProdMovBeforePost;
    oTable.AfterPost := tblProdMovAfterPost;
    oTable.BeforeDelete := tblProdMovBeforeDelete;
    oTable.BeforeCancel := tblProdMovBeforeCancel;
    oTable.AfterCancel := tblProdMovAfterCancel;
    oTable.AfterDelete := tblProdMovAfterDelete;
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
      { with FieldByName('SCS') as TBCDField do
        begin
        EditFormat := '#0';
        DisplayFormat := '#0';
        end; }
    end;

  end;

  // MonteGrids;

  oPesquisa := TPesquisa.create(self);
  oPesquisa.parent := self;
  oPesquisa.TabOrder := 0;
  oPesquisa.Left := 0;
  oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
  oPesquisa.Width := self.Width - 2;
  oPesquisa.Height := self.Height - oPesquisa.Top - 2;
end;

procedure TfrmFiltroProd.FormDestroy(Sender: TObject);
var
  i: integer;
begin
  ListaLote.Destroy;
  oPesquisa.Destroy;
  oProdLote.Destroy;
  oProdMov.Destroy;
  oProdRec.Destroy;
  oParceria.Free;
  // fechar as tabelas

end;

procedure TfrmFiltroProd.tblAssocCalcFields(DataSet: TDataSet);
var
  ind: integer;
  tbeforepost, tafterPOst: TDataSetNotifyEvent;
begin
  with DataSet as TADODataSet do
  begin
    tbeforepost := DataSet.BeforePost;
    tafterPOst := DataSet.AfterPost;
    DataSet.BeforePost := nil;
    DataSet.AfterPost := nil;

    try
      if (FieldByName('BENEF').asFloat <> 0) and
        (FieldByName('NATURA').asFloat <> 0) then
      begin
        edit;
        FieldByName('CONVERSAO').asFloat := FieldByName('BENEF').asFloat /
          FieldByName('NATURA').asFloat;
        post;

      end;

    except
      edit;
      FieldByName('CONVERSAO').asFloat := FieldByName('BENEF').asFloat /
        FieldByName('NATURA').asFloat;
      post;
      DataSet.BeforePost := tbeforepost;
      DataSet.AfterPost := tafterPOst;
      raise;
    end;
    DataSet.BeforePost := tbeforepost;
    DataSet.AfterPost := tafterPOst;

  end;
end;
{
  procedure TfrmFiltroProd.tblProdMovCalcFields(DataSet: TDataSet);
  var
  ind: integer;
  tbeforepost, tafterPOst: TDataSetNotifyEvent;
  begin
  with DataSet as TADODataSet do
  begin
  tbeforepost := DataSet.BeforePost;
  tafterPOst := DataSet.AfterPost;
  DataSet.BeforePost := nil;
  DataSet.AfterPost := nil;
  try

  edit;
  FieldByName('Quant_Pa_RI').asFloat := FieldByName('Quant_Pa').asFloat +
  FieldByName('Quant_RI').asFloat;
  // post;

  except
  DataSet.BeforePost := tbeforepost;
  DataSet.AfterPost := tafterPOst;

  raise
  end;
  DataSet.BeforePost := tbeforepost;
  DataSet.AfterPost := tafterPOst;

  end;
  end;
}
{ procedure TFrmFiltroProd.tblProdMovAfterDelete(DataSet: TDataSet);
  begin

  end; }

procedure TfrmFiltroProd.tblProdLoteonNewRecord(DataSet: TDataSet);
begin
  //
  if CbSafra.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar a Safra na Consulta');
    abort;
  end;
  if CbProdutos.ItemIndex = -1 then
  begin
    ShowMessage('Necessario especificar o Produto na Consulta');
    abort;
  end;
  with DataSet do
  begin
    FieldByName('PROD').asString :=
      TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod;
    FieldByName('SAFRA').asString := CbSafra.Items[CbSafra.ItemIndex];
    FieldByName('TIPOPROD').asInteger := -1;
  end;

end;

procedure TfrmFiltroProd.tblProdLoteBeforePost(DataSet: TDataSet);
  function UltimoLote(DataSet: TDataSet): integer;
  var
    PesqTable: TADODataSet;
    tsetor: string;
    numlote: integer;
    str: string;
    arrayjson: TJSONArray;
  begin
    result := 0;
    if CbSafra.ItemIndex = -1 then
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

      if tsetor <> '' then

        str := 'SELECT MAX(lote) AS Expr1 FROM lote WHERE ' +
          ' SUBSTR(LOTE,1,1) <> ''7'' AND ' + ' (safra = ''' + CbSafra.Items
          [CbSafra.ItemIndex] + ''') AND ' + '(prod = ''' +
          TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod +
          ''') AND ' + '(setor = ''' + tsetor + ''') '
      else
        str := 'SELECT MAX(lote) AS Expr1 FROM lote WHERE ' +
          ' SUBSTR(LOTE,1,1) <> ''7'' AND ' + ' (safra = ''' + CbSafra.Items
          [CbSafra.ItemIndex] + ''') AND ' + '(prod = ''' +
          TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod + ''')';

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
      oexclua := TStringList.create;
      oexclua.Add('CONVERSAO');
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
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
        TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod;
      FieldByName('SAFRA').asString := CbSafra.Items[CbSafra.ItemIndex];
      FieldByName('LOTE').asString := Complete(inttostr(numlote), 3);
      // fieldbyName('U_BENEF').asstring := TobjProd(CBProdutos.Items.Objects[CBProdutos.ItemIndex]).Unid_bene;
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
      ind := ListaLote.IndexOf(FieldByName('PROD').asString +
        FieldByName('SAFRA').asString + FieldByName('LOTE').asString +
        FieldByName('SETOR').asString);
      if (ind <> -1) then
      begin
        oListaReg := TRegProd(ListaLote.Objects[ind]);
      end
      else
        oListaReg := TRegProd.create;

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
  oexclua := TStringList.create;
  oexclua.Add('CONVERSAO');
  GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
end;

procedure TfrmFiltroProd.tblProdMovBeforePost(DataSet: TDataSet);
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

    end;
  end;

  if nometabela <> '' then
  begin
    if (nometabela = 'PRODUTO') then
    begin
      oexclua := TStringList.create;
      oexclua.Add('QUANT_PA_RI');
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela, oexclua);
    end
    else
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
  end;
  if nometabela = 'SEGUE' then
  begin

    exit;
  end;

  if DataSet.State in [dsInsert] then
  begin
    adoGeralProd.Filter := '';
    adoGeralProd.filtered := false;
    try
      adoGeralProd.Insert;
      for i := 0 to DataSet.FieldCount - 1 do
      begin
        if (DataSet.Fields[i].FieldKind = fkdata) then
          adoGeralProd.FieldByName(DataSet.Fields[i].DisplayName).Value :=
            DataSet.Fields[i].Value;
      end;
      adoGeralProd.post;
    except
      ShowMessage('Erro Linha 550 ffiltroprod');
    end;
  end
  else if DataSet.State in [dsEdit] then
  begin
    adoGeralProd.Filter := 'ID = ' + DataSet.FieldByName('ID').asString;
    adoGeralProd.filtered := true;
    if not adoGeralProd.eof then
    begin
      adoGeralProd.edit;
      for i := 0 to DataSet.FieldCount - 1 do
      begin
        if (DataSet.Fields[i].FieldKind = fkdata) then
          adoGeralProd.FieldByName(DataSet.Fields[i].DisplayName).Value :=
            DataSet.Fields[i].Value;
      end;
      adoGeralProd.post;
    end;
    adoGeralProd.Filter := '';
  end;
end;

procedure TfrmFiltroProd.tblProdMovAfterPost(DataSet: TDataSet);
var
  ind: integer;
  bMark: TBytes;
begin
  with DataSet do
  begin
    // DisableControls;
    if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
    then
    // if state in [dsEdit] then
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
    // EnableControls;
  end;

end;

procedure TfrmFiltroProd.tblProdMovBeforeCancel(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegProd;
begin
  with oProdLote.oTable do
    ind := ListaLote.IndexOf(FieldByName('PROD').asString + FieldByName('SAFRA')
      .asString + FieldByName('LOTE').asString + FieldByName('SETOR').asString);
  with DataSet do
    if ind <> -1 then
    begin
      oListaReg := TRegProd(ListaLote.Objects[ind]);
      if uppercase(Name) = uppercase('TabProdMov') then
      begin
        if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
        then
          oListaReg.Natura := oListaReg.Natura - FieldByName('NQUANT').asFloat
        else
          oListaReg.Benef := oListaReg.Benef - FieldByName('QUANT').asFloat;
      end
      else if uppercase(Name) = uppercase('TabProdRec') then
        oListaReg.Benef := oListaReg.Benef - FieldByName('QUANT').asFloat;

      ListaLote.Objects[ind] := oListaReg;

    end;

end;

procedure TfrmFiltroProd.tblProdMovAfterCancel(DataSet: TDataSet);
var
  ind: integer;
  oListaReg: TRegProd;
begin
  with oProdLote.oTable do
    ind := ListaLote.IndexOf(FieldByName('PROD').asString + FieldByName('SAFRA')
      .asString + FieldByName('LOTE').asString + FieldByName('SETOR').asString);
  with DataSet do
    if ind <> -1 then
    begin
      oListaReg := TRegProd(ListaLote.Objects[ind]);

      if uppercase(Name) = uppercase('TabProdMov') then
      begin
        if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
        then
          oListaReg.Natura := oListaReg.Natura + FieldByName('NQUANT').asFloat
        else
          oListaReg.Benef := oListaReg.Benef + FieldByName('QUANT').asFloat;
      end
      else if uppercase(Name) = uppercase('TabProdRec') then
        oListaReg.Benef := oListaReg.Benef + FieldByName('QUANT').asFloat;

      ListaLote.Objects[ind] := oListaReg;

    end;

end;

{

}

procedure TfrmFiltroProd.RateieNatura(DataSet: TDataSet);
var
  i: integer;
  bMark: TBytes;

  oexclua: TStrings;
begin
  with DataSet do
  begin
    BeforePost := nil;
    AfterPost := nil;
    edit;
    FieldByName('DATAP').asDateTime := FieldByName('DATAE').asDateTime;
    FieldByName('QUANT_PA').asFloat := 0;
    FieldByName('QUANT_RI').asFloat := 0;

    oParceria.VerifiqueParceria(FieldByName('QUA').asString,
      FieldByName('GLEBA').asString, FieldByName('PROD').asString,
      FieldByName('DATAE').asDateTime); // alterado em out/2007
    if oParceria.EParceiro then
    begin
      if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Parceria <> 0
      then
      begin
        FieldByName('QUANT_PA').asFloat :=
          ptRound(FieldByName('QUANT').asFloat *
          (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Parceria
          / 100), 3);
        FieldByName('CODPARC').asString := oParceria.codParc;
        FieldByName('NCONTRA').asString := oParceria.nContra;

      end;
      FieldByName('QUANT_FR').asFloat := FieldByName('QUANT').asFloat -
        FieldByName('QUANT_PA').asFloat;

      if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Reinvest <> 0
      then
      begin
        FieldByName('QUANT_RI').asFloat :=
          ptRound(FieldByName('QUANT_PA').asFloat *
          (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Reinvest
          / 100), 3);
        FieldByName('QUANT_PA').asFloat := FieldByName('QUANT_PA').asFloat -
          FieldByName('QUANT_RI').asFloat;
      end;
    end
    else
      FieldByName('QUANT_FR').asFloat := FieldByName('QUANT').asFloat;

    oexclua := TStringList.create;
    oexclua.Add('QUANT_PA_RI');

    GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'PRODUTO',oExclua);
    post;
    BeforePost := tblProdMovBeforePost;
    AfterPost := tblProdMovAfterPost;
    // oParceria.Free;

  end;

end;

// rotina que altera o arquivo LOTE (capa) e chama para os
// que possuem conversão o RATEIELOTE
procedure TfrmFiltroProd.AltereLote(DataSet: TDataSet);
var
  data_apronte, data_campo: TDateTime;
  tbenef, tnatura: double;
  bMark: TBytes;
  tbeforepost: TDataSetNotifyEvent;
  nreg: LongInt;
  ind, i: integer;
  oexclua: TStrings;
begin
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
    if not oProdMov.oTable.eof then
    begin
      bMark := GetBookMark;
      if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao = 0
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
        if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao = 0
        then
          RateieNatura(oProdMov.oTable);

        if (data_campo < FieldByName('DATAE').asDateTime) then
          data_campo := FieldByName('DATAE').asDateTime;

        if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
        then
          tnatura := tnatura + FieldByName('NQUANT').asFloat
        else
          tbenef := tbenef + FieldByName('QUANT').asFloat;

        if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao = 0
        then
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

  if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
    // soma a quantidade de cacau do segue (cacau pronto) e pesquisa
    // a menor data de apronte
    with oProdRec.oTable do
    begin
      if not oProdRec.oTable.eof then
      begin
        bMark := GetBookMark;
        first;
        while not eof do
        begin
          if (data_apronte < FieldByName('DATA').asDateTime) then
            data_apronte := FieldByName('DATA').asDateTime;
          tbenef := tbenef + FieldByName('QUANT').asFloat;
          next;
        end;
        GotoBookMark(bMark);
        FreeBookMark(bMark);
      end;
    end;
  end;

  if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
    with DataSet do
    begin
      tbeforepost := BeforePost;
      BeforePost := nil;
      if (data_campo <> FieldByName('TRANSP').asDateTime) or
        (data_apronte <> FieldByName('APRONTE').asDateTime) then
      begin
        edit;
        FieldByName('TRANSP').asDateTime := data_campo;
        FieldByName('APRONTE').asDateTime := data_apronte;
        oexclua := TStringList.create;
        oexclua.Add('CONVERSAO');
        post;
      end;
      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] -
              FieldByName(Campos.Strings[i]).asFloat;
        end;

      edit;
      FieldByName('BENEF').asFloat := tbenef;
      FieldByName('NATURA').asFloat := tnatura;
      oexclua := TStringList.create;
      oexclua.Add('CONVERSAO');
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
      post;
      tblAssocCalcFields(DataSet);

      RateieLote(DataSet);

      with oProdLote do
        for i := 0 to Campos.Count - 1 do
        begin
          if Campos.Soma[i] then
            Campos.Total[i] := Campos.Total[i] +
              FieldByName(Campos.Strings[i]).asFloat;
        end;
      BeforePost := tbeforepost;
    end;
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
        edit;
        FieldByName('TRANSP').asDateTime := data_campo;
        oexclua := TStringList.create;
        oexclua.Add('CONVERSAO');
        GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
        post;
      end;
      if (tbenef <> FieldByName('BENEF').asFloat) then
      begin
        edit;
        FieldByName('BENEF').asFloat := tbenef;
        oexclua := TStringList.create;
        oexclua.Add('CONVERSAO');
        GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
        post;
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
end;

procedure TfrmFiltroProd.RateieLote(DataSet: TDataSet);
var
  tdif, tvalor, maiornquant, tot1, Conversao: double;
  tquant_FR, tquant_PA, tquant_RI: double;
  bMark, bMarkMaior: TBytes;
  tregMaior: LongInt;
  totQuant, totquant_FR, totquant_PA, totquant_RI: double;
  nreg, i: integer;
  tdatap: TDateTime;
  tcodparc, tcontraparc: string;
  oexclua, oinclua: TStrings;
  str, strExecScript: string;
  // AdoConnection: TadoConnection;
  // AdoCommand: TAdoCommand;
  // caminho: string;
  oArray: TJSONArray;
  // arrayvalue : TJsonValue;
begin
  try

    oexclua := TStringList.create;
    oexclua.Add('QUANT_PA_RI');
    if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      // verifica se a taxa de conversao 'e coerente
      with DataSet do
      begin
        tdatap := FieldByName('APRONTE').asDateTime;
        if (FieldByName('BENEF').isnull) or (FieldByName('NATURA').isnull) or
          (FieldByName('BENEF').asFloat = 0) or
          (FieldByName('NATURA').asFloat = 0) then
          tdif := PAD_DIF + 33
        else
        begin
          tdif := ptRound((FieldByName('BENEF').asFloat / FieldByName('NATURA')
            .asFloat), 3) -
            TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao;
          tdif := ptRound
            (((tdif / TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
            .Conversao) * 100), 2);
        end;
        // se a taxa de conversao for fora do padrao zero os valores do produto benef e do lote
        if (tdif > PAD_DIF) or (tdif < (-1 * PAD_DIF)) then
        begin
          if not(FieldByName('BENEF').asFloat = 0) and
            not(FieldByName('NATURA').asFloat = 0) then
            if Lig_mensagem then
            begin
              ShowMessage('Setor:' + FieldByName('SETOR').asString +
                ' (Padrao <> Conversao) Fora do Padrao. Lote N.:' +
                FieldByName('LOTE').asString);
            end
            else
            begin
              try
                Conversao :=
                  ptRound((FieldByName('BENEF').asFloat / FieldByName('NATURA')
                  .asFloat), 3);
              except
                Conversao := 0;
              end;
              if (frmprod.ListBox1.Items.Count > 0) then
                frmprod.ListBox1.Items[frmprod.ListBox1.Items.Count - 1] :=
                  frmprod.ListBox1.Items[frmprod.ListBox1.Items.Count - 1] +
                  '  ' + '(Padrao <> Conversao) Fora do Padrao:' +
                  Floattostr(Conversao);
            end;
          with oProdMov.oTable do
          begin
            with oProdMov do
              for i := 0 to Campos.Count - 1 do
                if Campos.Soma[i] then
                  Campos.Total[i] := 0;
            if not oProdMov.oTable.eof then
            begin
              bMark := GetBookMark;
              BeforePost := nil;
              AfterPost := nil;
              first;
              // altere todos de uma só vez..
              // strExecScript := '';
              oArray := TJSONArray.create;
              // oArray.Add('0');  // marca que vai ser tipo execscript
              while not eof do
              begin
                edit;
                FieldByName('QUANT').asFloat := 0;
                FieldByName('QUANT_FR').asFloat := 0;
                FieldByName('QUANT_PA').asFloat := 0;
                FieldByName('QUANT_RI').asFloat := 0;
                FieldByName('DATAP').asDateTime := tdatap;
                FieldByName('CODPARC').asString := '';
                FieldByName('NCONTRA').asString := '';
                str := ConstruaAlteracao(oProdMov.oTable, 'PRODUTO',
                  'ID', oexclua);
                oArray.Add(str);
                for i := 0 to oProdMov.Campos.Count - 1 do
                begin
                  if oProdMov.Campos.Soma[i] then
                    oProdMov.Campos.Total[i] := oProdMov.Campos.Total[i] +
                      FieldByName(oProdMov.Campos.Strings[i]).asFloat;
                end;

                // oLista.Add(str);

                {
                  GraveRegistro(oProdMov.oTable,
                  dmadofinan.PATH_TRABALHO, 'PRODUTO', oexclua); }
                post;
                next;

              end;
              // strExecScript := 'execscript(' + strExecScript + ')';
              GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);

              GotoBookMark(bMark);
              FreeBookMark(bMark);
              BeforePost := tblProdMovBeforePost;
              AfterPost := tblProdMovAfterPost;
            end;
          end;
          edit;
          FieldByName('QUANT_FR').asFloat := 0;
          FieldByName('QUANT_PA').asFloat := 0;
          FieldByName('QUANT_RI').asFloat := 0;
          oexclua := TStringList.create;
          oexclua.Add('CONVERSAO');
          GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
          post;
          exit;
        end;
      end;
    end;

    with oProdMov.oTable do
    begin
      // se não houver caixas lancadas zera lote
      if oProdMov.oTable.RecordCount = 0 then
      begin
        with DataSet do
        begin
          totquant_FR := 0;
          totquant_PA := 0;
          totquant_RI := 0;
          edit;
          FieldByName('QUANT_FR').asFloat := totquant_FR;
          FieldByName('QUANT_PA').asFloat := totquant_PA;
          FieldByName('QUANT_RI').asFloat := totquant_RI;
          oexclua := TStringList.create;
          oexclua.Add('CONVERSAO');
          GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
          post;
        end;
        exit;
      end;

      bMark := GetBookMark;
      BeforePost := nil;
      AfterPost := nil;
      with oProdMov do
        for i := 0 to Campos.Count - 1 do
          if Campos.Soma[i] then
            Campos.Total[i] := 0;
      first;
      totQuant := 0;
      totquant_FR := 0;
      totquant_PA := 0;
      totquant_RI := 0;
      bMarkMaior := nil;
      maiornquant := 0;
      with DataSet do
      begin
        tot1 := FieldByName('BENEF').asFloat;
        tdif := (FieldByName('BENEF').asFloat / FieldByName('NATURA').asFloat);
      end;

      while not eof do
      begin
        tvalor := ptRound(FieldByName('NQUANT').asFloat * tdif, 2);
        tot1 := tot1 - tvalor;
        if FieldByName('NQUANT').asFloat > maiornquant then
        // o destino da sobra do rateio vai p/ o maior valor
        begin
          maiornquant := FieldByName('NQUANT').asFloat;
          bMarkMaior := GetBookMark;
          // tregmaior := recno;
        end;
        tquant_FR := 0;
        tquant_PA := 0;
        tquant_RI := 0;
        tcodparc := '';
        tcontraparc := '';
        oParceria.VerifiqueParceria(FieldByName('QUA').asString,
          FieldByName('GLEBA').asString, FieldByName('PROD').asString,
          FieldByName('DATAE').asDateTime);
        if oParceria.EParceiro then
        begin

          if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
            .Parceria <> 0 then
          begin
            tquant_PA :=
              ptRound(tvalor *
              (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Parceria
              / 100), 3);
            tcodparc := oParceria.codParc;
            tcontraparc := oParceria.nContra;
          end;
          tquant_FR := (tvalor - tquant_PA);
          if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
            .Reinvest <> 0 then
          begin
            tquant_RI :=
              ptRound(tquant_PA *
              (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Reinvest
              / 100), 3);
            tquant_PA := tquant_PA - tquant_RI;
          end;
        end
        else
          tquant_FR := tvalor;

        edit;
        FieldByName('QUANT').asFloat := tvalor;
        FieldByName('QUANT_FR').asFloat := tquant_FR;
        FieldByName('QUANT_PA').asFloat := tquant_PA;
        FieldByName('QUANT_RI').asFloat := tquant_RI;
        FieldByName('CODPARC').asString := tcodparc;
        FieldByName('NCONTRA').asString := tcontraparc;
        FieldByName('DATAP').asDateTime := tdatap;
        post;
        with oProdMov do
          for i := 0 to Campos.Count - 1 do
          begin
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;
          end;
        totQuant := totQuant + FieldByName('QUANT').asFloat;
        totquant_FR := totquant_FR + FieldByName('QUANT_FR').asFloat;
        totquant_PA := totquant_PA + FieldByName('QUANT_PA').asFloat;
        totquant_RI := totquant_RI + FieldByName('QUANT_RI').asFloat;

        next;

      end;

      // apura sobras de rateio
      if tot1 <> 0 then
      // Coloca no Maior Valor a Diferenca que Houver do Rateio
      begin
        // GotoNReg(tregMaior);
        GotoBookMark(bMarkMaior);
        tvalor := FieldByName('QUANT').asFloat + tot1;
        tquant_FR := 0;
        tquant_PA := 0;
        tquant_RI := 0;
        totquant_FR := totquant_FR - FieldByName('QUANT_FR').asFloat;
        totquant_PA := totquant_PA - FieldByName('QUANT_PA').asFloat;
        totquant_RI := totquant_RI - FieldByName('QUANT_RI').asFloat;
        totQuant := totQuant - FieldByName('QUANT').asFloat;
        oParceria.VerifiqueParceria(FieldByName('QUA').asString,
          FieldByName('GLEBA').asString, FieldByName('PROD').asString,
          FieldByName('DATAE').asDateTime);
        if oParceria.EParceiro then
        begin
          if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
            .Parceria <> 0 then
            tquant_PA :=
              ptRound(tvalor *
              (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Parceria
              / 100), 3);

          tquant_FR := (tvalor - tquant_PA);
          if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
            .Reinvest <> 0 then
          begin
            tquant_RI :=
              ptRound(tquant_PA *
              (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Reinvest
              / 100), 3);
            tquant_PA := tquant_PA - tquant_RI;
          end;
        end
        else
          tquant_FR := tvalor;
        with oProdMov do
          for i := 0 to Campos.Count - 1 do
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] -
                FieldByName(Campos.Strings[i]).asFloat;

        edit;
        FieldByName('QUANT').asFloat := tvalor;
        FieldByName('QUANT_FR').asFloat := tquant_FR;
        FieldByName('QUANT_PA').asFloat := tquant_PA;
        FieldByName('QUANT_RI').asFloat := tquant_RI;
        FieldByName('DATAP').asDateTime := tdatap;
        post;
        with oProdMov do
          for i := 0 to Campos.Count - 1 do
            if Campos.Soma[i] then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;

        totQuant := totQuant + FieldByName('QUANT').asFloat;
        totquant_FR := totquant_FR + FieldByName('QUANT_FR').asFloat;
        totquant_PA := totquant_PA + FieldByName('QUANT_PA').asFloat;
        totquant_RI := totquant_RI + FieldByName('QUANT_RI').asFloat;
      end;
      // agora grave
      first;
      // construa grabação em bloco..
      oArray := TJSONArray.create;
      // oArray.Add('0');  // marca que vai ser tipo execscript
      while not eof do
      begin
        str := ConstruaAlteracao(oProdMov.oTable, 'PRODUTO', 'ID', oexclua);
        oArray.Add(str);
        next;
      end;
      GenericoAdoEditeDiversos(oArray, dmadofinan.PATH_TRABALHO);
      // AdoEditeArray(dmadofinan.PATH_TRABALHO,oArray);
      GotoBookMark(bMark);
      FreeBookMark(bMark);
      if bMarkMaior <> nil then
        FreeBookMark(bMarkMaior);

      BeforePost := tblProdMovBeforePost;
      AfterPost := tblProdMovAfterPost;
    end;
    // Grava resultado no lote
    with DataSet do
    begin
      edit;
      FieldByName('QUANT_FR').asFloat := totquant_FR;
      FieldByName('QUANT_PA').asFloat := totquant_PA;
      FieldByName('QUANT_RI').asFloat := totquant_RI;
      oexclua := TStringList.create;
      oexclua.Add('CONVERSAO');
      GraveRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE', oexclua);
      post;
    end;
  finally
  end;

end;

procedure TfrmFiltroProd.tblProdMovBeforeDelete(DataSet: TDataSet);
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
  if (DataSet.Name = 'TABPRODMOV') then
  begin
    tid := DataSet.FieldByName('ID').asString;
    nometabela := 'PRODUTO';
  end
  else if (DataSet.Name = 'TABPRODREC') then
  begin
    nometabela := 'SEGUE';
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, nometabela);
  if (DataSet.Name = 'TABPRODMOV') then
  begin
    adoGeralProd.Filter := 'ID = ' + tid;
    adoGeralProd.filtered := true;
    if not adoGeralProd.eof then
      adoGeralProd.Delete;
  end;
end;

procedure TfrmFiltroProd.tblProdLoteBeforeDelete(DataSet: TDataSet);
begin
  if MessageDlg('Confirma Exclusao?', mtConfirmation, [mbYes, mbNo], 0) = mrNo
  then
  begin
    DataSet.Cancel;
    abort;
  end;

  DeleteRegistro(DataSet, dmadofinan.PATH_TRABALHO, 'LOTE');

end;

procedure TfrmFiltroProd.tblProdMovAfterDelete(DataSet: TDataSet);
begin
  AltereLote(oProdLote.oTable);
  oProdMov.ColocaTotal;
  oProdLote.ColocaTotal;
end;

procedure TfrmFiltroProd.FiltroMestre;

var
  tmestre: integer;

  i, j, ind: integer;
  tret, tret1, tret2: boolean;
  bMark: TBookMark;
  tvalor: double;
  oListaReg: TRegProd;
  tultAtual: TDateTime;
  str, strtipoprod, datastring, strprodsafra, datalanc: string;
begin

  // Pegue os Dados Do Filtro e Classifique para a PEsquisa
  // CamposFiltro.Add(OrdemCampos.Strings[ind2]+'='+Cells[1,(ind2+1)]);

  ListaLote.Clear;
  with oProdLote do
  begin
    oTable.DisableControls;
    for i := 0 to Campos.Count - 1 do
      if Campos.Soma[i] then
        Campos.Total[i] := 0;
  end;
  { with oProdMov do
    begin
    oTable.disablecontrols;
    for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    Campos.Total[i] := 0;
    end;

    with oProdRec do
    begin
    oTable.disablecontrols;
    for i := 0 to Campos.Count - 1 do
    if Campos.Soma[i] then
    Campos.Total[i] := 0;
    end;
  }

  strprodsafra := ' (PROD = ''' +
    TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod + ''')' +
    ' AND (SAFRA = ''' + CbSafra.Items[CbSafra.ItemIndex] + ''') ';
  // Geral de Produto

  adoGeralProd := DevolveQuery
    ('SELECT Produto.*,0.0000 as QUANT_PA_RI FROM PRODUTO WHERE ' + strprodsafra
    + ' ORDER BY PROD,SAFRA,LOTE,SETOR', dmadofinan.PATH_TRABALHO, '',
    adoGeralProd);

  datastring := oPesquisa.Criterio['Lotes'].dump;

  if (datastring <> '') then
    datastring := datastring + ' AND ';

  // datalanc := oPesquisa.Criterio['Geral'].dump;
  // datalanc := datalanc + ' AND ';
  strtipoprod := '';
  if (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).cod = '  1') then
  begin
    if (TobjTipoProd(cbTipoProd.Items.Objects[cbTipoProd.ItemIndex]).cod <> -1)
    then
      strtipoprod := ' AND (TIPOPROD = ' +
        inttostr(TobjTipoProd(cbTipoProd.Items.Objects[cbTipoProd.ItemIndex])
        .cod) + ') '

  end;
  str := 'SELECT * FROM LOTE WHERE ' + datastring +
    '(ALLTRIM(LOTE) <> '''') AND (ALLTRIM(PROD) <> '''') AND ' +
    '(ALLTRIM(SAFRA) <> '''') AND ' + strprodsafra + strtipoprod +
    ' ORDER BY  SETOR,PROD,SAFRA,LOTE';

  oProdLote.oTable := DevolveQuery(str, dmadofinan.PATH_TRABALHO, '',
    oProdLote.oTable);
  with oProdLote.oTable do
  begin
    first;
    while not(eof = true) do
    begin
      // FiltroProdMov(oProdLote.oTable);  // colocar at'e os lotes sem registros
      tblAssocCalcFields(oProdLote.oTable);
      oListaReg := TRegProd.create;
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
            if (uppercase(oProdLote.Campos.Strings[i]) <> 'CONVERSAO') then
              Campos.Total[i] := Campos.Total[i] +
                FieldByName(Campos.Strings[i]).asFloat;
        end;

      next;
    end;
  end;

  with oProdLote do
  begin
    // total especial para conversao
    if (TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0)
    then
      if (Campos.Total[Campos.IndexOf('BENEF')] <> 0) and
        (Campos.Total[Campos.IndexOf('NATURA')] <> 0) then
        Campos.Total[Campos.IndexOf('CONVERSAO')] :=
          Campos.Total[Campos.IndexOf('BENEF')] / Campos.Total
          [Campos.IndexOf('NATURA')];
    oTable.EnableControls;
    oTable.first;
  end;
end;

procedure TfrmFiltroProd.FiltroProdMov(DataSet: TDataSet);
var
  tmestre: integer;
  treg: LongInt;
  i: integer;
  tret: boolean;
  PegDados: boolean;
  datastring, str: string;
  // oexclua : TStrings;
begin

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

  adoGeralProd.filtered := false;
  adoGeralProd.Filter := datastring + str;
  adoGeralProd.filtered := true;

  oProdMov.oTable.RecordSet := CloneRecordSet(adoGeralProd.RecordSet);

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

  if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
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
  end;

end;

procedure TfrmFiltroProd.sbConsultaClick(Sender: TObject);
var
  i, ind: integer;

  tret: boolean;
  tlit: string;

begin

  if CbProdutos.ItemIndex = -1 then
  begin
    ShowMessage('Defina Produto');
    exit;
  end;

  oProdLote.oTable.DisableControls;
  oProdMov.oTable.DisableControls;
  oProdRec.oTable.DisableControls;

  MonteGrids;

  FiltroMestre;

  oProdLote.oTable.AfterScroll := FiltroProdMov;
  oProdLote.oTable.first;

  oProdLote.oTable.EnableControls;
  oProdMov.oTable.EnableControls;
  oProdRec.oTable.EnableControls;
  dsProdMov.DataSet := oProdMov.oTable;

  if frmprod <> nil then
   frmprod.recomece := true;

  _OpenWindow(TFrmProd, frmprod);

end;

procedure TfrmFiltroProd.MonteGrids;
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
      with FieldByName('CONVERSAO') as TBCDField do
      begin
        EditFormat := '#,##0.000';
        DisplayFormat := '#,##0.000';
      end;

      oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
      oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    end;

    Campos.Clear;
{$IFDEF MLSA}
    Campos.AddValores('SETOR', 'Setor', 6, false, 0);
{$ENDIF}
    Campos.AddValores('SAFRA', 'Safra', 6, false, 0);

    Campos.AddValores('LOTE', 'Lote', 6, false, 0);

    if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      Campos.AddValores('NATURA',
        TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Natura,
        12, true, 0);
      Campos.AddValores('TRANSP', 'Dta Campo', 10, false, 0);
      Campos.AddValores('BENEF',
        TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Unid_bene, 12,
        true, 0); // 999.999,99
      Campos.AddValores('APRONTE', 'Dta Apronte', 10, false, 0);
      Campos.AddValores('ConverSao', 'Conversao', 10, true, 0); // 9999.999
      Campos.AddValores('U_BENEF', 'Un.Benef.', 10, false, 0);
      Campos.AddValores('TIPOPROD', 'Tp Prod.', 15, false, 0);

    end
    else
    begin
      Campos.AddValores('BENEF',
        TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Unid_bene, 12,
        true, 0); // 999.999,99
      Campos.AddValores('TRANSP', 'Dta Campo', 10, false, 0);
    end;

  end;


  with oProdMov do
  begin

    // Field.onSetText := tblQuadraSetText;
    // field. onChange := MudouQuadra;

    Campos.Clear;

    Campos.AddValores('DATAE', 'Data', 12, false, 0);

    Campos.Add('QUA');
    Campos.Cabecalho[Campos.Count - 1] := 'Quadra'; // 999

    if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
    then
    begin
      Campos.AddValores('NQUANT',
        trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Unid_bene),
        9, true, 0); // 999999.99
      Campos.AddValores('QUANT', 'Tot.Benef.', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_FR',
        'Empresa(' + trim(TobjProd(CbProdutos.Items.Objects
        [CbProdutos.ItemIndex]).Unid_bene) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA_RI',
        'Tot.Parc.(' + trim(TobjProd(CbProdutos.Items.Objects
        [CbProdutos.ItemIndex]).Unid_bene) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA',
        'Parc(' + trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
        .Unid_bene) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_RI',
        'R.I.(' + trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
        .Unid_bene) + ')', 10, true, 0); // 999999.999
    end
    else
    begin

      Campos.AddValores('QUANT',
        trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Natura),
        9, true, 0); // 999999.999
      Campos.AddValores('QUANT_FR',
        'Empresa(' + trim(TobjProd(CbProdutos.Items.Objects
        [CbProdutos.ItemIndex]).Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA_RI',
        'Tot.Parc.(' + trim(TobjProd(CbProdutos.Items.Objects
        [CbProdutos.ItemIndex]).Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_PA',
        'Parc(' + trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
        .Natura) + ')', 10, true, 0); // 999999.999
      Campos.AddValores('QUANT_RI',
        'R.I.(' + trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex])
        .Natura) + ')', 10, true, 0); // 999999.999
    end;
  end;

  with oProdRec do
  begin
    oTable.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
    oTable.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

    Campos.Clear;

    Campos.AddValores('DATA', 'Data', 12, false, 0);

    // Campos.Add('SETOR');
    // Campos.Cabecalho[Campos.Count-1] := 'Unid.Benef.';    // 999

    Campos.AddValores('QUANT',
      trim(TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Unid_bene),
      9, true, 0); // 999999.99

    Campos.AddValores('TIPOPROD', 'Tp Prod.   ', 20, false, 0);

  end;

end;

function ExisteForm(lClass: TFormClass; var fm_Var): boolean;
var
  i: integer;
begin
  result := false;
  for i := 0 to Application.MainForm.MdiChildCount - 1 do
    if (Application.MainForm.MdiChildren[i].ClassType = lClass) and
      (Assigned(TForm(fm_Var))) and
      (TForm(fm_Var).Name = Application.MainForm.MdiChildren[i].Name) Then
      result := true;

end;

procedure TfrmFiltroProd.sbLimpaFiltroClick(Sender: TObject);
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
          TWinControl(oEdite[i, j]).parent := self;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  with oPesquisa.Pagina['Lotes'] do
  begin
    for i := 0 to NumLinhas do
      for j := 0 to 2 do
        if (oEdite[i, j] <> nil) and (oEdite[i, j] is TWinControl) then
        begin
          TWinControl(oEdite[i, j]).parent := self;
          TWinControl(oEdite[i, j]).Visible := false;
        end;
  end;

  oPesquisa.LimpaPaginas;

end;

procedure TfrmFiltroProd.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;
  ano, mes, dia: word;
begin

  if oPesquisa.Pagina['Geral'] <> nil then
    exit;
  oPesquisa.linhas.Clear;
  { oPesquisa.Linhas.Add('SAFRA');
    oPesquisa.Linhas.Cabecalho[oPesquisa.Linhas.Count-1,0] := 'Safra:';
    oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,0] :=  MaskEdit3; }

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
  Periodo2.DateTime := UltimodiaMes(Date);
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Periodo:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := cbIndica;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @ComparePeriodoLote;
  // funcoes_check
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 1] := periodo1;
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 2] := Periodo2;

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

procedure TfrmFiltroProd.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TfrmFiltroProd.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  If ExisteForm(TFrmProd, frmprod) then
  begin
    frmprod.show;
    abort;
  end
  else
  begin
    Action := caFree;
    // if oProdLote.oTable.active = true then
    // oProdLote.oTable.active := false;
    // if oProdMov.oTable.active = true then
    // oProdMov.oTable.active := false;
  end;

end;

procedure TfrmFiltroProd.FiltroProdMov_Recalcula(DataSet: TDataSet);
var
  tmestre: integer;
  treg: LongInt;
  i: integer;
  tret: boolean;
  PegDados: boolean;
  datastring, str: string;
  // oexclua : TStrings;
begin

  datastring := oPesquisa.Criterio['Geral'].dump;
  if (datastring <> '') then
    datastring := datastring + ' AND ';

  str := '( LOTE = ' + QuotedStr(DataSet.FieldByName('LOTE').asString) + ' ) ' +
    'AND ( SETOR = ' + QuotedStr(DataSet.FieldByName('SETOR').asString) + ' ) ';

  adoGeralProd.filtered := false;
  adoGeralProd.Filter := datastring + str;
  adoGeralProd.filtered := true;

  oProdMov.oTable.RecordSet := CloneRecordSet(adoGeralProd.RecordSet);

  if TobjProd(CbProdutos.Items.Objects[CbProdutos.ItemIndex]).Conversao <> 0
  then
  begin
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

end;
{
  function TfrmFiltroProd.AdoEditeArray(diretorio: String; strselect: TJSONArray)
  : TJSONArray;
  var
  AdoCommand: TAdoCommand;
  i: integer;
  strExecScript: string;
  oparam: TParam;
  begin

  result := TJSONArray.create;
  result.Add('0');

  AdoCommand := TAdoCommand.create(self);
  AdoCommand.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
  diretorio + ';';
  if (strselect.Get(0).Value <> '0') then
  begin // normall
  try
  try
  for i := 0 to strselect.Size - 1 do
  Begin
  AdoCommand.CommandText := strselect.Get(i).Value;
  AdoCommand.Execute;
  End;
  except
  // result.Value := '-1';
  result := TJSONArray.create;
  result.Add('-1');

  end;
  finally
  AdoCommand.Destroy;
  end;
  end
  else
  begin // com execscript
  try
  try
  // AdoCommand.CommandType := cmdStoredProc;
  with AdoCommand do
  begin
  Parameters.Clear();
  for i := 1 to strselect.Size - 1 do
  Begin
  Parameters.CreateParameter('P' + inttostr(i), ftString, pdInput,
  Length(strselect.Get(i).Value), strselect.Get(i).Value);
  End;
  end;
  AdoCommand.CommandText := '';
  for i := 1 to strselect.Size - 1 do
  Begin
  if (AdoCommand.CommandText = '') then
  AdoCommand.CommandText := AdoCommand.CommandText + '' + ':P' +
  inttostr(i) + '+CHR(13)'
  else
  AdoCommand.CommandText := AdoCommand.CommandText + '+' + ':P' +
  inttostr(i) + '+CHR(13)';
  end;

  AdoCommand.CommandText := 'ExecScript(' + AdoCommand.CommandText + ')';

  // AdoCommand.CommandText := strExecScript;
  AdoCommand.Execute;
  except
  // result.Value := '-1';
  result := TJSONArray.create;
  result.Add('-1');

  end;
  finally
  AdoCommand.Destroy;
  end;

  end;

  end; }

end.
