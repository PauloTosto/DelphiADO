unit fFiltroNovoProd;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  DBCtrls, NumEdit, StdCtrls, Mask, Buttons, ExtCtrls, Db, DBGrids, funcoes_obj,
  funcoesfiltro, funcoes_check, ufuncoes, funcoes_hist, fPadraoOk,
  funcoes_trab_cliente, ADODB, funcoes_server, NTableAdo,
  ComCtrls, DBXJSON, funcoes_uti, funcoes_parceria, System.JSON,
  Eventos_SetGet_text, class_configura_adotable, faltereLoteProduto,Eventos_produto;
// funcoes,funcoes_aux,

type
  TfrmFiltroNovoProd = class(TForm)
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
   // procedure sbLimpaFiltroClick(Sender: TObject);
    //procedure spMontaClick(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);

//    procedure MonteGrids;

//    procedure tblAssocCalcFields(DataSet: TDataSet);

  public
    { Public declarations }
   { oParceria: TdadosParceiro;
    oPesquisa: TPesquisa;
    oProdLote, oProdMov, oProdRec: TAdoFiltroEspecial;
    ListaLote: TStrings;
    inicio: TDateTime;
    Lig_mensagem: boolean;

    dbcbTipoProdLote, dbcbTipoProdLote_edita, dbcbTipoProd: TDbCombobox;

    qrTRIAG_MOV: TADODataSet;

    }

    oEncapsulaProduto :TProdutoMethodo;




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

const
  PAD_DIF = 35;
  PROD_CACAU = '  1';

  // const

var
  frmFiltroNovoProd: TfrmFiltroNovoProd;

implementation

uses u_dmadofinan, fnewprod, FNovoProd; // ftrab

{$R *.DFM}

procedure TfrmFiltroNovoProd.FormCreate(Sender: TObject);
var

  oProd: TobjProd;
  oObj: TObjDoc;
  i: integer;
  ano: integer;
  otipo: TobjTipoProd;
begin

oEncapsulaProduto := TProdutoMethodo.Create(self,self,self,cbSafra,cbProdutos,cbTipoProd);


{  qrTRIAG_MOV := TADODataSet.Create(self);
  qrTRIAG_MOV := DevolveQuery('Select * from Triag_MOV where id = null',
    dmadofinan.PATH_TRABALHO, '', qrTRIAG_MOV);

  ADOProdLote := DevolveQuery('Select * from Lote where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdLote);

  ADOProdMov := DevolveQuery('Select *,0.0000 as QUANT_PA_RI from Produto where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdMov);

  ADOProdRec := DevolveQuery('Select * from Segue where id = null',
    dmadofinan.PATH_TRABALHO, '', ADOProdRec);

  ADOProdRec.FindField('TIPOPROD').onSetText := TGetSet.TpProdSetText;
  ADOProdRec.FindField('TIPOPROD').onGetText := TGetSet.TpProdGetText;

  oParceria := TdadosParceiro.Create();

  // adoGeralProd := TADODataSet.create(self);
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
      oProd := TobjProd.Create;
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
  end;
  if CbProdutos.Items.Count > 0 then
    CbProdutos.ItemIndex := 0;

  dbcbTipoProdLote := TDbCombobox.Create(self);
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

  dbcbTipoProd := TDbCombobox.Create(self);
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

  dbcbTipoProdLote_edita := TDbCombobox.Create(self);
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

  CbSafra.Clear;
  ano := strtoint(FormatDateTime('yyyy', Date));

  ano := ano - 12;
  for i := 0 to 20 do
    CbSafra.Items.Add(inttostr(ano + i));
  CbSafra.ItemIndex := CbSafra.Items.IndexOf(inttostr(ano + 12));

  ListaLote := TStringList.Create;

  oProdLote := TAdoFiltroEspecial.Create(self);

  oProdMov := TAdoFiltroEspecial.Create(self);

  oProdRec := TAdoFiltroEspecial.Create(self);

  with oProdLote do
  begin
    oTable := ADOProdLote;
    oTable.Name := 'TABPRODLOTE';
    DsProdLote.DataSet := oTable;
    oTable.OnNewRecord := TProdutoMethodo.ProdLoteonNewRecord;
    oTable.BeforePost := TProdutoMethodo.ProdLoteBeforePost;
    oTable.BeforeDelete := TProdutoMethodo.ProdLoteBeforeDelete;
  end;

  with oProdMov do
  begin
    oTable := ADOProdMov;
    oTable.Name := 'TABPRODMOV';

    dsProdMov.DataSet := oTable;
    oTable.BeforePost := TProdutoMethodo.ProdMovBeforePost;
    // tblProdMovBeforePost;
    oTable.AfterPost := TProdutoMethodo.ProdMovAfterPost;
    oTable.BeforeDelete := TProdutoMethodo.ProdMovBeforeDelete;
    oTable.AfterDelete := TProdutoMethodo.ProdMovAfterDelete;
    oTable.BeforeCancel := TProdutoMethodo.ProdMovBeforeCancel;
    oTable.AfterCancel := TProdutoMethodo.ProdMovAfterCancel;
  end;

  with oProdRec do
  begin
    oTable := ADOProdRec;
    oTable.Name := 'TABPRODREC';

    oTable.BeforePost := TProdutoMethodo.ProdMovBeforePost;
    // tblProdMovBeforePost;
    oTable.AfterPost := TProdutoMethodo.ProdMovAfterPost;
    // tblProdMovAfterPost;
    oTable.BeforeDelete := TProdutoMethodo.ProdMovBeforeDelete;
    // tblProdMovBeforeDelete;
    oTable.BeforeCancel := TProdutoMethodo.ProdMovBeforeCancel;
    oTable.AfterCancel := TProdutoMethodo.ProdMovAfterCancel;
    oTable.AfterDelete := TProdutoMethodo.ProdMovAfterDelete;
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
 }
 // oPesquisa := TPesquisa.Create(self);
 // oPesquisa.parent := self;
  //oPesquisa.TabOrder := 0;
  //oPesquisa.Left := 0;
  with oEncapsulaProduto.oPesquisa do
  begin
     Top := Panel1.Top + Panel1.Height + 1;
     Width := self.Width - 2;
     Height := self.Height - Top - 2;
  end;

 spMonta.OnClick := oEncapsulaProduto.spMontaClick;
 sbLimpaFiltro.OnClick := oEncapsulaProduto.sbLimpaFiltroClick;
 // spLimpaFiltro.OnClick;

end;

procedure TfrmFiltroNovoProd.FormDestroy(Sender: TObject);
var
  i: integer;
begin
  oEncapsulaProduto.Destroy;

 { ListaLote.Destroy;
  oPesquisa.Destroy;
  oProdLote.Destroy;
  oProdMov.Destroy;
  oProdRec.Destroy;
  oParceria.Free;}
  inherited;
  // fechar as tabelas

end;


procedure TfrmFiltroNovoProd.sbConsultaClick(Sender: TObject);
var
  i, ind: integer;

  tret: boolean;
  tlit: string;

begin

  if CbProdutos.ItemIndex = -1 then
  begin
    Showmessage('Defina Produto');
    exit;
  end;
  oEncapsulaProduto.oProdLote.oTable.disableControls;
  oEncapsulaProduto.oProdMov.oTable.disableControls;
  oEncapsulaProduto.oProdRec.oTable.disableControls;

  oEncapsulaProduto.oProdLote.oTable.AfterScroll := nil;


  oEncapsulaProduto.MonteGrids;

  oEncapsulaProduto.FiltroMestre;

  oEncapsulaProduto.oProdLote.oTable.AfterScroll := oEncapsulaProduto.FiltroProdMov;
  oEncapsulaProduto.oProdLote.oTable.first;

  oEncapsulaProduto.oProdLote.oTable.enableControls;
  oEncapsulaProduto.oProdMov.oTable.enableControls;
  oEncapsulaProduto.oProdRec.oTable.enableControls;
  oEncapsulaProduto.dsProdMov.DataSet := oEncapsulaProduto.oProdMov.oTable;

  if frmnewprod <> nil then
    frmnewprod.recomece := true;

  _OpenWindow(TFrmnewProd, frmnewprod);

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
{
procedure TfrmFiltroNovoProd.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin
  with oEncapsulaProduto do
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
end;}
{
procedure TfrmFiltroNovoProd.spMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;
  ano, mes, dia: word;
begin
  with oEncapsulaProduto do
  begin

  if oPesquisa.Pagina['Geral'] <> nil then
    exit;
  oPesquisa.linhas.Clear;

  oPesquisa.linhas.Add('LOTE');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Lote:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;
  oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @CompareIgualdade;

{$IFDEF MLSA
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
    'Peq.Empresa(Setor):';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;
{$ENDIF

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

{$IFNDEF MLSA
  oPesquisa.linhas.Add('SETOR');
  oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
  oPesquisa.linhas.oEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;
{$ENDIF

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

  // DataSource1.Dataset.Active := true;

end;   }

procedure TfrmFiltroNovoProd.sbSaidaClick(Sender: TObject);
begin
  Close;
end;

procedure TfrmFiltroNovoProd.FormClose(Sender: TObject;
  var Action: TCloseAction);

begin
  If ExisteForm(TFrmnovoProd, frmnovoprod) then
  begin
    frmnovoprod.show;
    abort;
  end
  else
  begin
    Action := caFree;
  end;

end;

end.
