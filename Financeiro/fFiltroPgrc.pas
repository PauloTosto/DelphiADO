unit fFiltroPgrc;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  mask,
  StdCtrls, ComCtrls, ExtCtrls, Db, DBctrls, DBGrids, funcoes_obj,
  Buttons, Grids, funcoesfiltro, funcoes_check, NumEdit, ufuncoes, // dbfuncoes,
  funcoes_hist,
  ActnList, funcoes_server, funcoes_conversao, Data.Win.ADODB, ntableado,
  System.Actions, eventos_finan, Eventos_setget_text, Class_AcessoApi;
// funcoes,

type
  TfrmFiltropgrc = class(TForm)
    Panel1: TPanel;
    Label1: TLabel;
    dtData1: TDateTimePicker;
    dtData2: TDateTimePicker;
    sbMonta: TSpeedButton;
    MaskEdit1: TMaskEdit;
    MaskEdit2: TMaskEdit;
    MaskEdit3: TMaskEdit;
    MaskEdit4: TMaskEdit;
    MaskEdit5: TMaskEdit;
    MaskEdit6: TMaskEdit;
    rbContas: TRadioGroup;
    sbLimpaFiltro: TSpeedButton;
    ActionList1: TActionList;
    actionbotaook: TAction;
    sbSaida: TSpeedButton;
    CBValor: TComboBox;
    sbConsulta: TSpeedButton;
    cbClassificados: TComboBox;
    MaskEdit7: TMaskEdit;
    MaskEdit8: TMaskEdit;
    MaskEdit9: TMaskEdit;
    cbTipoMov: TComboBox;
    CbModelo: TComboBox;
    procedure FormCreate(Sender: TObject);
    // procedure okBotaoClick(Sender: TObject);

    procedure sbMontaClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure rbContasClick(Sender: TObject);
    procedure sbLimpaFiltroClick(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure actionbotaookUpdate(Sender: TObject);
    procedure sbSaidaClick(Sender: TObject);
    procedure sbConsultaClick(Sender: TObject);
    procedure Panel1Click(Sender: TObject);

  private
    { Private declarations }
    novocomeco: boolean;
    EDValor : TEditnum;
    procedure MonteGrids;

    { procedure tblServicoTpMovSetText(Sender: TField; const Text: String);


      procedure tblMovEstCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);

      procedure tblMovEstCentroGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblVendasProdGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblFirmaGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    }

  public
    dbcomboConta, dbcbsetores, dbcbsetores_est: TDBComboBox;
    dbcomboCentro, dbCbModelo, dbCbModelo_est, dbCbItemsMat, dbCbProdutos,
      dbCbFirmas: TDBComboBox;
    cbListaNum: TComboBox;

    dbCbTipoProd, dbCbCertificado, dbCbComplemento: TDBComboBox;


    // oMestre,oDetalhe1, ODetalhe2, oDetalheCentro, oDetalheEst: TADOFiltroEspecial;

    OrdemCampos: TStringLinhas;
    // MestreCopia : TAdoDataSet;
    { procedure tblServicoCodSerGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblModeloCodGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
      procedure tblServicoTpMovGetText(Sender: TField; var Text: String;
      DisplayText: Boolean);
    }

    { Public declarations }
  end;

  TobjField = class(TObject)
    tpField: TClass;
    nomeField: string;
    size: integer;
  end;

  TObjDOc = class(TObject)
    tDoc, tnum: string;
  end;

  TobjTipoProd = Class(TObject)
    cod: integer;
  End;

function ExisteForm(lClass: TFormClass; var fm_Var): boolean;

var
  frmFiltropgrc: TfrmFiltropgrc;

implementation

uses U_dmAdofinan, fpgrc;

{$R *.DFM}

procedure TfrmFiltropgrc.FormCreate(Sender: TObject);
var
  Ano, Mes, Dia: word;
  objGuarde: TObjDOc;
  tcod: string;
  otipo: TobjTipoProd;
  apiacesso: AcessoAPiLista;
begin
  novocomeco := true;
  EDValor := TEditnum.Create(self);
  dmadofinan.inicio := strtodate('30/12/1899');
  dmadofinan.TipoContaLocal := -1;
  { oMestre := TADOFiltroEspecial.create(self);

    oDetalhe1 := TADOFiltroEspecial.create(self);
    ODetalhe2 := TADOFiltroEspecial.create(self);
    oDetalheCentro := TADOFiltroEspecial.create(self);
    oDetalheEst := TADOFiltroEspecial.create(self);
  }

  dbcomboConta := TDBComboBox.Create(self);
  with dbcomboConta do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbcomboCentro := TDBComboBox.Create(self);
  with dbcomboCentro do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbCbItemsMat := TDBComboBox.Create(self);
  with dbCbItemsMat do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbCbModelo := TDBComboBox.Create(self);
  with dbCbModelo do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dbCbModelo_est := TDBComboBox.Create(self);
  with dbCbModelo_est do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dbcbsetores := TDBComboBox.Create(self);
  with dbcbsetores do
  begin
    // CharCase := ecUpperCase;
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dbcbsetores_est := TDBComboBox.Create(self);
  with dbcbsetores_est do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbCbProdutos := TDBComboBox.Create(self);
  with dbCbProdutos do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  dbCbFirmas := TDBComboBox.Create(self);
  with dbCbFirmas do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  dbCbTipoProd := TDBComboBox.Create(self);
  with dbCbTipoProd do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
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
      // dbCbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);
      if (FieldByName('COD').asInteger = 0) or
        (FieldByName('COD').asInteger = 11) or
        (FieldByName('COD').asInteger = 1) or (FieldByName('COD').asInteger = 21)
        or (FieldByName('COD').asInteger = 4)
      then
      begin
        dbCbTipoProd.Items.AddObject(FieldByName('DESCRICAO').asString, otipo);

      end;
      next;
    end;
    first;
    // active := false;
  end;

  dbCbCertificado := TDBComboBox.Create(self);
  with dbCbCertificado dO
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  otipo := TobjTipoProd.Create;
  otipo.cod := 0;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 1;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 2;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 3;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 99;
  dbCbCertificado.Items.AddObject(CertificadoDesc(otipo.cod), otipo);

  dbCbComplemento := TDBComboBox.Create(self);
  with dbCbComplemento do
  begin
    Visible := false;
    // Sorted := True;
    Width := 250;
    Height := 21;
    parent := self;
  end;
  otipo := TobjTipoProd.Create;
  otipo.cod := 0;
  dbCbComplemento.Items.AddObject(ComplementoDesc(otipo.cod), otipo);
  otipo := TobjTipoProd.Create;
  otipo.cod := 1;
  dbCbComplemento.Items.AddObject(ComplementoDesc(otipo.cod), otipo);

  cbListaNum := TComboBox.Create(self);
  with cbListaNum do
  begin
    CharCase := ecUpperCase;
    Visible := false;
    Width := 250;
    Height := 21;
    parent := self;
  end;

  DecodeDate(Date, Ano, Mes, Dia);
  // inicio safra
  // Dia := 1;
  dtData1.Date := Date; // EncodeDate(Ano,Mes,Dia);
  dtData2.Date := Date;
  with dmadofinan do
  begin
    oPesquisa := TPesquisa.Create(self);
    oPesquisa.parent := self;
    oPesquisa.TabOrder := 0;
    oPesquisa.Left := 0;
    oPesquisa.Top := Panel1.Top + Panel1.Height + 1;
    oPesquisa.Width := self.Width - 2;
    oPesquisa.Height := self.Height - oPesquisa.Top - 2;
  end;

  rbContas.ItemIndex := 0;
  dmadofinan.TipoConta := 1;

  dmadofinan.AtualQuery('PLACON');
  with dmadofinan.QrPesqDesc2 do
  begin
    // open;
    filtered := false;
    first;
    cbListaNum.Clear;
    dbcomboConta.Items.Clear;
    dbcomboCentro.Items.Clear;
    while not eof do
    begin
      dbcomboConta.Items.Add(FieldByName('Desc2').asString);
      dbcomboCentro.Items.Add(FieldByName('Desc2').asString);
      cbListaNum.Items.Add(FieldByName('Desc2').asString);
      next;
    end;
  end;
  cbListaNum.Sorted := true;

  dmadofinan.AtualQuery('MODELO');
  with dmadofinan.QrModelo do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    CbModelo.Items.Clear;

    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('NUM').asString;
      CbModelo.Items.AddObject(FieldByName('Descricao').asString, objGuarde);
      dbCbModelo.Items.AddObject(FieldByName('Descricao').asString, objGuarde);
      dbCbModelo_est.Items.AddObject(FieldByName('Descricao').asString,
        objGuarde);
      next;
    end;
    first;
  end;

  dmadofinan.AtualQuery('SETORES');
  with dmadofinan.Qrsetores do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('COD').asString;
      dbcbsetores.Items.AddObject(FieldByName('COD').asString + ' ' +
        FieldByName('DESCRI').asString, objGuarde);
      dbcbsetores_est.Items.AddObject(FieldByName('COD').asString + ' ' +
        FieldByName('DESCRI').asString, objGuarde);
      next;
    end;
  end;

  dmadofinan.AtualQuery('TIPOMOV');
  with dmadofinan.QrTipoMov do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    cbTipoMov.Items.Clear;

    while not eof do
    begin
      tcod := complete(inttostr(FieldByName('TPMOV').asInteger), 3);
      cbTipoMov.Items.Add(uppercase(tcod + ' - ' + FieldByName('DESCRICAO')
        .asString));

      next;
    end;
  end;
  dmadofinan.AtualQuery('CADEST');
  with dmadofinan.QrCadMat do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    dbCbItemsMat.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('COD').asString;
      dbCbItemsMat.Items.AddObject(FieldByName('Descr').asString, objGuarde);
      next;
    end;
    // Active := false;
  end;

  dmadofinan.AtualQuery('CATPROD');
  with dmadofinan.qrCatProd do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    dbCbProdutos.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('COD').asString;
      dbCbProdutos.Items.AddObject(FieldByName('DESCRI').asString, objGuarde);
      next;
    end;
  end;
  dmadofinan.AtualQuery('FIRMA');
  with dmadofinan.QrFirmas do
  begin
    // if active = false then active := true;
    filtered := false;
    first;
    dbCbFirmas.Items.Clear;
    while not eof do
    begin
      objGuarde := TObjDOc.Create;
      objGuarde.tDoc := FieldByName('CONTABIL').asString;
      dbCbFirmas.Items.AddObject(FieldByName('DESCRI').asString, objGuarde);
      next;
    end;
  end;

  if (dmadofinan.UD_APIMODO) then
  begin
    apiacesso := AcessoAPiLista.Create;
    apiacesso.Add('Select * from mov_fin where id = null',
      dmadofinan.oDetalhe1.oTable);
    apiacesso.Add('Select * from mov_apro where id = null',
      dmadofinan.oDetalhe2.oTable);
    apiacesso.Add('Select * from ctacentr where id = null',
      dmadofinan.oDetalheCentro.oTable);
    apiacesso.Add('Select * from Movest where id = null',
            dmadofinan.oDetalheEst.oTable);
      apiacesso.Add('Select * from Vendas where id = null',
            dmadofinan.oVendas.oTable);
      apiacesso.Execute;

  end
  else
  begin
    dmadofinan.oDetalhe1.oTable :=
      DevolveQuery('Select * from mov_fin where id = null',
      dmadofinan.PATH_ESCRITOR, '', dmadofinan.oDetalhe1.oTable);

    dmadofinan.oDetalhe2.oTable :=
      DevolveQuery('Select * from mov_apro where id = null',
      dmadofinan.PATH_ESCRITOR, '', dmadofinan.oDetalhe2.oTable);

    dmadofinan.oDetalheCentro.oTable :=
      DevolveQuery('Select * from ctacentr where id = null',
      dmadofinan.PATH_ESCRITOR, '', dmadofinan.oDetalheCentro.oTable);

    dmadofinan.oDetalheEst.oTable :=
      DevolveQuery('Select * from Movest where id = null',
      dmadofinan.PATH_ESCRITOR, '', dmadofinan.oDetalheEst.oTable);
    dmadofinan.oVendas.oTable :=
      DevolveQuery('Select * from Vendas where id = null',
      dmadofinan.PATH_ESCRITOR, '', dmadofinan.oVendas.oTable);

  end;
end;

// Parafernália para montar o Filtro
procedure TfrmFiltropgrc.sbMontaClick(Sender: TObject);
var
  linhas, numcol, i: integer;
  ind, indcontrol, ind2: integer;

begin

  with dmadofinan do
  begin
    if oPesquisa.Pagina['Mestre'] <> nil then
      exit;

    oPesquisa.linhas.Clear;
    oPesquisa.linhas.Add('DEBITO/CREDITO');
    if TipoConta = 1 then
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
        'Fornecedores'
    else
      oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Clientes';

    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit1;
    // oPesquisa.Linhas.OEdite[oPesquisa.Linhas.Count-1,1] := EditNum1;

    oPesquisa.linhas.Add('HIST');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Historico';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit2;

    oPesquisa.linhas.Add('FORN');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Titular';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit3;

    oPesquisa.linhas.Add('DOC_FISC');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Doc.Fiscal';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit4;

    oPesquisa.linhas.Add('VALOR');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Valor:';
    oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @AdoCompareValor;
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := CBValor;
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 1] := EDValor;

    oPesquisa.linhas.Add('DEBITO/CREDITO');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
      'Contabilidade:';
    oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] :=
      @FPassa_Contab_Fin;
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := cbClassificados;

    oPesquisa.NovaPagina('Mestre');
    oPesquisa.Pagina['Mestre'].Caption := '&1) Lançamentos';

    oPesquisa.linhas.Clear;
    if TipoConta = 1 then
      oPesquisa.linhas.Add('CREDITO')
    else
      oPesquisa.linhas.Add('DEBITO');

    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Bancos';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit5;

    oPesquisa.linhas.Add('FORN');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Titular';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit7;
    // oPesquisa.Linhas.Funcao[oPesquisa.Linhas.Count-1,0] := @TesteCondicao;//@FTesteCondicao;

    oPesquisa.NovaPagina('Detalhe1');
    oPesquisa.Pagina['Detalhe1'].Caption := '&2) Prazos';

    oPesquisa.linhas.Clear;
    if TipoConta = 1 then
      oPesquisa.linhas.Add('DEBITO')
    else
      oPesquisa.linhas.Add('CREDITO');

    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
      'Contas de Resultado';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit6;

    oPesquisa.NovaPagina('Detalhe2');
    oPesquisa.Pagina['Detalhe2'].Caption := '&3) Aprop.Contábeis';

    oPesquisa.linhas.Clear;

    oPesquisa.linhas.Add('SETOR');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Peq.Empresa:';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit8;

    oPesquisa.linhas.Add('GLEBA');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
      'Centro Resultado:';
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := MaskEdit9;

    oPesquisa.linhas.Add('ICODSER');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] :=
      'Tipo do Movimento:';
    oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @CompareTipoMov;
    // está no dmAdoFinanc
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := cbTipoMov;

    oPesquisa.linhas.Add('NUM_MOD');
    oPesquisa.linhas.Cabecalho[oPesquisa.linhas.Count - 1, 0] := 'Modelo:';
    oPesquisa.linhas.Funcao[oPesquisa.linhas.Count - 1, 0] := @CompareModelo;
    // está no dmAdoFinanc
    oPesquisa.linhas.OEdite[oPesquisa.linhas.Count - 1, 0] := CbModelo;

    oPesquisa.NovaPagina('DetalheCentro');
    oPesquisa.Pagina['DetalheCentro'].Caption := '&4) Gerencial';

    oPesquisa.ActivePageIndex := 0;

  end;

  // DataSource1.Dataset.Active := true;

end;

procedure TfrmFiltropgrc.FormDestroy(Sender: TObject);
begin
  // OrdemCampos.Free;

  // dmAdoFinan.OPesquisa.Destroy;

end;

procedure TfrmFiltropgrc.rbContasClick(Sender: TObject);
begin
  with Sender as TRadioGroup do
  begin
    if (ItemIndex = 0) then
    begin
      dmadofinan.TipoConta := 1;
      sbLimpaFiltro.Click;
      novocomeco := true;
    end;
    if (ItemIndex = 1) then
    begin
      dmadofinan.TipoConta := 2;
      novocomeco := true;
      sbLimpaFiltro.Click;
    end;
  end;

end;

procedure TfrmFiltropgrc.sbLimpaFiltroClick(Sender: TObject);
var
  i, j: integer;

begin
  with dmadofinan do
  begin

    if oPesquisa.Pagina['Mestre'] = nil then
      exit;

    with oPesquisa.Pagina['Mestre'] do
    begin
      for i := 0 to NumLinhas do
        for j := 0 to 2 do
          if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
          begin
            TWinControl(OEdite[i, j]).parent := self;
            TWinControl(OEdite[i, j]).Visible := false;
          end;
    end;

    with oPesquisa.Pagina['Detalhe1'] do
    begin
      for i := 0 to NumLinhas do
        for j := 0 to 2 do
          if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
          begin
            TWinControl(OEdite[i, j]).parent := self;
            TWinControl(OEdite[i, j]).Visible := false;
          end;
    end;

    with oPesquisa.Pagina['Detalhe2'] do
    begin
      for i := 0 to NumLinhas do
        for j := 0 to 2 do
          if (OEdite[i, j] <> nil) and (OEdite[i, j] is TWinControl) then
          begin
            TWinControl(OEdite[i, j]).parent := self;
            TWinControl(OEdite[i, j]).Visible := false;
          end;
    end;

    oPesquisa.LimpaPaginas;
  end;

end;

procedure TfrmFiltropgrc.MonteGrids;
var
  campo: TField;
begin
  with dmadofinan do
  begin
    with oMestre do
    begin
      Campos.Clear;
      Campos.AddValores('DATA', 'Data', 10, false, 0);
      Campos.AddValores('VALOR', 'Valor', 12, true, 0);
      if TipoConta = 1 then
        Campos.AddValores('CREDITO', 'Fornecedor', 30, false, 0)
      else
        Campos.AddValores('DEBITO', 'Cliente', 30, false, 0);
      campo := oTable.FindField('DEBITO');
      if campo <> nil then
        campo.OnValidate := nil;
      campo := oTable.FindField('CREDITO');
      if campo <> nil then
        campo.OnValidate := nil;

      Campos.AddValores('DOC_FISC', 'N.Fiscal', 13, false, 0);
      Campos.AddValores('DATA_EMI', 'Dta Emissão', 10, false, 0);
    end;

    with oDetalhe1 do
    begin
      Campos.Clear;
      Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      campo := oTable.FindField('DEBITO');
      if campo <> nil then
        campo.OnValidate := nil;
      campo := oTable.FindField('CREDITO');
      if campo <> nil then
        campo.OnValidate := nil;

      if TipoConta = 1 then
        Campos.Add('CREDITO')
      else
        Campos.Add('DEBITO');

      Campos.Cabecalho[Campos.Count - 1] := 'Bco';
      Campos.tamanho[Campos.Count - 1] := 3;

      Campos.Add('FORN');
      Campos.Cabecalho[Campos.Count - 1] := 'Titular';
      Campos.tamanho[Campos.Count - 1] := 40;

      Campos.Add('HIST');
      Campos.Cabecalho[Campos.Count - 1] := 'Histórico';
      Campos.tamanho[Campos.Count - 1] := 40;

      Campos.Add('OBS');
      Campos.Cabecalho[Campos.Count - 1] := 'Forma Pagamento/Recebimento';
      Campos.tamanho[Campos.Count - 1] := 30;

    end;

    with oDetalhe2 do
    begin
      Campos.Clear;
      Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      if TipoConta = 1 then
        Campos.Add('DEBITO')
      else
        Campos.Add('CREDITO');

      Campos.Cabecalho[Campos.Count - 1] := 'Centro de Resultado';

      Campos.Add('HIST');
      Campos.Cabecalho[Campos.Count - 1] := 'Histórico';
    end;

    with oDetalheCentro do
    begin

      campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.ModeloDescGetText;
        // campo.onSetText := nil;
        // size só quando a tabela está fechada
        // campo.Size := 20;

      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.ServicoDescGetText;
        // campo.onSetText := nil;
        // campo.Size := 25;
      end;

      campo := oTable.FindField('ICODSER');
      if campo <> nil then
      begin

        campo.OnSetText := TGetSet.TpMovSetText;
        campo.OnGetText := TGetSet.TpMovGetText;
      end;

      // if oTable.active = false then oTable.Active := true;

      Campos.Clear;
      Campos.Add('DATA');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      // Campos.Add('QUANT');
      // Campos.Cabecalho[Campos.Count-1] := 'Quant.';

      Campos.Add('NUM_MOD');
      Campos.Cabecalho[Campos.Count - 1] := 'Modelo ';
      Campos.tamanho[Campos.Count - 1] := 15;

      Campos.Add('CODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
      Campos.tamanho[Campos.Count - 1] := 25;

      Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Setor';

      Campos.Add('GLEBA');
      Campos.Cabecalho[Campos.Count - 1] := 'Gleba';

      Campos.Add('QUADRA');
      Campos.Cabecalho[Campos.Count - 1] := 'Quadra';

      Campos.Add('ICODSER');
      Campos.Cabecalho[Campos.Count - 1] := 'Tp.Mov.';
      Campos.tamanho[Campos.Count - 1] := 20;

      Campos.Add('HISTORICO');
      Campos.Cabecalho[Campos.Count - 1] := 'Histórico';

      Campos.Add('CODMAT');
      Campos.Cabecalho[Campos.Count - 1] := 'Material';

    end;

    with oDetalheEst do
    begin
      campo := oTable.FindField('COD');
      if campo <> nil then
      begin
        campo.OnGetText := TGetSet.EstoqueDescGetText;
        // campo.Size := 30;
      end;

      Campos.Clear;
      Campos.Add('DATAC');
      Campos.Cabecalho[Campos.Count - 1] := 'Data';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      Campos.Add('QUANT');
      Campos.Cabecalho[Campos.Count - 1] := 'Quantidade';

      campo := oTable.FindField('NUM_MOD');
      if campo <> nil then
      begin
        campo.OnGetText := TGetSet.ModeloDescGetText;
        // campo.Size := 20;
      end;

      campo := oTable.FindField('CODSER');
      if campo <> nil then
      begin

        campo.OnGetText := TGetSet.ServicoDescGetText;
        // campo.onSetText := nil;
        // campo.Size := 25;
      end;

      Campos.Add('COD');
      Campos.Cabecalho[Campos.Count - 1] := 'Item de Estoque';
      Campos.tamanho[Campos.Count - 1] := 30;

      Campos.Add('DEPOSITO');
      Campos.Cabecalho[Campos.Count - 1] := 'Dep.';

      Campos.Add('SETOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Setor Destinado';

      { Campos.Add('GLEBA');
        Campos.Cabecalho[Campos.Count - 1] := 'Centro';

        Campos.Add('NUM_MOD');
        Campos.Cabecalho[Campos.Count - 1] := 'Modelo';
        Campos.tamanho[Campos.Count - 1] := 15;

        Campos.Add('CODSER');
        Campos.Cabecalho[Campos.Count - 1] := 'Serviço';
        Campos.tamanho[Campos.Count - 1] := 25;
      }
      Campos.Add('DOC');
      Campos.Cabecalho[Campos.Count - 1] := 'Documento';

      Campos.Add('PUNIT');
      Campos.Cabecalho[Campos.Count - 1] := 'Custo Medio';

    end;

    with oVendas do
    begin
      campo := oTable.FindField('PROD');
      if campo <> nil then
      begin
        campo.OnGetText := TGetSet.ProdutoDescGetText;
        // campo.Size := 25;
      end;
      campo := oTable.FindField('FIRMA');
      if campo <> nil then
      begin
        campo.OnGetText := TGetSet.FirmaDescGetText;
        // campo.Size := 25;
      end;

      oTable.FindField('PROD_TP').OnGetText := TGetSet.TpProdGetText;
      // oTable.FindField('PROD_TP').OnSetText := TGetSet.TpProdSetText;

      oTable.FindField('CERTIF').OnGetText := TGetSet.CertificadoGetText;
      // oTable.FindField('CERTIF').OnSetText := TGetSet.CertificadoSetText;

      oTable.FindField('COMPLEM').OnGetText := TGetSet.VendaComplementoGetText;
      // oTable.FindField('COMPLEM').OnSetText := TGetSet.VendaComplementoSetText;

      Campos.Clear;
      Campos.Add('SAFRA');
      Campos.Cabecalho[Campos.Count - 1] := 'Safra';

      Campos.Add('PROD');
      Campos.Cabecalho[Campos.Count - 1] := 'Produto';
      Campos.tamanho[Campos.Count - 1] := 15;

      Campos.Add('FIRMA');
      Campos.Cabecalho[Campos.Count - 1] := 'Firma';
      Campos.tamanho[Campos.Count - 1] := 25;

      Campos.Add('CONT');
      Campos.Cabecalho[Campos.Count - 1] := 'N.O.';

      Campos.Add('UnidVenda');
      Campos.Cabecalho[Campos.Count - 1] := 'Unid';
      Campos.tamanho[Campos.Count - 1] := 6;

      Campos.Add('QUANT');
      Campos.Cabecalho[Campos.Count - 1] := 'Quantidade';

      Campos.Add('VALOR');
      Campos.Cabecalho[Campos.Count - 1] := 'Valor(R$)';
      Campos.Soma[Campos.Count - 1] := true;

      Campos.Add('Preco');
      Campos.Cabecalho[Campos.Count - 1] := 'Preço';

      Campos.Add('PROD_TP');
      Campos.Cabecalho[Campos.Count - 1] := 'Tipo';
      Campos.tamanho[Campos.Count - 1] := 15;

      Campos.Add('CERTIF');
      Campos.Cabecalho[Campos.Count - 1] := 'Certif.';
      Campos.tamanho[Campos.Count - 1] := 20;

      Campos.Add('COMPLEM');
      Campos.Cabecalho[Campos.Count - 1] := 'Complem.';
      Campos.tamanho[Campos.Count - 1] := 15;

    end;
  end
end;

procedure TfrmFiltropgrc.Panel1Click(Sender: TObject);
begin

end;

{
  procedure TfrmFiltropgrc.tblServicoTpMovSetText
  (Sender: TField; const Text: String);
  begin
  (Sender as TBCDFIELD).asInteger := TipoMovTpMov(text);

  end;

  procedure TfrmFiltropgrc.tblServicoTpMovGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  begin
  text := Uppercase(TipoMovDesc((Sender as TBCDFIELD).asInteger));

  end;

  procedure TFrmFiltropgrc.tblServicoCodSerGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  var
  i : integer;
  begin

  text := ServicoDesc((Sender as TStringField).value)
  end;

  procedure TFrmFiltropgrc.tblVendasProdGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  var
  i : integer;
  begin
  text := ProdutoDesc((Sender as TStringField).value)
  end;

  procedure TFrmFiltropgrc.tblFirmaGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);

  var
  i : integer;
  begin

  text := NomeFirma((Sender as TStringField).value)
  end;



  procedure TFrmFiltropgrc.tblModeloCodGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  var
  i : integer;
  begin

  text := ModeloDesc((Sender as TStringField).value)
  end;

  procedure TFrmFiltropgrc.tblMovEstCodGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  var
  i : integer;
  begin
  text := EstoqueDesc((Sender as TStringField).value)
  end;

  procedure TFrmFiltropgrc.tblMovEstCentroGetText(Sender: TField; var Text: String;
  DisplayText: Boolean);
  var
  i : integer;
  begin
  text := Ache_Desc2((Sender as TStringField).value)
  end;
}

procedure TfrmFiltropgrc.FormClose(Sender: TObject; var Action: TCloseAction);

begin
  If ExisteForm(TFrmpgrc, Frmpgrc) then
  begin
    Frmpgrc.show;
    abort;
  end
  else
  begin
    Action := caFree;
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

procedure TfrmFiltropgrc.actionbotaookUpdate(Sender: TObject);
begin
  with dmadofinan do
  begin
    if ((oMestre.oTable.Active) and not(oMestre.oTable.state in [dsBrowse])) or
      ((oDetalhe1.oTable.Active) and not(oDetalhe1.oTable.state in [dsBrowse]))
      or (oDetalhe2.oTable.Active and not(oDetalhe2.oTable.state in [dsBrowse]))
      or ((oDetalheCentro.oTable.Active) and not(oDetalheCentro.oTable.state
      in [dsBrowse])) then
      (Sender as TAction).enabled := false
    else
      (Sender as TAction).enabled := true;

  end;

end;

procedure TfrmFiltropgrc.sbSaidaClick(Sender: TObject);
begin
  close;
end;

procedure TfrmFiltropgrc.sbConsultaClick(Sender: TObject);
var
  i, ind: integer;

  tret: boolean;
  tlit: string;
  MyClass: TdmAdoFinan;
  velhocursor: TCursor;
begin
  velhocursor := Screen.Cursor;
  Screen.Cursor := crHourGlass;

  with dmadofinan do
  begin

    oMestre.oTable.DisableControls;
    oDetalhe1.oTable.DisableControls;
    oDetalhe2.oTable.DisableControls;
    oDetalheCentro.oTable.DisableControls;
    oDetalheEst.oTable.DisableControls;
    oVendas.oTable.DisableControls;
    oMestre.oTable.AfterScroll := nil;

    MonteGrids;


    try


    TFinancFiltro.FiltroMestre(dtData1.Date, dtData2.Date);

    except
          Screen.Cursor := velhocursor;
          exit;
    end;
    oMestre.oTable.AfterScroll := TFinancFiltro.DiversosFiltros;

    dsMestre.DataSet := oMestre.oTable;
    oMestre.oTable.EnableControls;
    oDetalhe1.oTable.EnableControls;
    oDetalhe2.oTable.EnableControls;
    oDetalheCentro.oTable.EnableControls;
    oDetalheEst.oTable.EnableControls;
    oVendas.oTable.EnableControls;

    Screen.Cursor := velhocursor;
  end;

  if Frmpgrc <> nil then
  begin

    if novocomeco = true then
      Frmpgrc.recomece := true;
    // if (not Frmpgrc.Visible) then
    // Frmpgrc.Visible := true;
  end;
  // Frmpgrc.Visible := true;
  // Frmpgrc.Show;

  _OpenWindow(TFrmpgrc, Frmpgrc);

end;

end.
