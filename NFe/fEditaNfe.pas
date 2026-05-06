unit fEditaNfe;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants,
  System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.StdCtrls,
  Vcl.ExtCtrls,
  Vcl.Mask, Vcl.Buttons, Vcl.Grids, Vcl.DBGrids, funcoes_server, ADODb, Data.DB;

type
  TFrmEditaNotaFiscalE = class(TForm)
    Panel1: TPanel;
    PageControl1: TPageControl;
    TabSheet1: TTabSheet;
    pnTop: TPanel;
    PageControl2: TPageControl;
    tsNFe: TTabSheet;
    GroupBox1: TGroupBox;
    lbModelo: TLabel;
    lbSerie: TLabel;
    lbNumero: TLabel;
    Label1: TLabel;
    lbTipoDocumento: TLabel;
    lbDataHoraSaidaEntrada: TLabel;
    lbFormaPagamento: TLabel;
    lbFormaEmissao: TLabel;
    lbFinalidadeEmissao: TLabel;
    lbTipoImpressaoDANFE: TLabel;
    lbConsumidorFinal: TLabel;
    lbDestinoOperacao: TLabel;
    lbTipoAtendimento: TLabel;
    lbNaturezaOperacao: TLabel;
    lbUF: TLabel;
    lbMunicipioOcorrencia: TLabel;
    EdModelo: TEdit;
    edSerie: TEdit;
    edNumero: TEdit;
    dtDataEmissao: TDateTimePicker;
    dtHoraEmissao: TDateTimePicker;
    cbTipoDocumento: TComboBox;
    dtDataSaidaEntrada: TDateTimePicker;
    dtHoraSaidaEntrada: TDateTimePicker;
    cbFormaPagamento: TComboBox;
    cbFormaEmissao: TComboBox;
    cbFinalidadeEmissao: TComboBox;
    cbTipoImpressaoDANFE: TComboBox;
    cbConsumidorFinal: TComboBox;
    cbDestinoOperacao: TComboBox;
    cbTipoAtendimento: TComboBox;
    edNaturezaOperacao: TEdit;
    cbUf: TComboBox;
    cbMunicipioOcorrencia: TComboBox;
    tsEmitente: TTabSheet;
    GroupBox3: TGroupBox;
    lbLogradouro: TLabel;
    lbnumerologradouro: TLabel;
    lbComplemento: TLabel;
    lbCEP: TLabel;
    lbBairro: TLabel;
    lbUFEmitente: TLabel;
    lbMunicipioEmitente: TLabel;
    lbPaisEmitente: TLabel;
    lbTelefoneEmitente: TLabel;
    edtEmitLogradouro: TEdit;
    edtEmitNumero: TEdit;
    edtEmitComp: TEdit;
    edtEmitBairro: TEdit;
    edtEmitCEP: TMaskEdit;
    cbemitUF: TComboBox;
    cbEmitCidade: TComboBox;
    cbPaisEmitente: TComboBox;
    edtEmitFone: TEdit;
    GroupBox2: TGroupBox;
    lbCNPJ: TLabel;
    lbRazaoSocial: TLabel;
    lbNomeFantasia: TLabel;
    lbInscricaoEstadual: TLabel;
    lbInscEstSubs: TLabel;
    lbInscMunicipal: TLabel;
    lbCNAE: TLabel;
    Label2: TLabel;
    edtEmitCNPJ: TEdit;
    edtEmitRazao: TEdit;
    edtEmitFantasia: TEdit;
    edtEmitIE: TEdit;
    edInscEstadualSubs: TEdit;
    edInscMunicipal: TEdit;
    edCNAE: TEdit;
    cbRegimeTributario: TComboBox;
    tsDestinatario: TTabSheet;
    GroupBox6: TGroupBox;
    cbLocalRetiradaDifEmitente: TCheckBox;
    cbLocalEntregaDifDest: TCheckBox;
    btnEnderecoRetiradaDifEmitente: TButton;
    btnEntregaDifDestinatario: TButton;
    GroupBox4: TGroupBox;
    Label3: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    Label8: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    Label11: TLabel;
    EdLogradouroDest: TEdit;
    edNumeroDest: TEdit;
    edComplementoDest: TEdit;
    EdBairroDest: TEdit;
    medCEPDest: TMaskEdit;
    cbUFDest: TComboBox;
    cbMunicipioDest: TComboBox;
    cbPaisDest: TComboBox;
    edTelefoneDest: TEdit;
    GroupBox5: TGroupBox;
    Label12: TLabel;
    Label13: TLabel;
    lbInscEstadualDest: TLabel;
    lbInscSUFRAMA: TLabel;
    lbInscMunicipalDest: TLabel;
    lbTipoContribuinteDest: TLabel;
    lbDocumentoDest: TLabel;
    lbEmailDest: TLabel;
    Edit2: TEdit;
    edInscEstadualDest: TEdit;
    edInscSUFRAMA: TEdit;
    edInscMunicialDest: TEdit;
    cbTipoContribuinteDest: TComboBox;
    cbTipoDocumentoDest: TComboBox;
    edDocumentoDest: TEdit;
    btnPesquisarDest: TButton;
    btnConsultarDest: TButton;
    edEmailDest: TEdit;
    tsProdutos: TTabSheet;
    gbProdutos: TGroupBox;
    DBGProdutos: TDBGrid;
    sbIncluirProdutos: TSpeedButton;
    sbDetalharProdutos: TSpeedButton;
    sbExcluirProdutos: TSpeedButton;
    tsTotais: TTabSheet;
    lbTotalTributos: TLabel;
    EdTotalTributos: TEdit;
    PgControlTotal: TPageControl;
    tsICMS: TTabSheet;
    tsISSQn: TTabSheet;
    tsRetencaoTributos: TTabSheet;
    btnOk: TButton;
    btnFechar: TButton;
    procedure FormCreate(Sender: TObject);
    procedure cbUFDestEnter(Sender: TObject);
    procedure cbemitUFEnter(Sender: TObject);
    procedure cbEmitCidadeEnter(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure cbMunicipioDestEnter(Sender: TObject);
    procedure cbUFDestChange(Sender: TObject);
    procedure cbemitUFChange(Sender: TObject);
    procedure cbPaisEmitenteChange(Sender: TObject);
    procedure cbPaisDestChange(Sender: TObject);

    procedure cbUFChange(Sender: TObject);
    procedure cbMunicipioOcorEnter(Sender: TObject);
  private
    { Private declarations }
    adoUF: TAdoDataSet;
    adoCidades: TAdoDataSet;
  public
    { Public declarations }

  end;

var
  FrmEditaNotaFiscalE: TFrmEditaNotaFiscalE;

implementation

uses u_dmadofinan;
{$R *.dfm}

procedure TFrmEditaNotaFiscalE.FormCreate(Sender: TObject);
var
  adopaises: TAdoDataSet;
begin
  //
  adoUF := TAdoDataSet.Create(self);
  adoUF := DevolveQuery('SELECT DISTINCT UF FROM UF_CIDADE ORDER BY UF',
    dmadofinan.PATH_TRABALHO, '', adoUF);

  adoCidades := TAdoDataSet.Create(self);
  adoCidades := DevolveQuery('SELECT * FROM UF_CIDADE ORDER BY NOME',
    dmadofinan.PATH_TRABALHO, '', adoCidades);

  adopaises := TAdoDataSet.Create(self);

  adopaises := DevolveQuery('SELECT * FROM PAISES ORDER BY NOME',
    dmadofinan.PATH_TRABALHO, '', adopaises);

  cbPaisEmitente.Clear;
  cbPaisDest.Clear;

  cbPaisDest.CharCase := ecUpperCase;
  cbemitUF.CharCase := ecUpperCase;
  cbUFDest.CharCase := ecUpperCase;
  cbUF.CharCase := ecUpperCase;

  adopaises.First;
  while not adopaises.eof do
  begin
    // cbPaisEmitente.Items.Add(adopaises.FieldByName('NOME').asString);
    cbPaisDest.Items.Add(adopaises.FieldByName('NOME').asString);
    adopaises.Next;
  end;

  cbemitUF.Items.Clear;
  cbUF.Items.Clear;

  adoUF.First;
  while not adoUF.eof do
  begin
    cbemitUF.Items.Add(trim(adoUF.FieldByName('UF').asString));
    cbUF.Items.Add(trim(adoUF.FieldByName('UF').asString));
    adoUF.Next;
  end;

  cbPaisEmitente.Text := 'BRASIL';
  cbPaisEmitente.Enabled := false;
  // cbPaisEmitente.OnChange := cbPaisEmitenteChange;
  cbPaisDest.OnChange := cbPaisDestChange;

  cbemitUF.OnChange := cbemitUFChange;
  cbUFDest.OnChange := cbUFDestChange;
  cbUF.OnChange := cbUFChange;

  // cbEmitUF.OnEnter := cbEmitUFEnter;
  cbUFDest.OnEnter := cbUFDestEnter;

  cbEmitCidade.OnEnter := cbEmitCidadeEnter;
  cbMunicipioDest.OnEnter := cbMunicipioDestEnter;
  cbMunicipioOcorrencia.OnEnter := cbMunicipioOcorEnter;

end;

procedure TFrmEditaNotaFiscalE.FormDestroy(Sender: TObject);
begin
  adoCidades.Destroy;
  adoUF.Destroy;
end;

procedure TFrmEditaNotaFiscalE.cbemitUFEnter(Sender: TObject);
begin
  if ((Sender as TComboBox).Items.Count = 0) then
  begin
    if (trim(UPPERCASE(cbPaisEmitente.Text)) = 'BRASIL') then
    begin
      adoUF.First;
      while not adoUF.eof do
      begin
        (Sender as TComboBox).Items.Add(trim(adoUF.FieldByName('UF').asString));
        adoUF.Next;
      end;

    end
    else
      (Sender as TComboBox).Items.Add('EX');
  end;

end;

procedure TFrmEditaNotaFiscalE.cbUFDestEnter(Sender: TObject);
begin
  if ((Sender as TComboBox).Items.Count = 0) then
  begin
    if (trim(UPPERCASE(cbPaisDest.Text)) = 'BRASIL') then
    begin
      adoUF.First;
      while not adoUF.eof do
      begin
        (Sender as TComboBox).Items.Add(trim(adoUF.FieldByName('UF').asString));
        adoUF.Next;
      end;

    end
    else
      (Sender as TComboBox).Items.Add('EX');
  end;

end;

procedure TFrmEditaNotaFiscalE.cbMunicipioDestEnter(Sender: TObject);
begin
  if ((Sender as TComboBox).Items.Count = 0) then
  begin
    if (trim(UPPERCASE(cbUFDest.Text)) <> 'EX') then
    begin
      adoCidades.Filter := 'UF = ' + QuotedStr(cbUFDest.Text);
      adoCidades.Filtered := true;
      while not adoCidades.eof do
      begin
        (Sender as TComboBox)
          .Items.Add(trim(adoCidades.FieldByName('NOME').asString));
        adoCidades.Next;
      end;
      adoCidades.Filtered := false;
    end
    else
      (Sender as TComboBox).Items.Add('Exterior');

  end;

end;

procedure TFrmEditaNotaFiscalE.cbMunicipioOcorEnter(Sender: TObject);
begin
 if ((Sender as TComboBox).Items.Count = 0) then
  begin
    if (trim(UPPERCASE(cbUF.Text)) <> 'EX') then
    begin
      adoCidades.Filter := 'UF = ' + QuotedStr(cbUF.Text);
      adoCidades.Filtered := true;
      while not adoCidades.eof do
      begin
        (Sender as TComboBox)
          .Items.Add(trim(adoCidades.FieldByName('NOME').asString));
        adoCidades.Next;
      end;
      adoCidades.Filtered := false;
    end
    else
      (Sender as TComboBox).Items.Add('Exterior');

  end;
end;

procedure TFrmEditaNotaFiscalE.cbEmitCidadeEnter(Sender: TObject);
begin
  if ((Sender as TComboBox).Items.Count = 0) then
  begin
    if (trim(UPPERCASE(cbemitUF.Text)) <> 'EX') then
    begin
      adoCidades.Filter := 'UF = ' + QuotedStr(cbemitUF.Text);
      adoCidades.Filtered := true;
      while not adoCidades.eof do
      begin
        (Sender as TComboBox)
          .Items.Add(trim(adoCidades.FieldByName('NOME').asString));
        adoCidades.Next;
      end;
      adoCidades.Filtered := false;
    end
    else
      (Sender as TComboBox).Items.Add('Exterior');

  end;
end;

procedure TFrmEditaNotaFiscalE.cbPaisDestChange(Sender: TObject);
begin
  // if cbUFDest.Items.Count = 0 then exit;
  cbUFDest.Items.Clear;
  cbUFDest.ItemIndex := -1;
  cbUFDest.Text := '';
  cbMunicipioDest.Items.Clear;
  cbMunicipioDest.ItemIndex := -1;
  cbMunicipioDest.Text := '';

end;

procedure TFrmEditaNotaFiscalE.cbPaisEmitenteChange(Sender: TObject);
begin
  // if cbEmitUF.Items.Count = 0 then exit;
  cbemitUF.Items.Clear;
  cbemitUF.ItemIndex := -1;
  cbemitUF.Text := '';

  cbEmitCidade.Items.Clear;
  cbEmitCidade.ItemIndex := -1;
  cbEmitCidade.Text := '';

end;

procedure TFrmEditaNotaFiscalE.cbUFChange(Sender: TObject);
begin
  cbMunicipioOcorrencia.Items.Clear;
  cbMunicipioOcorrencia.ItemIndex := -1;
  cbMunicipioOcorrencia.Text := '';
end;

procedure TFrmEditaNotaFiscalE.cbUFDestChange(Sender: TObject);
begin
  cbMunicipioDest.Items.Clear;
  cbMunicipioDest.ItemIndex := -1;
  cbMunicipioDest.Text := '';
end;

procedure TFrmEditaNotaFiscalE.cbemitUFChange(Sender: TObject);
begin
  cbEmitCidade.Items.Clear;
  cbEmitCidade.ItemIndex := -1;
  cbEmitCidade.Text := '';

end;

end.
