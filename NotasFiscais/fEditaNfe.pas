unit fEditaNfe;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.ComCtrls, Vcl.StdCtrls, Vcl.ExtCtrls,
  Vcl.Mask, Vcl.Buttons, Vcl.Grids, Vcl.DBGrids;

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
    edLogradouro: TEdit;
    ednumerologradouro: TEdit;
    edComplemento: TEdit;
    edBairro: TEdit;
    meCEP: TMaskEdit;
    cbUFEmitente: TComboBox;
    cbMunicipioEmitente: TComboBox;
    cbPaisEmitente: TComboBox;
    edtelefoneEmitente: TEdit;
    GroupBox2: TGroupBox;
    lbCNPJ: TLabel;
    lbRazaoSocial: TLabel;
    lbNomeFantasia: TLabel;
    lbInscricaoEstadual: TLabel;
    lbInscEstSubs: TLabel;
    lbInscMunicipal: TLabel;
    lbCNAE: TLabel;
    Label2: TLabel;
    edCNPJ: TEdit;
    edRazaoSocial: TEdit;
    edNomeFantasia: TEdit;
    edInscricaoEstadual: TEdit;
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
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmEditaNotaFiscalE: TFrmEditaNotaFiscalE;

implementation

{$R *.dfm}

end.
