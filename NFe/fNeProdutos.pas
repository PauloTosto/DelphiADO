unit fNeProdutos;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Buttons, Vcl.StdCtrls, Vcl.ComCtrls,
  Vcl.ExtCtrls, Vcl.Grids, Vcl.DBGrids;

type
  TfrmNFe_Produtos = class(TForm)
    Panel1: TPanel;
    Panel2: TPanel;
    PageControl1: TPageControl;
    dsDados_Prod: TTabSheet;
    tsTributos_Prod: TTabSheet;
    GroupBox1: TGroupBox;
    lbCodigoProd: TLabel;
    edCodigoProd: TEdit;
    spPesquisarProdutos: TSpeedButton;
    lbDescricaoProd: TLabel;
    edDescricaoProd: TEdit;
    lbNCM: TLabel;
    edNCM: TEdit;
    lbExTipi: TLabel;
    edExTipi: TEdit;
    lbCFOP: TLabel;
    cbCFOP: TComboBox;
    lbUnComercial: TLabel;
    edUnComercial: TEdit;
    lbQuantComercial: TLabel;
    edQuantComercial: TEdit;
    lbValorUnitComercial: TLabel;
    edValorUnitComercial: TEdit;
    lbUnitTrib: TLabel;
    Edit1: TEdit;
    lbQuantTrib: TLabel;
    edQuantTrib: TEdit;
    lbValorUNitTrib: TLabel;
    edValorUnitTrib: TEdit;
    Label1: TLabel;
    Label2: TLabel;
    edTotSeguro: TEdit;
    edEAN: TEdit;
    Label3: TLabel;
    Label4: TLabel;
    EdDesconto: TEdit;
    edEANTrib: TEdit;
    EdTotFrete: TEdit;
    EdOutrasDespesas: TEdit;
    Label5: TLabel;
    Label6: TLabel;
    Label7: TLabel;
    edValorTotalProduto: TEdit;
    cbValorTotalBruto: TCheckBox;
    Label8: TLabel;
    edPedidoCompra: TEdit;
    Label9: TLabel;
    edNumeroItemPedidoCompra: TEdit;
    Label10: TLabel;
    edNumeroControleFCI: TEdit;
    Label11: TLabel;
    cbProdutoEspecifico: TComboBox;
    gbNVE: TGroupBox;
    cbNVESelecionarTodos: TCheckBox;
    DBGNVE: TDBGrid;
    sbIncluirNVE: TSpeedButton;
    sbDetalharNVE: TSpeedButton;
    sbExcluirNVE: TSpeedButton;
    btnOk: TButton;
    btnFechar: TButton;
    gbTributos: TGroupBox;
    lbValorTotalTributos: TLabel;
    edValorTotalTributos: TEdit;
    rgTipoTributo: TRadioGroup;
    pgTributos: TPageControl;
    tsICMS: TTabSheet;
    tsIPI: TTabSheet;
    tsPIS: TTabSheet;
    tsCOFINS: TTabSheet;
    tsImpostoImporta: TTabSheet;
    tsISSQN: TTabSheet;
    tsImpostoDevolvido: TTabSheet;
    lbRegime: TLabel;
    cbRegimeTributario: TComboBox;
    gbTributacaoNormal: TGroupBox;
    lbSituacaoTributaria: TLabel;
    cbSituacaoTributaria: TComboBox;
    lbOrigemTributacaoNormal: TLabel;
    cbOrigemTributacaoNormal: TComboBox;
    gbVariavel: TGroupBox;
    tsInformaAdcionais: TTabSheet;
    memoInformaAdcionais: TMemo;
    tsDeclaraImporta: TTabSheet;
    tsExportacoes: TTabSheet;
    gbExportacao: TGroupBox;
    cbExporta: TCheckBox;
    DBGrid1: TDBGrid;
    SpeedButton1: TSpeedButton;
    SpeedButton2: TSpeedButton;
    SpeedButton3: TSpeedButton;
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  frmNFe_Produtos: TfrmNFe_Produtos;

implementation

{$R *.dfm}

end.
