unit fMenuCompacto;

interface

uses
  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.Menus, Vcl.ActnList, Vcl.ImgList,
  Vcl.AppEvnts, Vcl.ExtCtrls, Vcl.ComCtrls, Vcl.ToolWin, Vcl.Buttons,ufuncoes,
  System.Actions, System.ImageList;

type
  TFrmMenuCompacto = class(TForm)
    SpeedButton1: TSpeedButton;
    CoolBar1: TCoolBar;
    ToolBar1: TToolBar;
    ToolButton1: TToolButton;
    ToolButton2: TToolButton;
    ToolButton3: TToolButton;
    StatusBar1: TStatusBar;
    MainMenu1: TMainMenu;
    Arquivo1: TMenuItem;
    Diretorios1: TMenuItem;
    Sair1: TMenuItem;
    Planejamento2: TMenuItem;
    Estrutura1: TMenuItem;
    EstruturaOrganizacional1: TMenuItem;
    CatalogodeCulturas1: TMenuItem;
    reas1: TMenuItem;
    LancAreas: TMenuItem;
    Manuteno1: TMenuItem;
    Plantio1: TMenuItem;
    Lanamentos3: TMenuItem;
    ParceriaAgrcola1: TMenuItem;
    CadastroParceiros1: TMenuItem;
    Partilha1: TMenuItem;
    ContaCorrenteParceiros1: TMenuItem;
    UsoInsumoseServios1: TMenuItem;
    ResultadosGlebas1: TMenuItem;
    Producao1: TMenuItem;
    CatalogodeProdutos1: TMenuItem;
    Lancamentos3: TMenuItem;
    ComparaSafras1: TMenuItem;
    ComparaGlebas1: TMenuItem;
    Trabalhos1: TMenuItem;
    TrabalhadoresCLT1: TMenuItem;
    Cadastro1: TMenuItem;
    Lancamentos2: TMenuItem;
    atualizafolha: TMenuItem;
    Relatorios2: TMenuItem;
    Frias2: TMenuItem;
    REscisa: TMenuItem;
    DecimoTerceiro1: TMenuItem;
    EstatisticasTrabalho1: TMenuItem;
    Atualizar1: TMenuItem;
    ProdutividadePrticas1: TMenuItem;
    ProdutividadeTrabalhador1: TMenuItem;
    CliRelatorios1: TMenuItem;
    SEFIPExporta1: TMenuItem;
    TabelasEncargos1: TMenuItem;
    //Relatrios1: TMenuItem;
   // RelatorioEconomico1: TMenuItem;
   // RelatorioRural1: TMenuItem;
   // ComprasPeriodo1: TMenuItem;
   // estoque1: TMenuItem;
   // CategoriasdeItemsdeEstoque1: TMenuItem;
   // cadastrodeItens1: TMenuItem;
   // SaidasdoEstoque1: TMenuItem;
   // EntradaItens1: TMenuItem;
   // TransfDepositos1: TMenuItem;
   // RelatrioDepsitos1: TMenuItem;
    //Gerencial1: TMenuItem;
   // Lanamentos1: TMenuItem;
  //  ClassificaoLanamentos1: TMenuItem;
    Estruturada1: TMenuItem;
    EventosAtividades1: TMenuItem;
    Panorama1: TMenuItem;
    iposdeMovimento1: TMenuItem;
    RelatrioGerencial1: TMenuItem;
    RelatorioEconomico2: TMenuItem;
    RelEconomico20091: TMenuItem;
    Ferramentas1: TMenuItem;
    Importa: TMenuItem;
    ExportaDados: TMenuItem;
    DadosCadastrais1: TMenuItem;
    DadosdeMovimento1: TMenuItem;
    Timer1: TTimer;
    ApplicationEvents1: TApplicationEvents;
    ImageList1: TImageList;
    ActionPrincipal: TActionList;
    Sair: TAction;
    CadParc: TAction;
    CadParceiros: TAction;
    Inicial: TAction;
    PopupMenu1: TPopupMenu;
    InsumosSemanais1: TMenuItem;
    procedure EstruturaOrganizacional1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure Sair1Click(Sender: TObject);
    procedure CadParcExecute(Sender: TObject);
    procedure Cadastro1Click(Sender: TObject);
    procedure Lancamentos2Click(Sender: TObject);
    procedure DadosdeMovimento1Click(Sender: TObject);
    procedure InsumosSemanais1Click(Sender: TObject);
    procedure FormActivate(Sender: TObject);
    //procedure Relatorios2Click(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  FrmMenuCompacto: TFrmMenuCompacto;


implementation
uses fArvoreSetores, ffiltroArvSetores, fsobre,fCLTCAD,fNovofiltrotrab,
  FExportaMovimento,FSaidaInsumosPonto, U_dmAdoFinan;

{$R *.dfm}

procedure TFrmMenuCompacto.Cadastro1Click(Sender: TObject);
begin
  _OpenWindow(TfrmCLTCAD, frmCLTCAD);
end;

procedure TFrmMenuCompacto.CadParcExecute(Sender: TObject);
begin
FrmSobre.Show()
end;

procedure TFrmMenuCompacto.DadosdeMovimento1Click(Sender: TObject);
begin
  _OpenWindow(TFrmExportaMovimento,FrmExportaMovimento);
end;

procedure TFrmMenuCompacto.EstruturaOrganizacional1Click(Sender: TObject);
begin
 _OpenWindow(TFrmFiltroArvSetores, FrmFiltroArvSetores);
end;

procedure TFrmMenuCompacto.FormActivate(Sender: TObject);
begin
    if dmAdoFinan = nil then
     begin
        Application.CreateForm(TdmAdoFinan, dmAdoFinan);
     end;
end;

procedure TFrmMenuCompacto.FormCreate(Sender: TObject);
var
Companhia : string;
begin
   Companhia := 'M.Libanio Agrícola S.A.';
   if Companhia <> '' then
      Caption := companhia + '- Sistema Integrado de Informaçoes Gerenciais';


   Caption := Caption + ' VERSÃO COMPACTA ';



end;

procedure TFrmMenuCompacto.InsumosSemanais1Click(Sender: TObject);
begin
 _OpenWindow(TFrmSaidaInsumosPonto,FrmSaidaInsumosPonto);
end;

procedure TFrmMenuCompacto.Lancamentos2Click(Sender: TObject);
begin
 _OpenWindow(TFrmNovoFiltroTrab, FrmNovoFiltroTRab);

end;



procedure TFrmMenuCompacto.Sair1Click(Sender: TObject);
begin
close;
end;

end.
