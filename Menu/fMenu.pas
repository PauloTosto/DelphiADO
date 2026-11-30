unit fMenu;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,ufuncoes,
  Menus, ExtCtrls, ComCtrls, ToolWin, ActnList, ImgList, AppEvnts, registry,
  Buttons, DB, printers,  StdCtrls,funcoes_server,adodb,
  System.Actions,funcoes_conversao, System.ImageList;// RpDefine, RpRave;                       //DBTables,nTable1, funcoes
               //dbfuncoes,
type
  TPassThroughData = record
   nLen: Integer;
   Data: array[0..255] of Byte;
  end;

  TfrmMenu = class(TForm)
    MainMenu1: TMainMenu;
    Arquivo1: TMenuItem;
    Sair1: TMenuItem;
    CoolBar1: TCoolBar;
    Timer1: TTimer;
    ApplicationEvents1: TApplicationEvents;
    ImageList1: TImageList;
    ActionPrincipal: TActionList;
    Sair: TAction;
    CadParceiros: TAction;
    CadParc: TAction;
    Ferramentas1: TMenuItem;
    Relatrios1: TMenuItem;
    RelatorioEconomico1: TMenuItem;
    ParceriaAgrcola1: TMenuItem;
    Partilha1: TMenuItem;
    CadastroParceiros1: TMenuItem;
    EstruturaOrganizacional1: TMenuItem;
    OrdensdeVendaParceiros1: TMenuItem;
    Disponibiliade1: TMenuItem;
    NFParceiros1: TMenuItem;
    ContaCorrenteParceiros1: TMenuItem;
    RelatorioRural1: TMenuItem;
    Diretorios1: TMenuItem;
    Contabil1: TMenuItem;
    reas1: TMenuItem;
    LancAreas: TMenuItem;
    Manuteno1: TMenuItem;
    ComprasPeriodo1: TMenuItem;
    PagareReceber1: TMenuItem;
    Financeiro2: TMenuItem;
    PlanoContas: TMenuItem;
    Trabalhos1: TMenuItem;
    TrabalhadoresCLT1: TMenuItem;
    Lancamentos2: TMenuItem;
    Producao1: TMenuItem;
    Lancamentos3: TMenuItem;
    Relatorios2: TMenuItem;
    Cadastro1: TMenuItem;
    TabelasEncargos1: TMenuItem;
    CatalogodeProdutos1: TMenuItem;
    CatalogodeCulturas1: TMenuItem;
    estoque1: TMenuItem;
    cadastrodeItens1: TMenuItem;
    SaidasdoEstoque1: TMenuItem;
    Frias2: TMenuItem;
    DecimoTerceiro1: TMenuItem;
    Gerencial1: TMenuItem;
    Inicial: TAction;
    ToolBar1: TToolBar;
    ToolButton1: TToolButton;
    ToolButton3: TToolButton;
    StatusBar1: TStatusBar;
    ToolButton2: TToolButton;
    SpeedButton1: TSpeedButton;
    ClassificaoLanamentos1: TMenuItem;
    ComparaSafras1: TMenuItem;
    ComparaGlebas1: TMenuItem;
    Estruturada1: TMenuItem;
    Panorama1: TMenuItem;
    Estrutura1: TMenuItem;
    Planejamento2: TMenuItem;
    EventosAtividades1: TMenuItem;
    RelatrioGerencial1: TMenuItem;
    Contabilidade1: TMenuItem;
    Transferencias1: TMenuItem;
    Plantio1: TMenuItem;
    Lanamentos3: TMenuItem;
    AlteraCRsemBloco1: TMenuItem;
    UsoInsumoseServios1: TMenuItem;
    PlanodeContasGerencial1: TMenuItem;
    CategoriasdeItemsdeEstoque1: TMenuItem;
    AjusteCCParcerias1: TMenuItem;
    VendasParceria1: TMenuItem;
    TransfDepositos1: TMenuItem;
    RelatrioDepsitos1: TMenuItem;
    RelaoGerenciaxContabil1: TMenuItem;
    iposdeMovimento1: TMenuItem;
    RelaoGerencialxContbil1: TMenuItem;
    NFiscaisProduo1: TMenuItem;
    NFiscaisProduo2: TMenuItem;
    ContratosVendas1: TMenuItem;
    Estabelecimentos1: TMenuItem;
    FirmasCompradoras1: TMenuItem;
    RelatorioEconomico2: TMenuItem;
    PrepareRateio1: TMenuItem;
    LanamentoRateio1: TMenuItem;
    Rateio1: TMenuItem;
    ExportaDados: TMenuItem;
    Importa: TMenuItem;
    Servidor_Setor_Cadastrais: TMenuItem;
    Setor_Servidor_movimento: TMenuItem;
    ResultadosGlebas1: TMenuItem;
    PopupMenu1: TPopupMenu;
    CheckSdoVendas1: TMenuItem;
    AjusteContratosProdutoxFechas1: TMenuItem;
    FazendaContab1: TMenuItem;
    EntradaItens1: TMenuItem;
    RelEconomico20091: TMenuItem;
    CliRelatorios1: TMenuItem;
    EstatisticasTrabalho1: TMenuItem;
    Atualizar1: TMenuItem;
    ProdutividadePrticas1: TMenuItem;
    ProdutividadeTrabalhador1: TMenuItem;
    RainForestSetores1: TMenuItem;
    PreoMedioVendas1: TMenuItem;
    AlteraTabelasID1: TMenuItem;
    esteFiltro1: TMenuItem;
    atualizafolha: TMenuItem;
    SEFIPExporta1: TMenuItem;
    REscisa: TMenuItem;
    BlocosVelhosNovos1: TMenuItem;
    RaisExporta: TMenuItem;
    Salarios: TMenuItem;
    FeriasPassivo: TMenuItem;
    MySqltoDBF1: TMenuItem;
    SQLite1: TMenuItem;
    Android_root: TMenuItem;
    Recall1: TMenuItem;
    CacauClassificao1: TMenuItem;
    AjusteLanamentosGerencial1: TMenuItem;
    LancamentoSimples: TMenuItem;
    RazoGerencial1: TMenuItem;
    AtualizaAlmoxarifadoCMedio1: TMenuItem;
    novatransferencia: TMenuItem;
    CltCodigos1: TMenuItem;
    Acomp_Orçamento: TMenuItem;
    esteNfxml1: TMenuItem;
    GeraTabelaNMC1: TMenuItem;
    riagemCacau1: TMenuItem;
    InformesCacauEspecial1: TMenuItem;
    menuItem_Cria_Triagem_Mov: TMenuItem;
    novissimo: TMenuItem;
    GerarNFe: TMenuItem;
    LeiaExcelDBF1: TMenuItem;
    NFiscaisProduoNew1: TMenuItem;
    Relatorio_Lotes: TMenuItem;
    menuBancoHoras: TMenuItem;
    Rastreabilidade1: TMenuItem;
    ContratoseLotes1: TMenuItem;
    Certificaes1: TMenuItem;
    QualificaLote1: TMenuItem;
    ajustesPeso: TMenuItem;
    ComplentoContrato1: TMenuItem;
    AjustesInternos1: TMenuItem;
    LancamentoAjustes1: TMenuItem;
    CalculeAjusteInterno1: TMenuItem;
    ransfNovasContasdoPlacon1: TMenuItem;
    InsumopeloPonto: TMenuItem;
    xpServidor_Setor: TMenuItem;
    xpSetor_Servidor: TMenuItem;
    IP_SETORES_Servidor: TMenuItem;
    IP_Servidor_Setores: TMenuItem;
    IP_Serv_Setor: TMenuItem;
    IP_Serv_Set_Cadastros: TMenuItem;
    servidor_setor_movimento: TMenuItem;
    exportasocadastro: TMenuItem;
    Balanco: TMenuItem;
    menuDiario: TMenuItem;
    fert_geral: TMenuItem;
    ImportaExcel1: TMenuItem;
    esteCLTsalarios1: TMenuItem;
    estandoAssincCalls1: TMenuItem;
    RelatorioAtividadesCLTPONTO1: TMenuItem;
    estandoclientesXML1: TMenuItem;
    testapi: TMenuItem;
    ConfiguraoXML1: TMenuItem;
    trnsMOVIN: TMenuItem;
    CheckConformidadeDados1: TMenuItem;
    GruposServicosConformidade: TMenuItem;
    SqlServerExportaeImporta1: TMenuItem;
    Exporta1: TMenuItem;
    Importa1: TMenuItem;
    EscritorioFazenda1: TMenuItem;
    DadosCadastro1: TMenuItem;
    SoMovimentos1: TMenuItem;
    Relatrio1: TMenuItem;
    procedure Sair1Click(Sender: TObject);
    procedure Timer1Timer(Sender: TObject);
    procedure ApplicationEvents1Hint(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure CadParcExecute(Sender: TObject);
    procedure SobreClick(Sender: TObject);
    procedure Partilha1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure RelatorioEconomico1Click(Sender: TObject);
    procedure PlanoContasClick(Sender: TObject);
    procedure EstruturaOrganizacional1Click(Sender: TObject);
    procedure ContaCorrenteParceiros1Click(Sender: TObject);
    procedure OrdensdeVendaParceiros1Click(Sender: TObject);
    procedure Disponibiliade1Click(Sender: TObject);
    procedure NFParceiros1Click(Sender: TObject);
    procedure ComparaSafra1Click(Sender: TObject);
    procedure ComparaGlebas1Click(Sender: TObject);
    procedure RelatorioRural1Click(Sender: TObject);
    procedure Diretorios1Click(Sender: TObject);
    procedure ChequeClick(Sender: TObject);
    procedure FriasClick(Sender: TObject);
    procedure DecimoClick(Sender: TObject);
    procedure LancAreasClick(Sender: TObject);
    procedure Manuteno1Click(Sender: TObject);
//    procedure Extratos1Click(Sender: TObject);
//    procedure Programas1Click(Sender: TObject);
//    procedure Previso1Click(Sender: TObject);
//    procedure LanamentosporCategoria1Click(Sender: TObject);
    procedure EstruturaCusto1Click(Sender: TObject);
    procedure SomatorioNFs1Click(Sender: TObject);
    procedure ComprasPeriodo1Click(Sender: TObject);
    procedure teste1Click(Sender: TObject);
    procedure Cascata1Click(Sender: TObject);
    procedure PagareReceber1Click(Sender: TObject);
    procedure Financeiro2Click(Sender: TObject);
    procedure ClassificaoLanamentos1Click(Sender: TObject);
   // procedure Lancamentos1Click(Sender: TObject);
    procedure Lancament1Click(Sender: TObject);
    procedure Lancamentos2Click(Sender: TObject);
    procedure Lancamentos3Click(Sender: TObject);
    procedure RelServicosClick(Sender: TObject);
    procedure Relatorios1Click(Sender: TObject);
    procedure Relatorios2Click(Sender: TObject);
    procedure Cadastro1Click(Sender: TObject);
   // procedure cadastClick(Sender: TObject);
    procedure TabelasEncargos1Click(Sender: TObject);
    procedure CatalogodeProdutos1Click(Sender: TObject);
    procedure CatalogodeCulturas1Click(Sender: TObject);
    procedure cadastrodeItens1Click(Sender: TObject);
    procedure SaidasdoEstoque1Click(Sender: TObject);
//    procedure ReconstruoAuxFin1Click(Sender: TObject);
//    procedure novasTabelas1Click(Sender: TObject);
//    procedure Lanamentos1Click(Sender: TObject);
//    procedure InicialUpdate(Sender: TObject);
//    procedure InicialExecute(Sender: TObject);
//    procedure Adiantamentos1Click(Sender: TObject);
//    procedure Lanamentos2Click(Sender: TObject);
//    procedure CadastroAvulso1Click(Sender: TObject);
//    procedure MudeDOSWindowsPontoseRecibos1Click(Sender: TObject);
    procedure EventosAtividades1Click(Sender: TObject);
    procedure RelatrioGerencial1Click(Sender: TObject);
    procedure Transferencias1Click(Sender: TObject);
    procedure Lanamentos3Click(Sender: TObject);
    procedure AlteraCRsemBloco1Click(Sender: TObject);
    procedure UsoInsumoseServios1Click(Sender: TObject);
    procedure Resciso1Click(Sender: TObject);
    procedure PlanodeContasGerencial1Click(Sender: TObject);
    procedure CategoriasdeItemsdeEstoque1Click(Sender: TObject);
    procedure AjusteCCParcerias1Click(Sender: TObject);
    procedure VendasParceria1Click(Sender: TObject);
    procedure TransfDepositos1Click(Sender: TObject);
    procedure RelatrioDepsitos1Click(Sender: TObject);
//    procedure PreencheHistricoContabilGerencial1Click(Sender: TObject);
    procedure iposdeMovimento1Click(Sender: TObject);
    procedure RelaoGerencialxContbil1Click(Sender: TObject);
    procedure RelaoGerenciaxContabil1Click(Sender: TObject);
//    procedure NFiscaisxItensFiscais1Click(Sender: TObject);
    procedure NFiscaisProduo2Click(Sender: TObject);
    procedure ContratosVendas1Click(Sender: TObject);
    procedure Estabelecimentos1Click(Sender: TObject);
    procedure FirmasCompradoras1Click(Sender: TObject);
    procedure RelatorioEconomico2Click(Sender: TObject);
    procedure PrepareRateio1Click(Sender: TObject);
    procedure LanamentoRateio1Click(Sender: TObject);
//    procedure AcerteServico1Click(Sender: TObject);
//    procedure AcertaModeloServio1Click(Sender: TObject);
//    procedure NovoRelatorioPrevisto1Click(Sender: TObject);
    procedure NovoLancamento1Click(Sender: TObject);
    procedure ImportaClick(Sender: TObject);
    procedure Servidor_Setor_CadastraisClick(Sender: TObject);
    procedure Setor_Servidor_movimentoClick(Sender: TObject);
    procedure ResultadosGlebas1Click(Sender: TObject);
    procedure CheckSdoVendas1Click(Sender: TObject);
    procedure AjusteContratosProdutoxFechas1Click(Sender: TObject);
    procedure FazendaContab1Click(Sender: TObject);
    procedure EntradaItens1Click(Sender: TObject);
    procedure RelEconomico20091Click(Sender: TObject);
    procedure Atualizar1Click(Sender: TObject);
    procedure ProdutividadePrticas1Click(Sender: TObject);
    procedure ProdutividadeTrabalhador1Click(Sender: TObject);
    procedure RainForestSetores1Click(Sender: TObject);
    procedure PreoMedioVendas1Click(Sender: TObject);
//    procedure AlteraTabelasID1Click(Sender: TObject);
    procedure esteFiltro1Click(Sender: TObject);
    procedure atualizafolhaClick(Sender: TObject);
    procedure SEFIPExporta1Click(Sender: TObject);
    procedure REscisaClick(Sender: TObject);
    procedure BlocosVelhosNovos1Click(Sender: TObject);
    procedure RaisExportaClick(Sender: TObject);
    procedure SalariosClick(Sender: TObject);
    procedure FeriasPassivoClick(Sender: TObject);
    procedure MySqltoDBF1Click(Sender: TObject);
    procedure SQLite1Click(Sender: TObject);
    procedure Android_rootClick(Sender: TObject);
    procedure Recall1Click(Sender: TObject);
    procedure CacauClassificao1Click(Sender: TObject);
    procedure AjusteLanamentosGerencial1Click(Sender: TObject);
    procedure LancamentoSimplesClick(Sender: TObject);
    procedure RazoGerencial1Click(Sender: TObject);
    procedure AtualizaAlmoxarifadoCMedio1Click(Sender: TObject);
    procedure novatransferenciaClick(Sender: TObject);
    procedure CltCodigos1Click(Sender: TObject);
    procedure Acomp_OrçamentoClick(Sender: TObject);
    procedure esteNfxml1Click(Sender: TObject);
    procedure GeraTabelaNMC1Click(Sender: TObject);
    procedure InformesCacauEspecial1Click(Sender: TObject);
    procedure menuItem_Cria_Triagem_MovClick(Sender: TObject);
    procedure novissimoClick(Sender: TObject);
    procedure GerarNFeClick(Sender: TObject);
    procedure LeiaExcelDBF1Click(Sender: TObject);
    procedure NFiscaisProduoNew1Click(Sender: TObject);
    procedure Relatorio_LotesClick(Sender: TObject);
    procedure menuBancoHorasClick(Sender: TObject);
    procedure ContratoseLotes1Click(Sender: TObject);
    procedure Certificaes1Click(Sender: TObject);
    procedure QualificaLote1Click(Sender: TObject);
    procedure FormClose(Sender: TObject; var Action: TCloseAction);
    procedure ComplentoContrato1Click(Sender: TObject);
    procedure AjustesInternos1Click(Sender: TObject);
    procedure LancamentoAjustes1Click(Sender: TObject);
    procedure CalculeAjusteInterno1Click(Sender: TObject);
    procedure ransfNovasContasdoPlacon1Click(Sender: TObject);
    procedure InsumopeloPontoClick(Sender: TObject);
    procedure IP_Serv_SetorClick(Sender: TObject);
    procedure servidor_setor_movimentoClick(Sender: TObject);
    procedure IP_Servidor_SetoresClick(Sender: TObject);
    procedure exportasocadastroClick(Sender: TObject);
    procedure IP_Serv_Set_CadastrosClick(Sender: TObject);
    procedure BalancoClick(Sender: TObject);
    procedure menuDiarioClick(Sender: TObject);
    procedure ImportaExcel1Click(Sender: TObject);
    procedure esteCLTsalarios1Click(Sender: TObject);
    procedure estandoAssincCalls1Click(Sender: TObject);
    procedure RelatorioAtividadesCLTPONTO1Click(Sender: TObject);
    procedure estandoclientesXML1Click(Sender: TObject);
    procedure testapiClick(Sender: TObject);
    procedure ConfiguraoXML1Click(Sender: TObject);
    procedure trnsMOVINClick(Sender: TObject);
    procedure CheckConformidadeDados1Click(Sender: TObject);
    procedure GruposServicosConformidadeClick(Sender: TObject);
    procedure DadosCadastro1Click(Sender: TObject);
    procedure SoMovimentos1Click(Sender: TObject);
    procedure Relatrio1Click(Sender: TObject);
  private
    { Private declarations }
//    function ExisteTodosDiretorios(DataSet : TDataSet) : Boolean;
//    Function AbreSistema:Boolean;
    //Function ManejeTabelaGeral(gdatabase:TDataBase;oTable:TTable):Boolean;

  public
    { Public declarations }
    PrimeiraVez : boolean;
  end;
//  procedure NovoProcesso(tdir,tdir2:string);


var
  frmMenu: TfrmMenu;

implementation
      //
uses  //selPar,
   //Parc2_Cto,
   fSobre, SelPartilha,
    //Reindexar,    Decisao, SelEconomico,
   // Rede,
  // FPlanilhaExc,
   SelFerias,   FCCParceiro,
  FSselOrdemParc, fDisponivel,
  //FselParcFis,
  fcompara,
   fseldecimo, fAreas,
   // fQuadraSetor,
    //fprevprg,
    FrmNovoModelo,
  //fConsEventos, fRelCompras,
  fPgrc, fFiltroPgrc,
  ffiltrofinan, ArvorePlacon, FArvoreItems,
//   fFiltroProd,
  FRelCLT,
   FCLTCad, fArvoreInss, fcatProd, FCultura,
  FCadEstoque, FFiltroEstMov,
    fServ, FRelProv, fPlantio,
  //FAltGleba,
  FInsParc,  //fimportaPlano,
  ffiltroArvSetores,
  fClassMat, //fArvoreLink, ffiltroArvLink,
  //FVendasParceiro,
  FFiltroEstTransf_old, fRelDeposito, //fLigaGerCon,
  FTipoMov,
   fFiltroVendas, fFirmas, fEstabel,  FModAprop2, // fSelCompleto,
  fFiltroRateio,  FExporta, FImporta,
  FExportaMovimento,// fCompResult, //FVQuemRende, FVQUEM_REL1, FVQUEM_RELTRAB,
  //FCheckVendasParc,UAjusteParceria_Produto_Fecha,
  FEdiFaz_plano,
  FFiltroEstMov_entrada, FSel3Completo, //FCCAjusteParceiro, frain,
  fMediaPreco, //teste_filtro,
  fatualizaFolha, fExportaSEFIP,u_dmadofinan,
  frescisaonovo, fMudaBlocos,fExportaRAIS, fcltSalarios, FPassivotrab,
 fProdTipo,
  fAlteraTabelas, fNovofiltroTrab,frazaogerencial,fatualizaalmox,
  FFiltroEstTransf, fcltCodig, facompanha_orc,fNFxml,fNMC,fFrmTriagem,
   FNewProd, fFiscal,  FExcel_Dbf,
    FNewProd_Rel, fBancoHoras,ffrmrastreamento,fcertificado,
  fComplementoPrecoContrato,fsobra, fComplementoAjustesInternos,
  fTransferePlacon,FSaidaInsumosPonto, FExporta_Servidor_Setor_MOV,
  FImportaMov_Servidor_Setor, FExportaSoCadastro,
  FImportaCadastrais_Servidor_Setor, fBalancoNovo,fdiario, fFertilImportaExcel,
  fDiretoPonto,  fRelPontoSimples,ftesterequest, frmConfFiscal,
  fdadosContabilidade, fconformidade , FrmGrupoServicoConformidade,
  fFiscal_Novo,fsqlExportaSoCadastro, frecall,FSQLExporta_Servidor_Setor_MOV,fRelatorioContabilInsumos;//,
 //  fFiscal_Novo,
 // fFrmCadastro_Cliente;  //fACBr_Componente,
//  ftesteSQL; //SelRural, FSelPrevisto, ffiltroGerencial,fCUBGerencial,
// ftransf_mysql_dbf, ftransf_sqlite,
 //fandroid_root,
{$R *.DFM}


procedure TfrmMenu.Sair1Click(Sender: TObject);
begin
  close;
end;



procedure TfrmMenu.Timer1Timer(Sender: TObject);
begin
statusBar1.Panels[1].Text := TimetoStr(time);
end;

procedure TfrmMenu.ApplicationEvents1Hint(Sender: TObject);
begin
   statusBar1.Panels[0].text := Application.hint;
end;

procedure TfrmMenu.AtualizaAlmoxarifadoCMedio1Click(Sender: TObject);
begin
 // fatualizaalmoxa
   _OpenWindow(TFrmAtualizaAlmox, FrmAtualizaAlmox);
end;

procedure TfrmMenu.FormClose(Sender: TObject; var Action: TCloseAction);
begin
//
 if (dmadofinan.ofinanthread <> nil) then
   if (not dmadofinan.ofinanthread.Finished) then
   begin
    dmadofinan.ofinanthread.Terminate();
     dmadofinan.ofinanthread.WaitFor;
   //  dmadofinan.ofinanthread.Free;
    dmadofinan.ofinanthread := nil;
   end;
Action := CaFree;
end;

procedure TfrmMenu.FormCreate(Sender: TObject);
var
usuario,companhia : string;
begin
   left := 0;
   top := 0 ;

{$IFDEF RENATO}
//   Caption := Caption + ' VERSÃO COMPACTA ';
{$ENDIF}



  primeiravez := true;

end;




procedure TfrmMenu.SairExecute(Sender: TObject);
begin

close;

end;


procedure TfrmMenu.atualizafolhaClick(Sender: TObject);
begin
    _OpenWindow(TfrmAtualizaFolha, frmAtualizaFolha);
end;


procedure TfrmMenu.SalariosClick(Sender: TObject);
begin
  _OpenWindow(TfrmSalarios, frmSalarios);
end;

procedure TfrmMenu.SEFIPExporta1Click(Sender: TObject);
begin
  _OpenWindow(TFrmSEFIP, FrmSEFIP);
end;

procedure TfrmMenu.CadParcExecute(Sender: TObject);
begin
//_OpenWindow(TfrmSelPar, frmSelPar);
end;

procedure TfrmMenu.CalculeAjusteInterno1Click(Sender: TObject);
begin
 _OpenWindow(TfrmAjustesInternos,frmAjustesInternos);
end;

procedure TfrmMenu.SobreClick(Sender: TObject);
begin
    frmSobre.show;
end;

procedure TfrmMenu.Partilha1Click(Sender: TObject);
begin
  _OpenWindow(TfrmSelPartilha, frmSelPartilha);
end;





procedure TfrmMenu.RelatorioAtividadesCLTPONTO1Click(Sender: TObject);
begin

_OpenWindow(TfrmRelPontoSimples, frmRelPontoSimples);
end;

procedure TfrmMenu.RelatorioEconomico1Click(Sender: TObject);
begin
//_OpenWindow(TFrmSelEconom, frmSelEconom);       //frmRateio.Show;

end;

procedure TfrmMenu.PlanoContasClick(Sender: TObject);
begin
  _OpenWindow(TfrmArvorePlacon, frmArvorePlacon);

end;


procedure TfrmMenu.EstruturaOrganizacional1Click(Sender: TObject);
begin
 _OpenWindow(TFrmFiltroArvSetores, FrmFiltroArvSetores);

end;

procedure TfrmMenu.ConfiguraoXML1Click(Sender: TObject);
begin
//
_OpenWindow(TfrmConfXml, frmConfXml);
end;

procedure TfrmMenu.ContaCorrenteParceiros1Click(Sender: TObject);
begin
_OpenWindow(TFrmccParceiro, frmccParceiro);
// frmCCPArceiro.Show;
end;

procedure TfrmMenu.OrdensdeVendaParceiros1Click(Sender: TObject);
begin
 _OpenWindow(TfrmSelOrdemParc,frmSelOrdemParc); //.showmodal;
end;

procedure TfrmMenu.Disponibiliade1Click(Sender: TObject);
begin
//frmDisponivel.Show;
_OpenWindow(TFrmDisponivel, frmDisponivel);
end;

procedure TfrmMenu.NFParceiros1Click(Sender: TObject);
begin
//_OpenWindow(TfrmSelParcFis,frmSelParcFis);
end;

procedure TfrmMenu.novatransferenciaClick(Sender: TObject);
begin
    _OpenWindow(TFrmFiltroEstTransf, FrmFiltroEstTransf);
end;

procedure TfrmMenu.novissimoClick(Sender: TObject);
begin
    _OpenWindow(TFrmNewProd, FrmNewProd);
end;

procedure TfrmMenu.ComparaSafra1Click(Sender: TObject);
begin
//frmCompara.Show;
    _OpenWindow(TfrmCompara, frmCompara);
end;

procedure TfrmMenu.ComplentoContrato1Click(Sender: TObject);
begin
   _OpenWindow(TfrmComplementaPreco, frmComplementaPreco);
end;

procedure TfrmMenu.ComparaGlebas1Click(Sender: TObject);
begin
  // 30/11/2026: tela retirada do projeto (usava TeeChart, que nao esta instalado no Delphi 10.4)

end;

procedure TfrmMenu.RelatorioRural1Click(Sender: TObject);
begin
 // _OpenWindow(TfrmSelRural, frmSelRural); antigo

end;

procedure TfrmMenu.Diretorios1Click(Sender: TObject);
begin
  { frmDiretorios.ShowModal;
   if frmDiretorios.Verifica = false then
   begin
      ShowMessage('Sistema Incompleto');
      if MessageDlg('Continua Assim Mesmo?  ',
         mtConfirmation, [mbYes, mbNo], 0) = mrYes then
      begin
         exit;
      end;
       MessageDlg('Saindo da Aplicação.', mtInformation,
          [mbOk], 0);
      Sair1.Click;
   end;
   }
end;

procedure TfrmMenu.ChequeClick(Sender: TObject);
begin
//  frmCheque.Show;
end;

procedure TfrmMenu.FriasClick(Sender: TObject);
begin
  _OpenWindow(TFSelFerias, fSelFerias);

end;

procedure TfrmMenu.GerarNFeClick(Sender: TObject);
begin
//fACBr_Componente (unit onde está o TForm1)
 // _OpenWindow(TfrmACbrDEMO, frmACbrDEMO);
end;

procedure TfrmMenu.GeraTabelaNMC1Click(Sender: TObject);
begin
   _OpenWindow(TFrmNMC, FrmNMC);
end;

procedure TfrmMenu.GruposServicosConformidadeClick(Sender: TObject);
begin
   _OpenWindow(TFrmGrupoServico, FrmGrupoServico);
end;

procedure TfrmMenu.DadosCadastro1Click(Sender: TObject);
begin
    _OpenWindow(TFrmSqlExportaSoCadastro, FrmSqlExportaSoCadastro);
end;

procedure TfrmMenu.DecimoClick(Sender: TObject);
begin
   _OpenWindow(TFrmSelDecimo, FrmSelDecimo);

end;

procedure TfrmMenu.LancAreasClick(Sender: TObject);
begin
_OpenWindow(TFrmArea,FrmArea);
end;

procedure TfrmMenu.LeiaExcelDBF1Click(Sender: TObject);
begin
 _OpenWindow(TfrmExcel_DBf,frmExcel_DBf);
end;

procedure TfrmMenu.Manuteno1Click(Sender: TObject);
begin
//_OpenWindow(TfrmQuadraSetor,frmQuadraSetor);
end;


procedure TfrmMenu.menuBancoHorasClick(Sender: TObject);
begin
    _OpenWindow(TfrmBancoHoras,FrmBancoHoras);
end;

procedure TfrmMenu.menuDiarioClick(Sender: TObject);
begin
   _OpenWindow(TFrmDiario,FrmDiario);

end;

procedure TfrmMenu.menuItem_Cria_Triagem_MovClick(Sender: TObject);
begin
 // _OpenWindow(TFrmFiltroNovoProd,FrmFiltroNovoProd);
end;

procedure TfrmMenu.MySqltoDBF1Click(Sender: TObject);
begin
 // _OpenWindow(TFrmTransf_MySql_Dbf,FrmTransf_MySql_Dbf);
// connection string para mysql
 //  Provider=MSDASQL.1;Persist Security Info=False;User ID=root;Data Source=Odbc_MySql_5.3;
end;

{procedure TfrmMenu.Programas1Click(Sender: TObject);
begin
  _OpenWindow(TfrmPrevPrg, frmPrevPrg);
 frmPrevPrg.PorSetor := true;

end;
 }
{procedure TfrmMenu.Previso1Click(Sender: TObject);
begin
   _OpenWindow(TfrmPrevisto, frmPrevisto);
//  frmPrevisto.Show;
end;
 }
{procedure TfrmMenu.LanamentosporCategoria1Click(Sender: TObject);
begin
  _OpenWindow(TfrmPrevPrg, frmPrevPrg);
 frmPrevPrg.PorSetor := false;
 frmPrevPrg.Reinicie;

end;
}
procedure TfrmMenu.EstruturaCusto1Click(Sender: TObject);
begin
_OpenWindow(TfrmModelo, frmModelo);
//frmmodelo.showmodal;
end;

procedure TfrmMenu.SomatorioNFs1Click(Sender: TObject);
begin
//  f_consultaEventos.showmodal; // 16.02.2002tirei em
end;

procedure TfrmMenu.SoMovimentos1Click(Sender: TObject);
begin
  _OpenWindow(TFrmSqlExportaMovServidor,FrmSqlExportaMovServidor);
end;

procedure TfrmMenu.SQLite1Click(Sender: TObject);
begin
 //  _OpenWindow(TFrmTransfSqlite, FrmTransfSqlite);
end;

procedure TfrmMenu.ComprasPeriodo1Click(Sender: TObject);
begin
//_OpenWindow(TfrmRelCompras, frmRelCompras);
//frmRelCompras.showmodal;
end;

procedure TfrmMenu.testapiClick(Sender: TObject);
begin
  _OpenWindow(  TfrmTesteRequest,   frmTesteRequest);
end;

procedure TfrmMenu.teste1Click(Sender: TObject);
begin
//frmtestsql.show;
end;

procedure TfrmMenu.Cascata1Click(Sender: TObject);
begin
cASCADE;
end;

procedure TfrmMenu.PagareReceber1Click(Sender: TObject);
begin
_OpenWindow(Tfrmfiltropgrc, frmFiltropgrc);
end;

procedure TfrmMenu.Financeiro2Click(Sender: TObject);
begin
_OpenWindow(Tfrmfiltrofinan, frmFiltroFinan);
end;

procedure TfrmMenu.ClassificaoLanamentos1Click(Sender: TObject);
begin
 _OpenWindow(TfrmArvoreItems, frmArvoreItems);
end;

procedure TfrmMenu.CltCodigos1Click(Sender: TObject);
begin
   _OpenWindow(TFrmCltCodigo, FrmCltCodigo);
end;

{procedure TfrmMenu.Lancamentos1Click(Sender: TObject);
begin
// _OpenWindow(TfrmFiltroAssoc, frmFiltroAssoc);
end;}

procedure TfrmMenu.Lancament1Click(Sender: TObject);
begin
// _OpenWindow(TfrmFiltroCooParc, frmFiltroCooParc);
end;

procedure TfrmMenu.LancamentoAjustes1Click(Sender: TObject);
begin
 _OpenWindow(tFrmSobra,frmsobra);
end;

procedure TfrmMenu.Lancamentos2Click(Sender: TObject);
begin
//   _OpenWindow(TfrmFiltroTrab, frmFiltroTrab);
end;

procedure TfrmMenu.Lancamentos3Click(Sender: TObject);
begin
//   _OpenWindow(TfrmFiltroProd, frmFiltroProd);
end;

procedure TfrmMenu.LancamentoSimplesClick(Sender: TObject);
begin
 _OpenWindow(TfrmNovoFiltroTrab, frmNovoFiltroTrab);
end;

procedure TfrmMenu.RelServicosClick(Sender: TObject);
begin
//  _OpenWindow(TfrmRelCoopParc, frmRelCoopParc);
end;

procedure TfrmMenu.REscisaClick(Sender: TObject);
begin
    _OpenWindow(TfrmrescisaoNovo, frmrescisaoNovo);
end;

procedure TfrmMenu.Relatorios1Click(Sender: TObject);
begin
//  _OpenWindow(TfrmRelAssoc, frmRelAssoc);
end;

procedure TfrmMenu.Relatorios2Click(Sender: TObject);
begin
   _OpenWindow(TfrmRelCLT, frmRelCLT);
end;


procedure TfrmMenu.Relatorio_LotesClick(Sender: TObject);
begin
//
   _OpenWindow(TfrmNewProd_rel, frmNewProd_rel);
end;

procedure TfrmMenu.CacauClassificao1Click(Sender: TObject);
begin
   _OpenWindow(TfrmProdTipo, frmProdTipo);
end;

procedure TfrmMenu.Cadastro1Click(Sender: TObject);
begin
     _OpenWindow(TfrmCLTCAD, frmCLTCAD);
end;

{procedure TfrmMenu.cadastClick(Sender: TObject);
begin
//      _OpenWindow(TfrmAssoc, frmAssoc);
end;
 }
procedure TfrmMenu.TabelasEncargos1Click(Sender: TObject);
begin
      _OpenWindow(TfrmArvoreInss, frmArvoreInss);
end;

procedure TfrmMenu.CatalogodeProdutos1Click(Sender: TObject);
begin
      _OpenWindow(TfrmCatProd, frmCatProd);
end;

procedure TfrmMenu.CatalogodeCulturas1Click(Sender: TObject);
begin
 _OpenWindow(TfrmCultura, frmCultura);
end;

procedure TfrmMenu.cadastrodeItens1Click(Sender: TObject);
begin
 _OpenWindow(TfrmCadEstoque, frmCadEstoque);

end;

procedure TfrmMenu.SaidasdoEstoque1Click(Sender: TObject);
begin
 _OpenWindow(TfrmFiltroEstMov, frmFiltroEstMov);
end;

{procedure TfrmMenu.ReconstruoAuxFin1Click(Sender: TObject);
begin
 dmfinan.ReconstruirAuxFin;

end;
 }
{ procedure TfrmMenu.novasTabelas1Click(Sender: TObject);
begin
dmfinan.Novastabelas;
end;
 }
//procedure TfrmMenu.Lanamentos1Click(Sender: TObject);
//egin
// _OpenWindow(TfrmFiltroGerencial, frmFiltroGerencial);

//end;



procedure TfrmMenu.EventosAtividades1Click(Sender: TObject);
begin
 _OpenWindow(TFrmServ, frmServ);
end;

procedure TfrmMenu.exportasocadastroClick(Sender: TObject);
begin
   _OpenWindow(TFrmExportaSoCadastro, FrmExportaSoCadastro);
end;

procedure TfrmMenu.RelatrioGerencial1Click(Sender: TObject);
begin
 //_OpenWindow(TFrmCubGerencial, FrmCubGerencial);
end;


procedure TfrmMenu.Transferencias1Click(Sender: TObject);
begin
 _OpenWindow(TFrmRElProv, FrmRelProv);
end;

procedure TfrmMenu.trnsMOVINClick(Sender: TObject);
begin
    _OpenWindow(TFrmDadosContabilidade, FrmDadosContabilidade);
end;

procedure TfrmMenu.Lanamentos3Click(Sender: TObject);
begin
  _OpenWindow(TFrmPLantio, FrmPlantio);
end;

procedure TfrmMenu.AlteraCRsemBloco1Click(Sender: TObject);
begin
 //_OpenWindow(TFrmAltGlebas,FrmAltGlebas);
end;

procedure TfrmMenu.UsoInsumoseServios1Click(Sender: TObject);
begin
  _OpenWindow(TFrmInsParc,FrmInsParc);
end;


procedure TfrmMenu.Resciso1Click(Sender: TObject);
begin
//   _OpenWindow(TFrmRescisao,FrmRescisao);
end;

procedure TfrmMenu.PlanodeContasGerencial1Click(Sender: TObject);
begin
    //_OpenWindow(TFrmImpPLano,FrmImpPlano);
end;

procedure TfrmMenu.CategoriasdeItemsdeEstoque1Click(Sender: TObject);
begin
    _OpenWindow(TFrmClassMat,FrmClassMat);

end;



procedure TfrmMenu.Certificaes1Click(Sender: TObject);
begin
  //
   _OpenWindow(TfrmCertificado,frmCertificado);

end;


procedure TfrmMenu.Acomp_OrçamentoClick(Sender: TObject);
begin
//
  _OpenWindow(TFrmAcompanha_Orc,FrmAcompanha_Orc);
end;

procedure TfrmMenu.AjusteCCParcerias1Click(Sender: TObject);
begin
  // _OpenWindow(TFrmCCAjusteParceiro,FrmCCAjusteParceiro);
end;

procedure TfrmMenu.VendasParceria1Click(Sender: TObject);
begin
   //  _OpenWindow(TFrmVendasParceiro,FrmVendasParceiro);
end;

procedure TfrmMenu.TransfDepositos1Click(Sender: TObject);
begin
  _OpenWindow(TFrmFiltroEstTransf_old,FrmFiltroEstTransf_old);
end;

procedure TfrmMenu.Relatrio1Click(Sender: TObject);
begin
    _OpenWindow(TFrmRelatorioContabilInsumos,FrmRelatorioContabilInsumos);
end;

procedure TfrmMenu.RelatrioDepsitos1Click(Sender: TObject);
begin
  _OpenWindow(TFrmRelDeposito,FrmRelDeposito);
end;

procedure TfrmMenu.iposdeMovimento1Click(Sender: TObject);
begin
  _OpenWindow(TFrmTipoMov,FrmTipoMov);
end;

procedure TfrmMenu.IP_Servidor_SetoresClick(Sender: TObject);
begin
_OpenWindow(TFrmImpMov_Serv_Setor,FrmImpMov_Serv_Setor);
end;

procedure TfrmMenu.IP_Serv_SetorClick(Sender: TObject);
begin
//Importação dados movimento do servidor para os setores...
//
_OpenWindow(TFrmImpMov_Serv_Setor,FrmImpMov_Serv_Setor);
//
end;

procedure TfrmMenu.IP_Serv_Set_CadastrosClick(Sender: TObject);
begin
_OpenWindow(TFrmImpCadastrais_Serv_Setor,FrmImpCadastrais_Serv_Setor);
end;

procedure TfrmMenu.Recall1Click(Sender: TObject);
var
frmrecall : TFrmRecall;
begin
  Application.CreateForm(TFrmRecall,frmRecall);
  frmrecall.diretoriomapeado := DmAdoFinan.UD_MAPCLIENTE+'\DADOS';
  frmrecall.ShowModal;

end;

procedure TfrmMenu.RelaoGerencialxContbil1Click(Sender: TObject);
begin
///
  // _OpenWindow(TFrmFiltroArvLink,FrmFiltroArvLink);
//
end;

procedure TfrmMenu.RelaoGerenciaxContabil1Click(Sender: TObject);
begin
 //_OpenWindow(TFrmLigaGerCon,FrmLigaGerCon);
end;

procedure TfrmMenu.NFiscaisProduo2Click(Sender: TObject);
begin
  _OpenWindow(TFrmFiscal,FrmFiscal);
end;


procedure TfrmMenu.NFiscaisProduoNew1Click(Sender: TObject);
begin
  //  _OpenWindow(TFrmFiscal_modificado,FrmFiscal_modificado);
   _OpenWindow(TFrmFiscal_Novo,FrmFiscal_Novo);
end;

procedure TfrmMenu.ContratoseLotes1Click(Sender: TObject);
begin
   _OpenWindow(TFrmRastreamento,FrmRastreamento);
end;

procedure TfrmMenu.ContratosVendas1Click(Sender: TObject);
begin
    _OpenWindow(TFrmFiltroVendas,FrmFiltroVendas);
end;

procedure TfrmMenu.Estabelecimentos1Click(Sender: TObject);
begin
   _OpenWindow(TFrmEstabel,FrmEstabel);
end;

procedure TfrmMenu.FirmasCompradoras1Click(Sender: TObject);
begin
    _OpenWindow(TFrmFirmas,FrmFirmas);
end;

procedure TfrmMenu.RelatorioEconomico2Click(Sender: TObject);
begin
  // _OpenWindow(TFrm2SelCompleto,Frm2SelCompleto);
end;

procedure TfrmMenu.PrepareRateio1Click(Sender: TObject);
begin
    _OpenWindow(TFrmModAprop,FrmModAprop);
end;

procedure TfrmMenu.LanamentoRateio1Click(Sender: TObject);
begin
    _OpenWindow(TFrmFiltroRateio,FrmFiltroRateio);

end;

procedure TfrmMenu.NovoLancamento1Click(Sender: TObject);
begin
//     _OpenWindow(TFrmFiltro2Trab,FrmFiltro2Trab);
end;

procedure TfrmMenu.ImportaClick(Sender: TObject);
begin
  //Do Setor para Escritorio ...
   _OpenWindow(TFrmImporta,FrmImporta);
end;

procedure TfrmMenu.ImportaExcel1Click(Sender: TObject);
begin
  //

 _OpenWindow(TfrmFertilImportaExcel,frmFertilImportaExcel);
end;

procedure TfrmMenu.InformesCacauEspecial1Click(Sender: TObject);
begin
   _OpenWindow(TFrmTriagem,FrmTriagem);
end;

procedure TfrmMenu.InsumopeloPontoClick(Sender: TObject);
begin

  _OpenWindow(TFrmSaidaInsumosPonto,FrmSaidaInsumosPonto);
end;

procedure TfrmMenu.Servidor_Setor_CadastraisClick(Sender: TObject);
begin
    _OpenWindow(TFrmExporta,FrmExporta);
end;

procedure TfrmMenu.servidor_setor_movimentoClick(Sender: TObject);
begin
//
_OpenWindow(TFrmExportaMovServidor,FrmExportaMovServidor);
end;

procedure TfrmMenu.Setor_Servidor_movimentoClick(Sender: TObject);
begin
  _OpenWindow(TFrmExportaMovimento,FrmExportaMovimento);
end;

procedure TfrmMenu.ResultadosGlebas1Click(Sender: TObject);
begin
 //_OpenWindow(TF_CompResult,F_CompResult);
end;


procedure TfrmMenu.CheckConformidadeDados1Click(Sender: TObject);
begin

    _OpenWindow(TFrmConformidade,FrmConformidade);
end;

procedure TfrmMenu.CheckSdoVendas1Click(Sender: TObject);
begin
    //_OpenWindow(TfrmCheckVendasParc,frmCheckVendasParc);
end;

// ligado ao UAjusteParceria_Produto_Fecha
procedure TfrmMenu.AjusteContratosProdutoxFechas1Click(Sender: TObject);
begin
 try
  // Ajuste_Produto;
 except
 end;

end;

procedure TfrmMenu.AjusteLanamentosGerencial1Click(Sender: TObject);
begin
//
   _OpenWindow(TFrmAlteraTabela,FrmAlteraTabela);
end;

procedure TfrmMenu.AjustesInternos1Click(Sender: TObject);
begin
 //

end;

procedure TfrmMenu.FazendaContab1Click(Sender: TObject);
begin
    _OpenWindow(TFrmEdFazPlano,FrmEdFazPlano);
end;


procedure TfrmMenu.FeriasPassivoClick(Sender: TObject);
begin

 _OpenWindow(TFrmPassivoTrabalhista,FrmPassivoTrabalhista);

end;

procedure TfrmMenu.EntradaItens1Click(Sender: TObject);
begin
//
 _OpenWindow(TfrmFiltroEstMov_entrada, frmFiltroEstMov_entrada);
end;


procedure TfrmMenu.RelEconomico20091Click(Sender: TObject);
begin
  _OpenWindow(TFrm3SelCompleto,Frm3SelCompleto);
end;

procedure TfrmMenu.Atualizar1Click(Sender: TObject);
begin
  //_OpenWindow(TFrmVQuemRende,FrmVQuemRende);
end;





procedure TfrmMenu.BalancoClick(Sender: TObject);
begin
//
_OpenWindow(TFrmBalancoNovo,FrmBalancoNovo);
end;

procedure TfrmMenu.BlocosVelhosNovos1Click(Sender: TObject);
begin
 _OpenWindow(TFrmMudaBlocos,FrmMudaBlocos);

end;

procedure TfrmMenu.ProdutividadePrticas1Click(Sender: TObject);
begin
  //_OpenWindow(TFrmVQuem_Rel1,FrmVQuem_Rel1);
end;

procedure TfrmMenu.ProdutividadeTrabalhador1Click(Sender: TObject);
begin
   //_OpenWindow(TFrmVQuem_RelTRAB,FrmVQuem_RelTRAB);
end;

procedure TfrmMenu.QualificaLote1Click(Sender: TObject);
begin
  // 30/11/2026: tela retirada do projeto (usava TeeChart, que nao esta instalado no Delphi 10.4)
end;

procedure TfrmMenu.RainForestSetores1Click(Sender: TObject);
begin
 //  _OpenWindow(TFrmRain,FrmRain);

end;

procedure TfrmMenu.RaisExportaClick(Sender: TObject);
begin
   _OpenWindow(TfrmRAIS,FrmRAIS);
end;

procedure TfrmMenu.ransfNovasContasdoPlacon1Click(Sender: TObject);
begin
  _OpenWindow(TFrmTRansferePLacon,FrmTransferePLacon);
end;

procedure TfrmMenu.RazoGerencial1Click(Sender: TObject);
begin
   _OpenWindow(TFrmRazaoGerencial,FrmRazaoGerencial);
end;

procedure TfrmMenu.PreoMedioVendas1Click(Sender: TObject);
begin
   _OpenWindow(TFrmMediaVendas,FrmMediaVendas);
end;

procedure TfrmMenu.Android_rootClick(Sender: TObject);
begin
//
  //_OpenWindow(TFrmAndroid_Root, FrmAndroid_Root)
end;

procedure TfrmMenu.estandoAssincCalls1Click(Sender: TObject);
begin
  //_OpenWindow(TFrmTestandoAsyncCalls, FrmTestandoAsyncCalls);
end;

procedure TfrmMenu.estandoclientesXML1Click(Sender: TObject);
begin
  //_OpenWindow(TfrmCadastro_Cliente, frmCadastro_Cliente);

end;

procedure TfrmMenu.esteCLTsalarios1Click(Sender: TObject);
begin
  _OpenWindow(TfrmDiretoPonto, frmDiretoPonto);

end;

procedure TfrmMenu.esteFiltro1Click(Sender: TObject);
begin
  //_OpenWindow(Tfrmtestefiltro, frmtestefiltro);

end;



procedure TfrmMenu.esteNfxml1Click(Sender: TObject);
begin
  _OpenWindow(TfrmNFXML, frmNFXML);
end;


end.
