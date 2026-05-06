unit fMenu;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Menus, ExtCtrls, ComCtrls, ToolWin, ActnList, ImgList, AppEvnts, DBTables,nTable1, funcoes,registry,ufuncoes,
  Buttons, DB, dbfuncoes, funcoes_trab, StdCtrls;// RpDefine, RpRave;

type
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
    ReindexiodeTabelas1: TMenuItem;
    PLanilhaExc: TMenuItem;
    Relatrios1: TMenuItem;
    RelatorioEconomico1: TMenuItem;
    CooTraBsRelatorio1: TMenuItem;
    ParceriaAgrcola1: TMenuItem;
    FolhaInvestimentos1: TMenuItem;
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
    Planejamento1: TMenuItem;
    Programas1: TMenuItem;
    Previso1: TMenuItem;
    LanamentosporCategoria1: TMenuItem;
    ComprasPeriodo1: TMenuItem;
    PagareReceber1: TMenuItem;
    Financeiro2: TMenuItem;
    PlanoContas: TMenuItem;
    Trabalhos1: TMenuItem;
    Associados1: TMenuItem;
    Lancamentos1: TMenuItem;
    CooperativaParceiros1: TMenuItem;
    Lancament1: TMenuItem;
    TrabalhadoresCLT1: TMenuItem;
    Lancamentos2: TMenuItem;
    Producao1: TMenuItem;
    Lancamentos3: TMenuItem;
    RelServicos: TMenuItem;
    Relatorios1: TMenuItem;
    Relatorios2: TMenuItem;
    RecibosdeTerceiros1: TMenuItem;
    Cadastro1: TMenuItem;
    cadast: TMenuItem;
    TabelasEncargos1: TMenuItem;
    CatalogodeProdutos1: TMenuItem;
    CatalogodeCulturas1: TMenuItem;
    estoque1: TMenuItem;
    cadastrodeItens1: TMenuItem;
    SaidasdoEstoque1: TMenuItem;
    novasTabelas1: TMenuItem;
    Frias2: TMenuItem;
    DecimoTerceiro1: TMenuItem;
    Gerencial1: TMenuItem;
    Lanamentos1: TMenuItem;
    Inicial: TAction;
    Adiantamentos1: TMenuItem;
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
    Avulsos1: TMenuItem;
    Lanamentos2: TMenuItem;
    CadastroAvulso1: TMenuItem;
    MudeDOSWindowsPontoseRecibos1: TMenuItem;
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
    PreencheHistricoContabilGerencial1: TMenuItem;
    RelaoGerenciaxContabil1: TMenuItem;
    iposdeMovimento1: TMenuItem;
    RelaoGerencialxContbil1: TMenuItem;
    NFiscaisxItensFiscais1: TMenuItem;
    NFiscaisProduo1: TMenuItem;
    NFiscaisProduo2: TMenuItem;
    ContratosVendas1: TMenuItem;
    Estabelecimentos1: TMenuItem;
    FirmasCompradoras1: TMenuItem;
    RelatorioEconomico2: TMenuItem;
    PrepareRateio1: TMenuItem;
    LanamentoRateio1: TMenuItem;
    Rateio1: TMenuItem;
    AcerteServico1: TMenuItem;
    AcertaModeloServio1: TMenuItem;
    ExportaDados: TMenuItem;
    Importa: TMenuItem;
    DadosCadastrais1: TMenuItem;
    DadosdeMovimento1: TMenuItem;
    ransfCCorrente1: TMenuItem;
    ResultadosGlebas1: TMenuItem;
    PopupMenu1: TPopupMenu;
    CheckSdoVendas1: TMenuItem;
    AjusteContratosProdutoxFechas1: TMenuItem;
    FazendaContab1: TMenuItem;
    EnumeraoCLT1: TMenuItem;
    EntradaItens1: TMenuItem;
    CompacteCLTADIAN1: TMenuItem;
    RelEconomico20091: TMenuItem;
    CompacteCLTFOLHA1: TMenuItem;
    CliRelatorios1: TMenuItem;
    EstatisticasTrabalho1: TMenuItem;
    Atualizar1: TMenuItem;
    ProdutividadePrticas1: TMenuItem;
    ProdutividadeTrabalhador1: TMenuItem;
    RainForestSetores1: TMenuItem;
    PreoMedioVendas1: TMenuItem;
    AlteraTabelasID1: TMenuItem;
    esteFiltro1: TMenuItem;
    procedure Sair1Click(Sender: TObject);
    procedure Timer1Timer(Sender: TObject);
    procedure ApplicationEvents1Hint(Sender: TObject);
    procedure SairExecute(Sender: TObject);
    procedure CadParcExecute(Sender: TObject);
    procedure SobreClick(Sender: TObject);
    procedure Partilha1Click(Sender: TObject);
    procedure FolhaPag1Click(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure RelatorioEconomico1Click(Sender: TObject);
    procedure PlanoContasClick(Sender: TObject);
    procedure CooTraBsRelatorio1Click(Sender: TObject);
    procedure PLanilhaExcClick(Sender: TObject);
    procedure Trabalho1Click(Sender: TObject);
    procedure Financeiro1Click(Sender: TObject);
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
    procedure Programas1Click(Sender: TObject);
    procedure Previso1Click(Sender: TObject);
    procedure LanamentosporCategoria1Click(Sender: TObject);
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
    procedure RecibosdeTerceiros1Click(Sender: TObject);
    procedure Cadastro1Click(Sender: TObject);
   // procedure cadastClick(Sender: TObject);
    procedure TabelasEncargos1Click(Sender: TObject);
    procedure CatalogodeProdutos1Click(Sender: TObject);
    procedure CatalogodeCulturas1Click(Sender: TObject);
    procedure cadastrodeItens1Click(Sender: TObject);
    procedure SaidasdoEstoque1Click(Sender: TObject);
    procedure ReconstruoAuxFin1Click(Sender: TObject);
    procedure novasTabelas1Click(Sender: TObject);
    procedure Lanamentos1Click(Sender: TObject);
    procedure InicialUpdate(Sender: TObject);
    procedure InicialExecute(Sender: TObject);
    procedure Adiantamentos1Click(Sender: TObject);
    procedure Lanamentos2Click(Sender: TObject);
    procedure CadastroAvulso1Click(Sender: TObject);
    procedure MudeDOSWindowsPontoseRecibos1Click(Sender: TObject);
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
    procedure PreencheHistricoContabilGerencial1Click(Sender: TObject);
    procedure iposdeMovimento1Click(Sender: TObject);
    procedure RelaoGerencialxContbil1Click(Sender: TObject);
    procedure RelaoGerenciaxContabil1Click(Sender: TObject);
    procedure NFiscaisxItensFiscais1Click(Sender: TObject);
    procedure NFiscaisProduo2Click(Sender: TObject);
    procedure ContratosVendas1Click(Sender: TObject);
    procedure Estabelecimentos1Click(Sender: TObject);
    procedure FirmasCompradoras1Click(Sender: TObject);
    procedure RelatorioEconomico2Click(Sender: TObject);
    procedure PrepareRateio1Click(Sender: TObject);
    procedure LanamentoRateio1Click(Sender: TObject);
    procedure AcerteServico1Click(Sender: TObject);
    procedure AcertaModeloServio1Click(Sender: TObject);
    procedure NovoRelatorioPrevisto1Click(Sender: TObject);
    procedure NovoLancamento1Click(Sender: TObject);
    procedure ImportaClick(Sender: TObject);
    procedure DadosCadastrais1Click(Sender: TObject);
    procedure DadosdeMovimento1Click(Sender: TObject);
    procedure ransfCCorrente1Click(Sender: TObject);
    procedure ResultadosGlebas1Click(Sender: TObject);
    procedure CheckSdoVendas1Click(Sender: TObject);
    procedure AjusteContratosProdutoxFechas1Click(Sender: TObject);
    procedure FazendaContab1Click(Sender: TObject);
    procedure EnumeraoCLT1Click(Sender: TObject);
    procedure EntradaItens1Click(Sender: TObject);
    procedure CompacteCLTADIAN1Click(Sender: TObject);
    procedure RelEconomico20091Click(Sender: TObject);
    procedure CompacteCLTFOLHA1Click(Sender: TObject);
//    procedure CliRelatorios1Click(Sender: TObject);
    procedure Atualizar1Click(Sender: TObject);
    procedure ProdutividadePrticas1Click(Sender: TObject);
    procedure ProdutividadeTrabalhador1Click(Sender: TObject);
    procedure RainForestSetores1Click(Sender: TObject);
    procedure PreoMedioVendas1Click(Sender: TObject);
    procedure AlteraTabelasID1Click(Sender: TObject);
    procedure esteFiltro1Click(Sender: TObject);

  private
    { Private declarations }
    function ExisteTodosDiretorios(DataSet : TDataSet) : Boolean;
    Function AbreSistema:Boolean;
    Function ManejeTabelaGeral(gdatabase:TDataBase;oTable:TTable):Boolean;

  public
    { Public declarations }
    PrimeiraVez : boolean;
  end;
  procedure NovoProcesso(tdir,tdir2:string);

// procedure PegaUsuarioeCompanhia(var Usuario,companhia: String);



var
  frmMenu: TfrmMenu;

implementation

uses  dmfinanc,selPar, Parc2_Cto, fSobre, SelPartilha,DmTRabalho, Reindexar,
   Decisao, SelEconomico, Rede,
   FPlanilhaExc, SelFerias,   FCCParceiro,
  FSselOrdemParc, fDisponivel, FselParcFis, fcompara, fCompQuadras,
  SelRural,  fseldecimo, fAreas, fQuadraSetor,
   fPrevisto,  fprevprg, FrmNovoModelo,
  fConsEventos, fRelCompras,  fPgrc, fFiltroPgrc,
  ffiltrofinan, ArvorePlacon, FArvoreItems,
   ffiltroTrab, fFiltroProd,
  FRelCLT, ffiltrorecterc, FCLTCad, fArvoreInss, fcatProd, FCultura,
  FCadEstoque, FFiltroEstMov, ffiltroGerencial, fdiretorio, fadiantamento,
  ffiltroAvulso, FCLTAvulso, fServ, fCUBGerencial, FRelProv, fPlantio,
  FAltGleba, FInsParc,  fimportaPlano, ffiltroArvSetores,
  fClassMat, fArvoreLink, ffiltroArvLink,
  FVendasParceiro, FFiltroEstTransf, fRelDeposito, fLigaGerCon, FTipoMov,
  fFiltroFiscal, fFiltroVendas, fFirmas, fEstabel, fSelCompleto, FModAprop2,
  fFiltroRateio, FSelPrevisto, FExporta, FImporta,
  FExportaMovimento, fCompResult, FVQuemRende, FVQUEM_REL1, FVQUEM_RELTRAB,
  FCheckVendasParc,UAjusteParceria_Produto_Fecha, FEdiFaz_plano,
  FFiltroEstMov_entrada, FSel3Completo, FCCAjusteParceiro, frain,
  fMediaPreco, teste_filtro,U_DmAdo;// fcli_RelCLT,Dm,SelCoopProdPg,SelCootrasb,Fsilene;//, TreePrograma,ArvorePrograma, Fcheque,testSql;  //FfltContab,, fEdAreas
                                        //, FAssoc, FfiltroAssoc,fFiltroCooParc,, FRelCoopParc, fRelAssoc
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

procedure TfrmMenu.SairExecute(Sender: TObject);
begin
close;
end;

procedure TfrmMenu.CadParcExecute(Sender: TObject);
begin
_OpenWindow(TfrmSelPar, frmSelPar);
//  frmSelPar.Show;
 //  FrmSelPar.ShowModal;
end;

procedure TfrmMenu.SobreClick(Sender: TObject);
begin
    frmSobre.show;
end;

procedure TfrmMenu.Partilha1Click(Sender: TObject);
begin
  _OpenWindow(TfrmSelPartilha, frmSelPartilha);
end;



procedure TfrmMenu.FolhaPag1Click(Sender: TObject);
begin
// _OpenWindow(TFrmCoopProdpg, FrmCoopProdpg);
end;

procedure TfrmMenu.FormCreate(Sender: TObject);
var
usuario,companhia : string;
i : integer;
begin
   left := 0;
   top := 0 ;
   PegaUsuarioeCompanhia(Usuario,companhia);
   if Companhia <> '' then
      Caption := companhia + '- Sistema Integrado de Informaçoes Gerenciais';

{$IFDEF RENATO}
   Caption := Caption + ' VERSÃO COMPACTA ';
{$ENDIF}
{$IFNDEF MLSA}
  // AuxiliardeRateio1.Visible := false;
   Rateio1.Visible := false;
   ContaCorrenteParceiros1.Visible := false;
   OrdensdeVendaParceiros1.Visible := false;
   Disponibiliade1.Visible := false;
   NFParceiros1.Visible := false;
   Ferramentas1.visible := false;


   contabilidade1.Visible := false;
   Avulsos1.Visible := false;
   PlanodeContasGerencial1.visible := false;
  // LinkContabil1.visible := false;
   //Resciso1.visible := false;
   frias2.Visible := false;
   Decimoterceiro1.Visible := false;

   AlteraCRsemBloco1.Visible := false;
   RelaoGerenciaxContabil1.Visible := false;
   planejamento1.Visible := false;
   Caption := '';
   UsoInsumoseServios1.Visible := false;
   RelatorioEconomico2.Visible := false;

{$ENDIF}

{$IFDEF COOTRASB}
    ParceriaAgrcola1.Visible := false;
    Producao1.Visible := false;
    Estoque1.Visible := false;
    Contabil1.Visible := false;
    Lanamentos1.Visible := false;
    RelatrioGerencial1.Visible := false;
    iposdemovimento1.Visible := false;
{$ENDIF}

{$IFDEF RENATO}
//   Caption := 'RENATO JOSÉ BAIARDI    Sistema de Informações';
  // AuxiliardeRateio1.Visible := false;
   ContaCorrenteParceiros1.Visible := false;
   OrdensdeVendaParceiros1.Visible := false;
   Disponibiliade1.Visible := false;
   NFParceiros1.Visible := false;
   Ferramentas1.visible := true;
   contabilidade1.Visible := false;

   PlanodeContasGerencial1.visible := false;


   for i := 0 to Ferramentas1.Count - 1 do
   begin
      if Ferramentas1.Items[i] <> ExportaDados then
         Ferramentas1.Items[i].Visible := false;
   end;

   AlteraCRsemBloco1.Visible := false;
   RelaoGerenciaxContabil1.Visible := false;
   planejamento1.Visible := false;
   ParceriaAgrcola1.Visible := false;
   Estoque1.Visible := false;
   CooperativaParceiros1.visible := false;
   Associados1.Visible := false;
   Contabil1.Visible := false;
   Gerencial1.Caption := '&Classes';
   Lanamentos1.Visible := false;
   iposdeMovimento1.Visible := false;
   RelatrioGerencial1.Visible := false;
   Adiantamentos1.Visible := false;
   CooTraBsRelatorio1.Visible := false;
   //Avulsos1.Visible := true;
   //frias2.Visible := true;
  // Decimoterceiro1.Visible := true;

{$ENDIF}
 //  ComparaSafra1.Visible := false;



  primeiravez := true;

//  AbreSistema;
//  primeiravez := false;
end;



procedure TfrmMenu.RelatorioEconomico1Click(Sender: TObject);
begin
_OpenWindow(TFrmSelEconom, frmSelEconom);       //frmRateio.Show;
//frmSelEconom.ShowModal;
end;

procedure TfrmMenu.PlanoContasClick(Sender: TObject);
begin
  _OpenWindow(TfrmArvorePlacon, frmArvorePlacon);

end;

procedure TfrmMenu.CooTraBsRelatorio1Click(Sender: TObject);
begin
 // _OpenWindow(TfrmFolhaCoop, frmFolhaCoop);
//  frmFolhaCoop.Show;
end;

procedure TfrmMenu.PLanilhaExcClick(Sender: TObject);
begin
 _OpenWindow(TFrmPlanilhaExc, FrmPlanilhaExc);
//FrmPlanilhaExc.ShowModal;

end;

procedure TfrmMenu.Trabalho1Click(Sender: TObject);
begin
{try
  if (FileExists('C:\COMMAND.COM') = true) then
     NovoProcesso('C:\COMMAND.COM /C C:\NOVOSIS\JU1.EXE','C:\NOVOSIS\')
  else
  begin
     if (FileExists('C:\WINDOWS\COMMAND.COM') = true) then
        NovoProcesso('C:\WINDOWS\COMMAND.COM /C C:\NOVOSIS\JU1.EXE','C:\NOVOSIS\')
     else
        ShowMessage('Não Encontrei COMMAND.COM em C:\ ou C:\WINDOWS');
  end;
except
   ShowMessage('Falha no MS - D O S ');
end;}
end;

procedure TfrmMenu.Financeiro1Click(Sender: TObject);
var
tblDiretori : TTable;
ListaSis : TStrings;
ListaCam : TStrings;
i : integer;
ret : boolean;
begin
    if (FileExists('C:\COMMAND.COM') = false) then
     if (FileExists('C:\WINDOWS\COMMAND.COM') = false) then
     begin
        ShowMessage('Não Encontrei COMMAND.COM em C:\ ou C:\WINDOWS');
        exit;
     end;


  ListaSis := TStringList.Create;
  ListaCam := TStringList.Create;
  tblDiretori := TTable.Create(self);
  tblDiretori.DatabaseName := '\NOVOSIS';
  tblDiretori.TableName := 'DIRETORI.DBF';
  tblDiretori.Active := true;
  with tblDiretori do begin
    Open;
    First;
    while not eof do
    begin
      ListaSis.Add( FieldByName('SISTEMA').asString);
      ListaCam.Add( FieldByName('CAMINHO').asString);
      next;
    end;
  end;
  tblDiretori.Active := false;
  tblDiretori.Close;


  if (FileExists('C:\COMMAND.COM') = true) then
     NovoProcesso('C:\COMMAND.COM /C C:\NOVOSIS\JU2.EXE','C:\NOVOSIS\')
  else
     if (FileExists('C:\WINDOWS\COMMAND.COM') = true) then
        NovoProcesso('C:\WINDOWS\COMMAND.COM /C C:\NOVOSIS\JU2.EXE','C:\NOVOSIS\');

  tblDiretori.Active := true;
  tblDiretori.Refresh;
  ret := true;
  with tblDiretori do begin
    First;
    while not eof do
    begin
      i := ListaSis.IndexOF(FieldByName('SISTEMA').asString);
      if i <> -1 then
         if ListaCam.Strings[i] <> FieldByName('CAMINHO').asString then
            ret := false;
      next;
    end;
  end;
  with Dmtrab do
  begin
  if (ret = false) then
  begin
    DbTrabalho.Close;
    DbCampo.Close;
    DbEscritor.Close;
    tblDiretori.First;
    while (tblDiretori.Eof <> true)  do
    begin
       if ( tblDiretori.FieldByName('SISTEMA').asString = 'PATRIMONIO') and
           not(tblDiretori.FieldByName('CAMINHO').isNull ) then

          for i := 0 to DbCampo.Params.Count - 1 do
           if Pos('PATH=',DbCampo.PArams[i]) <> 0 then
                if (Copy(DbCampo.PArams[i],6,Length(DbCampo.Params[i])) <>
                         tblDiretori.FieldByName('CAMINHO').asString) then
                begin
                    DbCampo.PArams[i] := 'PATH='+ tblDiretori.FieldByName('CAMINHO').asString;
                    break;
                end;

       if (tblDiretori.FieldByName('SISTEMA').asString = 'TRABALHO') and
          (tblDiretori.FieldByName('CAMINHO').asString <> '') then

         for i := 0 to DbTrabalho.Params.Count - 1 do
            if Pos('PATH=',DbTrabalho.PArams[i]) <> 0 then
                if (Copy(DbTrabalho.PArams[i],6,Length(DbTrabalho.Params[i])) <>
                         tblDiretori.FieldByName('CAMINHO').asString) then
                begin
                    DbTrabalho.PArams[i] := 'PATH='+ tblDiretori.FieldByName('CAMINHO').asString;
                    break;
                end;

       if (tblDiretori.FieldByName('SISTEMA').asString = 'FINAN') and
          (tblDiretori.FieldByName('CAMINHO').asString <> '') then

         for i := 0 to DbEscritor.Params.Count - 1 do
            if Pos('PATH=',DbEscritor.PArams[i]) <> 0 then
                if (Copy(DbEscritor.PArams[i],6,Length(DbEscritor.Params[i])) <>
                         tblDiretori.FieldByName('CAMINHO').asString) then
                begin
                    DbEscritor.PArams[i] := 'PATH='+ tblDiretori.FieldByName('CAMINHO').asString;
                    break;
                end;


        tblDiretori.Next;
    end;

    DbEscritor.Open;
    DbTrabalho.Open;
    DbCampo.Open;
  end;
  end;
  tblDiretori.Close;
  tblDiretori.Destroy;
  ListaSis.Free;
  ListaCam.Free;


end;

Procedure NovoProcesso(tdir,tdir2:string);

var
  i,j : integer;
  SI: TStartupInfo;
  PI: TProcessInformation;
  rc : boolean;
  ListTable : TList;
  retorno : word;
begin
  ListTable := TList.Create;
  for i := 0 to Session.DAtaBaseCount - 1 do
  begin
     if Session.Databases[i].Connected = true then
        with Session.Databases[i] do begin
           for j := 0 to DataSetCount - 1 do
               if Datasets[j] is TTable then
                  ListTable.add(TTable(DataSets[j]));
           Connected := false;
        end;
  end;

  FillChar(SI, SizeOf(SI), 0);
  SI.cb := SizeOf(SI);
  SI.wShowWindow := SW_ShowMaximized;
  rc := CreateProcess(
  nil,
    PCHAR(tdir),
       nil,
        nil,
         False,
          0,
          nil,
           PCHAR(tdir2),
           SI,
            PI);
if rc then
   retorno := WaitForSingleObject(PI.hProcess,
              INFINITE);
if  ((retorno  = WAIT_FAILED) or (retorno = WAIT_ABANDONED)) then
      ShowMessage('Erro no DOS')
else
begin
    retorno := GetLastError();
    if  ((retorno  = WAIT_FAILED) or (retorno = WAIT_ABANDONED)) then
         ShowMessage('Erro no DOS');
end;
 for i := 0 to Session.DAtaBaseCount - 1 do begin
    if (Session.Databases[i].DriverName <> 'MSSQL') then
       if Session.Databases[i].Connected = false then
          Session.Databases[i].Connected := true;

 end;
 for i := 0 to ListTable.Count - 1 do begin
    TTable(ListTable.Items[i]).active := true;
    TTable(ListTable.Items[i]).Refresh;
 end;
end;



procedure TfrmMenu.EstruturaOrganizacional1Click(Sender: TObject);
begin
 _OpenWindow(TFrmFiltroArvSetores, FrmFiltroArvSetores);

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
_OpenWindow(TfrmDisponivel, frmDisponivel);
end;

procedure TfrmMenu.NFParceiros1Click(Sender: TObject);
begin
_OpenWindow(TfrmSelParcFis,frmSelParcFis);
end;

procedure TfrmMenu.ComparaSafra1Click(Sender: TObject);
begin
//frmCompara.Show;
    _OpenWindow(TfrmCompara, frmCompara);
end;

procedure TfrmMenu.ComparaGlebas1Click(Sender: TObject);
begin
  _OpenWindow(TF_CompQuadras, F_CompQuadras);

end;

procedure TfrmMenu.RelatorioRural1Click(Sender: TObject);
begin
  _OpenWindow(TfrmSelRural, frmSelRural);

end;

procedure TfrmMenu.Diretorios1Click(Sender: TObject);
begin
   frmDiretorios.ShowModal;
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

end;

procedure TfrmMenu.ChequeClick(Sender: TObject);
begin
//  frmCheque.Show;
end;

procedure TfrmMenu.FriasClick(Sender: TObject);
begin
  _OpenWindow(TFSelFerias, fSelFerias);

end;

procedure TfrmMenu.DecimoClick(Sender: TObject);
begin
   _OpenWindow(TFrmSelDecimo, FrmSelDecimo);

end;

procedure TfrmMenu.LancAreasClick(Sender: TObject);
begin
_OpenWindow(TFrmArea,FrmArea);
end;

procedure TfrmMenu.Manuteno1Click(Sender: TObject);
begin
_OpenWindow(TfrmQuadraSetor,frmQuadraSetor);
end;


procedure TfrmMenu.Programas1Click(Sender: TObject);
begin
  _OpenWindow(TfrmPrevPrg, frmPrevPrg);
 frmPrevPrg.PorSetor := true;
// frmPrevPrg.Reinicie;

end;

procedure TfrmMenu.Previso1Click(Sender: TObject);
begin
   _OpenWindow(TfrmPrevisto, frmPrevisto);
//  frmPrevisto.Show;
end;

procedure TfrmMenu.LanamentosporCategoria1Click(Sender: TObject);
begin
  _OpenWindow(TfrmPrevPrg, frmPrevPrg);
 frmPrevPrg.PorSetor := false;
 frmPrevPrg.Reinicie;
{ frmPrevsel.PorSetor := false;
 frmPrevsel.Show;}

end;

procedure TfrmMenu.EstruturaCusto1Click(Sender: TObject);
begin
_OpenWindow(TfrmModelo, frmModelo);
//frmmodelo.showmodal;
end;

procedure TfrmMenu.SomatorioNFs1Click(Sender: TObject);
begin
//  f_consultaEventos.showmodal; // 16.02.2002tirei em 
end;

procedure TfrmMenu.ComprasPeriodo1Click(Sender: TObject);
begin
_OpenWindow(TfrmRelCompras, frmRelCompras);
//frmRelCompras.showmodal;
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

{procedure TfrmMenu.Lancamentos1Click(Sender: TObject);
begin
// _OpenWindow(TfrmFiltroAssoc, frmFiltroAssoc);
end;}

procedure TfrmMenu.Lancament1Click(Sender: TObject);
begin
// _OpenWindow(TfrmFiltroCooParc, frmFiltroCooParc);
end;

procedure TfrmMenu.Lancamentos2Click(Sender: TObject);
begin
   _OpenWindow(TfrmFiltroTrab, frmFiltroTrab);
end;

procedure TfrmMenu.Lancamentos3Click(Sender: TObject);
begin
   _OpenWindow(TfrmFiltroProd, frmFiltroProd);
end;

procedure TfrmMenu.RelServicosClick(Sender: TObject);
begin
//  _OpenWindow(TfrmRelCoopParc, frmRelCoopParc);
end;

procedure TfrmMenu.Relatorios1Click(Sender: TObject);
begin
//  _OpenWindow(TfrmRelAssoc, frmRelAssoc);
end;

procedure TfrmMenu.Relatorios2Click(Sender: TObject);
begin
   _OpenWindow(TfrmRelCLT, frmRelCLT);
end;

procedure TfrmMenu.RecibosdeTerceiros1Click(Sender: TObject);
begin
     _OpenWindow(TfrmFiltroRecTerc, frmFiltroRecTerc);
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

procedure TfrmMenu.ReconstruoAuxFin1Click(Sender: TObject);
begin
 dmfinan.ReconstruirAuxFin;

end;

procedure TfrmMenu.novasTabelas1Click(Sender: TObject);
begin
dmfinan.Novastabelas;
end;

procedure TfrmMenu.Lanamentos1Click(Sender: TObject);
begin
 _OpenWindow(TfrmFiltroGerencial, frmFiltroGerencial);

end;

procedure TfrmMenu.InicialUpdate(Sender: TObject);
begin
 (sender as TAction).enabled := PrimeiraVez;
  if Primeiravez then
  begin
     PrimeiraVez := false;
     if AbreSistema = false then
         sair1.Click;
  end;

end;

procedure TfrmMenu.InicialExecute(Sender: TObject);
begin
  PrimeiraVez := false;
  if not AbreSistema then
     sair1.Click;
end;


Function TFrmMenu.AbreSistema:Boolean;

var
 i : integer;
 oTable : TTable;
 tindex : string;
 tdir : string;
 tblDiretori : TTable;
// teste : boolean;
// caminho : string;
// Drive : string;


begin
result := false;
with DmTRab do
begin
  Session.Close;

  DbCampo.DatabaseName := '';
  DbTrabalho.DatabaseName := '';
  DbEscritor.DatabaseName := '';
  dbEstoque.DatabaseName  := '';

  Session.Open;
 // Drive := '';
  ListaDir := TStringList.Create;
  Session.GetDatabaseNames(ListaDir);


  if dbEstoque.AliasName = '' then
  begin
    dbEstoque.AliasName := 'Estoque';
  end;

  for i := 0 to ListaDir.Count - 1 do
  begin
    if UpperCase(ListaDir.Strings[i]) = UpperCase(DbCampo.AliasName) then
        DbCampo.DatabaseName := 'DBCAMPO';
    if UpperCase(ListaDir.Strings[i]) = UpperCase(DbTrabalho.AliasName) then
        DbTrabalho.DatabaseName := 'DBTRABALHO';
    if UpperCase(ListaDir.Strings[i]) = UpperCase(DbEscritor.AliasName) then
        DbEscritor.DatabaseName := 'DBESCRITOR';
    if UpperCase(ListaDir.Strings[i]) = UpperCase(DbEstoque.AliasName) then
        DbEstoque.DatabaseName := 'DBESTOQUE';
  end;

  with DbCampo do
       if DatabaseName = '' then
       begin
          AdicionaAlias(AliasName,'C:','FOXPRO');
          DatabaseName := 'DBCAMPO';
       end;

  with DbTrabalho do
      if DatabaseName = '' then
      begin
        AdicionaAlias(AliasName,'C:','FOXPRO');
        DatabaseName := 'DBTRABALHO';
      end;
  with DbEscritor do
      if DatabaseName = '' then
      begin
        AdicionaAlias(AliasName,'C:','FOXPRO');
        DatabaseName := 'DBESCRITOR';
      end;

   with DbEstoque do
     if DatabaseName = '' then
     begin
        AdicionaAlias(AliasName,'C:','FOXPRO');
      //    Session.AddStandardAlias('Estoque','c:\frvj\estoque','FOXPRO');
        DatabaseName := 'DBESTOQUE';
     end;


  DbTrabalho.Close;
  DbCampo.Close;
  DbEscritor.Close;
  DbEstoque.Close;

//  ChameDosCriaArq;
  tblDiretori := TTable.Create(self);
 // tblDiretori.DatabaseName := '\NOVOSIS';
  tblDiretori.TableName := 'DIRETORI.DBF';

  with tblDiretori do begin
    active := false;
    with FieldDefs do begin
      Clear;
      Add( 'SISTEMA',ftString,15,false);
      Add( 'CAMINHO',ftString,25,false);
    end;
    if not exists then
    try
     CreateTable
    except
      ShowMessage('Erro ao Criar Tabela'+TableName);
      exit;
    end;
  end;


  result := frmDiretorios.Verifica;
  if result = false then
  begin
     frmDiretorios.showModal;
     result := frmDiretorios.Verifica;
     if not result then
     begin
        ShowMessage('Sistema Incompleto');
        if MessageDlg('Continua Assim Mesmo?  ',
           mtConfirmation, [mbYes, mbNo], 0) = mrYes then
        begin
          result := true;
        end;

     end;


  end;

  if not result then
     MessageDlg('Saindo da Aplicação.', mtInformation,
          [mbOk], 0);


  ListaDir.Free;
 // result := true;
end;

end;

function  TFrmMenu.ExisteTodosDiretorios(DataSet : TDataSet) : Boolean;
var
teste : boolean;
drive : string;
caminho : string;
 Tamanho : cardinal;
 i : integer;
begin
with Dmtrab do
begin
result := false;

ListaDir.Clear;
  Drive := '';
  if (GetSystemMetrics(SM_NETWORK) and $01) = $01 then
  begin   // está m rede
     SetLength(caminho,25);
     tamanho := 25;
     for i := 0 to 25 do
     begin
        Drive := Chr(Ord('A')+i)+':';
    // drive := 'E:';
        if WnetGetConnection(PChar(Drive),PChar(Caminho),tamanho) = NO_ERROR then
          ListaDir.Add(Drive+ ' - '+Caminho);
     end;
   end;

 Drive := '';
 for i := 0 to ListaDir.Count - 1 do
     if copy(ListaDir.Strings[i],1,2) = 'E:' then
        drive := copy(ListaDir.Strings[i],1,2);

with DataSet do begin
  Open;
  First;
  teste := true;
  while not eof do
  begin
    if not (FieldByName('CAMINHO').isNull )  then
         if (ProcureDiretorio(FieldByName('CAMINHO').asString) = false) then
             teste := false;
      if (teste = true) and (drive <> '') then
         if copy(FieldByName('CAMINHO').asString,1,2) = drive then
            ShowMessage('SubSistema '+trim(FieldByName('SISTEMA').asString) + 'está operando no drive '+drive);
      next;
    end;
    First;
  end;
  result := teste;
end;
end;



procedure TfrmMenu.Adiantamentos1Click(Sender: TObject);
begin
 _OpenWindow(TfrmAdiantamento, frmAdiantamento);
end;

procedure TfrmMenu.Lanamentos2Click(Sender: TObject);
begin
 _OpenWindow(TfrmFiltroAvulso, frmFiltroAvulso);
end;

procedure TfrmMenu.CadastroAvulso1Click(Sender: TObject);
begin
 _OpenWindow(TfrmCLTAvulso, frmCLTAvulso);
end;

procedure TfrmMenu.MudeDOSWindowsPontoseRecibos1Click(Sender: TObject);
begin
 MudeFormato_DOS_Windows;
end;

procedure TfrmMenu.EventosAtividades1Click(Sender: TObject);
begin
 _OpenWindow(TFrmServ, frmServ);
end;

procedure TfrmMenu.RelatrioGerencial1Click(Sender: TObject);
begin
 _OpenWindow(TFrmCubGerencial, FrmCubGerencial);
end;

procedure TfrmMenu.Transferencias1Click(Sender: TObject);
begin
 _OpenWindow(TFrmRElProv, FrmRelProv);
end;

procedure TfrmMenu.Lanamentos3Click(Sender: TObject);
begin
  _OpenWindow(TFrmPLantio, FrmPLantio);
end;

procedure TfrmMenu.AlteraCRsemBloco1Click(Sender: TObject);
begin
 _OpenWindow(TFrmAltGlebas,FrmAltGlebas);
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
    _OpenWindow(TFrmImpPLano,FrmImpPlano);
end;

procedure TfrmMenu.CategoriasdeItemsdeEstoque1Click(Sender: TObject);
begin
    _OpenWindow(TFrmClassMat,FrmClassMat);

end;

procedure TfrmMenu.AjusteCCParcerias1Click(Sender: TObject);
begin
   _OpenWindow(TFrmCCAjusteParceiro,FrmCCAjusteParceiro);
end;

procedure TfrmMenu.VendasParceria1Click(Sender: TObject);
begin
     _OpenWindow(TFrmVendasParceiro,FrmVendasParceiro);
end;

procedure TfrmMenu.TransfDepositos1Click(Sender: TObject);
begin
  _OpenWindow(TFrmFiltroEstTransf,FrmFiltroEstTransf);
end;

procedure TfrmMenu.RelatrioDepsitos1Click(Sender: TObject);
begin
  _OpenWindow(TFrmRelDeposito,FrmRelDeposito);
end;

procedure TfrmMenu.PreencheHistricoContabilGerencial1Click(
  Sender: TObject);
var
 tdata1 : TDateTime;
 thist : string;
begin
 with dmtrab.tblMov_Apro do
 begin
   active := true;
   IndexName := 'IAPRO6';
   IndexDefs.Update;
 end;

 with dmtrab.tblCTACentro do
 begin
   active := true;
   IndexName := 'ICTAC2';
   IndexDefs.Update;
   SetKey;
   tdata1 := strtodate('01/01/2002');
   fieldbyname('DATA').asDateTime := tData1;
   GotoNearest;
   while not(Eof = true)  and
      (FieldbyName('DATA').AsDateTime >= tData1)  do
   begin
       thist := '';
       with dmtrab.tblMov_Apro do
       begin
         setkey;
         FieldbyName('OUTRO_ID').asInteger := dmtrab.tblCTACentro.FieldbyName('MOV_ID').asInteger;
         gotonearest; 
         while not(Eof = true)  and (FieldbyName('OUTRO_ID').asInteger = dmtrab.tblCTACentro.FieldbyName('MOV_ID').asInteger) do
         begin
           if ( floattostrf(dmtrab.tblCTACentro.FieldbyName('VALOR').asFloat,ffnumber,10,2)  =
                floattostrf(FieldbyName('VALOR').asFloat,ffnumber,10,2) ) then
           begin
              thist := dmtrab.tblMov_Apro.Fieldbyname('HIST').asString;
              break;
           end;
           next;
         end;
       end;
       if thist <> '' then
       begin
          edit;
          Fieldbyname('HISTORICO').asString := thist;
          post;
       end;
       next;
   end;
 end;

end;

procedure TfrmMenu.iposdeMovimento1Click(Sender: TObject);
begin
  _OpenWindow(TFrmTipoMov,FrmTipoMov);
end;

procedure TfrmMenu.RelaoGerencialxContbil1Click(Sender: TObject);
begin
///
   _OpenWindow(TFrmFiltroArvLink,FrmFiltroArvLink);
//
end;

procedure TfrmMenu.RelaoGerenciaxContabil1Click(Sender: TObject);
begin
 _OpenWindow(TFrmLigaGerCon,FrmLigaGerCon);
end;

procedure TfrmMenu.NFiscaisxItensFiscais1Click(Sender: TObject);
begin
 with dmtrab.tblItensFis do
 begin
   active := true;
   IndexName := 'ITFIS1';
   IndexDefs.Update;
 end;

 with dmtrab.tblNFiscal do
 begin
   active := true;
   IndexName := 'INFIS3'; //INFIS3
   IndexDefs.Update;
   first;
   while not eof do
   begin
    with dmtrab.tblItensFis do
    begin
     SetKey;
     fieldbyname('EMISSOR').asString := dmtrab.tblNFiscal.fieldbyname('EMISSOR').asString;
     fieldbyname('DOC').asString := dmtrab.tblNFiscal.fieldbyname('DOC').asString;
     fieldbyname('DATA_EMI').asDateTime := dmtrab.tblNFiscal.fieldbyname('DATA_EMI').asDateTime;
     GotoNearest;
     while not(Eof = true)  and
      ( fieldbyname('EMISSOR').asString = dmtrab.tblNFiscal.fieldbyname('EMISSOR').asString)
      and (fieldbyname('DOC').asString = dmtrab.tblNFiscal.fieldbyname('DOC').asString) and
      (formatDateTime('yyyymm',fieldbyname('DATA_EMI').asDateTime) = formatDateTime('yyyymm',dmtrab.tblNFiscal.fieldbyname('DATA_EMI').asDateTime) )
     do begin
        edit;
        fieldbyname('OUTRO_ID').asInteger := dmtrab.tblNFiscal.fieldbyname('MOV_ID').asInteger;
        post;
        next;
     end;
    end;
    next;
   end;
 end;
end;
procedure TfrmMenu.NFiscaisProduo2Click(Sender: TObject);
begin
   _OpenWindow(TFrmFiltroFiscal,FrmFiltroFiscal);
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
   _OpenWindow(TFrm2SelCompleto,Frm2SelCompleto);
end;

procedure TfrmMenu.PrepareRateio1Click(Sender: TObject);
begin
    _OpenWindow(TFrmModAprop,FrmModAprop);
end;

procedure TfrmMenu.LanamentoRateio1Click(Sender: TObject);
begin
    _OpenWindow(TFrmFiltroRateio,FrmFiltroRateio);

end;

procedure TfrmMenu.AcerteServico1Click(Sender: TObject);
begin
with dmtrab.tblServico do
begin
  active := true;
  indexname := '';
  IndexDefs.Update;
  first;
  while not eof do
  begin
    if not FieldByname('COD').isnull then
    begin
      edit;
      FieldByname('COD').asString := complete(trim(inttostr(strtoint(trim(FieldByname('COD').asString)))),3);
      post;
    end;
    next;
  end;
  active := false;
end;

with dmtrab.tblModelo do
begin
  active := true;
  indexname := '';
  IndexDefs.Update;
  first;
  while not eof do
  begin
    if not FieldByname('COD').isnull then
    begin
      edit;
      FieldByname('COD').asString := complete(trim(inttostr(strtoint(trim(FieldByname('COD').asString)))),3);
      post;
    end;
    next;
  end;
  active := false;
end;


end;




procedure TfrmMenu.AcertaModeloServio1Click(Sender: TObject);

Function  AtualizeTabela(DataSet : TDataSet):boolean;
begin
result := false;
DataSet.First;

if DataSet.RecordCount < 1 then
begin
   DataSet.Active := false;
   exit;
end;

while not DataSet.Eof do
begin
  if DataSet.FieldbyName('NUM_MOD').IsNull or
     DataSet.FieldbyName('CODSER').IsNull  then
  begin
     dataset.Next;
     Continue;
  end;
  with dmtrab.tblModelo do
  begin
     SetKey;
     fieldbyname('NUM').asString := DataSet.FieldbyName('NUM_MOD').asString;
     fieldbyname('COD').asString := DataSet.FieldbyName('CODSER').asString;
     if GotoKey and fieldbyname('CULT').isnull then
     begin
        edit;
        FieldbYname('CULT').asString := 'S';
        post;
     end;
  end;
  with dmtrab.tblServico do
  begin
     SetKey;
     fieldbyname('COD').asString := DataSet.FieldbyName('CODSER').asString;
     if GotoKey and fieldbyname('APAGADO').isnull then
     begin
        edit;
        FieldbYname('APAGADO').asString := 'S';
        post;
     end;
  end;
  DataSet.next;
end;



end;




var
oQuery : TQuery;
begin

with dmtrab.tblServico do
begin
  active := true;
  IndexName := 'ISERV1';
  IndexDefs.Update;
end;

with dmtrab.tblModelo do
begin
  active := true;
  IndexName := 'IMOD3';
  IndexDefs.Update;
end;

with dmtrab.tblModelo do
begin
   First;
   while not eof  do
   begin
     if not FieldbyName('DESC').IsNull then
     begin
       next;
       continue;
     end;
     edit;
     FieldbyName('CULT').asString := '';
     post;
     Next;
   end;
end;
with dmtrab.tblServico do
begin
   First;
   while not eof  do
   begin
     edit;
     FieldbyName('APAGADO').asString := '';
     post;
     Next;
   end;
end;





oQuery := TQuery.Create(self);

oQuery.DatabaseName := 'DBTRABALHO';
with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM CLTPONTO ');
     Add(' where data >= ''01/01/2001'' ');
  end;

end;

try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;

with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM RECIBO');
       Add(' where data >= ''01/01/2001'' ');
   end;

end;

try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;

with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM CLTFOLHA');
       Add(' where data >= ''01/01/2001'' ');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;    


with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT MOD_CRE as NUM_MOD,CODSER_CRE as CODSER FROM CUSPARC');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;

with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT MOD_DEB as NUM_MOD,CODSER_DEB as CODSER FROM RECPARC');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;



with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUMMOD as NUM_MOD,CODSER FROM GERPLANO');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;

with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM AUXAPROP');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;
with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD_CR NUM_MOD,CODSER_CRE CODSER FROM AUXAPROP');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;



oQuery.DatabaseName := 'DBESCRITOR';
with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM CTACENTR ');
       Add(' where data >= ''01/01/2001'' ');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;

with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM LINKCON ');
    end;

end;
try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;


oQuery.DatabaseName := 'DBESTOQUE';
with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NUM_MOD,CODSER FROM MOVEST ');
    //   Add(' where data >= ''01/01/2001'' ');
    end;

end;

try
  oQuery.Active := true;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
  exit;
end;
end;

procedure TfrmMenu.NovoRelatorioPrevisto1Click(Sender: TObject);
begin
    _OpenWindow(TFrmSelPrevisto,FrmSelPrevisto);
end;

procedure TfrmMenu.NovoLancamento1Click(Sender: TObject);
begin
//     _OpenWindow(TFrmFiltro2Trab,FrmFiltro2Trab);
end;

procedure TfrmMenu.ImportaClick(Sender: TObject);
begin
   _OpenWindow(TFrmImporta,FrmImporta);
end;

procedure TfrmMenu.DadosCadastrais1Click(Sender: TObject);
begin
    _OpenWindow(TFrmExporta,FrmExporta);
end;

procedure TfrmMenu.DadosdeMovimento1Click(Sender: TObject);
begin
  _OpenWindow(TFrmExportaMovimento,FrmExportaMovimento);
end;

procedure TfrmMenu.ransfCCorrente1Click(Sender: TObject);
Function  AtualizeTabela(DataSet : TDataSet):boolean;
begin
result := false;
DataSet.First;

if DataSet.RecordCount < 1 then
begin
   DataSet.Active := false;
   exit;
end;

while not DataSet.Eof do
begin
  if (DataSet.FieldbyName('CPF').IsNull and
     DataSet.FieldbyName('CCORRENTE').IsNull)  then
  begin
     dataset.Next;
     Continue;
  end;
  with dmtrab.tblCLTCAD do
  begin

     SetKey;

     fieldbyname('NOMECAD').asString := trim(DataSet.FieldbyName('NOME').asString);
     if GotoKey then
     begin
          while (trim(fieldbyname('NOMECAD').asString) = trim(DataSet.FieldbyName('NOME').asString)) and not eof do
          begin
            if fieldbyname('DEMI').isnull then
            begin
              edit;
              FieldbYname('CPF').asString := DataSet.FieldbyName('CPF').asString;
              FieldbYname('CONTA1').asString := DataSet.FieldbyName('CCORRENTE').asString;
              FieldbYname('BANCO_OK').asString := ' 4';
              FieldbYname('BANCO1').asString := ' 4';
              post;

            end;
            next;
          end;
     end;
  end;
  DataSet.next;
end;

end;

var
oQuery : TQuery;
begin
oQuery := Tquery.Create(self);
//QrDestino := Tquery.Create(self);
with oQuery do
begin
  Close;
  params.clear;
  With SQL do
  begin
     Clear;
     Add('SELECT DISTINCT NOME,CPF,CCORRENTE FROM "F:\P_PONTO_TESTE\TABCPF" order by nome');
  end;
  active := true;
  first;
end;

with dmtrab.tblCLTCAD do
begin
  active := true;
  IndexName := 'ICLTC2';
  IndexDefs.Update;
end;

try
  oQuery.Active := true;
  oQuery.First;
  AtualizeTabela(oQuery);
  oQuery.Active := false;
except
  ShowMessage('Erro '+oQuery.Sql[1]);
end;
 oQuery.Destroy;
with dmtrab.tblCLTCAD do
  active := false;


end;

procedure TfrmMenu.ResultadosGlebas1Click(Sender: TObject);
begin
 _OpenWindow(TF_CompResult,F_CompResult);
end;


procedure TfrmMenu.CheckSdoVendas1Click(Sender: TObject);
begin
    _OpenWindow(TfrmCheckVendasParc,frmCheckVendasParc);
end;

// ligado ao UAjusteParceria_Produto_Fecha
procedure TfrmMenu.AjusteContratosProdutoxFechas1Click(Sender: TObject);
begin
 try
   Ajuste_Produto;
 except
 end;

end;

procedure TfrmMenu.FazendaContab1Click(Sender: TObject);
begin
    _OpenWindow(TFrmEdFazPlano,FrmEdFazPlano);
end;

procedure TfrmMenu.EnumeraoCLT1Click(Sender: TObject);
var
oquery,oquerygrave : tquery;
numero : integer;
velhoCursor : TCursor;
begin
 oquery := Tquery.Create(self);
 oquerygrave := Tquery.Create(self);
   velhoCursor := Screen.Cursor;
    Screen.Cursor := crHourGlass;
with dmtrab.tblCLTCAD do
begin
  indexName := 'ICLTC1';
  active := true;
end;

try
 with oquerygrave do
 begin
   DatabaseName := 'DBTRABALHO';
   requestlive := true;
   Params.Clear;
   Params.CreateParam(ftFloat,'PNUMERO',ptunKnown);
    Params.CreateParam(ftString,'PCODCAD',ptunKnown);

   With SQL do
   begin
     Add('update CLTCAD set  NUMERO = :PNUMERO ');
     Add('  where CODCAD = :PCODCAD ') ;
   end;
   prepare;
 end;



 with oquery do
 begin
   DatabaseName := 'DBTRABALHO';

   with sql do
   begin
      clear;
      Add('select c.codcad,c.numero,clt.numero numero2,c.admi from cltcad c join "F:\trabalho\cltcad.dbf" clt');
      Add(' on (c.codcad = clt.codcad) where (c.numero <> clt.numero) and (c.admi = clt.admi) order by codcad ');
  //    Add('select codcad,numero,admi,prazo from  cltcad where prazo is null  order by admi');
  //   Add('select codcad,numero,admi,prazo from  cltcad where prazo is null  order by admi');
   end;
   active := true;
   numero := 1;

   while not eof do
   begin
      try

         dmtrab.tblCLTCAD.SetKey;

         dmtrab.tblCLTCAD.fieldbyname('CODCAD').asString := oquery.fieldbyName('CODCAD').asstring;
         if dmtrab.tblCLTCAD.GotoKey then
         begin
           dmtrab.tblCLTCAD.edit;
           dmtrab.tblCLTCAD.fieldbyname('NUMERO').Value := oquery.fieldbyname('Numero2').AsInteger;
           dmtrab.tblCLTCAD.post;
         end;

       except
          showmessage('erro gravação:'+oquery.fieldbyName('CODCAD').asstring);
          exit;
       end;
       inc(numero,1);
       next;
     end;
     active := false;
   end;
finally
   Screen.Cursor := velhocursor;
oquery.Destroy;
oquerygrave.Destroy;
end;
end;

procedure TfrmMenu.EntradaItens1Click(Sender: TObject);
begin
//
 _OpenWindow(TfrmFiltroEstMov_entrada, frmFiltroEstMov_entrada);
end;

procedure TfrmMenu.CompacteCLTADIAN1Click(Sender: TObject);
begin
CompacteCLTADIANT; // essa rotina foi criada para resolver o
   // problema apresentado em 25/02/2009 quando o sistema não estava conseguindo
   // indexar direito o cltadian.dbf

end;

procedure TfrmMenu.RelEconomico20091Click(Sender: TObject);
begin
  _OpenWindow(TFrm3SelCompleto,Frm3SelCompleto);
end;

procedure TfrmMenu.CompacteCLTFOLHA1Click(Sender: TObject);
begin
 CompacteCLTFOLHA;
end;
{
procedure TfrmMenu.CliRelatorios1Click(Sender: TObject);
begin
    _OpenWindow(Tfrm_cliRelCLT, frm_cliRelCLT);
end;
 }
procedure TfrmMenu.Atualizar1Click(Sender: TObject);
begin
  _OpenWindow(TFrmVQuemRende,FrmVQuemRende);
end;

procedure TfrmMenu.ProdutividadePrticas1Click(Sender: TObject);
begin
  _OpenWindow(TFrmVQuem_Rel1,FrmVQuem_Rel1);
end;

procedure TfrmMenu.ProdutividadeTrabalhador1Click(Sender: TObject);
begin
   _OpenWindow(TFrmVQuem_RelTRAB,FrmVQuem_RelTRAB);
end;

procedure TfrmMenu.RainForestSetores1Click(Sender: TObject);
begin
   _OpenWindow(TFrmRain,FrmRain);

end;

procedure TfrmMenu.PreoMedioVendas1Click(Sender: TObject);
begin
   _OpenWindow(TFrmMediaVendas,FrmMediaVendas);
end;



Function TfrmMenu.ManejeTabelaGeral(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
contador : integer;
datavalida :  TDateTime;
begin

result := true;

for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'ID' then
  begin
     exit;
  end;
end;
//oTable.active := false;

oTable.FieldDefs.Update;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;

oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


//if oTable.IndexFiles.Count < 1 then
 //  oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    :=  otable.TableName;//   ChangeFileExt((gdatabase.Directory+oTable.TableName),'.BAK');
   TableType := ttFoxPro;
end;

if FileExists(gDataBase.Directory + 'W'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'W'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'W'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('W'+oTable.TableName);


with novatab do
begin
  FieldDefs.Clear;
end;

with novatab do
begin
    with FieldDefs.addFieldDef do begin
       Name := 'ID';
       DataType := ftSmallInt;;
    end;

end;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  novatab.FieldDefs.AddFieldDef;
  novatab.FieldDefs[i+1] := oTable.FieldDefs[i];//Items[i].Name) = 'IRFONTE' then
end;


with novatab do
begin
  IndexDefs.Clear;
  createTable;
  active := true;
end;

//if (novatab.TableName = 'MOVEST.DBF') then
 //   i := 0;

with TabRenomeada do
begin
  active := true;
  first;
  contador := 0;
  while not eof do
  begin
    if (contador = 2462) then
        i := 0;

    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       if (fieldbyName(FieldDefs.Items[i].name).isnull) then continue;


       if (FieldDefs.Items[i].DataType = ftDate) then
       begin
          try
            novatab.FieldByName(FieldDefs.Items[i].name).Value := FieldByName(FieldDefs.Items[i].name).Value;
          except
            { try
                 novatab.FieldByName(FieldDefs.Items[i].name).Value := 0;

              except
                  ShowMessage('Problema com a data'+novatab.TableName + inttostr(contador));
                  novatab.FieldByName(FieldDefs.Items[i].name).Value := FieldByName(FieldDefs.Items[i].name).value;
            end;}
          end;
       end
       else
       if (FieldDefs.Items[i].DataType = ftfloat) then
       begin
          try
            novatab.FieldByName(FieldDefs.Items[i].name).AsFloat := FieldByName(FieldDefs.Items[i].name).AsFloat;
          except
            // novatab.FieldByName(FieldDefs.Items[i].name).AsFloat := 0;
          end;
       end
       else
       if (FieldDefs.Items[i].DataType = ftInteger) or (FieldDefs.Items[i].DataType = ftSmallInt) then
       begin
          try
              novatab.FieldByName(FieldDefs.Items[i].name).AsInteger := FieldByName(FieldDefs.Items[i].name).AsInteger;
          except
             //novatab.FieldByName(FieldDefs.Items[i].name).AsInteger := 0;
          end;
       end
       else
       if (FieldDefs.Items[i].DataType = ftBoolean)  then
       begin
          try
              novatab.FieldByName(FieldDefs.Items[i].name).AsBoolean := FieldByName(FieldDefs.Items[i].name).AsBoolean;
          except
             //novatab.FieldByName(FieldDefs.Items[i].name).AsBoolean := false;
          end;
       end

       else
        if (FieldDefs.Items[i].DataType = ftstring) then
        begin
           try
              novatab.FieldByName(FieldDefs.Items[i].name).AsString := FieldByName(FieldDefs.Items[i].name).AsString;
           except
            // novatab.FieldByName(FieldDefs.Items[i].name).AsString := '';
           end;
        end
       else
       begin
          try
            novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
           except
           end;
       end;
    end;
    contador := contador + 1;

    novatab.FieldByName('ID').AsInteger := contador;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;


procedure TfrmMenu.AlteraTabelasID1Click(Sender: TObject);
var
//listatabelas : TStringList;



//listatabelas := TStringList.Create;

//listatabelas.Add();


teste : Boolean;
i : integer;
gDataBase : TDataBase;
oTable : TTable;
tdir : string;
velhocursor : TCursor;
tabela,diretorio :string;
fs : TFileStream;
s : string;
retorno : char;
begin
//if mudou = true then

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;

{with dmtrab.tblDiretori do begin
active := true;
First;
  teste := true;
  while not eof do
  begin
    if (FieldByName('SISTEMA').asString = 'CONTABIL') then
    begin
       next;
       continue;
    end;

    if ((FieldByName('CAMINHO').isNull ) or (ProcureDiretorio(FieldByName('CAMINHO').asString) = false)) then
       teste := false;
    next;
  end;
  First;
end;}


try
with dmTRab do
begin

  DbEscritor.Open;
  DbTrabalho.Open;
  DbCampo.Open;
  DbEstoque.Open;

{$ifdef MLSA}

   DbContab.Open;
{$endif}


 {
if not FileExists(dbtrabalho.Directory+'GRSERVIC.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'GRSERVIC.DBF';
     otable.Name := 'tblGRSErvic';
     otable.TableType := ttfoxpro;

     DefinaTabelaGRUPOSERVICO(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela grservic');
    end;
end;

if not FileExists(dbtrabalho.Directory+'PRODTP.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'PRODTP.DBF';
     otable.Name := 'tblPRODTP';
     otable.TableType := ttfoxpro;

     DefinaCamposProdTipo(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela produtotipo');
    end;
end;

if not FileExists(dbtrabalho.Directory+'RAIN_SET.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'RAIN_SET.DBF';
     otable.Name := 'tbRAIN_SET';
     otable.TableType := ttfoxpro;
     DefinaCamposRain_Set(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela RAIN_SET');
    end;
end;

if not FileExists(dbtrabalho.Directory+'GRATIF.DBF') then
begin
   try
     otable := ttable.Create(dmtrabalho.dmTrab);
     otable.DatabaseName := 'DBTRABALHO';
     otable.TableName := 'GRATIF.DBF';
     otable.Name := 'tbGRATIF';
     otable.TableType := ttfoxpro;
     DefinaCamposDiariaDiferenciada(oTable);
     otable.Destroy;
    except
       showmessage('Erro ao criar tabela GRATIF');
    end;
end;
}


  for i := 0 to ComponentCount - 1 do
  begin


    if Components[i] is TTable then
    begin
       oTable := TTable(Components[i]);
       if (UpperCase(oTable.DatabaseName) = 'DBTRABALHO') or
          (UpperCase(oTable.DatabaseName) = 'DBESCRITOR') or
           (UpperCase(oTable.DatabaseName) = 'DBESTOQUE') or
           (UpperCase(oTable.DatabaseName) = 'DBCONTAB') or
          (UpperCase(oTable.DatabaseName) = 'DBCAMPO') then
       begin



          gDataBase := DBCampo;
         // tdir := DBCampo.Directory;
          if (UpperCase(oTable.DatabaseName) = 'DBTRABALHO') then
              gDataBase := DBTrabalho
          else
          if (UpperCase(oTable.DatabaseName) = 'DBESCRITOR') then
              gDataBase :=  DBEscritor
          else
          if (UpperCase(oTable.DatabaseName) = 'DBESTOQUE') then
               gDataBase :=  DBEstoque
          else
          if (UpperCase(oTable.DatabaseName) = 'DBCONTAB') then

             gDataBase :=  DBCONTAB;

      if (uppercase(TTable(Components[i]).TableName) = 'COOPMOV.DBF') then
            continue;



{$ifdef versao2}
         if (uppercase(TTable(Components[i]).TableName) = 'MOVFIN.DBF') then
            continue;
          if (uppercase(TTable(Components[i]).TableName) = 'AUXFIN.DBF') then
            continue;
{$else}
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_FIN.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_APRO.DBF') then
            continue;
        if (uppercase(TTable(Components[i]).TableName) = 'MOV_PGRC.DBF') then
            continue;

{$endif}

    // if (UpperCase(oTable.DatabaseName) <> 'DBESTOQUE') then continue;
  //      stringTabelas.Add(gDataBase.Directory+TTable(Components[i]).TableName);


         diretorio := gDataBase.DatabaseName;
         tabela := TTable(Components[i]).TableName;
       // if (uppercase(tabela) <> 'LOTE.DBF') then continue;

         //label1.Caption := diretorio+tabela;
         //label1.AutoSize := true;
         ManejeTabelaGeral(gDataBase,TTable(Components[i]));

        { if not VerifiqueIndex(gDataBase,TTable(Components[i])) then
         begin
           //RESULT := false;
           Screen.Cursor := VelhoCursor;
           ShowMessage('Problema com indices:'+TTable(Components[i]).TableName);
           exit;
         end;
         }

       end;
    end;
  end;
//  ProgressBar1.visible := false;
  //result := true;

end;
Screen.Cursor := velhoCursor;
except

ShowMessage('Não teve Exito..'+diretorio+tabela);

Screen.Cursor := velhoCursor;
end;

end;

procedure TfrmMenu.esteFiltro1Click(Sender: TObject);
begin
  _OpenWindow(Tfrmtestefiltro, frmtestefiltro);

end;


end.
