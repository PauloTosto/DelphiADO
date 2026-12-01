program ProCompactoRAD;

uses
  Vcl.Forms,
  ufuncoes in 'C:\PROJ_2002\Luciano\ufuncoes.pas',
  funcoes in '..\Funcoes\funcoes.pas',
  DBEdit1 in 'C:\MLSACOMP\DBEdit1.pas',
  ListForm in 'C:\MLSACOMP\ListForm.pas' {ListBoxForm},
  FormDlg in 'C:\DELPHI5PT\VclPt\FormDlg.pas' {FormDlgForm},
  adocrud in '..\Funcoes\adocrud.pas',
  ADODBFuncoes in '..\Funcoes\ADODBFuncoes.pas',
  Class_Thread in '..\Funcoes\Class_Thread.pas',
  ClassesDivs in '..\Funcoes\ClassesDivs.pas',
  CriteriaClass in '..\Funcoes\CriteriaClass.pas',
  fAtividade_CltPonto in '..\Funcoes\fAtividade_CltPonto.pas',
  funcoes_blocosNovos in '..\Funcoes\funcoes_blocosNovos.pas',
  funcoes_check in '..\Funcoes\funcoes_check.pas',
  funcoes_conversao in '..\Funcoes\funcoes_conversao.pas',
  funcoes_edite in '..\Funcoes\funcoes_edite.pas',
  funcoes_get_set in '..\Funcoes\funcoes_get_set.pas',
  funcoes_hist in '..\Funcoes\funcoes_hist.pas',
  funcoes_imprime in '..\Funcoes\funcoes_imprime.pas',
  Funcoes_linq in '..\Funcoes\Funcoes_linq.pas',
  Funcoes_novas in '..\Funcoes\Funcoes_novas.pas',
  funcoes_NovoSelecao in '..\Funcoes\funcoes_NovoSelecao.pas',
  funcoes_obj in '..\Funcoes\funcoes_obj.pas',
  funcoes_parceria in '..\Funcoes\funcoes_parceria.pas',
  funcoes_prev in '..\Funcoes\funcoes_prev.pas',
  funcoes_server in '..\Funcoes\funcoes_server.pas',
  funcoes_stream in '..\Funcoes\funcoes_stream.pas',
  funcoes_transf_dbf in '..\Funcoes\funcoes_transf_dbf.pas',
  FuncoesFiltro in '..\Funcoes\FuncoesFiltro.pas',
  nTableAdo in '..\Funcoes\nTableAdo.pas',
  Numedit in '..\Funcoes\Numedit.pas',
  PTNumedit in '..\Funcoes\PTNumedit.pas',
  fPadraoOk in '..\FormsGerais\fPadraoOk.pas' {FrmPadraoOk},
  fReplaceCampos in '..\FormsGerais\fReplaceCampos.pas' {FrmReplaceCampos},
  frmCheckPad in '..\FormsGerais\frmCheckPad.pas' {Form3},
  fSenha in '..\FormsGerais\fSenha.pas' {frmSenha},
  fframe1 in '..\FormsGerais\fframe1.pas' {Frame1: TFrame},
  Funcoes_Class in '..\Funcoes\Funcoes_Class.pas',
  F_ListBoxF2 in '..\FormsGerais\F_ListBoxF2.pas',
  AdoParsePt in '..\JSon_Class\AdoParsePt.pas',
  ClassAcessoSql in '..\JSon_Class\ClassAcessoSql.pas',
  ClassMySqlAcesso in '..\JSon_Class\ClassMySqlAcesso.pas',
  MetodoExposto in '..\JSon_Class\MetodoExposto.pas',
  classes_uti in '..\ServidorMySQL\classes_uti.pas',
  funcoes_uti in '..\ServidorMySQL\funcoes_uti.pas',
  U_dmAdoFinan in '..\Financeiro\U_dmAdoFinan.pas' {dmAdoFinan: TDataModule},
  funcoes_aprop in '..\Funcoes\funcoes_aprop.pas',
  fProdTipo in '..\Producao\fProdTipo.pas' {frmProdTipo},
  estoque_atualiza in '..\ServidorMySQL\Estoque_Atualizacao\estoque_atualiza.pas',
  FFinAprop in '..\Gerencial\FFinAprop.pas' {FrmFinAprop},
  fqrGeral in '..\FormsGerais\fqrGeral.pas' {frmQrGeral},
  fQrDBIMP in '..\FormsGerais\fQrDBIMP.pas' {frmQrDBImp},
  fAreas in '..\Patrimonio\fAreas.pas' {frmArea},
  FCultura in '..\Patrimonio\FCultura.pas' {frmCultura},
  ffiltroArvSetores in '..\Patrimonio\ffiltroArvSetores.pas' {frmFiltroArvSetores},
  fPlantio in '..\Patrimonio\fPlantio.pas' {frmPlantio},
  FrmNovoModelo in '..\Gerencial\FrmNovoModelo.pas' {frmModelo},
  FServModal in '..\Gerencial\FServModal.pas' {FrmServModal},
  funcoes_trab_cliente in '..\trabalho\funcoes_trab_cliente.pas',
  funcoes_trab_Servidor in '..\ServidorMySQL\Trabalho_Atualizacao\funcoes_trab_Servidor.pas',
  fqr1 in '..\FormsGerais\fqr1.pas' {FrmQr1},
  fQRComparaQuadras in '..\FormsGerais\fQRComparaQuadras.pas' {frmQRComparaQuadras},
  fQRQuadras in '..\FormsGerais\fQRQuadras.pas' {frmQRQuadras},
  fArvoreSetores in '..\Patrimonio\fArvoreSetores.pas' {frmArvoreSetores},
  fsobre in '..\FormsGerais\fsobre.pas' {frmSobre},
  fSplash in '..\FormsGerais\fSplash.pas' {FrmSplash},
  funcoes_cltponto in '..\trabalho\funcoes_cltponto.pas',
  fCLTDependIR in '..\trabalho\fCLTDependIR.pas' {FrmCLTDependIR},
  fCLTFamilia in '..\trabalho\fCLTFamilia.pas' {FrmCLTFAmilia},
  fcltreaj in '..\trabalho\fcltreaj.pas' {FrmCLTReaj},
  fCLTSEFIP in '..\trabalho\fCLTSEFIP.pas' {FrmCLTSEFIP},
  fPesqFolha in '..\trabalho\fPesqFolha.pas' {frmPesqFolha},
  fThreadAtividade in '..\Threads\fThreadAtividade.pas',
  fThreadQueryAdo in '..\Threads\fThreadQueryAdo.pas',
  FServ in '..\Gerencial\FServ.pas' {FrmServ},
  FCLTCad in '..\trabalho\FCLTCad.pas' {frmCLTCAD},
  FExportaMovimento in '..\Ferramentas\FExportaMovimento.pas' {FrmExportaMovimento},
  FExporta in '..\Ferramentas\FExporta.pas' {FrmExporta},
  fSaidaInsumosPonto in '..\Almoxarifado\fSaidaInsumosPonto.pas' {FrmSaidaInsumosPonto},
  funcoes_aprop_extendida in '..\Funcoes\funcoes_aprop_extendida.pas',
  fCLTCategoria in '..\trabalho\fCLTCategoria.pas' {FrmCLTCategoria},
  fNovofiltroTrab in '..\trabalho\fNovofiltroTrab.pas' {frmNovoFiltroTrab},
  fNovotrab_Ponto in '..\trabalho\fNovotrab_Ponto.pas' {FrmNovoTrab_ponto},
  Eventos_SetGet_Text in '..\Class_Eventos\Eventos_SetGet_Text.pas',
  fform4 in '..\NotasFiscais\fform4.pas' {Form4},
  fform5 in '..\Almoxarifado\fform5.pas' {Form5},
  fconfig_Insumos in '..\Almoxarifado\fconfig_Insumos.pas' {frmConfigInsumosSai},
  FMovEst in '..\Almoxarifado\FMovEst.pas' {FrmMovEst},
  FFiltroEstMov in '..\Almoxarifado\FFiltroEstMov.pas' {FrmFiltroEstMov},
  FCadEstoque in '..\Almoxarifado\FCadEstoque.pas' {frmCadEstoque},
  fClassMat in '..\Almoxarifado\fClassMat.pas' {frmClassMat},
  FFiltroEstTransf in '..\Almoxarifado\FFiltroEstTransf.pas' {FrmFiltroEstTransf},
  FTransfEst in '..\Almoxarifado\FTransfEst.pas' {FrmTransfEst},
  fRelDeposito in '..\Almoxarifado\fRelDeposito.pas' {FrmRelDeposito},
  fatualizaAlmox in '..\Almoxarifado\fatualizaAlmox.pas' {FrmAtualizaAlmox},
  API_ConstruaGrave in '..\AcessoApiRest\API_ConstruaGrave.pas',
  Class_AcessoAPI in '..\AcessoApiRest\Class_AcessoAPI.pas',
  fTesteRequest in '..\AcessoApiRest\fTesteRequest.pas' {frmTesteRequest},
  funcoes_ClassApi in '..\AcessoApiRest\funcoes_ClassApi.pas',
  funcoes_uti_Api in '..\AcessoApiRest\funcoes_uti_Api.pas',
  RequestApi in '..\AcessoApiRest\RequestApi.pas',
  ClassPMedio in '..\Funcoes\ClassPMedio.pas',
  ClassApropPrecoCacau in '..\Funcoes\ClassApropPrecoCacau.pas',
  funcoes_uti_servidor in '..\ServidorMySQL\funcoes_uti_servidor.pas',
  Class_rede in '..\Funcoes\Class_rede.pas',
  funcoes_estoque in '..\Almoxarifado\funcoes_estoque.pas',
  fform6 in '..\Almoxarifado\fform6.pas' {Form6},
  class_funcoes_Excel in '..\Gerencial\class_funcoes_Excel.pas',
  funcoes_excel in '..\Funcoes\funcoes_excel.pas',
  funcoes_Exporta_apoio in '..\Ferramentas\funcoes_Exporta_apoio.pas',
  CriaTabelas_Movimento in '..\Ferramentas\CriaTabelas_Movimento.pas',
  class_configura_adotable in '..\Class_Eventos\class_configura_adotable.pas',
  Eventos_Finan in '..\Class_Eventos\Eventos_Finan.pas',
  frmServidor in '..\FormsGerais\frmServidor.pas' {FrmNomeServidor},
  UformPad2 in '..\FormsGerais\UformPad2.pas' {frmPadrao2},
  uFormPad in '..\FormsGerais\uFormPad.pas' {FrmPadrao1},
  fFormRelatorio_Excel in '..\FormsGerais\fFormRelatorio_Excel.pas' {FrmRelatorioGenerico_Excel},
  FFiltroEstMov_entrada in '..\Almoxarifado\FFiltroEstMov_entrada.pas' {FrmFiltroEstMov_entrada},
  FMovEst_entrada in '..\Almoxarifado\FMovEst_entrada.pas' {FrmMovEst_entrada},
  fServidorConfigCompact in 'Menu\fServidorConfigCompact.pas' {FrmServidorCompact},
  fMenuCompacto in 'Menu\fMenuCompacto.pas' {FrmMenuCompacto};

{$R *.res}



begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  Application.Title := 'Sistema Parceria';
  Application.HelpFile := 'SISPARCEIRO.HLP';
Application.HelpFile := 'SISPARCEIRO.HLP';
 // Application.MainForm.Color := clMoneyGreen;
  //Application.CreateForm(TFrmSplash, FrmSplash);
  //Application.CreateForm(TForm1, Form1);
  //  Application.CreateForm(TDMADO, DMADO);

  Application.CreateForm(TFrmMenuCompacto, FrmMenuCompacto);
 Application.CreateForm(TfrmSobre, frmSobre);
  //Application.CreateForm(TFrmSplash, FrmSplash);
//  Application.CreateForm(TdmAdoFinan, dmAdoFinan);
  //  Application.CreateForm(TDMADO, DMADO);
 // Application.CreateForm(TFrmSplash, FrmSplash);

 if Application.Terminated then exit;

  Application.Run;
end.
