object frmMenu: TfrmMenu
  Left = 240
  Top = 133
  HelpContext = 100
  Caption = '  API SQL SERVER'
  ClientHeight = 525
  ClientWidth = 894
  Color = clCream
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIForm
  Menu = MainMenu1
  OldCreateOrder = False
  Position = poDesigned
  Visible = True
  WindowState = wsMaximized
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object SpeedButton1: TSpeedButton
    Left = 7
    Top = 428
    Width = 1
    Height = 1
    Action = Inicial
  end
  object CoolBar1: TCoolBar
    Left = 0
    Top = 0
    Width = 894
    Height = 32
    AutoSize = True
    Bands = <
      item
        Control = ToolBar1
        ImageIndex = -1
        MinHeight = 28
        Width = 888
      end>
    DockSite = True
    object ToolBar1: TToolBar
      Left = 11
      Top = 0
      Width = 114
      Height = 28
      Align = alNone
      AutoSize = True
      BorderWidth = 1
      ButtonWidth = 50
      Caption = 'Parceiros'
      DragKind = dkDock
      DragMode = dmAutomatic
      EdgeBorders = [ebLeft, ebTop, ebRight, ebBottom]
      EdgeInner = esNone
      EdgeOuter = esRaised
      Images = ImageList1
      TabOrder = 0
      object ToolButton1: TToolButton
        Left = 0
        Top = 0
        Action = CadParc
        ParentShowHint = False
        ShowHint = True
      end
      object ToolButton2: TToolButton
        Left = 50
        Top = 0
        Width = 8
        Caption = 'ToolButton2'
        ImageIndex = 2
        Style = tbsSeparator
      end
      object ToolButton3: TToolButton
        Left = 58
        Top = 0
        Action = Sair
        ParentShowHint = False
        ShowHint = True
      end
    end
  end
  object StatusBar1: TStatusBar
    Left = 0
    Top = 513
    Width = 894
    Height = 12
    Panels = <
      item
        Width = 520
      end
      item
        Alignment = taCenter
        Width = 50
      end>
  end
  object MainMenu1: TMainMenu
    Images = ImageList1
    Left = 40
    Top = 128
    object Arquivo1: TMenuItem
      Caption = '&Arquivos'
      HelpContext = 400
      Hint = 'Sa'#237'da do Sistema'
      object Diretorios1: TMenuItem
        Caption = '&Diretorios'
        Visible = False
        OnClick = Diretorios1Click
      end
      object Sair1: TMenuItem
        Action = Sair
      end
    end
    object Planejamento2: TMenuItem
      Caption = '&Planejamento'
      object Estrutura1: TMenuItem
        Caption = '&Estrutura'
        object EstruturaOrganizacional1: TMenuItem
          Caption = '&Organiza'#231#227'o'
          OnClick = EstruturaOrganizacional1Click
        end
        object CatalogodeCulturas1: TMenuItem
          Caption = 'Ca&talogo de Culturas'
          OnClick = CatalogodeCulturas1Click
        end
        object reas1: TMenuItem
          Caption = #193'reas'
          object LancAreas: TMenuItem
            Caption = '&Lan'#231'amentos'
            OnClick = LancAreasClick
          end
          object Manuteno1: TMenuItem
            Caption = '&Manuten'#231#227'o'
            Hint = 'Atualiza Rela'#231#227'o Quadras/Setor'
            Visible = False
            OnClick = Manuteno1Click
          end
        end
        object Plantio1: TMenuItem
          Caption = '&Cadastro Planta'#231#245'es '
          object Lanamentos3: TMenuItem
            Caption = '&Lan'#231'amentos'
            OnClick = Lanamentos3Click
          end
        end
        object AlteraCRsemBloco1: TMenuItem
          Caption = 'Altera C.R.s em Bloco'
          Visible = False
          OnClick = AlteraCRsemBloco1Click
        end
        object RelaoGerenciaxContabil1: TMenuItem
          Caption = 'Cria &Rela'#231#227'o Gerencia x Contabil'
          Visible = False
          OnClick = RelaoGerenciaxContabil1Click
        end
        object PlanodeContasGerencial1: TMenuItem
          Caption = '&Plano de Contas Gerencial'
          Visible = False
          OnClick = PlanodeContasGerencial1Click
        end
        object RainForestSetores1: TMenuItem
          Caption = 'RainForest Setores'
          Visible = False
          OnClick = RainForestSetores1Click
        end
        object fert_geral: TMenuItem
          Caption = '&Fertilidade'
          object ImportaExcel1: TMenuItem
            Caption = 'Importa Excel'
            OnClick = ImportaExcel1Click
          end
        end
      end
    end
    object ParceriaAgrcola1: TMenuItem
      Caption = '&Parcerias Agr'#237'cola'
      HelpContext = 400
      Hint = 'Cadastra e consulta de cadastro de parceiros'
      object CadastroParceiros1: TMenuItem
        Action = CadParc
        Enabled = False
      end
      object Partilha1: TMenuItem
        Caption = '&Partilha '
        Hint = 'Emite recibo de partilha.'
        OnClick = Partilha1Click
      end
      object ContaCorrenteParceiros1: TMenuItem
        Caption = 'Conta Corrente Parceiros'
        OnClick = ContaCorrenteParceiros1Click
      end
      object UsoInsumoseServios1: TMenuItem
        Caption = '&Insumos e Servi'#231'os'
        OnClick = UsoInsumoseServios1Click
      end
      object ResultadosGlebas1: TMenuItem
        Caption = 'Resultados Glebas'
        OnClick = ResultadosGlebas1Click
      end
    end
    object Producao1: TMenuItem
      Caption = 'Prod&u'#231#227'o'
      object CatalogodeProdutos1: TMenuItem
        Caption = '&Catalogo de Produtos'
        OnClick = CatalogodeProdutos1Click
      end
      object novissimo: TMenuItem
        Caption = '&Lancamentos<New>'
        OnClick = novissimoClick
      end
      object Relatorio_Lotes: TMenuItem
        Caption = '&Relatorio Lotes'
        OnClick = Relatorio_LotesClick
      end
      object ComparaSafras1: TMenuItem
        Caption = 'Compara Safras'
        OnClick = ComparaSafra1Click
      end
      object ComparaGlebas1: TMenuItem
        Caption = 'Compara Produ'#231#227'o'
        Visible = False
        OnClick = ComparaGlebas1Click
      end
      object CacauClassificao1: TMenuItem
        Caption = 'Cacau Classifica'#231#227'o'
        OnClick = CacauClassificao1Click
      end
      object Lancamentos3: TMenuItem
        Caption = '&VelhoLancamentos'
        Visible = False
        OnClick = Lancamentos3Click
      end
      object menuItem_Cria_Triagem_Mov: TMenuItem
        Caption = 'Novo <Teste>'
        Visible = False
        OnClick = menuItem_Cria_Triagem_MovClick
      end
    end
    object Trabalhos1: TMenuItem
      Caption = '&Trabalhos'
      object TrabalhadoresCLT1: TMenuItem
        Caption = 'Tra&balhadores C.L.T.'
        object Cadastro1: TMenuItem
          Caption = '&Cadastro'
          OnClick = Cadastro1Click
        end
        object LancamentoSimples: TMenuItem
          Caption = 'Lan'#231'amento Simples'
          OnClick = LancamentoSimplesClick
        end
        object InsumopeloPonto: TMenuItem
          Caption = 'Insumos Semanal'
          OnClick = InsumopeloPontoClick
        end
        object Lancamentos2: TMenuItem
          Caption = '&Lancamentos'
          Visible = False
          OnClick = Lancamentos2Click
        end
        object atualizafolha: TMenuItem
          Caption = '&Atualiza Folha'
          OnClick = atualizafolhaClick
        end
        object Relatorios2: TMenuItem
          Caption = '&Relatorios'
          OnClick = Relatorios2Click
        end
        object Frias2: TMenuItem
          Caption = '&F'#233'rias'
          OnClick = FriasClick
        end
        object REscisa: TMenuItem
          Caption = 'Re&scis'#244'es'
          ShortCut = 16467
          OnClick = REscisaClick
        end
        object DecimoTerceiro1: TMenuItem
          Caption = '&Decimo Terceiro'
          OnClick = DecimoClick
        end
        object EstatisticasTrabalho1: TMenuItem
          Caption = '&Estatisticas Trabalho'
          Visible = False
          object Atualizar1: TMenuItem
            Caption = 'Atualizar'
            OnClick = Atualizar1Click
          end
          object ProdutividadePrticas1: TMenuItem
            Caption = 'Produtividade Pr'#225'ticas'
            OnClick = ProdutividadePrticas1Click
          end
          object ProdutividadeTrabalhador1: TMenuItem
            Caption = 'Produtividade Trabalhador'
            OnClick = ProdutividadeTrabalhador1Click
          end
        end
        object CliRelatorios1: TMenuItem
          Caption = 'Cli_Relatorios'
          Visible = False
        end
        object SEFIPExporta1: TMenuItem
          Caption = 'SEFIP Exporta'
          OnClick = SEFIPExporta1Click
        end
        object RaisExporta: TMenuItem
          Caption = 'Exporta RAIS'
          OnClick = RaisExportaClick
        end
        object Salarios: TMenuItem
          Caption = 'Salarios'
          OnClick = SalariosClick
        end
        object FeriasPassivo: TMenuItem
          Caption = 'Passivo F'#233'rias'
          OnClick = FeriasPassivoClick
        end
        object CltCodigos1: TMenuItem
          Caption = 'Clt Codigos'
          OnClick = CltCodigos1Click
        end
        object menuBancoHoras: TMenuItem
          Caption = 'Banco &Horas'
          OnClick = menuBancoHorasClick
        end
      end
      object TabelasEncargos1: TMenuItem
        Caption = '&Encargos e Indices'
        OnClick = TabelasEncargos1Click
      end
      object Relatrios1: TMenuItem
        Caption = '&Relat'#243'rios'
        Visible = False
        object RelatorioEconomico1: TMenuItem
          Caption = 'Relatorio Economico'
          Visible = False
          OnClick = RelatorioEconomico1Click
        end
        object RelatorioRural1: TMenuItem
          Caption = 'Relatorio &Rural'
          Visible = False
          OnClick = RelatorioRural1Click
        end
        object ComprasPeriodo1: TMenuItem
          Caption = '&Compras Periodo'
          Visible = False
          OnClick = ComprasPeriodo1Click
        end
      end
    end
    object estoque1: TMenuItem
      Caption = 'Almo&xarifado'
      object CategoriasdeItemsdeEstoque1: TMenuItem
        Caption = 'Categorias de &Materiais'
        OnClick = CategoriasdeItemsdeEstoque1Click
      end
      object cadastrodeItens1: TMenuItem
        Caption = '&Cadastro de Itens'
        OnClick = cadastrodeItens1Click
      end
      object SaidasdoEstoque1: TMenuItem
        Caption = '&Saida de Itens'
        OnClick = SaidasdoEstoque1Click
      end
      object EntradaItens1: TMenuItem
        Caption = '&Entrada de Itens'
        Hint = 'Entrada'
        OnClick = EntradaItens1Click
      end
      object novatransferencia: TMenuItem
        Caption = '&Transf.Depositos (New)'
        OnClick = novatransferenciaClick
      end
      object TransfDepositos1: TMenuItem
        Caption = '&Transf. Depositos(Velho)'
        Visible = False
        OnClick = TransfDepositos1Click
      end
      object RelatrioDepsitos1: TMenuItem
        Caption = '&Relat'#243'rio Dep'#243'sitos'
        OnClick = RelatrioDepsitos1Click
      end
      object AtualizaAlmoxarifadoCMedio1: TMenuItem
        Caption = 'Atualiza Almoxarifado C.Medio'
        OnClick = AtualizaAlmoxarifadoCMedio1Click
      end
      object Relatrio1: TMenuItem
        Caption = 'Relat'#243'rio Cont'#225'bil Insumos'
        OnClick = Relatrio1Click
      end
    end
    object Gerencial1: TMenuItem
      Caption = '&Gerencial'
      object ClassificaoLanamentos1: TMenuItem
        Caption = 'Cla&ssifica'#231#227'o Gerencial'
        object GruposServicosConformidade: TMenuItem
          Caption = 'Grupos Servicos '
          OnClick = GruposServicosConformidadeClick
        end
        object Estruturada1: TMenuItem
          Caption = '&Cat'#225'logo '
          Hint = 'Modelos e Eventos'
          OnClick = EstruturaCusto1Click
        end
        object EventosAtividades1: TMenuItem
          Caption = '&Eventos/Atividades'
          OnClick = EventosAtividades1Click
        end
        object Panorama1: TMenuItem
          Caption = '&Panorama'
          OnClick = ClassificaoLanamentos1Click
        end
        object iposdeMovimento1: TMenuItem
          Caption = '&Tipos de Movimento'
          OnClick = iposdeMovimento1Click
        end
      end
      object RelatrioGerencial1: TMenuItem
        Caption = '&Relat'#243'rio CuboDecision'
        Visible = False
        OnClick = RelatrioGerencial1Click
      end
      object RelatorioEconomico2: TMenuItem
        Caption = '&Relatorio Economico (Diretos)'
        Visible = False
        OnClick = RelatorioEconomico2Click
      end
      object RelEconomico20091: TMenuItem
        Caption = 'Rel.&Economico'
        OnClick = RelEconomico20091Click
      end
      object AjusteLanamentosGerencial1: TMenuItem
        Caption = 'Ajuste Lan'#231'amentos Gerencial'
        OnClick = AjusteLanamentosGerencial1Click
      end
      object RazoGerencial1: TMenuItem
        Caption = 'Raz'#227'o Gerencial'
        OnClick = RazoGerencial1Click
      end
      object Acomp_Orçamento: TMenuItem
        Caption = '&Acompanhamento Or'#231'amentos'
        OnClick = Acomp_OrçamentoClick
      end
      object RelatorioAtividadesCLTPONTO1: TMenuItem
        Caption = 'Relatorio Atividades CLTPONTO'
        OnClick = RelatorioAtividadesCLTPONTO1Click
      end
    end
    object NFiscaisProduo1: TMenuItem
      Caption = 'Controle &N.Fiscais'
      object ConfiguraoXML1: TMenuItem
        Caption = 'Configura'#231#227'o XML'
        OnClick = ConfiguraoXML1Click
      end
      object NFiscaisProduo2: TMenuItem
        Caption = '&N.Fiscais Produ'#231#227'o'
        OnClick = NFiscaisProduo2Click
      end
      object ContratosVendas1: TMenuItem
        Caption = '&Contratos Vendas'
        OnClick = ContratosVendas1Click
      end
      object Estabelecimentos1: TMenuItem
        Caption = '&Estabelecimentos'
        OnClick = Estabelecimentos1Click
      end
      object FirmasCompradoras1: TMenuItem
        Caption = '&Firmas Compradoras '
        OnClick = FirmasCompradoras1Click
      end
      object PreoMedioVendas1: TMenuItem
        Caption = 'Pre'#231'o Medio Vendas'
        OnClick = PreoMedioVendas1Click
      end
      object GerarNFe: TMenuItem
        Caption = 'Gerar NFe (ACBr)'
        Enabled = False
        OnClick = GerarNFeClick
      end
      object LeiaExcelDBF1: TMenuItem
        Caption = 'Leia Excel_DBF'
        Visible = False
        OnClick = LeiaExcelDBF1Click
      end
      object NFiscaisProduoNew1: TMenuItem
        Caption = 'N.Fiscais Produ'#231#227'o <New>'
        OnClick = NFiscaisProduoNew1Click
      end
    end
    object Contabil1: TMenuItem
      Caption = '&Financeiro'
      object Financeiro2: TMenuItem
        Caption = '&Financeiro'
        OnClick = Financeiro2Click
      end
      object PagareReceber1: TMenuItem
        Caption = '&Pagar&&Receber '
        OnClick = PagareReceber1Click
      end
      object PlanoContas: TMenuItem
        Caption = 'Plano de &Contas'
        OnClick = PlanoContasClick
      end
      object RelaoGerencialxContbil1: TMenuItem
        Caption = '&Rela'#231#227'o Gerencial x Cont'#225'bil'
        OnClick = RelaoGerencialxContbil1Click
      end
    end
    object Rateio1: TMenuItem
      Caption = '&Rateio'
      object PrepareRateio1: TMenuItem
        Caption = 'Prepare &Rateio'
        OnClick = PrepareRateio1Click
      end
      object LanamentoRateio1: TMenuItem
        Caption = '&Lan'#231'amento Rateio'
        OnClick = LanamentoRateio1Click
      end
    end
    object SqlServerExportaeImporta1: TMenuItem
      Caption = 'Transfere(Sql) '
      object Exporta1: TMenuItem
        Caption = 'Exporta'
        object EscritorioFazenda1: TMenuItem
          Caption = 'Escritorio->Fazenda'
          object DadosCadastro1: TMenuItem
            Caption = 'Dados Cadastro'
            OnClick = DadosCadastro1Click
          end
          object SoMovimentos1: TMenuItem
            Caption = 'S'#243' Movimentos'
            OnClick = SoMovimentos1Click
          end
        end
      end
      object Importa1: TMenuItem
        Caption = 'Importa'
      end
    end
    object Rastreabilidade1: TMenuItem
      Caption = '&Rastreab/Certific'
      object ContratoseLotes1: TMenuItem
        Caption = 'Contratos e Lotes'
        OnClick = ContratoseLotes1Click
      end
      object Certificaes1: TMenuItem
        Caption = 'Certifica'#231#245'es'
        OnClick = Certificaes1Click
      end
      object QualificaLote1: TMenuItem
        Caption = 'Qualifica Lote'
        Visible = False
        OnClick = QualificaLote1Click
      end
      object ajustesPeso: TMenuItem
        Caption = 'Ajustes Pesagem Cacau'
        object ComplentoContrato1: TMenuItem
          Caption = 'Complemento Contrato'
          OnClick = ComplentoContrato1Click
        end
        object AjustesInternos1: TMenuItem
          Caption = 'Ajustes Internos'
          OnClick = AjustesInternos1Click
          object LancamentoAjustes1: TMenuItem
            Caption = 'Lancamento Ajustes'
            OnClick = LancamentoAjustes1Click
          end
          object CalculeAjusteInterno1: TMenuItem
            Caption = 'Calcule Ajuste Interno'
            OnClick = CalculeAjusteInterno1Click
          end
        end
      end
    end
    object Ferramentas1: TMenuItem
      Caption = '&Ferramentas'
      object CheckConformidadeDados1: TMenuItem
        Caption = 'Check Conformidade Dados'
        OnClick = CheckConformidadeDados1Click
      end
      object OrdensdeVendaParceiros1: TMenuItem
        Caption = 'Ordens de Venda Parceiros'
        OnClick = OrdensdeVendaParceiros1Click
      end
      object Disponibiliade1: TMenuItem
        Caption = 'Disponibilidade'
        OnClick = Disponibiliade1Click
      end
      object NFParceiros1: TMenuItem
        Caption = 'N.F.Parceiros'
        OnClick = NFParceiros1Click
      end
      object AjusteCCParcerias1: TMenuItem
        Caption = '&Ajuste CC/Parcerias'
        OnClick = AjusteCCParcerias1Click
      end
      object VendasParceria1: TMenuItem
        Caption = '&Vendas Parceria'
        OnClick = VendasParceria1Click
      end
      object Importa: TMenuItem
        Caption = 'Importa'
        object IP_SETORES_Servidor: TMenuItem
          Caption = 'Setor->Escrit'#243'rio(XP_)'
          OnClick = ImportaClick
        end
        object IP_Servidor_Setores: TMenuItem
          Caption = 'Escrit'#243'rio->Setor'
          Enabled = False
          object IP_Serv_Setor: TMenuItem
            Caption = 'Movimento(IP_)'
            OnClick = IP_Serv_SetorClick
          end
          object IP_Serv_Set_Cadastros: TMenuItem
            Caption = 'Dados Cadastrais'
            OnClick = IP_Serv_Set_CadastrosClick
          end
        end
      end
      object ExportaDados: TMenuItem
        Caption = ' &Exporta'
        object xpServidor_Setor: TMenuItem
          Caption = 'Escritorio->Setor'
          object Servidor_Setor_Cadastrais: TMenuItem
            Caption = 'Dados &Cadastrais e Movimento (inicial)'
            Enabled = False
            OnClick = Servidor_Setor_CadastraisClick
          end
          object servidor_setor_movimento: TMenuItem
            Caption = 'Movimento Atualizado(IP_)'
            OnClick = servidor_setor_movimentoClick
          end
          object exportasocadastro: TMenuItem
            Caption = 'S'#243' Cadastros e Tabelas Auxiliares'
            OnClick = exportasocadastroClick
          end
        end
        object xpSetor_Servidor: TMenuItem
          Caption = 'Setor->Escrit'#243'rio'
          Enabled = False
          object Setor_Servidor_movimento: TMenuItem
            Caption = 'Dados de &Movimento'
            OnClick = Setor_Servidor_movimentoClick
          end
        end
      end
      object CheckSdoVendas1: TMenuItem
        Caption = 'Check Saldo Vendas Parceiros'
        Visible = False
        OnClick = CheckSdoVendas1Click
      end
      object AjusteContratosProdutoxFechas1: TMenuItem
        Caption = 'Ajuste Contratos(Produto x Fechas)'
        Visible = False
        OnClick = AjusteContratosProdutoxFechas1Click
      end
      object AlteraTabelasID1: TMenuItem
        Caption = 'Altera Tabelas(ID)'
        Visible = False
      end
      object esteFiltro1: TMenuItem
        Caption = 'TesteFiltro'
        Visible = False
        OnClick = esteFiltro1Click
      end
      object BlocosVelhosNovos1: TMenuItem
        Caption = 'Blocos Velhos -> Novos'
        Visible = False
        OnClick = BlocosVelhosNovos1Click
      end
      object MySqltoDBF1: TMenuItem
        Caption = 'MySql to DBF'
        Visible = False
        OnClick = MySqltoDBF1Click
      end
      object SQLite1: TMenuItem
        Caption = 'SQLite'
        Visible = False
        OnClick = SQLite1Click
      end
      object Android_root: TMenuItem
        Caption = 'Android Root'
        Visible = False
        OnClick = Android_rootClick
      end
      object Recall1: TMenuItem
        Caption = 'Recall'
        Visible = False
        OnClick = Recall1Click
      end
      object esteNfxml1: TMenuItem
        Caption = 'Teste_Nf_xml'
        OnClick = esteNfxml1Click
      end
      object GeraTabelaNMC1: TMenuItem
        Caption = '&Gera Tabela NMC'
        Visible = False
        OnClick = GeraTabelaNMC1Click
      end
      object esteCLTsalarios1: TMenuItem
        Caption = 'Direto Ponto'
        OnClick = esteCLTsalarios1Click
      end
      object estandoAssincCalls1: TMenuItem
        Caption = 'Testando AssincCalls'
        Visible = False
        OnClick = estandoAssincCalls1Click
      end
      object estandoclientesXML1: TMenuItem
        Caption = 'Testando_clientes_XML'
        OnClick = estandoclientesXML1Click
      end
      object testapi: TMenuItem
        Caption = 'Test Api Request'
        OnClick = testapiClick
      end
    end
    object Contabilidade1: TMenuItem
      Caption = '&Contabilidade'
      object Transferencias1: TMenuItem
        Caption = '&Transferencias'
        OnClick = Transferencias1Click
      end
      object FazendaContab1: TMenuItem
        Caption = 'Fazenda_Contab'
        OnClick = FazendaContab1Click
      end
      object trnsMOVIN: TMenuItem
        Caption = 'Transfere para o MOVFIN'
        OnClick = trnsMOVINClick
      end
      object ransfNovasContasdoPlacon1: TMenuItem
        Caption = '&Transf. Novas Contas do Placon'
        OnClick = ransfNovasContasdoPlacon1Click
      end
      object Balanco: TMenuItem
        Caption = '&Balan'#231'o'
        Visible = False
        OnClick = BalancoClick
      end
      object menuDiario: TMenuItem
        Caption = '&Diario'
        Visible = False
        OnClick = menuDiarioClick
      end
    end
    object riagemCacau1: TMenuItem
      Caption = '&Triagem Cacau'
      object InformesCacauEspecial1: TMenuItem
        Caption = '&Informes Cacau Especial'
        OnClick = InformesCacauEspecial1Click
      end
    end
  end
  object Timer1: TTimer
    OnTimer = Timer1Timer
    Left = 344
    Top = 104
  end
  object ApplicationEvents1: TApplicationEvents
    OnHint = ApplicationEvents1Hint
    Left = 232
    Top = 184
  end
  object ImageList1: TImageList
    Left = 264
    Top = 88
    Bitmap = {
      494C010102000400100010001000FFFFFFFFFF10FFFFFFFFFFFFFFFF424D3600
      0000000000003600000028000000400000001000000001002000000000000010
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      800000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000080800000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      80000000800000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000080
      8000000000000080800000000000008080000000000000808000000000000080
      8000000000000000000000000000000000000000000000000000000000000000
      8000000080000000800000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000808000000000000000000000808000008080000000
      0000000000000000000000000000000000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      000000000000000000000000000000000000C0C0C00000808000008080000080
      8000008080000080800000808000008080000080800000000000008000000080
      8000008080000000000000000000000000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      000000000000000000000000000000000000FFFFFF0000808000008080000080
      800000808000008080000080800000808000008080000080800000FFFF000000
      00000080800000FFFF0000000000000000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      000000000000000000000000000000000000FFFFFF0000808000008080000080
      800000808000008080000080800000FFFF0000FFFF00000000000080800000FF
      FF0000FFFF000000000000000000000000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      000000000000000000000000000000000000FFFFFF00FFFFFF00008080000080
      8000008080000080800000FFFF0000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF000000000000808000FFFFFF00000000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      00000000000000000000000000000000000080000000FFFFFF00C0C0C00000FF
      FF0000000000000000000080800000FFFF0000FFFF0000808000000000000080
      80000080800000000000FFFFFF00800000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      00000000000000000000000000000000000080000000FFFFFF00C0C0C00000FF
      FF0000FFFF0000FFFF0000000000000000000000000000808000008080000080
      800000808000FFFFFF00FFFFFF00800000000000000000000000000000000000
      8000000080000000800000FFFF000000000000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000008000000080000000FFFFFF000000
      000000FFFF0000FFFF0000808000008080000080800000FFFF0000FFFF0000FF
      FF0000808000FFFFFF0080000000800000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000008000000080000000000000000000
      000000000000008080000080800000FFFF000080800000000000000000000000
      0000FFFFFF008000000080000000800000000000000000000000000000000000
      800000008000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000008000000080000000800000000000000000000000000000000000
      8000FFFF0000000080000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000080000000800000000000000000000000000000000000
      8000FFFF0000FFFF00000000000000FFFF0000FFFF0000FFFF0000FFFF0000FF
      FF00000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      0000000000000000000000000000000000000000000000000000000000000000
      000000000000000000000000000000000000424D3E000000000000003E000000
      2800000040000000100000000100010000000000800000000000000000000000
      000000000000000000000000FFFFFF00FFFFC00700000000FF7FC00700000000
      E00FC00700000000C00FC007000000000007C007000000000003C00700000000
      0003C007000000000000C007000000000000C007000000000000C00700000000
      0000C007000000000000C007000000000800C007000000007FF0C00700000000
      FFFCC00700000000FFFEC0070000000000000000000000000000000000000000
      000000000000}
  end
  object ActionPrincipal: TActionList
    Images = ImageList1
    Left = 336
    Top = 32
    object Sair: TAction
      Category = 'Arquivo'
      Caption = '&Sair'
      HelpContext = 400
      Hint = 'Sa'#237'da do sistema e retorno ao windows'
      ImageIndex = 1
      OnExecute = SairExecute
    end
    object CadParc: TAction
      Category = 'Parceira'
      Caption = 'Cadastro/Parceiros'
      Hint = 'Cadastra e consulta Parceiros'
      ImageIndex = 0
      OnExecute = CadParcExecute
    end
    object CadParceiros: TAction
      Category = 'Parceira'
      Caption = '&Cadastro Parceiros'
      OnExecute = CadParcExecute
    end
    object Inicial: TAction
      Category = 'Parceira'
    end
  end
  object PopupMenu1: TPopupMenu
    Left = 56
    Top = 144
  end
end
