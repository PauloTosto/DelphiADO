object frmMenu: TfrmMenu
  Left = 239
  Top = 123
  HelpContext = 100
  Caption = 
    'FRVJ - Fazendas Reunidas Vale do Juliana - Sistema Integrado de ' +
    'Informa'#231#245'es'
  ClientHeight = 377
  ClientWidth = 611
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIForm
  Menu = MainMenu1
  OldCreateOrder = False
  Position = poDefault
  Visible = True
  WindowState = wsMaximized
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
    Width = 611
    Height = 32
    AutoSize = True
    Bands = <
      item
        Control = ToolBar1
        ImageIndex = -1
        MinHeight = 28
        Width = 605
      end>
    DockSite = True
    ExplicitWidth = 116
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
    Top = 365
    Width = 611
    Height = 12
    Panels = <
      item
        Width = 520
      end
      item
        Alignment = taCenter
        Width = 50
      end>
    ExplicitTop = -12
    ExplicitWidth = 116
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
          OnClick = AlteraCRsemBloco1Click
        end
        object RelaoGerenciaxContabil1: TMenuItem
          Caption = 'Cria &Rela'#231#227'o Gerencia x Contabil'
          OnClick = RelaoGerenciaxContabil1Click
        end
        object PlanodeContasGerencial1: TMenuItem
          Caption = '&Plano de Contas Gerencial'
          OnClick = PlanodeContasGerencial1Click
        end
        object RainForestSetores1: TMenuItem
          Caption = 'RainForest Setores'
          OnClick = RainForestSetores1Click
        end
      end
      object Planejamento1: TMenuItem
        Caption = 'Pro&gramas de A'#231#227'o '
        object Programas1: TMenuItem
          Caption = 'Lan'#231'amentos por &Centro'
          Visible = False
          OnClick = Programas1Click
        end
        object LanamentosporCategoria1: TMenuItem
          Caption = '&Lan'#231'amentos por Categoria'
          OnClick = LanamentosporCategoria1Click
        end
        object Previso1: TMenuItem
          Caption = 'Relatorio &Previs'#227'o'
          OnClick = Previso1Click
        end
      end
    end
    object ParceriaAgrcola1: TMenuItem
      Caption = '&Parcerias Agr'#237'cola'
      HelpContext = 400
      Hint = 'Cadastra e consulta de cadastro de parceiros'
      object CadastroParceiros1: TMenuItem
        Action = CadParc
      end
      object Partilha1: TMenuItem
        Caption = '&Partilha '
        Hint = 'Emite recibo de partilha.'
        OnClick = Partilha1Click
      end
      object FolhaInvestimentos1: TMenuItem
        Caption = 'F&olha Investimentos'
        OnClick = FolhaPag1Click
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
      object Lancamentos3: TMenuItem
        Caption = '&Lancamentos'
        OnClick = Lancamentos3Click
      end
      object ComparaSafras1: TMenuItem
        Caption = 'Compara Safras'
        OnClick = ComparaSafra1Click
      end
      object ComparaGlebas1: TMenuItem
        Caption = 'Compara Produ'#231#227'o'
        OnClick = ComparaGlebas1Click
      end
    end
    object Trabalhos1: TMenuItem
      Caption = '&Trabalhos'
      object CooperativaParceiros1: TMenuItem
        Caption = '&Cooperativa Parceiros'
        Visible = False
        object Lancament1: TMenuItem
          Caption = '&Lancamentos'
        end
        object RelServicos: TMenuItem
          Caption = 'Relatorio &Praticas'
        end
      end
      object Associados1: TMenuItem
        Caption = 'C&ooperativa de Trabalho '
        Visible = False
        object cadast: TMenuItem
          Caption = '&Cadastro'
        end
        object Lancamentos1: TMenuItem
          Caption = '&Lancamentos'
        end
        object Relatorios1: TMenuItem
          Caption = '&Relatorios'
        end
      end
      object TrabalhadoresCLT1: TMenuItem
        Caption = 'Tra&balhadores C.L.T.'
        object Cadastro1: TMenuItem
          Caption = '&Cadastro'
          OnClick = Cadastro1Click
        end
        object Lancamentos2: TMenuItem
          Caption = '&Lancamentos'
          OnClick = Lancamentos2Click
        end
        object Relatorios2: TMenuItem
          Caption = '&Relatorios'
          OnClick = Relatorios2Click
        end
        object Frias2: TMenuItem
          Caption = '&F'#233'rias'
          OnClick = FriasClick
        end
        object DecimoTerceiro1: TMenuItem
          Caption = '&Decimo Terceiro'
          OnClick = DecimoClick
        end
        object EstatisticasTrabalho1: TMenuItem
          Caption = '&Estatisticas Trabalho'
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
        end
      end
      object Adiantamentos1: TMenuItem
        Caption = '&Adiantamentos'
        OnClick = Adiantamentos1Click
      end
      object TabelasEncargos1: TMenuItem
        Caption = '&Encargos e Indices'
        OnClick = TabelasEncargos1Click
      end
      object Relatrios1: TMenuItem
        Caption = '&Relat'#243'rios'
        object RelatorioEconomico1: TMenuItem
          Caption = 'Relatorio Economico'
          Visible = False
          OnClick = RelatorioEconomico1Click
        end
        object CooTraBsRelatorio1: TMenuItem
          Caption = 'CooTraBs - Relatorio'
          Visible = False
          OnClick = CooTraBsRelatorio1Click
        end
        object RelatorioRural1: TMenuItem
          Caption = 'Relatorio &Rural'
          OnClick = RelatorioRural1Click
        end
        object ComprasPeriodo1: TMenuItem
          Caption = '&Compras Periodo'
          Visible = False
          OnClick = ComprasPeriodo1Click
        end
      end
      object Avulsos1: TMenuItem
        Caption = '&Avulsos'
        object CadastroAvulso1: TMenuItem
          Caption = '&Cadastro Avulso'
          OnClick = CadastroAvulso1Click
        end
        object Lanamentos2: TMenuItem
          Caption = '&Lan'#231'amentos'
          OnClick = Lanamentos2Click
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
      object TransfDepositos1: TMenuItem
        Caption = '&Transf. Depositos'
        OnClick = TransfDepositos1Click
      end
      object RelatrioDepsitos1: TMenuItem
        Caption = '&Relat'#243'rio Dep'#243'sitos'
        OnClick = RelatrioDepsitos1Click
      end
    end
    object Gerencial1: TMenuItem
      Caption = '&Gerencial'
      object Lanamentos1: TMenuItem
        Caption = '&Lan'#231'amentos'
        OnClick = Lanamentos1Click
      end
      object ClassificaoLanamentos1: TMenuItem
        Caption = 'Cla&ssifica'#231#227'o Gerencial'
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
        OnClick = RelatrioGerencial1Click
      end
      object RelatorioEconomico2: TMenuItem
        Caption = '&Relatorio Economico (Diretos)'
        OnClick = RelatorioEconomico2Click
      end
      object RelEconomico20091: TMenuItem
        Caption = 'Rel.&Economico 2009'
        OnClick = RelEconomico20091Click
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
      object RecibosdeTerceiros1: TMenuItem
        Caption = '&Recibo de Terceiros'
        Enabled = False
        OnClick = RecibosdeTerceiros1Click
      end
      object PlanoContas: TMenuItem
        Caption = 'Plano de &Contas'
        OnClick = PlanoContasClick
      end
      object RelaoGerencialxContbil1: TMenuItem
        Caption = '&Rela'#231#227'o Gerencial x Cont'#225'bil'
        OnClick = RelaoGerencialxContbil1Click
      end
      object NFiscaisProduo1: TMenuItem
        Caption = 'Controle &N.Fiscais'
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
    object Ferramentas1: TMenuItem
      Caption = '&Ferramentas'
      object MudeDOSWindowsPontoseRecibos1: TMenuItem
        Caption = '&Mude DOS Windows (Pontos e Recibos)'
        Visible = False
        OnClick = MudeDOSWindowsPontoseRecibos1Click
      end
      object ReindexiodeTabelas1: TMenuItem
        Caption = 'Reindexa'#231#227'o'
        Visible = False
      end
      object novasTabelas1: TMenuItem
        Caption = '&NovasTabelas'
        Visible = False
        OnClick = novasTabelas1Click
      end
      object PLanilhaExc: TMenuItem
        Caption = 'Montagem Planilha Excel'
        Visible = False
        OnClick = PLanilhaExcClick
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
      object PreencheHistricoContabilGerencial1: TMenuItem
        Caption = '&Preenche Hist'#243'rico (Contabil ->Gerencial )'
        Visible = False
        OnClick = PreencheHistricoContabilGerencial1Click
      end
      object NFiscaisxItensFiscais1: TMenuItem
        Caption = 'N.Fiscais x Itens Fiscais'
        Visible = False
        OnClick = NFiscaisxItensFiscais1Click
      end
      object AcerteServico1: TMenuItem
        Caption = 'Acerte Servico'
        OnClick = AcerteServico1Click
      end
      object AcertaModeloServio1: TMenuItem
        Caption = '&Acerta Modelo/Servi'#231'o'
        OnClick = AcertaModeloServio1Click
      end
      object Importa: TMenuItem
        Caption = 'Importa'
        OnClick = ImportaClick
      end
      object ExportaDados: TMenuItem
        Caption = '&Exporta'
        object DadosCadastrais1: TMenuItem
          Caption = 'Dados &Cadastrais '
          OnClick = DadosCadastrais1Click
        end
        object DadosdeMovimento1: TMenuItem
          Caption = 'Dados de &Movimento'
          OnClick = DadosdeMovimento1Click
        end
      end
      object ransfCCorrente1: TMenuItem
        Caption = '&Transf.C/Corrente'
        OnClick = ransfCCorrente1Click
      end
      object CheckSdoVendas1: TMenuItem
        Caption = 'Check Saldo Vendas Parceiros'
        OnClick = CheckSdoVendas1Click
      end
      object AjusteContratosProdutoxFechas1: TMenuItem
        Caption = 'Ajuste Contratos(Produto x Fechas)'
        OnClick = AjusteContratosProdutoxFechas1Click
      end
      object EnumeraoCLT1: TMenuItem
        Caption = 'Enumera'#231#227'o CLT'
        Enabled = False
        Visible = False
        OnClick = EnumeraoCLT1Click
      end
      object CompacteCLTFOLHA1: TMenuItem
        Caption = 'Compacte CLTFOLHA'
        OnClick = CompacteCLTFOLHA1Click
      end
      object CompacteCLTADIAN1: TMenuItem
        Caption = 'Compacte CLTADIAN'
        OnClick = CompacteCLTADIAN1Click
      end
      object AlteraTabelasID1: TMenuItem
        Caption = 'Altera Tabelas(ID)'
        OnClick = AlteraTabelasID1Click
      end
      object esteFiltro1: TMenuItem
        Caption = 'TesteFiltro'
        OnClick = esteFiltro1Click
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
    end
  end
  object Timer1: TTimer
    OnTimer = Timer1Timer
    Left = 344
    Top = 104
  end
  object ApplicationEvents1: TApplicationEvents
    OnHint = ApplicationEvents1Hint
    Left = 296
    Top = 24
  end
  object ImageList1: TImageList
    Left = 264
    Top = 88
    Bitmap = {
      494C010102000400080010001000FFFFFFFFFF10FFFFFFFFFFFFFFFF424D3600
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
      OnExecute = InicialExecute
      OnUpdate = InicialUpdate
    end
  end
  object PopupMenu1: TPopupMenu
    Left = 56
    Top = 144
  end
end
