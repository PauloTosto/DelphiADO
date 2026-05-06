object frmNFe_Produtos: TfrmNFe_Produtos
  Left = 0
  Top = 0
  Caption = 'Produto e Servi'#231'o'
  ClientHeight = 610
  ClientWidth = 899
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 899
    Height = 41
    Align = alTop
    TabOrder = 0
    ExplicitLeft = 80
    ExplicitTop = 24
    ExplicitWidth = 185
  end
  object Panel2: TPanel
    Left = 0
    Top = 569
    Width = 899
    Height = 41
    Align = alBottom
    TabOrder = 1
    ExplicitLeft = 64
    ExplicitTop = 152
    ExplicitWidth = 185
    object btnOk: TButton
      Left = 9
      Top = 10
      Width = 51
      Height = 25
      Caption = 'Ok'
      ModalResult = 1
      TabOrder = 0
    end
    object btnFechar: TButton
      Left = 66
      Top = 10
      Width = 77
      Height = 25
      Caption = 'Fechar'
      ModalResult = 8
      TabOrder = 1
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 41
    Width = 899
    Height = 528
    ActivePage = dsDados_Prod
    Align = alClient
    TabOrder = 2
    object dsDados_Prod: TTabSheet
      Caption = 'Dados'
      ExplicitWidth = 814
      ExplicitHeight = 402
      object GroupBox1: TGroupBox
        Left = 0
        Top = 0
        Width = 891
        Height = 340
        Align = alTop
        TabOrder = 0
        ExplicitWidth = 865
        object lbCodigoProd: TLabel
          Left = 4
          Top = 13
          Width = 42
          Height = 13
          Caption = '* C'#243'digo'
        end
        object spPesquisarProdutos: TSpeedButton
          Left = 795
          Top = 11
          Width = 65
          Height = 22
          Caption = 'Pesquisar'
        end
        object lbDescricaoProd: TLabel
          Left = 4
          Top = 42
          Width = 55
          Height = 13
          Caption = '* Descri'#231#227'o'
        end
        object lbNCM: TLabel
          Left = 4
          Top = 72
          Width = 31
          Height = 13
          Caption = '* NCM'
        end
        object lbExTipi: TLabel
          Left = 266
          Top = 72
          Width = 35
          Height = 13
          Caption = 'EX TIPI'
        end
        object lbCFOP: TLabel
          Left = 538
          Top = 72
          Width = 36
          Height = 13
          Caption = '* CFOP'
        end
        object lbUnComercial: TLabel
          Left = 4
          Top = 122
          Width = 75
          Height = 15
          Caption = '* Un. Comercial'
        end
        object lbQuantComercial: TLabel
          Left = 266
          Top = 124
          Width = 77
          Height = 13
          Caption = '* Qtd.Comercial'
        end
        object lbValorUnitComercial: TLabel
          Left = 538
          Top = 124
          Width = 105
          Height = 13
          Caption = '* Valor Unit.Comercial'
        end
        object lbUnitTrib: TLabel
          Left = 4
          Top = 153
          Width = 51
          Height = 13
          Caption = '* Un. Trib.'
        end
        object lbQuantTrib: TLabel
          Left = 266
          Top = 153
          Width = 53
          Height = 13
          Caption = '* Qtd.Trib.'
        end
        object lbValorUNitTrib: TLabel
          Left = 538
          Top = 153
          Width = 81
          Height = 13
          Caption = '* Valor Unit.Trib.'
        end
        object Label1: TLabel
          Left = 4
          Top = 182
          Width = 54
          Height = 13
          Caption = 'Tot.Seguro'
        end
        object Label2: TLabel
          Left = 4
          Top = 215
          Width = 23
          Height = 13
          Caption = 'EAN '
        end
        object Label3: TLabel
          Left = 266
          Top = 182
          Width = 45
          Height = 13
          Caption = 'Desconto'
        end
        object Label4: TLabel
          Left = 266
          Top = 215
          Width = 45
          Height = 13
          Caption = 'EAN Trib.'
        end
        object Label5: TLabel
          Left = 538
          Top = 182
          Width = 46
          Height = 13
          Caption = 'Tot.Frete'
        end
        object Label6: TLabel
          Left = 538
          Top = 215
          Width = 136
          Height = 13
          Caption = 'Outras Despesas Acess'#243'rias'
        end
        object Label7: TLabel
          Left = 4
          Top = 245
          Width = 85
          Height = 13
          Caption = '* Valor Tot. Bruto'
        end
        object Label8: TLabel
          Left = 5
          Top = 272
          Width = 87
          Height = 13
          Caption = 'Pedido de Compra'
        end
        object Label9: TLabel
          Left = 266
          Top = 275
          Width = 182
          Height = 13
          Caption = 'N'#250'mero do Item do Pedido de Compra'
        end
        object Label10: TLabel
          Left = 266
          Top = 305
          Width = 131
          Height = 13
          Caption = 'N'#250'mero de Controle da FCI'
        end
        object Label11: TLabel
          Left = 4
          Top = 305
          Width = 88
          Height = 13
          Caption = 'Produto Espec'#237'fico'
        end
        object edCodigoProd: TEdit
          Left = 63
          Top = 11
          Width = 729
          Height = 21
          TabOrder = 0
        end
        object edDescricaoProd: TEdit
          Left = 63
          Top = 40
          Width = 803
          Height = 21
          TabOrder = 1
        end
        object edNCM: TEdit
          Left = 97
          Top = 70
          Width = 155
          Height = 21
          TabOrder = 2
        end
        object edExTipi: TEdit
          Left = 359
          Top = 70
          Width = 156
          Height = 21
          TabOrder = 3
        end
        object cbCFOP: TComboBox
          Left = 688
          Top = 70
          Width = 160
          Height = 21
          TabOrder = 4
        end
        object edUnComercial: TEdit
          Left = 97
          Top = 117
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 5
        end
        object edQuantComercial: TEdit
          Left = 359
          Top = 117
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 6
        end
        object edValorUnitComercial: TEdit
          Left = 688
          Top = 117
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 7
        end
        object Edit1: TEdit
          Left = 97
          Top = 148
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 8
        end
        object edQuantTrib: TEdit
          Left = 359
          Top = 148
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 9
        end
        object edValorUnitTrib: TEdit
          Left = 688
          Top = 145
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 10
        end
        object edTotSeguro: TEdit
          Left = 97
          Top = 179
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 11
        end
        object edEAN: TEdit
          Left = 97
          Top = 211
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 12
        end
        object EdDesconto: TEdit
          Left = 359
          Top = 179
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 13
        end
        object edEANTrib: TEdit
          Left = 359
          Top = 212
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 14
        end
        object EdTotFrete: TEdit
          Left = 688
          Top = 179
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 15
        end
        object EdOutrasDespesas: TEdit
          Left = 688
          Top = 211
          Width = 160
          Height = 21
          NumbersOnly = True
          TabOrder = 16
        end
        object edValorTotalProduto: TEdit
          Left = 97
          Top = 241
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 17
        end
        object cbValorTotalBruto: TCheckBox
          Left = 266
          Top = 244
          Width = 365
          Height = 17
          Caption = 'Valor Total Bruto comp'#245'e o Valor Total dos produtos e servi'#231'os'
          Checked = True
          State = cbChecked
          TabOrder = 18
        end
        object edPedidoCompra: TEdit
          Left = 97
          Top = 269
          Width = 155
          Height = 21
          NumbersOnly = True
          TabOrder = 19
        end
        object edNumeroItemPedidoCompra: TEdit
          Left = 460
          Top = 269
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 20
        end
        object edNumeroControleFCI: TEdit
          Left = 460
          Top = 302
          Width = 156
          Height = 21
          NumbersOnly = True
          TabOrder = 21
        end
        object cbProdutoEspecifico: TComboBox
          Left = 97
          Top = 302
          Width = 155
          Height = 21
          TabOrder = 22
          Items.Strings = (
            'Ve'#237'culo'
            'Medicamento'
            'Armamento'
            'Combust'#237'vel'
            'Papel Imune')
        end
      end
      object gbNVE: TGroupBox
        Left = 3
        Top = 346
        Width = 885
        Height = 154
        Caption = 'NVE (8 no m'#225'ximo)'
        TabOrder = 1
        object sbIncluirNVE: TSpeedButton
          Left = 15
          Top = 128
          Width = 85
          Height = 22
          Caption = 'Incluir'
        end
        object sbDetalharNVE: TSpeedButton
          Left = 111
          Top = 128
          Width = 76
          Height = 22
          Caption = 'Detalhar'
          Enabled = False
        end
        object sbExcluirNVE: TSpeedButton
          Left = 202
          Top = 128
          Width = 85
          Height = 22
          Caption = 'Excluir'
          Enabled = False
        end
        object cbNVESelecionarTodos: TCheckBox
          Left = 11
          Top = 17
          Width = 127
          Height = 17
          Caption = 'Selecionar Todos'
          TabOrder = 0
        end
        object DBGNVE: TDBGrid
          Left = 11
          Top = 40
          Width = 867
          Height = 76
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
    end
    object tsTributos_Prod: TTabSheet
      Caption = 'Tributos'
      ImageIndex = 1
      ExplicitWidth = 814
      ExplicitHeight = 401
      object gbTributos: TGroupBox
        Left = 0
        Top = 0
        Width = 891
        Height = 500
        Align = alClient
        TabOrder = 0
        ExplicitLeft = 120
        ExplicitTop = 40
        ExplicitWidth = 185
        ExplicitHeight = 105
        object lbValorTotalTributos: TLabel
          Left = 12
          Top = 12
          Width = 113
          Height = 13
          Caption = 'Valor Total dos Tributos'
        end
        object edValorTotalTributos: TEdit
          Left = 134
          Top = 10
          Width = 167
          Height = 21
          NumbersOnly = True
          TabOrder = 0
        end
        object rgTipoTributo: TRadioGroup
          Left = 12
          Top = 37
          Width = 185
          Height = 33
          Columns = 2
          ItemIndex = 0
          Items.Strings = (
            'ICMS'
            'ISSQN')
          TabOrder = 1
        end
        object pgTributos: TPageControl
          Left = 12
          Top = 80
          Width = 880
          Height = 415
          ActivePage = tsICMS
          TabOrder = 2
          object tsICMS: TTabSheet
            Caption = 'ICMS'
            object lbRegime: TLabel
              Left = 6
              Top = 18
              Width = 44
              Height = 13
              Caption = '* Regime'
            end
            object cbRegimeTributario: TComboBox
              Left = 66
              Top = 16
              Width = 192
              Height = 21
              ItemIndex = 0
              TabOrder = 0
              Text = 'Tributa'#231#227'o Normal'
              Items.Strings = (
                'Tributa'#231#227'o Normal'
                'Simples Nacional')
            end
            object gbTributacaoNormal: TGroupBox
              Left = 6
              Top = 53
              Width = 855
              Height = 281
              Caption = 'Tributa'#231#227'o Normal'
              TabOrder = 1
              object lbSituacaoTributaria: TLabel
                Left = 14
                Top = 26
                Width = 99
                Height = 13
                Caption = '* Situa'#231#227'o Tribut'#225'ria'
              end
              object lbOrigemTributacaoNormal: TLabel
                Left = 14
                Top = 54
                Width = 43
                Height = 13
                Caption = '* Origem'
              end
              object cbSituacaoTributaria: TComboBox
                Left = 126
                Top = 24
                Width = 707
                Height = 21
                TabOrder = 0
              end
              object cbOrigemTributacaoNormal: TComboBox
                Left = 126
                Top = 52
                Width = 708
                Height = 21
                TabOrder = 1
              end
              object gbVariavel: TGroupBox
                Left = 12
                Top = 103
                Width = 812
                Height = 137
                Caption = 'gbVariavel'
                TabOrder = 2
              end
            end
          end
          object tsIPI: TTabSheet
            Caption = 'IPI'
            ImageIndex = 1
          end
          object tsPIS: TTabSheet
            Caption = 'PIS'
            ImageIndex = 2
          end
          object tsCOFINS: TTabSheet
            Caption = 'COFINS'
            ImageIndex = 3
          end
          object tsImpostoImporta: TTabSheet
            Caption = 'Imposto de Importa'#231#227'o'
            ImageIndex = 4
          end
          object tsISSQN: TTabSheet
            Caption = 'ISSQN'
            ImageIndex = 5
          end
          object tsImpostoDevolvido: TTabSheet
            Caption = 'Imposto Devolvido'
            ImageIndex = 6
          end
        end
      end
    end
    object tsInformaAdcionais: TTabSheet
      Caption = 'Informa'#231#245'es Adcionais'
      ImageIndex = 2
      object memoInformaAdcionais: TMemo
        Left = 0
        Top = 0
        Width = 891
        Height = 305
        Align = alTop
        TabOrder = 0
      end
    end
    object tsDeclaraImporta: TTabSheet
      Caption = 'Declara'#231#245'es de Importa'#231#227'o'
      Enabled = False
      ImageIndex = 3
    end
    object tsExportacoes: TTabSheet
      Caption = 'Exporta'#231#245'es'
      ImageIndex = 4
      object gbExportacao: TGroupBox
        Left = 0
        Top = 0
        Width = 891
        Height = 500
        Align = alClient
        Caption = 'Detalhes da Exporta'#231#227'o (500 no m'#225'ximo)'
        TabOrder = 0
        ExplicitLeft = 136
        ExplicitTop = 112
        ExplicitWidth = 185
        ExplicitHeight = 105
        object SpeedButton1: TSpeedButton
          Left = 14
          Top = 472
          Width = 60
          Height = 22
          Caption = 'Incluir'
        end
        object SpeedButton2: TSpeedButton
          Left = 85
          Top = 472
          Width = 60
          Height = 22
          Caption = 'Detalhar'
          Enabled = False
        end
        object SpeedButton3: TSpeedButton
          Left = 158
          Top = 472
          Width = 60
          Height = 22
          Caption = 'Excluir'
          Enabled = False
        end
        object cbExporta: TCheckBox
          Left = 11
          Top = 22
          Width = 877
          Height = 17
          Caption = 'Selecionar Todas'
          TabOrder = 0
        end
        object DBGrid1: TDBGrid
          Left = 12
          Top = 46
          Width = 875
          Height = 416
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
    end
  end
end
