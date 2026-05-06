object FrmRelCLT: TFrmRelCLT
  Left = 65
  Top = 107
  Caption = 'Relatorio Trabalhadores CLT'
  ClientHeight = 538
  ClientWidth = 920
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object SBExporta: TSpeedButton
    Left = 622
    Top = 4
    Width = 78
    Height = 18
    Caption = 'E&xporta Saldo'
    Visible = False
    OnClick = SBExportaClick
  end
  object sbRecibo: TSpeedButton
    Left = 579
    Top = 4
    Width = 78
    Height = 18
    Caption = '&Recibos'
    Visible = False
  end
  object SBcheque: TSpeedButton
    Left = 495
    Top = 4
    Width = 78
    Height = 18
    Caption = 'Che&ques'
    Visible = False
  end
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 488
    Height = 179
    TabOrder = 0
    object spMonta: TSpeedButton
      Left = 390
      Top = 27
      Width = 85
      Height = 19
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 391
      Top = 47
      Width = 85
      Height = 19
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 390
      Top = 8
      Width = 85
      Height = 19
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 299
      Top = 8
      Width = 85
      Height = 19
      Caption = 'C&onsulta'
      OnClick = sbConsultaClick
    end
    object lbCheque: TLabel
      Left = 110
      Top = 19
      Width = 57
      Height = 13
      Caption = 'Pagamento:'
    end
    object sbExportaBB: TSpeedButton
      Left = 390
      Top = 133
      Width = 85
      Height = 19
      Caption = 'Exp. &BB'
      OnClick = sbExportaBBClick
    end
    object sbDigital: TSpeedButton
      Left = 391
      Top = 71
      Width = 85
      Height = 19
      Caption = 'Imp.&Digitais'
      OnClick = sbDigitalClick
    end
    object sbExcel: TSpeedButton
      Left = 390
      Top = 112
      Width = 85
      Height = 19
      Caption = 'ContraChe&que'
      OnClick = sbExcelClick
    end
    object sbImprime: TSpeedButton
      Left = 391
      Top = 90
      Width = 85
      Height = 19
      Caption = '&Imp. Gr'#225'fica'
      OnClick = sbImprimeClick
    end
    object sbFinan: TSpeedButton
      Left = 390
      Top = 151
      Width = 85
      Height = 19
      Caption = 'Exp.Fi&nan'
      OnClick = sbFinanClick
    end
    object dtData1: TDateTimePicker
      Left = 15
      Top = 15
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
      OnEnter = dtData1Enter
    end
    object rbRelatorio: TRadioGroup
      Left = 3
      Top = 37
      Width = 101
      Height = 135
      Caption = 'Relatorios'
      ItemIndex = 0
      Items.Strings = (
        'Folha Mensal'
        'Adiantamento')
      TabOrder = 1
      OnClick = rbRelatorioClick
    end
    object rbOrdem: TRadioGroup
      Left = 113
      Top = 84
      Width = 263
      Height = 34
      Columns = 3
      ItemIndex = 1
      Items.Strings = (
        'C'#243'digo'
        'Alfa (setor)'
        'Alfa (geral)')
      TabOrder = 2
      OnClick = rbOrdemClick
    end
    object cbImposto: TCheckBox
      Left = 318
      Top = 158
      Width = 66
      Height = 17
      Caption = 'I. Sindical'
      TabOrder = 3
    end
    object dtCheque: TDateTimePicker
      Left = 169
      Top = 15
      Width = 81
      Height = 21
      Date = 37348.000000000000000000
      Time = 0.559456828697875600
      TabOrder = 4
    end
    object rbMensalistas: TRadioGroup
      Left = 113
      Top = 50
      Width = 263
      Height = 34
      Columns = 3
      ItemIndex = 0
      Items.Strings = (
        'Diaristas'
        'Mensalistas'
        'Todos')
      TabOrder = 5
      OnClick = rbMensalistasClick
    end
    object rgConta: TRadioGroup
      Left = 113
      Top = 118
      Width = 263
      Height = 34
      Columns = 3
      ItemIndex = 2
      Items.Strings = (
        'C/Conta'
        'S/Conta'
        'Todos')
      TabOrder = 6
      OnClick = rbOrdemClick
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 260
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 218
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 263
    Top = 210
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object cbTransferencia: TComboBox
    Left = 316
    Top = 344
    Width = 180
    Height = 21
    TabOrder = 4
    Items.Strings = (
      '* Normal'
      '= S'#243' Tarefeiros e Avulsos ')
  end
  object PnPesquisa: TPanel
    Left = 488
    Top = 0
    Width = 411
    Height = 179
    BorderStyle = bsSingle
    TabOrder = 6
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 180
    Width = 920
    Height = 358
    ActivePage = tsFolha
    Align = alBottom
    TabOrder = 5
    object tsFolha: TTabSheet
      Caption = 'Folha'
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      object pnString: TPanel
        Left = 0
        Top = 0
        Width = 912
        Height = 330
        Align = alClient
        BevelInner = bvLowered
        BevelWidth = 2
        BorderStyle = bsSingle
        TabOrder = 0
        object SBCabecalho: TStatusBar
          Left = 13
          Top = 4
          Width = 120
          Height = 26
          Align = alNone
          Panels = <
            item
              Bevel = pbRaised
              Width = 50
            end
            item
              Bevel = pbRaised
              Width = 50
            end>
          Visible = False
        end
        object sgRelatorio: TStringGrid
          AlignWithMargins = True
          Left = 7
          Top = 7
          Width = 894
          Height = 312
          Align = alClient
          BevelInner = bvNone
          ColCount = 2
          DefaultColWidth = 45
          DefaultRowHeight = 16
          RowCount = 2
          Font.Charset = DEFAULT_CHARSET
          Font.Color = clWindowText
          Font.Height = -11
          Font.Name = 'MS Sans Serif'
          Font.Style = []
          Options = [goFixedVertLine, goFixedHorzLine, goVertLine, goHorzLine, goRangeSelect, goDrawFocusSelected, goRowSizing]
          ParentFont = False
          TabOrder = 1
          Visible = False
          OnEnter = sgRelatorioEnter
          OnExit = sgRelatorioExit
          ColWidths = (
            45
            45)
          RowHeights = (
            16
            16)
        end
      end
    end
    object TabSheet1: TTabSheet
      Caption = 'Banco'
      ImageIndex = 1
      object Panel2: TPanel
        Left = 0
        Top = 0
        Width = 912
        Height = 330
        Align = alClient
        TabOrder = 0
        object sbTotais: TStatusBar
          Left = 1
          Top = 303
          Width = 80
          Height = 26
          Align = alNone
          Panels = <
            item
              Width = 60
            end>
          Visible = False
        end
        object DBGBanco: TDBGrid
          Left = 1
          Top = 1
          Width = 910
          Height = 328
          Align = alClient
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 496
    Top = 32
  end
  object dsBanco: TDataSource
    Left = 552
    Top = 120
  end
end
