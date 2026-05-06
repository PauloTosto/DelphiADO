object FrmRelOutros: TFrmRelOutros
  Left = 65
  Top = 107
  Caption = 'Relatorio Outros Trabalhadores CLT'
  ClientHeight = 526
  ClientWidth = 890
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
  object Panel1: TPanel
    Left = -20
    Top = -1
    Width = 491
    Height = 181
    TabOrder = 0
    object sbmatricial: TSpeedButton
      Left = 389
      Top = 51
      Width = 87
      Height = 18
      Caption = 'Imp.&Matricial'
      Visible = False
      OnClick = sbmatricialClick
    end
    object sbExcel: TSpeedButton
      Left = 168
      Top = 152
      Width = 85
      Height = 22
      Caption = 'ContraChe&que'
      Visible = False
      OnClick = sbExcelClick
    end
    object spMonta: TSpeedButton
      Left = 168
      Top = 52
      Width = 85
      Height = 22
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 168
      Top = 72
      Width = 85
      Height = 22
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 168
      Top = 32
      Width = 85
      Height = 22
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 168
      Top = 92
      Width = 85
      Height = 22
      Caption = 'C&onsulta'
      OnClick = sbConsultaClick
    end
    object sbImprime: TSpeedButton
      Left = 168
      Top = 112
      Width = 85
      Height = 22
      Caption = '&Imp. Gr'#225'fica'
      OnClick = sbImprimeClick
    end
    object SBcheque: TSpeedButton
      Left = 364
      Top = 87
      Width = 78
      Height = 18
      Caption = 'Che&ques'
      Visible = False
      OnClick = SBchequeClick
    end
    object sbRecibo: TSpeedButton
      Left = 364
      Top = 106
      Width = 78
      Height = 18
      Caption = '&Recibos'
      Visible = False
      OnClick = sbReciboClick
    end
    object lbCheque: TLabel
      Left = 263
      Top = 15
      Width = 83
      Height = 13
      Caption = 'Data Pagamento:'
    end
    object sbTransfere: TSpeedButton
      Left = 364
      Top = 64
      Width = 69
      Height = 22
      Caption = '&Transfere'
      Enabled = False
      OnClick = sbTransfereClick
    end
    object sbDigital: TSpeedButton
      Left = 168
      Top = 132
      Width = 85
      Height = 22
      Caption = 'Imp.&Digitais'
      OnClick = sbDigitalClick
    end
    object SBExporta: TSpeedButton
      Left = 364
      Top = 125
      Width = 78
      Height = 18
      Caption = 'E&xporta Saldo'
      Visible = False
      OnClick = SBExportaClick
    end
    object sbExportaBB: TSpeedButton
      Left = 364
      Top = 153
      Width = 78
      Height = 19
      Caption = 'Exporta &BB'
      Visible = False
      OnClick = sbExportaBBClick
    end
    object dtData1: TDateTimePicker
      Left = 169
      Top = 11
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
      OnEnter = dtData1Enter
    end
    object rbRelatorio: TRadioGroup
      Left = 22
      Top = 2
      Width = 142
      Height = 175
      Caption = 'Relatorios'
      ItemIndex = 0
      Items.Strings = (
        'Folha'
        'Custo Praticas'
        'Trabalhador |  Praticas'
        'Folha  CLT(diaristas)'
        'Adiantamento CLT'
        'Passivo Trab.'
        'SEFIP')
      TabOrder = 1
      OnClick = rbRelatorioClick
    end
    object rbOrdem: TRadioGroup
      Left = 262
      Top = 37
      Width = 84
      Height = 82
      Caption = 'Ordem'
      ItemIndex = 1
      Items.Strings = (
        'C'#243'digo'
        'Alfabetica'
        'Alfa (Geral)')
      TabOrder = 2
    end
    object datatar1: TDateTimePicker
      Left = 261
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 3
      Visible = False
      OnChange = dtData1Change
      OnEnter = dtData1Enter
    end
    object Datatar2: TDateTimePicker
      Left = 350
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 4
      Visible = False
      OnChange = Datatar2Change
      OnEnter = dtData1Enter
    end
    object cbImposto: TCheckBox
      Left = 263
      Top = 122
      Width = 81
      Height = 19
      Caption = 'I. Sindical'
      TabOrder = 5
      Visible = False
    end
    object dtCheque: TDateTimePicker
      Left = 351
      Top = 12
      Width = 81
      Height = 21
      Date = 37348.559456828700000000
      Time = 37348.559456828700000000
      TabOrder = 6
    end
    object chekMensalista: TCheckBox
      Left = 355
      Top = 33
      Width = 75
      Height = 17
      Hint = 'Na Categoria n'#227'o conste a palavra RURAL '
      Caption = 'Mensalistas'
      TabOrder = 7
      Visible = False
    end
    object cbImprimeFolha: TCheckBox
      Left = 263
      Top = 148
      Width = 81
      Height = 23
      Caption = 'V.Compacta'
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -8
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      TabOrder = 8
      OnClick = cbImprimeFolhaClick
    end
    object ckTodos: TCheckBox
      Left = 356
      Top = 50
      Width = 75
      Height = 17
      Caption = 'Todos'
      TabOrder = 9
      Visible = False
      OnClick = ckTodosClick
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 260
    Top = 176
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 187
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 263
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object EDValor: TEditNum
    Left = 411
    Top = 309
    Width = 121
    Height = 21
    Decimal = 2
    Format = ffFixed
    TabOrder = 4
  end
  object cbTransferencia: TComboBox
    Left = 316
    Top = 344
    Width = 180
    Height = 21
    TabOrder = 5
    Items.Strings = (
      '* Normal'
      '= S'#243' Tarefeiros e Avulsos ')
  end
  object PnPesquisa: TPanel
    Left = 469
    Top = -2
    Width = 419
    Height = 179
    BorderStyle = bsSingle
    TabOrder = 6
  end
  object pnString: TPanel
    Left = 0
    Top = 177
    Width = 865
    Height = 349
    BevelInner = bvLowered
    BevelWidth = 2
    BorderStyle = bsSingle
    TabOrder = 7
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
      Width = 847
      Height = 331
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
      RowHeights = (
        16
        16)
    end
    object sbTotais: TStatusBar
      Left = 4
      Top = 313
      Width = 60
      Height = 26
      Align = alNone
      Panels = <
        item
          Width = 60
        end>
      Visible = False
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 496
    Top = 32
  end
end
