object FrmRescisao: TFrmRescisao
  Left = 0
  Top = 0
  Caption = 'Rescis'#227'o TRabalhadores'
  ClientHeight = 508
  ClientWidth = 835
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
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
    Width = 462
    Height = 181
    TabOrder = 0
    object sbExcel: TSpeedButton
      Left = 169
      Top = 134
      Width = 84
      Height = 18
      Caption = 'Recibo E&xcel '
      Visible = False
    end
    object spMonta: TSpeedButton
      Left = 168
      Top = 54
      Width = 86
      Height = 18
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 168
      Top = 72
      Width = 86
      Height = 18
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 168
      Top = 35
      Width = 86
      Height = 18
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 168
      Top = 91
      Width = 86
      Height = 18
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbTransfere: TSpeedButton
      Left = 364
      Top = 63
      Width = 69
      Height = 22
      Caption = '&Transfere'
      Enabled = False
      OnClick = sbTransfereClick
    end
    object sbmatricial: TSpeedButton
      Left = 167
      Top = 111
      Width = 87
      Height = 18
      Caption = 'Imp.&TRCT'
      OnClick = sbmatricialClick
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
    end
    object rbRelatorio: TRadioGroup
      Left = 22
      Top = 2
      Width = 142
      Height = 175
      Caption = 'Relatorios'
      ItemIndex = 0
      Items.Strings = (
        'Transf.Rescis'#245'es ')
      TabOrder = 1
    end
    object datatar1: TDateTimePicker
      Left = 261
      Top = 12
      Width = 84
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 2
      OnChange = dtData1Change
    end
    object Datatar2: TDateTimePicker
      Left = 350
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 3
    end
    object cbImposto: TCheckBox
      Left = 366
      Top = 102
      Width = 81
      Height = 17
      Caption = 'I. Sindical'
      TabOrder = 4
      Visible = False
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
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 187
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
  end
  object MaskEdit3: TMaskEdit
    Left = 263
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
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
    Left = 416
    Top = -2
    Width = 419
    Height = 179
    BorderStyle = bsSingle
    TabOrder = 6
  end
  object pnString: TPanel
    Left = -30
    Top = 159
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
      Left = 4
      Top = 4
      Width = 853
      Height = 337
      Align = alClient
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
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 512
    Top = 72
  end
  object WordApplication1: TWordApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 528
    Top = 120
  end
end
