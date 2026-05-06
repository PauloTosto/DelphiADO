object FrmEdFazPlano: TFrmEdFazPlano
  Left = 29
  Top = 107
  Caption = 'Transferencia de Dados para o Sistema Contabilidade'
  ClientHeight = 479
  ClientWidth = 946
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
    Left = 1
    Top = 0
    Width = 950
    Height = 75
    TabOrder = 0
    object sbSaida: TSpeedButton
      Left = 9
      Top = 6
      Width = 120
      Height = 18
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 9
      Top = 25
      Width = 120
      Height = 18
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbImprime: TSpeedButton
      Left = 9
      Top = 45
      Width = 120
      Height = 18
      Caption = '&Imprime'
      Enabled = False
      OnClick = sbImprimeClick
    end
    object sbNovoCentro: TSpeedButton
      Left = 198
      Top = 2
      Width = 81
      Height = 22
      Caption = '&Edita'
      Enabled = False
      OnClick = sbAltereClick
    end
    object sbNovo: TSpeedButton
      Left = 198
      Top = 26
      Width = 82
      Height = 22
      Caption = '&Novo'
      Enabled = False
      OnClick = sbNovoCentroClick
    end
    object sbExclui: TSpeedButton
      Left = 198
      Top = 49
      Width = 83
      Height = 22
      Caption = '&Deleta'
      Enabled = False
      OnClick = sbExcluiClick
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 260
    Top = 141
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 168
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
  object CBValor: TComboBox
    Left = 316
    Top = 309
    Width = 77
    Height = 21
    TabOrder = 4
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object EDValor: TEditNum
    Left = 411
    Top = 309
    Width = 121
    Height = 21
    Decimal = 2
    Format = ffFixed
    TabOrder = 5
  end
  object cbTransferencia: TComboBox
    Left = 316
    Top = 344
    Width = 180
    Height = 21
    TabOrder = 6
    Items.Strings = (
      '* Normal'
      '- Sem Transferencias'
      '= S'#243' as Transferencias')
  end
  object pnString: TPanel
    Left = 1
    Top = 78
    Width = 953
    Height = 403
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
      Width = 941
      Height = 391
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
      ColWidths = (
        45
        45)
      RowHeights = (
        16
        16)
    end
  end
  object QrGleba: TADODataSet
    Parameters = <>
    Left = 632
    Top = 288
  end
  object QrSetor: TADODataSet
    Parameters = <>
    Left = 520
    Top = 248
  end
  object tblMovContab: TADODataSet
    Parameters = <>
    Left = 536
    Top = 312
  end
end
