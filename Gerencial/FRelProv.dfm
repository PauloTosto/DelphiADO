object FrmRelProv: TFrmRelProv
  Left = 206
  Top = 113
  Caption = 'Transferencia de Dados para o Sistema Contabilidade'
  ClientHeight = 484
  ClientWidth = 978
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poDesigned
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 978
    Height = 78
    Align = alTop
    TabOrder = 0
    object sbSaida: TSpeedButton
      Left = 508
      Top = 56
      Width = 99
      Height = 18
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 510
      Top = 19
      Width = 97
      Height = 18
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbImprime: TSpeedButton
      Left = 508
      Top = 37
      Width = 97
      Height = 18
      Caption = '&Imprime'
      Enabled = False
      OnClick = sbImprimeClick
    end
    object Transfere: TSpeedButton
      Left = 508
      Top = -4
      Width = 97
      Height = 17
      Caption = '&Transfere Dados'
      Enabled = False
      OnClick = TransfereClick
    end
    object Label1: TLabel
      Left = 32
      Top = 17
      Width = 109
      Height = 13
      Caption = 'Data de Transferencia:'
    end
    object Label2: TLabel
      Left = 681
      Top = 6
      Width = 80
      Height = 13
      Caption = 'Destino MOVFIN'
    end
    object dtData1: TDateTimePicker
      Left = 150
      Top = 12
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnEnter = dtData1Enter
    end
    object rbRelatorio: TRadioGroup
      Left = 262
      Top = 3
      Width = 226
      Height = 54
      Caption = 'Transferencias p/Contabilidade'
      ItemIndex = 0
      Items.Strings = (
        'Provisoes de Folha CLT'
        'Saidas de Materiais do Almoxarifado ')
      TabOrder = 1
      OnClick = rbRelatorioClick
    end
    object DriveComboBox1: TDriveComboBox
      Left = 684
      Top = 32
      Width = 96
      Height = 19
      DirList = DirectoryListBox1
      TabOrder = 2
    end
    object DirectoryListBox1: TDirectoryListBox
      Left = 809
      Top = 6
      Width = 145
      Height = 66
      TabOrder = 3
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
    Left = 0
    Top = 78
    Width = 978
    Height = 408
    Align = alTop
    BevelInner = bvLowered
    BevelWidth = 2
    BorderStyle = bsSingle
    TabOrder = 5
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
      Left = -2
      Top = 4
      Width = 966
      Height = 396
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
  object ActionList1: TActionList
    Left = 381
    Top = 42
    object Action1: TAction
      Category = 'nova'
      Caption = 'Action1'
    end
  end
  object tblFazend: TADODataSet
    Parameters = <>
    Left = 368
    Top = 120
  end
end
