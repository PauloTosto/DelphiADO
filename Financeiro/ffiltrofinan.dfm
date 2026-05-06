object FrmFiltroFinan: TFrmFiltroFinan
  Left = 151
  Top = 85
  Caption = 'Consulta Financeiro'
  ClientHeight = 457
  ClientWidth = 411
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
    Left = -4
    Top = 0
    Width = 392
    Height = 107
    TabOrder = 0
    object Label1: TLabel
      Left = 86
      Top = 7
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object spConsulta: TSpeedButton
      Left = 241
      Top = 28
      Width = 127
      Height = 21
      Caption = '&Filtro'
      OnClick = spConsultaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 242
      Top = 52
      Width = 127
      Height = 21
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 241
      Top = 5
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 242
      Top = 75
      Width = 127
      Height = 21
      Caption = 'C&onsulta'
      OnClick = sbConsultaClick
    end
    object dtData1: TDateTimePicker
      Left = 26
      Top = 21
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 116
      Top = 21
      Width = 81
      Height = 21
      Date = 36727.000000000000000000
      Time = 36727.000000000000000000
      TabOrder = 1
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 74
    Top = 126
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 98
    Top = 139
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 101
    Top = 169
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object MaskEdit4: TMaskEdit
    Left = 102
    Top = 206
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 4
    Text = ''
  end
  object MaskEdit5: TMaskEdit
    Left = 101
    Top = 234
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 5
    Text = ''
  end
  object MaskEdit6: TMaskEdit
    Left = 102
    Top = 263
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 6
    Text = ''
  end
  object CBValor: TComboBox
    Left = 154
    Top = 336
    Width = 77
    Height = 21
    TabOrder = 7
    TabStop = False
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object cbTransferencia: TComboBox
    Left = 154
    Top = 371
    Width = 180
    Height = 21
    TabOrder = 8
    TabStop = False
    Items.Strings = (
      '* Normal'
      '- Sem Transferencias'
      '= S'#243' as Transferencias')
  end
  object cbClassificados: TComboBox
    Left = 153
    Top = 395
    Width = 180
    Height = 21
    TabOrder = 9
    TabStop = False
    Items.Strings = (
      '* Normal'
      'S Classificados'
      'N N'#227'o Classificados')
  end
  object CBApropriados: TComboBox
    Left = 17
    Top = 397
    Width = 180
    Height = 21
    TabOrder = 11
    TabStop = False
    Visible = False
    Items.Strings = (
      '* Normal'
      'S'#243' os Apropriados(Gerencial ou Almoxarifado)'
      'N'#227'o Apropriados')
  end
  object MaskEdit7: TMaskEdit
    Left = 100
    Top = 292
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 10
    Text = ''
  end
  object ActionList1: TActionList
    Left = 56
    Top = 120
    object actionbotaook: TAction
      Caption = '&Pesquisa'
      OnUpdate = actionbotaookUpdate
    end
  end
end
