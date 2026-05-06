object frmFiltropgrc: TfrmFiltropgrc
  Left = 28
  Top = 85
  Caption = 'Consulta Pagar e Receber'
  ClientHeight = 383
  ClientWidth = 386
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
    Left = 0
    Top = 0
    Width = 392
    Height = 104
    TabOrder = 0
    OnClick = Panel1Click
    object Label1: TLabel
      Left = 86
      Top = 7
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object sbMonta: TSpeedButton
      Left = 242
      Top = 28
      Width = 127
      Height = 21
      Caption = '&Filtro'
      OnClick = sbMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 242
      Top = 51
      Width = 127
      Height = 21
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 242
      Top = 5
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 242
      Top = 78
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
    object rbContas: TRadioGroup
      Left = 21
      Top = 50
      Width = 201
      Height = 38
      Caption = '&Contas'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Pagar'
        'Receber')
      TabOrder = 2
      OnClick = rbContasClick
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 98
    Top = 112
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
  object cbClassificados: TComboBox
    Left = 153
    Top = 369
    Width = 180
    Height = 21
    TabOrder = 8
    TabStop = False
    Visible = False
    Items.Strings = (
      '* Normal'
      'S Classificados'
      'N N'#227'o Classificados')
  end
  object MaskEdit7: TMaskEdit
    Left = 102
    Top = 285
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 9
    Text = ''
  end
  object MaskEdit8: TMaskEdit
    Left = 110
    Top = 293
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 10
    Text = ''
  end
  object MaskEdit9: TMaskEdit
    Left = 117
    Top = 301
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 11
    Text = ''
  end
  object cbTipoMov: TComboBox
    Left = 154
    Top = 310
    Width = 168
    Height = 21
    TabOrder = 13
    Items.Strings = (
      '  Todos'
      '1-Servi'#231'os'
      '2-Insumos/Mat.'
      '3-Outros')
  end
  object CbModelo: TComboBox
    Left = 43
    Top = 345
    Width = 210
    Height = 21
    TabOrder = 12
    Items.Strings = (
      '  Todos'
      '1-Servi'#231'os'
      '2-Insumos/Mat.'
      '3-Outros')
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
