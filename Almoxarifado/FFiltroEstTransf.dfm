object FrmFiltroEstTransf: TFrmFiltroEstTransf
  Left = 321
  Top = 106
  Caption = 'Lancamentos Estoque '
  ClientHeight = 442
  ClientWidth = 378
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
    Left = -14
    Top = 0
    Width = 392
    Height = 137
    TabOrder = 0
    object Label1: TLabel
      Left = 35
      Top = 7
      Width = 73
      Height = 13
      Caption = 'Periodo Mensal'
    end
    object spMonta: TSpeedButton
      Left = 241
      Top = 29
      Width = 127
      Height = 21
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 242
      Top = 53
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
      Top = 80
      Width = 127
      Height = 21
      Caption = '&Consulta'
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
      Left = 123
      Top = 21
      Width = 83
      Height = 21
      Date = 37274.626531365700000000
      Time = 37274.626531365700000000
      TabOrder = 1
    end
    object cbInconsistencia: TCheckBox
      Left = 32
      Top = 104
      Width = 161
      Height = 17
      Caption = 'Verifica Inconsist'#234'ncia'
      TabOrder = 2
      Visible = False
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 98
    Top = 168
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 98
    Top = 195
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 101
    Top = 225
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object CBValor: TComboBox
    Left = 154
    Top = 336
    Width = 77
    Height = 21
    TabOrder = 4
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object cbPesqMaterial: TComboBox
    Left = 95
    Top = 371
    Width = 270
    Height = 21
    TabOrder = 5
  end
  object DsSaidaEntrada: TDataSource
    Left = 64
    Top = 240
  end
end
