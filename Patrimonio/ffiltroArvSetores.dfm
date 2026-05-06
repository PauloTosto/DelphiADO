object frmFiltroArvSetores: TfrmFiltroArvSetores
  Left = 192
  Top = 107
  Caption = 'Sele'#231#227'o Lan'#231'amentos Gerenciais'
  ClientHeight = 355
  ClientWidth = 383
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
    Width = 389
    Height = 104
    TabOrder = 0
    object Label1: TLabel
      Left = 86
      Top = 7
      Width = 3
      Height = 13
    end
    object spConsulta: TSpeedButton
      Left = 76
      Top = 28
      Width = 127
      Height = 21
      Caption = '&Filtro'
      OnClick = spConsultaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 77
      Top = 52
      Width = 127
      Height = 21
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 76
      Top = 5
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 77
      Top = 79
      Width = 127
      Height = 21
      Caption = '&Consulta'
      OnClick = sbConsultaClick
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
    Visible = False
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
    Visible = False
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
    Visible = False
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
    Visible = False
  end
  object CBValor: TComboBox
    Left = 154
    Top = 246
    Width = 77
    Height = 21
    TabOrder = 5
    TabStop = False
    Visible = False
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object cbTipoMov: TComboBox
    Left = 154
    Top = 281
    Width = 125
    Height = 21
    TabOrder = 7
    TabStop = False
    Visible = False
    Items.Strings = (
      '  Todos'
      '1-Servi'#231'os'
      '2-Insumos/Mat.'
      '3-Outros')
  end
  object CbModelo: TComboBox
    Left = 162
    Top = 310
    Width = 210
    Height = 21
    TabOrder = 6
    TabStop = False
    Visible = False
    Items.Strings = (
      '  Todos'
      '1-Servi'#231'os'
      '2-Insumos/Mat.'
      '3-Outros')
  end
end
