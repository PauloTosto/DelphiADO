object frmNovoFiltroTrab: TfrmNovoFiltroTrab
  Left = 162
  Top = 90
  Caption = 'Trabalhadores'
  ClientHeight = 451
  ClientWidth = 416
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
    Height = 133
    TabOrder = 0
    object Label1: TLabel
      Left = 41
      Top = 7
      Width = 39
      Height = 13
      Caption = 'Semana'
    end
    object spMonta: TSpeedButton
      Left = 241
      Top = 28
      Width = 127
      Height = 21
      Caption = '&Monta Filtro'
      OnClick = spMontaClick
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
      OnChange = dtData1Change
    end
    object UpDown1: TUpDown
      Left = 41
      Top = 48
      Width = 34
      Height = 21
      Min = -52
      Max = 52
      Orientation = udHorizontal
      TabOrder = 1
      OnClick = UpDown1Click
    end
    object rgProdutividade: TRadioGroup
      Left = 21
      Top = 74
      Width = 194
      Height = 52
      ItemIndex = 0
      Items.Strings = (
        'Lan'#231'amentos Simples '
        'Lan'#231'amento + Produtividade')
      TabOrder = 2
      OnClick = rgProdutividadeClick
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 57
    Top = 398
    Width = 277
    Height = 21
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
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 101
    Top = 169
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
  object cbTransferencia: TComboBox
    Left = 154
    Top = 371
    Width = 180
    Height = 21
    TabOrder = 6
    Items.Strings = (
      '* Normal'
      '- Sem Transferencias'
      '= S'#243' as Transferencias')
  end
  object MaskEdit4: TMaskEdit
    Left = 102
    Top = 206
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 5
    Text = ''
  end
  object dsTrabTarefa: TDataSource
    Left = 352
    Top = 160
  end
  object dsTrabMov: TDataSource
    Left = 312
    Top = 56
  end
  object dsTrabNoturno: TDataSource
    Left = 280
    Top = 104
  end
  object dsTrabCad: TDataSource
    Left = 216
    Top = 80
  end
  object ADOdsPontoTar: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 136
    Top = 224
  end
  object ADOdsPontoN: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 80
    Top = 176
  end
  object ADOdsCltPonto: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 160
    Top = 48
  end
  object adoDiaristasAnterior: TADODataSet
    Parameters = <>
    Left = 40
    Top = 176
  end
  object adoNoturnoAnterior: TADODataSet
    Parameters = <>
    Left = 40
    Top = 232
  end
  object dsNoturnoAnterior: TDataSource
    Left = 344
    Top = 256
  end
  object dsDiaristasAnterior: TDataSource
    Left = 24
    Top = 232
  end
  object dsAtividade: TDataSource
    Left = 280
    Top = 264
  end
  object dsprodutividade: TDataSource
    Left = 216
    Top = 264
  end
  object dsResumo: TDataSource
    Left = 96
    Top = 304
  end
end
