object frmFiltroProd: TfrmFiltroProd
  Left = 162
  Top = 91
  Caption = 'Lotes Produto'
  ClientHeight = 438
  ClientWidth = 443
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
    Width = 463
    Height = 132
    TabOrder = 0
    object spMonta: TSpeedButton
      Left = 241
      Top = 28
      Width = 127
      Height = 21
      Caption = '&Filtro'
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
    object Label1: TLabel
      Left = 41
      Top = 4
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object Label3: TLabel
      Left = 42
      Top = 41
      Width = 25
      Height = 13
      Caption = 'Safra'
    end
    object Label2: TLabel
      Left = 42
      Top = 84
      Width = 99
      Height = 13
      Caption = 'Colheita Cacau Tipo:'
    end
    object CbProdutos: TComboBox
      Left = 40
      Top = 20
      Width = 174
      Height = 21
      TabOrder = 0
    end
    object CbSafra: TComboBox
      Left = 41
      Top = 57
      Width = 66
      Height = 21
      TabOrder = 1
    end
    object cbTipoProd: TComboBox
      Left = 41
      Top = 100
      Width = 174
      Height = 21
      TabOrder = 2
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 98
    Top = 156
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
    Top = 183
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 101
    Top = 213
    Width = 277
    Height = 21
    TabStop = False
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
    TabStop = False
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object EDValor: TEditNum
    Left = 249
    Top = 336
    Width = 121
    Height = 21
    TabStop = False
    Decimal = 2
    Format = ffFixed
    TabOrder = 5
  end
  object cbTransferencia: TComboBox
    Left = 154
    Top = 371
    Width = 180
    Height = 21
    TabOrder = 6
    TabStop = False
    Items.Strings = (
      '* Normal'
      '- Sem Transferencias'
      '= S'#243' as Transferencias')
  end
  object MaskEdit4: TMaskEdit
    Left = 102
    Top = 250
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 7
    Text = ''
  end
  object MaskEdit5: TMaskEdit
    Left = 101
    Top = 279
    Width = 277
    Height = 21
    TabStop = False
    CharCase = ecUpperCase
    TabOrder = 8
    Text = ''
  end
  object periodo1: TDateTimePicker
    Left = 24
    Top = 332
    Width = 87
    Height = 21
    Date = 37298.000000000000000000
    Time = 37298.000000000000000000
    TabOrder = 9
    TabStop = False
    Visible = False
  end
  object Periodo2: TDateTimePicker
    Left = 24
    Top = 361
    Width = 87
    Height = 21
    Date = 37298.999305555600000000
    Time = 37298.999305555600000000
    TabOrder = 10
    TabStop = False
    Visible = False
  end
  object cbIndica: TComboBox
    Left = 144
    Top = 141
    Width = 92
    Height = 21
    TabOrder = 11
    Items.Strings = (
      '1-Apronte'
      '2-Campo')
  end
  object DsProdLote: TDataSource
    Left = 40
    Top = 336
  end
  object dsProdMov: TDataSource
    Left = 104
    Top = 296
  end
  object dsProdRec: TDataSource
    Left = 216
    Top = 256
  end
  object ADOProdLote: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from lote where id = 0'
    Parameters = <>
    Left = 312
    Top = 192
  end
  object ADOProdMov: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from produto where id = 0'
    Parameters = <>
    Left = 344
    Top = 272
  end
  object ADOProdRec: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from segue where id = 0'
    Parameters = <>
    Left = 384
    Top = 224
  end
end
