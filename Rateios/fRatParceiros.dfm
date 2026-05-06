object frmRatParceiros: TfrmRatParceiros
  Left = 176
  Top = 163
  Caption = 'Rateios Parceiros '
  ClientHeight = 351
  ClientWidth = 248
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
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 1
    Top = 0
    Width = 253
    Height = 362
    TabOrder = 0
    object Label1: TLabel
      Left = 18
      Top = 3
      Width = 25
      Height = 13
      Caption = 'Inicio'
    end
    object sbExecRateio: TSpeedButton
      Left = 16
      Top = 192
      Width = 212
      Height = 22
      Caption = '&Remunera'#231#227'o de Investimento'
      OnClick = sbExecRateioClick
    end
    object sbMostraRateio: TSpeedButton
      Left = 16
      Top = 224
      Width = 213
      Height = 22
      Caption = '&Mostrar Rateio'
      OnClick = sbMostraRateioClick
    end
    object Label5: TLabel
      Left = 23
      Top = 40
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label7: TLabel
      Left = 15
      Top = 127
      Width = 68
      Height = 13
      Caption = 'Pre'#231'o Produto'
    end
    object SBLancamento: TSpeedButton
      Left = 16
      Top = 256
      Width = 212
      Height = 22
      Caption = '&Lan'#231'amentos'
      OnClick = SBLancamentoClick
    end
    object Label8: TLabel
      Left = 133
      Top = 3
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object Label9: TLabel
      Left = 24
      Top = 82
      Width = 37
      Height = 13
      Caption = 'Produto'
    end
    object cbSetores: TComboBox
      Left = 16
      Top = 56
      Width = 162
      Height = 21
      TabOrder = 2
      OnEnter = cbSetoresEnter
    end
    object dtData2: TDateTimePicker
      Left = 128
      Top = 16
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object dtData1: TDateTimePicker
      Left = 14
      Top = 16
      Width = 83
      Height = 21
      Date = 36727.385446527800000000
      Time = 36727.385446527800000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object cbProduto: TComboBox
      Left = 16
      Top = 96
      Width = 162
      Height = 21
      TabOrder = 3
      OnEnter = cbSetoresEnter
    end
    object edPreco: TEditNum
      Left = 16
      Top = 144
      Width = 163
      Height = 21
      Decimal = 2
      Format = ffCurrency
      TabOrder = 4
    end
  end
  object QrFecha: TADODataSet
    Parameters = <>
    Left = 208
    Top = 48
  end
end
