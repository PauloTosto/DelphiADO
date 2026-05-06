object frmSelData: TfrmSelData
  Left = 220
  Top = 167
  Caption = 'Dados p/Extrato'
  ClientHeight = 236
  ClientWidth = 312
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object sbCalcule: TSpeedButton
    Left = 163
    Top = 126
    Width = 45
    Height = 22
    Caption = 'Calc&ule'
    OnClick = sbCalculeClick
  end
  object Button1: TButton
    Left = 28
    Top = 172
    Width = 75
    Height = 25
    Caption = '&Ok'
    ModalResult = 1
    TabOrder = 4
  end
  object Button2: TButton
    Left = 108
    Top = 172
    Width = 75
    Height = 25
    Caption = '&Cancela'
    ModalResult = 2
    TabOrder = 5
  end
  object EdValor: TEditNum
    Left = 31
    Top = 125
    Width = 121
    Height = 21
    Decimal = 2
    Format = ffFixed
    TabOrder = 3
  end
  object CbBancos: TComboBox
    Left = 26
    Top = 18
    Width = 222
    Height = 21
    TabOrder = 0
    Text = 'CbBancos'
    OnChange = CbBancosChange
  end
  object DataDe: TDateTimePicker
    Left = 26
    Top = 69
    Width = 83
    Height = 21
    Date = 37208.358528588000000000
    Time = 37208.358528588000000000
    TabOrder = 1
  end
  object DataAte: TDateTimePicker
    Left = 120
    Top = 69
    Width = 82
    Height = 21
    Date = 37208.358528588000000000
    Time = 37208.358528588000000000
    TabOrder = 2
  end
  object QrMovSdo: TADODataSet
    Parameters = <>
    Left = 264
    Top = 168
  end
end
