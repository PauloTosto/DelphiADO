object frmImpRecibo: TfrmImpRecibo
  Left = 192
  Top = 107
  Caption = 'Impress'#227'o de Recibos'
  ClientHeight = 183
  ClientWidth = 274
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Button1: TButton
    Left = 32
    Top = 144
    Width = 75
    Height = 25
    Caption = '&Ok'
    TabOrder = 1
    OnClick = Button1Click
  end
  object Button2: TButton
    Left = 192
    Top = 144
    Width = 75
    Height = 25
    Caption = '&Cancele'
    TabOrder = 2
    OnClick = Button2Click
  end
  object CbTipo: TComboBox
    Left = 76
    Top = 48
    Width = 106
    Height = 21
    TabOrder = 0
    Items.Strings = (
      'Vauches'
      'Recibos de Caixa')
  end
  object ADOPesqMovFin: TADODataSet
    Parameters = <>
    Left = 32
    Top = 88
  end
end
