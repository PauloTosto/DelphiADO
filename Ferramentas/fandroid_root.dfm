object frmAndroid_Root: TfrmAndroid_Root
  Left = 0
  Top = 0
  Caption = 'frmAndroid_Root'
  ClientHeight = 516
  ClientWidth = 659
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Button1: TButton
    Left = 448
    Top = 38
    Width = 75
    Height = 25
    Caption = 'Ver Boot.Img'
    TabOrder = 0
    OnClick = Button1Click
  end
  object Memo1: TMemo
    Left = 8
    Top = 88
    Width = 625
    Height = 401
    Lines.Strings = (
      'Memo1')
    ScrollBars = ssBoth
    TabOrder = 1
  end
  object Edit1: TEdit
    Left = 288
    Top = 18
    Width = 137
    Height = 21
    TabOrder = 2
  end
  object Button2: TButton
    Left = 56
    Top = 16
    Width = 75
    Height = 25
    Caption = 'Dados Img'
    TabOrder = 3
    OnClick = Button2Click
  end
  object SaveDialog1: TSaveDialog
    Left = 200
    Top = 8
  end
end
