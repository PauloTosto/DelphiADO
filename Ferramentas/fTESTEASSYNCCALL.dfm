object FrmTestandoAsyncCalls: TFrmTestandoAsyncCalls
  Left = 0
  Top = 0
  Caption = 'FrmTestandoAsyncCalls'
  ClientHeight = 288
  ClientWidth = 523
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  PixelsPerInch = 96
  TextHeight = 13
  object SpeedButton1: TSpeedButton
    Left = 224
    Top = 24
    Width = 65
    Height = 22
    OnClick = SpeedButton1Click
  end
  object MemoFiles: TMemo
    Left = 88
    Top = 72
    Width = 229
    Height = 89
    Lines.Strings = (
      'MemoFiles')
    TabOrder = 0
  end
  object ProgressBar1: TProgressBar
    Left = 341
    Top = 80
    Width = 150
    Height = 17
    TabOrder = 1
  end
  object Button1: TButton
    Left = 440
    Top = 8
    Width = 75
    Height = 25
    Caption = 'Button1'
    TabOrder = 2
    OnClick = Button1Click
  end
end
