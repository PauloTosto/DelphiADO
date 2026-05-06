object frmTestAsyncCalls: TfrmTestAsyncCalls
  Left = 0
  Top = 0
  Caption = 'Test AsyncCalls'
  ClientHeight = 243
  ClientWidth = 472
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object btnStartThread1: TButton
    Left = 8
    Top = 8
    Width = 113
    Height = 25
    Caption = 'Start thread 1'
    TabOrder = 0
    OnClick = btnStartThread1Click
  end
  object btnStopThread1: TButton
    Left = 8
    Top = 39
    Width = 113
    Height = 25
    Caption = 'Stop thread 1'
    Enabled = False
    TabOrder = 1
    OnClick = btnStopThread1Click
  end
  object lbLog: TListBox
    Left = 129
    Top = 0
    Width = 343
    Height = 243
    Align = alRight
    Anchors = [akLeft, akTop, akRight, akBottom]
    ItemHeight = 13
    TabOrder = 2
  end
  object btnStartThread2: TButton
    Left = 8
    Top = 80
    Width = 113
    Height = 25
    Caption = 'Start thread 2'
    TabOrder = 3
    OnClick = btnStartThread2Click
  end
end
