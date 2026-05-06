object Form12: TForm12
  Left = 0
  Top = 0
  Caption = 'DataSnap Client'
  ClientHeight = 128
  ClientWidth = 635
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Button1: TButton
    Left = 112
    Top = 48
    Width = 401
    Height = 25
    Caption = 'Get Me the Most Valuable Customer'
    TabOrder = 0
    OnClick = Button1Click
  end
  object SQLConnection1: TSQLConnection
    ConnectionName = 'DSCONNECTION'
    DriverName = 'DataSnap'
    KeepConnection = False
    LoginPrompt = False
    Params.Strings = (
      '//DelegateConnection=DBXTraceConnection'
      'DriverName=DataSnap')
    Left = 568
    Top = 16
  end
end
