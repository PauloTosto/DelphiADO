object Form2: TForm2
  Left = 0
  Top = 0
  Caption = 'DataSnap Callback Server'
  ClientHeight = 164
  ClientWidth = 280
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object CheckBox1: TCheckBox
    Left = 16
    Top = 8
    Width = 97
    Height = 17
    Caption = 'Active'
    TabOrder = 0
    OnClick = CheckBox1Click
  end
  object DSServer1: TDSServer
    Left = 40
    Top = 48
  end
  object DSServerClass1: TDSServerClass
    OnGetClass = DSServerClass1GetClass
    Server = DSServer1
    Left = 112
    Top = 48
  end
  object DSTCPServerTransport1: TDSTCPServerTransport
    PoolSize = 0
    Server = DSServer1
    Filters = <>
    Left = 192
    Top = 80
  end
  object DSHTTPService1: TDSHTTPService
    HttpPort = 8081
    Server = DSServer1
    Filters = <>
    Left = 192
    Top = 24
  end
end
