object FrmCallBackClient: TFrmCallBackClient
  Left = 0
  Top = 0
  Caption = 'CallBack Cliente'
  ClientHeight = 242
  ClientWidth = 472
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object MemoLog: TMemo
    Left = 32
    Top = 8
    Width = 337
    Height = 89
    Lines.Strings = (
      'MemoLog')
    TabOrder = 0
  end
  object Button1: TButton
    Left = 32
    Top = 120
    Width = 75
    Height = 25
    Caption = 'Button1'
    TabOrder = 1
    OnClick = Button1Click
  end
  object Edit1: TEdit
    Left = 216
    Top = 120
    Width = 166
    Height = 21
    TabOrder = 2
    Text = 'Edit1'
  end
  object DSClientCallBackChannelManager1: TDSClientCallbackChannelManager
    DSHostname = '127.0.0.1'
    DSPort = '211'
    CommunicationProtocol = 'tcp/ip'
    ChannelName = 'DelphiSnapChannel'
    Left = 328
    Top = 48
  end
end
