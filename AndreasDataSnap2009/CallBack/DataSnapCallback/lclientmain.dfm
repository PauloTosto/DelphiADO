object CallbackClientForm: TCallbackClientForm
  Left = 0
  Top = 0
  Caption = 'DataSnap Callback Client'
  ClientHeight = 341
  ClientWidth = 643
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  DesignSize = (
    643
    341)
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 8
    Top = 8
    Width = 61
    Height = 45
    Caption = 'Idle'
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clWindowText
    Font.Height = -37
    Font.Name = 'Tahoma'
    Font.Style = []
    ParentFont = False
  end
  object SpeedButton1: TSpeedButton
    Left = 612
    Top = 73
    Width = 23
    Height = 22
    OnClick = SpeedButton1Click
  end
  object Image1: TImage
    Left = 8
    Top = 132
    Width = 305
    Height = 201
    Anchors = [akLeft, akTop, akBottom]
    Proportional = True
  end
  object Image2: TImage
    Left = 330
    Top = 132
    Width = 305
    Height = 201
    Anchors = [akLeft, akTop, akBottom]
    Proportional = True
  end
  object Label2: TLabel
    Left = 630
    Top = 48
    Width = 5
    Height = 19
    Alignment = taRightJustify
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clWindowText
    Font.Height = -16
    Font.Name = 'Tahoma'
    Font.Style = []
    ParentFont = False
  end
  object InvokeButton: TButton
    Left = 8
    Top = 101
    Width = 75
    Height = 25
    Caption = '&Flip Image'
    TabOrder = 1
    OnClick = InvokeButtonClick
  end
  object ProgressBar1: TProgressBar
    Left = 89
    Top = 101
    Width = 472
    Height = 25
    TabOrder = 0
  end
  object Edit1: TEdit
    Left = 8
    Top = 74
    Width = 598
    Height = 21
    ReadOnly = True
    TabOrder = 3
    TextHint = 'File to send to server'
    OnClick = SpeedButton1Click
  end
  object UseProxy: TCheckBox
    Left = 559
    Top = 25
    Width = 76
    Height = 17
    Caption = 'Use proxy?'
    Checked = True
    State = cbChecked
    TabOrder = 4
  end
  object Button1: TButton
    Left = 567
    Top = 101
    Width = 68
    Height = 25
    Caption = '&Abort'
    TabOrder = 2
    OnClick = Button1Click
  end
  object UseHTTP: TCheckBox
    Left = 559
    Top = 8
    Width = 79
    Height = 17
    Caption = 'Use http?'
    TabOrder = 5
  end
  object SQLConnection1: TSQLConnection
    ConnectionName = 'DSHTTPCONNECTION'
    DriverName = 'DataSnap'
    LoginPrompt = False
    Params.Strings = (
      '//DelegateConnection=DBXTraceConnection'
      'CommunicationProtocol=http'
      'DriverName=DataSnap'
      'HostName=localhost'
      'port=8081'
      'User_Name=sysdba'
      'Password=masterkey')
    Left = 208
    Top = 16
  end
  object OpenDialog1: TOpenDialog
    Filter = 'JPEG|*.jpg;*.jpg'
    Left = 296
    Top = 16
  end
end
