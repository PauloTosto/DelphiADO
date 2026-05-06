object Form2: TForm2
  Left = 0
  Top = 0
  Caption = 'DataSnap Client'
  ClientHeight = 250
  ClientWidth = 436
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -19
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 23
  object Label1: TLabel
    Left = 40
    Top = 42
    Width = 58
    Height = 23
    Caption = 'Valor 1'
  end
  object Label2: TLabel
    Left = 40
    Top = 98
    Width = 58
    Height = 23
    Caption = 'Valor 2'
  end
  object edValue1: TEdit
    Left = 112
    Top = 39
    Width = 108
    Height = 31
    Alignment = taRightJustify
    TabOrder = 0
    Text = '0'
  end
  object edValue2: TEdit
    Left = 112
    Top = 95
    Width = 108
    Height = 31
    Alignment = taRightJustify
    TabOrder = 1
    Text = '0'
  end
  object Button1: TButton
    Left = 288
    Top = 22
    Width = 137
    Height = 49
    Caption = 'Somar'
    TabOrder = 2
    OnClick = Button1Click
  end
  object Button2: TButton
    Left = 288
    Top = 77
    Width = 137
    Height = 49
    Caption = 'Diminuir'
    TabOrder = 3
    OnClick = Button2Click
  end
  object Button3: TButton
    Left = 288
    Top = 132
    Width = 137
    Height = 49
    Caption = 'Multiplicar'
    TabOrder = 4
    OnClick = Button3Click
  end
  object Button4: TButton
    Left = 288
    Top = 188
    Width = 137
    Height = 49
    Caption = 'Dividir'
    TabOrder = 5
    OnClick = Button4Click
  end
  object pnResult: TPanel
    Left = 40
    Top = 140
    Width = 185
    Height = 69
    BevelInner = bvLowered
    BevelKind = bkSoft
    Caption = '0'
    TabOrder = 6
  end
  object AppServer: TSQLConnection
    DriverName = 'Datasnap'
    LoginPrompt = False
    Left = 240
    Top = 184
  end
end
