object FrmRecall: TFrmRecall
  Left = 0
  Top = 0
  Caption = 'Recall'
  ClientHeight = 322
  ClientWidth = 752
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 54
    Top = 35
    Width = 36
    Height = 13
    Caption = 'Tabela:'
  end
  object Label2: TLabel
    Left = 54
    Top = 64
    Width = 48
    Height = 13
    Caption = 'Record N.'
  end
  object Button1: TButton
    Left = 290
    Top = 30
    Width = 75
    Height = 25
    Caption = 'Recall'
    TabOrder = 0
    OnClick = Button1Click
  end
  object Edit1: TEdit
    Left = 106
    Top = 32
    Width = 121
    Height = 21
    TabOrder = 1
  end
  object Edit2: TEdit
    Left = 106
    Top = 59
    Width = 121
    Height = 21
    TabOrder = 2
  end
  object Panel1: TPanel
    Left = 0
    Top = 86
    Width = 753
    Height = 236
    TabOrder = 3
    object DBGrid1: TDBGrid
      Left = 1
      Top = 82
      Width = 751
      Height = 153
      Align = alBottom
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object Button2: TButton
      Left = 304
      Top = 8
      Width = 75
      Height = 25
      Caption = 'Consulta'
      TabOrder = 1
      OnClick = Button2Click
    end
    object Button3: TButton
      Left = 456
      Top = 8
      Width = 75
      Height = 25
      Caption = 'Edita'
      TabOrder = 2
      OnClick = Button3Click
    end
  end
  object DataSource1: TDataSource
    Left = 176
    Top = 128
  end
end
