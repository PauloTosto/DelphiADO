object FrmPassivoTrabalhista: TFrmPassivoTrabalhista
  Left = 0
  Top = 0
  Caption = 'Passivo Trabalhista'
  ClientHeight = 420
  ClientWidth = 874
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 874
    Height = 382
    Align = alClient
    TabOrder = 0
    ExplicitWidth = 741
    object Panel3: TPanel
      Left = 1
      Top = 1
      Width = 872
      Height = 63
      Align = alTop
      TabOrder = 0
      ExplicitWidth = 739
      object SpeedButton1: TSpeedButton
        Left = 257
        Top = 5
        Width = 68
        Height = 22
        Caption = 'Cons&ulta'
        OnClick = SpeedButton1Click
      end
      object SpeedButton2: TSpeedButton
        Left = 257
        Top = 35
        Width = 68
        Height = 22
        Caption = 'E&xcel'
        OnClick = SpeedButton2Click
      end
      object Label2: TLabel
        Left = 6
        Top = 35
        Width = 27
        Height = 13
        Caption = 'Data:'
      end
      object dtdata1: TDateTimePicker
        Left = 88
        Top = 34
        Width = 89
        Height = 21
        Date = 41741.383526111110000000
        Time = 41741.383526111110000000
        TabOrder = 0
      end
    end
    object DBGrid1: TDBGrid
      Left = 1
      Top = 64
      Width = 872
      Height = 317
      Align = alClient
      DataSource = DataSource1
      TabOrder = 1
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 382
    Width = 874
    Height = 38
    Align = alBottom
    TabOrder = 1
    ExplicitWidth = 741
    object sbTotal: TStatusBar
      Left = 1
      Top = 6
      Width = 64
      Height = 19
      Align = alNone
      Panels = <>
    end
  end
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 225
    Top = 41
  end
  object OpenDialog1: TOpenDialog
    Left = 393
    Top = 33
  end
  object DataSource1: TDataSource
    Left = 416
    Top = 40
  end
  object SaveDialog1: TSaveDialog
    Left = 368
    Top = 216
  end
end
