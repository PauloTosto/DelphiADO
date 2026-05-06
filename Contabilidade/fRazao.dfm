object frmRazao: TfrmRazao
  Left = 0
  Top = 0
  Caption = 'Raz'#227'o'
  ClientHeight = 465
  ClientWidth = 814
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 41
    Width = 814
    Height = 424
    Align = alClient
    TabOrder = 0
    ExplicitWidth = 786
    object DBRazao: TDBGrid
      Left = 1
      Top = 41
      Width = 784
      Height = 333
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgTitleClick, dgTitleHotTrack]
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object pnTitulo: TPanel
      Left = 1
      Top = 1
      Width = 812
      Height = 41
      Align = alTop
      TabOrder = 1
      ExplicitWidth = 784
      object lbTituloConta: TLabel
        Left = 48
        Top = 16
        Width = 74
        Height = 13
        Caption = 'TITULO CONTA'
      end
      object lbSdoInicial: TLabel
        Left = 741
        Top = 16
        Width = 55
        Height = 13
        Caption = 'SDOINCIAL'
      end
    end
    object sbTotal: TStatusBar
      Left = 1
      Top = 393
      Width = 60
      Height = 30
      Align = alNone
      Panels = <>
    end
  end
  object pnTop: TPanel
    Left = 0
    Top = 0
    Width = 814
    Height = 41
    Align = alTop
    TabOrder = 1
    ExplicitWidth = 786
    object lbEmpresa: TLabel
      Left = 18
      Top = 13
      Width = 46
      Height = 13
      Caption = 'EMPRESA'
    end
  end
  object dsRazao: TDataSource
    Left = 488
  end
end
