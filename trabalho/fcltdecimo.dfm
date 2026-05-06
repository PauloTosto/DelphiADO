object frmDecimo: TfrmDecimo
  Left = 31
  Top = 96
  Caption = 'frmDecimo'
  ClientHeight = 543
  ClientWidth = 977
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  Menu = MainMenu1
  OldCreateOrder = False
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Label2: TLabel
    Left = 480
    Top = 288
    Width = 32
    Height = 13
    Caption = 'Label2'
  end
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 977
    Height = 496
    Align = alClient
    TabOrder = 0
    object sbNovo: TSpeedButton
      Left = 675
      Top = 3
      Width = 86
      Height = 24
      Caption = 'Novos'
      OnClick = sbNovoClick
    end
    object DBGrid1: TDBGrid
      Left = 26
      Top = 430
      Width = 871
      Height = 59
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
    end
    object ScrollBox1: TScrollBox
      Left = 0
      Top = 33
      Width = 972
      Height = 381
      TabOrder = 1
      object sbtotal: TStatusBar
        Left = 1
        Top = 334
        Width = 64
        Height = 26
        Align = alNone
        Panels = <>
        Visible = False
      end
      object DBGCadastro: TDBGrid
        Left = 0
        Top = 0
        Width = 968
        Height = 327
        Align = alTop
        DrawingStyle = gdsClassic
        TabOrder = 1
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'MS Sans Serif'
        TitleFont.Style = []
        OnDrawColumnCell = DBGCadastroDrawColumnCell
      end
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 496
    Width = 977
    Height = 47
    Align = alBottom
    TabOrder = 1
    object SBExporta: TSpeedButton
      Left = 132
      Top = 14
      Width = 95
      Height = 25
      Hint = 'Prepara os Recibos de Partilha para Impress'#227'o pelo Word'
      Caption = '&Recibos(word)'
      Glyph.Data = {
        76010000424D7601000000000000760000002800000020000000100000000100
        04000000000000010000130B0000130B00001000000000000000000000000000
        800000800000008080008000000080008000808000007F7F7F00BFBFBF000000
        FF0000FF000000FFFF00FF000000FF00FF00FFFF0000FFFFFF00333333333303
        333333333333337FF3333333333333903333333333333377FF33333333333399
        03333FFFFFFFFF777FF3000000999999903377777777777777FF0FFFF0999999
        99037F3337777777777F0FFFF099999999907F3FF777777777770F00F0999999
        99037F773777777777730FFFF099999990337F3FF777777777330F00FFFFF099
        03337F773333377773330FFFFFFFF09033337F3FF3FFF77733330F00F0000003
        33337F773777777333330FFFF0FF033333337F3FF7F3733333330F08F0F03333
        33337F7737F7333333330FFFF003333333337FFFF77333333333000000333333
        3333777777333333333333333333333333333333333333333333}
      NumGlyphs = 2
      OnClick = SBExportaClick
    end
    object sbFinan: TSpeedButton
      Left = 248
      Top = 14
      Width = 91
      Height = 25
      Caption = 'Exporta Financeiro'
      OnClick = sbFinanClick
    end
    object sbExcel: TSpeedButton
      Left = 480
      Top = 14
      Width = 91
      Height = 25
      Caption = 'E&xporta p/Excel'
      OnClick = sbExcelClick
    end
    object lbDataDiferente: TLabel
      Left = 643
      Top = 9
      Width = 137
      Height = 13
      Caption = 'Lan'#231'ado Fora do Mes Atual'
      Color = clInactiveCaption
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = [fsItalic]
      ParentColor = False
      ParentFont = False
      Transparent = False
    end
    object Label1: TLabel
      Left = 646
      Top = 29
      Width = 94
      Height = 13
      Caption = 'Lan'#231'amento Novo'
      Color = clAqua
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = [fsItalic]
      ParentColor = False
      ParentFont = False
      Transparent = False
    end
    object spExportaBB: TSpeedButton
      Left = 364
      Top = 14
      Width = 91
      Height = 25
      Caption = 'Exporta&BB'
      OnClick = spExportaBBClick
    end
    object lbGPS: TLabel
      Left = 808
      Top = 6
      Width = 3
      Height = 13
    end
    object btnCalcule: TButton
      Left = 16
      Top = 6
      Width = 91
      Height = 25
      Caption = '&Calcule'
      TabOrder = 0
      OnClick = btnCalculeClick
    end
  end
  object dsDecimo: TDataSource
    Left = 296
  end
  object SaveDialog1: TSaveDialog
    Left = 312
    Top = 96
  end
  object dsCadastro: TDataSource
    Left = 384
    Top = 56
  end
  object SaveDialog2: TSaveDialog
    Left = 32
    Top = 8
  end
  object MainMenu1: TMainMenu
    Left = 80
    Top = 32
  end
end
