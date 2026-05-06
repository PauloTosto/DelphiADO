object FrmRelatorioGenerico_Excel: TFrmRelatorioGenerico_Excel
  Left = 0
  Top = 0
  Caption = 'FrmRelatorioGenerico_Excel'
  ClientHeight = 417
  ClientWidth = 804
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object pnBotoes: TPanel
    Left = 0
    Top = 0
    Width = 804
    Height = 73
    Align = alTop
    TabOrder = 0
    ExplicitWidth = 722
    object sbExcel: TSpeedButton
      Left = 702
      Top = 16
      Width = 68
      Height = 22
      Caption = '&Excel'
      OnClick = sbExcelClick
    end
    object sbConsulta: TSpeedButton
      Left = 24
      Top = 46
      Width = 81
      Height = 22
      Caption = '&Consulta'
      Enabled = False
      OnClick = sbConsultaClick
    end
    object dtData1: TDateTimePicker
      Left = 24
      Top = 16
      Width = 77
      Height = 21
      Date = 42489.505908159720000000
      Time = 42489.505908159720000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 107
      Top = 16
      Width = 77
      Height = 21
      Date = 42489.505908159720000000
      Time = 42489.505908159720000000
      TabOrder = 1
      OnChange = sbConsultaClick
    end
    object ckFiltroSetor: TCheckBox
      Left = 240
      Top = 20
      Width = 149
      Height = 17
      Caption = 'S'#243' Lancamentos do Setor'
      TabOrder = 2
      OnClick = ckFiltroSetorClick
    end
  end
  object PnDbGrid: TPanel
    Left = 0
    Top = 73
    Width = 804
    Height = 344
    Align = alClient
    TabOrder = 1
    ExplicitWidth = 722
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 802
      Height = 342
      Align = alClient
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgTitleClick, dgTitleHotTrack]
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object DataSource1: TDataSource
    Left = 392
    Top = 40
  end
  object SaveDialog1: TSaveDialog
    Left = 592
    Top = 32
  end
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 472
    Top = 24
  end
end
