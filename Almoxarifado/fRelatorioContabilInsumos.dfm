object FrmRelatorioContabilInsumos: TFrmRelatorioContabilInsumos
  Left = 0
  Top = 0
  Caption = 'Relat'#243'rio Cont'#225'bil Insumos'
  ClientHeight = 439
  ClientWidth = 853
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
    Width = 853
    Height = 93
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 439
      Top = 9
      Width = 179
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 69
      Top = 7
      Width = 23
      Height = 13
      Caption = 'Data'
    end
    object sbExcel: TSpeedButton
      Left = 439
      Top = 37
      Width = 179
      Height = 22
      Caption = 'E&xcel'
      OnClick = sbExcelClick
    end
    object dtData1: TDateTimePicker
      Left = 69
      Top = 26
      Width = 76
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 93
    Width = 853
    Height = 348
    ActivePage = TabSheet1
    Align = alTop
    TabOrder = 1
    object TabSheet1: TTabSheet
      Caption = '&Geral'
      object dbGridMestre: TDBGrid
        Left = 0
        Top = 0
        Width = 845
        Height = 289
        Align = alTop
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
      object sbTotal: TStatusBar
        Left = 0
        Top = 295
        Width = 60
        Height = 19
        Align = alNone
        Panels = <>
      end
    end
    object TabSheet2: TTabSheet
      Caption = '&Detalhe'
      ImageIndex = 1
      TabVisible = False
      object DBGDetalhe: TDBGrid
        Left = 0
        Top = 0
        Width = 845
        Height = 265
        Align = alTop
        Options = [dgEditing, dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleHotTrack]
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
  end
  object dsMestre: TDataSource
    Left = 296
    Top = 40
  end
  object SaveDialog1: TSaveDialog
    Left = 400
    Top = 24
  end
end
