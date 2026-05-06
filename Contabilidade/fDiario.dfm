object frmDiario: TfrmDiario
  Left = 0
  Top = 0
  Caption = 'Diario'
  ClientHeight = 465
  ClientWidth = 814
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 55
    Width = 814
    Height = 410
    Align = alClient
    TabOrder = 0
    object DBDiario: TDBGrid
      Left = 1
      Top = 12
      Width = 806
      Height = 403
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
      Height = 3
      Align = alTop
      TabOrder = 1
    end
  end
  object pnTop: TPanel
    Left = 0
    Top = 0
    Width = 814
    Height = 55
    Align = alTop
    TabOrder = 1
    object lbEmpresa: TLabel
      Left = 346
      Top = 5
      Width = 46
      Height = 13
      Caption = 'EMPRESA'
    end
    object sbExcel: TSpeedButton
      Left = 612
      Top = 5
      Width = 69
      Height = 22
      Caption = 'E&xcel'
      OnClick = sbExcelClick
    end
    object sbConsulta: TSpeedButton
      Left = 192
      Top = 4
      Width = 116
      Height = 22
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object Label2: TLabel
      Left = 689
      Top = 8
      Width = 42
      Height = 13
      Caption = 'folha N.:'
    end
    object lbThread: TLabel
      Left = 680
      Top = 35
      Width = 3
      Height = 13
    end
    object sbInterrompeExcel: TSpeedButton
      Left = 532
      Top = 5
      Width = 75
      Height = 20
      Caption = '&Interrompe'
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clRed
      Font.Height = -11
      Font.Name = 'Tahoma'
      Font.Style = []
      ParentFont = False
      Visible = False
      OnClick = sbInterrompeExcelClick
    end
    object dtData1: TDateTimePicker
      Left = 11
      Top = 5
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 0
      OnChange = dtData2Change
    end
    object dtData2: TDateTimePicker
      Left = 100
      Top = 5
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object EdUltimaPagina: TEdit
      Left = 738
      Top = 5
      Width = 63
      Height = 21
      NumbersOnly = True
      TabOrder = 2
    end
    object ProgressBar1: TProgressBar
      Left = 501
      Top = 33
      Width = 158
      Height = 17
      TabOrder = 3
      Visible = False
    end
  end
  object dsDiario: TDataSource
    Left = 488
  end
  object SaveDialog1: TSaveDialog
    Left = 512
    Top = 105
  end
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 440
    Top = 40
  end
end
