object FrmBalancoNovo: TFrmBalancoNovo
  Left = 0
  Top = 0
  Caption = 'Balan'#231'o'
  ClientHeight = 533
  ClientWidth = 833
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
  object pnFiltro: TPanel
    Left = 0
    Top = 0
    Width = 833
    Height = 86
    Align = alTop
    TabOrder = 0
    object Label1: TLabel
      Left = 187
      Top = 0
      Width = 85
      Height = 13
      Caption = 'Grupo de Contas:'
    end
    object Label2: TLabel
      Left = 689
      Top = 8
      Width = 42
      Height = 13
      Caption = 'folha N.:'
    end
    object sbConsulta: TSpeedButton
      Left = 13
      Top = 52
      Width = 116
      Height = 22
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbRazao: TSpeedButton
      Left = 703
      Top = 47
      Width = 98
      Height = 18
      Action = acRazao
    end
    object sbExcel: TSpeedButton
      Left = 703
      Top = 27
      Width = 98
      Height = 19
      Action = acExcel
    end
    object sbDiario: TSpeedButton
      Left = 703
      Top = 66
      Width = 98
      Height = 18
      Action = acEncerraBal
      Visible = False
    end
    object lbThread: TLabel
      Left = 584
      Top = 64
      Width = 3
      Height = 13
    end
    object sbInterrompeExcel: TSpeedButton
      Left = 326
      Top = 62
      Width = 75
      Height = 17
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
      Left = 3
      Top = 14
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 92
      Top = 14
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 1
      OnClick = dtData2Click
    end
    object rgTipoBalanco: TRadioGroup
      Left = 358
      Top = 6
      Width = 149
      Height = 54
      ItemIndex = 0
      Items.Strings = (
        'Balan'#231'o Analitico'
        'Balan'#231'o Sintetico 4.Grau')
      TabOrder = 2
      OnClick = rgTipoBalancoClick
    end
    object EdGrupoContas: TEdit
      Left = 186
      Top = 16
      Width = 146
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
      OnChange = EdGrupoContasChange
    end
    object rgTodasContas: TRadioGroup
      Left = 513
      Top = 4
      Width = 146
      Height = 54
      ItemIndex = 0
      Items.Strings = (
        'Contas N'#227'o Zeradas'
        'Todas as Contas')
      TabOrder = 4
      OnClick = rgTodasContasClick
    end
    object EdUltimaPagina: TEdit
      Left = 738
      Top = 5
      Width = 63
      Height = 21
      NumbersOnly = True
      TabOrder = 5
    end
    object ProgressBar1: TProgressBar
      Left = 411
      Top = 64
      Width = 150
      Height = 15
      TabOrder = 6
      Visible = False
    end
  end
  object Panel1: TPanel
    Left = 0
    Top = 86
    Width = 833
    Height = 447
    Align = alClient
    TabOrder = 1
    object DBGrid1: TDBGrid
      Left = 1
      Top = 1
      Width = 831
      Height = 445
      Align = alClient
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'Tahoma'
      Font.Style = []
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgTabs, dgTitleHotTrack]
      ParentFont = False
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -13
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object DataSource1: TDataSource
    Left = 224
    Top = 16
  end
  object ActionList1: TActionList
    Left = 136
    Top = 118
    object acRazao: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Raz'#227'o'
      Hint = 'Insert'
      ImageIndex = 4
      OnExecute = acRazaoExecute
      OnUpdate = acRazaoUpdate
      DataSource = DataSource1
    end
    object acExcel: TDataSetInsert
      Category = 'Dataset'
      Caption = 'E&xcel'
      Hint = 'Excel'
      ImageIndex = 4
      OnExecute = acExcelExecute
      OnUpdate = acExcelUpdate
      DataSource = DataSource1
    end
    object acEncerraBal: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Encerra Balan'#231'o'
      Hint = 'Insert'
      ImageIndex = 4
      OnExecute = acEncerraBalExecute
      OnUpdate = acEncerraBalUpdate
      DataSource = DataSource1
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 392
    Top = 8
  end
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 248
    Top = 40
  end
end
