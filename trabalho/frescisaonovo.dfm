object FrmRescisaoNovo: TFrmRescisaoNovo
  Left = 0
  Top = 0
  Caption = 'Rescis'#227'o TRabalhadores'
  ClientHeight = 505
  ClientWidth = 1016
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 1016
    Height = 129
    Align = alTop
    BevelOuter = bvNone
    TabOrder = 0
    object sbExcel: TSpeedButton
      Left = 142
      Top = 101
      Width = 87
      Height = 22
      Caption = 'Recibo E&xcel '
      Visible = False
    end
    object spMonta: TSpeedButton
      Left = 412
      Top = 34
      Width = 87
      Height = 22
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 412
      Top = 58
      Width = 87
      Height = 22
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 412
      Top = 10
      Width = 87
      Height = 22
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 32
      Top = 45
      Width = 87
      Height = 22
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbTransfere: TSpeedButton
      Left = 142
      Top = 45
      Width = 87
      Height = 22
      Caption = '&Transfere'
      Enabled = False
      OnClick = sbTransfereClick
    end
    object sbmatricial: TSpeedButton
      Left = 32
      Top = 101
      Width = 87
      Height = 22
      Caption = '&Imp.TRCT'
      OnClick = sbmatricialClick
    end
    object SpeedButton1: TSpeedButton
      Left = 32
      Top = 73
      Width = 87
      Height = 22
      Caption = '&ReCalcula'
      OnClick = SpeedButton1Click
    end
    object sbEdicao: TSpeedButton
      Left = 242
      Top = 101
      Width = 93
      Height = 22
      Caption = '&Editar'
      Visible = False
      OnClick = sbEdicaoClick
    end
    object dtData1: TDateTimePicker
      Left = 32
      Top = 14
      Width = 87
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object datatar1: TDateTimePicker
      Left = 142
      Top = 15
      Width = 87
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      Enabled = False
      TabOrder = 1
      OnChange = dtData1Change
    end
    object Datatar2: TDateTimePicker
      Left = 234
      Top = 15
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      Enabled = False
      TabOrder = 2
    end
    object cbImposto: TCheckBox
      Left = 412
      Top = 101
      Width = 85
      Height = 17
      Caption = 'Imposto Sind.'
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'Tahoma'
      Font.Style = [fsItalic]
      ParentFont = False
      TabOrder = 3
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 260
    Top = 176
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 187
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 263
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object cbTransferencia: TComboBox
    Left = 316
    Top = 344
    Width = 180
    Height = 21
    TabOrder = 4
    Items.Strings = (
      '* Normal'
      '= S'#243' Tarefeiros e Avulsos ')
  end
  object PnPesquisa: TPanel
    Left = 502
    Top = -1
    Width = 508
    Height = 131
    BorderStyle = bsSingle
    TabOrder = 6
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 129
    Width = 1016
    Height = 378
    ActivePage = TabSheet1
    Align = alTop
    TabOrder = 5
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = 'Rescisao'
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object pnString: TPanel
        Left = 0
        Top = 0
        Width = 1008
        Height = 350
        Align = alClient
        BevelInner = bvLowered
        BevelWidth = 2
        BorderStyle = bsSingle
        TabOrder = 0
        object dbgRescisao: TDBGrid
          Left = 4
          Top = 4
          Width = 996
          Height = 338
          Align = alClient
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
    end
    object tsEdicao: TTabSheet
      Caption = 'Vlrs Base'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object PnString2: TPanel
        Left = 0
        Top = 0
        Width = 1008
        Height = 350
        Align = alClient
        BevelInner = bvLowered
        BevelWidth = 2
        BorderStyle = bsSingle
        TabOrder = 0
        object DBGEditar: TDBGrid
          Left = 4
          Top = 4
          Width = 996
          Height = 338
          Align = alClient
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
    end
  end
  object dsRescisao: TDataSource
    Left = 312
    Top = 120
  end
end
