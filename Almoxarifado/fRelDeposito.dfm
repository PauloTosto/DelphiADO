object FrmRelDeposito: TFrmRelDeposito
  Left = 50
  Top = 76
  Caption = 'Relat'#243'rio Items por Dep'#243'sito'
  ClientHeight = 426
  ClientWidth = 862
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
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
    Width = 862
    Height = 105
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
      Top = -1
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object Label2: TLabel
      Left = 197
      Top = 1
      Width = 60
      Height = 13
      Caption = 'Item Material'
    end
    object Label5: TLabel
      Left = 14
      Top = 38
      Width = 43
      Height = 13
      Caption = 'Armazem'
    end
    object sbTeste: TSpeedButton
      Left = 439
      Top = 37
      Width = 179
      Height = 22
      Action = Action1
      Caption = 'E&xcel'
      OnClick = sbTesteClick
    end
    object sbImpDetalhe: TSpeedButton
      Left = 439
      Top = 61
      Width = 179
      Height = 22
      Caption = '&Imprime Mestre/Detalhe'
      Enabled = False
      Visible = False
      OnClick = sbImpDetalheClick
    end
    object dtData1: TDateTimePicker
      Left = 9
      Top = 13
      Width = 83
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 99
      Top = 13
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
    end
    object CbItens: TComboBox
      Left = 187
      Top = 15
      Width = 232
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 2
    end
    object cbDeposito: TComboBox
      Left = 9
      Top = 50
      Width = 257
      Height = 21
      TabOrder = 3
    end
    object btnAtual: TButton
      Left = 657
      Top = 12
      Width = 170
      Height = 25
      Action = AcNecessita_Atualizar
      TabOrder = 4
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 105
    Width = 862
    Height = 328
    ActivePage = TabSheet2
    Align = alTop
    TabOrder = 1
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = '&Geral'
      object dbGridMestre: TDBGrid
        Left = 0
        Top = 0
        Width = 854
        Height = 300
        Align = alClient
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'MS Sans Serif'
        TitleFont.Style = []
      end
    end
    object TabSheet2: TTabSheet
      Caption = '&Detalhe'
      ImageIndex = 1
      object DBGDetalhe: TDBGrid
        Left = 0
        Top = 0
        Width = 854
        Height = 300
        Align = alClient
        Options = [dgEditing, dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleHotTrack]
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'MS Sans Serif'
        TitleFont.Style = []
      end
    end
  end
  object dsItens: TDataSource
    Left = 328
    Top = 48
  end
  object dsMestre: TDataSource
    Left = 280
    Top = 72
  end
  object dsDetalhe: TDataSource
    Left = 528
    Top = 104
  end
  object SaveDialog1: TSaveDialog
    Left = 592
    Top = 72
  end
  object ActionList1: TActionList
    Left = 656
    Top = 80
    object Action1: TAction
      Caption = 'Action1'
      OnUpdate = Action1Update
    end
    object AcNecessita_Atualizar: TAction
      Caption = 'Atualiza Item Almoxarifado'
      OnExecute = AcNecessita_AtualizarExecute
      OnUpdate = AcNecessita_AtualizarUpdate
    end
  end
end
