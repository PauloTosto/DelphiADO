object frmRelPontoSimples: TfrmRelPontoSimples
  Left = 0
  Top = 0
  Caption = 'Relatorio Atividades/Produtividade do Trabalho'
  ClientHeight = 486
  ClientWidth = 879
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
    Width = 879
    Height = 44
    Align = alTop
    ParentBackground = False
    TabOrder = 0
    object sbExcel: TSpeedButton
      Left = 481
      Top = 11
      Width = 83
      Height = 22
      Caption = 'E&xcel'
      OnClick = sbExcelClick
    end
    object sbAtividade: TSpeedButton
      Left = 178
      Top = 7
      Width = 137
      Height = 22
      Caption = 'Atividade Custo Trabalho'
      OnClick = sbAtividadeClick
    end
    object btnAborte: TButton
      Left = 589
      Top = 11
      Width = 56
      Height = 21
      Caption = 'Aborte'
      TabOrder = 0
    end
    object MemoLog: TMemo
      Left = 652
      Top = 8
      Width = 212
      Height = 26
      TabOrder = 1
    end
    object rgDemitidos: TRadioGroup
      Left = 322
      Top = 5
      Width = 131
      Height = 31
      Caption = 'Demitidos no Periodo'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'N'#227'o'
        'Sim')
      TabOrder = 2
    end
    object dtData2: TDateTimePicker
      Left = 90
      Top = 9
      Width = 77
      Height = 19
      Date = 42540.380174953700000000
      Time = 42540.380174953700000000
      TabOrder = 3
    end
    object dtData1: TDateTimePicker
      Left = 7
      Top = 9
      Width = 75
      Height = 19
      Date = 42540.380058402780000000
      Time = 42540.380058402780000000
      TabOrder = 4
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 44
    Width = 879
    Height = 442
    Align = alClient
    Color = clMoneyGreen
    ParentBackground = False
    TabOrder = 1
    object PageControl1: TPageControl
      Left = 1
      Top = 1
      Width = 877
      Height = 400
      ActivePage = tsAtividade
      Align = alTop
      TabOrder = 0
      OnChange = PageControl1Change
      object tsAtividade: TTabSheet
        Caption = '&Atividades'
        object Panel3: TPanel
          Left = 0
          Top = 0
          Width = 869
          Height = 372
          Align = alClient
          Color = clInactiveCaption
          ParentBackground = False
          TabOrder = 0
          object DBGAtividade: TDBGrid
            Left = 1
            Top = 1
            Width = 867
            Height = 334
            Align = alTop
            Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgTitleClick, dgTitleHotTrack]
            ReadOnly = True
            TabOrder = 0
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'Tahoma'
            TitleFont.Style = []
          end
          object sbTotal: TStatusBar
            Left = 1
            Top = 345
            Width = 60
            Height = 26
            Align = alNone
            Panels = <>
          end
        end
      end
      object tsTrabalhadores: TTabSheet
        Caption = '&Trabalhadores'
        ImageIndex = 1
        OnEnter = tsTrabalhadoresEnter
        object Panel4: TPanel
          Left = 0
          Top = 0
          Width = 869
          Height = 372
          Align = alClient
          Color = clInactiveCaption
          ParentBackground = False
          TabOrder = 0
          object DBGTrabalhadores: TDBGrid
            Left = 1
            Top = 1
            Width = 867
            Height = 334
            Align = alTop
            Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
            ReadOnly = True
            TabOrder = 0
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'Tahoma'
            TitleFont.Style = []
          end
          object sbTotalTRab: TStatusBar
            Left = 1
            Top = 345
            Width = 60
            Height = 26
            Align = alNone
            Panels = <>
          end
        end
      end
    end
  end
  object dsDados: TDataSource
    Left = 416
    Top = 48
  end
  object SaveDialog1: TSaveDialog
    Left = 632
    Top = 32
  end
  object dsDetalhe: TDataSource
    Left = 576
  end
end
