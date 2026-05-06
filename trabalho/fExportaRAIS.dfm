object frmRAIS: TfrmRAIS
  Left = 0
  Top = 0
  Caption = 'RAIS'
  ClientHeight = 584
  ClientWidth = 913
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object SpeedButton2: TSpeedButton
    Left = 416
    Top = 167
    Width = 99
    Height = 22
    Caption = '&Excel'
    OnClick = SpeedButton2Click
  end
  object PnGrid: TPanel
    Left = 0
    Top = 211
    Width = 913
    Height = 373
    Align = alBottom
    TabOrder = 0
    object Periodo2: TDateTimePicker
      Left = 488
      Top = 77
      Width = 73
      Height = 21
      Date = 37298.999305555600000000
      Time = 37298.999305555600000000
      TabOrder = 0
      TabStop = False
      Visible = False
    end
    object PageControl1: TPageControl
      Left = 1
      Top = 1
      Width = 911
      Height = 371
      ActivePage = tabMestre
      Align = alClient
      MultiLine = True
      ScrollOpposite = True
      TabOrder = 1
      OnChange = PageControl1Change
      object tabMestre: TTabSheet
        Caption = '&Mestre'
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object DBGMestre: TDBGrid
          Left = -3
          Top = -3
          Width = 815
          Height = 308
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
        object sbmestre: TStatusBar
          Left = 32
          Top = 321
          Width = 100
          Height = 19
          Align = alNone
          Panels = <>
          Visible = False
        end
      end
      object TabDetalhe: TTabSheet
        Caption = 'Detal&he'
        ImageIndex = 1
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object DBGDetalhe: TDBGrid
          Left = 0
          Top = 0
          Width = 903
          Height = 343
          Align = alClient
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
      object tsRemunera: TTabSheet
        Caption = '&Remunera'#231#227'o'
        ImageIndex = 5
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object sbRemunera: TStatusBar
          Left = 0
          Top = 324
          Width = 60
          Height = 19
          Align = alNone
          Panels = <>
          Visible = False
        end
        object DBGRemunera: TDBGrid
          Left = 0
          Top = 0
          Width = 903
          Height = 308
          Align = alTop
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
          ReadOnly = True
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
      object TSCCorrente: TTabSheet
        Caption = 'Informe &Banco'
        ImageIndex = 2
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object DBCCorrente: TDBGrid
          Left = 0
          Top = 0
          Width = 903
          Height = 343
          Align = alClient
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'Tahoma'
          TitleFont.Style = []
        end
      end
      object tsdemitidos: TTabSheet
        Caption = '&Demitidos'
        ImageIndex = 3
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object ScrollBox1: TScrollBox
          Left = 0
          Top = 0
          Width = 903
          Height = 343
          Align = alClient
          TabOrder = 0
          object sbDemitidos: TStatusBar
            Left = 0
            Top = 320
            Width = 901
            Height = 19
            Align = alNone
            Panels = <>
            Visible = False
          end
          object DBDemitidos: TDBGrid
            Left = -3
            Top = -3
            Width = 817
            Height = 308
            Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
            ReadOnly = True
            TabOrder = 1
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'Tahoma'
            TitleFont.Style = []
          end
        end
      end
      object tsmovimento: TTabSheet
        Caption = 'Movimenta'#231#227'o'
        ImageIndex = 4
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object ScrollBox2: TScrollBox
          Left = 0
          Top = 0
          Width = 903
          Height = 343
          Align = alClient
          TabOrder = 0
          object sbMovimento: TStatusBar
            Left = 0
            Top = 320
            Width = 901
            Height = 19
            Align = alNone
            Panels = <>
            Visible = False
          end
          object DBGMovimento: TDBGrid
            Left = 0
            Top = 0
            Width = 899
            Height = 339
            Align = alClient
            Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
            ReadOnly = True
            TabOrder = 1
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'Tahoma'
            TitleFont.Style = []
          end
        end
      end
    end
  end
  object Panel1: TPanel
    Left = 8
    Top = -5
    Width = 177
    Height = 158
    TabOrder = 1
    object spDadosSEFIP: TSpeedButton
      Left = 0
      Top = 32
      Width = 92
      Height = 19
      Caption = '&Dados Cadastro'
      OnClick = spDadosSEFIPClick
    end
    object sbSaida: TSpeedButton
      Left = 197
      Top = -18
      Width = 127
      Height = 21
      Caption = '&Saida'
      Visible = False
    end
    object sbConsulta: TSpeedButton
      Left = 0
      Top = 52
      Width = 92
      Height = 19
      Hint = 'Consulta'
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbImprime: TSpeedButton
      Left = 0
      Top = 71
      Width = 92
      Height = 19
      Hint = 'Imprime Relatorio'
      Caption = '&Imprime'
    end
    object SpeedButton1: TSpeedButton
      Left = 0
      Top = 91
      Width = 92
      Height = 19
      Hint = 'Exporta'
      Caption = '&Exporta'
      OnClick = SpeedButton1Click
    end
    object sbDiretoria: TSpeedButton
      Left = 101
      Top = 94
      Width = 68
      Height = 23
      Caption = '&Diretoria'
      Visible = False
    end
    object Label1: TLabel
      Left = 4
      Top = 121
      Width = 50
      Height = 13
      Caption = 'Empresas:'
    end
    object dtData1: TDateTimePicker
      Left = 9
      Top = 7
      Width = 83
      Height = 20
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
    end
    object RgOrdem: TRadioGroup
      Left = 101
      Top = 10
      Width = 71
      Height = 82
      Caption = 'Ordem'
      ItemIndex = 0
      Items.Strings = (
        'Alfa'
        'Codigo'
        'N'#250'mero'
        'Pis')
      TabOrder = 1
    end
  end
  object Memo1: TMemo
    Left = 190
    Top = 4
    Width = 641
    Height = 84
    Lines.Strings = (
      '')
    ScrollBars = ssBoth
    TabOrder = 2
  end
  object Memo10: TMemo
    Left = 191
    Top = 88
    Width = 640
    Height = 76
    Lines.Strings = (
      '')
    ScrollBars = ssBoth
    TabOrder = 3
  end
  object cbEmpresas: TComboBox
    Left = 8
    Top = 130
    Width = 178
    Height = 21
    TabOrder = 4
  end
  object Button1: TButton
    Left = 10
    Top = 168
    Width = 199
    Height = 25
    Caption = 'Dados do RAIS2012 p/CLTCAD'
    TabOrder = 5
    Visible = False
    OnClick = Button1Click
  end
  object dsCad: TDataSource
    Left = 180
    Top = 64
  end
  object DsDados: TDataSource
    Left = 264
    Top = 112
  end
  object OpenTextFileDialog1: TOpenTextFileDialog
    DefaultExt = '.DEC'
    Filter = 'Arquivos Rais|*.DEC|Todos |*.*'
    Left = 312
    Top = 88
  end
  object SaveTextFileDialog1: TSaveTextFileDialog
    DefaultExt = 'DEC'
    Filter = 'tabela Rais|*.DEC|Todos|*.*'
    Left = 384
    Top = 48
  end
  object dsDemitidos: TDataSource
    Left = 244
    Top = 64
  end
  object dsMovimento: TDataSource
    Left = 484
    Top = 40
  end
  object dsRemunera: TDataSource
    Left = 644
    Top = 160
  end
  object SaveDialog1: TSaveDialog
    Left = 728
    Top = 176
  end
  object ExcelApplication1: TExcelApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 544
    Top = 120
  end
  object WordApplication1: TWordApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 608
    Top = 64
  end
end
