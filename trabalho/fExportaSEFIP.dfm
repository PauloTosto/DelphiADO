object FrmSEFIP: TFrmSEFIP
  Left = 0
  Top = 0
  Caption = 'FrmSEFIP'
  ClientHeight = 540
  ClientWidth = 915
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Position = poMainFormCenter
  Visible = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object PnGrid: TPanel
    Left = 0
    Top = 167
    Width = 915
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
      Width = 913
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
          Width = 905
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
          Width = 905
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
          Width = 905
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
          Width = 905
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
      OnClick = sbDiretoriaClick
    end
    object dtData1: TDateTimePicker
      Left = 9
      Top = 7
      Width = 83
      Height = 20
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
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
    object rbCompetencia13: TRadioGroup
      Left = 7
      Top = 121
      Width = 160
      Height = 30
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Normal'
        'Compt.13')
      TabOrder = 2
      Visible = False
    end
  end
  object Memo1: TMemo
    Left = 186
    Top = 4
    Width = 740
    Height = 84
    Lines.Strings = (
      '')
    ScrollBars = ssBoth
    TabOrder = 2
  end
  object Memo10: TMemo
    Left = 182
    Top = 88
    Width = 739
    Height = 65
    Lines.Strings = (
      '')
    ScrollBars = ssBoth
    TabOrder = 3
  end
  object WordApplication1: TWordApplication
    AutoConnect = False
    ConnectKind = ckRunningOrNew
    AutoQuit = False
    Left = 617
    Top = 80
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
    DefaultExt = '.RE'
    Filter = 'Arquivos Sefip|*.RE|Todos |*.*'
    Left = 312
    Top = 88
  end
  object SaveTextFileDialog1: TSaveTextFileDialog
    DefaultExt = 'RE'
    Filter = 'tabela Sefip|*.RE|Todos|*.*'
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
end
