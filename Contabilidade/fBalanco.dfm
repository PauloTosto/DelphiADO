object FrmBalanco: TFrmBalanco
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
      Left = 706
      Top = 8
      Width = 68
      Height = 13
      Caption = 'Ultima P'#225'gina:'
    end
    object sbConsulta: TSpeedButton
      Left = 13
      Top = 52
      Width = 116
      Height = 22
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object dtData1: TDateTimePicker
      Left = 3
      Top = 14
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 92
      Top = 14
      Width = 75
      Height = 21
      Date = 42503.328459583330000000
      Time = 42503.328459583330000000
      TabOrder = 1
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
    end
    object EdGrupoContas: TEdit
      Left = 186
      Top = 16
      Width = 146
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
    end
    object rgAntiBalanco: TRadioGroup
      Left = 520
      Top = 6
      Width = 146
      Height = 54
      ItemIndex = 0
      Items.Strings = (
        'Balan'#231'o Normal'
        'Reverso (AntiBalan'#231'o)')
      TabOrder = 4
    end
    object EdUltimaPagina: TEdit
      Left = 706
      Top = 26
      Width = 70
      Height = 21
      NumbersOnly = True
      TabOrder = 5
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
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object DataSource1: TDataSource
    Left = 296
    Top = 48
  end
end
