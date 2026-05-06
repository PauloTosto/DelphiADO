object frmSalarios: TfrmSalarios
  Left = 0
  Top = 0
  Caption = 'Estat'#237'stica Salarios'
  ClientHeight = 495
  ClientWidth = 793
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
  object SpeedButton1: TSpeedButton
    Left = 151
    Top = 20
    Width = 145
    Height = 22
    Caption = 'Consulta'
    OnClick = SpeedButton1Click
  end
  object SpeedButton2: TSpeedButton
    Left = 588
    Top = 25
    Width = 168
    Height = 22
    Caption = 'Recalcula Salario a partir Indice '
    Enabled = False
    Visible = False
    OnClick = SpeedButton2Click
  end
  object SpeedButton3: TSpeedButton
    Left = 631
    Top = 53
    Width = 125
    Height = 22
    Caption = 'Recalcula CLTREAJ'
    Enabled = False
    Visible = False
    OnClick = SpeedButton3Click
  end
  object sbRegraveSalarios: TSpeedButton
    Left = 319
    Top = 20
    Width = 154
    Height = 22
    Caption = 'Regrave Salarios'
    OnClick = sbRegraveSalariosClick
  end
  object dtData1: TDateTimePicker
    Left = 24
    Top = 18
    Width = 89
    Height = 21
    Date = 41681.485840740740000000
    Time = 41681.485840740740000000
    TabOrder = 0
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 104
    Width = 793
    Height = 391
    ActivePage = TabSheet1
    Align = alBottom
    TabOrder = 1
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = 'Cadastro'
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object dbgMestre: TDBGrid
        Left = 0
        Top = 0
        Width = 785
        Height = 363
        Align = alClient
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
    object TabSheet2: TTabSheet
      Caption = 'Salarios'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object DBGSalarios: TDBGrid
        Left = 0
        Top = 0
        Width = 785
        Height = 363
        Align = alClient
        Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
        ReadOnly = True
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'Tahoma'
        TitleFont.Style = []
      end
    end
  end
  object dsCad: TDataSource
    Left = 336
    Top = 24
  end
  object dsSalarios: TDataSource
    Left = 440
    Top = 48
  end
end
