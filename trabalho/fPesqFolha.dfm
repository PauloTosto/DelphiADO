object frmPesqFolha: TfrmPesqFolha
  Left = 0
  Top = 0
  Caption = 'Pesquisa Folha'
  ClientHeight = 505
  ClientWidth = 835
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Position = poScreenCenter
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 59
    Width = 835
    Height = 446
    Align = alClient
    TabOrder = 0
    ExplicitTop = 58
    object Label2: TLabel
      Left = 11
      Top = 283
      Width = 255
      Height = 13
      Caption = 'Faltas Injustificadas e Afastamentos INSS no Periodo'
    end
    object Label3: TLabel
      Left = 11
      Top = 6
      Width = 85
      Height = 13
      Caption = 'Folhas no Periodo'
    end
    object DBGrid1: TDBGrid
      Left = 8
      Top = 25
      Width = 827
      Height = 224
      DataSource = DataSource1
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object DBGrid2: TDBGrid
      Left = 11
      Top = 302
      Width = 808
      Height = 125
      DataSource = DataSource1
      ReadOnly = True
      TabOrder = 1
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 0
    Width = 835
    Height = 59
    Align = alTop
    TabOrder = 1
    object Label1: TLabel
      Left = 304
      Top = 18
      Width = 5
      Height = 18
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -15
      Font.Name = 'Tahoma'
      Font.Style = []
      ParentFont = False
    end
    object inicio: TDateTimePicker
      Left = 18
      Top = 13
      Width = 97
      Height = 21
      Date = 41590.000000000000000000
      Time = 0.517486273151007500
      TabOrder = 0
    end
    object fim: TDateTimePicker
      Left = 138
      Top = 13
      Width = 97
      Height = 21
      Date = 41590.000000000000000000
      Time = 0.517486273151007500
      TabOrder = 1
    end
    object Button1: TButton
      Left = 720
      Top = 4
      Width = 75
      Height = 21
      Caption = 'Consulta'
      TabOrder = 2
      OnClick = Button1Click
    end
    object Button2: TButton
      Left = 720
      Top = 31
      Width = 75
      Height = 21
      Caption = '&Sair'
      TabOrder = 3
      OnClick = Button2Click
    end
  end
  object adoPesqFolha: TADODataSet
    Parameters = <>
    Left = 512
    Top = 32
  end
  object DataSource1: TDataSource
    DataSet = adoPesqFolha
    Left = 336
    Top = 48
  end
  object DataSource2: TDataSource
    Left = 632
    Top = 40
  end
end
