object FrmExcel_Dbf: TFrmExcel_Dbf
  Left = 0
  Top = 0
  Caption = 'FrmExcel_Dbf'
  ClientHeight = 370
  ClientWidth = 615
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
  object SpeedButton1: TSpeedButton
    Left = 446
    Top = 52
    Width = 153
    Height = 22
    Caption = 'Abra Planilha'
    OnClick = SpeedButton1Click
  end
  object SpeedButton2: TSpeedButton
    Left = 327
    Top = 75
    Width = 64
    Height = 22
    Caption = 'Query'
    OnClick = SpeedButton2Click
  end
  object Label1: TLabel
    Left = 15
    Top = 8
    Width = 114
    Height = 13
    Caption = 'Planilha Excel a Ser Lida'
  end
  object Label2: TLabel
    Left = 468
    Top = 8
    Width = 86
    Height = 13
    Caption = 'Pastas na Planilha'
  end
  object SpeedButton3: TSpeedButton
    Left = 314
    Top = 24
    Width = 87
    Height = 22
    Caption = 'Pesquise Diretorio'
    OnClick = SpeedButton3Click
  end
  object spTransfira: TSpeedButton
    Left = 8
    Top = 334
    Width = 147
    Height = 23
    Caption = 'Transfira p/ UF_CIDADE.DBF '
    OnClick = spTransfiraClick
  end
  object SpeedButton4: TSpeedButton
    Left = 208
    Top = 339
    Width = 147
    Height = 23
    Caption = 'Transfira p/ PAISES.DBF '
    OnClick = SpeedButton4Click
  end
  object edPlanilha: TEdit
    Left = 12
    Top = 25
    Width = 293
    Height = 21
    TabOrder = 0
    Text = 'c:\novo\dados\municipios.xlsx'
  end
  object DBGrid1: TDBGrid
    Left = 1
    Top = 116
    Width = 606
    Height = 202
    TabOrder = 1
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
  end
  object edQuery: TEdit
    Left = 12
    Top = 76
    Width = 293
    Height = 21
    TabOrder = 2
    Text = 'SELECT UF,C'#243'digo as COdigo,Nome FROM [PLAN1$]'
  end
  object cbPlanilhas: TComboBox
    Left = 466
    Top = 25
    Width = 117
    Height = 21
    TabOrder = 3
    Items.Strings = (
      'PLAN1')
  end
  object ADOConnection1: TADOConnection
    Left = 440
    Top = 104
  end
  object DataSource1: TDataSource
    Left = 528
    Top = 136
  end
  object ADODataSet1: TADODataSet
    Parameters = <>
    Left = 280
    Top = 136
  end
  object SaveDialog1: TSaveDialog
    Left = 416
    Top = 48
  end
end
