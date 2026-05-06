object FrmExportaMovimento: TFrmExportaMovimento
  Left = 306
  Top = 120
  Caption = 'Exporta Movimento'
  ClientHeight = 507
  ClientWidth = 323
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
  object Label5: TLabel
    Left = 10
    Top = 199
    Width = 42
    Height = 13
    Caption = '&Sele'#231#227'o '
    FocusControl = CheckSetores
  end
  object sbExporta: TSpeedButton
    Left = 157
    Top = 408
    Width = 98
    Height = 22
    Caption = 'E&xportar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 13
    Top = 353
    Width = 97
    Height = 13
    Caption = 'Destino das Tabelas'
  end
  object SpeedButton1: TSpeedButton
    Left = 160
    Top = 380
    Width = 98
    Height = 22
    Caption = '&Preparar'
    OnClick = SpeedButton1Click
  end
  object Label2: TLabel
    Left = 8
    Top = 4
    Width = 51
    Height = 13
    Caption = '&SETORES'
    FocusControl = cbSetores
  end
  object DriveComboBox1: TDriveComboBox
    Left = 10
    Top = 370
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 0
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 9
    Top = 396
    Width = 145
    Height = 97
    TabOrder = 1
  end
  object CheckSetores: TCheckListBox
    Left = 7
    Top = 214
    Width = 297
    Height = 135
    ItemHeight = 13
    TabOrder = 2
  end
  object GroupBox2: TGroupBox
    Left = 10
    Top = 150
    Width = 254
    Height = 48
    Caption = 'Periodo'
    TabOrder = 3
    object dtData1: TDateTimePicker
      Left = 22
      Top = 16
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 126
      Top = 16
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 1
      OnChange = dtData2Change
    end
  end
  object cbSetores: TCheckListBox
    Left = 7
    Top = 26
    Width = 258
    Height = 119
    ItemHeight = 13
    TabOrder = 4
  end
  object DataSource1: TDataSource
    Left = 200
    Top = 24
  end
end
