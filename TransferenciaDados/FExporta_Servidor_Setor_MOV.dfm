object FrmSqlExportaMovServidor: TFrmSqlExportaMovServidor
  Left = 306
  Top = 120
  Caption = 'Exporta Movimento(doServidor)'
  ClientHeight = 528
  ClientWidth = 350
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
    Top = 195
    Width = 42
    Height = 13
    Caption = '&Sele'#231#227'o '
    FocusControl = CheckSetores
  end
  object sbExporta: TSpeedButton
    Left = 206
    Top = 463
    Width = 98
    Height = 22
    Caption = 'E&xportar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 11
    Top = 383
    Width = 97
    Height = 13
    Caption = 'Destino das Tabelas'
  end
  object SpeedButton1: TSpeedButton
    Left = 206
    Top = 435
    Width = 98
    Height = 22
    Caption = '&Preparar'
    OnClick = SpeedButton1Click
  end
  object Label2: TLabel
    Left = 28
    Top = 1
    Width = 51
    Height = 13
    Caption = '&SETORES'
    FocusControl = cbSetores
  end
  object DriveComboBox1: TDriveComboBox
    Left = 11
    Top = 400
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 0
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 11
    Top = 427
    Width = 145
    Height = 97
    TabOrder = 1
  end
  object CheckSetores: TCheckListBox
    Left = 11
    Top = 210
    Width = 332
    Height = 172
    ItemHeight = 13
    TabOrder = 2
  end
  object GroupBox2: TGroupBox
    Left = 28
    Top = 153
    Width = 259
    Height = 44
    Caption = 'Periodo'
    TabOrder = 3
    object dtData1: TDateTimePicker
      Left = 17
      Top = 16
      Width = 94
      Height = 21
      Date = 42476.363462500000000000
      Time = 42476.363462500000000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 132
      Top = 16
      Width = 94
      Height = 21
      Date = 42476.363462500000000000
      Time = 42476.363462500000000000
      TabOrder = 1
      OnChange = dtData2Change
    end
  end
  object cbSetores: TCheckListBox
    Left = 28
    Top = 15
    Width = 259
    Height = 138
    ItemHeight = 13
    TabOrder = 4
  end
  object DataSource1: TDataSource
    Left = 200
    Top = 24
  end
end
