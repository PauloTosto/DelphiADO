object FrmImporta: TFrmImporta
  Left = 306
  Top = 120
  Caption = 'Importa'
  ClientHeight = 509
  ClientWidth = 353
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
    Left = 12
    Top = 153
    Width = 42
    Height = 13
    Caption = '&Sele'#231#227'o '
    FocusControl = CheckSetores
  end
  object sbImporta: TSpeedButton
    Left = 132
    Top = 467
    Width = 98
    Height = 22
    Caption = '&Importar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 11
    Top = 7
    Width = 94
    Height = 13
    Caption = 'Origem das Tabelas'
  end
  object sbPreparar: TSpeedButton
    Left = 18
    Top = 467
    Width = 98
    Height = 22
    Caption = '&Preparar'
    OnClick = sbPrepararClick
  end
  object DriveComboBox1: TDriveComboBox
    Left = 8
    Top = 24
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 0
    OnChange = DriveComboBox1Change
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 8
    Top = 50
    Width = 145
    Height = 97
    FileList = FileListBox1
    TabOrder = 1
    OnChange = DirectoryListBox1Change
  end
  object CheckSetores: TCheckListBox
    Left = 6
    Top = 170
    Width = 335
    Height = 212
    ItemHeight = 13
    TabOrder = 2
  end
  object FileListBox1: TFileListBox
    Left = 161
    Top = 51
    Width = 163
    Height = 97
    ItemHeight = 13
    Mask = '*.DBF'
    TabOrder = 3
  end
  object GroupBox3: TGroupBox
    Left = 15
    Top = 389
    Width = 295
    Height = 59
    Caption = 'Periodo'
    TabOrder = 4
    Visible = False
    object dtData1: TDateTimePicker
      Left = 38
      Top = 34
      Width = 83
      Height = 21
      Date = 42074.560304120370000000
      Time = 42074.560304120370000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 146
      Top = 33
      Width = 84
      Height = 21
      Date = 42074.560304120370000000
      Time = 42074.560304120370000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object checkPeriodo: TCheckBox
      Left = 13
      Top = 16
      Width = 228
      Height = 16
      Caption = 'Restringe Importa'#231#227'o ao Periodo'
      TabOrder = 2
      OnClick = checkPeriodoClick
    end
  end
  object DataSource1: TDataSource
    Left = 200
    Top = 24
  end
  object AdoQrGeral: TADODataSet
    Parameters = <>
    Left = 16
    Top = 321
  end
  object ADOQrDetalhe2: TADODataSet
    Parameters = <>
    Left = 248
    Top = 64
  end
  object ADOQrDetalhe: TADODataSet
    Parameters = <>
    Left = 32
    Top = 272
  end
  object ADOCLTPOnto: TADODataSet
    Parameters = <>
    Left = 128
    Top = 248
  end
end
