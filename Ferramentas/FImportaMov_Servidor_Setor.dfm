object FrmImpMov_Serv_Setor: TFrmImpMov_Serv_Setor
  Left = 306
  Top = 120
  Caption = 'Importa do Servidor '
  ClientHeight = 527
  ClientWidth = 427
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
  PixelsPerInch = 96
  TextHeight = 13
  object Label5: TLabel
    Left = 10
    Top = 152
    Width = 42
    Height = 13
    Caption = '&Sele'#231#227'o '
    FocusControl = CheckSetores
  end
  object sbExporta: TSpeedButton
    Left = 125
    Top = 497
    Width = 98
    Height = 22
    Caption = '&Importar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 11
    Top = 6
    Width = 94
    Height = 13
    Caption = 'Origem das Tabelas'
  end
  object SpeedButton1: TSpeedButton
    Left = 11
    Top = 497
    Width = 98
    Height = 22
    Caption = '&Preparar'
    OnClick = SpeedButton1Click
  end
  object DriveComboBox1: TDriveComboBox
    Left = 8
    Top = 23
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 0
    OnChange = DriveComboBox1Change
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 8
    Top = 49
    Width = 145
    Height = 97
    FileList = FileListBox1
    TabOrder = 1
    OnChange = DirectoryListBox1Change
  end
  object CheckSetores: TCheckListBox
    Left = 4
    Top = 169
    Width = 416
    Height = 258
    ItemHeight = 13
    TabOrder = 2
    OnDrawItem = CheckSetoresDrawItem
  end
  object FileListBox1: TFileListBox
    Left = 161
    Top = 50
    Width = 163
    Height = 97
    ItemHeight = 13
    Mask = '*.DBF'
    TabOrder = 3
  end
  object rgSoCompras: TRadioGroup
    Left = 16
    Top = 434
    Width = 126
    Height = 54
    Caption = 'Insumos'
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clWindowText
    Font.Height = -11
    Font.Name = 'MS Sans Serif'
    Font.Style = []
    ItemIndex = 0
    Items.Strings = (
      '<S'#243' Entradas>'
      '<Tudo>')
    ParentFont = False
    TabOrder = 4
    OnClick = rgSoComprasClick
  end
  object DataSource1: TDataSource
    Left = 200
    Top = 24
  end
  object AdoQrGeral: TADODataSet
    Parameters = <>
    Left = 32
    Top = 360
  end
  object ADOQrDetalhe2: TADODataSet
    Parameters = <>
    Left = 248
    Top = 64
  end
  object ADOQrDetalhe: TADODataSet
    Parameters = <>
    Left = 24
    Top = 304
  end
  object ADOCLTPOnto: TADODataSet
    Parameters = <>
    Left = 24
    Top = 304
  end
end
