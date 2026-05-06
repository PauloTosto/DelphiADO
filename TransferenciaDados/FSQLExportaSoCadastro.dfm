object FrmSqlExportaSoCadastro: TFrmSqlExportaSoCadastro
  Left = 306
  Top = 120
  ActiveControl = CheckSetores
  Caption = 'Exporta do Servidor para Centros de Resultados'
  ClientHeight = 505
  ClientWidth = 567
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
    Left = 11
    Top = 165
    Width = 51
    Height = 13
    Caption = '&SETORES'
    FocusControl = CheckSetores
  end
  object sbExporta: TSpeedButton
    Left = 40
    Top = 480
    Width = 139
    Height = 22
    Caption = 'E&xportar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 288
    Top = 5
    Width = 97
    Height = 13
    Caption = 'Destino das Tabelas'
  end
  object sbPreparar: TSpeedButton
    Left = 40
    Top = 452
    Width = 138
    Height = 22
    Caption = '&Preparar'
    OnClick = sbPrepararClick
  end
  object Label2: TLabel
    Left = 252
    Top = 161
    Width = 42
    Height = 13
    Caption = '&Sele'#231#227'o '
    FocusControl = CheckSelecao
  end
  object GroupBox1: TGroupBox
    Left = 7
    Top = 7
    Width = 223
    Height = 157
    Caption = 'DADOS CADASTRAIS e MOVIMENTO'
    TabOrder = 0
    object SpeedButton1: TSpeedButton
      Left = 10
      Top = 134
      Width = 94
      Height = 18
      Caption = '&Marcar Todos'
      OnClick = SpeedButton1Click
    end
    object SpeedButton3: TSpeedButton
      Left = 120
      Top = 134
      Width = 94
      Height = 18
      Caption = '&Desmarcar Todos'
      OnClick = SpeedButton3Click
    end
    object cbTrab: TCheckBox
      Left = 14
      Top = 16
      Width = 168
      Height = 18
      Caption = 'Trabalhadores '
      TabOrder = 0
    end
    object CbModelo: TCheckBox
      Left = 14
      Top = 55
      Width = 182
      Height = 17
      Caption = 'Modelos e Eventos Gerenciais'
      TabOrder = 1
    end
    object cbOrg: TCheckBox
      Left = 14
      Top = 35
      Width = 182
      Height = 17
      Caption = 'Estrutura Organizacional'
      TabOrder = 2
    end
    object cbProducao: TCheckBox
      Left = 14
      Top = 74
      Width = 182
      Height = 17
      Caption = ' Produ'#231#227'o e Custos'
      TabOrder = 3
    end
    object cbAlmoxarifado: TCheckBox
      Left = 14
      Top = 94
      Width = 182
      Height = 16
      Caption = 'Almoxarifado'
      TabOrder = 4
    end
  end
  object DriveComboBox1: TDriveComboBox
    Left = 287
    Top = 23
    Width = 158
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 1
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 288
    Top = 47
    Width = 159
    Height = 107
    TabOrder = 2
  end
  object CheckSetores: TCheckListBox
    Left = 5
    Top = 180
    Width = 230
    Height = 206
    ItemHeight = 13
    TabOrder = 3
  end
  object GroupBox3: TGroupBox
    Left = 15
    Top = 402
    Width = 200
    Height = 48
    Caption = 'Data/Hora Ultima Exporta'#231#227'o'
    TabOrder = 4
    object dtData1: TDateTimePicker
      Left = 8
      Top = 18
      Width = 83
      Height = 21
      Date = 42074.560304120370000000
      Time = 42074.560304120370000000
      TabOrder = 0
    end
    object dtTime1: TDateTimePicker
      Left = 110
      Top = 18
      Width = 69
      Height = 21
      Date = 42480.306923252310000000
      Time = 42480.306923252310000000
      Kind = dtkTime
      TabOrder = 1
    end
  end
  object CheckSelecao: TCheckListBox
    Left = 243
    Top = 179
    Width = 316
    Height = 294
    ItemHeight = 13
    TabOrder = 5
  end
  object cbTabelasIniciais: TCheckBox
    Left = 288
    Top = 480
    Width = 241
    Height = 16
    Caption = 'Tabelas Iniciais Para Implanta'#231#227'o <vazias>'
    TabOrder = 6
  end
  object QrGeral: TADODataSet
    Parameters = <>
    Left = 448
    Top = 71
  end
  object QrDetalhe: TADODataSet
    Parameters = <>
    Left = 440
    Top = 23
  end
  object ADODataSet1: TADODataSet
    Parameters = <>
    Left = 128
    Top = 248
  end
end
