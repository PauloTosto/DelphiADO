object FrmExporta: TFrmExporta
  Left = 306
  Top = 120
  ActiveControl = CheckSetores
  Caption = 'Exporta do Servidor para Centros de Resultados'
  ClientHeight = 393
  ClientWidth = 476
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
    Left = 16
    Top = 178
    Width = 51
    Height = 13
    Caption = '&SETORES'
    FocusControl = CheckSetores
  end
  object sbExporta: TSpeedButton
    Left = 280
    Top = 344
    Width = 98
    Height = 22
    Caption = 'E&xportar'
    OnClick = ExportarClick
  end
  object Label1: TLabel
    Left = 277
    Top = 178
    Width = 97
    Height = 13
    Caption = 'Destino das Tabelas'
  end
  object GroupBox1: TGroupBox
    Left = 4
    Top = 2
    Width = 259
    Height = 174
    Caption = 'DADOS CADASTRAIS e MOVIMENTO'
    TabOrder = 0
    object SpeedButton1: TSpeedButton
      Left = 12
      Top = 148
      Width = 94
      Height = 18
      Caption = '&Marcar Todos'
      OnClick = SpeedButton1Click
    end
    object SpeedButton3: TSpeedButton
      Left = 122
      Top = 148
      Width = 94
      Height = 18
      Caption = '&Desmarcar Todos'
      OnClick = SpeedButton3Click
    end
    object cbTrab: TCheckBox
      Left = 15
      Top = 22
      Width = 168
      Height = 17
      Caption = 'Trabalhadores '
      TabOrder = 0
    end
    object CbModelo: TCheckBox
      Left = 15
      Top = 62
      Width = 182
      Height = 17
      Caption = 'Modelos e Eventos Gerenciais'
      TabOrder = 1
    end
    object cbOrg: TCheckBox
      Left = 15
      Top = 42
      Width = 182
      Height = 17
      Caption = 'Estrutura Organizacional'
      TabOrder = 2
    end
    object cbProducao: TCheckBox
      Left = 15
      Top = 82
      Width = 182
      Height = 17
      Caption = ' Produ'#231#227'o e Custos'
      TabOrder = 3
      OnClick = cbProducaoClick
    end
    object cbAlmoxarifado: TCheckBox
      Left = 15
      Top = 102
      Width = 182
      Height = 16
      Caption = 'Almoxarifado'
      TabOrder = 4
      OnClick = cbProducaoClick
    end
    object cbPonto: TCheckBox
      Left = 15
      Top = 122
      Width = 182
      Height = 17
      Caption = 'Ponto '
      TabOrder = 5
      OnClick = cbProducaoClick
    end
  end
  object DriveComboBox1: TDriveComboBox
    Left = 277
    Top = 199
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    TabOrder = 1
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 275
    Top = 225
    Width = 145
    Height = 97
    TabOrder = 2
  end
  object CheckSetores: TCheckListBox
    Left = 4
    Top = 194
    Width = 259
    Height = 189
    ItemHeight = 13
    TabOrder = 3
  end
  object GroupBox2: TGroupBox
    Left = 269
    Top = 372
    Width = 259
    Height = 55
    Caption = 'Estruturas Iniciais'
    Color = clBtnShadow
    ParentBackground = False
    ParentColor = False
    TabOrder = 4
    Visible = False
    object SpeedButton2: TSpeedButton
      Left = 9
      Top = 159
      Width = 94
      Height = 22
      Caption = '&Marcar Todos'
      OnClick = SpeedButton1Click
    end
    object cbEstrutura: TCheckBox
      Left = 10
      Top = 43
      Width = 182
      Height = 6
      Caption = 'Estrutura do CLTPONTO.DBF'
      TabOrder = 0
      Visible = False
    end
    object cbTodasIniciais: TCheckBox
      Left = 11
      Top = 20
      Width = 219
      Height = 17
      Caption = 'Estruturas Tabelas Iniciais Necess'#225'rias'
      TabOrder = 1
      Visible = False
    end
  end
  object GroupBox3: TGroupBox
    Left = 269
    Top = 58
    Width = 201
    Height = 87
    Caption = 'Periodo'
    TabOrder = 5
    object dtData1: TDateTimePicker
      Left = 8
      Top = 34
      Width = 83
      Height = 21
      Date = 42074.560304120370000000
      Time = 42074.560304120370000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 104
      Top = 34
      Width = 83
      Height = 21
      Date = 42074.560304120370000000
      Time = 42074.560304120370000000
      TabOrder = 1
    end
  end
  object Memo1: TMemo
    Left = 275
    Top = 12
    Width = 185
    Height = 34
    Lines.Strings = (
      '')
    ScrollBars = ssVertical
    TabOrder = 6
  end
  object cbNaoCriaDiretorio: TCheckBox
    Left = 275
    Top = 150
    Width = 192
    Height = 17
    Caption = 'N'#227'o Cria Diretorio na Exporta'#231#227'o'
    TabOrder = 7
  end
end
