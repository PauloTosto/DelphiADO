object FrmSdoExporta: TFrmSdoExporta
  Left = 181
  Top = 144
  Caption = 'Gera Tabela Exporta'#231#227'o de Saldos de Pagamento de Folha'
  ClientHeight = 174
  ClientWidth = 491
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 24
    Top = 3
    Width = 72
    Height = 13
    Caption = 'Escolha Banco'
  end
  object Label2: TLabel
    Left = 237
    Top = 1
    Width = 97
    Height = 13
    Caption = 'Destino das Tabelas'
  end
  object cbBancos: TComboBox
    Left = 22
    Top = 19
    Width = 194
    Height = 21
    Enabled = False
    TabOrder = 0
    Items.Strings = (
      'Banco do Brasil'
      'Bradesco')
  end
  object Button1: TButton
    Left = 24
    Top = 80
    Width = 75
    Height = 25
    Caption = '&Ok'
    Enabled = False
    ModalResult = 1
    TabOrder = 1
  end
  object Button2: TButton
    Left = 111
    Top = 80
    Width = 75
    Height = 25
    Caption = '&Cancela'
    Enabled = False
    ModalResult = 2
    TabOrder = 2
  end
  object DriveComboBox1: TDriveComboBox
    Left = 234
    Top = 20
    Width = 145
    Height = 19
    DirList = DirectoryListBox1
    Enabled = False
    TabOrder = 3
  end
  object DirectoryListBox1: TDirectoryListBox
    Left = 235
    Top = 48
    Width = 145
    Height = 97
    Enabled = False
    TabOrder = 4
  end
  object Button3: TButton
    Left = 22
    Top = 117
    Width = 178
    Height = 25
    Caption = '&Imprime Relatorio CPMF'
    ModalResult = 1
    TabOrder = 5
  end
end
