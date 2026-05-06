object FrmAtualizaAlmox: TFrmAtualizaAlmox
  Left = 0
  Top = 0
  Caption = 'Atualiza CME Almoxarifado'
  ClientHeight = 136
  ClientWidth = 305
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
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 305
    Height = 136
    Align = alClient
    TabOrder = 0
    ExplicitHeight = 263
    object Label1: TLabel
      Left = 98
      Top = 14
      Width = 81
      Height = 13
      Caption = 'Data Atualiza'#231#227'o'
    end
    object SpeedButton1: TSpeedButton
      Left = 46
      Top = 80
      Width = 154
      Height = 22
      Caption = '&Atualiza Tudo'
      OnClick = SpeedButton1Click
    end
    object btnAtualizaGeral: TButton
      Left = 47
      Top = 238
      Width = 170
      Height = 25
      Caption = 'Reinicia Atualiza Desde Inicio '
      Enabled = False
      TabOrder = 0
      Visible = False
      OnClick = btnAtualizaGeralClick
    end
    object dtData1: TDateTimePicker
      Left = 98
      Top = 33
      Width = 83
      Height = 21
      Date = 36892.385446527800000000
      Time = 36892.385446527800000000
      MinDate = 36892.000000000000000000
      TabOrder = 1
    end
    object dtData2: TDateTimePicker
      Left = 202
      Top = 177
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 2
      Visible = False
    end
    object rgEscolhas: TRadioGroup
      Left = 46
      Top = 119
      Width = 150
      Height = 101
      ItemIndex = 0
      Items.Strings = (
        'Geral (Default)'
        'S'#243' os n'#227'o Atualizados'
        'S'#243' as Compras')
      TabOrder = 3
      Visible = False
    end
  end
end
