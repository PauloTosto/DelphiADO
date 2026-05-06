object FrmAtualizaFolha: TFrmAtualizaFolha
  Left = 0
  Top = 0
  Caption = 'Atualiza Folha'
  ClientHeight = 345
  ClientWidth = 278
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
  object sbConsulta: TSpeedButton
    Left = 8
    Top = 154
    Width = 139
    Height = 23
    Caption = '&Atualiza'
    OnClick = sbConsultaClick
  end
  object Label1: TLabel
    Left = 16
    Top = 30
    Width = 27
    Height = 13
    Caption = 'Data:'
  end
  object dtData1: TDateTimePicker
    Left = 69
    Top = 24
    Width = 83
    Height = 21
    Date = 36617.000000000000000000
    Time = 36617.000000000000000000
    TabOrder = 0
  end
  object rbMensalQuinzenal: TRadioGroup
    Left = 16
    Top = 54
    Width = 142
    Height = 79
    Caption = 'Atualiza'#231#227'o'
    ItemIndex = 0
    Items.Strings = (
      'Mensal')
    TabOrder = 1
  end
  object rbServidorCliente: TRadioGroup
    Left = 18
    Top = 194
    Width = 223
    Height = 79
    Caption = 'Atualiza'#231#227'o'
    ItemIndex = 0
    Items.Strings = (
      'ATUALIZA NORMAL'
      'ATUALIZA S'#211' CUSTOFOLHA'
      'REATUALIZA TUDO SOBREESCREVENDO ANTERIOR')
    TabOrder = 2
  end
end
