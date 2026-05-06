object FrmEscolhaBco: TFrmEscolhaBco
  Left = 181
  Top = 144
  Caption = 'Emiss'#227'o de Cheques'
  ClientHeight = 204
  ClientWidth = 319
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 32
    Top = 8
    Width = 77
    Height = 13
    Caption = 'Formato Bancos'
  end
  object Label2: TLabel
    Left = 29
    Top = 69
    Width = 92
    Height = 13
    Caption = 'Serie dos Cheques:'
  end
  object sbGraveNumeroCheques: TSpeedButton
    Left = 129
    Top = 127
    Width = 121
    Height = 28
    Caption = '&Grava Numero Cheque'
    OnClick = sbGraveNumeroChequesClick
  end
  object cbBancos: TComboBox
    Left = 30
    Top = 24
    Width = 194
    Height = 21
    TabOrder = 0
    Items.Strings = (
      'Bradesco'
      'Banco do Brasil')
  end
  object Button1: TButton
    Left = 40
    Top = 127
    Width = 75
    Height = 25
    Caption = '&Imprime'
    ModalResult = 1
    TabOrder = 1
    OnClick = Button3Click
  end
  object Button2: TButton
    Left = 40
    Top = 171
    Width = 75
    Height = 25
    Caption = '&Sai'
    ModalResult = 2
    TabOrder = 2
  end
  object PrintDialog1: TPrintDialog
    Left = 256
    Top = 64
  end
end
