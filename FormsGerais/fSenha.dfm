object frmSenha: TfrmSenha
  Left = 0
  Top = 0
  Caption = 'Autoriza'#231#227'o'
  ClientHeight = 220
  ClientWidth = 399
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 104
    Top = 48
    Width = 70
    Height = 13
    Caption = 'Palavra Chave'
  end
  object meSenha: TMaskEdit
    Left = 96
    Top = 80
    Width = 193
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 0
  end
  object btnOk: TButton
    Left = 160
    Top = 144
    Width = 75
    Height = 25
    Caption = 'Ok'
    ModalResult = 1
    TabOrder = 1
    OnClick = btnOkClick
  end
  object btnCancele: TButton
    Left = 262
    Top = 144
    Width = 75
    Height = 25
    Caption = 'Cancele'
    ModalResult = 2
    TabOrder = 2
  end
end
