object FrmPadraoOk: TFrmPadraoOk
  Left = 192
  Top = 107
  BorderIcons = []
  Caption = 'FrmPadraoOk'
  ClientHeight = 442
  ClientWidth = 308
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  KeyPreview = True
  OldCreateOrder = False
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 386
    Width = 308
    Height = 56
    Align = alBottom
    TabOrder = 0
    ExplicitTop = 397
    ExplicitWidth = 316
    object Button1: TButton
      Left = 37
      Top = 10
      Width = 75
      Height = 25
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 0
      OnClick = Button1Click
    end
    object Button2: TButton
      Left = 150
      Top = 10
      Width = 75
      Height = 25
      Caption = '&Cancele'
      ModalResult = 2
      TabOrder = 1
      OnClick = Button2Click
    end
  end
end
