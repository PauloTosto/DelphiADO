object frmSobre: TfrmSobre
  Left = 0
  Top = 0
  BorderStyle = bsDialog
  Caption = 'Sobre o Sistema.'
  ClientHeight = 213
  ClientWidth = 314
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = True
  PixelsPerInch = 96
  TextHeight = 13
  object Panel2: TPanel
    Left = 0
    Top = 172
    Width = 314
    Height = 41
    Align = alBottom
    TabOrder = 0
    ExplicitWidth = 455
    object BitBtn1: TBitBtn
      Left = 182
      Top = 8
      Width = 91
      Height = 25
      Hint = 'Fecha o form e retorna ao menu principal'
      Caption = '&OK'
      Kind = bkOK
      NumGlyphs = 2
      ParentShowHint = False
      ShowHint = True
      TabOrder = 0
      OnClick = BitBtn1Click
    end
  end
end
