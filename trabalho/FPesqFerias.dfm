object frmFeriasVenc: TfrmFeriasVenc
  Left = 193
  Top = 130
  Caption = 'Trabalhadores com Ferias Adquiridas'
  ClientHeight = 424
  ClientWidth = 570
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnActivate = FormActivate
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 570
    Height = 386
    Align = alClient
    TabOrder = 0
    object sgFerias: TStringGrid
      Left = 3
      Top = 75
      Width = 545
      Height = 265
      ColCount = 6
      TabOrder = 0
      ColWidths = (
        64
        64
        64
        64
        64
        64)
      RowHeights = (
        24
        24
        24
        24
        24)
    end
    object Panel3: TPanel
      Left = 1
      Top = 1
      Width = 568
      Height = 63
      Align = alTop
      TabOrder = 1
      object Label1: TLabel
        Left = 11
        Top = 8
        Width = 70
        Height = 13
        Caption = 'Filtra Setor(es):'
      end
      object SpeedButton1: TSpeedButton
        Left = 257
        Top = 7
        Width = 68
        Height = 22
        Caption = 'Cons&ulta'
        OnClick = SpeedButton1Click
      end
      object SpeedButton2: TSpeedButton
        Left = 257
        Top = 35
        Width = 68
        Height = 22
        Caption = 'E&xcel'
        OnClick = SpeedButton2Click
      end
      object EdSetores: TEdit
        Left = 85
        Top = 8
        Width = 145
        Height = 21
        TabOrder = 0
      end
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 386
    Width = 570
    Height = 38
    Align = alBottom
    TabOrder = 1
    object btnOk: TBitBtn
      Left = 46
      Top = 8
      Width = 101
      Height = 25
      Caption = '&Confirma'
      ModalResult = 1
      TabOrder = 0
    end
    object btnCancel: TBitBtn
      Left = 193
      Top = 8
      Width = 101
      Height = 25
      Caption = 'C&ancele'
      ModalResult = 2
      TabOrder = 1
    end
  end
  object OpenDialog1: TOpenDialog
    Left = 129
    Top = 41
  end
end
