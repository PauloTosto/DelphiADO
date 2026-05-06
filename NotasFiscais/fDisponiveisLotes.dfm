object frmDisponiveisLotes: TfrmDisponiveisLotes
  Left = 0
  Top = 0
  Caption = 'Lotes Disponiveis na Fazenda e/ou Depositos'
  ClientHeight = 493
  ClientWidth = 631
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnActivate = FormActivate
  OnClose = FormClose
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 631
    Height = 27
    Align = alTop
    TabOrder = 0
    object BitBtn1: TBitBtn
      Left = 496
      Top = 1
      Width = 98
      Height = 21
      Caption = '&Excel'
      TabOrder = 0
      OnClick = BitBtn1Click
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 219
    Width = 631
    Height = 274
    Align = alBottom
    TabOrder = 1
    object DBGDetalhes: TDBGrid
      Left = 31
      Top = 32
      Width = 559
      Height = 232
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object cbInclueZerados: TCheckBox
      Left = 528
      Top = 13
      Width = 90
      Height = 17
      Caption = 'Inclue Zerados'
      TabOrder = 1
      OnClick = cbInclueZeradosClick
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 26
    Width = 626
    Height = 203
    TabOrder = 2
    object DBGDisponivel: TDBGrid
      Left = 69
      Top = 13
      Width = 453
      Height = 155
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object sbDisponivel: TStatusBar
      Left = 12
      Top = 170
      Width = 60
      Height = 19
      Align = alNone
      Panels = <>
    end
  end
  object dsDisponivel: TDataSource
    Left = 288
  end
  object dsDetalhes: TDataSource
    Left = 576
    Top = 318
  end
  object SaveDialog1: TSaveDialog
    Left = 424
    Top = 8
  end
end
