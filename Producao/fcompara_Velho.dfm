object frmCompara_Velho: TfrmCompara_Velho
  Left = 110
  Top = 108
  Caption = 'Compara Safras'
  ClientHeight = 433
  ClientWidth = 676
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
  OnActivate = FormActivate
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 676
    Height = 95
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 424
      Top = 3
      Width = 183
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 73
      Top = 4
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object Label2: TLabel
      Left = 9
      Top = 43
      Width = 37
      Height = 13
      Caption = 'Produto'
    end
    object Label3: TLabel
      Left = 246
      Top = 44
      Width = 40
      Height = 13
      Caption = 'Unidade'
    end
    object dtData1: TDateTimePicker
      Left = 13
      Top = 18
      Width = 83
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 103
      Top = 18
      Width = 81
      Height = 21
      Date = 36727.385041666700000000
      Time = 36727.385041666700000000
      TabOrder = 1
    end
    object CbProduto: TComboBox
      Left = 5
      Top = 58
      Width = 190
      Height = 21
      TabOrder = 2
    end
    object seAnos: TSpinEdit
      Left = 196
      Top = 18
      Width = 34
      Height = 22
      MaxValue = 10
      MinValue = 1
      TabOrder = 3
      Value = 1
    end
    object cbUnidade: TComboBox
      Left = 242
      Top = 58
      Width = 105
      Height = 21
      TabOrder = 4
      OnChange = cbUnidadeChange
      Items.Strings = (
        'KILOS'
        'ARROBAS')
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 95
    Width = 676
    Height = 347
    Align = alTop
    TabOrder = 1
    object sgCompara: TStringGrid
      Left = 0
      Top = 25
      Width = 257
      Height = 144
      ColCount = 2
      DefaultColWidth = 45
      DefaultRowHeight = 16
      RowCount = 2
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      Options = [goFixedVertLine, goFixedHorzLine, goVertLine, goHorzLine, goRangeSelect, goRowSelect]
      ParentFont = False
      TabOrder = 0
      Visible = False
      RowHeights = (
        16
        16)
    end
    object sbTotais: TStatusBar
      Left = 1
      Top = 315
      Width = 60
      Height = 26
      Align = alNone
      Panels = <
        item
          Width = 60
        end>
      Visible = False
    end
  end
  object dsSetores: TDataSource
    Left = 480
    Top = 56
  end
  object AdoSegue: TADODataSet
    Parameters = <>
    Left = 392
    Top = 136
  end
  object adoSetores: TADODataSet
    Parameters = <>
    Left = 408
    Top = 192
  end
end
