object frmCompara: TfrmCompara
  Left = 110
  Top = 108
  Caption = 'Compara Safras Op'#231#227'o Mensal'
  ClientHeight = 411
  ClientWidth = 927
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
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 927
    Height = 95
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 678
      Top = 21
      Width = 183
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 67
      Top = 2
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object Label2: TLabel
      Left = 9
      Top = 44
      Width = 37
      Height = 13
      Caption = 'Produto'
    end
    object Label3: TLabel
      Left = 213
      Top = 47
      Width = 40
      Height = 13
      Caption = 'Unidade'
    end
    object Label5: TLabel
      Left = 469
      Top = 46
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object dtData1: TDateTimePicker
      Left = 8
      Top = 17
      Width = 83
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 97
      Top = 16
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
      OnChange = dtData1Change
    end
    object CbProduto: TComboBox
      Left = 5
      Top = 62
      Width = 190
      Height = 21
      TabOrder = 2
    end
    object seAnos: TSpinEdit
      Left = 190
      Top = 16
      Width = 34
      Height = 22
      MaxValue = 10
      MinValue = 1
      TabOrder = 3
      Value = 1
      OnChange = seAnosChange
    end
    object cbUnidade: TComboBox
      Left = 212
      Top = 62
      Width = 105
      Height = 21
      TabOrder = 4
      OnChange = cbUnidadeChange
      Items.Strings = (
        'KILOS'
        'ARROBAS')
    end
    object rgPeriodo: TRadioGroup
      Left = 244
      Top = 13
      Width = 185
      Height = 31
      Caption = 'Periodo'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Anual'
        'Mensal')
      TabOrder = 5
    end
    object rgEvento: TRadioGroup
      Left = 455
      Top = 13
      Width = 185
      Height = 30
      Caption = 'Data Evento'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Pronto'
        'Colhido')
      TabOrder = 6
    end
    object cbSetores: TComboBox
      Left = 464
      Top = 62
      Width = 162
      Height = 21
      TabOrder = 7
      OnEnter = cbSetoresEnter
    end
    object CheckBox1: TCheckBox
      Left = 342
      Top = 72
      Width = 66
      Height = 17
      Caption = 'Caixas'
      TabOrder = 8
      OnClick = CheckBox1Click
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 95
    Width = 927
    Height = 316
    Align = alClient
    TabOrder = 1
    object ScrollBox1: TScrollBox
      Left = 1
      Top = 1
      Width = 925
      Height = 314
      Align = alClient
      TabOrder = 0
      object sgCompara: TStringGrid
        Left = 0
        Top = 0
        Width = 921
        Height = 220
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
        PopupMenu = PopupMenu1
        TabOrder = 0
        Visible = False
        ColWidths = (
          45
          45)
        RowHeights = (
          16
          16)
      end
      object sbTotais: TStatusBar
        Left = 0
        Top = 226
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
  end
  object dsSetores: TDataSource
    Left = 744
    Top = 56
  end
  object PopupMenu1: TPopupMenu
    Left = 312
    Top = 335
    object CopiaDados1: TMenuItem
      Caption = '&Copia Dados'
      ShortCut = 16451
      OnClick = CopiaDados1Click
    end
  end
end
