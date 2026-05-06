object FrmRelDeposito_old: TFrmRelDeposito_old
  Left = 50
  Top = 76
  Caption = 'Relat'#243'rio Items por Dep'#243'sito'
  ClientHeight = 426
  ClientWidth = 818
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
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 818
    Height = 105
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 617
      Top = 11
      Width = 179
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 69
      Top = -1
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object Label2: TLabel
      Left = 197
      Top = 1
      Width = 60
      Height = 13
      Caption = 'Item Material'
    end
    object Label5: TLabel
      Left = 14
      Top = 38
      Width = 43
      Height = 13
      Caption = 'Armazem'
    end
    object sbTeste: TSpeedButton
      Left = 617
      Top = 35
      Width = 179
      Height = 22
      Caption = '&Imprime Geral'
      Enabled = False
      OnClick = sbTesteClick
    end
    object sbImpDetalhe: TSpeedButton
      Left = 617
      Top = 59
      Width = 179
      Height = 22
      Caption = '&Imprime Mestre/Detalhe'
      OnClick = sbImpDetalheClick
    end
    object dtData1: TDateTimePicker
      Left = 9
      Top = 13
      Width = 83
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 99
      Top = 13
      Width = 81
      Height = 21
      Date = 36727.385041666700000000
      Time = 36727.385041666700000000
      TabOrder = 1
    end
    object CbItens: TComboBox
      Left = 187
      Top = 15
      Width = 232
      Height = 21
      TabOrder = 2
    end
    object cbDeposito: TComboBox
      Left = 9
      Top = 50
      Width = 257
      Height = 21
      TabOrder = 3
    end
    object GroupBox1: TGroupBox
      Left = 427
      Top = 11
      Width = 184
      Height = 41
      Caption = 'Ordem'
      TabOrder = 4
      object rbAlfa: TRadioButton
        Left = 11
        Top = 17
        Width = 71
        Height = 17
        Caption = 'Alfabetica'
        TabOrder = 0
      end
      object RBCodigo: TRadioButton
        Left = 99
        Top = 16
        Width = 77
        Height = 17
        Caption = 'C'#243'digo'
        Checked = True
        TabOrder = 1
        TabStop = True
      end
    end
    object btnAtual: TButton
      Left = 393
      Top = 64
      Width = 170
      Height = 25
      Caption = 'Atualize Sdos Estoque'
      TabOrder = 5
      OnClick = btnAtualClick
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 105
    Width = 818
    Height = 328
    ActivePage = TabSheet1
    Align = alTop
    TabOrder = 1
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = '&Geral'
      object sbTotais: TStatusBar
        Left = 11
        Top = 259
        Width = 50
        Height = 26
        Align = alNone
        Panels = <
          item
            Width = 60
          end>
        Visible = False
      end
      object sgCompara: TStringGrid
        Left = 7
        Top = 14
        Width = 348
        Height = 231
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
        TabOrder = 1
        Visible = False
        RowHeights = (
          16
          16)
      end
    end
    object TabSheet2: TTabSheet
      Caption = '&Detalhe'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object sbCabMeses: TStatusBar
        Left = 8
        Top = 2
        Width = 97
        Height = 26
        Align = alNone
        Panels = <
          item
            Bevel = pbRaised
            Width = 50
          end
          item
            Bevel = pbRaised
            Width = 50
          end>
        Visible = False
      end
      object SGMeses: TStringGrid
        Left = 7
        Top = 29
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
        TabOrder = 1
        Visible = False
        RowHeights = (
          16
          16)
      end
      object sbTotMeses: TStatusBar
        Left = 8
        Top = 186
        Width = 49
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
  object dsItens: TDataSource
    Left = 328
    Top = 48
  end
end
