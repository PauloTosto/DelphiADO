object frmFiltroVendas: TfrmFiltroVendas
  Left = 162
  Top = 91
  Caption = 'Lotes Produto'
  ClientHeight = 528
  ClientWidth = 821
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
    Left = -14
    Top = -5
    Width = 809
    Height = 114
    TabOrder = 0
    object sbSaida: TSpeedButton
      Left = 337
      Top = 22
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 337
      Top = 56
      Width = 127
      Height = 21
      Caption = 'C&onsulta'
      OnClick = sbConsultaClick
    end
    object Label1: TLabel
      Left = 41
      Top = 6
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object Label3: TLabel
      Left = 41
      Top = 83
      Width = 25
      Height = 13
      Caption = 'Safra'
    end
    object Label2: TLabel
      Left = 21
      Top = 56
      Width = 60
      Height = 13
      Caption = 'Data Venda:'
    end
    object CbProdutos: TComboBox
      Left = 41
      Top = 22
      Width = 174
      Height = 21
      TabOrder = 0
    end
    object CbSafra: TComboBox
      Left = 87
      Top = 76
      Width = 66
      Height = 21
      TabOrder = 1
    end
    object medDataDe: TMaskEdit
      Left = 87
      Top = 49
      Width = 75
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 2
      Text = '  /  /    '
    end
    object medDataAte: TMaskEdit
      Left = 168
      Top = 49
      Width = 71
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 3
      Text = '  /  /    '
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 115
    Width = 821
    Height = 413
    ActivePage = TabSheet1
    Align = alBottom
    MultiLine = True
    ScrollOpposite = True
    TabOrder = 1
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = 'Ordens de &Venda'
      DesignSize = (
        813
        385)
      object sbTotais: TStatusBar
        Left = 11
        Top = 355
        Width = 50
        Height = 26
        Align = alNone
        Panels = <
          item
            Width = 60
          end>
        Visible = False
      end
      object SBCabecalho: TStatusBar
        Left = 8
        Top = 2
        Width = 101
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
      object sgCompara: TStringGrid
        Left = 0
        Top = 34
        Width = 791
        Height = 314
        Anchors = [akLeft, akTop, akRight, akBottom]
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
        TabOrder = 2
        Visible = False
        ColWidths = (
          45
          45)
        RowHeights = (
          16
          16)
      end
    end
    object TabSaida: TTabSheet
      Caption = '&N.F.Saidas'
      ImageIndex = 1
      object sbItensSai: TStatusBar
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
      object SGItensSai: TStringGrid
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
        ColWidths = (
          45
          45)
        RowHeights = (
          16
          16)
      end
      object sbTotItensSai: TStatusBar
        Left = 8
        Top = 343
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
    object tabEntrada: TTabSheet
      Caption = 'N.F.&Entrada'
      ImageIndex = 2
      object sbItensEnt: TStatusBar
        Left = 8
        Top = -1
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
      object sgItensEnt: TStringGrid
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
        ColWidths = (
          45
          45)
        RowHeights = (
          16
          16)
      end
      object sbTotItensEnt: TStatusBar
        Left = 6
        Top = 349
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
  object QrContratos: TADODataSet
    Parameters = <>
    Left = 584
    Top = 48
  end
  object QrEntFiscal: TADODataSet
    Parameters = <>
    Left = 536
    Top = 40
  end
  object QrSaiFiscal: TADODataSet
    Parameters = <>
    Left = 472
    Top = 32
  end
  object qrSaldo: TADODataSet
    Parameters = <>
    Left = 432
    Top = 56
  end
  object qrSaidaFiscal: TADODataSet
    Parameters = <>
    Left = 680
    Top = 40
  end
end
