object FrmMediaVendas: TFrmMediaVendas
  Left = 162
  Top = 91
  Caption = 'Pre'#231'os Medio de Venda'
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
    Top = 0
    Width = 828
    Height = 114
    TabOrder = 0
    object sbSaida: TSpeedButton
      Left = 651
      Top = 21
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 655
      Top = 62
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
      Left = 242
      Top = 60
      Width = 25
      Height = 13
      Caption = 'Safra'
      Visible = False
    end
    object Label2: TLabel
      Left = 249
      Top = 6
      Width = 64
      Height = 13
      Caption = 'Tipo Produto:'
    end
    object Label4: TLabel
      Left = 330
      Top = 52
      Width = 44
      Height = 13
      Caption = 'Empresa:'
    end
    object Label5: TLabel
      Left = 435
      Top = 5
      Width = 29
      Height = 13
      Caption = 'Selos:'
    end
    object CbProdutos: TComboBox
      Left = 40
      Top = 21
      Width = 174
      Height = 21
      TabOrder = 0
    end
    object CbSafra: TComboBox
      Left = 241
      Top = 74
      Width = 66
      Height = 21
      TabOrder = 1
      Visible = False
    end
    object dtData1: TDateTimePicker
      Left = 38
      Top = 65
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 2
    end
    object dtData2: TDateTimePicker
      Left = 132
      Top = 65
      Width = 81
      Height = 21
      Date = 36727.000000000000000000
      Time = 36727.000000000000000000
      TabOrder = 3
    end
    object cbtipoproduto: TComboBox
      Left = 248
      Top = 21
      Width = 174
      Height = 21
      TabOrder = 4
    end
    object cbEmpresa: TComboBox
      Left = 329
      Top = 65
      Width = 174
      Height = 21
      TabOrder = 5
    end
    object cbcertif: TComboBox
      Left = 434
      Top = 21
      Width = 174
      Height = 21
      TabOrder = 6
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
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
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
        Top = 32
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
        RowHeights = (
          16
          16)
      end
    end
    object TabSaida: TTabSheet
      Caption = '&N.F.Saidas'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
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
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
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
