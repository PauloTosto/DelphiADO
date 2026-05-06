object F_CompQuadras: TF_CompQuadras
  Left = 80
  Top = 139
  Caption = 'Producao por Centro'
  ClientHeight = 487
  ClientWidth = 840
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
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 840
    Height = 105
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 640
      Top = 8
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
      Left = 260
      Top = 0
      Width = 37
      Height = 13
      Caption = 'Produto'
    end
    object Label3: TLabel
      Left = 460
      Top = 0
      Width = 40
      Height = 13
      Caption = 'Unidade'
    end
    object Label5: TLabel
      Left = 14
      Top = 38
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label6: TLabel
      Left = 182
      Top = 37
      Width = 31
      Height = 13
      Caption = 'Centro'
    end
    object sbTeste: TSpeedButton
      Left = 640
      Top = 32
      Width = 179
      Height = 22
      Caption = '&Imprime Geral'
      Enabled = False
      OnClick = sbTesteClick
    end
    object sbImpDetalhe: TSpeedButton
      Left = 640
      Top = 56
      Width = 179
      Height = 22
      Caption = '&Imprime Mestre/Detalhe'
      OnClick = sbImpDetalheClick
    end
    object spExcel: TSpeedButton
      Left = 640
      Top = 80
      Width = 179
      Height = 22
      Caption = '&Exporta Excel'
      OnClick = spExcelClick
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
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
    end
    object CbProduto: TComboBox
      Left = 258
      Top = 14
      Width = 190
      Height = 21
      TabOrder = 3
      OnChange = CbProdutoChange
    end
    object seAnos: TSpinEdit
      Left = 192
      Top = 13
      Width = 34
      Height = 22
      MaxValue = 10
      MinValue = 1
      TabOrder = 2
      Value = 1
      OnChange = seAnosChange
    end
    object cbUnidade: TComboBox
      Left = 456
      Top = 14
      Width = 105
      Height = 21
      TabOrder = 4
      OnChange = cbUnidadeChange
      Items.Strings = (
        'KILOS'
        'ARROBAS')
    end
    object cbSetores: TComboBox
      Left = 5
      Top = 50
      Width = 162
      Height = 21
      TabOrder = 5
      OnEnter = cbSetoresEnter
    end
    object cbCentro: TComboBox
      Left = 179
      Top = 50
      Width = 195
      Height = 21
      TabOrder = 6
      OnEnter = cbCentroEnter
    end
    object GroupBox1: TGroupBox
      Left = 385
      Top = 43
      Width = 243
      Height = 41
      Caption = 'Tipo Relat'#243'rio'
      TabOrder = 7
      OnClick = GroupBox1Click
      object rbGlebas: TRadioButton
        Left = 80
        Top = 16
        Width = 71
        Height = 17
        Caption = 'Centros'
        TabOrder = 1
      end
      object RBQuadras: TRadioButton
        Left = 8
        Top = 16
        Width = 62
        Height = 17
        Caption = 'Quadras'
        TabOrder = 0
      end
      object rbSetores: TRadioButton
        Left = 160
        Top = 16
        Width = 71
        Height = 17
        Caption = 'Setores'
        Checked = True
        TabOrder = 2
        TabStop = True
      end
    end
  end
  object pagecontrol1: TPageControl
    Left = 0
    Top = 105
    Width = 840
    Height = 384
    ActivePage = TabSheet1
    Align = alTop
    TabOrder = 1
    OnChange = PageControl1Change
    object TabSheet1: TTabSheet
      Caption = '&Geral'
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox1: TScrollBox
        Left = 0
        Top = 0
        Width = 832
        Height = 356
        Align = alClient
        BevelInner = bvNone
        BevelOuter = bvNone
        BorderStyle = bsNone
        TabOrder = 0
        object SBCabecalho: TStatusBar
          Left = 8
          Top = 1
          Width = 97
          Height = 23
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
          Left = 6
          Top = 28
          Width = 257
          Height = 213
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
        object sbTotais: TStatusBar
          Left = 6
          Top = 264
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
    object TSDetalhe: TTabSheet
      Caption = '&Detalhe'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox2: TScrollBox
        Left = 0
        Top = 0
        Width = 832
        Height = 356
        Align = alClient
        BevelInner = bvNone
        BevelOuter = bvNone
        BorderStyle = bsNone
        TabOrder = 0
        object sbCabMeses: TStatusBar
          Left = 13
          Top = 0
          Width = 104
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
          Height = 151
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
        object sbTotMeses: TStatusBar
          Left = 0
          Top = 274
          Width = 49
          Height = 26
          Align = alNone
          Panels = <
            item
              Width = 60
            end>
          Visible = False
        end
        object sgMesesPeriodo: TStringGrid
          Left = 382
          Top = 30
          Width = 257
          Height = 151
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
          TabOrder = 3
          Visible = False
          ColWidths = (
            45
            45)
          RowHeights = (
            16
            16)
        end
      end
    end
    object TabSheet3: TTabSheet
      Caption = 'Gr'#225'&fico Compara'#231#227'o'
      ImageIndex = 2
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object Chart1: TChart
        Left = 56
        Top = 23
        Width = 505
        Height = 250
        BackWall.Brush.Style = bsClear
        Legend.LegendStyle = lsValues
        MarginLeft = 5
        MarginTop = 5
        Title.Text.Strings = (
          'Compara'#231#227'o Produtividade da '#193'rea com a M'#233'dia ')
        BottomAxis.EndPosition = 91.000000000000000000
        BottomAxis.PositionPercent = -3.000000000000000000
        Chart3DPercent = 30
        DepthAxis.ExactDateTime = False
        DepthAxis.Increment = 2.000000000000000000
        LeftAxis.LabelsMultiLine = True
        RightAxis.LabelsOnAxis = False
        RightAxis.EndPosition = 89.000000000000000000
        RightAxis.PositionPercent = 6.000000000000000000
        View3DOptions.Elevation = 343
        View3DOptions.Perspective = 25
        View3DOptions.Zoom = 105
        Zoom.Animated = True
        TabOrder = 0
        Visible = False
        DefaultCanvas = 'TGDIPlusCanvas'
        ColorPaletteIndex = 13
        object Series1: TBarSeries
          Marks.Style = smsValue
          Marks.Clip = True
          SeriesColor = clRed
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Bar'
          YValues.Order = loNone
        end
      end
    end
    object TabSheet4: TTabSheet
      Caption = 'Distribui'#231#227'o Produ'#231#227'o'
      ImageIndex = 3
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object sbTipo: TSpeedButton
        Left = 720
        Top = 28
        Width = 89
        Height = 22
        Caption = 'Num.Absolutos'
        OnClick = sbTipoClick
      end
      object sbMedia: TSpeedButton
        Left = 721
        Top = 55
        Width = 89
        Height = 22
        Caption = 'S/M'#233'dia'
        OnClick = sbMediaClick
      end
      object Chart2: TChart
        Left = 48
        Top = 6
        Width = 665
        Height = 283
        BackWall.Brush.Style = bsClear
        Legend.Shadow.HorizSize = 6
        Legend.Shadow.VertSize = 6
        Legend.TextStyle = ltsPlain
        Legend.TopPos = 0
        MarginBottom = 5
        MarginLeft = 5
        MarginTop = 0
        Title.Text.Strings = (
          'Distribui'#231#227'o % da Produ'#231#227'o no Per'#237'odo')
        Title.AdjustFrame = False
        BottomAxis.EndPosition = 91.000000000000000000
        BottomAxis.PositionPercent = -3.000000000000000000
        Chart3DPercent = 10
        DepthAxis.ExactDateTime = False
        DepthAxis.Increment = 2.000000000000000000
        LeftAxis.Axis.Visible = False
        LeftAxis.ExactDateTime = False
        LeftAxis.Increment = 5.000000000000000000
        LeftAxis.LabelsMultiLine = True
        LeftAxis.MinorTickLength = 6
        LeftAxis.Title.Caption = 'Produ'#231#227'o '
        LeftAxis.TitleSize = 11
        RightAxis.Automatic = False
        RightAxis.AutomaticMaximum = False
        RightAxis.AutomaticMinimum = False
        RightAxis.LabelsOnAxis = False
        RightAxis.Maximum = 12.000000000000000000
        RightAxis.EndPosition = 89.000000000000000000
        RightAxis.PositionPercent = 6.000000000000000000
        RightAxis.Title.Caption = 'Distribui'#231#227'o da Produ'#231#227'o no Periodo'
        View3DOptions.Elevation = 301
        View3DOptions.Perspective = 33
        View3DOptions.VertOffset = 2
        View3DOptions.Zoom = 105
        Zoom.Animated = True
        BevelOuter = bvNone
        TabOrder = 0
        Visible = False
        DefaultCanvas = 'TGDIPlusCanvas'
        ColorPaletteIndex = 13
        object Series2: TLineSeries
          SeriesColor = clRed
          Brush.BackColor = clDefault
          LinePen.Color = clRed
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
        object Series3: TLineSeries
          SeriesColor = clGreen
          Brush.BackColor = clDefault
          Pointer.Brush.Gradient.EndColor = clGreen
          Pointer.Gradient.EndColor = clGreen
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
          DataSources = (
            'Series1'
            'Series2')
          object TeeFunction1: TAddTeeFunction
            CalcByValue = False
          end
        end
        object Series4: TLineSeries
          SeriesColor = clYellow
          Brush.BackColor = clDefault
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
        object Series5: TLineSeries
          SeriesColor = clBlue
          Brush.BackColor = clDefault
          Pointer.Brush.Gradient.EndColor = clBlue
          Pointer.Gradient.EndColor = clBlue
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
        object Series6: TLineSeries
          SeriesColor = clWhite
          Brush.BackColor = clDefault
          Pointer.Brush.Gradient.EndColor = clWhite
          Pointer.Gradient.EndColor = clWhite
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
        object Series7: TLineSeries
          SeriesColor = clGray
          Brush.BackColor = clDefault
          Pointer.Brush.Gradient.EndColor = clGray
          Pointer.Gradient.EndColor = clGray
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psRectangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
        object Series8: TLineSeries
          SeriesColor = clFuchsia
          Brush.Style = bsVertical
          Brush.BackColor = clDefault
          InvertedStairs = True
          LineBrush = bsVertical
          Pointer.Brush.Gradient.EndColor = clFuchsia
          Pointer.Gradient.EndColor = clFuchsia
          Pointer.HorizSize = 2
          Pointer.InflateMargins = True
          Pointer.Style = psTriangle
          Pointer.VertSize = 2
          Pointer.Visible = True
          XValues.Name = 'X'
          XValues.Order = loAscending
          YValues.Name = 'Y'
          YValues.Order = loNone
        end
      end
    end
    object TabSheet5: TTabSheet
      Caption = '&Custos Periodos'
      ImageIndex = 4
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox3: TScrollBox
        Left = 0
        Top = 28
        Width = 808
        Height = 271
        BevelInner = bvLowered
        BevelOuter = bvRaised
        TabOrder = 0
        object sgCustos: TStringGrid
          Left = 0
          Top = 0
          Width = 804
          Height = 267
          Align = alClient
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
          ColWidths = (
            45
            45)
          RowHeights = (
            16
            16)
        end
      end
      object CabCustos: TStatusBar
        Left = 0
        Top = 0
        Width = 156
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
          end
          item
            Bevel = pbRaised
            Width = 50
          end>
        Visible = False
      end
    end
    object tsMensal: TTabSheet
      Caption = '&Detalhe'
      ImageIndex = 5
      TabVisible = False
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox4: TScrollBox
        Left = 0
        Top = 0
        Width = 832
        Height = 356
        Align = alClient
        BevelInner = bvNone
        BevelOuter = bvNone
        BorderStyle = bsNone
        TabOrder = 0
        object sbCaBMeses2: TStatusBar
          Left = 13
          Top = 0
          Width = 104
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
        object SGMeses2: TStringGrid
          Left = 7
          Top = 29
          Width = 257
          Height = 151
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
        object sbTotMeses2: TStatusBar
          Left = 0
          Top = 274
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
  end
  object QrGlebas: TADODataSet
    Parameters = <>
    Left = 464
    Top = 88
  end
  object QrAreas: TADODataSet
    Parameters = <>
    Left = 336
    Top = 56
  end
  object dsGlebas: TDataSource
    DataSet = QrGlebas
    Left = 384
    Top = 56
  end
  object QrProdMensal: TADODataSet
    Parameters = <>
    Left = 528
    Top = 80
  end
  object QrPLantio: TADODataSet
    Parameters = <>
    Left = 240
    Top = 80
  end
  object qrGlebasProdMensal: TADODataSet
    Parameters = <>
    Left = 296
    Top = 160
  end
  object QrSetoresProdMensal: TADODataSet
    Parameters = <>
    Left = 136
    Top = 72
  end
  object QueryCusto: TADODataSet
    Parameters = <>
    Left = 280
    Top = 72
  end
  object SaveDialog1: TSaveDialog
    Left = 508
    Top = 145
  end
  object QrProdMensal2: TADODataSet
    Parameters = <>
    Left = 608
    Top = 104
  end
end
