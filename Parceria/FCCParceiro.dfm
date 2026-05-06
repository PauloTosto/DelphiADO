object frmCCPArceiro: TfrmCCPArceiro
  Left = 25
  Top = 69
  Caption = 'Conta Corrente Parceiros'
  ClientHeight = 436
  ClientWidth = 953
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 961
    Height = 81
    TabOrder = 0
    object Label5: TLabel
      Left = 266
      Top = 12
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label6: TLabel
      Left = 434
      Top = 12
      Width = 31
      Height = 13
      Caption = 'Centro'
    end
    object sbBotaoOk: TSpeedButton
      Left = 598
      Top = 12
      Width = 183
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label4: TLabel
      Left = 39
      Top = 12
      Width = 25
      Height = 13
      Caption = 'Inicio'
    end
    object Label8: TLabel
      Left = 154
      Top = 12
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object sbImp: TSpeedButton
      Left = 790
      Top = 28
      Width = 110
      Height = 22
      Caption = '&Resultado'
      Visible = False
      OnClick = sbImpClick
    end
    object SpeedButton1: TSpeedButton
      Left = 599
      Top = 39
      Width = 183
      Height = 22
      Caption = '&Imprime'
      OnClick = SpeedButton1Click
    end
    object Label1: TLabel
      Left = 211
      Top = 55
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object cbSetores: TComboBox
      Left = 251
      Top = 27
      Width = 162
      Height = 21
      TabOrder = 2
      OnChange = cbSetoresChange
      OnEnter = cbSetoresEnter
    end
    object cbCentro: TComboBox
      Left = 425
      Top = 27
      Width = 156
      Height = 21
      TabOrder = 3
      OnEnter = cbCentroEnter
    end
    object dtData2: TDateTimePicker
      Left = 149
      Top = 27
      Width = 81
      Height = 21
      Date = 36727.999988425900000000
      Time = 36727.999988425900000000
      TabOrder = 1
    end
    object dtData1: TDateTimePicker
      Left = 35
      Top = 27
      Width = 83
      Height = 21
      Date = 36727.000000000000000000
      Time = 36727.000000000000000000
      TabOrder = 0
    end
    object cbProduto: TComboBox
      Left = 251
      Top = 53
      Width = 162
      Height = 21
      TabOrder = 4
      OnChange = cbSetoresChange
      OnEnter = cbSetoresEnter
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 81
    Width = 961
    Height = 360
    TabOrder = 1
    object PageControl1: TPageControl
      Left = 1
      Top = 1
      Width = 959
      Height = 358
      ActivePage = tsParc
      Align = alClient
      TabOrder = 0
      object tsParc: TTabSheet
        Caption = '&Geral'
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object sgParceiro: TStringGrid
          Left = 3
          Top = 26
          Width = 568
          Height = 217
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
          OnEnter = sgParceiroEnter
          OnExit = sgParceiroExit
          OnSelectCell = sgParceiroSelectCell
          RowHeights = (
            16
            16)
        end
        object sbTotais: TStatusBar
          Left = 1
          Top = 246
          Width = 504
          Height = 26
          Align = alNone
          Panels = <
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end
            item
              Width = 60
            end>
        end
        object SBCabecalho: TStatusBar
          Left = 3
          Top = -2
          Width = 100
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
        end
      end
      object tsDetalhe: TTabSheet
        Caption = '&Detalhe'
        ImageIndex = 1
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object Label2: TLabel
          Left = 22
          Top = 38
          Width = 71
          Height = 13
          Caption = 'Conta Produto '
        end
        object Label3: TLabel
          Left = 19
          Top = 191
          Width = 74
          Height = 13
          Caption = 'Conta Corrente '
        end
        object sgProd: TStringGrid
          Left = 101
          Top = 14
          Width = 415
          Height = 114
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
          RowHeights = (
            16
            16)
        end
        object sgDinheiro: TStringGrid
          Left = 100
          Top = 168
          Width = 416
          Height = 134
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
          RowHeights = (
            16
            16)
        end
      end
      object tsResumo: TTabSheet
        Caption = '&Resumo'
        ImageIndex = 2
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object Label9: TLabel
          Left = 22
          Top = 214
          Width = 39
          Height = 13
          Caption = 'Resumo'
        end
        object Label7: TLabel
          Left = 13
          Top = 48
          Width = 82
          Height = 13
          Caption = 'Conta Resultado '
        end
        object SgResumo: TStringGrid
          Left = 101
          Top = 183
          Width = 409
          Height = 116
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
          RowHeights = (
            16
            16)
        end
        object sgResult: TStringGrid
          Left = 99
          Top = 25
          Width = 411
          Height = 112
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
          RowHeights = (
            16
            16)
        end
      end
    end
  end
  object QrRECParc: TADODataSet
    Parameters = <>
    Left = 448
    Top = 65527
  end
  object qrProducao: TADODataSet
    Parameters = <>
    Left = 520
    Top = 48
  end
  object QrFecha: TADODataSet
    Parameters = <>
    Left = 352
    Top = 65529
  end
  object qrSdoProd: TADODataSet
    Parameters = <>
    Left = 408
    Top = 56
  end
  object qrSdoFecha: TADODataSet
    Parameters = <>
    Left = 384
    Top = 65528
  end
  object qrSdoRECPARC: TADODataSet
    Parameters = <>
    Left = 488
    Top = 65527
  end
  object qrSdoCCPARC: TADODataSet
    Parameters = <>
    Left = 496
    Top = 55
  end
  object QrCCPARC: TADODataSet
    Parameters = <>
    Left = 557
    Top = 65531
  end
  object qrParc: TADODataSet
    Parameters = <>
    Left = 557
    Top = 51
  end
  object DsMestre: TDataSource
    DataSet = qrParc
    Left = 216
    Top = 65525
  end
  object qrSetor: TADODataSet
    Parameters = <>
    Left = 336
    Top = 56
  end
  object QrTotContVend: TADODataSet
    Parameters = <>
    Left = 128
    Top = 32
  end
  object QrContratos: TADODataSet
    Parameters = <>
    Left = 176
    Top = 40
  end
  object qrPassadoFecha: TADODataSet
    Parameters = <>
    Left = 824
    Top = 16
  end
  object qrPassadoProd: TADODataSet
    Parameters = <>
    Left = 808
    Top = 32
  end
end
