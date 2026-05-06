object frmVendasParceiro: TfrmVendasParceiro
  Left = 16
  Top = 114
  ActiveControl = EditePreco
  Caption = 'Vendas Parceiros'
  ClientHeight = 459
  ClientWidth = 953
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
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 953
    Height = 81
    Align = alTop
    TabOrder = 0
    object Label5: TLabel
      Left = 324
      Top = 3
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label6: TLabel
      Left = 492
      Top = 3
      Width = 31
      Height = 13
      Caption = 'Centro'
    end
    object sbBotaoOk: TSpeedButton
      Left = 648
      Top = 12
      Width = 183
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label4: TLabel
      Left = 24
      Top = 3
      Width = 25
      Height = 13
      Caption = 'Inicio'
    end
    object Label8: TLabel
      Left = 121
      Top = 3
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object sbVendas: TSpeedButton
      Left = 840
      Top = 28
      Width = 110
      Height = 22
      Caption = '&Vendas'
      Enabled = False
      OnClick = sbVendasClick
    end
    object SpeedButton1: TSpeedButton
      Left = 649
      Top = 39
      Width = 183
      Height = 22
      Caption = '&Imprime'
      OnClick = SpeedButton1Click
    end
    object Label1: TLabel
      Left = 22
      Top = 40
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object Label7: TLabel
      Left = 212
      Top = 40
      Width = 31
      Height = 13
      Caption = '&Pre'#231'o:'
      FocusControl = EditePreco
    end
    object Label9: TLabel
      Left = 484
      Top = 40
      Width = 28
      Height = 13
      Caption = 'Sa&fra:'
      FocusControl = EditeSafra
    end
    object Label10: TLabel
      Left = 536
      Top = 40
      Width = 43
      Height = 13
      Caption = 'Con&trato:'
      FocusControl = EditeContrato
    end
    object Label11: TLabel
      Left = 308
      Top = 42
      Width = 54
      Height = 13
      Caption = 'C&omprador:'
      FocusControl = CbFirma
    end
    object Label3: TLabel
      Left = 218
      Top = 3
      Width = 51
      Height = 13
      Caption = 'Dta Venda'
    end
    object cbSetores: TComboBox
      Left = 309
      Top = 18
      Width = 162
      Height = 21
      TabOrder = 3
      OnChange = cbSetoresChange
      OnEnter = cbSetoresEnter
    end
    object cbCentro: TComboBox
      Left = 483
      Top = 18
      Width = 156
      Height = 21
      TabOrder = 4
      OnEnter = cbCentroEnter
    end
    object dtData2: TDateTimePicker
      Left = 121
      Top = 18
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object dtData1: TDateTimePicker
      Left = 20
      Top = 18
      Width = 89
      Height = 21
      Date = 36727.385446527800000000
      Time = 36727.385446527800000000
      TabOrder = 0
    end
    object cbProduto: TComboBox
      Left = 24
      Top = 57
      Width = 174
      Height = 21
      TabOrder = 5
    end
    object EditePreco: TEditNum
      Left = 208
      Top = 57
      Width = 87
      Height = 21
      Decimal = 4
      Format = ffFixed
      TabOrder = 6
    end
    object EditeContrato: TMaskEdit
      Left = 537
      Top = 57
      Width = 45
      Height = 21
      EditMask = '!999;1; '
      MaxLength = 3
      TabOrder = 9
      Text = '   '
      OnEnter = EditeContratoEnter
    end
    object EditeSafra: TMaskEdit
      Left = 482
      Top = 57
      Width = 45
      Height = 21
      EditMask = '!9999;1; '
      MaxLength = 4
      TabOrder = 8
      Text = '    '
    end
    object CbFirma: TComboBox
      Left = 307
      Top = 57
      Width = 162
      Height = 21
      TabOrder = 7
      OnChange = CbFirmaChange
    end
    object dtData3: TDateTimePicker
      Left = 212
      Top = 17
      Width = 84
      Height = 21
      Date = 37385.385707175900000000
      Time = 37385.385707175900000000
      TabOrder = 2
      OnChange = dtData3Change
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
        object lbVendas: TLabel
          Left = 784
          Top = 28
          Width = 63
          Height = 13
          Caption = '&Edite Vendas'
          FocusControl = EditEvENDAS
          Visible = False
        end
        object sbTotais: TStatusBar
          Left = 1
          Top = 246
          Width = 252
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
            end>
        end
        object SBCabecalho: TStatusBar
          Left = 3
          Top = -2
          Width = 50
          Height = 26
          Align = alNone
          Panels = <
            item
              Bevel = pbRaised
              Width = 50
            end>
        end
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
          TabOrder = 2
          OnEnter = sgParceiroEnter
          OnExit = sgParceiroExit
          OnSelectCell = sgParceiroSelectCell
          RowHeights = (
            16
            16)
        end
        object EditEvENDAS: TEditNum
          Left = 781
          Top = 45
          Width = 76
          Height = 21
          TabStop = False
          Decimal = 2
          Format = ffFixed
          TabOrder = 3
          Visible = False
          OnExit = EditEvENDASExit
        end
      end
    end
  end
  object QrRECParc: TADODataSet
    Parameters = <>
    Left = 647
    Top = 231
  end
  object qrProducao: TADODataSet
    Parameters = <>
    Left = 791
    Top = 232
  end
  object QrFecha: TADODataSet
    Parameters = <>
    Left = 639
    Top = 129
  end
  object qrSdoProd: TADODataSet
    Parameters = <>
    Left = 711
    Top = 79
  end
  object qrSdoFecha: TADODataSet
    Parameters = <>
    Left = 631
    Top = 57
  end
  object qrSdoRECPARC: TADODataSet
    Parameters = <>
    Left = 791
    Top = 79
  end
  object qrSdoCCPARC: TADODataSet
    Parameters = <>
    Left = 775
    Top = 23
  end
  object QrCCPARC: TADODataSet
    Parameters = <>
    Left = 860
    Top = 3
  end
  object qrParc: TADODataSet
    Parameters = <>
    Left = 724
    Top = 195
  end
  object DsMestre: TDataSource
    DataSet = qrParc
    Left = 888
    Top = 93
  end
  object QrTotContVend: TADODataSet
    Parameters = <>
    Left = 80
    Top = 56
  end
  object QrContratos: TADODataSet
    Parameters = <>
    Left = 176
    Top = 56
  end
  object qrPassadoFecha: TADODataSet
    Parameters = <>
    Left = 480
    Top = 65535
  end
  object qrPassadoProd: TADODataSet
    Parameters = <>
    Left = 559
    Top = 87
  end
  object QRPesqContrato: TADODataSet
    Parameters = <>
    Left = 479
    Top = 88
  end
end
