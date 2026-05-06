object frmInsParc: TfrmInsParc
  Left = 25
  Top = 69
  Caption = 'Uso de Insumos e Servi'#231'os pelas Parcerias'
  ClientHeight = 436
  ClientWidth = 680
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
    Width = 686
    Height = 81
    TabOrder = 0
    object Label5: TLabel
      Left = 222
      Top = 11
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label6: TLabel
      Left = 386
      Top = 11
      Width = 31
      Height = 13
      Caption = 'Centro'
    end
    object sbBotaoOk: TSpeedButton
      Left = 546
      Top = 12
      Width = 98
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label4: TLabel
      Left = 23
      Top = 12
      Width = 25
      Height = 13
      Caption = 'Inicio'
    end
    object Label8: TLabel
      Left = 117
      Top = 12
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object SpeedButton1: TSpeedButton
      Left = 547
      Top = 39
      Width = 98
      Height = 22
      Caption = '&Imprime'
      OnClick = SpeedButton1Click
    end
    object cbSetores: TComboBox
      Left = 207
      Top = 26
      Width = 162
      Height = 21
      TabOrder = 2
      OnChange = cbSetoresChange
      OnEnter = cbSetoresEnter
    end
    object cbCentro: TComboBox
      Left = 377
      Top = 26
      Width = 156
      Height = 21
      TabOrder = 3
      OnEnter = cbCentroEnter
    end
    object dtData2: TDateTimePicker
      Left = 112
      Top = 27
      Width = 81
      Height = 21
      Date = 36727.385041666700000000
      Time = 36727.385041666700000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object dtData1: TDateTimePicker
      Left = 19
      Top = 27
      Width = 83
      Height = 21
      Date = 36727.385446527800000000
      Time = 36727.385446527800000000
      TabOrder = 0
      OnChange = dtData2Change
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 81
    Width = 686
    Height = 360
    TabOrder = 1
    object PageControl1: TPageControl
      Left = 1
      Top = 1
      Width = 645
      Height = 358
      ActivePage = tsParc
      TabOrder = 0
      object tsParc: TTabSheet
        Caption = '&Geral'
        ExplicitLeft = 0
        ExplicitTop = 0
        ExplicitWidth = 0
        ExplicitHeight = 0
        object sgParceiro: TStringGrid
          Left = 13
          Top = 3
          Width = 568
          Height = 176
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
        object sgDinheiro: TStringGrid
          Left = 27
          Top = 204
          Width = 473
          Height = 118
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
  object DsMestre: TDataSource
    Left = 256
    Top = 5
  end
  object qrSetor: TADODataSet
    Parameters = <>
    Left = 336
    Top = 56
  end
  object qrParc: TADODataSet
    Parameters = <>
    Left = 557
    Top = 51
  end
  object QrCCPARC: TADODataSet
    Parameters = <>
    Left = 557
    Top = 65531
  end
end
