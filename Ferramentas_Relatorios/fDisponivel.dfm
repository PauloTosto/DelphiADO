object FrmDisponivel: TFrmDisponivel
  Left = 159
  Top = 110
  Caption = 'Disponibilidade Produ'#231#227'o Agr'#237'cola'
  ClientHeight = 353
  ClientWidth = 742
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
    Width = 735
    Height = 73
    TabOrder = 0
    object Label4: TLabel
      Left = 17
      Top = 12
      Width = 25
      Height = 13
      Caption = 'Inicio'
    end
    object Label8: TLabel
      Left = 108
      Top = 12
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object sbBotaoOk: TSpeedButton
      Left = 496
      Top = 27
      Width = 183
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 200
      Top = 12
      Width = 40
      Height = 13
      Caption = 'Produto:'
    end
    object dtData1: TDateTimePicker
      Left = 13
      Top = 27
      Width = 83
      Height = 21
      Date = 0.385446527798194000
      Time = 0.385446527798194000
      TabOrder = 0
      OnChange = dtData1Change
    end
    object dtData2: TDateTimePicker
      Left = 103
      Top = 27
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
      OnChange = dtData2Change
    end
    object CbProduto: TComboBox
      Left = 196
      Top = 27
      Width = 190
      Height = 21
      TabOrder = 2
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 73
    Width = 738
    Height = 272
    TabOrder = 1
    object PageControl1: TPageControl
      Left = 0
      Top = 6
      Width = 720
      Height = 270
      ActivePage = TabSheet4
      TabOrder = 0
      object TabSheet1: TTabSheet
        Caption = 'Balanco Fis'
        object sgBalancoFis: TStringGrid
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
          ColWidths = (
            45
            45)
          RowHeights = (
            16
            16)
        end
        object sbTotais: TStatusBar
          Left = 0
          Top = 216
          Width = 360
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
            end>
          Visible = False
        end
      end
      object TabSheet2: TTabSheet
        Caption = 'Controle Setores'
        ImageIndex = 1
        OnEnter = TabSheet2Enter
        object sgSetores: TStringGrid
          Left = 0
          Top = 5
          Width = 348
          Height = 201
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
        object sbTotSetores: TStatusBar
          Left = 0
          Top = 216
          Width = 365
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
            end>
          Visible = False
        end
      end
      object TabSheet3: TTabSheet
        Caption = 'Disponibilidade Parceria '
        ImageIndex = 2
        object sgParceiros: TStringGrid
          Left = 0
          Top = 25
          Width = 348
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
          ColWidths = (
            45
            45)
          RowHeights = (
            16
            16)
        end
        object sbTotalParc: TStatusBar
          Left = 0
          Top = 216
          Width = 300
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
            end>
          Visible = False
        end
      end
      object TabSheet4: TTabSheet
        Caption = 'Disponivel Empresa'
        ImageIndex = 3
        ExplicitLeft = 8
        object sgEmpresa: TStringGrid
          Left = 0
          Top = 25
          Width = 257
          Height = 163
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
        object sbTotEmpresa: TStatusBar
          Left = 0
          Top = 216
          Width = 360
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
            end>
          Visible = False
        end
      end
      object tsNovoDisponivel: TTabSheet
        Caption = 'Disponivel Empresa'
        ImageIndex = 4
        object ScrollBox1: TScrollBox
          Left = 0
          Top = 0
          Width = 712
          Height = 242
          Align = alClient
          TabOrder = 0
          object DBGNovoDisp: TDBGrid
            Left = 0
            Top = 0
            Width = 708
            Height = 201
            Align = alTop
            TabOrder = 0
            TitleFont.Charset = DEFAULT_CHARSET
            TitleFont.Color = clWindowText
            TitleFont.Height = -11
            TitleFont.Name = 'MS Sans Serif'
            TitleFont.Style = []
          end
          object sbNovoDisp: TStatusBar
            Left = 0
            Top = 216
            Width = 60
            Height = 19
            Align = alNone
            Panels = <>
          end
        end
      end
    end
  end
  object dsNovoDisp: TDataSource
    Left = 437
    Top = 274
  end
end
