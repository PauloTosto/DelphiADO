object FrmFinAprop: TFrmFinAprop
  Left = 9
  Top = 117
  Caption = 'Apropria'#231#245'es do Financeiro'
  ClientHeight = 263
  ClientWidth = 795
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  KeyPreview = True
  Menu = MainMenu1
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 795
    Height = 250
    Align = alTop
    TabOrder = 0
    ExplicitWidth = 803
    object LbPeriodo: TLabel
      Left = 269
      Top = 9
      Width = 48
      Height = 13
      Caption = 'LbPeriodo'
    end
    object sgFinAprop: TStringGrid
      Left = 0
      Top = 30
      Width = 793
      Height = 203
      ColCount = 2
      DefaultColWidth = 45
      DefaultRowHeight = 16
      RowCount = 2
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'Arial'
      Font.Style = []
      Options = [goFixedVertLine, goFixedHorzLine, goVertLine, goHorzLine, goRangeSelect, goDrawFocusSelected]
      ParentFont = False
      TabOrder = 0
      RowHeights = (
        16
        16)
    end
  end
  object MainMenu1: TMainMenu
    Left = 280
    Top = 159
    object Ferramentas1: TMenuItem
      Caption = '&Ferramentas'
      object Reconstrua1: TMenuItem
        Caption = '&Reconstrua'
        OnClick = Reconstrua1Click
      end
      object ImprimeExtrato1: TMenuItem
        Caption = 'Imprime &Extrato'
        OnClick = ImprimeExtrato1Click
      end
      object ExportapExcel1: TMenuItem
        Caption = '&E&xporta p/ Excel'
        OnClick = ExportapExcel1Click
      end
      object Sair1: TMenuItem
        Caption = '&Sair'
        OnClick = Sair1Click
      end
    end
  end
  object OpenDialog1: TOpenDialog
    Left = 472
    Top = 176
  end
end
