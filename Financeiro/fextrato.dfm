object FrmExtrato: TFrmExtrato
  Left = 13
  Top = 109
  Caption = 'Extratos'
  ClientHeight = 340
  ClientWidth = 771
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  Menu = MainMenu1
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
    Width = 771
    Height = 289
    Align = alTop
    TabOrder = 0
    ExplicitWidth = 779
    object lbBanco: TLabel
      Left = 24
      Top = 10
      Width = 36
      Height = 13
      Caption = 'Bancos'
    end
    object LbPeriodo: TLabel
      Left = 269
      Top = 9
      Width = 48
      Height = 13
      Caption = 'LbPeriodo'
    end
    object sgExtrato: TStringGrid
      Left = 0
      Top = 30
      Width = 774
      Height = 237
      ColCount = 2
      DefaultColWidth = 45
      DefaultRowHeight = 16
      RowCount = 2
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'Arial'
      Font.Style = []
      Options = [goFixedVertLine, goFixedHorzLine, goVertLine, goHorzLine, goRangeSelect, goRowSelect]
      ParentFont = False
      TabOrder = 0
      RowHeights = (
        16
        16)
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 299
    Width = 771
    Height = 41
    Align = alBottom
    TabOrder = 1
    ExplicitTop = 291
    ExplicitWidth = 779
  end
  object MainMenu1: TMainMenu
    Left = 256
    Top = 303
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
    Left = 432
    Top = 280
  end
end
