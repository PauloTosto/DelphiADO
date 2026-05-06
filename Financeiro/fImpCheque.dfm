object FrmImpCheque: TFrmImpCheque
  Left = 35
  Top = 102
  Caption = 'Cheques e Recibos'
  ClientHeight = 362
  ClientWidth = 726
  Color = clBtnFace
  ParentFont = True
  FormStyle = fsMDIChild
  Menu = MainMenu1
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
    Top = 14
    Width = 726
    Height = 289
    TabOrder = 0
    object tlbLitSaldo: TLabel
      Left = 15
      Top = 260
      Width = 47
      Height = 13
      Caption = 'T O T A L'
      Color = clBtnFace
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clMenuText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object tlbSdo: TLabel
      Left = 121
      Top = 260
      Width = 3
      Height = 13
      Color = clBlue
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clMenuText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object sgCheque: TStringGrid
      Left = 0
      Top = 31
      Width = 726
      Height = 222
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
      OnDrawCell = sgChequeDrawCell
      RowHeights = (
        16
        16)
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 321
    Width = 726
    Height = 41
    Align = alBottom
    TabOrder = 1
    object BitBtn1: TBitBtn
      Left = 32
      Top = 8
      Width = 99
      Height = 24
      Caption = '&ImprimeCheque'
      TabOrder = 0
      OnClick = BitBtn1Click
    end
    object BitBtn2: TBitBtn
      Left = 148
      Top = 8
      Width = 99
      Height = 24
      Caption = '&Imprime &Recibos'
      TabOrder = 1
      OnClick = ImprimeRecibo1Click
    end
  end
  object MainMenu1: TMainMenu
    Left = 176
    Top = 167
    object Ferramentas1: TMenuItem
      Caption = '&Ferramentas'
      object ImprimeCheque1: TMenuItem
        Caption = 'Imprime &Cheque'
        OnClick = BitBtn1Click
      end
      object ImprimeRecibo1: TMenuItem
        Caption = 'Imprime &Recibo'
        OnClick = ImprimeRecibo1Click
      end
      object GraveNCheques1: TMenuItem
        Caption = '&Grave N.Cheques'
        OnClick = Grave1Click
      end
      object LibereNCheque1: TMenuItem
        Caption = '&Libere N.Cheque'
        OnClick = LibereNCheque1Click
      end
      object EditaCPF1: TMenuItem
        Caption = '&Edita C.P.F.'
        Enabled = False
      end
      object Sair1: TMenuItem
        Caption = '&Sair'
        OnClick = Sair1Click
      end
    end
  end
end
