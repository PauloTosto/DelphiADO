object frmCustoParc: TfrmCustoParc
  Left = 155
  Top = 81
  ClientHeight = 406
  ClientWidth = 495
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnActivate = FormActivate
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  OnDeactivate = FormDeactivate
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 495
    Height = 29
    Align = alTop
    TabOrder = 0
  end
  object Panel2: TPanel
    Left = 0
    Top = 29
    Width = 495
    Height = 188
    Align = alTop
    Color = clMenu
    TabOrder = 1
    object Label3: TLabel
      Left = 426
      Top = 138
      Width = 72
      Height = 13
      Caption = 'Total Entradas:'
    end
    object Label1: TLabel
      Left = 14
      Top = 4
      Width = 76
      Height = 13
      Caption = 'C R E D I T O S'
      Color = clBlue
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object tlbEntrada: TLabel
      Left = 108
      Top = 5
      Width = 3
      Height = 13
      Color = clBlue
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object DBGrid1: TDBGrid
      Left = 8
      Top = 21
      Width = 670
      Height = 136
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgRowSelect, dgCancelOnExit]
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      OnKeyDown = DBGrid1KeyDown
      OnKeyPress = DBGrid1KeyPress
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 207
    Width = 495
    Height = 165
    Align = alBottom
    Color = clMenu
    TabOrder = 2
    object Label2: TLabel
      Left = 15
      Top = 4
      Width = 65
      Height = 13
      Caption = 'D E B I T O S'
      Color = clRed
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object tlbSaida: TLabel
      Left = 118
      Top = 5
      Width = 3
      Height = 13
      Color = clRed
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object DBGrid2: TDBGrid
      Left = 8
      Top = 24
      Width = 668
      Height = 126
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgRowSelect, dgCancelOnExit]
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      OnKeyDown = DBGrid2KeyDown
      OnKeyPress = DBGrid2KeyPress
    end
  end
  object Panel4: TPanel
    Left = 0
    Top = 372
    Width = 495
    Height = 34
    Align = alBottom
    TabOrder = 3
    object tlbLitSaldo: TLabel
      Left = 15
      Top = 4
      Width = 48
      Height = 13
      Caption = 'S A L D O'
      Color = clRed
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
    object tlbSdo: TLabel
      Left = 118
      Top = 5
      Width = 3
      Height = 13
      Color = clRed
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindow
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentColor = False
      ParentFont = False
    end
  end
  object dsEntradas: TDataSource
    Left = 184
    Top = 57
  end
  object dsSaidas: TDataSource
    Left = 216
    Top = 227
  end
end
