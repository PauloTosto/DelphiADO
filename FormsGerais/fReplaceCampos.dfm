object FrmReplaceCampos: TFrmReplaceCampos
  Left = 0
  Top = 0
  BorderIcons = []
  BorderStyle = bsNone
  ClientHeight = 134
  ClientWidth = 392
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  GlassFrame.Left = 5
  GlassFrame.Top = 5
  GlassFrame.Right = 5
  GlassFrame.Bottom = 5
  GlassFrame.SheetOfGlass = True
  OldCreateOrder = False
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnShow = FormShow
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 392
    Height = 134
    Align = alClient
    BorderWidth = 5
    BorderStyle = bsSingle
    TabOrder = 0
    ExplicitLeft = 1
    ExplicitTop = 2
    ExplicitWidth = 389
    ExplicitHeight = 127
    object Label1: TLabel
      Left = 14
      Top = 8
      Width = 70
      Height = 13
      Caption = 'Busca e Troca '
    end
    object Label2: TLabel
      Left = 15
      Top = 38
      Width = 39
      Height = 13
      Caption = 'Buscar :'
    end
    object Label3: TLabel
      Left = 14
      Top = 66
      Width = 68
      Height = 14
      Caption = 'Substituir Por:'
    end
    object lbCampo: TLabel
      Left = 153
      Top = 8
      Width = 3
      Height = 13
    end
    object btnCancel: TButton
      Left = 224
      Top = 99
      Width = 82
      Height = 21
      Caption = '&Cancel'
      ModalResult = 2
      TabOrder = 0
    end
    object btnOk: TButton
      Left = 120
      Top = 99
      Width = 82
      Height = 21
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 1
    end
    object mePARA: TMaskEdit
      Left = 85
      Top = 59
      Width = 269
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 2
    end
    object meDE: TMaskEdit
      Left = 85
      Top = 30
      Width = 268
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
    end
  end
end
