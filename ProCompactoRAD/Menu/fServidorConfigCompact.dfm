object FrmServidorCompact: TFrmServidorCompact
  Left = 50
  Top = 50
  BorderIcons = [biMinimize, biMaximize]
  Caption = 'Dados do Servidor'
  ClientHeight = 298
  ClientWidth = 442
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  KeyPreview = True
  OldCreateOrder = False
  Position = poDesigned
  OnActivate = FormActivate
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object pnApi: TPanel
    Left = 8
    Top = 251
    Width = 431
    Height = 47
    TabOrder = 0
    Visible = False
    object cbAPI: TCheckBox
      Left = 15
      Top = 5
      Width = 109
      Height = 17
      Caption = 'Use Api '
      TabOrder = 0
      Visible = False
    end
    object btnApi: TBitBtn
      Left = 172
      Top = 13
      Width = 97
      Height = 25
      Caption = 'Ok'
      Enabled = False
      TabOrder = 1
    end
    object Button4: TButton
      Left = 292
      Top = 16
      Width = 85
      Height = 25
      Caption = '&Cancele'
      ModalResult = 2
      TabOrder = 2
    end
  end
  object Panel3: TPanel
    Left = -4
    Top = 176
    Width = 438
    Height = 74
    BorderStyle = bsSingle
    Color = clInfoBk
    ParentBackground = False
    TabOrder = 1
    Visible = False
    object Label7: TLabel
      Left = 21
      Top = 17
      Width = 40
      Height = 13
      Caption = 'Usu'#225'rio:'
    end
    object Label8: TLabel
      Left = 20
      Top = 48
      Width = 34
      Height = 13
      Caption = 'Senha:'
    end
    object EdUsuario: TEdit
      Left = 77
      Top = 18
      Width = 164
      Height = 21
      TabStop = False
      TabOrder = 0
    end
    object EdSenha: TEdit
      Left = 79
      Top = 44
      Width = 162
      Height = 21
      TabStop = False
      TabOrder = 1
    end
    object btnTesteUsuario: TButton
      Left = 316
      Top = 37
      Width = 85
      Height = 25
      Caption = '&Teste Usuario'
      TabOrder = 2
    end
  end
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 442
    Height = 239
    Align = alTop
    BorderStyle = bsSingle
    Color = clInfoBk
    ParentBackground = False
    TabOrder = 2
    ExplicitTop = 6
    object Label2: TLabel
      Left = 8
      Top = 100
      Width = 71
      Height = 13
      Caption = 'Unidade Disco:'
      Visible = False
    end
    object Label1: TLabel
      Left = 13
      Top = 64
      Width = 53
      Height = 13
      Caption = 'HostName:'
    end
    object Label3: TLabel
      Left = 15
      Top = 135
      Width = 59
      Height = 13
      Caption = 'Path B'#225'sico:'
    end
    object Label5: TLabel
      Left = 21
      Top = 19
      Width = 45
      Height = 13
      Caption = 'Empresa:'
    end
    object Label6: TLabel
      Left = 272
      Top = 64
      Width = 3
      Height = 13
    end
    object edip: TEdit
      Left = 99
      Top = 61
      Width = 122
      Height = 21
      ReadOnly = True
      TabOrder = 0
    end
    object edpathbasico: TEdit
      Left = 91
      Top = 124
      Width = 155
      Height = 21
      TabOrder = 1
    end
    object EdEmpresa: TEdit
      Left = 98
      Top = 17
      Width = 172
      Height = 21
      TabStop = False
      ReadOnly = True
      TabOrder = 2
    end
    object btnhelp: TBitBtn
      Left = 396
      Top = 14
      Width = 36
      Height = 25
      Caption = 'Help'
      TabOrder = 4
      Visible = False
    end
    object Button2: TButton
      Left = 190
      Top = 174
      Width = 85
      Height = 25
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 3
      OnClick = Button2Click
    end
    object BtnCancele: TButton
      Left = 298
      Top = 174
      Width = 125
      Height = 25
      Cancel = True
      Caption = '&Sair do Aplicativo'
      ModalResult = 2
      TabOrder = 5
    end
  end
  object EduNID: TEdit
    Left = 103
    Top = 99
    Width = 122
    Height = 21
    TabStop = False
    TabOrder = 3
  end
  object eDmAPEADO: TEdit
    Left = 320
    Top = 99
    Width = 122
    Height = 21
    TabStop = False
    TabOrder = 4
    Visible = False
  end
end
