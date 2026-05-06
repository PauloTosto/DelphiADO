object frmSelDecimo: TfrmSelDecimo
  Left = 192
  Top = 107
  Caption = 'FrmSelDecimo'
  ClientHeight = 336
  ClientWidth = 368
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
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel2: TPanel
    Left = 0
    Top = 0
    Width = 368
    Height = 286
    Align = alClient
    BevelInner = bvLowered
    BevelOuter = bvNone
    BevelWidth = 2
    TabOrder = 0
    object Label1: TLabel
      Left = 22
      Top = 31
      Width = 83
      Height = 13
      Caption = 'Data Pagamento:'
    end
    object Label2: TLabel
      Left = 22
      Top = 11
      Width = 85
      Height = 13
      Caption = 'Periodo Pesquisa:'
      Visible = False
    end
    object RadioGroup1: TRadioGroup
      Left = 16
      Top = 68
      Width = 243
      Height = 76
      Caption = 'Decimo Terceiro Sal'#225'rio'
      TabOrder = 0
    end
    object rbParcela1: TRadioButton
      Left = 32
      Top = 85
      Width = 113
      Height = 17
      Caption = '1 .Parcela'
      Checked = True
      TabOrder = 1
      TabStop = True
    end
    object rbSaldo: TRadioButton
      Left = 33
      Top = 111
      Width = 113
      Height = 17
      Caption = 'Saldo'
      TabOrder = 2
    end
    object RadioGroup2: TRadioGroup
      Left = 16
      Top = 191
      Width = 243
      Height = 76
      Caption = 'Classifica'#231#227'o'
      Enabled = False
      TabOrder = 3
      Visible = False
    end
    object rbAlfabetico: TRadioButton
      Left = 33
      Top = 214
      Width = 113
      Height = 17
      Caption = 'Alfab'#233'tica'
      Enabled = False
      TabOrder = 4
      Visible = False
    end
    object rbCodigo: TRadioButton
      Left = 34
      Top = 240
      Width = 113
      Height = 17
      Caption = 'C'#243'digo'
      Enabled = False
      TabOrder = 5
      Visible = False
    end
    object dtData1: TDateTimePicker
      Left = 113
      Top = 29
      Width = 79
      Height = 18
      Date = 41472.000000000000000000
      Time = 0.331652789347572300
      TabOrder = 6
    end
    object dtInicio: TDateTimePicker
      Left = 115
      Top = 9
      Width = 79
      Height = 18
      Date = 41472.000000000000000000
      Time = 0.331652789347572300
      TabOrder = 7
      Visible = False
    end
    object dtFim: TDateTimePicker
      Left = 200
      Top = 9
      Width = 79
      Height = 18
      Date = 41472.000000000000000000
      Time = 0.331652789347572300
      TabOrder = 8
      Visible = False
    end
  end
  object Panel1: TPanel
    Left = 0
    Top = 286
    Width = 368
    Height = 50
    Align = alBottom
    BevelInner = bvLowered
    BevelOuter = bvNone
    BevelWidth = 2
    TabOrder = 1
    object btnOk: TButton
      Left = 34
      Top = 6
      Width = 101
      Height = 25
      Caption = '&Ok'
      TabOrder = 0
      OnClick = btnOkClick
    end
    object btnCancele: TButton
      Left = 169
      Top = 15
      Width = 101
      Height = 25
      Caption = 'Cancele'
      TabOrder = 1
      OnClick = btnCanceleClick
    end
  end
end
