object fSelFerias: TfSelFerias
  Left = 281
  Top = 177
  Caption = 'Sele'#231#227'o F'#233'rias'
  ClientHeight = 190
  ClientWidth = 351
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
    Width = 351
    Height = 128
    Align = alClient
    BevelInner = bvLowered
    BevelOuter = bvNone
    BevelWidth = 2
    TabOrder = 0
    object Label1: TLabel
      Left = 17
      Top = 74
      Width = 149
      Height = 13
      Caption = 'Mes Inicio do Gozo de F'#233'rias:   '
    end
    object Label2: TLabel
      Left = 15
      Top = 103
      Width = 135
      Height = 13
      Caption = 'Mes Pagamento de F'#233'rias:   '
    end
    object medDataDe: TMaskEdit
      Left = 165
      Top = 70
      Width = 75
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 0
      Text = '  /  /    '
    end
    object medatapag: TMaskEdit
      Left = 167
      Top = 99
      Width = 74
      Height = 21
      Enabled = False
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 1
      Text = '  /  /    '
    end
    object rgConsulte: TRadioGroup
      Left = 15
      Top = 3
      Width = 258
      Height = 63
      Caption = 'Consulte'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Gozo'
        'Pagamento')
      TabOrder = 2
      OnClick = rgConsulteClick
    end
  end
  object Panel1: TPanel
    Left = 0
    Top = 128
    Width = 351
    Height = 62
    Align = alBottom
    BevelInner = bvLowered
    BevelOuter = bvNone
    BevelWidth = 2
    TabOrder = 1
    object btnOk: TButton
      Left = 33
      Top = 19
      Width = 101
      Height = 25
      Caption = '&Ok'
      TabOrder = 0
      OnClick = btnOkClick
    end
    object btnCancele: TButton
      Left = 169
      Top = 19
      Width = 101
      Height = 25
      Caption = 'Cancele'
      TabOrder = 1
      OnClick = btnCanceleClick
    end
  end
end
