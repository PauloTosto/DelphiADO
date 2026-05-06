object frmEditaCustoPArc: TfrmEditaCustoPArc
  Left = 357
  Top = 132
  Caption = 'Edita '
  ClientHeight = 290
  ClientWidth = 323
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnDeactivate = FormDeactivate
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 323
    Height = 290
    Align = alClient
    TabOrder = 0
    object Label1: TLabel
      Left = 30
      Top = 58
      Width = 23
      Height = 13
      Caption = 'Data'
    end
    object Label2: TLabel
      Left = 181
      Top = 59
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label3: TLabel
      Left = 30
      Top = 114
      Width = 28
      Height = 13
      Caption = 'Gleba'
    end
    object Label4: TLabel
      Left = 33
      Top = 163
      Width = 41
      Height = 13
      Caption = 'Historico'
    end
    object Label5: TLabel
      Left = 36
      Top = 213
      Width = 24
      Height = 13
      Caption = 'Valor'
    end
    object DBCSetor: TDBComboBox
      Left = 179
      Top = 75
      Width = 81
      Height = 21
      TabOrder = 1
    end
    object DBCCentro: TDBComboBox
      Left = 29
      Top = 131
      Width = 268
      Height = 21
      TabOrder = 2
      OnEnter = DBCCentroEnter
    end
    object DBEHist: TDBEdit1
      Left = 33
      Top = 180
      Width = 258
      Height = 21
      CharCase = ecUpperCase
      TabOrder = 3
    end
    object DBEValor: TDBEdit1
      Left = 33
      Top = 229
      Width = 121
      Height = 21
      TabOrder = 4
    end
    object dbeData: TDBEdit1
      Left = 27
      Top = 76
      Width = 67
      Height = 21
      TabOrder = 0
    end
    object DBNavigator1: TDBNavigator
      Left = 28
      Top = 15
      Width = 240
      Height = 25
      Kind = dbnHorizontal
      TabOrder = 5
    end
  end
  object QrParc: TADODataSet
    Parameters = <>
    Left = 240
    Top = 232
  end
end
