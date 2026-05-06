object frmConfXml: TfrmConfXml
  Left = 0
  Top = 0
  Caption = 'Configure Caminho XML'
  ClientHeight = 194
  ClientWidth = 468
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnActivate = FormActivate
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 468
    Height = 132
    Align = alTop
    ParentBackground = False
    TabOrder = 0
    object Label1: TLabel
      Left = 8
      Top = 70
      Width = 80
      Height = 13
      Caption = 'Caminho NF xml:'
    end
    object Label5: TLabel
      Left = 8
      Top = 34
      Width = 73
      Height = 13
      Caption = 'CNPJ Empresa:'
    end
    object Label2: TLabel
      Left = 8
      Top = 102
      Width = 53
      Height = 13
      Caption = 'C'#243'digo UF:'
    end
    object edCaminhoXML: TEdit
      Left = 128
      Top = 66
      Width = 307
      Height = 21
      TabOrder = 0
    end
    object EdCNPJ: TEdit
      Left = 127
      Top = 26
      Width = 172
      Height = 21
      TabStop = False
      TabOrder = 1
    end
    object EdCUF: TEdit
      Left = 128
      Top = 98
      Width = 41
      Height = 21
      TabOrder = 2
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 134
    Width = 468
    Height = 60
    Align = alBottom
    ParentBackground = False
    TabOrder = 1
    object Button2: TButton
      Left = 128
      Top = 16
      Width = 85
      Height = 25
      Caption = '&Ok'
      ModalResult = 1
      TabOrder = 0
      OnClick = Button2Click
    end
    object Button3: TButton
      Left = 219
      Top = 16
      Width = 85
      Height = 25
      Caption = '&Cancele'
      ModalResult = 2
      TabOrder = 1
      OnClick = Button3Click
    end
  end
end
