object frmFerias: TfrmFerias
  Left = 39
  Top = 93
  Caption = 'Recibos de F'#233'rias'
  ClientHeight = 262
  ClientWidth = 844
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poDefault
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 844
    Height = 232
    Align = alTop
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 32
      Width = 842
      Height = 199
      Align = alBottom
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      OnEditButtonClick = DBGrid1EditButtonClick
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 221
    Width = 844
    Height = 41
    Align = alBottom
    TabOrder = 1
    object btnAdiciona: TButton
      Left = 52
      Top = 8
      Width = 75
      Height = 25
      Caption = '&Adiciona'
      TabOrder = 0
      OnClick = btnAdicionaClick
    end
    object Button1: TButton
      Left = 148
      Top = 8
      Width = 128
      Height = 25
      Caption = '&Lan'#231'a no Gerencial'
      TabOrder = 1
      OnClick = Button1Click
    end
    object Button2: TButton
      Left = 311
      Top = 7
      Width = 128
      Height = 25
      Caption = '&Imprime Aviso e Recibo'
      TabOrder = 2
      OnClick = Button2Click
    end
  end
  object dsFerias: TDataSource
    Left = 296
  end
end
