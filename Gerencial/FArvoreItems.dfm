object frmArvoreItems: TfrmArvoreItems
  Left = 88
  Top = 114
  Caption = 'Classifica'#231#227'o '
  ClientHeight = 438
  ClientWidth = 651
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
  PixelsPerInch = 96
  TextHeight = 13
  object sbImprime: TSpeedButton
    Left = 12
    Top = 421
    Width = 118
    Height = 22
    Caption = '&Imprime'
    OnClick = sbImprimeClick
  end
  object tvArvore: TTreeView
    Left = 0
    Top = 0
    Width = 375
    Height = 416
    Indent = 19
    TabOrder = 0
    OnChange = tvArvoreChange
  end
  object Panel1: TPanel
    Left = 377
    Top = 0
    Width = 280
    Height = 414
    TabOrder = 1
    object tvServicos: TTreeView
      Left = 7
      Top = 8
      Width = 265
      Height = 388
      Indent = 19
      TabOrder = 0
    end
  end
  object dsServico: TDataSource
    Left = 208
    Top = 88
  end
  object tblServico: TADODataSet
    CursorType = ctStatic
    CommandText = 'Select * from servic where id = 0'
    Parameters = <>
    Left = 32
    Top = 216
    object tblServicoid: TIntegerField
      FieldName = 'id'
    end
    object tblServicocod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object tblServicodesc: TStringField
      FieldName = 'desc'
      FixedChar = True
      Size = 25
    end
    object tblServicounid: TStringField
      FieldName = 'unid'
      FixedChar = True
      Size = 15
    end
    object tblServicotipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object tblServicoindice: TBCDField
      FieldName = 'indice'
      Precision = 19
    end
    object tblServicoapagado: TStringField
      FieldName = 'apagado'
      FixedChar = True
      Size = 1
    end
    object tblServiconindice: TBCDField
      FieldName = 'nindice'
      Precision = 19
    end
  end
  object tblModelo: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from modelo where id = 0'
    Parameters = <>
    Left = 24
    Top = 136
    object tblModeloid: TIntegerField
      FieldName = 'id'
    end
    object tblModelonum: TStringField
      FieldName = 'num'
      FixedChar = True
      Size = 2
    end
    object tblModeloprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 3
    end
    object tblModelotipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object tblModelocod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 3
    end
    object tblModeloseq: TStringField
      FieldName = 'seq'
      FixedChar = True
      Size = 2
    end
    object tblModelodesc: TStringField
      FieldName = 'desc'
      FixedChar = True
      Size = 15
    end
    object tblModelocult: TStringField
      FieldName = 'cult'
      FixedChar = True
      Size = 3
    end
  end
  object QrServico: TADODataSet
    Parameters = <>
    Left = 96
    Top = 352
  end
  object tblClassMat: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from classmat where id = 0'
    Parameters = <>
    Left = 136
    Top = 224
    object tblClassMatid: TIntegerField
      FieldName = 'id'
    end
    object tblClassMatcod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 2
    end
    object tblClassMatnome_mat: TStringField
      FieldName = 'nome_mat'
      FixedChar = True
      Size = 25
    end
    object tblClassMatnome_cont: TStringField
      FieldName = 'nome_cont'
      FixedChar = True
      Size = 25
    end
  end
  object QrModelo: TADODataSet
    Parameters = <>
    Left = 32
    Top = 288
  end
end
