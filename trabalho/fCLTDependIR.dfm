object FrmCLTDependIR: TFrmCLTDependIR
  Left = 192
  Top = 107
  Caption = 'Dependentes Imposto de Renda'
  ClientHeight = 211
  ClientWidth = 254
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  KeyPreview = True
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 254
    Height = 211
    Align = alClient
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 32
      Width = 216
      Height = 153
      DataSource = dsCLTIRDEPEND
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      OnExit = DBGrid1Exit
      Columns = <
        item
          Expanded = False
          FieldName = 'DATA'
          Visible = True
        end
        item
          Alignment = taRightJustify
          Expanded = False
          FieldName = 'NDEPEND'
          Title.Caption = 'Num.Dependentes'
          Visible = True
        end>
    end
  end
  object dsCLTIRDEPEND: TDataSource
    Left = 88
    Top = 186
  end
  object ADOIrDepend: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from irdepend where id = 0'
    Parameters = <>
    Left = 192
    Top = 120
    object ADOIrDependid: TIntegerField
      FieldName = 'id'
    end
    object ADOIrDependcodcad: TStringField
      FieldName = 'codcad'
      FixedChar = True
      Size = 4
    end
    object ADOIrDependdata: TDateField
      FieldName = 'data'
    end
    object ADOIrDependndepend: TBCDField
      FieldName = 'ndepend'
      Precision = 19
    end
  end
end
