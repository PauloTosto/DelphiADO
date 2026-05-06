object frmTipoMov: TfrmTipoMov
  Left = 160
  Top = 100
  Caption = 'Tipo Movimento'
  ClientHeight = 287
  ClientWidth = 518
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
  object PnEditar: TPanel
    Left = 0
    Top = 0
    Width = 518
    Height = 287
    Align = alClient
    TabOrder = 0
    ExplicitWidth = 364
    object DBGridPVenda: TDBGrid
      Left = 16
      Top = 26
      Width = 489
      Height = 226
      DataSource = dsPVendas
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      Columns = <
        item
          Expanded = False
          FieldName = 'TPMOV'
          Title.Caption = 'ID'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'DESCRICAO'
          Font.Charset = DEFAULT_CHARSET
          Font.Color = clWindowText
          Font.Height = -13
          Font.Name = 'MS Sans Serif'
          Font.Style = []
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'GRUPO'
          Visible = True
        end>
    end
    object DBNavigator1: TDBNavigator
      Left = 27
      Top = 264
      Width = 240
      Height = 25
      DataSource = dsPVendas
      TabOrder = 1
    end
  end
  object dsPVendas: TDataSource
    Left = 265
    Top = 49
  end
  object QrPVendas: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from tipomov where id = 0'
    Parameters = <>
    Left = 120
    Top = 144
    object QrPVendasid: TIntegerField
      FieldName = 'id'
    end
    object QrPVendastpmov: TBCDField
      FieldName = 'tpmov'
      Precision = 19
    end
    object QrPVendasdescricao: TStringField
      FieldName = 'descricao'
      FixedChar = True
      Size = 25
    end
    object QrPVendasgrupo: TBCDField
      FieldName = 'grupo'
      Precision = 19
    end
  end
end
