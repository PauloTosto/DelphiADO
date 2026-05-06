object frmVerRateio: TfrmVerRateio
  Left = 208
  Top = 125
  Caption = 'Rateio Valores '
  ClientHeight = 330
  ClientWidth = 485
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 485
    Height = 330
    Align = alClient
    TabOrder = 0
    object Label1: TLabel
      Left = 192
      Top = 176
      Width = 62
      Height = 13
      Caption = 'R E S U M O'
    end
    object DBGrid1: TDBGrid
      Left = 32
      Top = 44
      Width = 377
      Height = 120
      DataSource = dsRateio
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      Columns = <
        item
          Expanded = False
          FieldName = 'DATA'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'SETOR'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'CENTRO'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'VALOR'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'DOC'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'PARC'
          Visible = True
        end>
    end
    object DBGrid2: TDBGrid
      Left = 128
      Top = 196
      Width = 211
      Height = 120
      DataSource = dsTotRateio
      TabOrder = 1
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      Columns = <
        item
          Expanded = False
          FieldName = 'SETOR'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'TOTVALOR'
          Title.Caption = 'TOTAL'
          Visible = True
        end
        item
          Expanded = False
          FieldName = 'TOTQUANT'
          ReadOnly = True
          Title.Caption = 'BASERATEIO'
          Visible = True
        end>
    end
  end
  object qrRateio: TADODataSet
    Parameters = <>
    Left = 112
    Top = 16
  end
  object dsRateio: TDataSource
    DataSet = qrRateio
    Left = 16
    Top = 8
  end
  object QrTotRateio: TADODataSet
    Parameters = <>
    Left = 207
    Top = 8
  end
  object dsTotRateio: TDataSource
    DataSet = QrTotRateio
    Left = 312
  end
end
