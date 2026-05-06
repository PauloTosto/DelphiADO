object OutroServer: TOutroServer
  OldCreateOrder = False
  Height = 213
  Width = 367
  object ADODataSet1: TADODataSet
    Connection = DataModule1.ConexaoEscritorio
    CursorType = ctStatic
    CommandText = 'Select * from movest'
    Parameters = <>
    Left = 72
    Top = 120
  end
  object DataSetProvider1: TDataSetProvider
    DataSet = ADODataSet1
    Left = 160
    Top = 72
  end
end
