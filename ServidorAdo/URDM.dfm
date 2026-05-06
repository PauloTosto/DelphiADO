object ServidorAdo: TServidorAdo
  OldCreateOrder = False
  Height = 150
  Width = 278
  object ADODataSet1: TADODataSet
    Connection = DataModule1.ConexaoEscritorio
    CursorType = ctStatic
    CommandText = 'Select * from movest'
    Parameters = <>
    Left = 56
    Top = 32
  end
  object DataSetProvider1: TDataSetProvider
    DataSet = ADODataSet1
    Left = 208
    Top = 72
  end
end
