object dmAdoTrabNovo: TdmAdoTrabNovo
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  OnDestroy = DataModuleDestroy
  Height = 314
  Width = 490
  object ADOdsCltPonto: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 80
    Top = 96
  end
  object ADOdsPontoN: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 80
    Top = 176
  end
  object ADOdsPontoTar: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 136
    Top = 224
  end
  object dsTrabCad: TDataSource
    Left = 216
    Top = 80
  end
  object dsTrabMov: TDataSource
    Left = 312
    Top = 56
  end
  object dsTrabNoturno: TDataSource
    Left = 280
    Top = 104
  end
  object dsTrabTarefa: TDataSource
    Left = 352
    Top = 160
  end
end
