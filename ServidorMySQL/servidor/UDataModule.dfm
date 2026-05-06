object DMServidorAdo: TDMServidorAdo
  OldCreateOrder = False
  Height = 207
  Width = 287
  object ADOConnection1: TADOConnection
    Connected = True
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source =C:\novo\escritor ;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 88
    Top = 120
  end
  object ADODataSet1: TADODataSet
    Connection = ADOConnection1
    CursorType = ctStatic
    CommandText = 'select * from armazem'
    Parameters = <>
    Left = 216
    Top = 136
  end
end
