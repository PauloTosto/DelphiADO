object DataModule2: TDataModule2
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  Height = 247
  Width = 320
  object RDSConnection1: TRDSConnection
    ComputerName = '127.0.0.1'
    ServerName = 'ProOutroServer.OutroServer'
    BeforeConnect = RDSConnection1BeforeConnect
    Left = 40
    Top = 40
  end
  object ADODataSet1: TADODataSet
    CursorType = ctStatic
    CommandText = 'method1'
    CommandType = cmdUnknown
    Parameters = <>
    RDSConnection = RDSConnection1
    Left = 144
    Top = 104
  end
  object ClientDataSet1: TClientDataSet
    Aggregates = <>
    Params = <>
    RemoteServer = SocketConnection1
    Left = 176
    Top = 168
  end
  object DataSetProvider1: TDataSetProvider
    Left = 136
    Top = 56
  end
  object SocketConnection1: TSocketConnection
    ServerGUID = '{32BBF90B-E7AE-423C-8AAB-0BA7EE890429}'
    ServerName = 'ProOutroServer.OutroServer'
    Address = '127.0.0.1'
    Left = 40
    Top = 136
  end
end
