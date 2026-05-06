object DataModule1: TDataModule1
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  Height = 239
  Width = 397
  object SocketConnection1: TSocketConnection
    ServerGUID = '{D6ED424F-FBFA-45D3-B0AC-1CB32CE8CFEF}'
    ServerName = 'ProDataSnapServer.ServerParceiro'
    ObjectBroker = SimpleObjectBroker1
    Left = 136
    Top = 96
  end
  object SimpleObjectBroker1: TSimpleObjectBroker
    Servers = <
      item
        ComputerName = 'NOTEPT'
      end>
    Left = 288
    Top = 152
  end
end
