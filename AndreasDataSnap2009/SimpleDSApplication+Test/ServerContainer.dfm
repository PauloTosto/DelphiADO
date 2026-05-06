object DMServerContainer: TDMServerContainer
  OldCreateOrder = False
  Height = 225
  Width = 271
  object DSServer1: TDSServer
    AutoStart = True
    HideDSAdmin = False
    Left = 64
    Top = 32
  end
  object DSTCPServerTransport1: TDSTCPServerTransport
    PoolSize = 0
    Server = DSServer1
    BufferKBSize = 32
    Filters = <>
    Left = 64
    Top = 120
  end
  object DSSCCalculator: TDSServerClass
    OnGetClass = DSSCCalculatorGetClass
    Server = DSServer1
    LifeCycle = 'Session'
    Left = 168
    Top = 80
  end
end
