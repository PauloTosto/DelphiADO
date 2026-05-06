object DSServerModule1: TDSServerModule1
  OldCreateOrder = False
  OnCreate = DSServerModuleCreate
  Height = 250
  Width = 368
  object DSServerClass1: TDSServerClass
    OnGetClass = DSServerClass1GetClass
    LifeCycle = 'Session'
    Left = 256
    Top = 163
  end
end
