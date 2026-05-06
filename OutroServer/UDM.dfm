object DataModule1: TDataModule1
  OldCreateOrder = False
  Height = 150
  Width = 215
  object ConexaoEscritorio: TADOConnection
    Connected = True
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 48
    Top = 64
  end
end
