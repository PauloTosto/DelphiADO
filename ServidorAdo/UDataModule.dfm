object DataModule1: TDataModule1
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  Height = 150
  Width = 215
  object ConexaoEscritorio: TADOConnection
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 112
    Top = 80
  end
end
