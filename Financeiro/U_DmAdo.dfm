object DMADO: TDMADO
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  Height = 247
  Width = 364
  object ConexaoTrabalho: TADOConnection
    ConnectionString = 
      'Provider=VFPOLEDB.1;Data Source=C:\NOVOADO\TRABALHO;Mode=Share D' +
      'eny None;User ID="";Mask Password=False;Cache Authentication=Fal' +
      'se;Encrypt Password=False;Collating Sequence=MACHINE;DSN="";DELE' +
      'TED=True;CODEPAGE=1252;MVCOUNT=16384;ENGINEBEHAVIOR=90;TABLEVALI' +
      'DATE=3;REFRESH=5;VARCHARMAPPING=False;ANSI=True;REPROCESS=5;'
    LoginPrompt = False
    Provider = 'VFPOLEDB.1'
    Left = 48
    Top = 32
  end
  object ConexaoCampo: TADOConnection
    ConnectionString = 'Provider=MSDASQL.1;Persist Security Info=False;'
    LoginPrompt = False
    Provider = 'MSDASQL.1'
    Left = 176
    Top = 80
  end
  object ConexaoEscritorio: TADOConnection
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 176
    Top = 138
  end
  object ConexaoPastaTemporaria: TADOConnection
    LoginPrompt = False
    Provider = 'VFPOLEDB'
    Left = 176
    Top = 24
  end
end
