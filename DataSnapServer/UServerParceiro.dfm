object ServerParceiro: TServerParceiro
  OldCreateOrder = False
  Height = 270
  Width = 426
  object ConexaoEscritorio: TADOConnection
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 32
    Top = 104
  end
  object ADODataSet1: TADODataSet
    Connection = ConexaoEscritorio
    Parameters = <>
    Left = 184
    Top = 72
  end
  object DataSetProvider1: TDataSetProvider
    DataSet = ADODataSet1
    Left = 168
    Top = 144
  end
  object SQLDataSet1: TSQLDataSet
    CommandText = 'Select * from cltcad'
    DbxCommandType = 'Dbx.SQL'
    MaxBlobSize = -1
    Params = <>
    SQLConnection = SQLConnection1
    Left = 232
    Top = 208
  end
  object SqlServerMethod1: TSqlServerMethod
    GetMetadata = False
    Params = <>
    Left = 304
    Top = 168
  end
  object SQLConnection1: TSQLConnection
    DriverName = 'Odbc'
    LoginPrompt = False
    Params.Strings = (
      
        'ConnectionString=Driver={Microsoft Visual FoxPro Driver};sourced' +
        'b=C:\novo\trabalho;sourcetype=DBF;exclusive=No;backgroundfetch=N' +
        'o;collate=Machine;null=No;deleted=Yes'
      '')
    TableScope = [tsTable]
    Left = 32
    Top = 176
  end
end
