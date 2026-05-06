object DSServerModule1: TDSServerModule1
  OldCreateOrder = False
  Height = 150
  Width = 215
  object SQLDataSet1: TSQLDataSet
    CommandText = 'select * from bancos'
    DbxCommandType = 'Dbx.SQL'
    MaxBlobSize = -1
    Params = <>
    SQLConnection = MYSQLCONNECTION
    Left = 120
    Top = 72
  end
  object MYSQLCONNECTION: TSQLConnection
    ConnectionName = 'MYSQLCONNECTION'
    DriverName = 'MySQL'
    GetDriverFunc = 'getSQLDriverMYSQL'
    LibraryName = 'dbxmys.dll'
    LoginPrompt = False
    Params.Strings = (
      ';DelegateConnection=DBXTraceConnection'
      'drivername=MySQL'
      'hostname=127.0.0.1'
      'database=mlibanio'
      'user_name=root'
      'password=mlsa'
      'blobsize=-1'
      'localecode=0000'
      'compressed=False'
      'encrypted=False'
      'connecttimeout=60')
    VendorLib = 'LIBMYSQL.dll'
    Connected = True
    Left = 59
    Top = 19
  end
  object DataSetProvider1: TDataSetProvider
    DataSet = SQLDataSet1
    Left = 48
    Top = 80
  end
end
