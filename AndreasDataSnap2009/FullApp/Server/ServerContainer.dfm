object DMServerContainer: TDMServerContainer
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  OnDestroy = DataModuleDestroy
  Height = 375
  Width = 461
  object MyDSServer: TDSServer
    OnConnect = MyDSServerConnect
    OnDisconnect = MyDSServerDisconnect
    OnError = MyDSServerError
    AutoStart = False
    HideDSAdmin = False
    Left = 80
    Top = 24
  end
  object MyDSTCPServerTransport: TDSTCPServerTransport
    PoolSize = 0
    Server = MyDSServer
    BufferKBSize = 32
    Filters = <>
    Left = 80
    Top = 96
  end
  object DSSCUser: TDSServerClass
    OnGetClass = DSSCUserGetClass
    OnCreateInstance = DSSCUserCreatereInstance
    OnDestroyInstance = DSSCUserDestroyInstance
    Server = MyDSServer
    LifeCycle = 'Invocation'
    Left = 72
    Top = 232
  end
  object DSEmployeeRDM: TDSServerClass
    OnGetClass = DSEmployeeRDMGetClass
    OnCreateInstance = DSEmployeeRDMCreateInstance
    Server = MyDSServer
    LifeCycle = 'Session'
    Left = 40
    Top = 296
  end
  object DSServerMethods: TDSServerClass
    OnGetClass = DSServerMethodsGetClass
    Server = MyDSServer
    LifeCycle = 'Session'
    Left = 88
    Top = 168
  end
  object DataSnap_Server_Log: TSQLConnection
    DriverName = 'InterBase'
    GetDriverFunc = 'getSQLDriverINTERBASE'
    KeepConnection = False
    LibraryName = 'dbxint.dll'
    LoginPrompt = False
    Params.Strings = (
      
        'Database=C:\Users\Andreano\Documents\RAD Studio\Projects\Delphi ' +
        '2010 Demos\DataSnap\FullApp\Output\Database\DSSERVERLOG.IB')
    TableScope = [tsSynonym, tsSysTable, tsTable, tsView]
    VendorLib = 'gds32.dll'
    Left = 256
    Top = 104
  end
  object SqlLOG: TSQLDataSet
    SchemaName = 'sysdba'
    CommandText = 
      'Insert Into LOG ( IP_ADDRESS, EVENT, CREATED ) '#13#10'Values ( :IP_AD' +
      'DRESS, :EVENT, CURRENT_TIMESTAMP)'
    DbxCommandType = 'Dbx.SQL'
    MaxBlobSize = -1
    Params = <
      item
        DataType = ftUnknown
        Name = 'IP_ADDRESS'
        ParamType = ptInput
      end
      item
        DataType = ftUnknown
        Name = 'EVENT'
        ParamType = ptInput
      end>
    SQLConnection = DataSnap_Server_Log
    Left = 379
    Top = 115
    object SqlLOGIP_ADDRESS: TWideStringField
      FieldName = 'IP_ADDRESS'
      Required = True
    end
    object SqlLOGEVENT: TWideStringField
      FieldName = 'EVENT'
      Required = True
      Size = 50
    end
    object SqlLOGCREATED: TSQLTimeStampField
      DisplayLabel = 'Date Time'
      FieldName = 'CREATED'
      Required = True
    end
  end
  object SQLLocalDSServer: TSQLConnection
    DriverName = 'Datasnap'
    LoginPrompt = False
    Params.Strings = (
      'DriverName=DataSnap'
      'Port=213')
    Left = 376
    Top = 192
  end
  object DSMainServerModule: TDSServerClass
    OnGetClass = DSMainServerModuleGetClass
    Server = MyDSServer
    LifeCycle = 'Session'
    Left = 176
    Top = 296
  end
  object Employee: TSQLConnection
    ConnectionName = 'EMPLOYEE IB'
    DriverName = 'INTERBASE'
    GetDriverFunc = 'getSQLDriverINTERBASE'
    KeepConnection = False
    LibraryName = 'dbxint.dll'
    LoginPrompt = False
    Params.Strings = (
      'drivername=INTERBASE'
      
        'database=localhost/gds_db:C:\Embarcadero\InterBase2009\examples\' +
        'database\employee.ib')
    VendorLib = 'gds32.dll'
    Left = 218
    Top = 34
  end
  object DSLookupRDM: TDSServerClass
    OnGetClass = DSLookupRDMGetClass
    Server = MyDSServer
    LifeCycle = 'Server'
    Left = 296
    Top = 296
  end
  object DSSDepartament: TDSServerClass
    OnGetClass = DSSDepartamentGetClass
    Server = MyDSServer
    LifeCycle = 'Server'
    Left = 192
    Top = 208
  end
  object DSServerBatch: TDSServerClass
    OnGetClass = DSServerBatchGetClass
    Server = MyDSServer
    LifeCycle = 'Session'
    Left = 384
    Top = 272
  end
end
