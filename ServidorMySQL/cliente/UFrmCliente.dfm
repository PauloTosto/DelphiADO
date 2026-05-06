object Form2: TForm2
  Left = 0
  Top = 0
  Caption = 'Cliente MySQL'
  ClientHeight = 243
  ClientWidth = 779
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Button1: TButton
    Left = 271
    Top = 8
    Width = 75
    Height = 25
    Caption = 'Enviar'
    TabOrder = 0
    OnClick = Button1Click
  end
  object Edit1: TEdit
    Left = 8
    Top = 8
    Width = 257
    Height = 21
    TabOrder = 1
  end
  object DBGrid1: TDBGrid
    Left = 17
    Top = 108
    Width = 392
    Height = 120
    DataSource = DataSource1
    TabOrder = 2
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
  end
  object Button2: TButton
    Left = 208
    Top = 128
    Width = 75
    Height = 25
    Caption = 'Button2'
    TabOrder = 3
    OnClick = Button2Click
  end
  object DBGrid2: TDBGrid
    Left = 408
    Top = 108
    Width = 363
    Height = 120
    DataSource = DataSource2
    TabOrder = 4
    TitleFont.Charset = DEFAULT_CHARSET
    TitleFont.Color = clWindowText
    TitleFont.Height = -11
    TitleFont.Name = 'Tahoma'
    TitleFont.Style = []
  end
  object Button3: TButton
    Left = 584
    Top = 32
    Width = 75
    Height = 25
    Caption = 'Button3'
    TabOrder = 5
    OnClick = Button3Click
  end
  object SqlServerMethod1: TSqlServerMethod
    GetMetadata = False
    Params = <>
    ServerMethodName = 'TClsTeste.AS_ApplyUpdates'
    Left = 32
    Top = 40
  end
  object DataSource1: TDataSource
    DataSet = ADODataSet1
    Left = 418
    Top = 48
  end
  object ClientDataSet1: TClientDataSet
    Aggregates = <>
    Params = <>
    ProviderName = 'DataSetProvider1'
    RemoteServer = DSProviderConnection1
    Left = 277
    Top = 61
  end
  object TESTE: TSQLConnection
    ConnectionName = 'TESTE'
    DriverName = 'DATASNAP'
    LoginPrompt = False
    Params.Strings = (
      'DriverUnit=Data.DBXDataSnap'
      'DatasnapContext=datasnap/'
      
        'DriverAssemblyLoader=Borland.Data.TDBXClientDriverLoader,Borland' +
        '.Data.DbxClientDriver,Version=16.0.0.0,Culture=neutral,PublicKey' +
        'Token=91d62ebb5b0d1b1b'
      'drivername=DATASNAP'
      'port=211'
      'CommunicationProtocol=tcp/ip'
      'HostName=127.0.0.1'
      'Filters={}')
    TableScope = [tsSynonym, tsSysTable, tsTable, tsView]
    Connected = True
    Left = 167
    Top = 15
    UniqueId = '{C463A2A1-28E0-4004-A79B-FD141096A60E}'
  end
  object DSProviderConnection1: TDSProviderConnection
    ServerClassName = 'TDSServerModule1'
    Connected = True
    SQLConnection = TESTE
    Left = 197
    Top = 85
  end
  object ADOConnection1: TADOConnection
    Connected = True
    ConnectionString = 'Provider=VFPOLEDB.1;Data Source=C:\novo\escritor;'
    LoginPrompt = False
    Mode = cmShareDenyNone
    Provider = 'VFPOLEDB.1'
    Left = 112
    Top = 32
  end
  object ADODataSet1: TADODataSet
    Active = True
    Connection = ADOConnection1
    CursorType = ctStatic
    CommandText = 'Select * from Mov_fin'
    Parameters = <>
    Left = 368
    Top = 8
  end
  object DataSource2: TDataSource
    Left = 506
    Top = 64
  end
end
