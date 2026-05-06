object FrmTransfSqlite: TFrmTransfSqlite
  Left = 0
  Top = 0
  ClientHeight = 549
  ClientWidth = 598
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Image1: TImage
    Left = 48
    Top = 152
    Width = 353
    Height = 153
    Transparent = True
  end
  object Button1: TButton
    Left = 64
    Top = 16
    Width = 75
    Height = 25
    Caption = 'Button1'
    TabOrder = 0
    OnClick = Button1Click
  end
  object ListView1: TListView
    Left = 0
    Top = 342
    Width = 598
    Height = 207
    Align = alBottom
    Columns = <>
    DoubleBuffered = False
    RowSelect = True
    ParentDoubleBuffered = False
    TabOrder = 1
    ViewStyle = vsList
  end
  object Button2: TButton
    Left = 152
    Top = 88
    Width = 281
    Height = 25
    Caption = 'Cria BitMap Padrao'
    TabOrder = 2
    OnClick = Button2Click
  end
  object Button3: TButton
    Left = 455
    Top = 88
    Width = 152
    Height = 25
    Caption = 'Modifica Clones Acres Cores'
    TabOrder = 3
    OnClick = Button3Click
  end
  object FDConnection1: TFDConnection
    Params.Strings = (
      'Database=C:\sqlite_meudatabase\sqlite_plantio.sdb'
      'LockingMode=Normal'
      'DriverID=SQLite')
    LoginPrompt = False
    Left = 160
    Top = 16
  end
  object FDQuery1: TFDQuery
    Connection = FDConnection1
    SQL.Strings = (
      'SELECT * from clones  limit 100')
    Left = 232
    Top = 24
  end
  object FDGUIxWaitCursor1: TFDGUIxWaitCursor
    Provider = 'Forms'
    Left = 488
    Top = 152
  end
  object FDTable1: TFDTable
    Connection = FDConnection1
    UpdateOptions.UpdateTableName = 'CLONES'
    TableName = 'CLONES'
    Left = 328
    Top = 16
  end
  object FDSQLiteValidate1: TFDSQLiteValidate
    DriverLink = FDPhysSQLiteDriverLink1
    Left = 536
    Top = 24
  end
  object FDPhysSQLiteDriverLink1: TFDPhysSQLiteDriverLink
    Left = 480
    Top = 8
  end
  object BindSourceDB1: TBindSourceDB
    DataSet = FDQuery1
    ScopeMappings = <>
    Left = 40
    Top = 56
  end
  object BindingsList1: TBindingsList
    Methods = <>
    OutputConverters = <>
    Left = 20
    Top = 5
    object LinkFillControlToField1: TLinkFillControlToField
      Category = 'Quick Bindings'
      Control = ListView1
      Track = True
      FillDataSource = BindSourceDB1
      FillDisplayFieldName = 'DESCR'
      AutoFill = True
      FillExpressions = <>
      FillHeaderExpressions = <
        item
          SourceMemberName = 'CODIGO'
          ControlMemberName = 'Subtitle'
        end>
      FillBreakGroups = <>
    end
  end
  object ADODataSet_Paradox: TADODataSet
    Parameters = <>
    Left = 544
    Top = 192
  end
  object ADOConnection_Paradox: TADOConnection
    Connected = True
    ConnectionString = 
      'Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_' +
      'PARADOX;Initial Catalog=C:\NOVO\TRABALHO;'
    LoginPrompt = False
    Left = 538
    Top = 120
  end
end
