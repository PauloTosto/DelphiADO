object FrmVariedades: TFrmVariedades
  Left = 0
  Top = 0
  Caption = 'Novas Variedades Cacau'
  ClientHeight = 323
  ClientWidth = 656
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 656
    Height = 41
    Align = alTop
    TabOrder = 0
    object Button2: TButton
      Left = 48
      Top = 9
      Width = 137
      Height = 25
      Caption = 'Cad.Clones Paradox'
      TabOrder = 0
      OnClick = Button2Click
    end
    object Button3: TButton
      Left = 549
      Top = 9
      Width = 75
      Height = 25
      Action = DataSetInsert1
      TabOrder = 1
    end
    object Button4: TButton
      Left = 351
      Top = 9
      Width = 177
      Height = 25
      Caption = 'Monta Nova Tabela Varied'
      TabOrder = 2
      OnClick = Button4Click
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 47
    Width = 656
    Height = 276
    Align = alBottom
    TabOrder = 1
    object DBGrid1: TDBGrid
      Left = 1
      Top = 2
      Width = 654
      Height = 273
      Align = alBottom
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object DataSource2: TDataSource
    Left = 312
    Top = 72
  end
  object ADOConnection_Paradox: TADOConnection
    ConnectionString = 
      'Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_' +
      'PARADOX;Initial Catalog=C:\NOVO\TRABALHO;'
    LoginPrompt = False
    Provider = 'MSDASQL.1'
    Left = 208
    Top = 32
  end
  object DataSource1: TDataSource
    Left = 368
    Top = 80
  end
  object ActionList1: TActionList
    Left = 440
    Top = 32
    object DataSetInsert1: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Insert'
      Hint = 'Insert'
      ImageIndex = 4
      OnExecute = DataSetInsert1Execute
      DataSource = DataSource1
    end
  end
  object ADODataSet_Paradox: TADODataSet
    Parameters = <>
    Left = 488
    Top = 40
  end
  object ADOTable1: TADOTable
    Connection = ADOConnection_Paradox
    TableName = 'TabClone'
    Left = 560
    Top = 24
  end
end
