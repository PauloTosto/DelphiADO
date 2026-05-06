object FrmTransf_MySql_Dbf: TFrmTransf_MySql_Dbf
  Left = 0
  Top = 0
  Caption = 'FrmTransf_MySql_Dbf'
  ClientHeight = 423
  ClientWidth = 835
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  FormStyle = fsMDIChild
  Menu = MainMenu1
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 835
    Height = 423
    Align = alClient
    TabOrder = 0
    object Label1: TLabel
      Left = 26
      Top = 13
      Width = 45
      Height = 13
      Caption = 'Fazenda:'
    end
    object Button1: TButton
      Left = 48
      Top = 94
      Width = 217
      Height = 25
      Caption = 'Transfere por Quadra NOVOPLANTIO.DBF'
      TabOrder = 0
      OnClick = Button1Click
    end
    object DBGrid1: TDBGrid
      Left = 1
      Top = 149
      Width = 833
      Height = 273
      Align = alBottom
      TabOrder = 1
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object cbSetores: TComboBox
      Left = 10
      Top = 32
      Width = 145
      Height = 21
      TabOrder = 2
      OnEnter = cbSetoresEnter
    end
    object Button2: TButton
      Left = 178
      Top = 32
      Width = 75
      Height = 25
      Caption = 'Show'
      TabOrder = 3
      OnClick = Button2Click
    end
    object Button3: TButton
      Left = 328
      Top = 16
      Width = 75
      Height = 25
      Caption = 'Grid TabClone'
      TabOrder = 4
      OnClick = Button3Click
    end
    object Button4: TButton
      Left = 621
      Top = 16
      Width = 215
      Height = 25
      Caption = 'TABCLONE(PARADOX) to VARIED'
      TabOrder = 5
      OnClick = Button4Click
    end
    object Button5: TButton
      Left = 424
      Top = 16
      Width = 75
      Height = 25
      Caption = 'Grid Varied'
      TabOrder = 6
      OnClick = Button5Click
    end
  end
  object DataSource1: TDataSource
    Left = 368
    Top = 80
  end
  object ADOConnection_Paradox: TADOConnection
    ConnectionString = 
      'Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_' +
      'PARADOX;Initial Catalog=C:\NOVO\TRABALHO;'
    LoginPrompt = False
    Provider = 'MSDASQL.1'
    Left = 664
    Top = 80
  end
  object ADODataSet_Paradox: TADODataSet
    Parameters = <>
    Left = 488
    Top = 40
  end
  object ADOTable1: TADOTable
    Connection = ADOConnection_Paradox
    CursorType = ctStatic
    TableName = 'TabClone'
    Left = 560
    Top = 24
  end
  object DataSource2: TDataSource
    Left = 312
    Top = 72
  end
  object MainMenu1: TMainMenu
    Left = 136
    Top = 192
    object N1: TMenuItem
      Caption = 'Arquivos'
      object ClonesParadox1: TMenuItem
        Caption = 'Clones Paradox'
        OnClick = ClonesParadox1Click
      end
    end
  end
  object ADONovoPLantio: TADODataSet
    Parameters = <>
    Left = 432
    Top = 96
  end
end
