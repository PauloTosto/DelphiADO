object FrmTransferePlacon: TFrmTransferePlacon
  Left = 0
  Top = 0
  Caption = 'Transferencia Contas Placon'
  ClientHeight = 332
  ClientWidth = 763
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 763
    Height = 332
    Align = alClient
    TabOrder = 0
    object Label2: TLabel
      Left = 166
      Top = 13
      Width = 79
      Height = 13
      Caption = 'Destino PLACON'
    end
    object DBGTransfere: TDBGrid
      Left = 12
      Top = 81
      Width = 737
      Height = 209
      Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgTitleClick, dgTitleHotTrack]
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
    object Button1: TButton
      Left = 48
      Top = 299
      Width = 75
      Height = 25
      Action = actTransfere
      TabOrder = 1
    end
    object Button2: TButton
      Left = 611
      Top = 299
      Width = 75
      Height = 25
      Caption = '&Sair'
      TabOrder = 2
      OnClick = Button2Click
    end
    object Button3: TButton
      Left = 304
      Top = 299
      Width = 75
      Height = 25
      Caption = 'C&onsulta'
      TabOrder = 3
      OnClick = Button3Click
    end
    object DriveComboBox1: TDriveComboBox
      Left = 149
      Top = 32
      Width = 96
      Height = 19
      DirList = DirectoryListBox1
      TabOrder = 4
    end
    object DirectoryListBox1: TDirectoryListBox
      Left = 271
      Top = 2
      Width = 145
      Height = 76
      TabOrder = 5
    end
  end
  object dsDados: TDataSource
    Left = 464
    Top = 224
  end
  object ActionList1: TActionList
    Left = 304
    Top = 104
    object actTransfere: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Transfere'
      Hint = 'Insert'
      ImageIndex = 4
      OnExecute = actTransfereExecute
      OnUpdate = actTransfereUpdate
      DataSource = dsDados
    end
  end
end
