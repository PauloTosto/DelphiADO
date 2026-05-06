object FrmCLTSEFIP: TFrmCLTSEFIP
  Left = 192
  Top = 107
  Caption = 'MOVIMENTACAO SEFIP '
  ClientHeight = 322
  ClientWidth = 714
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  Position = poScreenCenter
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  OnDeactivate = FormDeactivate
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 714
    Height = 322
    Align = alClient
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 13
      Top = 28
      Width = 627
      Height = 153
      DataSource = dsOBSSEFIP
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      OnExit = DBGrid1Exit
    end
    object DBCBSEFIP: TDBComboBox
      Left = 216
      Top = 80
      Width = 232
      Height = 21
      TabOrder = 1
      Visible = False
    end
    object ToolBar1: TToolBar
      Left = 651
      Top = 1
      Width = 62
      Height = 320
      Align = alRight
      ButtonHeight = 21
      ButtonWidth = 48
      Caption = 'ToolBar1'
      ParentShowHint = False
      ShowCaptions = True
      ShowHint = True
      TabOrder = 2
      object ToolInserte: TToolButton
        Left = 0
        Top = 0
        Action = DataSetInsert1
        Grouped = True
      end
      object ToolButton2: TToolButton
        Left = 0
        Top = 0
        Width = 8
        Caption = 'ToolButton2'
        ImageIndex = 14
        Wrap = True
        Style = tbsSeparator
      end
      object ToolEditar: TToolButton
        Left = 0
        Top = 29
        Action = DataSetEdit1
      end
      object ToolButton4: TToolButton
        Left = 0
        Top = 29
        Width = 8
        Caption = 'ToolButton4'
        ImageIndex = 11
        Wrap = True
        Style = tbsSeparator
      end
      object ToolDelete: TToolButton
        Left = 0
        Top = 58
        Action = DataSetDelete1
      end
      object ToolButton6: TToolButton
        Left = 0
        Top = 58
        Width = 8
        Caption = 'ToolButton6'
        ImageIndex = 12
        Wrap = True
        Style = tbsSeparator
      end
      object ToolConfirma: TToolButton
        Left = 0
        Top = 87
        Action = DataSetPost1
      end
      object ToolButton8: TToolButton
        Left = 0
        Top = 87
        Width = 8
        Caption = 'ToolButton8'
        ImageIndex = 18
        Wrap = True
        Style = tbsSeparator
      end
      object ToolCancela: TToolButton
        Left = 0
        Top = 116
        Action = DataSetCancel1
      end
      object ToolButton10: TToolButton
        Left = 0
        Top = 116
        Width = 8
        Caption = 'ToolButton10'
        ImageIndex = 16
        Wrap = True
        Style = tbsSeparator
      end
      object ToolConsulta: TToolButton
        Left = 0
        Top = 145
        Action = Consulta
        Visible = False
      end
      object ToolButton12: TToolButton
        Left = 0
        Top = 145
        Width = 8
        Caption = 'ToolButton12'
        ImageIndex = 15
        Wrap = True
        Style = tbsSeparator
      end
      object ToolSair: TToolButton
        Left = 0
        Top = 174
        Action = Sair
      end
      object ToolButton1: TToolButton
        Left = 48
        Top = 174
        Width = 8
        Caption = 'ToolButton1'
        ImageIndex = 0
        Style = tbsSeparator
      end
    end
  end
  object dsOBSSEFIP: TDataSource
    Left = 88
    Top = 186
  end
  object ActionList1: TActionList
    Left = 144
    Top = 72
    object DataSetEdit1: TDataSetEdit
      Category = 'Dataset'
      Caption = '&Editar'
      Hint = 'Editar'
      ImageIndex = 10
      ShortCut = 16453
      OnExecute = DataSetEdit1Execute
      OnUpdate = DataSetEdit1Update
      DataSource = dsOBSSEFIP
    end
    object DataSetInsert1: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Novo'
      Hint = 'Incluir '
      ImageIndex = 13
      ShortCut = 16462
      OnExecute = DataSetInsert1Execute
      OnUpdate = DataSetInsert1Update
      DataSource = dsOBSSEFIP
    end
    object DataSetDelete1: TDataSetDelete
      Category = 'Dataset'
      Caption = '&Delete'
      Hint = 'Excluir'
      ImageIndex = 11
      ShortCut = 16452
      OnExecute = DataSetDelete1Execute
      OnUpdate = DataSetDelete1Update
      DataSource = dsOBSSEFIP
    end
    object DataSetPost1: TDataSetPost
      Category = 'Dataset'
      Caption = '&Confirme'
      Hint = 'Confirmar'
      ImageIndex = 17
      ShortCut = 16451
      OnExecute = DataSetPost1Execute
      OnUpdate = DataSetPost1Update
      DataSource = dsOBSSEFIP
    end
    object DataSetCancel1: TDataSetCancel
      Category = 'Dataset'
      Caption = 'Cancela'
      Hint = 'Cancelar'
      ImageIndex = 15
      ShortCut = 8238
      OnExecute = DataSetCancel1Execute
      OnUpdate = DataSetCancel1Update
      DataSource = dsOBSSEFIP
    end
    object Consulta: TDataSetInsert
      Category = 'Dataset'
      Caption = 'C&onsulta'
      Hint = 'Consulta'
      ShortCut = 16463
      OnExecute = ConsultaExecute
      OnUpdate = ConsultaUpdate
      DataSource = dsOBSSEFIP
    end
    object Sair: TDataSetInsert
      Category = 'Dataset'
      Caption = '&Sair'
      OnExecute = SairExecute
      OnUpdate = SairUpdate
      DataSource = dsOBSSEFIP
    end
  end
end
