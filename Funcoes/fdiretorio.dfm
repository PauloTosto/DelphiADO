object FrmDiretorios: TFrmDiretorios
  Left = 239
  Top = 110
  Caption = 'Diretorios'
  ClientHeight = 208
  ClientWidth = 441
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  KeyPreview = True
  OldCreateOrder = False
  OnActivate = FormActivate
  OnCreate = FormCreate
  OnDeactivate = FormDeactivate
  OnKeyDown = FormKeyDown
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 441
    Height = 208
    Align = alClient
    TabOrder = 0
    object DBGrid1: TDBGrid
      Left = 1
      Top = 0
      Width = 480
      Height = 129
      DataSource = DsDiretorio
      Options = [dgAlwaysShowEditor, dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit, dgMultiSelect]
      ReadOnly = True
      TabOrder = 1
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'MS Sans Serif'
      TitleFont.Style = []
      Columns = <
        item
          ButtonStyle = cbsNone
          Color = clInactiveCaption
          Expanded = False
          FieldName = 'SISTEMA'
          Title.Caption = 'Sistema'
          Width = 131
          Visible = True
        end
        item
          ButtonStyle = cbsNone
          Expanded = False
          FieldName = 'CAMINHO'
          Width = 300
          Visible = True
        end>
    end
    object ProgressBar1: TProgressBar
      Left = 136
      Top = 190
      Width = 150
      Height = 16
      BorderWidth = 2
      TabOrder = 0
      Visible = False
    end
    object DBEdit11: TDBEdit1
      Left = 127
      Top = 144
      Width = 192
      Height = 21
      DataField = 'CAMINHO'
      DataSource = DsDiretorio
      TabOrder = 2
    end
  end
  object DsDiretorio: TDataSource
    DataSet = tblDiretori
    Left = 104
    Top = 48
  end
  object tblDiretori: TTable
    BeforePost = tblDiretoriBeforePost
    DatabaseName = '\Novosis'
    TableName = 'DIRETORI.DBF'
    TableType = ttFoxPro
    Left = 192
    Top = 40
    object tblDiretoriSISTEMA: TStringField
      FieldName = 'SISTEMA'
      Size = 15
    end
    object tblDiretoriCAMINHO: TStringField
      FieldName = 'CAMINHO'
      OnSetText = tblDiretoriCAMINHOSetText
      OnValidate = tblDiretoriCAMINHOValidate
      Size = 25
    end
  end
end
