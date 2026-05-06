object FrmGrupoServico: TFrmGrupoServico
  Left = 0
  Top = 0
  Caption = 'Grupo Servi'#231'os (CONFORMIDADE) '
  ClientHeight = 389
  ClientWidth = 484
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'Tahoma'
  Font.Style = []
  OldCreateOrder = False
  Visible = True
  OnActivate = FormActivate
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 484
    Height = 137
    Align = alTop
    TabOrder = 0
    ExplicitWidth = 450
    object DBGrid1: TDBGrid
      Left = 17
      Top = 11
      Width = 354
      Height = 120
      Options = [dgEditing, dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgConfirmDelete, dgCancelOnExit]
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel2: TPanel
    Left = 0
    Top = 137
    Width = 484
    Height = 216
    Align = alTop
    TabOrder = 1
    ExplicitWidth = 450
    object Label1: TLabel
      Left = 20
      Top = 8
      Width = 109
      Height = 13
      Caption = 'Servi'#231'os Relacionados '
    end
    object DBGrid2: TDBGrid
      Left = 6
      Top = 27
      Width = 467
      Height = 172
      ReadOnly = True
      TabOrder = 0
      TitleFont.Charset = DEFAULT_CHARSET
      TitleFont.Color = clWindowText
      TitleFont.Height = -11
      TitleFont.Name = 'Tahoma'
      TitleFont.Style = []
    end
  end
  object Panel3: TPanel
    Left = 0
    Top = 346
    Width = 484
    Height = 43
    Align = alBottom
    TabOrder = 2
    Visible = False
    ExplicitWidth = 450
    object btnConfirme: TButton
      Left = 52
      Top = 10
      Width = 91
      Height = 25
      Caption = '&Ok  '
      ModalResult = 1
      TabOrder = 0
    end
    object btnCancele: TButton
      Left = 152
      Top = 10
      Width = 91
      Height = 25
      Caption = 'Canc&ele'
      ModalResult = 2
      TabOrder = 1
    end
  end
  object dsMestre: TDataSource
    Left = 104
    Top = 48
  end
  object dsDetalhe: TDataSource
    Left = 232
    Top = 24
  end
end
