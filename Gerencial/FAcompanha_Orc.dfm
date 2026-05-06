object FrmAcompanha_Orc: TFrmAcompanha_Orc
  Left = 194
  Top = 108
  Caption = 'Relatorio Trabalhos nos Setores'
  ClientHeight = 718
  ClientWidth = 933
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poScreenCenter
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 933
    Height = 72
    Align = alTop
    TabOrder = 1
    object Label1: TLabel
      Left = 15
      Top = 13
      Width = 113
      Height = 13
      Caption = 'Per'#237'odo do  Relatorio...:'
    end
    object sbExcel2: TSpeedButton
      Left = 316
      Top = 9
      Width = 223
      Height = 25
      Caption = '&Consulta'
      OnClick = sbExcel2Click
    end
    object Label2: TLabel
      Left = 15
      Top = 41
      Width = 66
      Height = 13
      Caption = 'Peq.Empresa:'
    end
    object medDataDe: TMaskEdit
      Left = 134
      Top = 9
      Width = 76
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 0
      Text = '  /  /    '
    end
    object medDataAte: TMaskEdit
      Left = 224
      Top = 9
      Width = 71
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 1
      Text = '  /  /    '
    end
    object cbSetores: TComboBox
      Left = 84
      Top = 36
      Width = 162
      Height = 21
      TabOrder = 2
      OnEnter = cbSetoresEnter
    end
    object RadioGroup1: TRadioGroup
      Left = 631
      Top = 0
      Width = 162
      Height = 66
      Caption = 'Exibir'
      ItemIndex = 0
      Items.Strings = (
        'Listagem'
        'Listagem + Detalhes'
        'Listagem + Totais')
      TabOrder = 3
      OnClick = RadioGroup1Click
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 72
    Width = 933
    Height = 646
    ActivePage = tsTrabalhadores
    Align = alClient
    MultiLine = True
    PopupMenu = PopupMenu1
    ScrollOpposite = True
    TabOrder = 0
    Visible = False
    object tsTrabalhadores: TTabSheet
      Caption = 'Trabalho'
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object pnDetalhe_trab: TPanel
        Left = 0
        Top = 375
        Width = 925
        Height = 245
        Align = alTop
        BevelInner = bvRaised
        BevelKind = bkFlat
        ParentColor = True
        TabOrder = 0
        TabStop = True
        Visible = False
        object Label4: TLabel
          Left = 457
          Top = 9
          Width = 40
          Height = 13
          Caption = 'Titulares'
        end
        object Label5: TLabel
          Left = 456
          Top = 130
          Width = 32
          Height = 13
          Caption = 'Apoios'
        end
        object Label6: TLabel
          Left = 3
          Top = 9
          Width = 76
          Height = 13
          Caption = 'Modelo/Servi'#231'o'
        end
        object Label8: TLabel
          Left = 7
          Top = 24
          Width = 39
          Height = 13
          Caption = 'TOTAIS'
        end
        object DBGTrabalhadores: TDBGrid
          Left = 456
          Top = 22
          Width = 456
          Height = 100
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          ReadOnly = True
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object DBGTrabProv: TDBGrid
          Left = 456
          Top = 146
          Width = 456
          Height = 81
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          ReadOnly = True
          TabOrder = 2
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object DBGCusto: TDBGrid
          Tag = 1
          Left = 1
          Top = 23
          Width = 449
          Height = 206
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          PopupMenu = PopupMenu1
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object Panel4: TPanel
        Left = 0
        Top = 0
        Width = 925
        Height = 375
        Align = alTop
        TabOrder = 1
        object DBGrid1: TDBGrid
          Left = 1
          Top = 1
          Width = 923
          Height = 345
          Align = alTop
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object pnTotal_Trab: TPanel
        Left = 0
        Top = 418
        Width = 925
        Height = 200
        Align = alBottom
        BevelInner = bvRaised
        BevelKind = bkFlat
        BevelOuter = bvLowered
        TabOrder = 2
        object Label3: TLabel
          Left = 7
          Top = 18
          Width = 39
          Height = 13
          Caption = 'TOTAIS'
        end
        object DBGTrabTotais: TDBGrid
          Tag = 2
          Left = 50
          Top = 43
          Width = 626
          Height = 140
          TabStop = False
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines]
          PopupMenu = PopupMenu1
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object rgTotal_Trab: TRadioGroup
          Left = 53
          Top = 4
          Width = 297
          Height = 34
          Columns = 2
          ItemIndex = 0
          Items.Strings = (
            'Tipo Lanc.'
            'Categoria')
          TabOrder = 1
          OnClick = rgTotal_TrabClick
        end
      end
    end
    object tsAlmoxarifado: TTabSheet
      Caption = 'Insumos Almoxarifado'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object DBGMateriais: TDBGrid
        Tag = 3
        Left = 0
        Top = 0
        Width = 925
        Height = 435
        Align = alTop
        Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgTitleClick, dgTitleHotTrack]
        PopupMenu = PopupMenu1
        TabOrder = 0
        TitleFont.Charset = DEFAULT_CHARSET
        TitleFont.Color = clWindowText
        TitleFont.Height = -11
        TitleFont.Name = 'MS Sans Serif'
        TitleFont.Style = []
      end
      object pnTotal_Materiais: TPanel
        Left = 0
        Top = 418
        Width = 925
        Height = 200
        Align = alBottom
        BevelInner = bvRaised
        BevelKind = bkFlat
        BevelOuter = bvLowered
        TabOrder = 1
        object Label7: TLabel
          Left = 7
          Top = 18
          Width = 39
          Height = 13
          Caption = 'TOTAIS'
        end
        object DBGMateriaisTotal: TDBGrid
          Tag = 4
          Left = 50
          Top = 43
          Width = 626
          Height = 140
          TabStop = False
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines]
          PopupMenu = PopupMenu1
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object rgTotal_Material: TRadioGroup
          Left = 53
          Top = 4
          Width = 297
          Height = 34
          Columns = 2
          ItemIndex = 0
          Items.Strings = (
            'Tipo Lanc.'
            'Material')
          TabOrder = 1
          OnClick = rgTotal_MaterialClick
        end
      end
    end
    object tsInsumosDiretos: TTabSheet
      Caption = 'Lan'#231'amentos Gerencial'
      ImageIndex = 2
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object Panel2: TPanel
        Left = 0
        Top = 0
        Width = 925
        Height = 383
        Align = alTop
        TabOrder = 0
        object DBGInsumosDiretos: TDBGrid
          Tag = 5
          Left = 1
          Top = 1
          Width = 923
          Height = 344
          Align = alTop
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          PopupMenu = PopupMenu1
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object pnDetalhe_insumos: TPanel
        Left = 0
        Top = 383
        Width = 925
        Height = 300
        Align = alTop
        TabOrder = 1
        Visible = False
        object DBGInsumosDetalhes: TDBGrid
          Tag = 6
          Left = 25
          Top = 2
          Width = 786
          Height = 167
          TabStop = False
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines]
          PopupMenu = PopupMenu1
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object pnTotal_Insumos: TPanel
        Left = 0
        Top = 418
        Width = 925
        Height = 200
        Align = alBottom
        BevelInner = bvRaised
        BevelKind = bkFlat
        BevelOuter = bvLowered
        TabOrder = 2
        object Label9: TLabel
          Left = 7
          Top = 18
          Width = 39
          Height = 13
          Caption = 'TOTAIS'
        end
        object DBGInsumosDiretosTotais: TDBGrid
          Tag = 7
          Left = 50
          Top = 43
          Width = 626
          Height = 140
          TabStop = False
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines]
          PopupMenu = PopupMenu1
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object rbTotais_Tipos: TRadioGroup
          Left = 53
          Top = 4
          Width = 375
          Height = 34
          Columns = 3
          ItemIndex = 0
          Items.Strings = (
            'Tipo Lanc.'
            'Origem'
            'Classifica'#231#227'o')
          TabOrder = 1
          OnClick = rbTotais_TiposClick
        end
      end
    end
    object tsResumo: TTabSheet
      Caption = '&Resumo'
      ImageIndex = 3
      TabVisible = False
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object Panel6: TPanel
        Left = 0
        Top = 0
        Width = 925
        Height = 416
        Align = alTop
        TabOrder = 0
        object DBGResumo: TDBGrid
          Left = 1
          Top = 1
          Width = 923
          Height = 381
          Align = alTop
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTitleClick, dgTitleHotTrack]
          ReadOnly = True
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
    end
  end
  object OpenDialog1: TOpenDialog
    DefaultExt = 'XLS'
    FileName = 'C:\PROJ_2002\DELPHI6\_QSQL350.DBF'
    FilterIndex = 0
    Options = [ofHideReadOnly, ofExtensionDifferent, ofEnableSizing]
    Left = 632
    Top = 72
  end
  object DataSource1: TDataSource
    Left = 504
    Top = 192
  end
  object DataSource2: TDataSource
    Left = 568
    Top = 286
  end
  object DataSource3: TDataSource
    Left = 616
    Top = 222
  end
  object DataSource4: TDataSource
    Left = 656
    Top = 254
  end
  object DsMateriais: TDataSource
    Left = 476
    Top = 136
  end
  object DsMateriaisTotal: TDataSource
    Left = 468
    Top = 280
  end
  object DsTrabTotais: TDataSource
    Left = 492
    Top = 328
  end
  object dsInsumosDiretos: TDataSource
    Left = 300
    Top = 280
  end
  object dsInsumosDiretosTotais: TDataSource
    Left = 236
    Top = 224
  end
  object DsInsumosDetalhes: TDataSource
    Left = 92
    Top = 208
  end
  object DsResumo: TDataSource
    Left = 124
    Top = 344
  end
  object PopupMenu1: TPopupMenu
    Left = 324
    Top = 368
    object Excel1: TMenuItem
      Caption = 'Excel'
      OnClick = Excel1Click
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 568
    Top = 48
  end
end
