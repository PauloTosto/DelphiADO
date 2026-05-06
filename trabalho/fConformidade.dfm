object FrmConformidade: TFrmConformidade
  Left = 0
  Top = 62
  Caption = 'Conformidade Dados'
  ClientHeight = 557
  ClientWidth = 920
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  FormStyle = fsMDIChild
  OldCreateOrder = False
  Position = poDesigned
  Visible = True
  OnClose = FormClose
  OnCreate = FormCreate
  PixelsPerInch = 96
  TextHeight = 13
  object MaskEdit3: TMaskEdit
    Left = 271
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 1
    Text = ''
    Visible = False
  end
  object MaskEdit1: TMaskEdit
    Left = 260
    Top = 198
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 4
    Text = ''
    Visible = False
  end
  object MaskEdit2: TMaskEdit
    Left = 260
    Top = 218
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 5
    Text = ''
    Visible = False
  end
  object PnPesquisa: TPanel
    Left = 484
    Top = -3
    Width = 413
    Height = 93
    BorderStyle = bsSingle
    TabOrder = 2
    Visible = False
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 92
    Width = 920
    Height = 465
    ActivePage = tsFolha
    Align = alBottom
    TabOrder = 3
    object tsFolha: TTabSheet
      Caption = 'Produ'#231#227'o Cacau'
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -11
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object pnString: TPanel
        Left = 0
        Top = 0
        Width = 912
        Height = 262
        BevelInner = bvLowered
        BevelWidth = 2
        BorderStyle = bsSingle
        TabOrder = 0
        object Label1: TLabel
          Left = 221
          Top = 4
          Width = 307
          Height = 13
          Caption = 'Atividade Colheita Cacau sem informe de Caixas (mestre/detalhe)'
        end
        object DBGCacauPonto: TDBGrid
          Left = 140
          Top = 22
          Width = 441
          Height = 87
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object DBGCacauDetalhePonto: TDBGrid
          Left = 102
          Top = 112
          Width = 609
          Height = 139
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object Panel3: TPanel
        Left = 0
        Top = 263
        Width = 912
        Height = 174
        Align = alBottom
        Color = clSkyBlue
        ParentBackground = False
        TabOrder = 1
        object Label2: TLabel
          Left = 171
          Top = 3
          Width = 285
          Height = 13
          Caption = 'Lan'#231'amentos Caixa sem correpondencia  no Ponto Semanal'
        end
        object DBGCacauProduto: TDBGrid
          Left = 128
          Top = 20
          Width = 607
          Height = 144
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
    end
    object TabSheet1: TTabSheet
      Caption = 'Insumos'
      ImageIndex = 1
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object Panel2: TPanel
        Left = 0
        Top = 0
        Width = 912
        Height = 268
        BevelInner = bvLowered
        BevelWidth = 2
        BorderStyle = bsSingle
        TabOrder = 0
        object Label3: TLabel
          Left = 333
          Top = 3
          Width = 216
          Height = 13
          Caption = 'Atividade Ponto sem Insumos(mestre/detalhe)'
        end
        object sbTotais: TStatusBar
          Left = 1
          Top = 303
          Width = 80
          Height = 26
          Align = alNone
          Panels = <
            item
              Width = 60
            end>
          Visible = False
        end
        object DBGInsumosPonto: TDBGrid
          Left = 198
          Top = 18
          Width = 510
          Height = 116
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
        object DBGInsumosDetalhePOnto: TDBGrid
          Left = 27
          Top = 140
          Width = 842
          Height = 110
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 2
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
      object Panel4: TPanel
        Left = 0
        Top = 275
        Width = 912
        Height = 162
        Align = alBottom
        Color = clSkyBlue
        ParentBackground = False
        TabOrder = 1
        object Label4: TLabel
          Left = 263
          Top = 0
          Width = 222
          Height = 13
          Caption = 'Insumos Lan'#231'ados Sem Correspondente Ponto'
        end
        object DBGInsumosMovest: TDBGrid
          Left = 0
          Top = 19
          Width = 906
          Height = 143
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
        end
      end
    end
    object TabSheet2: TTabSheet
      Caption = 'Insumos N'#227'o Classificados'
      ImageIndex = 2
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object Panel5: TPanel
        Left = 0
        Top = 0
        Width = 912
        Height = 437
        Align = alClient
        Color = clSkyBlue
        ParentBackground = False
        TabOrder = 0
        object Label5: TLabel
          Left = 263
          Top = 0
          Width = 222
          Height = 13
          Caption = 'Insumos Lan'#231'ados Sem Correspondente Ponto'
        end
        object DBGInsumosNOCLASSIFICADO: TDBGrid
          Left = 1
          Top = 1
          Width = 910
          Height = 394
          Align = alTop
          Options = [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgConfirmDelete, dgCancelOnExit, dgTitleClick, dgTitleHotTrack]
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
  object Panel1: TPanel
    Left = 0
    Top = -7
    Width = 537
    Height = 101
    TabOrder = 0
    object sbConsulta: TSpeedButton
      Left = 299
      Top = 8
      Width = 85
      Height = 19
      Caption = 'C&onsulta'
      OnClick = sbConsultaClick
    end
    object sbSaida: TSpeedButton
      Left = 390
      Top = 8
      Width = 85
      Height = 19
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object spMonta: TSpeedButton
      Left = 390
      Top = 27
      Width = 85
      Height = 19
      Caption = '&Filtro'
      Visible = False
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 391
      Top = 47
      Width = 85
      Height = 19
      Caption = '&Limpa Filtros'
      Visible = False
      OnClick = sbLimpaFiltroClick
    end
    object sbExcel: TSpeedButton
      Left = 447
      Top = 70
      Width = 80
      Height = 22
      Caption = 'E&xcel'
      Enabled = False
      OnClick = sbExcelClick
    end
    object dtData1: TDateTimePicker
      Left = 15
      Top = 15
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 113
      Top = 15
      Width = 81
      Height = 21
      Date = 37348.559456828700000000
      Time = 37348.559456828700000000
      TabOrder = 1
    end
    object rbAtualiza: TRadioGroup
      Left = 15
      Top = 42
      Width = 132
      Height = 54
      Caption = 'Atualiza'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'N'#227'o'
        'Sim')
      TabOrder = 2
    end
    object SearchBox1: TSearchBox
      Left = 153
      Top = 72
      Width = 102
      Height = 21
      TabOrder = 3
      Visible = False
      OnChange = SearchBox1Change
    end
    object SearchBox2: TSearchBox
      Left = 264
      Top = 73
      Width = 112
      Height = 21
      TabOrder = 4
      Visible = False
      OnChange = SearchBox2Change
    end
    object LinkLabel1: TLinkLabel
      Left = 155
      Top = 54
      Width = 32
      Height = 17
      Caption = 'Setor:'
      TabOrder = 5
      Visible = False
    end
    object LinkLabel2: TLinkLabel
      Left = 267
      Top = 56
      Width = 101
      Height = 17
      Caption = 'Grupo de Atividade: '
      TabOrder = 6
      Visible = False
    end
  end
  object SaveDialog1: TSaveDialog
    Left = 520
    Top = 8
  end
  object dsCacauPonto: TDataSource
    Left = 688
    Top = 16
  end
  object dsCacauDetalhePonto: TDataSource
    Left = 736
    Top = 32
  end
  object dsInsumosMovest: TDataSource
    Left = 616
    Top = 32
  end
  object dsInsumosDetalhePonto: TDataSource
    Left = 568
    Top = 56
  end
  object dsCacauProduto: TDataSource
    Left = 584
    Top = 65528
  end
  object dsInsumosPonto: TDataSource
    Left = 704
    Top = 56
  end
  object dsInsumosNOCLASSIFICADO: TDataSource
    Left = 608
    Top = 16
  end
end
