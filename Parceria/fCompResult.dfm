object F_CompResult: TF_CompResult
  Left = 58
  Top = 139
  Caption = 'Producao por Centro'
  ClientHeight = 526
  ClientWidth = 876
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
  OnActivate = FormActivate
  OnClose = FormClose
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  PixelsPerInch = 96
  TextHeight = 13
  object Panel1: TPanel
    Left = 0
    Top = 0
    Width = 876
    Height = 105
    Align = alTop
    TabOrder = 0
    object sbBotaoOk: TSpeedButton
      Left = 636
      Top = 11
      Width = 179
      Height = 22
      Caption = '&Consulta'
      OnClick = sbBotaoOkClick
    end
    object Label1: TLabel
      Left = 69
      Top = -1
      Width = 54
      Height = 13
      Caption = 'P e r i o d o'
    end
    object Label2: TLabel
      Left = 260
      Top = 0
      Width = 37
      Height = 13
      Caption = 'Produto'
    end
    object Label3: TLabel
      Left = 460
      Top = 0
      Width = 40
      Height = 13
      Caption = 'Unidade'
      Visible = False
    end
    object Label5: TLabel
      Left = 14
      Top = 38
      Width = 25
      Height = 13
      Caption = 'Setor'
    end
    object Label6: TLabel
      Left = 182
      Top = 37
      Width = 31
      Height = 13
      Caption = 'Centro'
      Visible = False
    end
    object sbImpDetalhe: TSpeedButton
      Left = 636
      Top = 59
      Width = 179
      Height = 22
      Caption = '&Imprime'
      OnClick = sbImpDetalheClick
    end
    object dtData1: TDateTimePicker
      Left = 9
      Top = 13
      Width = 83
      Height = 21
      Date = 36617.385446527800000000
      Time = 36617.385446527800000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 99
      Top = 13
      Width = 81
      Height = 21
      Date = 36727.385041666690000000
      Time = 36727.385041666690000000
      TabOrder = 1
    end
    object CbProduto: TComboBox
      Left = 251
      Top = 14
      Width = 190
      Height = 21
      TabOrder = 2
      OnChange = CbProdutoChange
    end
    object cbUnidade: TComboBox
      Left = 455
      Top = 13
      Width = 105
      Height = 21
      TabOrder = 3
      Visible = False
      OnChange = cbUnidadeChange
      Items.Strings = (
        'KILOS'
        'ARROBAS')
    end
    object cbSetores: TComboBox
      Left = 5
      Top = 50
      Width = 162
      Height = 21
      TabOrder = 4
      OnEnter = cbSetoresEnter
    end
    object cbCentro: TComboBox
      Left = 179
      Top = 50
      Width = 195
      Height = 21
      TabOrder = 5
      Visible = False
      OnEnter = cbCentroEnter
    end
  end
  object PageControl1: TPageControl
    Left = 0
    Top = 105
    Width = 876
    Height = 421
    ActivePage = TabSheet1
    Align = alTop
    TabOrder = 1
    object TabSheet1: TTabSheet
      Caption = '&Geral'
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox1: TScrollBox
        Left = 0
        Top = 0
        Width = 868
        Height = 393
        Align = alClient
        BevelInner = bvNone
        BevelOuter = bvNone
        BorderStyle = bsNone
        TabOrder = 0
        object DBGCompara: TDBGrid
          Left = 5
          Top = 21
          Width = 828
          Height = 325
          DataSource = DataSource1
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
          Visible = False
          Columns = <
            item
              Expanded = False
              FieldName = 'CENTRO'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'AREA'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'PLANTAS'
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'O_PRODUT'
              Title.Caption = 'Ord.Geral'
              Width = 50
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'R_PRODUT'
              Title.Caption = 'Ord.Setor'
              Width = 50
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'PRODUTIV'
              Title.Caption = 'Produtividade'
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'O_SALDO'
              Title.Caption = 'Ord.Geral'
              Width = 50
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'R_SALDO'
              Title.Caption = 'Ord.Setor'
              Width = 48
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'SALDOTIV'
              Title.Caption = '(Saldo/ha)'
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'O_REDITO'
              Title.Caption = 'Ord.Geral'
              Width = 50
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'R_REDITO'
              Title.Caption = 'Ord.Setor'
              Width = 48
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'REDITIV'
              Title.Caption = '(Redito/ha)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Prod_TOT'
              Title.Caption = 'Produ'#231#227'o'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'PARC_MOB'
              Title.Caption = 'Parceria'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOMOB'
              Title.Caption = 'M.O.(CLT)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOINS'
              Title.Caption = 'Insumos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOOUT'
              Title.Caption = 'Outros Custos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'INVEST'
              Title.Caption = 'Investimento'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Saldo'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Redito'
              Title.Caption = 'Redito(Sdo-Inv)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'NomedoParceiro'
              Visible = True
            end>
        end
      end
    end
    object TabSheet3: TTabSheet
      Caption = '&Setores'
      ImageIndex = 2
      ExplicitLeft = 0
      ExplicitTop = 0
      ExplicitWidth = 0
      ExplicitHeight = 0
      object ScrollBox2: TScrollBox
        Left = 0
        Top = 0
        Width = 868
        Height = 393
        Align = alClient
        BevelInner = bvNone
        BevelOuter = bvNone
        BorderStyle = bsNone
        TabOrder = 0
        object Label7: TLabel
          Left = 8
          Top = 304
          Width = 163
          Height = 13
          Caption = 'T O T A I S    D A   E M P R E S A'
        end
        object Label4: TLabel
          Left = 9
          Top = 4
          Width = 156
          Height = 13
          Caption = 'T O T A I S    P O R   S E T O R '
        end
        object DBGSetores: TDBGrid
          Left = 5
          Top = 21
          Width = 779
          Height = 214
          DataSource = DataSource3
          TabOrder = 0
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
          Visible = False
          Columns = <
            item
              Expanded = False
              FieldName = 'SETOR'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'AREA'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'PLANTAS'
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'O_PRODUT'
              Title.Caption = 'Ordem'
              Width = 36
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'PRODUTIV'
              Title.Caption = 'Produtividade'
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'O_SALDO'
              Title.Caption = 'Ordem'
              Width = 36
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'SALDOTIV'
              Title.Caption = '(Saldo/ha)'
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'O_REDITO'
              Title.Caption = 'Ordem'
              Width = 36
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'REDITIV'
              Title.Caption = '(Redito/ha)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Prod_TOT'
              Title.Caption = 'Produ'#231#227'o'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'PARC_MOB'
              Title.Caption = 'Parceria'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOMOB'
              Title.Caption = 'M.O.(CLT)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOINS'
              Title.Caption = 'Insumos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'CUSTOOUT'
              Title.Caption = 'Outros Custos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'INVEST'
              Title.Caption = 'Investimento'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Saldo'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'Redito'
              Title.Caption = 'Redito(Sdo-Inv)'
              Visible = True
            end>
        end
        object DBGTotal: TDBGrid
          Left = 5
          Top = 320
          Width = 853
          Height = 57
          DataSource = DataSource2
          TabOrder = 1
          TitleFont.Charset = DEFAULT_CHARSET
          TitleFont.Color = clWindowText
          TitleFont.Height = -11
          TitleFont.Name = 'MS Sans Serif'
          TitleFont.Style = []
          Visible = False
          Columns = <
            item
              Expanded = False
              FieldName = 'TAREA'
              Title.Caption = 'AREA'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TPLANTAS'
              Title.Caption = 'PLANTAS'
              Visible = True
            end
            item
              Color = clMoneyGreen
              Expanded = False
              FieldName = 'MeProdutiv'
              Title.Caption = 'Produtividade'
              Visible = True
            end
            item
              Color = clSkyBlue
              Expanded = False
              FieldName = 'MeSaldo'
              Title.Caption = '(Saldo/ha)'
              Visible = True
            end
            item
              Color = clMedGray
              Expanded = False
              FieldName = 'MeRedito'
              Title.Caption = '(Redito/ha)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TPROD_TOT'
              Title.Caption = 'Produ'#231#227'o'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TPARC_MOB'
              Title.Caption = 'Parceria'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TCUSTOMOB'
              Title.Caption = 'M.O.(CLT)'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TCUSTOINS'
              Title.Caption = 'Insumos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TCUSTOOUT'
              Title.Caption = 'Outros Custos'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TINVEST'
              Title.Caption = 'Investimento'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TSALDO'
              Title.Caption = 'Saldo'
              Visible = True
            end
            item
              Expanded = False
              FieldName = 'TREDITO'
              Title.Caption = 'Redito(Sdo-Inv)'
              Visible = True
            end>
        end
      end
    end
  end
  object QrAreas: TADODataSet
    Parameters = <>
    Left = 328
    Top = 72
  end
  object dsGlebas: TDataSource
    Left = 328
    Top = 48
  end
  object QrPLantio: TADODataSet
    Parameters = <>
    Left = 240
    Top = 80
  end
  object RELGLEBA: TADODataSet
    Parameters = <>
    Left = 436
    Top = 73
  end
  object QrRealizado: TADODataSet
    Parameters = <>
    Left = 608
    Top = 96
  end
  object DataSource1: TDataSource
    DataSet = QrRealizado
    Left = 576
    Top = 16
  end
  object DataSource2: TDataSource
    DataSet = QrRealTotal
    Left = 616
    Top = 8
  end
  object QrRealTotal: TADODataSet
    Parameters = <>
    Left = 512
    Top = 88
  end
  object QrRealSetor: TADODataSet
    Parameters = <>
    Left = 72
    Top = 8
  end
  object DataSource3: TDataSource
    DataSet = QrRealSetor
    Left = 592
    Top = 44
  end
  object QrProcesso: TADODataSet
    Parameters = <>
    Left = 160
    Top = 80
  end
  object RELSETOR: TADODataSet
    Parameters = <>
    Left = 296
    Top = 72
  end
end
