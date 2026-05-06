object FrmFiltroEstMov_entrada: TFrmFiltroEstMov_entrada
  Left = 321
  Top = 106
  Caption = 'Lancamentos Estoque - ENTRADAS'
  ClientHeight = 412
  ClientWidth = 378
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
    Left = -14
    Top = 0
    Width = 392
    Height = 137
    TabOrder = 0
    object Label1: TLabel
      Left = 35
      Top = 7
      Width = 73
      Height = 13
      Caption = 'Periodo Mensal'
    end
    object spMonta: TSpeedButton
      Left = 241
      Top = 29
      Width = 127
      Height = 21
      Caption = '&Filtro'
      OnClick = spMontaClick
    end
    object sbLimpaFiltro: TSpeedButton
      Left = 242
      Top = 53
      Width = 127
      Height = 21
      Caption = '&Limpa Filtros'
      OnClick = sbLimpaFiltroClick
    end
    object sbSaida: TSpeedButton
      Left = 241
      Top = 5
      Width = 127
      Height = 21
      Caption = '&Saida'
      OnClick = sbSaidaClick
    end
    object sbConsulta: TSpeedButton
      Left = 242
      Top = 76
      Width = 127
      Height = 21
      Caption = '&Consulta'
      OnClick = sbConsultaClick
    end
    object sbRecalcula: TSpeedButton
      Left = 242
      Top = 100
      Width = 127
      Height = 21
      Caption = '&Recalcula'
      Visible = False
    end
    object dtData1: TDateTimePicker
      Left = 26
      Top = 21
      Width = 83
      Height = 21
      Date = 36617.000000000000000000
      Time = 36617.000000000000000000
      TabOrder = 0
    end
    object dtData2: TDateTimePicker
      Left = 123
      Top = 21
      Width = 83
      Height = 21
      Date = 37274.000000000000000000
      Time = 0.626531365698610900
      TabOrder = 1
    end
  end
  object MaskEdit1: TMaskEdit
    Left = 98
    Top = 168
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    MaxLength = 60
    TabOrder = 1
    Text = ''
  end
  object MaskEdit2: TMaskEdit
    Left = 98
    Top = 195
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 2
    Text = ''
  end
  object MaskEdit3: TMaskEdit
    Left = 101
    Top = 225
    Width = 277
    Height = 21
    CharCase = ecUpperCase
    TabOrder = 3
    Text = ''
  end
  object CBValor: TComboBox
    Left = 154
    Top = 336
    Width = 77
    Height = 21
    TabOrder = 4
    Items.Strings = (
      '> Maior'
      '< Menor'
      '= Igual')
  end
  object cbTransferencia: TComboBox
    Left = 154
    Top = 371
    Width = 180
    Height = 21
    TabOrder = 5
    Items.Strings = (
      '* Normal'
      '- Sem Transferencias'
      '= S'#243' as Transferencias')
  end
  object DsMovEst: TDataSource
    Left = 168
    Top = 248
  end
  object adoMovest: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 184
    Top = 208
    object adoMovestid: TIntegerField
      FieldName = 'id'
    end
    object adoMovestdata: TDateField
      FieldName = 'data'
    end
    object adoMovestcod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object adoMovesttipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object adoMovestquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object adoMovestpunit: TBCDField
      FieldName = 'punit'
      Precision = 19
    end
    object adoMovestdeposito: TStringField
      FieldName = 'deposito'
      FixedChar = True
      Size = 2
    end
    object adoMovestforn: TStringField
      FieldName = 'forn'
      OnGetText = adoMovestfornGetText
      FixedChar = True
      Size = 25
    end
    object adoMovestsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object adoMovestgleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object adoMovestquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object adoMovestvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object adoMovestdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 15
    end
    object adoMovestdatac: TDateField
      FieldName = 'datac'
    end
    object adoMovesttipo2: TStringField
      FieldName = 'tipo2'
      FixedChar = True
      Size = 1
    end
    object adoMovestcodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object adoMovesttipo_cat: TStringField
      FieldName = 'tipo_cat'
      FixedChar = True
      Size = 1
    end
    object adoMovestprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 3
    end
    object adoMovestnum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object adoMovestcentro: TStringField
      FieldName = 'centro'
      FixedChar = True
      Size = 8
    end
    object adoMovestobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object adoMovestmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object adoMovestquant_pa: TBCDField
      FieldName = 'quant_pa'
      Precision = 19
    end
    object adoMovestquant_fr: TBCDField
      FieldName = 'quant_fr'
      Precision = 19
    end
    object adoMovestvlr_pa: TBCDField
      FieldName = 'vlr_pa'
      Precision = 19
    end
    object adoMovestvlr_fr: TBCDField
      FieldName = 'vlr_fr'
      Precision = 19
    end
    object adoMovestmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object adoMovestnumero: TBCDField
      FieldName = 'numero'
      Precision = 19
    end
    object adoMovestUNID_COD: TStringField
      FieldKind = fkLookup
      FieldName = 'UNID_COD'
      LookupDataSet = AdoQrCadEst
      LookupKeyFields = 'cod'
      LookupResultField = 'unid'
      KeyFields = 'cod'
      Lookup = True
    end
  end
  object AdoQrCadEst: TADODataSet
    CursorType = ctStatic
    CommandText = 'select cod, desc,unid from cadest'
    Parameters = <>
    Left = 32
    Top = 328
    object AdoQrCadEstcod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object AdoQrCadEstdesc: TStringField
      FieldName = 'desc'
      FixedChar = True
      Size = 40
    end
    object AdoQrCadEstunid: TStringField
      FieldName = 'unid'
      FixedChar = True
      Size = 3
    end
  end
end
