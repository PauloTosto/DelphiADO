object FrmFiltroEstTransf_old: TFrmFiltroEstTransf_old
  Left = 321
  Top = 106
  Caption = 'Lancamentos Estoque '
  ClientHeight = 442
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
      Date = 37274.626531365700000000
      Time = 37274.626531365700000000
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
  object EDValor: TEditNum
    Left = 249
    Top = 336
    Width = 121
    Height = 21
    Decimal = 2
    Format = ffFixed
    TabOrder = 5
  end
  object cbPesqMaterial: TComboBox
    Left = 95
    Top = 371
    Width = 270
    Height = 21
    TabOrder = 6
  end
  object DsSaida: TDataSource
    Left = 64
    Top = 240
  end
  object DsEntrada: TDataSource
    Left = 168
    Top = 248
  end
  object adoMovestEntrada: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from movest where id = 0'
    Parameters = <>
    Left = 208
    Top = 392
    object adoMovestEntradaid: TIntegerField
      FieldName = 'id'
    end
    object adoMovestEntradadata: TDateField
      FieldName = 'data'
    end
    object adoMovestEntradacod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object adoMovestEntradatipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object adoMovestEntradaquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object adoMovestEntradapunit: TBCDField
      FieldName = 'punit'
      Precision = 19
    end
    object adoMovestEntradadeposito: TStringField
      FieldName = 'deposito'
      FixedChar = True
      Size = 2
    end
    object adoMovestEntradaforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 25
    end
    object adoMovestEntradasetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object adoMovestEntradagleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object adoMovestEntradaquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object adoMovestEntradavalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object adoMovestEntradadoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 15
    end
    object adoMovestEntradadatac: TDateField
      FieldName = 'datac'
    end
    object adoMovestEntradatipo2: TStringField
      FieldName = 'tipo2'
      FixedChar = True
      Size = 1
    end
    object adoMovestEntradacodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object adoMovestEntradatipo_cat: TStringField
      FieldName = 'tipo_cat'
      FixedChar = True
      Size = 1
    end
    object adoMovestEntradaprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 3
    end
    object adoMovestEntradanum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object adoMovestEntradacentro: TStringField
      FieldName = 'centro'
      FixedChar = True
      Size = 8
    end
    object adoMovestEntradaobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object adoMovestEntradamov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object adoMovestEntradaquant_pa: TBCDField
      FieldName = 'quant_pa'
      Precision = 19
    end
    object adoMovestEntradaquant_fr: TBCDField
      FieldName = 'quant_fr'
      Precision = 19
    end
    object adoMovestEntradavlr_pa: TBCDField
      FieldName = 'vlr_pa'
      Precision = 19
    end
    object adoMovestEntradavlr_fr: TBCDField
      FieldName = 'vlr_fr'
      Precision = 19
    end
    object adoMovestEntradamuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object adoMovestEntradanumero: TBCDField
      FieldName = 'numero'
      Precision = 19
    end
  end
  object adoMovestSaida: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from movest where id = 0'
    Parameters = <>
    Left = 56
    Top = 368
    object adoMovestSaidaid: TIntegerField
      FieldName = 'id'
    end
    object adoMovestSaidadata: TDateField
      FieldName = 'data'
    end
    object adoMovestSaidacod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object adoMovestSaidatipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object adoMovestSaidaquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object adoMovestSaidapunit: TBCDField
      FieldName = 'punit'
      Precision = 19
    end
    object adoMovestSaidadeposito: TStringField
      FieldName = 'deposito'
      FixedChar = True
      Size = 2
    end
    object adoMovestSaidaforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 25
    end
    object adoMovestSaidasetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object adoMovestSaidagleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object adoMovestSaidaquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object adoMovestSaidavalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object adoMovestSaidadoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 15
    end
    object adoMovestSaidadatac: TDateField
      FieldName = 'datac'
    end
    object adoMovestSaidatipo2: TStringField
      FieldName = 'tipo2'
      FixedChar = True
      Size = 1
    end
    object adoMovestSaidacodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object adoMovestSaidatipo_cat: TStringField
      FieldName = 'tipo_cat'
      FixedChar = True
      Size = 1
    end
    object adoMovestSaidaprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 3
    end
    object adoMovestSaidanum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object adoMovestSaidacentro: TStringField
      FieldName = 'centro'
      FixedChar = True
      Size = 8
    end
    object adoMovestSaidaobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object adoMovestSaidamov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object adoMovestSaidaquant_pa: TBCDField
      FieldName = 'quant_pa'
      Precision = 19
    end
    object adoMovestSaidaquant_fr: TBCDField
      FieldName = 'quant_fr'
      Precision = 19
    end
    object adoMovestSaidavlr_pa: TBCDField
      FieldName = 'vlr_pa'
      Precision = 19
    end
    object adoMovestSaidavlr_fr: TBCDField
      FieldName = 'vlr_fr'
      Precision = 19
    end
    object adoMovestSaidamuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object adoMovestSaidanumero: TBCDField
      FieldName = 'numero'
      Precision = 19
    end
  end
end
