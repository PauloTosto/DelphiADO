inherited frmSelPar: TfrmSelPar
  Left = 152
  Top = 72
  Hint = 'M'#225'scara de Selec'#227'o para  Registros de Parceiros Agr'#237'cola'
  Caption = ' Parceiros  '
  ClientHeight = 297
  ClientWidth = 425
  KeyPreview = True
  OnCreate = FormCreate
  OnDestroy = FormDestroy
  OnKeyPress = FormKeyPress
  ExplicitWidth = 431
  ExplicitHeight = 325
  PixelsPerInch = 96
  TextHeight = 13
  inherited Panel1: TPanel
    Top = 216
    Width = 425
    Height = 81
    TabOrder = 1
    ExplicitTop = 216
    ExplicitWidth = 425
    ExplicitHeight = 81
    inherited btnFecha: TBitBtn
      Top = 27
      Hint = 'Cancela consulta e retorna ao menu principal'
      Caption = '&Cancela'
      ParentShowHint = False
      ShowHint = True
      TabOrder = 2
      ExplicitTop = 27
    end
    inherited btnTela: TBitBtn
      Top = 27
      Hint = 'Consulta Parceiros Conforme Filtro'
      Caption = 'Co&nsulta '
      ParentShowHint = False
      ShowHint = True
      TabOrder = 0
      OnClick = btnTelaClick
      ExplicitTop = 27
    end
    inherited btnImp: TBitBtn
      Top = 27
      Hint = 'Imprime Contrato'
      Caption = '&Impressora'
      Enabled = False
      ParentShowHint = False
      ShowHint = True
      TabOrder = 1
      ExplicitTop = 27
    end
  end
  inherited Panel2: TPanel
    Width = 422
    Height = 192
    Align = alNone
    TabOrder = 0
    ExplicitWidth = 422
    ExplicitHeight = 192
    object Label1: TLabel
      Left = 16
      Top = 15
      Width = 89
      Height = 13
      Caption = 'Cadastrados entre:'
    end
    object Label2: TLabel
      Left = 208
      Top = 15
      Width = 6
      Height = 13
      Caption = 'e'
    end
    object Label3: TLabel
      Left = 16
      Top = 48
      Width = 89
      Height = 13
      Caption = 'Vencimento  entre:'
    end
    object Label4: TLabel
      Left = 208
      Top = 48
      Width = 6
      Height = 13
      Caption = 'e'
    end
    object Label5: TLabel
      Left = 16
      Top = 79
      Width = 87
      Height = 13
      Caption = 'Contratados entre:'
    end
    object Label6: TLabel
      Left = 208
      Top = 79
      Width = 6
      Height = 13
      Caption = 'e'
    end
    object medDataDe: TMaskEdit
      Left = 120
      Top = 15
      Width = 65
      Height = 21
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 0
      Text = '  /  /  '
      OnExit = medDataDeExit
    end
    object medDataAte: TMaskEdit
      Left = 240
      Top = 15
      Width = 65
      Height = 21
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 1
      Text = '  /  /  '
      OnEnter = medDataAteEnter
      OnExit = medDataAteExit
    end
    object RadioGroup1: TRadioGroup
      Left = 4
      Top = 137
      Width = 383
      Height = 66
      BiDiMode = bdRightToLeft
      Caption = 'Ordem'
      Columns = 2
      ItemIndex = 0
      Items.Strings = (
        'Codigo'
        'Nome')
      ParentBiDiMode = False
      TabOrder = 6
    end
    object medVencDe: TMaskEdit
      Left = 120
      Top = 48
      Width = 65
      Height = 21
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 2
      Text = '  /  /  '
    end
    object medVencAte: TMaskEdit
      Left = 240
      Top = 48
      Width = 65
      Height = 21
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 3
      Text = '  /  /  '
      OnExit = medVencAteExit
    end
    object medCtoDE: TMaskEdit
      Left = 120
      Top = 79
      Width = 65
      Height = 21
      Enabled = False
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 4
      Text = '  /  /  '
    end
    object medCtoAte: TMaskEdit
      Left = 240
      Top = 79
      Width = 65
      Height = 21
      Enabled = False
      EditMask = '99/99/99;1;_'
      MaxLength = 8
      TabOrder = 5
      Text = '  /  /  '
    end
  end
  object dsCto: TDataSource
    Left = 10
    Top = 218
  end
  object dsFamilia: TDataSource
    Left = 112
  end
  object dsParc: TDataSource
    Left = 85
    Top = 155
  end
  object dsProducao: TDataSource
    Left = 136
    Top = 113
  end
  object PARCEIRO: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from parceiro where id = 0'
    Parameters = <>
    Left = 40
    Top = 120
    object PARCEIROid: TIntegerField
      FieldName = 'id'
    end
    object PARCEIROcod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object PARCEIROnome: TStringField
      FieldName = 'nome'
      FixedChar = True
      Size = 45
    end
    object PARCEIROdata: TDateField
      FieldName = 'data'
    end
    object PARCEIROcident: TStringField
      FieldName = 'cident'
      FixedChar = True
      Size = 15
    end
    object PARCEIROcpf: TStringField
      FieldName = 'cpf'
      FixedChar = True
      Size = 14
    end
    object PARCEIROnasc: TDateField
      FieldName = 'nasc'
    end
    object PARCEIRObaixa: TDateField
      FieldName = 'baixa'
    end
    object PARCEIROgleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object PARCEIROfamilia: TBCDField
      FieldName = 'familia'
      Precision = 19
    end
    object PARCEIROagreg: TBCDField
      FieldName = 'agreg'
      Precision = 19
    end
    object PARCEIROmobativa: TBCDField
      FieldName = 'mobativa'
      Precision = 19
    end
    object PARCEIROcarttrab: TStringField
      FieldName = 'carttrab'
      FixedChar = True
      Size = 15
    end
    object PARCEIROresid: TStringField
      FieldName = 'resid'
      FixedChar = True
      Size = 45
    end
    object PARCEIROecivil: TStringField
      FieldName = 'ecivil'
      FixedChar = True
      Size = 1
    end
  end
  object CONTRATO: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from contrato where id =0'
    Parameters = <>
    Left = 224
    Top = 120
    object CONTRATOid: TIntegerField
      FieldName = 'id'
    end
    object CONTRATOdata: TDateField
      FieldName = 'data'
    end
    object CONTRATOncontra: TStringField
      FieldName = 'ncontra'
      FixedChar = True
      Size = 4
    end
    object CONTRATOcod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object CONTRATOgleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object CONTRATOinicio: TDateField
      FieldName = 'inicio'
    end
    object CONTRATOfim: TDateField
      FieldName = 'fim'
    end
    object CONTRATOtipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object CONTRATOarea: TBCDField
      FieldName = 'area'
      Precision = 19
    end
  end
  object PRGAREA: TADODataSet
    CommandText = 'select * from prgarea where id = 0'
    Parameters = <>
    Left = 336
    Top = 80
  end
  object FAMILIA: TADODataSet
    CommandText = 'select * from familia where id = 0'
    Parameters = <>
    Left = 352
    Top = 40
  end
end
