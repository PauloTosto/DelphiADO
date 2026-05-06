object dmAdoTrab: TdmAdoTrab
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  OnDestroy = DataModuleDestroy
  Height = 314
  Width = 490
  object ADOdsCltPonto: TADODataSet
    Connection = DMADO.ConexaoTrabalho
    CursorType = ctStatic
    CommandText = 'Select * from cltponto where id = 0'
    Parameters = <>
    Left = 80
    Top = 96
    object ADOdsCltPontoid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsCltPontodata: TDateField
      FieldName = 'data'
    end
    object ADOdsCltPontosetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontofazmov: TStringField
      FieldName = 'fazmov'
      FixedChar = True
      Size = 4
    end
    object ADOdsCltPontotrab: TStringField
      FieldName = 'trab'
      FixedChar = True
      Size = 4
    end
    object ADOdsCltPontotipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object ADOdsCltPontonum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontocodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object ADOdsCltPontoquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsCltPontosemana: TStringField
      FieldName = 'semana'
      FixedChar = True
      Size = 30
    end
    object ADOdsCltPontovalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsCltPontobl: TStringField
      FieldName = 'bl'
      FixedChar = True
      Size = 3
    end
    object ADOdsCltPontook: TStringField
      FieldName = 'ok'
      FixedChar = True
      Size = 1
    end
    object ADOdsCltPontodiaria: TBCDField
      FieldName = 'diaria'
      Precision = 19
    end
    object ADOdsCltPontodia1: TStringField
      FieldName = 'dia1'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia2: TStringField
      FieldName = 'dia2'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia3: TStringField
      FieldName = 'dia3'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia4: TStringField
      FieldName = 'dia4'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia5: TStringField
      FieldName = 'dia5'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia6: TStringField
      FieldName = 'dia6'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodia7: TStringField
      FieldName = 'dia7'
      FixedChar = True
      Size = 2
    end
    object ADOdsCltPontodta_ini: TDateField
      FieldName = 'dta_ini'
    end
    object ADOdsCltPontodta_fim: TDateField
      FieldName = 'dta_fim'
    end
    object ADOdsCltPontoobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object ADOdsCltPontonoturno: TStringField
      FieldName = 'noturno'
      FixedChar = True
      Size = 1
    end
    object ADOdsCltPontonreg: TBCDField
      FieldName = 'nreg'
      Precision = 19
    end
  end
  object ADOdsPontoN: TADODataSet
    Connection = DMADO.ConexaoTrabalho
    CursorType = ctStatic
    CommandText = 'Select * from cltponto where id = 0'
    Parameters = <>
    Left = 80
    Top = 176
    object ADOdsPontoNid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsPontoNdata: TDateField
      FieldName = 'data'
    end
    object ADOdsPontoNsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNfazmov: TStringField
      FieldName = 'fazmov'
      FixedChar = True
      Size = 4
    end
    object ADOdsPontoNtrab: TStringField
      FieldName = 'trab'
      FixedChar = True
      Size = 4
    end
    object ADOdsPontoNtipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoNnum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNcodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object ADOdsPontoNquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsPontoNsemana: TStringField
      FieldName = 'semana'
      FixedChar = True
      Size = 30
    end
    object ADOdsPontoNvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsPontoNbl: TStringField
      FieldName = 'bl'
      FixedChar = True
      Size = 3
    end
    object ADOdsPontoNok: TStringField
      FieldName = 'ok'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoNdiaria: TBCDField
      FieldName = 'diaria'
      Precision = 19
    end
    object ADOdsPontoNdia1: TStringField
      FieldName = 'dia1'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia2: TStringField
      FieldName = 'dia2'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia3: TStringField
      FieldName = 'dia3'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia4: TStringField
      FieldName = 'dia4'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia5: TStringField
      FieldName = 'dia5'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia6: TStringField
      FieldName = 'dia6'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdia7: TStringField
      FieldName = 'dia7'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoNdta_ini: TDateField
      FieldName = 'dta_ini'
    end
    object ADOdsPontoNdta_fim: TDateField
      FieldName = 'dta_fim'
    end
    object ADOdsPontoNobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object ADOdsPontoNnoturno: TStringField
      FieldName = 'noturno'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoNnreg: TBCDField
      FieldName = 'nreg'
      Precision = 19
    end
  end
  object ADOdsPontoTar: TADODataSet
    Connection = DMADO.ConexaoTrabalho
    CursorType = ctStatic
    CommandText = 'Select * from cltponto where id = 0'
    Parameters = <>
    Left = 136
    Top = 224
    object ADOdsPontoTarid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsPontoTardata: TDateField
      FieldName = 'data'
    end
    object ADOdsPontoTarsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTarfazmov: TStringField
      FieldName = 'fazmov'
      FixedChar = True
      Size = 4
    end
    object ADOdsPontoTartrab: TStringField
      FieldName = 'trab'
      FixedChar = True
      Size = 4
    end
    object ADOdsPontoTartipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoTarnum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTarcodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object ADOdsPontoTarquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsPontoTarsemana: TStringField
      FieldName = 'semana'
      FixedChar = True
      Size = 30
    end
    object ADOdsPontoTarvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsPontoTarbl: TStringField
      FieldName = 'bl'
      FixedChar = True
      Size = 3
    end
    object ADOdsPontoTarok: TStringField
      FieldName = 'ok'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoTardiaria: TBCDField
      FieldName = 'diaria'
      Precision = 19
    end
    object ADOdsPontoTardia1: TStringField
      FieldName = 'dia1'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia2: TStringField
      FieldName = 'dia2'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia3: TStringField
      FieldName = 'dia3'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia4: TStringField
      FieldName = 'dia4'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia5: TStringField
      FieldName = 'dia5'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia6: TStringField
      FieldName = 'dia6'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardia7: TStringField
      FieldName = 'dia7'
      FixedChar = True
      Size = 2
    end
    object ADOdsPontoTardta_ini: TDateField
      FieldName = 'dta_ini'
    end
    object ADOdsPontoTardta_fim: TDateField
      FieldName = 'dta_fim'
    end
    object ADOdsPontoTarobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object ADOdsPontoTarnoturno: TStringField
      FieldName = 'noturno'
      FixedChar = True
      Size = 1
    end
    object ADOdsPontoTarnreg: TBCDField
      FieldName = 'nreg'
      Precision = 19
    end
  end
  object ADOdsCLTCAD: TADODataSet
    Connection = DMADO.ConexaoTrabalho
    CursorType = ctStatic
    CommandText = 'Select * from cltcad where id = 0'
    Parameters = <>
    Left = 264
    Top = 216
    object ADOdsCLTCADid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsCLTCADcodcad: TStringField
      FieldName = 'codcad'
      FixedChar = True
      Size = 4
    end
    object ADOdsCLTCADnomecad: TStringField
      FieldName = 'nomecad'
      FixedChar = True
      Size = 40
    end
    object ADOdsCLTCADglecad: TStringField
      FieldName = 'glecad'
      FixedChar = True
      Size = 4
    end
    object ADOdsCLTCADsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsCLTCADadmi: TDateField
      FieldName = 'admi'
    end
    object ADOdsCLTCADdemi: TDateField
      FieldName = 'demi'
    end
    object ADOdsCLTCADprazo: TDateField
      FieldName = 'prazo'
    end
    object ADOdsCLTCADsalbase: TBCDField
      FieldName = 'salbase'
      Precision = 19
    end
    object ADOdsCLTCADopcao: TDateField
      FieldName = 'opcao'
    end
    object ADOdsCLTCADavulso: TStringField
      FieldName = 'avulso'
      FixedChar = True
      Size = 1
    end
    object ADOdsCLTCADmensalista: TStringField
      FieldName = 'mensalista'
      FixedChar = True
      Size = 1
    end
    object ADOdsCLTCADDiarias: TFloatField
      FieldKind = fkCalculated
      FieldName = 'Diarias'
      Calculated = True
    end
    object ADOdsCLTCADHoras50: TFloatField
      FieldKind = fkCalculated
      FieldName = 'Horas50'
      Calculated = True
    end
    object ADOdsCLTCADHoras100: TFloatField
      FieldKind = fkCalculated
      FieldName = 'Horas100'
      Calculated = True
    end
    object ADOdsCLTCADHorasFe: TFloatField
      FieldKind = fkCalculated
      FieldName = 'HorasFe'
      Calculated = True
    end
    object ADOdsCLTCADCritica: TStringField
      FieldKind = fkCalculated
      FieldName = 'Critica'
      Calculated = True
    end
    object ADOdsCLTCADValorEmp: TCurrencyField
      FieldKind = fkCalculated
      FieldName = 'ValorEmp'
      Calculated = True
    end
    object ADOdsCLTCADDiariasN: TCurrencyField
      FieldKind = fkCalculated
      FieldName = 'DiariasN'
      Calculated = True
    end
    object ADOdsCLTCADult_atual: TDateField
      FieldName = 'ult_atual'
    end
  end
  object dsTrabCad: TDataSource
    Left = 216
    Top = 80
  end
  object dsTrabMov: TDataSource
    Left = 312
    Top = 56
  end
  object dsTrabNoturno: TDataSource
    Left = 280
    Top = 104
  end
  object dsTrabTarefa: TDataSource
    Left = 352
    Top = 160
  end
end
