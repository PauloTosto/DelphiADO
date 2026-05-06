object dmAdoFinan: TdmAdoFinan
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  OnDestroy = DataModuleDestroy
  Height = 489
  Width = 736
  object dsAprop: TDataSource
    Left = 240
    Top = 64
  end
  object dsMestre: TDataSource
    Left = 61
    Top = 112
  end
  object dsPagar: TDataSource
    Left = 160
    Top = 72
  end
  object DsCentros: TDataSource
    Left = 160
    Top = 120
  end
  object dsModelo: TDataSource
    Left = 64
    Top = 336
  end
  object DsEst: TDataSource
    Left = 208
    Top = 88
  end
  object dsFinPg: TDataSource
    Left = 176
    Top = 224
  end
  object DsFinRc: TDataSource
    Left = 272
    Top = 224
  end
  object dsCredito: TDataSource
    Left = 272
    Top = 16
  end
  object DsDebito: TDataSource
    Left = 336
    Top = 24
  end
  object dsVendas: TDataSource
    Left = 120
    Top = 280
  end
  object ADOdsMov_Pg: TADODataSet
    CursorType = ctStatic
    CommandText = 
      'select id, data, valor, debito, credito, tipo, tp_fin, tp_ok, do' +
      'c, hist, tipo_doc, forn, venc, doc_dupl, nhist, doc_fisc, emisso' +
      'r, data_emi, obs, mov_id, outro_id, serienf, basecalc, isento, o' +
      'utros, icms, livro, codigof, muda_int from mov_fin'#13#10' where (id =' +
      ' 0)'
    Parameters = <>
    Left = 520
    Top = 416
    object ADOdsMov_Pgid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMov_Pgdata: TDateField
      FieldName = 'data'
    end
    object ADOdsMov_Pgvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMov_Pgdebito: TStringField
      FieldName = 'debito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Pgcredito: TStringField
      FieldName = 'credito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Pgtipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Pgtp_fin: TBooleanField
      FieldName = 'tp_fin'
    end
    object ADOdsMov_Pgtp_ok: TBooleanField
      FieldName = 'tp_ok'
    end
    object ADOdsMov_Pgdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Pghist: TStringField
      FieldName = 'hist'
      FixedChar = True
      Size = 40
    end
    object ADOdsMov_Pgtipo_doc: TStringField
      FieldName = 'tipo_doc'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Pgforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 35
    end
    object ADOdsMov_Pgvenc: TDateField
      FieldName = 'venc'
    end
    object ADOdsMov_Pgdoc_dupl: TStringField
      FieldName = 'doc_dupl'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Pgnhist: TStringField
      FieldName = 'nhist'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Pgdoc_fisc: TStringField
      FieldName = 'doc_fisc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Pgemissor: TStringField
      FieldName = 'emissor'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Pgdata_emi: TDateField
      FieldName = 'data_emi'
    end
    object ADOdsMov_Pgobs: TStringField
      FieldName = 'obs'
      FixedChar = True
    end
    object ADOdsMov_Pgmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMov_Pgoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADOdsMov_Pgserienf: TStringField
      FieldName = 'serienf'
      FixedChar = True
      Size = 4
    end
    object ADOdsMov_Pgbasecalc: TBCDField
      FieldName = 'basecalc'
      Precision = 19
    end
    object ADOdsMov_Pgisento: TBCDField
      FieldName = 'isento'
      Precision = 19
    end
    object ADOdsMov_Pgoutros: TBCDField
      FieldName = 'outros'
      Precision = 19
    end
    object ADOdsMov_Pgicms: TBCDField
      FieldName = 'icms'
      Precision = 19
    end
    object ADOdsMov_Pglivro: TStringField
      FieldName = 'livro'
      FixedChar = True
      Size = 2
    end
    object ADOdsMov_Pgcodigof: TStringField
      FieldName = 'codigof'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Pgmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
  end
  object ADOdsMov_Rc: TADODataSet
    CursorType = ctStatic
    CommandText = 
      'select id, data, valor, debito, credito, tipo, tp_fin, tp_ok, do' +
      'c, hist, tipo_doc, forn, venc, doc_dupl, nhist, doc_fisc, emisso' +
      'r, data_emi, obs, mov_id, outro_id, serienf, basecalc, isento, o' +
      'utros, icms, livro, codigof, muda_int from mov_fin'#13#10'where (id = ' +
      '0)'
    Parameters = <>
    Left = 616
    Top = 392
    object ADOdsMov_Rcid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMov_Rcdata: TDateField
      FieldName = 'data'
    end
    object ADOdsMov_Rcvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMov_Rcdebito: TStringField
      FieldName = 'debito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Rccredito: TStringField
      FieldName = 'credito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Rctipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Rctp_fin: TBooleanField
      FieldName = 'tp_fin'
    end
    object ADOdsMov_Rctp_ok: TBooleanField
      FieldName = 'tp_ok'
    end
    object ADOdsMov_Rcdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Rchist: TStringField
      FieldName = 'hist'
      FixedChar = True
      Size = 40
    end
    object ADOdsMov_Rctipo_doc: TStringField
      FieldName = 'tipo_doc'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Rcforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 35
    end
    object ADOdsMov_Rcvenc: TDateField
      FieldName = 'venc'
    end
    object ADOdsMov_Rcdoc_dupl: TStringField
      FieldName = 'doc_dupl'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Rcnhist: TStringField
      FieldName = 'nhist'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Rcdoc_fisc: TStringField
      FieldName = 'doc_fisc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Rcemissor: TStringField
      FieldName = 'emissor'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Rcdata_emi: TDateField
      FieldName = 'data_emi'
    end
    object ADOdsMov_Rcobs: TStringField
      FieldName = 'obs'
      FixedChar = True
    end
    object ADOdsMov_Rcmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMov_Rcoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADOdsMov_Rcserienf: TStringField
      FieldName = 'serienf'
      FixedChar = True
      Size = 4
    end
    object ADOdsMov_Rcbasecalc: TBCDField
      FieldName = 'basecalc'
      Precision = 19
    end
    object ADOdsMov_Rcisento: TBCDField
      FieldName = 'isento'
      Precision = 19
    end
    object ADOdsMov_Rcoutros: TBCDField
      FieldName = 'outros'
      Precision = 19
    end
    object ADOdsMov_Rcicms: TBCDField
      FieldName = 'icms'
      Precision = 19
    end
    object ADOdsMov_Rclivro: TStringField
      FieldName = 'livro'
      FixedChar = True
      Size = 2
    end
    object ADOdsMov_Rccodigof: TStringField
      FieldName = 'codigof'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Rcmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
  end
  object ADOdsMov_Mestre: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from mov_pgrc where id = 0'
    Parameters = <>
    Left = 288
    Top = 409
    object ADOdsMov_Mestreid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMov_Mestredata: TDateField
      FieldName = 'data'
    end
    object ADOdsMov_Mestrevalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMov_Mestredebito: TStringField
      FieldName = 'debito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Mestrecredito: TStringField
      FieldName = 'credito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMov_Mestretipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Mestretp_fin: TBooleanField
      FieldName = 'tp_fin'
    end
    object ADOdsMov_Mestredoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Mestrehist: TStringField
      FieldName = 'hist'
      FixedChar = True
      Size = 40
    end
    object ADOdsMov_Mestretipo_doc: TStringField
      FieldName = 'tipo_doc'
      FixedChar = True
      Size = 1
    end
    object ADOdsMov_Mestreforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 35
    end
    object ADOdsMov_Mestrevenc: TDateField
      FieldName = 'venc'
    end
    object ADOdsMov_Mestredoc_dupl: TStringField
      FieldName = 'doc_dupl'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Mestrenhist: TStringField
      FieldName = 'nhist'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Mestredoc_fisc: TStringField
      FieldName = 'doc_fisc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMov_Mestreemissor: TStringField
      FieldName = 'emissor'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Mestredata_emi: TDateField
      FieldName = 'data_emi'
    end
    object ADOdsMov_Mestreobs: TStringField
      FieldName = 'obs'
      FixedChar = True
    end
    object ADOdsMov_Mestremov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMov_Mestreoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADOdsMov_Mestreserienf: TStringField
      FieldName = 'serienf'
      FixedChar = True
      Size = 4
    end
    object ADOdsMov_Mestrebasecalc: TBCDField
      FieldName = 'basecalc'
      Precision = 19
    end
    object ADOdsMov_Mestreisento: TBCDField
      FieldName = 'isento'
      Precision = 19
    end
    object ADOdsMov_Mestreoutros: TBCDField
      FieldName = 'outros'
      Precision = 19
    end
    object ADOdsMov_Mestreicms: TBCDField
      FieldName = 'icms'
      Precision = 19
    end
    object ADOdsMov_Mestrelivro: TStringField
      FieldName = 'livro'
      FixedChar = True
      Size = 2
    end
    object ADOdsMov_Mestrecodigof: TStringField
      FieldName = 'codigof'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Mestremuda_int: TBooleanField
      FieldName = 'muda_int'
    end
  end
  object ADOdsMOV_Fin: TADODataSet
    CursorType = ctStatic
    LockType = ltBatchOptimistic
    CommandText = 'select * from mov_fin where ID = 0'
    Parameters = <>
    Left = 287
    Top = 345
    object ADOdsMOV_Finid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMOV_Findata: TDateField
      FieldName = 'data'
    end
    object ADOdsMOV_Finvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMOV_Findebito: TStringField
      FieldName = 'debito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMOV_Fincredito: TStringField
      FieldName = 'credito'
      FixedChar = True
      Size = 25
    end
    object ADOdsMOV_Fintipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Fintp_fin: TBooleanField
      FieldName = 'tp_fin'
    end
    object ADOdsMOV_Fintp_ok: TBooleanField
      FieldName = 'tp_ok'
    end
    object ADOdsMOV_Findoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMOV_Finhist: TStringField
      FieldName = 'hist'
      FixedChar = True
      Size = 40
    end
    object ADOdsMOV_Fintipo_doc: TStringField
      FieldName = 'tipo_doc'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Finforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 35
    end
    object ADOdsMOV_Finvenc: TDateField
      FieldName = 'venc'
    end
    object ADOdsMOV_Findoc_dupl: TStringField
      FieldName = 'doc_dupl'
      FixedChar = True
      Size = 8
    end
    object ADOdsMOV_Finnhist: TStringField
      FieldName = 'nhist'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Findoc_fisc: TStringField
      FieldName = 'doc_fisc'
      FixedChar = True
      Size = 13
    end
    object ADOdsMOV_Finemissor: TStringField
      FieldName = 'emissor'
      FixedChar = True
      Size = 8
    end
    object ADOdsMOV_Findata_emi: TDateField
      FieldName = 'data_emi'
    end
    object ADOdsMOV_Finobs: TStringField
      FieldName = 'obs'
      FixedChar = True
    end
    object ADOdsMOV_Finmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMOV_Finoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADOdsMOV_Finserienf: TStringField
      FieldName = 'serienf'
      FixedChar = True
      Size = 4
    end
    object ADOdsMOV_Finbasecalc: TBCDField
      FieldName = 'basecalc'
      Precision = 19
    end
    object ADOdsMOV_Finisento: TBCDField
      FieldName = 'isento'
      Precision = 19
    end
    object ADOdsMOV_Finoutros: TBCDField
      FieldName = 'outros'
      Precision = 19
    end
    object ADOdsMOV_Finicms: TBCDField
      FieldName = 'icms'
      Precision = 19
    end
    object ADOdsMOV_Finlivro: TStringField
      FieldName = 'livro'
      FixedChar = True
      Size = 2
    end
    object ADOdsMOV_Fincodigof: TStringField
      FieldName = 'codigof'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Finmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
  end
  object ADODsMOV_Aprop: TADODataSet
    CursorType = ctStatic
    CommandText = 'select  * from mov_apro where id = 0'
    Parameters = <>
    Left = 480
    Top = 296
    object ADODsMOV_Apropid: TIntegerField
      FieldName = 'id'
    end
    object ADODsMOV_Apropdata: TDateField
      FieldName = 'data'
    end
    object ADODsMOV_Apropvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADODsMOV_Apropdebito: TStringField
      FieldName = 'debito'
      FixedChar = True
      Size = 25
    end
    object ADODsMOV_Apropcredito: TStringField
      FieldName = 'credito'
      FixedChar = True
      Size = 25
    end
    object ADODsMOV_Aproptipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADODsMOV_Aproptp_fin: TBooleanField
      FieldName = 'tp_fin'
    end
    object ADODsMOV_Apropdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 13
    end
    object ADODsMOV_Aprophist: TStringField
      FieldName = 'hist'
      FixedChar = True
      Size = 40
    end
    object ADODsMOV_Aproptipo_doc: TStringField
      FieldName = 'tipo_doc'
      FixedChar = True
      Size = 1
    end
    object ADODsMOV_Apropforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 35
    end
    object ADODsMOV_Apropvenc: TDateField
      FieldName = 'venc'
    end
    object ADODsMOV_Apropdoc_dupl: TStringField
      FieldName = 'doc_dupl'
      FixedChar = True
      Size = 8
    end
    object ADODsMOV_Apropnhist: TStringField
      FieldName = 'nhist'
      FixedChar = True
      Size = 3
    end
    object ADODsMOV_Apropdoc_fisc: TStringField
      FieldName = 'doc_fisc'
      FixedChar = True
      Size = 13
    end
    object ADODsMOV_Apropemissor: TStringField
      FieldName = 'emissor'
      FixedChar = True
      Size = 8
    end
    object ADODsMOV_Apropdata_emi: TDateField
      FieldName = 'data_emi'
    end
    object ADODsMOV_Apropobs: TStringField
      FieldName = 'obs'
      FixedChar = True
    end
    object ADODsMOV_Apropmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADODsMOV_Apropoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADODsMOV_Apropserienf: TStringField
      FieldName = 'serienf'
      FixedChar = True
      Size = 4
    end
    object ADODsMOV_Apropbasecalc: TBCDField
      FieldName = 'basecalc'
      Precision = 19
    end
    object ADODsMOV_Apropisento: TBCDField
      FieldName = 'isento'
      Precision = 19
    end
    object ADODsMOV_Apropoutros: TBCDField
      FieldName = 'outros'
      Precision = 19
    end
    object ADODsMOV_Apropicms: TBCDField
      FieldName = 'icms'
      Precision = 19
    end
    object ADODsMOV_Aproplivro: TStringField
      FieldName = 'livro'
      FixedChar = True
      Size = 2
    end
    object ADODsMOV_Apropcodigof: TStringField
      FieldName = 'codigof'
      FixedChar = True
      Size = 3
    end
    object ADODsMOV_Apropmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
  end
  object ADOdsMOV_Centro: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from ctacentr'
    Parameters = <>
    Left = 448
    Top = 352
    object ADOdsMOV_Centroid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMOV_Centrodata: TDateField
      FieldName = 'data'
    end
    object ADOdsMOV_Centrodoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 8
    end
    object ADOdsMOV_Centrosetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsMOV_Centrogleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object ADOdsMOV_Centrocodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Centroperc: TBCDField
      FieldName = 'perc'
      Precision = 19
    end
    object ADOdsMOV_Centrovalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMOV_Centrotipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Centroquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsMOV_Centrocodmat: TStringField
      FieldName = 'codmat'
      FixedChar = True
      Size = 4
    end
    object ADOdsMOV_Centromov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMOV_Centroquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Centrodbcr: TStringField
      FieldName = 'dbcr'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Centrohistorico: TStringField
      FieldName = 'historico'
      FixedChar = True
      Size = 70
    end
    object ADOdsMOV_Centroicodser: TBCDField
      FieldName = 'icodser'
      Precision = 19
    end
    object ADOdsMOV_Centromuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object ADOdsMOV_Centronum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
  end
  object ADOdsMOV_Estoque: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from movest where (ID = 0)'
    Parameters = <>
    Left = 584
    Top = 304
    object ADOdsMOV_Estoqueid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMOV_Estoquedata: TDateField
      FieldName = 'data'
    end
    object ADOdsMOV_Estoquecod: TStringField
      FieldName = 'cod'
      FixedChar = True
      Size = 4
    end
    object ADOdsMOV_Estoquetipo: TStringField
      FieldName = 'tipo'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Estoquequant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsMOV_Estoquepunit: TBCDField
      FieldName = 'punit'
      Precision = 19
    end
    object ADOdsMOV_Estoquedeposito: TStringField
      FieldName = 'deposito'
      FixedChar = True
      Size = 2
    end
    object ADOdsMOV_Estoqueforn: TStringField
      FieldName = 'forn'
      FixedChar = True
      Size = 25
    end
    object ADOdsMOV_Estoquesetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object ADOdsMOV_Estoquegleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object ADOdsMOV_Estoquequadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Estoquevalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMOV_Estoquedoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 15
    end
    object ADOdsMOV_Estoquedatac: TDateField
      FieldName = 'datac'
    end
    object ADOdsMOV_Estoquetipo2: TStringField
      FieldName = 'tipo2'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Estoquecodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Estoquetipo_cat: TStringField
      FieldName = 'tipo_cat'
      FixedChar = True
      Size = 1
    end
    object ADOdsMOV_Estoqueprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 3
    end
    object ADOdsMOV_Estoquenum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
    object ADOdsMOV_Estoquecentro: TStringField
      FieldName = 'centro'
      FixedChar = True
      Size = 8
    end
    object ADOdsMOV_Estoqueobs: TStringField
      FieldName = 'obs'
      FixedChar = True
      Size = 25
    end
    object ADOdsMOV_Estoquemov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMOV_Estoquequant_pa: TBCDField
      FieldName = 'quant_pa'
      Precision = 19
    end
    object ADOdsMOV_Estoquequant_fr: TBCDField
      FieldName = 'quant_fr'
      Precision = 19
    end
    object ADOdsMOV_Estoquevlr_pa: TBCDField
      FieldName = 'vlr_pa'
      Precision = 19
    end
    object ADOdsMOV_Estoquevlr_fr: TBCDField
      FieldName = 'vlr_fr'
      Precision = 19
    end
    object ADOdsMOV_Estoquemuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object ADOdsMOV_Estoquenumero: TBCDField
      FieldName = 'numero'
      Precision = 19
    end
  end
  object ADOdsMov_Vendas: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from vendas where id = 0'
    Parameters = <>
    Left = 560
    Top = 240
    object ADOdsMov_Vendasid: TIntegerField
      FieldName = 'id'
    end
    object ADOdsMov_Vendasdata: TDateField
      FieldName = 'data'
    end
    object ADOdsMov_Vendassafra: TStringField
      FieldName = 'safra'
      FixedChar = True
      Size = 4
    end
    object ADOdsMov_Vendasprod: TStringField
      FieldName = 'prod'
      FixedChar = True
      Size = 4
    end
    object ADOdsMov_Vendascont: TStringField
      FieldName = 'cont'
      FixedChar = True
      Size = 3
    end
    object ADOdsMov_Vendasquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object ADOdsMov_Vendasvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object ADOdsMov_Vendaspreco: TBCDField
      FieldName = 'preco'
      Precision = 19
    end
    object ADOdsMov_Vendasdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 15
    end
    object ADOdsMov_Vendasfirma: TStringField
      FieldName = 'firma'
      FixedChar = True
      Size = 8
    end
    object ADOdsMov_Vendasmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object ADOdsMov_Vendasoutro_id: TBCDField
      FieldName = 'outro_id'
      Precision = 19
    end
    object ADOdsMov_Vendasmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object ADOdsMov_Vendasprod_tp: TBCDField
      FieldName = 'prod_tp'
      Precision = 19
    end
    object ADOdsMov_Vendascertif: TBCDField
      FieldName = 'certif'
      Precision = 19
    end
  end
  object AdodsCentros_Cr: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from ctacentr'
    Parameters = <>
    Left = 312
    Top = 128
    object AdodsCentros_Crid: TIntegerField
      FieldName = 'id'
    end
    object AdodsCentros_Crdata: TDateField
      FieldName = 'data'
    end
    object AdodsCentros_Crdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 8
    end
    object AdodsCentros_Crsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object AdodsCentros_Crgleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object AdodsCentros_Crcodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object AdodsCentros_Crperc: TBCDField
      FieldName = 'perc'
      Precision = 19
    end
    object AdodsCentros_Crvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object AdodsCentros_Crtipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object AdodsCentros_Crquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object AdodsCentros_Crcodmat: TStringField
      FieldName = 'codmat'
      FixedChar = True
      Size = 4
    end
    object AdodsCentros_Crmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object AdodsCentros_Crquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object AdodsCentros_Crdbcr: TStringField
      FieldName = 'dbcr'
      FixedChar = True
      Size = 1
    end
    object AdodsCentros_Crhistorico: TStringField
      FieldName = 'historico'
      FixedChar = True
      Size = 70
    end
    object AdodsCentros_Cricodser: TBCDField
      FieldName = 'icodser'
      Precision = 19
    end
    object AdodsCentros_Crmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object AdodsCentros_Crnum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
  end
  object adodsCentros_Db: TADODataSet
    CursorType = ctStatic
    CommandText = 'select * from ctacentr where id = 0'
    Parameters = <>
    Left = 240
    Top = 144
    object adodsCentros_Dbid: TIntegerField
      FieldName = 'id'
    end
    object adodsCentros_Dbdata: TDateField
      FieldName = 'data'
    end
    object adodsCentros_Dbdoc: TStringField
      FieldName = 'doc'
      FixedChar = True
      Size = 8
    end
    object adodsCentros_Dbsetor: TStringField
      FieldName = 'setor'
      FixedChar = True
      Size = 2
    end
    object adodsCentros_Dbgleba: TStringField
      FieldName = 'gleba'
      FixedChar = True
      Size = 4
    end
    object adodsCentros_Dbcodser: TStringField
      FieldName = 'codser'
      FixedChar = True
      Size = 3
    end
    object adodsCentros_Dbperc: TBCDField
      FieldName = 'perc'
      Precision = 19
    end
    object adodsCentros_Dbvalor: TBCDField
      FieldName = 'valor'
      Precision = 19
    end
    object adodsCentros_Dbtipomov: TStringField
      FieldName = 'tipomov'
      FixedChar = True
      Size = 1
    end
    object adodsCentros_Dbquant: TBCDField
      FieldName = 'quant'
      Precision = 19
    end
    object adodsCentros_Dbcodmat: TStringField
      FieldName = 'codmat'
      FixedChar = True
      Size = 4
    end
    object adodsCentros_Dbmov_id: TBCDField
      FieldName = 'mov_id'
      Precision = 19
    end
    object adodsCentros_Dbquadra: TStringField
      FieldName = 'quadra'
      FixedChar = True
      Size = 3
    end
    object adodsCentros_Dbdbcr: TStringField
      FieldName = 'dbcr'
      FixedChar = True
      Size = 1
    end
    object adodsCentros_Dbhistorico: TStringField
      FieldName = 'historico'
      FixedChar = True
      Size = 70
    end
    object adodsCentros_Dbicodser: TBCDField
      FieldName = 'icodser'
      Precision = 19
    end
    object adodsCentros_Dbmuda_int: TBooleanField
      FieldName = 'muda_int'
    end
    object adodsCentros_Dbnum_mod: TStringField
      FieldName = 'num_mod'
      FixedChar = True
      Size = 2
    end
  end
  object QrCatProd: TADODataSet
    CursorType = ctStatic
    Parameters = <>
    Left = 352
    Top = 232
  end
  object SQLConnection1: TSQLConnection
    DriverName = 'DataSnap'
    LoginPrompt = False
    Params.Strings = (
      'DriverUnit=Data.DBXDataSnap'
      'CommunicationProtocol=tcp/ip'
      'DatasnapContext=datasnap/'
      
        'DriverAssemblyLoader=Borland.Data.TDBXClientDriverLoader,Borland' +
        '.Data.DbxClientDriver,Version=16.0.0.0,Culture=neutral,PublicKey' +
        'Token=91d62ebb5b0d1b1b'
      'DriverName=DataSnap'
      'HostName=localhost'
      'port=211'
      'Filters={}'
      
        'ConnectionString=DriverUnit=Data.DBXDataSnap,CommunicationProtoc' +
        'ol=tcp/ip,DatasnapContext=datasnap/,DriverAssemblyLoader=Borland' +
        '.Data.TDBXClientDriverLoader,Borland.Data.DbxClientDriver,Versio' +
        'n=16.0.0.0,Culture=neutral,PublicKeyToken=91d62ebb5b0d1b1b,Drive' +
        'rName=DataSnap,HostName=localhost,port=211,Filters={}')
    Left = 456
    Top = 88
    UniqueId = '{EB9F1797-8D28-4AD6-9652-FE699C008C2C}'
  end
end
