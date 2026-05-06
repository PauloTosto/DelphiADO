object dmFinan: TdmFinan
  OldCreateOrder = False
  OnCreate = DataModuleCreate
  OnDestroy = DataModuleDestroy
  Left = 106
  Top = 97
  Height = 480
  Width = 696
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
  object dsAssocMov: TDataSource
    Left = 355
    Top = 301
  end
  object dsAssoc: TDataSource
    Left = 275
    Top = 288
  end
  object oTblMov_Mestre: TTable
    DatabaseName = 'DbEscritor'
    FieldDefs = <
      item
        Name = 'DATA'
        DataType = ftDate
      end
      item
        Name = 'VALOR'
        DataType = ftFloat
      end
      item
        Name = 'DEBITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'CREDITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'TIPO'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'TP_FIN'
        DataType = ftBoolean
      end
      item
        Name = 'DOC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'HIST'
        DataType = ftString
        Size = 40
      end
      item
        Name = 'TIPO_DOC'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'FORN'
        DataType = ftString
        Size = 35
      end
      item
        Name = 'VENC'
        DataType = ftDate
      end
      item
        Name = 'DOC_DUPL'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'NHIST'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'DOC_FISC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'EMISSOR'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'DATA_EMI'
        DataType = ftDate
      end
      item
        Name = 'OBS'
        DataType = ftString
        Size = 20
      end
      item
        Name = 'MOV_ID'
        DataType = ftFloat
      end
      item
        Name = 'OUTRO_ID'
        DataType = ftFloat
      end
      item
        Name = 'SERIENF'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'BASECALC'
        DataType = ftFloat
      end
      item
        Name = 'ISENTO'
        DataType = ftFloat
      end
      item
        Name = 'OUTROS'
        DataType = ftFloat
      end
      item
        Name = 'ICMS'
        DataType = ftFloat
      end
      item
        Name = 'LIVRO'
        DataType = ftString
        Size = 2
      end
      item
        Name = 'CODIGOF'
        DataType = ftString
        Size = 3
      end>
    IndexFiles.Strings = (
      'Mov_pgrc.cdx')
    StoreDefs = True
    TableName = 'MOV_PGRC.DBF'
    TableType = ttFoxPro
    Left = 368
    Top = 176
    object oTblMov_MestreDATA: TDateField
      FieldName = 'DATA'
    end
    object oTblMov_MestreVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object oTblMov_MestreDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object oTblMov_MestreCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object oTblMov_MestreTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object oTblMov_MestreTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object oTblMov_MestreDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object oTblMov_MestreHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object oTblMov_MestreTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object oTblMov_MestreFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object oTblMov_MestreVENC: TDateField
      FieldName = 'VENC'
    end
    object oTblMov_MestreDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object oTblMov_MestreDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object oTblMov_MestreNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object oTblMov_MestreSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object oTblMov_MestreEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object oTblMov_MestreBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object oTblMov_MestreISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object oTblMov_MestreOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object oTblMov_MestreDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object oTblMov_MestreICMS: TFloatField
      FieldName = 'ICMS'
    end
    object oTblMov_MestreLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object oTblMov_MestreCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
    object oTblMov_MestreOBS: TStringField
      FieldName = 'OBS'
    end
    object oTblMov_MestreMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object oTblMov_MestreOUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
  end
  object otblMov_Det1: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Mov_fin.cdx')
    TableName = 'MOV_FIN.DBF'
    TableType = ttFoxPro
    Left = 376
    Top = 104
    object otblMov_Det1DATA: TDateField
      FieldName = 'DATA'
    end
    object otblMov_Det1VALOR: TFloatField
      FieldName = 'VALOR'
    end
    object otblMov_Det1DEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object otblMov_Det1CREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object otblMov_Det1TIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object otblMov_Det1TP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object otblMov_Det1DOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object otblMov_Det1HIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object otblMov_Det1TIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object otblMov_Det1FORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object otblMov_Det1VENC: TDateField
      FieldName = 'VENC'
    end
    object otblMov_Det1DOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object otblMov_Det1DOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object otblMov_Det1NHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object otblMov_Det1SERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object otblMov_Det1EMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object otblMov_Det1BASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object otblMov_Det1ISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object otblMov_Det1OUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object otblMov_Det1DATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object otblMov_Det1ICMS: TFloatField
      FieldName = 'ICMS'
    end
    object otblMov_Det1LIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object otblMov_Det1CODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
    object otblMov_Det1OBS: TStringField
      FieldName = 'OBS'
    end
    object otblMov_Det1MOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object otblMov_Det1TP_OK: TBooleanField
      FieldName = 'TP_OK'
    end
    object otblMov_Det1OUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
  end
  object otblMov_Det2: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Mov_apro.cdx')
    TableName = 'MOV_APRO.DBF'
    TableType = ttFoxPro
    Left = 368
    Top = 240
    object otblMov_Det2DATA: TDateField
      FieldName = 'DATA'
    end
    object otblMov_Det2VALOR: TFloatField
      FieldName = 'VALOR'
    end
    object otblMov_Det2DEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object otblMov_Det2CREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object otblMov_Det2TIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object otblMov_Det2TP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object otblMov_Det2DOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object otblMov_Det2HIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object otblMov_Det2TIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object otblMov_Det2FORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object otblMov_Det2VENC: TDateField
      FieldName = 'VENC'
    end
    object otblMov_Det2DOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object otblMov_Det2DOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object otblMov_Det2NHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object otblMov_Det2SERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object otblMov_Det2EMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object otblMov_Det2BASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object otblMov_Det2ISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object otblMov_Det2OUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object otblMov_Det2DATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object otblMov_Det2ICMS: TFloatField
      FieldName = 'ICMS'
    end
    object otblMov_Det2LIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object otblMov_Det2CODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
    object otblMov_Det2OBS: TStringField
      FieldName = 'OBS'
    end
    object otblMov_Det2MOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object otblMov_Det2OUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
  end
  object oTblMov_Pg: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Mov_fin.cdx')
    TableName = 'MOV_FIN.DBF'
    TableType = ttFoxPro
    Left = 200
    Top = 352
  end
  object otblMov_RC: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Mov_fin.cdx')
    TableName = 'MOV_FIN.DBF'
    TableType = ttFoxPro
    Left = 312
    Top = 360
  end
  object tblPesqMovFin: TTable
    DatabaseName = 'DbEscritor'
    FieldDefs = <
      item
        Name = 'DATA'
        DataType = ftDate
      end
      item
        Name = 'VALOR'
        DataType = ftFloat
      end
      item
        Name = 'DEBITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'CREDITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'TIPO'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'TP_FIN'
        DataType = ftBoolean
      end
      item
        Name = 'DOC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'HIST'
        DataType = ftString
        Size = 40
      end
      item
        Name = 'TIPO_DOC'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'FORN'
        DataType = ftString
        Size = 35
      end
      item
        Name = 'VENC'
        DataType = ftDate
      end
      item
        Name = 'DOC_FISC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'DOC_DUPL'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'NHIST'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'SERIENF'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'EMISSOR'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'BASECALC'
        DataType = ftFloat
      end
      item
        Name = 'ISENTO'
        DataType = ftFloat
      end
      item
        Name = 'OUTROS'
        DataType = ftFloat
      end
      item
        Name = 'DATA_EMI'
        DataType = ftDate
      end
      item
        Name = 'ICMS'
        DataType = ftFloat
      end
      item
        Name = 'LIVRO'
        DataType = ftString
        Size = 2
      end
      item
        Name = 'CODIGOF'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'OBS'
        DataType = ftString
        Size = 20
      end
      item
        Name = 'MOV_ID'
        DataType = ftFloat
      end>
    IndexDefs = <
      item
        Name = 'IMOV1'
        Expression = 'DTOS(DATA) + DOC'
        Options = [ixExpression]
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV2'
        Expression = 'DEBITO+DTOS(DATA)+DOC'
        Options = [ixExpression]
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV3'
        Expression = 'CREDITO+DTOS(DATA)+DOC'
        Options = [ixExpression]
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV4'
        Expression = 'DOC+DTOS(DATA)'
        Options = [ixExpression]
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV5'
        Expression = 'EMISSOR+DOC_FISC+SUBS(DTOS(DATA_EMI),1,6)'
        Options = [ixExpression]
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV6'
        Fields = 'DOC_DUPL'
        Source = 'MOVFIN.CDX'
      end
      item
        Name = 'IMOV7'
        Fields = 'MOV_ID'
        Source = 'MOVFIN.CDX'
      end>
    IndexFiles.Strings = (
      'Movfin.cdx')
    IndexName = 'IMOV7'
    StoreDefs = True
    TableName = 'MOVFIN.DBF'
    Left = 432
    Top = 48
    object tblPesqMovFinDATA: TDateField
      FieldName = 'DATA'
    end
    object tblPesqMovFinVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblPesqMovFinDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object tblPesqMovFinCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object tblPesqMovFinTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object tblPesqMovFinTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object tblPesqMovFinDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object tblPesqMovFinHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object tblPesqMovFinTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object tblPesqMovFinFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object tblPesqMovFinVENC: TDateField
      FieldName = 'VENC'
    end
    object tblPesqMovFinDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object tblPesqMovFinDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object tblPesqMovFinNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object tblPesqMovFinSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object tblPesqMovFinEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object tblPesqMovFinBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object tblPesqMovFinISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object tblPesqMovFinOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object tblPesqMovFinDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object tblPesqMovFinICMS: TFloatField
      FieldName = 'ICMS'
    end
    object tblPesqMovFinLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object tblPesqMovFinCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
    object tblPesqMovFinOBS: TStringField
      FieldName = 'OBS'
    end
    object tblPesqMovFinMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
  end
  object tblLocalMovFin: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Movfin.cdx')
    IndexName = 'IMOV7'
    TableName = 'MOVFIN.DBF'
    Left = 32
    Top = 168
    object tblLocalMovFinDATA: TDateField
      FieldName = 'DATA'
    end
    object tblLocalMovFinVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblLocalMovFinDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object tblLocalMovFinCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object tblLocalMovFinTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object tblLocalMovFinTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object tblLocalMovFinDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object tblLocalMovFinHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object tblLocalMovFinTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object tblLocalMovFinFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object tblLocalMovFinVENC: TDateField
      FieldName = 'VENC'
    end
    object tblLocalMovFinDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object tblLocalMovFinDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object tblLocalMovFinNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object tblLocalMovFinSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object tblLocalMovFinEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object tblLocalMovFinBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object tblLocalMovFinISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object tblLocalMovFinOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object tblLocalMovFinDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object tblLocalMovFinICMS: TFloatField
      FieldName = 'ICMS'
    end
    object tblLocalMovFinLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object tblLocalMovFinCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
    object tblLocalMovFinOBS: TStringField
      FieldName = 'OBS'
    end
    object tblLocalMovFinMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
  end
  object tblMov_Fin: TTable
    DatabaseName = 'DBEscritor'
    FieldDefs = <
      item
        Name = 'DATA'
        DataType = ftDate
      end
      item
        Name = 'VALOR'
        DataType = ftFloat
      end
      item
        Name = 'DEBITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'CREDITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'TIPO'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'TP_FIN'
        DataType = ftBoolean
      end
      item
        Name = 'TP_OK'
        DataType = ftBoolean
      end
      item
        Name = 'DOC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'HIST'
        DataType = ftString
        Size = 40
      end
      item
        Name = 'TIPO_DOC'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'FORN'
        DataType = ftString
        Size = 35
      end
      item
        Name = 'VENC'
        DataType = ftDate
      end
      item
        Name = 'DOC_DUPL'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'NHIST'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'DOC_FISC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'EMISSOR'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'DATA_EMI'
        DataType = ftDate
      end
      item
        Name = 'OBS'
        DataType = ftString
        Size = 20
      end
      item
        Name = 'MOV_ID'
        DataType = ftFloat
      end
      item
        Name = 'OUTRO_ID'
        DataType = ftFloat
      end
      item
        Name = 'SERIENF'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'BASECALC'
        DataType = ftFloat
      end
      item
        Name = 'ISENTO'
        DataType = ftFloat
      end
      item
        Name = 'OUTROS'
        DataType = ftFloat
      end
      item
        Name = 'ICMS'
        DataType = ftFloat
      end
      item
        Name = 'LIVRO'
        DataType = ftString
        Size = 2
      end
      item
        Name = 'CODIGOF'
        DataType = ftString
        Size = 3
      end>
    IndexFiles.Strings = (
      'Mov_fin.cdx')
    StoreDefs = True
    TableName = 'MOV_FIN.DBF'
    TableType = ttFoxPro
    Left = 32
    Top = 8
    object tblMov_FinDATA: TDateField
      FieldName = 'DATA'
    end
    object tblMov_FinVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblMov_FinDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object tblMov_FinCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object tblMov_FinTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object tblMov_FinTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object tblMov_FinTP_OK: TBooleanField
      FieldName = 'TP_OK'
    end
    object tblMov_FinDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object tblMov_FinHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object tblMov_FinTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object tblMov_FinFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object tblMov_FinVENC: TDateField
      FieldName = 'VENC'
    end
    object tblMov_FinDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object tblMov_FinNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object tblMov_FinDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object tblMov_FinEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object tblMov_FinDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object tblMov_FinOBS: TStringField
      FieldName = 'OBS'
    end
    object tblMov_FinMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object tblMov_FinOUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
    object tblMov_FinSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object tblMov_FinBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object tblMov_FinISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object tblMov_FinOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object tblMov_FinICMS: TFloatField
      FieldName = 'ICMS'
    end
    object tblMov_FinLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object tblMov_FinCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
  end
  object tblMov_Aprop: TTable
    DatabaseName = 'DbEscritor'
    TableName = 'MOV_APRO.DBF'
    TableType = ttFoxPro
    Left = 112
    Top = 8
    object tblMov_ApropDATA: TDateField
      FieldName = 'DATA'
    end
    object tblMov_ApropVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblMov_ApropDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object tblMov_ApropCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object tblMov_ApropTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object tblMov_ApropTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object tblMov_ApropDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object tblMov_ApropHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object tblMov_ApropTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object tblMov_ApropFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object tblMov_ApropVENC: TDateField
      FieldName = 'VENC'
    end
    object tblMov_ApropDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object tblMov_ApropNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object tblMov_ApropDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object tblMov_ApropEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object tblMov_ApropDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object tblMov_ApropOBS: TStringField
      FieldName = 'OBS'
    end
    object tblMov_ApropMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object tblMov_ApropOUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
    object tblMov_ApropSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object tblMov_ApropBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object tblMov_ApropISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object tblMov_ApropOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object tblMov_ApropICMS: TFloatField
      FieldName = 'ICMS'
    end
    object tblMov_ApropLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object tblMov_ApropCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
  end
  object tblMov_Pgrc: TTable
    DatabaseName = 'DbEscritor'
    FieldDefs = <
      item
        Name = 'DATA'
        DataType = ftDate
      end
      item
        Name = 'VALOR'
        DataType = ftFloat
      end
      item
        Name = 'DEBITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'CREDITO'
        DataType = ftString
        Size = 25
      end
      item
        Name = 'TIPO'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'TP_FIN'
        DataType = ftBoolean
      end
      item
        Name = 'DOC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'HIST'
        DataType = ftString
        Size = 40
      end
      item
        Name = 'TIPO_DOC'
        DataType = ftString
        Size = 1
      end
      item
        Name = 'FORN'
        DataType = ftString
        Size = 35
      end
      item
        Name = 'VENC'
        DataType = ftDate
      end
      item
        Name = 'DOC_DUPL'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'NHIST'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'DOC_FISC'
        DataType = ftString
        Size = 13
      end
      item
        Name = 'EMISSOR'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'DATA_EMI'
        DataType = ftDate
      end
      item
        Name = 'OBS'
        DataType = ftString
        Size = 20
      end
      item
        Name = 'MOV_ID'
        DataType = ftFloat
      end
      item
        Name = 'OUTRO_ID'
        DataType = ftFloat
      end
      item
        Name = 'SERIENF'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'BASECALC'
        DataType = ftFloat
      end
      item
        Name = 'ISENTO'
        DataType = ftFloat
      end
      item
        Name = 'OUTROS'
        DataType = ftFloat
      end
      item
        Name = 'ICMS'
        DataType = ftFloat
      end
      item
        Name = 'LIVRO'
        DataType = ftString
        Size = 2
      end
      item
        Name = 'CODIGOF'
        DataType = ftString
        Size = 3
      end>
    IndexDefs = <
      item
        Name = 'IPGRC1'
        Expression = 'DTOS(DATA) + DOC'
        Options = [ixExpression]
        Source = 'MOV_PGRC.CDX'
      end
      item
        Name = 'IPGRC6'
        Fields = 'OUTRO_ID'
        Source = 'MOV_PGRC.CDX'
      end
      item
        Name = 'IPGRC7'
        Fields = 'MOV_ID'
        Source = 'MOV_PGRC.CDX'
      end>
    IndexFiles.Strings = (
      'Mov_pgrc.cdx')
    StoreDefs = True
    TableName = 'MOV_PGRC.DBF'
    TableType = ttFoxPro
    Left = 200
    Top = 8
    object tblMov_PgrcDATA: TDateField
      FieldName = 'DATA'
    end
    object tblMov_PgrcVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblMov_PgrcDEBITO: TStringField
      FieldName = 'DEBITO'
      Size = 25
    end
    object tblMov_PgrcCREDITO: TStringField
      FieldName = 'CREDITO'
      Size = 25
    end
    object tblMov_PgrcTIPO: TStringField
      FieldName = 'TIPO'
      Size = 1
    end
    object tblMov_PgrcTP_FIN: TBooleanField
      FieldName = 'TP_FIN'
    end
    object tblMov_PgrcDOC: TStringField
      FieldName = 'DOC'
      Size = 13
    end
    object tblMov_PgrcHIST: TStringField
      FieldName = 'HIST'
      Size = 40
    end
    object tblMov_PgrcTIPO_DOC: TStringField
      FieldName = 'TIPO_DOC'
      Size = 1
    end
    object tblMov_PgrcFORN: TStringField
      FieldName = 'FORN'
      Size = 35
    end
    object tblMov_PgrcVENC: TDateField
      FieldName = 'VENC'
    end
    object tblMov_PgrcDOC_DUPL: TStringField
      FieldName = 'DOC_DUPL'
      Size = 8
    end
    object tblMov_PgrcNHIST: TStringField
      FieldName = 'NHIST'
      Size = 3
    end
    object tblMov_PgrcDOC_FISC: TStringField
      FieldName = 'DOC_FISC'
      Size = 13
    end
    object tblMov_PgrcEMISSOR: TStringField
      FieldName = 'EMISSOR'
      Size = 8
    end
    object tblMov_PgrcDATA_EMI: TDateField
      FieldName = 'DATA_EMI'
    end
    object tblMov_PgrcOBS: TStringField
      FieldName = 'OBS'
    end
    object tblMov_PgrcMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object tblMov_PgrcOUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
    object tblMov_PgrcSERIENF: TStringField
      FieldName = 'SERIENF'
      Size = 4
    end
    object tblMov_PgrcBASECALC: TFloatField
      FieldName = 'BASECALC'
    end
    object tblMov_PgrcISENTO: TFloatField
      FieldName = 'ISENTO'
    end
    object tblMov_PgrcOUTROS: TFloatField
      FieldName = 'OUTROS'
    end
    object tblMov_PgrcICMS: TFloatField
      FieldName = 'ICMS'
    end
    object tblMov_PgrcLIVRO: TStringField
      FieldName = 'LIVRO'
      Size = 2
    end
    object tblMov_PgrcCODIGOF: TStringField
      FieldName = 'CODIGOF'
      Size = 3
    end
  end
  object tblCentroDBCR: TTable
    BeforePost = tblCentroDBCRBeforePost
    BeforeDelete = tblCentroDBCRBeforeDelete
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Ctacentr.cdx')
    IndexName = 'ICTAC2'
    TableName = 'CTACENTR.DBF'
    Left = 24
    Top = 272
  end
  object dsCredito: TDataSource
    Left = 272
    Top = 16
  end
  object DsDebito: TDataSource
    Left = 336
    Top = 24
  end
  object otblCentros_DB: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Ctacentr.cdx')
    TableName = 'CTACENTR.DBF'
    Left = 96
    Top = 80
    object otblCentros_DBDATA: TDateField
      FieldName = 'DATA'
    end
    object otblCentros_DBDOC: TStringField
      FieldName = 'DOC'
      Size = 8
    end
    object otblCentros_DBSETOR: TStringField
      FieldName = 'SETOR'
      Size = 2
    end
    object otblCentros_DBGLEBA: TStringField
      FieldName = 'GLEBA'
      Size = 4
    end
    object otblCentros_DBNUM_MOD: TStringField
      FieldName = 'NUM_MOD'
      Size = 3
    end
    object otblCentros_DBCODSER: TStringField
      FieldName = 'CODSER'
      Size = 3
    end
    object otblCentros_DBPERC: TFloatField
      FieldName = 'PERC'
    end
    object otblCentros_DBVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object otblCentros_DBTIPOMOV: TStringField
      FieldName = 'TIPOMOV'
      Size = 1
    end
    object otblCentros_DBQUANT: TFloatField
      FieldName = 'QUANT'
    end
    object otblCentros_DBCODMAT: TStringField
      FieldName = 'CODMAT'
      Size = 4
    end
    object otblCentros_DBMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object otblCentros_DBQUADRA: TStringField
      FieldName = 'QUADRA'
      Size = 3
    end
    object otblCentros_DBDBCR: TStringField
      FieldName = 'DBCR'
      Size = 1
    end
    object otblCentros_DBHISTORICO: TStringField
      FieldName = 'HISTORICO'
      Size = 70
    end
    object otblCentros_DBICODSER: TFloatField
      FieldName = 'ICODSER'
    end
  end
  object otblCentros_CR: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'Ctacentr.cdx')
    TableName = 'CTACENTR.DBF'
    Left = 32
    Top = 80
    object otblCentros_CRDATA: TDateField
      FieldName = 'DATA'
    end
    object otblCentros_CRDOC: TStringField
      FieldName = 'DOC'
      Size = 8
    end
    object otblCentros_CRSETOR: TStringField
      FieldName = 'SETOR'
      Size = 2
    end
    object otblCentros_CRGLEBA: TStringField
      FieldName = 'GLEBA'
      Size = 4
    end
    object otblCentros_CRNUM_MOD: TStringField
      FieldName = 'NUM_MOD'
      Size = 3
    end
    object otblCentros_CRCODSER: TStringField
      FieldName = 'CODSER'
      Size = 3
    end
    object otblCentros_CRPERC: TFloatField
      FieldName = 'PERC'
    end
    object otblCentros_CRVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object otblCentros_CRTIPOMOV: TStringField
      FieldName = 'TIPOMOV'
      Size = 1
    end
    object otblCentros_CRQUANT: TFloatField
      FieldName = 'QUANT'
    end
    object otblCentros_CRCODMAT: TStringField
      FieldName = 'CODMAT'
      Size = 4
    end
    object otblCentros_CRQUADRA: TStringField
      FieldName = 'QUADRA'
      Size = 3
    end
    object otblCentros_CRDBCR: TStringField
      FieldName = 'DBCR'
      Size = 1
    end
    object otblCentros_CRHISTORICO: TStringField
      FieldName = 'HISTORICO'
      Size = 70
    end
    object otblCentros_CRMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object otblCentros_CRICODSER: TFloatField
      FieldName = 'ICODSER'
    end
  end
  object tblLOCALVendas: TTable
    DatabaseName = 'DbEscritor'
    FieldDefs = <
      item
        Name = 'DATA'
        DataType = ftDate
      end
      item
        Name = 'SAFRA'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'PROD'
        DataType = ftString
        Size = 4
      end
      item
        Name = 'CONT'
        DataType = ftString
        Size = 3
      end
      item
        Name = 'QUANT'
        DataType = ftFloat
      end
      item
        Name = 'VALOR'
        DataType = ftFloat
      end
      item
        Name = 'PRECO'
        DataType = ftFloat
      end
      item
        Name = 'DOC'
        DataType = ftString
        Size = 15
      end
      item
        Name = 'FIRMA'
        DataType = ftString
        Size = 8
      end
      item
        Name = 'MOV_ID'
        DataType = ftFloat
      end
      item
        Name = 'OUTRO_ID'
        DataType = ftFloat
      end
      item
        Name = 'MUDA_INT'
        DataType = ftBoolean
      end
      item
        Name = 'PROD_TP'
        DataType = ftFloat
      end
      item
        Name = 'CERTIF'
        DataType = ftFloat
      end>
    IndexDefs = <
      item
        Name = 'IVEN1'
        Expression = 'PROD+SAFRA+CONT'
        Options = [ixExpression]
        Source = 'VENDAS.CDX'
      end
      item
        Name = 'IVEN3'
        Expression = 'PROD+FIRMA+DTOS(DATA)'
        Options = [ixExpression]
        Source = 'VENDAS.CDX'
      end
      item
        Name = 'IVEN4'
        Fields = 'MOV_ID'
        Source = 'VENDAS.CDX'
      end
      item
        Name = 'IVEN5'
        Fields = 'OUTRO_ID'
        Source = 'VENDAS.CDX'
      end>
    IndexFiles.Strings = (
      'Vendas.cdx')
    IndexName = 'IVEN1'
    StoreDefs = True
    TableName = 'VENDAS.dbf'
    TableType = ttFoxPro
    Left = 168
    Top = 166
    object tblLOCALVendasDATA: TDateField
      FieldName = 'DATA'
    end
    object tblLOCALVendasSAFRA: TStringField
      FieldName = 'SAFRA'
      Size = 4
    end
    object tblLOCALVendasPROD: TStringField
      FieldName = 'PROD'
      Size = 3
    end
    object tblLOCALVendasCONT: TStringField
      FieldName = 'CONT'
      Size = 3
    end
    object tblLOCALVendasQUANT: TFloatField
      FieldName = 'QUANT'
    end
    object tblLOCALVendasVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object tblLOCALVendasDOC: TStringField
      FieldName = 'DOC'
      Size = 15
    end
    object tblLOCALVendasPRECO: TFloatField
      FieldName = 'PRECO'
    end
    object tblLOCALVendasFIRMA: TStringField
      FieldName = 'FIRMA'
      Size = 8
    end
    object tblLOCALVendasOUTRO_ID: TFloatField
      FieldName = 'OUTRO_ID'
    end
    object tblLOCALVendasMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object tblLOCALVendasunidVenda: TStringField
      DisplayWidth = 13
      FieldKind = fkLookup
      FieldName = 'unidVenda'
      LookupDataSet = dmTrab.tblCatProd
      LookupKeyFields = 'COD'
      LookupResultField = 'UNID_BENE'
      KeyFields = 'PROD'
      Lookup = True
    end
    object tblLOCALVendasPROD_TP: TFloatField
      FieldName = 'PROD_TP'
    end
    object tblLOCALVendasCERTIF: TFloatField
      FieldName = 'CERTIF'
    end
  end
  object dsVendas: TDataSource
    Left = 120
    Top = 280
  end
  object otbl_CtaCentro: TTable
    DatabaseName = 'DbEscritor'
    IndexFiles.Strings = (
      'CTACENTR.CDX')
    TableName = 'CTACENTR.dbf'
    TableType = ttFoxPro
    Left = 272
    Top = 152
    object otbl_CtaCentroDATA: TDateField
      FieldName = 'DATA'
    end
    object otbl_CtaCentroDOC: TStringField
      FieldName = 'DOC'
      Size = 8
    end
    object otbl_CtaCentroSETOR: TStringField
      FieldName = 'SETOR'
      Size = 2
    end
    object otbl_CtaCentroGLEBA: TStringField
      FieldName = 'GLEBA'
      Size = 4
    end
    object otbl_CtaCentroNUM_MOD: TStringField
      FieldName = 'NUM_MOD'
      Size = 3
    end
    object otbl_CtaCentroCODSER: TStringField
      FieldName = 'CODSER'
      Size = 3
    end
    object otbl_CtaCentroPERC: TFloatField
      FieldName = 'PERC'
    end
    object otbl_CtaCentroVALOR: TFloatField
      FieldName = 'VALOR'
    end
    object otbl_CtaCentroTIPOMOV: TStringField
      FieldName = 'TIPOMOV'
      Size = 1
    end
    object otbl_CtaCentroQUANT: TFloatField
      FieldName = 'QUANT'
    end
    object otbl_CtaCentroCODMAT: TStringField
      FieldName = 'CODMAT'
      Size = 4
    end
    object otbl_CtaCentroMOV_ID: TFloatField
      FieldName = 'MOV_ID'
    end
    object otbl_CtaCentroQUADRA: TStringField
      FieldName = 'QUADRA'
      Size = 3
    end
    object otbl_CtaCentroDBCR: TStringField
      FieldName = 'DBCR'
      Size = 1
    end
    object otbl_CtaCentroHISTORICO: TStringField
      FieldName = 'HISTORICO'
      Size = 70
    end
    object otbl_CtaCentroICODSER: TFloatField
      FieldName = 'ICODSER'
    end
  end
end
