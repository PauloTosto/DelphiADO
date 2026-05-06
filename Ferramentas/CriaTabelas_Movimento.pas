unit CriaTabelas_Movimento;

interface

uses Windows, Messages, SysUtils, Variants, Classes, Forms, DB, Adodb,
  funcoes_transf_dbf;

function CrieCLTFOLHA(tableName, diretorio: string): Boolean;
function CrieCLTPONTO(tableName, diretorio: string): Boolean;
function CrieCTACENTR(tableName, diretorio: string): Boolean;
function CrieFRUTADLT(tableName, diretorio: string): Boolean;
function CrieLOTE(tableName, diretorio: string): Boolean;
function CrieMOVEST(tableName, diretorio: string): Boolean;
function CriePRODUTO(tableName, diretorio: string): Boolean;
function CrieTRIAG_MOV(tableName, diretorio: string): Boolean;
function CrieVENDAS(tableName, diretorio: string): Boolean;

function CrieFERDADOS(tableName, diretorio: string): Boolean;
function CrieFERGERAL(tableName, diretorio: string): Boolean;
function CrieSEGUE(tableName, diretorio: string): Boolean;

function CrieAREAS(tableName, diretorio: string): Boolean;
function CrieARMAZEM(tableName, diretorio: string): Boolean;
function CrieCADEST(tableName, diretorio: string): Boolean;
function CrieCATEGORIA(tableName, diretorio: string): Boolean;
function CrieCATPROD(tableName, diretorio: string): Boolean;
function CrieCLASSMAT(tableName, diretorio: string): Boolean;
function CrieCLTCAD(tableName, diretorio: string): Boolean;
function CrieCLTCODIG(tableName, diretorio: string): Boolean;
function CrieCLTFILHO(tableName, diretorio: string): Boolean;
function CrieCLTREAJ(tableName, diretorio: string): Boolean;
function CrieFERIAS(tableName, diretorio: string): Boolean;
function CrieGLEBAS(tableName, diretorio: string): Boolean;
function CrieINDICES(tableName, diretorio: string): Boolean;
function CrieIRDEDU(tableName, diretorio: string): Boolean;
function CrieIRDEPEND(tableName, diretorio: string): Boolean;
function CrieNEGOCIO(tableName, diretorio: string): Boolean;
function CrieNOVOPLANTIO(tableName, diretorio: string): Boolean;
function CrieOBSSEFIP(tableName, diretorio: string): Boolean;
function CriePLACON(tableName, diretorio: string): Boolean;
function CriePLANTIO(tableName, diretorio: string): Boolean;
function CrieQUADRAS(tableName, diretorio: string): Boolean;
function CrieREAJUSTE(tableName, diretorio: string): Boolean;
function CrieSALFAM(tableName, diretorio: string): Boolean;
function CrieSETORES(tableName, diretorio: string): Boolean;
function CrieTABASSOC(tableName, diretorio: string): Boolean;
function CrieTABINSS(tableName, diretorio: string): Boolean;
function CrieTABIR(tableName, diretorio: string): Boolean;
function CrieTABSAL(tableName, diretorio: string): Boolean;
function CrieTABSEFIP(tableName, diretorio: string): Boolean;
function CrieTIPOPROD(tableName, diretorio: string): Boolean;

function CrieCAVALO(tableName, diretorio: string): Boolean;
function CrieCULTURA(tableName, diretorio: string): Boolean;
function CrieMODELO(tableName, diretorio: string): Boolean;
function CrieSERVIC(tableName, diretorio: string): Boolean;
function CrieTIPOMOV(tableName, diretorio: string): Boolean;
function CrieVARIED(tableName, diretorio: string): Boolean;

// tabelas em desuso
function CrieCLTADIAN(tableName, diretorio: string): Boolean;
function CrieCONTRATO(tableName, diretorio: string): Boolean;
function CrieFAMILIA(tableName, diretorio: string): Boolean;
function CrieGERPLANO(tableName, diretorio: string): Boolean;
function CriePARCEIRO(tableName, diretorio: string): Boolean;
function CriePRGAREA(tableName, diretorio: string): Boolean;
function CrieSALGERAL(tableName, diretorio: string): Boolean;

function CrieNovoAdoTabela_XP(oldnometabela, nometabela,
  diretorio: string): Boolean;

function CrieATabelapeloNome(novonome, nometabela, diretorio: string): Boolean;
function ptCrie_Nova_Tabela_DBF(nometabela, diretorio: string;
  adoVirtual: TADODataSet): Boolean;

implementation

function CrieNovoAdoTabela_XP(oldnometabela, nometabela,
  diretorio: string): Boolean;
var
  // i: integer;
  str, caminho: string;
  // AdoCommand: TAdoCommand;
  nomefuncao: string;
begin

  if FileExists(diretorio + '\' + nometabela) then
  begin
    if not DeleteFile(diretorio + '\' + nometabela) then
    begin
      // ShowMessage('Não foi possivel Deletar Tabela ' + nometabela);
      result := false;
      Exit;
    end;
  end;

  if copy(diretorio, length(diretorio), 1) <> '\' then
    diretorio := diretorio + '\';

  result := true;
  nomefuncao := uppercase(oldnometabela);
  if copy(uppercase(oldnometabela), length(oldnometabela) - 3) = '.DBF' then
  begin
    nomefuncao := copy(uppercase(oldnometabela), 0, length(oldnometabela) - 4);
  end;

  if copy(uppercase(oldnometabela), length(oldnometabela) - 3) <> '.DBF' then
    oldnometabela := oldnometabela + '.DBF';

  CrieATabelapeloNome(nomefuncao, nometabela, diretorio);

end;

function CrieATabelapeloNome(novonome, nometabela, diretorio: string): Boolean;
begin
  result := true;

  if copy(uppercase(nometabela), length(nometabela) - 3) = '.DBF' then
  begin
    nometabela := copy(uppercase(nometabela), 0, length(nometabela) - 4);
  end;

  if copy(uppercase(novonome), length(novonome) - 3) <> '.DBF' then
    novonome := novonome + '.DBF';

  try
    if nometabela = 'CLTCAD' then
      result := CrieCLTCAD(novonome, diretorio);
    if nometabela = 'CLTFILHO' then
      result := CrieCLTFILHO(novonome, diretorio);
    if nometabela = 'CLTREAJ' then
      result := CrieCLTREAJ(novonome, diretorio);
    if nometabela = 'REAJUSTE' then
      result := CrieREAJUSTE(novonome, diretorio);
    if nometabela = 'FERIAS' then
      result := CrieFERIAS(novonome, diretorio);
    if nometabela = 'TABINSS' then
      result := CrieTABINSS(novonome, diretorio);
    if nometabela = 'SALFAM' then
      result := CrieSALFAM(novonome, diretorio);
    if nometabela = 'TABSAL' then
      result := CrieTABSAL(novonome, diretorio);
    if nometabela = 'TABIR' then
      result := CrieTABIR(novonome, diretorio);
    if nometabela = 'IRDEDU' then
      result := CrieIRDEDU(novonome, diretorio);
    if nometabela = 'IRDEPEND' then
      result := CrieIRDEPEND(novonome, diretorio);
    if nometabela = 'OBSSEFIP' then
      result := CrieOBSSEFIP(novonome, diretorio);
    if nometabela = 'TABSEFIP' then
      result := CrieTABSEFIP(novonome, diretorio);
    if nometabela = 'TABASSOC' then
      result := CrieTABASSOC(novonome, diretorio);
    if nometabela = 'CLTCODIG' then
      result := CrieCLTCODIG(novonome, diretorio);
    if nometabela = 'CATEGORIA' then
      result := CrieCATEGORIA(novonome, diretorio);
    if nometabela = 'INDICES' then
      result := CrieINDICES(novonome, diretorio);
    if nometabela = 'CLTPONTO' then
      result := CrieCLTPONTO(novonome, diretorio);
    if nometabela = 'NOVACLTFOLHA' then
    begin
      if uppercase(novoNOME) = 'IP_FOLHA.DBF' then
         result := CrieCLTFOLHA(novonome, diretorio)
      else
         result := CrieCLTFOLHA('CLTFOLHA.DBF', diretorio);
    end;
    if nometabela = 'CTACENTR' then
      result := CrieCTACENTR(novonome, diretorio);
    if nometabela = 'FRUTADLT' then
      result := CrieFRUTADLT(novonome, diretorio);
    if nometabela = 'LOTE' then
      result := CrieLOTE(novonome, diretorio);
    if nometabela = 'PRODUTO' then
      result := CriePRODUTO(novonome, diretorio);
    if nometabela = 'TRIAG_MOV' then
      result := CrieTRIAG_MOV(novonome, diretorio);
    if nometabela = 'VENDAS' then
      result := CrieVENDAS(novonome, diretorio);
    if nometabela = 'MOVEST' then
      result := CrieMOVEST(novonome, diretorio);
    if nometabela = 'NEGOCIO' then
      result := CrieNEGOCIO(novonome, diretorio);
    if nometabela = 'SETORES' then
      result := CrieSETORES(novonome, diretorio);
    if nometabela = 'QUADRAS' then
      result := CrieQUADRAS(novonome, diretorio);
    if nometabela = 'GLEBAS' then
      result := CrieGLEBAS(novonome, diretorio);
    if nometabela = 'PLANTIO' then
      result := CriePLANTIO(novonome, diretorio);
    if nometabela = 'NOVOPLANTIO' then
      result := CrieNOVOPLANTIO(novonome, diretorio);
    if nometabela = 'AREAS' then
      result := CrieAREAS(novonome, diretorio);
    if nometabela = 'TIPOPROD' then
      result := CrieTIPOPROD(novonome, diretorio);
    if nometabela = 'CATPROD' then
      result := CrieCATPROD(novonome, diretorio);
    if nometabela = 'CADEST' then
      result := CrieCADEST(novonome, diretorio);
    if nometabela = 'ARMAZEM' then
      result := CrieARMAZEM(novonome, diretorio);
    if nometabela = 'CLASSMAT' then
      result := CrieCLASSMAT(novonome, diretorio);
    if nometabela = 'PLACON' then
      result := CriePLACON(novonome, diretorio);
    if nometabela = 'CULTURA' then
      result := CrieCULTURA(novonome, diretorio);

    if nometabela = 'VARIED' then
      result := CrieVARIED(novonome, diretorio);

    if nometabela = 'CAVALO' then
      result := CrieCAVALO(novonome, diretorio);

    if nometabela = 'MODELO' then
      result := CrieMODELO(novonome, diretorio);

    if nometabela = 'SERVIC' then
      result := CrieSERVIC(novonome, diretorio);

    if nometabela = 'TIPOMOV' then
      result := CrieTIPOMOV(novonome, diretorio);

    if nometabela = 'FERDADOS' then
      result := CrieFERDADOS(novonome, diretorio);
    if nometabela = 'FERGERAL' then
      result := CrieFERGERAL(novonome, diretorio);
    if nometabela = 'SEGUE' then
      result := CrieSEGUE(novonome, diretorio);
    if nometabela = 'CLTADIAN' then
      result := CrieCLTADIAN(novonome, diretorio);
    if nometabela = 'GERPLANO' then
      result := CrieGERPLANO(novonome, diretorio);
    if nometabela = 'SALGERAL' then
      result := CrieSALGERAL(novonome, diretorio);
              // do sistema pareceria (descontinuado)
    if nometabela = 'CONTRATO' then
      result := CrieCONTRATO(novonome, diretorio);
    if nometabela = 'FAMILIA' then
      result := CrieFAMILIA(novonome, diretorio);
    if nometabela = 'PARCEIro' then
      result := CriePARCEIRO(novonome, diretorio);
    if nometabela = 'PRGAREA' then
      result := CriePRGAREA(novonome, diretorio);
  except
    result := false;
  end;
  {
  MOV_FIN
  MOV_PGRC
  MOV_APRO
LINKCON
  ITENSFIS
MODAPROP
RESCISAO
LINKCERT
FIRMA
CERTIFIC
NFE_VENDA
NFE_LOTE
LOT_VENDA
SOBRAS
SOBRA_LINK
SOBRACALC
OBSSEFIP
CLTDECIMO
VENDA_LINK
VENDACALC
BANCOS
LINKCERT
GRATIF

IRDEPEND
SALFAM
TABSAL
TABINSS
CADCUSTO
ENTSAI
IMOBIL


FORN_CLI

RELAC
NFISCAL
LIVRO
AREAJUST
AREAJUST
LINKCONTA
PARCFIS
TABRATEI
VALORRAT
AUXFIN
ICACAU
LIDER
LNKVENDA
MOVFIN
PAMODELO
INSSERV
MODAPROP
PRECOPRG
LANCPRG
FERTILID
TABSEFIP
TABIR
RAIN_SET
RATEIOCR
RATEIODB
RECIBO
PLANTIO
GUIATAB
GERPLANO
HISTOR
CLASSMAT
CLTCODIG
  }

end;

function CrieCLTFOLHA(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUADRA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALARIO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALFAM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIAS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DECIMO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS_FE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS_DEC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EDUC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TERC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EDUC_FE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EDUC_DEC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MULTA_FGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HX';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HEFETIVA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PONTO';
      DataType := ftstring;
      Size := 62;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IRFONTE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRATIF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FALTAS';
      DataType := ftInteger;
      Precision := 13;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTPONTO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FAZMOV';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOMOV';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SEMANA';
      DataType := ftstring;
      Size := 30;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BL';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OK';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIARIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA1';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA2';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA3';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA4';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA5';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA6';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIA7';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_INI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OBS';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOTURNO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NREG';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCTACENTR(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DOC';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PERC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOMOV';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODMAT';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOV_ID';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUADRA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DBCR';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HISTORICO';
      DataType := ftstring;
      Size := 70;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ICODSER';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MUDA_INT';
      DataType := ftBoolean;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieFRUTADLT(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
      Precision := 13;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODPROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPPROD';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTACOMPRA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'POLPA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTRATO';
      DataType := ftstring;
      Size := 12;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FORN';
      DataType := ftstring;
      Size := 25;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieLOTE(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'U_BENEF';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_ENT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_APROVE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NATURA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BENEF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRANSP';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APRONTE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FECHA';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_FR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_PA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_RI';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BOM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'B_RATEIO';
      DataType := ftBoolean;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'B_VENDA';
      DataType := ftBoolean;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOPROD';
      DataType := ftInteger;
      Precision := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_CATAG';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_MOFO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_BULK';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_RES';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONVERSA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_RESTO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_BULK';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_RESTO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
      Precision := 13;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieMOVEST(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PUNIT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEPOSITO';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FORN';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUADRA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DOC';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATAC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO2';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO_CAT';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OBS';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOV_ID';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_PA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_FR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_PA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_FR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MUDA_INT';
      DataType := ftBoolean;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMERO';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CriePRODUTO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATAE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NQUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_FR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_PA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT_RI';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATAP';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODPARC';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NCONTRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOPROD';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BOM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_ENT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_APROVE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_CATAG';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_MOFO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_BULK';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_RES';
      DataType := ftDate;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTRIAG_MOV(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
      Precision := 13;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EDITADO';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRANSP';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NATURA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BENEF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOPROD';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APRONTE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_FAZ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_ENT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'KG_ENT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_APROVE';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESAPROVE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_CATAG';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BOM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PEQ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_MOFO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOFO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_BULK';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_RES';
      DataType := ftDate;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieVENDAS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONT';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PRECO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DOC';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIRMA';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOV_ID';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OUTRO_ID';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MUDA_INT';
      DataType := ftBoolean;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_TP';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CERTIF';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPLEM';
      DataType := ftInteger;
      Precision := 9;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieAREAS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AIR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CENT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ACEIRO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ESTRADA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAL';
      DataType := ftstring;
      Size := 1;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieARMAZEM(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME_DEP';
      DataType := ftstring;
      Size := 30;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALDO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC2';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTAB';
      DataType := ftstring;
      Size := 8;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCADEST(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FORN';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PMEDIO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PUNIT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_CAD';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TP_MAT';
      DataType := ftstring;
      Size := 2;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCATEGORIA(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMCAT';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CBO';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLECAD_SUB';
      DataType := ftstring;
      Size := 2;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCATPROD(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 20;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NATURA';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID_BENE';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EQUACAO';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PARCERIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REINVEST';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONVERSAO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATATUAL';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EQUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EVALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID_PART';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID_FISC';
      DataType := ftstring;
      Size := 5;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID_EMB';
      DataType := ftstring;
      Size := 5;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OBS_FISCAL';
      DataType := ftstring;
      Size := 70;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC_FISC';
      DataType := ftstring;
      Size := 50;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ST_FISC';
      DataType := ftstring;
      Size := 5;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLASSMAT(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME_MAT';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME_CONT';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ICODSER';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTCAD(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODCAD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOMECAD';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLECAD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SEXO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NASC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD_ADMI';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CARTTRAB';
      DataType := ftstring;
      Size := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SERIE';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CARTIDENT';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEMI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PRAZO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBASE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OPCAO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AVULSO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEPEND';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSCPIS';
      DataType := ftstring;
      Size := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CTA_FGTS';
      DataType := ftstring;
      Size := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ULT_ATUAL';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CBO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CATEGORIA';
      DataType := ftstring;
      Size := 30;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRFGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTAFGTS';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MENSALISTA';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPODEMI';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AVISO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALRESC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BANCO1';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONTA1';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AGENCIA1';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BCOAGCC';
      DataType := ftstring;
      Size := 21;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BANCO_OK';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CPF';
      DataType := ftstring;
      Size := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMERO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MAE';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PAI';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CONJUGE';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EMICID';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EMICTRAB';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EMIPIS';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ESTCIVIL';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COR';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NCIDADE';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUF';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TITELEITOR';
      DataType := ftstring;
      Size := 12;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'RESERV';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'RESERV_CAT';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPSANGUE';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'END_RUA';
      DataType := ftstring;
      Size := 50;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'END_CID';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'END_UF';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'END_CEP';
      DataType := ftstring;
      Size := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEFIC';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPDEFIC';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APRENDIZ';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPMOV';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IRDEPEND';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTAAVISO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRAUINST';
      DataType := ftstring;
      Size := 2;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTCODIG(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INDCOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCCOD';
      DataType := ftstring;
      Size := 21;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FATOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HORAS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'X_HORAS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOTURNO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'H_NORMAL';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COMPATI';
      DataType := ftstring;
      Size := 1;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTFILHO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODCAD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NASC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_CAD';
      DataType := ftDate;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTREAJ(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRSALBASE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRCONF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATACONF';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PERCCONF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRSALMIN';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieFERIAS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AQUIS_INI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AQUIS_FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GOZO_INI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GOZO_FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALBASE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MEDIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIASABONO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TERCVLR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRABONO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALFAM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EDUC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TERC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IRF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FALTAS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DIASFE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALCONT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRLIQ';
      DataType := ftBCD;
      Precision := 19;
    end;

{    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIAS_BASE';
      DataType := ftBCD;
      Precision := 19;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FERIAS_MEDIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ABONO_TERC';
      DataType := ftBCD;
      Precision := 19;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ABONO_PEC_MEDIA';
      DataType := ftBCD;
      Precision := 19;
    end;

    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ABONO_PEC_BASE';
      DataType := ftBCD;
      Precision := 19;
    end;
    }
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieGLEBAS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETORANT';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETORPOS';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CLASS';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieINDICES(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CACAU';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DOLAR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UFIR';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieIRDEDU(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEDUCAO';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieIRDEPEND(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODCAD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NDEPEND';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieNEGOCIO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CLASS';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieNOVOPLANTIO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CULTURA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VARIEDADE';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CAVALO';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_PLANT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOMOV';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FILA';
      DataType := ftInteger;
      Precision := 7;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieOBSSEFIP(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPSEFIP';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ENTSAISEFI';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'OBS';
      DataType := ftstring;
      Size := 60;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_SAI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_PREV';
      DataType := ftInteger;
      Precision := 11;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CriePLACON(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMCONTA';
      DataType := ftstring;
      Size := 8;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRAU';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 40;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SDO';
      DataType := ftBCD;
      Precision := 13;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ANT_SDO';
      DataType := ftBCD;
      Precision := 13;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC2';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_ANT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VAL1';
      DataType := ftBCD;
      Precision := 17;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VAL2';
      DataType := ftBCD;
      Precision := 17;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VAL3';
      DataType := ftBCD;
      Precision := 17;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VAL4';
      DataType := ftBCD;
      Precision := 17;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INDICE';
      DataType := ftstring;
      Size := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TAXA';
      DataType := ftBCD;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 13;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CriePLANTIO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 11;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CULTURA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VARIEDADE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CAVALO';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA_PLANT';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DCAVALO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOMOV';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HIST';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NEW_VARIED';
      DataType := ftInteger;
      Precision := 9;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieQUADRAS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBAANT';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBAPOS';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieREAJUSTE(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRSALBASE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRCONF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATACONF';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PERCCONF';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRSALMIN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'RESIDUO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ_CALC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MIN_CALC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAL_CALC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ_MIN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJ_REAL';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieSALFAM(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FAIXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR1';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR2';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALFAM';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieSETORES(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NEGOCIO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CLASS';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTABASSOC(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IC';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CARNE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TXADM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FUNDO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSS_REMP';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSS_EMP';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'IRFONTE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COFINS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PIS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRMIN_I';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TXMIN_I';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLRMAX_I';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TXMAX_I';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TX_I';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTABINSS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FAIXA';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR1';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR2';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TAXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTABIR(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FAIXA';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BASE1';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BASE2';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ALIQ';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEDUZIR';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTABSAL(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTABSEFIP(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 100;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 2;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTIPOPROD(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CATEGORIA';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRUPO';
      DataType := ftInteger;
      Precision := 7;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function ptCrie_Nova_Tabela_DBF(nometabela, diretorio: string;
  adoVirtual: TADODataSet): Boolean;

var
  AdoCommand: TAdoCommand;
  AdoConnection: TadoConnection;
  tabelatemp: string;
  adostruct: TADODataSet;
  nometabelacdx: string;
  str: string;
  caminho: string;
begin
  result := false;
  if copy(diretorio, length(diretorio) - 1, 1) <> '\' then
    diretorio := diretorio + '\';
  caminho := diretorio;
  adostruct := TADODataSet.create(nil);

  // faça a conexão
  AdoConnection := TadoConnection.create(nil);
  AdoConnection.LoginPrompt := false;

  AdoConnection.ConnectionString := 'Provider=VFPOLEDB.1;Data Source =' +
    caminho + ';Collating Sequence=machine';
  AdoConnection.Open();

  // use a tabela
  // copie a estrutura
  // modifique a tabelaestrutura
  // feche as tabelas
  AdoCommand := TAdoCommand.create(nil);
  AdoCommand.Connection := AdoConnection;
  AdoCommand.CommandType := cmdText;

  result := true;

  // nometabela := uppercase(nometabela + '.DBF');

  try
    try

      str := StrCrieTabela_SQL(adoVirtual, nometabela);
      // GenericoAdoEdite(str, diretorio);
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // use a tabela recem criada de formato visualfoxpro e cria uma de formato dbaseIII com o prefixo 'FOX'
      str := 'execscript([CLoSE TABLES ]+CHR(13)+CHR(10)+' + '[USE BK' +
        nometabela + ']+CHR(13)+CHR(10)+' + '[COPY  TO  ' + nometabela +
        ' TYPE FOXPLUS]+CHR(13)+CHR(10)+' + '[CLoSE TABLES ]+CHR(13)+CHR(10))';
      AdoCommand.CommandText := str;
      AdoCommand.Execute;

      // GenericoAdoEdite(str, diretorio);

    except
      result := false;
    end;

  finally
    if FileExists(caminho + 'STR' + nometabela) then
      DeleteFile(PWideChar(caminho + 'STR' + nometabela));

    if FileExists(caminho + 'FOX' + nometabela) then
      DeleteFile(PChar(caminho + 'FOX' + nometabela));

    if copy(uppercase(nometabela), length(nometabela) - 3) <> '.DBF' then
      nometabela := nometabela + '.DBF';

    try
      DeleteFile(PWideChar(caminho + 'BK' + nometabela));
    except
    end;
  end;

end;

function CrieCAVALO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 20;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CULTURA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CICLO_VIDA';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO_PRO';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_HA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_PLANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'STAND';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCULTURA(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 20;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PERMANENTE';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CICLO_VIDA';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO_PRO';
      DataType := ftInteger;
      Precision := 6;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieMODELO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SEQ';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CULT';
      DataType := ftstring;
      Size := 3;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieSERVIC(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INDICE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'APAGADO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NINDICE';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTIPOMOV(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TPMOV';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCRICAO';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRUPO';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieVARIED(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESC';
      DataType := ftstring;
      Size := 20;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CULTURA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CICLO_VIDA';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'UNID';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO_PRO';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_HA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD_PLANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'STAND';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CLONAL';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODNOVO';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DESCR';
      DataType := ftstring;
      Size := 25;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COR';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ESTILO';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CORFUNDO';
      DataType := ftInteger;
      Precision := 10;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CORFRENTE';
      DataType := ftInteger;
      Precision := 10;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieFERDADOS(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_GERAL';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HORA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SUPERFICIE';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MEIO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FUNDO';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MEDIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'EVENTO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieFERGERAL(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_LOTE';
      DataType := ftInteger;
      Precision := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DTA_COCHO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO_FER';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM_FER';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ALT_MASS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TEM_AMB';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HUMID_AMB';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB2';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO_SEC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM_SEC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO_SEC';
      DataType := ftInteger;
      Precision := 9;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID_COCHO';
      DataType := ftInteger;
      Precision := 10;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieSEGUE(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SAFRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'LOTE';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SCS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOPROD';
      DataType := ftInteger;
      Precision := 7;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCLTADIAN(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUADRA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUM_MOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ADIANT';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VLR_HXN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FGTS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SALFAM';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INSS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HX';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXS';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HXN';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'HEFETIVA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PONTO';
      DataType := ftstring;
      Size := 62;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieCONTRATO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NCONTRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPO';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AREA';
      DataType := ftBCD;
      Precision := 19;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieFAMILIA(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SUBCOD';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftstring;
      Size := 45;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NASC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GRAUFAM';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SEXO';
      DataType := ftstring;
      Size := 1;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieGERPLANO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'SETOR';
      DataType := ftstring;
      Size := 2;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CENTRO';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NUMMOD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CODSER';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TIPOCAMPO';
      DataType := ftstring;
      Size := 1;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CriePARCEIRO(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NOME';
      DataType := ftstring;
      Size := 45;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CIDENT';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CPF';
      DataType := ftstring;
      Size := 14;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NASC';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'BAIXA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FAMILIA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'AGREG';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'MOBATIVA';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'CARTTRAB';
      DataType := ftstring;
      Size := 15;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'RESID';
      DataType := ftstring;
      Size := 45;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ECIVIL';
      DataType := ftstring;
      Size := 1;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CriePRGAREA(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 6;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'NCONTRA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'COD';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'GLEBA';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUA';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PROD';
      DataType := ftstring;
      Size := 3;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PLANT1';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PLANT2';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT1';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT2';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'QUANT3';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'PARC';
      DataType := ftstring;
      Size := 1;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieSALGERAL(tableName, diretorio: string): Boolean;
var
  adotabela: TADODataSet;
begin
  result := true;
  try
    adotabela := TADODataSet.create(nil);
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ID';
      DataType := ftInteger;
      Precision := 7;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'TRAB';
      DataType := ftstring;
      Size := 4;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'INICIO';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FIM';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'VALOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'REAJUST';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'FATOR';
      DataType := ftBCD;
      Precision := 19;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'DEMI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ADMI';
      DataType := ftDate;
    end;
    with adotabela.FieldDefs.AddFieldDef do
    begin
      Name := 'ULTATUAL';
      DataType := ftDate;
    end;
    adotabela.CreateDataSet;
    ptCrie_Nova_Tabela_DBF(tableName, diretorio, adotabela);
    adotabela.Destroy;
  except
  end;
end;

end.
