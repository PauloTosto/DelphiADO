unit funcoes_CriaTabelasExporta_Movimento;

interface

uses Windows, Messages, SysUtils, Variants, Classes, Forms, DB, Adodb,
  funcoes_transf_dbf;

function CrieTabelacltfolha(tableName: string): boolean;
function CrieTabelacltponto(tableName: string): boolean;
function CrieTabelactacentr(tableName: string): boolean;
function CrieTabelafrutadlt(tableName: string): boolean;
function CrieTabelalote(tableName: string): boolean;
function CrieTabelamovest(tableName: string): boolean;
function CrieTabelaproduto(tableName: string): boolean;
function CrieTabelatriag_mov(tableName: string): boolean;
function CrieTabelavendas(tableName: string): boolean;

implementation

function CrieTabelacltfolha(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelacltponto(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelactacentr(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelafrutadlt(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelalote(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelamovest(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelaproduto(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelatriag_mov(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

function CrieTabelavendas(tableName: string): boolean;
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
    Crie_Nova_Tabela_DBF(tableName, adotabela);
    adotabela.Destroy;
  except
  end;
end;

end.
