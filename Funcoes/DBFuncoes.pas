unit DBFuncoes;

interface
uses
  Windows,  Messages, Classes, SysUtils, Graphics, Controls,
   Dialogs, DBCtrls, DB,  DBTables,  ExtCtrls,  Mask,BDE ,ADODB,ADODBFuncoes; //, FileCtrl;



 function CrieTaBELAdbf(oTable:TTable):Boolean;
 function ReindexDBF(oTable:TTable):Boolean;
 function CrieNovoIndexDBF(oTable:TTable):Boolean;
 Function VerifiqueIndex(DBBase:TDataBase;oTable:TTable):Boolean;
 function DefinaTabelaGRUPOSERVICO(oTable:TTable):Boolean;

 function ManejeGeralTrocaFloat_Int(gdatabase:TDataBase;oTable:TTable):Boolean;



 // exemplo regene de um indice especifico
 // ex >; ver na definicao
 procedure fDbiRegenIndex(Tbl: TTable; IndexName, TagName: string; IndexNum: Word);

 procedure CrieIndexDbTrabalho(oTable:TTable);

 procedure RemoveCDXByte(dbDiretorio,dbFile:String);
  procedure RemoveMDXByte(dbDiretorio,dbFile:String);
 function ObtemDirdoAlias(Alias:string):string;
 procedure ChameDosCriaArq;
 procedure AdicionaAlias(NomeAlias,Caminho,Driver:string);
 Function ManejeObsSEFIP(gdatabase:TDataBase;oTable:TTable):Boolean;
 Function ManejeContrato(gdatabase:TDataBase;oTable:TTable):Boolean;
 function CreateField(FForm:TComponent;FDataset:TDataset; const FieldName :
                     string ) : TField;
 function CreateCalcField(FForm:TComponent;FDataset:TDataset;  const FieldName: string;
                                          FieldClass: TFieldClass;
                                          Size : Word ) : TField;
 function GenerateNewFieldName( AOwner : TComponent;
                                      const DatasetName : string;
                                      const FieldName : string ) : string;
 function ProcureDiretorio(caminho:string):boolean;
 Function ManejeVendas(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeMovEst(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeCtaCentro(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeCltCAD(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeItensFis(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeNFiscal(gdatabase:TDataBase;oTable:TTable):Boolean;
 Function ManejeTabAssoc(gDataBase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeRateio(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeAuxAprop(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeTipoMov(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeLancPrg(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejePrecoPrg(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeSmallInttoFloat(gdatabase:TDAtabase;oTable:TTable):Boolean;

 Function ManejeServic(gdatabase:TDAtabase;oTable:TTable):Boolean;

 Function ManejeFERIAS(gdatabase:TDataBase;oTable:TTable):Boolean;
 Function ManejeCLTFOLHA(gdatabase:TDataBase;oTable:TTable):Boolean;
 Function ManejeCLTPONTO(gdatabase:TDataBase;oTable:TTable):Boolean;

 Function ManejeAreas(gdatabase:TDataBase;oTable:TTable):Boolean;

 // melhor controlar saldo dos parceiros
 Function ManejeProduto(gdatabase:TDAtabase;oTable:TTable):Boolean;
 Function ManejeFecha(gdatabase:TDAtabase;oTable:TTable):Boolean;


 Function CompacteItensFis(gdatabase:TDataBase;oTable:TTable):Boolean;

 function PodeMudar(otable:TDataSet):boolean;
 procedure SalveAlteracoes(oTable : TDataSet);
 function DefinaCamposLinkCon(oTable:TTable):Boolean;
 function DefinaCamposAuxAprop(oTable:TTable):Boolean;
 function DefinaCamposModAprop(oTable:TTable):Boolean;
 function DefinaCamposRateioCR(oTable:TTable):Boolean;
 function DefinaCamposRateioDB(oTable:TTable):Boolean;
 function DefinaCamposIndPreco(oTable:TTable):Boolean;
 function DefinaCamposLnkVenda(oTable:TTable):Boolean;
 function DefinaCamposCLTPonto(oTable:TTable):Boolean;
 function DefinaCamposRecibo(oTable:TTable):Boolean;
 function DefinaCamposIRDEPEND(oTable:TTable):Boolean; //dependentes do IR
 function DefinaCamposTabSefip(oTable:TTable):Boolean; // tabela sefip
 function DefinaCamposIRDEDU(oTable:TTable):Boolean; // tabela sefip
 function DefinaCamposMovSEFIPOBS(oTable:TTable):Boolean; // tabela movimento sefip e obs

  function DefinaCamposProdTipo(oTable:TTable):Boolean;
  function DefinaCamposRain_Set(oTable:TTable):Boolean;


  //GRATIF
 function DefinaCamposDiariaDiferenciada(oTable:TTable):Boolean; // tabela movimento sefip e obs


 Function EsvazieTabela(gDataBase:TDAtabase;oTable:TTable):Boolean;

////
Function VerifiqueTabelaAnalise(DBDataBase:TDataBase;oTable:TTable):Boolean;


Function GereMax_Id(odataset:TDataSet):integer;
Function BeforePostGereMax_Id(odataset:TDataSet):Boolean;


implementation

// uses dmtrabalho;   tirei em 31/08/2005

uses funcoes_trab;


function ProcureDiretorio(caminho:string):boolean;
begin
result := DirectoryExists(caminho);

end;




function ReindexDBF(otable:TTable):boolean;
var
statusTable : boolean;
begin
result := true;
statusTable := oTable.Active;
with oTable do begin
 try
  if Active = true then  Active := false;
  Exclusive := true;
  Active := true;
  check(DBIRegenIndexes(oTable.Handle));
  Active := False;
  Exclusive := false;
 except
  Exclusive := false;
  Active := statusTable;
  result := false;
  ShowMessage('Falha ao Reindexar '+TableName)
 end;
 Active := statusTable;

end;
end;

function CrieNovoIndexDBF(otable:TTable):boolean;
var
statusTable : boolean;
begin
result := true;
statusTable := oTable.Active;
with oTable do begin
 try
  if Active = true then  Active := false;
  Exclusive := true;
  Active := true;
  check(DBIRegenIndexes(oTable.Handle));
  Active := False;
  Exclusive := false;
 except
  Exclusive := false;
  Active := statusTable;
  result := false;
  ShowMessage('Falha ao Reindexar '+TableName)
 end;
 Active := statusTable;

end;
end;

//Regenerate an index to ensure that it is up to date.

//This example uses the following input:

//  fDbiRegenIndex(Table1, 'ByCompany', '', 1);

//The procedure is:

procedure fDbiRegenIndex(Tbl: TTable; IndexName, TagName: string; IndexNum: Word);

begin
  Check(DbiRegenIndex(Tbl.DBHandle, nil, PAnsiChar(Tbl.TableName), nil,
    PAnsiChar(IndexName), PAnsiChar(TagName), IndexNum));
end;



procedure RemoveCDXByte(dbDiretorio,dbFile:String);
const
  value : Byte = 0;
var
  F: file of byte;
begin
 dbFile := dbDiretorio+DbFile;
 if not FileExists(dbFile) then
 begin
    showMessage('Falta Tabela:'+dbFile);
    exit;
 end;
 AssignFile(F, dbFile);
 Reset(F);
 try
  // posiciona no byte 28
  Seek(F,28);
  //  grava o valor 0 na posiçao
  Write(F,Value);
  finally

  CloseFile(F);
  end;
  // exclui o CDX, que não é mais Valido
  if FileExists(ChangeFileExt(dbFile,'.CDX')) then
     DeleteFile(ChangeFileExt(dbFile,'.CDX'));
end;






procedure RemoveMDXByte(dbDiretorio,dbFile:String);
const
  value : Byte = 0;
var
  F: file of byte;
begin
 dbFile := dbDiretorio+DbFile;
 if not FileExists(dbFile) then
 begin
    showMessage('Falta Tabela:'+dbFile);
    exit;
 end;
 AssignFile(F, dbFile);
 Reset(F);
 try
  // posiciona no byte 28
  Seek(F,28);
  //  grava o valor 0 na posiçao
  Write(F,Value);
  finally

  CloseFile(F);
  end;
  // exclui o CDX, que não é mais Valido
  if FileExists(ChangeFileExt(dbFile,'.MDX')) then
     DeleteFile(ChangeFileExt(dbFile,'.MDX'));
end;



Function CrieTaBELAdbf(oTable:TTable):Boolean;
var
ttable1 : TTable;
begin
with oTable do
begin
 result := false;
 active := false;

 if UPPERCASE(TableName) = 'GRATIF.DBF' then
 begin
     result := DefinaCamposDiariaDiferenciada(oTable);
     exit;
 end;

 if UPPERCASE(TableName) = 'LINKCON.DBF' then
 begin
     result := DefinaCamposLinkCon(oTable);
     exit;
 end;

{ if UPPERCASE(TableName) = 'FOLHAOLD.DBF' then // arquivo morto da folha
 begin
     result := DefinaCamposFolhaOld(oTable);
     exit;
 end;
 }

 if UPPERCASE(TableName) = 'PRODTIPO.DBF' then
 begin
     result := DefinaCamposProdTipo(oTable);
     exit;
 end;


  if UPPERCASE(TableName) = 'IRDEPEND.DBF' then
 begin
     result := DefinaCamposIRDEPEND(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'TABSEFIP.DBF' then
 begin
     result := DefinaCamposTabSefip(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'OBSSEFIP.DBF' then
 begin
     result := DefinaCamposMovSEFIPOBS(oTable);
     exit;
 end;




 if UPPERCASE(TableName) = 'IRDEDU.DBF' then  /// deduçào por dependente I.R.
 begin
     result := DefinaCamposIRDEDU(oTable);
     exit;
 end;



 if UPPERCASE(TableName) = 'AUXAPROP.DBF' then
 begin
     result := DefinaCamposAuxAprop(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'MODAPROP.DBF' then
 begin
     result := DefinaCamposModAprop(oTable);
     exit;
 end;

 if UPPERCASE(TableName) = 'RATEIOCR.DBF' then
 begin
     result := DefinaCamposRateioCR(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'RATEIODB.DBF' then
 begin
     result := DefinaCamposRateioDB(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'INDICES.DBF' then
 begin
     result := DefinaCamposIndPreco(oTable);
     exit;
 end;
 if UPPERCASE(TableName) = 'LNKVENDA.DBF' then
 begin
     result := DefinaCamposLnkVenda(oTable);
     exit;
 end;

 if UPPERCASE(TableName) = 'RECIBO.DBF' then
 begin
     result :=  DefinaCamposRecibo(oTable);
     exit;
 end;



 {if UPPERCASE(TableName) = 'TABASSOC.DBF' then
 begin
     result := ManejeTabAssoc
     exit;
 end;
}

{ if UPPERCASE(TableName) = 'CLTFOLHA.DBF' then
 begin
     result := DefinaCamposCltFOlha(oTable);
     exit;
 end;}
 if FieldDefs.Count < 1 then
 begin
    ShowMessage('Faltam as Definições de Campo da Tabela:'+TableName);
    exit;
 end;
 if not exists then
 begin
   try
      CreateTable
   except
      ShowMessage('Erro ao Criar Tabela:'+Tablename);
      exit;
   end;
 end;
end;
result := true;
end;

function DefinaCamposLinkCon(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'NUMCONTA';
       DataType := ftString;
        Size := 8;
    end;
    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 4;
      end;
      with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
      end;
      with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 2;
      end;
      with addfieldDef do begin
        Name := 'CODSER';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'ICODSER';
        DataType := ftInteger;
        Precision := 0;
      end;
  END;
  with oTable do
  if not exists then
  begin
   try
      CreateTable

   except
      ShowMessage('Erro ao Criar Tabela:'+Tablename);
      exit;
   end;
  end;
  result := true;
end;

function DefinaTabelaGRUPOSERVICO(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'COD';
       DataType := ftsmallInt;
    end;
    with addfieldDef do begin
        Name := 'NOME';
        DataType := ftString;
        Size := 25;
    end;
    with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
      end;
      with addfieldDef do begin
        Name := 'UNID';
        DataType := ftString;
        Size := 15;
    end;
    with addfieldDef do begin
        Name := 'INDPROD';
        DataType := ftFloat;
    end;
  END;
  with oTable do
  if not exists then
  begin
   try
      CreateTable

   except
      ShowMessage('Erro ao Criar Tabela:'+Tablename);
      exit;
   end;
  end;
  result := true;

end;



function DefinaCamposIndPreco(oTable:TTable):Boolean;
var
i : integer;
begin

  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'DATA';
       DataType := ftDate;
    end;
    with addFieldDef do begin
        Name := 'CACAU';
       DataType := ftFloat;
    end;
     with addFieldDef do begin
        Name := 'DOLAR';
       DataType := ftFloat;
    end;
    with addFieldDef do begin
        Name := 'UFIR';
       DataType := ftFloat;
    end;

  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IND1','SUBS(DTOS(DATA),1,6)',[ixExpression]);
    end;



   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

function DefinaCamposIRDepend(oTable:TTable):Boolean;
var
i : integer;
begin

  result := false;
  with oTable.FieldDefs do begin
    Clear;
   with addFieldDef do begin
        Name := 'CODCAD';
        DataType := ftString;
        Size := 4;
     end;
    with addFieldDef do begin
       Name := 'DATA';
       DataType := ftDate;
    end;
    with addFieldDef do begin
        Name := 'NDEPEND';
       DataType := ftSmallINT;
    end;
  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IDATA','CODCAD+SUBS(DTOS(DATA),1,6)',[ixExpression]);
    end;
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

function DefinaCamposMovSEFIPOBS(oTable:TTable):Boolean; // tabela movimento sefip e obs
var
i : integer;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'COD';
       DataType := ftString;
       size := 4;
    end;

    with addFieldDef do begin
        Name := 'DATA';
        DataType := ftDAte;

    end;
    with addFieldDef do begin
        Name := 'TPSEFIP';
       DataType := ftString;
       size := 2;
    end;
    with addFieldDef do begin
        Name := 'ENTSAISEFIP';
       DataType := ftString;
       size := 2;
     end;
    with addFieldDef do begin
        Name := 'OBS';
       DataType := ftString;
       size := 60;
     end;


  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('I1','COD+SUBS(DTOS(DATA),1,6)',[ixExpression]);
    end;
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;



function DefinaCamposRain_Set(oTable:TTable):Boolean; // tabela movimento sefip e obs
var
i : integer;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'SETOR';
       DataType := ftstring;
       Size := 2;
    end;
    with addFieldDef do begin
        Name := 'PROD';
       DataType := ftString;
       size := 3;
    end;
    with addFieldDef do begin
        Name := 'DESCRICAO';
       DataType := ftString;
       size := 30;
     end;
     with addFieldDef do begin
        Name := 'TPCERTIF';
       DataType := ftSmallInt;

    end;
    with addFieldDef do begin
       Name := 'DTA_INI';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_FIM';
       DataType := ftDate;
       Precision := 0;
    end;

  END;
  with oTable do
  begin
   if not exists then
    try
      CreateTable
//IndexDefs.Clear;
 //      AddIndex('IRAN1','SETOR',[]);
 //      IndexDefs.Update;
//
    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;


function DefinaCamposProdTipo(oTable:TTable):Boolean; // tabela movimento sefip e obs
var
i : integer;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'COD';
       DataType := ftSmallInt;
    end;
    with addFieldDef do begin
        Name := 'PROD';
       DataType := ftString;
       size := 3;
    end;
    with addFieldDef do begin
        Name := 'DESCRICAO';
       DataType := ftString;
       size := 30;
     end;
     with addFieldDef do begin
        Name := 'CERTIF';
       DataType := ftSmallInt;
     //  size := 3;
    end;
    // para o valor
    with addFieldDef do begin
       Name := 'DTA_INI';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_FIM';
       DataType := ftDate;
       Precision := 0;
    end;

  END;
  with oTable do
  begin
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

function DefinaCamposDiariaDiferenciada(oTable:TTable):Boolean; // tabela movimento sefip e obs
var
i : integer;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'NUM_MOD';
       DataType := ftString;
       size := 2;
    end;
    with addFieldDef do begin
        Name := 'CODSER';
       DataType := ftString;
       size := 3;
    end;
    with addFieldDef do begin
        Name := 'SETOR';
       DataType := ftString;
       size := 2;
    end;
     with addFieldDef do begin
        Name := 'PERCENT';
       DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'VLRDIARIA';
       DataType := ftFloat;
    end;
     // para o valor
    with addFieldDef do begin
       Name := 'DTA_INI';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_FIM';
       DataType := ftDate;
       Precision := 0;
    end;
 // inicio validade da diaria especial e fim de validade
    with addFieldDef do begin
       Name := 'INI_VAL';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'FIM_VAL';
       DataType := ftDate;
       Precision := 0;
    end;


  END;
  with oTable do
  begin
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;




function DefinaCamposIRDEDU(oTable:TTable):Boolean; // tabela sefip
var
i : integer;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
   with addFieldDef do begin
        Name := 'DATA';
        DataType := ftDAte;

     end;
    with addFieldDef do begin
        Name := 'DEDUCAO';
        DataType := ftFloat;

     end;


  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('ID1','DATA',[]);
    end;
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;


function DefinaCamposTabSefip(oTable:TTable):Boolean;
var
i : integer;
begin

  result := false;
  with oTable.FieldDefs do begin
    Clear;
   with addFieldDef do begin
        Name := 'COD';
        DataType := ftString;
        Size := 2;
     end;
    with addFieldDef do begin
        Name := 'DESCRICAO';
        DataType := ftString;
        Size := 100;
     end;
      with addFieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 2;
     end;


  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('I1','COD',[]);
    end;
   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

{
otable.Columns.Add("DTA_INI", System.Type.GetType("System.DateTime"));
            otable.Columns.Add("DTA_FIM", System.Type.GetType("System.DateTime"));
            otable.Columns.Add("OBS", System.Type.GetType("System.String"));
            otable.Columns[otable.Columns.Count - 1].MaxLength = 25;

}


function DefinaCamposCLTPONTO(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'DATA';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_INI';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_FIM';
       DataType := ftDate;
       Precision := 0;
    end;

    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'FAZMOV';
        DataType := ftString;
        Size := 4;
      end;
      with addfieldDef do begin
        Name := 'TRAB';
        DataType := ftString;
        Size := 4;
      end;
      with addfieldDef do begin
        Name := 'TIPOMOV';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'CODSER';
        DataType := ftString;
        Size := 3;
      end;
        with addFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;

     end;

      with addfieldDef do begin
        Name := 'SEMANA';
        DataType := ftString;
        Size := 30;
      end;
        with addFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;

     end;
      with addfieldDef do begin
        Name := 'BL';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'OK';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'DIARIA';
        DataType := ftFloat;

     end;
     with addfieldDef do begin
        Name := 'DIA1';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA2';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA3';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA4';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA5';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA6';
        DataType := ftString;
        Size := 2;
      end;
     with addfieldDef do begin
        Name := 'DIA7';
        DataType := ftString;
        Size := 2;
      end;
    with addFieldDef do begin
       Name := 'DTA_INI';
       DataType := ftDate;
       Precision := 0;
    end;
    with addFieldDef do begin
       Name := 'DTA_FIM';
       DataType := ftDate;
       Precision := 0;
    end;
    with addfieldDef do begin
        Name := 'OBS';
        DataType := ftString;
        Size := 25;
      end;
      with addfieldDef do begin
        Name := 'NOTURNO';
        DataType := ftString;
        Size := 1;
      end;


  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IMAX1','MOD_ID',[]);
     Add('IMAX2','OBJ_ID',[]);
    end;

   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

function DefinaCamposAuxAprop(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'MOD_ID';
       DataType := ftInteger;
       Precision := 0;
    end;
    with addFieldDef do begin
        Name := 'OBJ_ID';
       DataType := ftInteger;
       Precision := 0;
    end;
    with addfieldDef do begin
        Name := 'SETOR_RAT';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 4;
      end;
      with addfieldDef do begin
        Name := 'LOTE';
        DataType := ftString;
        Size := 1;
      end;
      with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'CODSER';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
      end;
      with addfieldDef do begin
        Name := 'SETOR_CRE';
        DataType := ftString;
        Size := 2;
      end;
       with addfieldDef do begin
         Name := 'CENTRO_CRE';
         DataType := ftString;
         Size := 4;
       end;
       with addfieldDef do begin
         Name := 'NUM_MOD_CR';
         DataType := ftString;
         Size := 3;
       end;
      with addfieldDef do begin
        Name := 'CODSER_CRE';
        DataType := ftString;
        Size := 3;
      end;

  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IMAX1','MOD_ID',[]);
     Add('IMAX2','OBJ_ID',[]);
    end;

   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

Function ManejeAUXAPROP(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'LOTE' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
     begin
         oTable.indexFiles.Add('AUXAPROP.CDX');
        // if ( uppercase(oTable.TableName) = 'RATEIOCR.DBF') then oTable.indexFiles.Add('RATEIOCR.CDX');
     end;
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);



if oTable.IndexFiles.Count < 1 then
begin
  oTable.indexFiles.Add('AUXAPROP.CDX');
 // if ( uppercase(oTable.TableName) = 'RATEIODB.DBF') then oTable.indexFiles.Add('RATEIODB.CDX');
 // if ( uppercase(oTable.TableName) = 'RATEIOCR.DBF') then  oTable.indexFiles.Add('RATEIOCR.CDX');
end;
tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'LOTE' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  begin
    DefinaCamposAuxAprop(NovaTAb);
     active := true;
  end;

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;



end;




function DefinaCamposModAprop(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'MOD_ID';
       DataType := ftInteger;
       Precision := 0;
    end;

    with addfieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 10;
    end;
    with addfieldDef do begin
        Name := 'LINHA';
        DataType := ftString;
        Size := 50;
     end;
    with addfieldDef do begin
        Name := 'DESC';
        DataType := ftString;
        Size := 30;
     end;
     with addfieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;

     with addfieldDef do begin
        Name := 'TPRATEIO';
        DataType := ftInteger;
        Precision := 0;
     end;
       with addfieldDef do begin
        Name := 'TPPARCERIA';
        DataType := ftBoolean;

     end;

  END;
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IMA1','MOD_ID',[]);
     Add('IMA2','DESC',[]);
    end;



   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;
end;

function DefinaCamposLnkVenda(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'MOD_ID';
       DataType := ftInteger;
       Precision := 0;
    end;

    with addfieldDef do begin
        Name := 'DATA';
        DataType := ftDate;
    end;
    with addfieldDef do begin
        Name := 'ORIGEM';
        DataType := ftString;
        Size := 1;
     end;
     with addfieldDef do begin
        Name := 'SAFRA';
        DataType := ftString;
        Size := 4;
     end;

     with addfieldDef do begin
        Name := 'CONTRATO';
        DataType := ftString;
        Size := 3;
     end;
     with addfieldDef do begin
        Name := 'LOTE';
        DataType := ftString;
        Size := 3;
     end;
     with addfieldDef do begin
        Name := 'FIRMA';
        DataType := ftString;
        Size := 2;
     end;


     with addfieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;

     with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        size := 2;
     end;
     with addfieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 4;
     end;
     with addfieldDef do begin
        Name := 'QUADRA';
        DataType := ftString;
        Size := 3;
     end;
      with addfieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
      end;



  END;
  with oTable do
  begin
   { with IndexDefs do begin
     Clear;
     Add('IMA1','MOD_ID',[]);
     Add('IMA2','DESC',[]);
    end;}



   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;


end;



function DefinaCamposRecibo(oTable:TTable):Boolean;
begin
{result := false;             31/08/2005
oTable.FieldDefs.Assign(dmtrab.tblCLTPonto.FieldDefs);
  with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IR1','DTOS(DATA)+FAZMOV+TRAB',[ixExpression]);
     Add('IR2','DTOS(DATA)+TRAB',[ixExpression]);
     Add('IR3','DTOS(DATA)+TIPOMOV+SETOR+TRAB',[ixExpression]);
     Add('IR4','OK+SUBS(DTOS(DATA),1,6)',[ixExpression]);
     Add('IR5','FAZMOV+BL+NUM_MOD+CODSER+DTOS(DATA)',[ixExpression]);
     Add('IR6','TRAB+DTOS(DATA)',[ixExpression]);
   end;



   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;



 }
end;

Function ManejeRateio(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'QUANT_PA' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
     begin
         if ( uppercase(oTable.TableName) = 'RATEIODB.DBF') then  oTable.indexFiles.Add('RATEIODB.CDX');
         if ( uppercase(oTable.TableName) = 'RATEIOCR.DBF') then oTable.indexFiles.Add('RATEIOCR.CDX');
     end;
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);



if oTable.IndexFiles.Count < 1 then
begin
  if ( uppercase(oTable.TableName) = 'RATEIODB.DBF') then oTable.indexFiles.Add('RATEIODB.CDX');
  if ( uppercase(oTable.TableName) = 'RATEIOCR.DBF') then  oTable.indexFiles.Add('RATEIOCR.CDX');
end;
tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'QUANT_PA' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  begin
     if (uppercase(TableName) = 'RATEIODB.DBF') then
         DefinaCamposRateioDB(novaTab);
    if (uppercase(TableName) = 'RATEIOCR.DBF') then
         DefinaCamposRateioCR(novaTab);
      active := true;
  end;

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    if novatab.FieldByName('PARC').asString <> 'P' then
    begin
       novatab.FieldByName('QUANT_FR').asFloat := FieldbyName('QUANT').asFloat;
       novatab.FieldByName('VLR_FR').asFloat := FieldbyName('VALOR').asFloat;
       novatab.FieldByName('BASERAT_FR').asFloat := FieldbyName('BASERAT').asFloat;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;



end;





function DefinaCamposRateioCR(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addfieldDef do begin
        Name := 'RAT_ID';
        DataType := ftInteger;
      end;

    with addfieldDef do begin
        Name := 'DATA';
        DataType := ftDate;
      end;
    with addfieldDef do begin
       Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;
    with addfieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 10;
    end;
    with addfieldDef do begin
        Name := 'HIST';
        DataType := ftString;
        Size := 40;
    end;

    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 4;
     end;
    with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 3;
    end;
    with addfieldDef do begin
       Name := 'CODSER';
       DataType := ftString;
       Size := 3;
    end;
    with addfieldDef do begin
        Name := 'ICODSER';
        DataType := ftInteger;
        Precision := 0;
      end;

    with addfieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
//        Precision := 0;
      end;

      with addfieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
  //      Precision := 0;
      end;
      with addfieldDef do begin
        Name := 'BASERAT';
        DataType := ftFloat;
      end;
     with addfieldDef do begin
       Name := 'PARC';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'SETOR_CRE';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO_CRE';
        DataType := ftString;
        Size := 4;
     end;
    with addfieldDef do begin
        Name := 'NUM_MOD_CR';
        DataType := ftString;
        Size := 3;
    end;
    with addfieldDef do begin
       Name := 'CODSER_CRE';
       DataType := ftString;
       Size := 3;
    end;
    with addfieldDef do begin
       Name := 'LOTE';
       DataType := ftString;
       Size := 3;
    end;

      with addfieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_PA';
        DataType := ftFloat;
      end;


  end;
    with oTable do
  begin
    with IndexDefs do begin
     Clear;
     Add('IRAT1','RAT_ID',[]);
     Add('IRAT3','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);
    end;


   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;

end;

function DefinaCamposRateioDB(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addfieldDef do begin
        Name := 'RAT_ID';
        DataType := ftInteger;
      end;

    with addfieldDef do begin
        Name := 'DATA';
        DataType := ftDate;
      end;
    with addfieldDef do begin
       Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;
    with addfieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 10;
    end;
    with addfieldDef do begin
        Name := 'HIST';
        DataType := ftString;
        Size := 40;
    end;

    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 4;
     end;
    with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
       Name := 'CODSER';
       DataType := ftString;
       Size := 3;
    end;
    with addfieldDef do begin
        Name := 'ICODSER';
        DataType := ftInteger;
        Precision := 0;
      end;

    with addfieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
//        Precision := 0;
      end;

      with addfieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
  //      Precision := 0;
      end;
      with addfieldDef do begin
        Name := 'BASERAT';
        DataType := ftFloat;
      end;
     with addfieldDef do begin
       Name := 'PARC';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'SETOR_CRE';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'CENTRO_CRE';
        DataType := ftString;
        Size := 4;
     end;
    with addfieldDef do begin
        Name := 'NUM_MOD_CR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
       Name := 'CODSER_CRE';
       DataType := ftString;
       Size := 3;
    end;
     with addfieldDef do begin
       Name := 'LOTE';
       DataType := ftString;
       Size := 3;
    end;

      with addfieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_PA';
        DataType := ftFloat;
      end;


  end;
    with oTable do
  begin
    with IndexDefs do begin
     Clear;
      Add('IRAT1','RAT_ID',[]);
      Add('IRAT3','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);

    end;


   if not exists then
    try
      CreateTable

    except
        ShowMessage('Erro ao Criar Tabela:'+Tablename);
        exit;
     end;
  end;
  result := true;

end;





Function VerifiqueIndex(DBBase:TDataBase;oTable:TTable):Boolean;
//var
//List : Tlist;
//oIndex : TIndexDef;
//NovaTable : TTable;
//i : integer;
begin
result := true;
with oTable do
begin
 active := false;
{ if (UpperCase(TableName) = 'CONTRATO.DBF') and (date < strtodate('18/02/2002'))
 then
 begin
   ShowMessage('Lembrar do Problema com CONTRATO.DBF');
   exit;
 end;}
 if not FileExists(DBBase.Directory+ChangeFileExt(oTable.TableName,'.CDX')) then
 begin

   RemoveCDXByte(DBBase.Directory,oTable.TableName);
   //if (oTable.TableName = 'CADEST.DBF') or (oTable.TableName = 'ARMAZEM.DBF') or

  //   result := true;
   //   exit;

   try
     CrieIndexDbTRabalho(oTable);
    except
      result := false;
      exit;
    end;
   {if indexDefs.Count > 1 then
   begin
     RemoveCDXByte(DBBase.Directory,oTable.TableName);
     NovaTable := TTable.Create(oTable.owner);
     with NovaTable do
     begin
        IndexDefs.Assign(oTable.IndexDefs);
     end;
     oTable.IndexDefs.Clear;
     oTable.indexName := '';
     for i := 0 to NovaTable.IndexDefs.Count - 1 do
       with NovaTable.IndexDefs[i] do
       begin
         oTable.AddIndex(Name,Fields,Options);
       end;
     otable.IndexDefs.Update;
     NoVaTable.Destroy;
   end
   else
   begin


   end;}

   if IndexFiles.Count < 1 then
   begin
      //ShowMessage('Essa Tabela Nao tem IndexFile:'+TableName);
      exit;
   end;
   if not FileExists(DBBase.Directory+ChangeFileExt(oTable.TableName,'.CDX')) then
      result := false;
 end;
end;

end;



{procedure ptAddIndex(oTable:TTable;const NameIdx, FieldsExp: string; Options: TIndexOptions;
  const DescFields: string);

 function IndexFieldOfs(const FieldName: string;oTable:TTable;IndexDesc:IDXDesc): Integer;
  var
    FieldNo: Integer;
  begin
  with oTable do
  begin
    FieldNo := FieldDefs.Find(FieldName).FieldNo;
    for Result := 0 to IndexDesc.iFldsInKey - 1 do
      if IndexDesc.aiKeyFld[Result] = FieldNo then Exit;
        DatabaseErrorFmt('Falta Indice do Campo', [FieldName], otable);
    Result := -1;
  end;
  end;

var
  IndexDesc: IDXDesc;
  LocaleSave: TLocale;
  POs : Integer;
//  NativeTableName: DBITBLNAME;
begin
with oTable do
begin

 if Active = false then
     active := true;

  FillChar(IndexDesc,SizeoF(IndexDesc),0);
  with IndexDesc do
  begin
    StrPCopy(szName,ChangeFileExt(TableName,'.CDX'));
    StrPCopy(szTagName,NameIdx);
    bPrimary := ixPrimary in Options;
    bUnique := ixUnique in Options;
    bDescending := (ixDescending in Options) and (DescFields = '');
    bMaintained := not (ixNonMaintained in Options);
    Word(bCaseInsensitive) := Word(ixCaseInsensitive in Options);
    if ixExpression in Options then
    begin
      bExpIdx := True;
      AnsiToNative(Locale, FieldsExp, szKeyExp, SizeOf(szKeyExp) - 1);
      //strcopy(szKeyExp,Fields);
    end else
    begin
      Pos := 1;
      while (Pos <= Length(FieldsExp)) and (iFldsInKey < DBIMAXFLDSINKEY) do
      begin
        aiKeyFld[iFldsInKey] :=
          FieldDefs.Find(ExtractFieldName(FieldsExp, Pos)).FieldNo;
        abDescending[iFldsInKey] := bDescending;
        Inc(iFldsInKey);
      end;
      if (DescFields <> '') then
      begin
        bDescending := True;
        Pos := 1;
        while Pos <= Length(DescFields) do
          abDescending[IndexFieldOfs(ExtractFieldName(DescFields, Pos),oTable,IndexDesc)] := True;
      end;
    end;
  end;
 if Active = false then
     active := true;
   CheckBrowseMode;
  CursorPosChanged;
  Check(DbiAddIndex(DBHandle, Handle, nil, nil, IndexDesc, nil));

end;
end;}

function ObtemDirdoAlias(Alias:string):string;
var
 AliasNames,AliasParams : TStrings;
 i,j : integer;
begin
 Result := '';
 AliasParams := TStringList.Create;
 AliasNames   := TStringList.Create;
 try
   Session.GetAliasNames(AliasNames);
   for i := 0 to AliasNames.Count - 1 do begin
     if CompareTExt(AliasNames[i],Alias) = 0 then
     begin
        Session.GetAliasParams(Alias,AliasPArams);
        for j := 0 to AliasPArams.Count-1 do begin
          if Pos('PATH=',AliasPArams[j]) <> 0 then begin
             result := Copy(AliasPArams[j],6,Length(AliasParams[j]));
             break;
          end;
        end;
        break;
      end;
    end;
   finally
    AliasParams.Free;
    AliasNames.Free;
   end;
end;

procedure ChameDosCriaArq;
var
tdir,tdir2 : string;
i,j : integer;
SI: TStartupInfo;
PI: TProcessInformation;
rc : boolean;
ListTable : TList;

begin
  tdir2 := 'C:\NOVOSIS\';
  tdir := '';
  if (FileExists('\NOVOSIS\CriaArq.EXE') = false) then
  begin
     ShowMessage('Falta CriaArq.EXE em \NovoSis');
     exit;
  end;
  if (FileExists('C:\COMMAND.COM') = true) then
  begin
     tdir := 'C:\COMMAND.COM /C C:\NOVOSIS\CRIAARQ.EXE';
  end
  else
  begin
     if (FileExists('C:\WINDOWS\COMMAND.COM') = true) then
        tdir := 'C:\WINDOWS\COMMAND.COM /C C:\NOVOSIS\CRIAARQ.EXE'
     else
        ShowMessage('Não Encontrei COMMAND.COM em C:\ ou C:\WINDOWS');
  end;
  if tdir = '' then exit;
  ListTable := TList.Create;
  for i := 0 to Session.DAtaBaseCount - 1 do
  begin
     if Session.Databases[i].Connected = true then
        with Session.Databases[i] do begin
           for j := 0 to DataSetCount - 1 do
               if Datasets[j] is TTable then
                  ListTable.add(TTable(DataSets[j]));
           Connected := false;
        end;
  end;

  FillChar(SI, SizeOf(SI), 0);
  SI.cb := SizeOf(SI);
  SI.wShowWindow := SW_ShowMinimized;
  rc := CreateProcess(
  nil,
    PCHAR(tdir),
       nil,
        nil,
         False,
          0,
          nil,
           PCHAR(tdir2),
           SI,
            PI);
  if rc then
      WaitForSingleObject(PI.hProcess,
              INFINITE);
  for i := 0 to Session.DAtaBaseCount - 1 do
      if Session.Databases[i].Connected = false then
         Session.Databases[i].Connected := true;
  for i := 0 to ListTable.Count - 1 do begin
    TTable(ListTable.Items[i]).active := true;
    TTable(ListTable.Items[i]).Refresh;
  end;
end;


function CreateField(FForm:TComponent;FDataset:TDataset; const FieldName :
                                           string ) : TField;
begin
  { First, try to find an existing field object. FindField is the same   }
  { as FieldByName, but does not raise an exception if the field object  }
  { cannot be found.  }

  Result := FDataset.FindField( FieldName );

  if Result = nil then
  begin
    { If an existing field object cannot be found... }
    { Instruct the FieldDefs object to create a new field object }

    Result := FDataset.FieldDefs.Find( FieldName ).CreateField( FDataset.Owner );

    { The new field object must be given a name so that it may appear in }
    { the Object Inspector. The Delphi default naming convention is used.}

    Result.Name := GenerateNewFieldName(FForm.Owner, FDataset.Name, FieldName);
  end;
end; {= TRzBusinessComponent.CreateField =}

function CreateCalcField(FForm:TComponent;FDataSet:TDataSet; const FieldName: string;
                                               FieldClass: TFieldClass;
                                               Size : Word ) : TField;
begin
  Result := FDataset.FindField( FieldName );

  if Result = nil then
  begin
    if FieldClass = nil then
       ShowMessage('Classe Desconhecida');
 //     DBErrorFmt( 'Classe Campo Desconhecida', [ FieldName ] );

    { Create desired field object using a class reference variable }
    Result := FieldClass.Create( FDataSet.Owner );
    try
      Result.FieldName := FieldName;

      { Size is only necessary for the following types }
      if ( Result is TStringField ) or
         ( Result is TBytesField ) or
         ( Result is TVarBytesField ) then
      begin
        Result.Size := Size;
      end;
      Result.Calculated := True;
      if FDataSet <> nil then
         Result.Dataset := FDataset;

      Result.Name := GenerateNewFieldName(FForm.Owner, FDataset.Name,FieldName);
    except
      Result.Free;       { If an error occurs, be sure to release memory }
      raise;
    end;
  end;
end; {= TRzBusinessComponent.CreateCalcField =}



function GenerateNewFieldName( AOwner : TComponent;
                                      const DatasetName : string;
                                      const FieldName : string ) : string;
var
  I : Integer;
  NewName : string;
  Done : Boolean;

  function ComponentExists( AOwner : TComponent;
                            const CompName : string ) : Boolean;
  var
    I : Integer;
  begin
    Result := False;
    for I := 0 To AOwner.ComponentCount - 1 do
    begin
      if AnsiCompareText( CompName, AOwner.Components[ I ].Name ) = 0 then
      begin
        Result := True;
        Break;
      end;
    end;
  end; {= ComponentExists =}


begin {= GenerateNewFieldName =}
  NewName := DatasetName;
  for I := 1 to Length( FieldName ) do
  begin
    if FieldName[ I ] in [ '0'..'9', '_', 'A'..'Z', 'a'..'z' ] then
      NewName := NewName + FieldName[ I ];
  end;

  if ComponentExists( AOwner, NewName ) then
  begin
    I := 1;
    Done := False;
    repeat
      Inc( I );
      if not ComponentExists( AOwner, NewName + IntToStr( I ) ) then
      begin
        Result := NewName + IntToStr( I );
        Done := True;
      end;
    until Done;
  end
  else
    Result := NewName;
end; {= TRzBusinessComponent.GenerateNewFieldName =}
procedure AdicionaAlias(NomeAlias,Caminho,Driver:string);
begin
 DBIInit(nil);
 DBIAddAlias(nil,PAnsiChar(NomeAlias),PAnsiChar(driver),PAnsiChar('PATH:'+Caminho),true);
 DBIExit;
end;


{

  AADD( Arquivos, ArqNew("12","LNKVENDA",|"ILV1","ILV2"|,"LVE","1",|"PROD+SAFRA+LOTE+SETOR",;
                     "PROD+CSAFRA+CONT"| ) )

  AADD( Arquivos, ArqNew("13","LIVRO",|"LV11","LV12","LV13"|,"LV","1",|"COD+STR(NORDEM,2)+TIPO","COD","DESC"| ) )

  AADD( Arquivos, ArqNew("14","CODFISC",|"CF11"|,"CF","1",|"COD"| ) )

#ifdef MLSA

  AADD( Arquivos, ArqNew("15","ANALISE",|"INAL1","IANAL2" |,"ANA","1",;
       | "SETOR+DTOS(DATANAL)+QUA","SETOR+QUA+DTOS(DATANAL)"| ) )
#else
  AADD(Arquivos,)
#endif



 }






procedure CrieIndexDBTrabalho(oTable:TTable);
begin
try
  with oTable do
  begin
    active := false;

    IndexName := '';
    if UpperCase(TableName) = 'PRODUTO.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IPRO1','SETOR+GLEBA+DTOS(DATAP)',[ixExpression]);
       AddIndex('IPRO2','PROD+SETOR+QUA+DTOS(DATAP)',[ixExpression]);
       AddIndex('IPRO3','DTOS(DATAP)',[ixExpression]);
       AddIndex('IPRO4','SETOR+GLEBA+QUA',[ixExpression]);
       AddIndex('IPRO5','PROD+SAFRA+LOTE+SETOR',[ixExpression]);
       IndexDefs.Update;
       exit;
     end;

  // Links do Lote

    if UpperCase(TableName) = 'CATPROD.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICAT1','COD',[]);
       AddIndex('ICAT2','DESC',[]);
       IndexDefs.Update;
       exit;
       end;

     if UpperCase(TableName) = 'IRDEPEND.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IDATA','CODCAD+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
     if UpperCase(TableName) = 'TABSEFIP.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('I1','COD',[]);
       IndexDefs.Update;
       exit;
      end;
     if UpperCase(TableName) = 'OBSSEFIP.DBF' then
     begin

       IndexDefs.Clear;
       AddIndex('I1','COD+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
      end;


     if UpperCase(TableName) = 'IRDEDU.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('ID1','DATA',[]);
       IndexDefs.Update;
       exit;
      end;

    if UpperCase(TableName) = 'LOTE.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ILOT1','SETOR+PROD+SAFRA+LOTE',[ixExpression]);
       AddIndex('ILOT2','PROD+SAFRA+DTOS(APRONTE)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'SEGUE.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISEG1','PROD+SAFRA+LOTE+SETOR',[ixExpression]);
       AddIndex('ISEG2','PROD+SETOR+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'SERVIC.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISERV1','COD',[]);
       AddIndex('ISERV2','DESC',[]);
       IndexDefs.Update;
       exit;
      end;
    if UpperCase(TableName) = 'MODELO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IMOD1','NUM+SEQ',[ixExpression]);
       AddIndex('IMOD2','PROD+TIPO+SEQ',[ixExpression]);
       AddIndex('IMOD3','NUM+COD',[ixExpression]);
       AddIndex('IMOD4','COD',[]);
       AddIndex('IMOD5','DESC',[]);
       IndexDefs.Update;
       exit;
       end;



    if UpperCase(TableName) = 'PAMODELO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPAM1','NUM+SEQ',[ixExpression]);
       AddIndex('IPAM2','NUM+STR(ARQ,3)+CHAVE',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'INSSERV.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISINS1','COD',[]);
       AddIndex('ISINS2','CODMAT',[]);
       IndexDefs.Update;
       exit;
      end;


   if UpperCase(TableName) = 'LANCPRG.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ILANC1','SUBS(DTOS(DATA),1,6)+GLEBA+NUM_MOD+TIPO+PROD+STR(ARQ,3)+CODSER+CHAVE',[ixExpression]);
       AddIndex('ILANC2','SETOR+GLEBA+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'PRECOPRG.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPRC1','NUM_MOD+TIPO+PROD+STR(ARQ,3)+CODSER+CHAVE',[ixExpression]);
       AddIndex('IPRC2','NUM_MOD+STR(ARQ,3)+CHAVE+CODSER+SUBS(DTOS(DATA),1,6)+SETOR+GLEBA',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'INDPRECO.DBF' then
   begin
       IndexDefs.Clear;
       AddIndex('IND1','SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
   end;
   if  UpperCase(TableName) = 'CADEST.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICES1','COD',[]);
       AddIndex('ICES2','DESC',[]);
       AddIndex('ICES3','TP_MAT+DESC',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;


   if UpperCase(TableName) = 'MOVEST.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IMES1','SUBS(DTOS(DATA),1,6)+COD+TIPO',[ixExpression]);
       AddIndex('IMES2','COD+DTOS(DATA)+TIPO',[ixExpression]);
      // AddIndex('IMES3','DTOS(DATA)',[ixExpression]);
              //AddIndex('IMES4','DTOS(DATAC)',[ixExpression]); tirar def..
       AddIndex('IMES5','DTOS(DATA)+GLEBA+NUM_MOD+TIPO+PROD+CODSER+COD',[ixExpression]);
       AddIndex('IMES6','MOV_ID',[]);
       AddIndex('IMES7','NUMERO',[]);
       IndexDefs.Update;
       exit;
       end;
   if  UpperCase(TableName) = 'ARMAZEM.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IARM1','COD',[]);
       IndexDefs.Update;
       exit;
       end;
   if  UpperCase(TableName) = 'CLASSMAT.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICLA1','COD',[]);
       AddIndex('ICLA2','NOME_MAT',[]);
       AddIndex('ICLA3','NOME_CONT',[]);
       IndexDefs.Update;
       exit;
       end;

  if  UpperCase(TableName) = 'COOPCAD.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICOO1','COD',[]);
       AddIndex('ICOO2','NOME',[]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'ENTSAI.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('NTXENT','COD+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

   if UpperCase(TableName) = 'COOPMOV.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IMCOO1','DTOS(DATA)+GLEBA',[ixExpression]);
       AddIndex('IMCOO2','COD+DTOS(DATA)+GLEBA',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
          //,"SUBS(DTOS(DATA),1,6)+NUM_MOD+CODSER"  acrescentar ???
   if UpperCase(TableName) = 'PARCMOV.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IMPAR1','DATA',[]);
       AddIndex('IMPAR2','SUBS(DTOS(DATA),1,6)+GLEBA+NUM_MOD+TIPO+PROD+CODSER',[ixExpression]);
       AddIndex('IMPAR3','GLEBA+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       AddIndex('IMPAR4','SUBS(DTOS(DATA),1,6)+NUM_MOD+CODSER',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'CLTFOLHA.DBF' then
       begin
      // ReindexDBF(
//       compactecltfolha;
       IndexDefs.Clear;
       AddIndex('ICLOF1','DTOS(DATA)+CENTRO+TRAB',[ixExpression]);
       AddIndex('ICLOF2','TRAB+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'ADIANTAM.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IADI1','DTOS(DATA)',[ixExpression]);
       AddIndex('IADI2','PROCEDE+COD+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CLTADIAN.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICADI1','SUBS(DTOS(DATA),1,6)+TRAB',[ixExpression]);
       AddIndex('ICADI2','TRAB+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;



    if UpperCase(TableName) = 'TABINSS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IINSS1','SUBS(DTOS(DATA),1,6)+STR(FAIXA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'TABSAL.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISAL1','SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'SALFAM.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISFAM1','SUBS(DTOS(DATA),1,6)+STR(FAIXA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

   if UpperCase(TableName) = 'TABASSOC.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IAssoc1','SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'INDICES.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IND1','SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'ICACAU.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ntxCAC','DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CLTCAD.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICLTC1','CODCAD',[]);
       AddIndex('ICLTC2','NOMECAD',[]);
       AddIndex('ICLTC3','SUBS(GLECAD,1,2)+CODCAD',[ixExpression]);
       AddIndex('ICLTC4','SUBS(GLECAD,1,2)+NOMECAD',[ixExpression]);
       AddIndex('ICLTC5','GLECAD',[]);
       AddIndex('ICLTC6','DTOS(ADMI)',[ixExpression]);
       AddIndex('ICLTC7','DTOS(DEMI)',[ixExpression]);
       AddIndex('ICLTC8','NUMERO',[]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CLTREAJ.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IREJ1','SUBS(DTOS(DATA),1,6)+TRAB',[ixExpression]);
       AddIndex('IREJ2','TRAB+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;



   if UpperCase(TableName) = 'CLTPONTO.DBF' then
       begin
       IndexDefs.Clear;
       //AddIndex('IP1','DTOS(DATA)+FAZMOV+TRAB',[ixExpression]);
       AddIndex('IP2','DTOS(DATA)+TRAB',[ixExpression]);
       AddIndex('IP3','DTOS(DATA)+TIPOMOV+SETOR+TRAB',[ixExpression]);
       //AddIndex('IP4','OK+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       //AddIndex('IP5','FAZMOV+BL+NUM_MOD+CODSER+DTOS(DATA)',[ixExpression]);
       //AddIndex('IP6','TRAB+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'FPONTO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IFP1','DTOS(DATA)+FAZMOV+TRAB',[ixExpression]);
       AddIndex('IFP2','DTOS(DATA)+TRAB',[ixExpression]);
       AddIndex('IFP3','DTOS(DATA)+TIPOMOV+SETOR+TRAB',[ixExpression]);
       AddIndex('IFP4','OK+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CLTFILHO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICLTF','CODCAD',[]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'CLTCODIG.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICLTCODG','INDCOD',[]);
       IndexDefs.Update;
       exit;
       end;


    if UpperCase(TableName) = 'FERIAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IRFER1','COD+SUBS(DTOS(AQUIS_INI),1,6)',[ixExpression]);
       AddIndex('IRFER2','COD+SUBS(DTOS(GOZO_INI),1,6)',[ixExpression]);
       AddIndex('IRFER3','DTOS(DATA)',[ixExpression]);
       AddIndex('IRFER4','DTOS(GOZO_INI)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
     if UpperCase(TableName) = 'CLTRESC.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IRESC1','COD',[]);
       AddIndex('IRESC2','DATAPG',[]);
       AddIndex('IRESC3','DATARESC',[]);
       IndexDefs.Update;
       exit;
       end;

     if UpperCase(TableName) = 'FORN_CLI.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IFOR1','NUMCONTA',[]);
       AddIndex('IFOR2','DESC2',[]);
       AddIndex('IFOR3','DESCRICAO',[]);
       IndexDefs.Update;
       exit;
       end;


    if UpperCase(TableName) = 'CTACENTR.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICTAC1','DOC+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       AddIndex('ICTAC2','DTOS(DATA)',[ixExpression]);
       AddIndex('ICTAC3','CODMAT+DOC+DTOS(DATA)',[ixExpression]);
       AddIndex('ICTAC4','MOV_ID',[]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'GUIATAB.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IGTAB1','LITERAL',[]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'TABIR.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ITABIR1','SUBS(DTOS(DATA),1,6)+str(FAIXA)',[IxExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CUSPARC.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('CPR1','SUBS(DTOS(DATA),1,6)',[IxExpression]);
       AddIndex('CPR2','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);
       IndexDefs.Update;
       exit;
    end;

    if UpperCase(TableName) = 'RATEIODB.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IRAT3','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);
       AddIndex('IRAT1','RAT_ID',[ixDescending]);
       IndexDefs.Update;
       exit;
    end;
    if UpperCase(TableName) = 'RATEIOCR.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IRAT3','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);
       AddIndex('IRAT1','RAT_ID',[ixDescending]);
       IndexDefs.Update;
       exit;
    end;


    if UpperCase(TableName) = 'MODAPROP.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IMA1','MOD_ID',[]);
       AddIndex('IMA2','DESC',[]);
       IndexDefs.Update;
       exit;
    end;
    if UpperCase(TableName) = 'AUXAPROP.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IMAX1','MOD_ID',[]);
       AddIndex('IMAX2','OBJ_ID',[]);
       IndexDefs.Update;
       exit;
    end;

    if UpperCase(TableName) = 'NFISCAL.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('INFIS1','ESTAB+TIPO+NORDEM+DTOS(DATA)',[ixExpression]);
       AddIndex('INFIS2','PROD+CONT+DTOS(DATA_EMI)',[ixExpression]);
       AddIndex('INFIS3','EMISSOR+DOC+SUBS(DTOS(DATA_EMI),1,6)',[ixExpression]);
       AddIndex('INFIS4','MOV_ID',[]);
       AddIndex('INFIS5','DATA_EMI',[]);
       IndexDefs.Update;
       exit;
    end;

    if UpperCase(TableName) = 'VENDAS.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('IVEN1','PROD+SAFRA+CONT',[ixExpression]);
       AddIndex('IVEN3','PROD+FIRMA+DTOS(DATA)',[ixExpression]);  // deixou de existi 'PROD+FIRMA+(DESCEND(SAFRA+CONT)
       AddIndex('IVEN4','MOV_ID',[]);
       AddIndex('IVEN5','OUTRO_ID',[]);
       IndexDefs.Update;
       exit;
    end;
    if UpperCase(TableName) = 'ITENSFIS.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('ITFIS1','EMISSOR+DOC+SUBS(DTOS(DATA_EMI),1,6)',[ixExpression]);
   //    AddIndex('ITFIS2','PROD+FORN_CLI+DESCEND(CONT)',[ixExpression]);
       AddIndex('ITFIS2','PROD+CONT+DTOS(DATA_EMI)+E_ORIG',[ixExpression]);
       AddIndex('ITFIS3','PROD+FORN_CLI+DTOS(DATA)',[ixExpression]);
       AddIndex('ITFIS4','PROD+E_ORIG+DTOS(DATA)',[ixExpression]);
       AddIndex('ITFIS5','OUTRO_ID',[]);
       IndexDefs.Update;
       exit;

    end;
    if UpperCase(TableName) = 'FIRMA.DBF' then
    begin
       IndexDefs.Clear;
       AddIndex('INDFIR','COD',[]);
       AddIndex('INDFIR2','CONTABIL',[]);
       IndexDefs.Update;
       exit;
    end;

    if UpperCase(TableName) = 'MOVFIN.DBF' then
    begin
      IndexDefs.Clear;
      AddIndex('IMOV1','DTOS(DATA) + DOC',[ixExpression]);
      AddIndex('IMOV2','DEBITO+DTOS(DATA)+DOC',[ixExpression]);
      AddIndex('IMOV3','CREDITO+DTOS(DATA)+DOC',[ixExpression]);
      AddIndex('IMOV4','DOC+DTOS(DATA)',[ixExpression]);
      AddIndex('IMOV5','EMISSOR+DOC_FISC+SUBS(DTOS(DATA_EMI),1,6)',[ixExpression]);
      AddIndex('IMOV6','DOC_DUPL',[ixExpression]);
      AddIndex('IMOV7','MOV_ID',[]);
      IndexDefs.Update;
      exit;
     end;

     if UpperCase(TableName) = 'MOV_FIN.DBF' then
     begin
      IndexDefs.Clear;
      AddIndex('IFIN1','DTOS(DATA) + DOC',[ixExpression]);
      AddIndex('IFIN6','OUTRO_ID',[]);
      AddIndex('IFIN7','MOV_ID',[]);
      AddIndex('IFIN2','ID',[]);
      IndexDefs.Update;
      exit;
     end;

     if UpperCase(TableName) = 'MOV_PGRC.DBF' then
     begin
      IndexDefs.Clear;
      AddIndex('IPGRC1','DTOS(DATA) + DOC',[ixExpression]);
      AddIndex('IPGRC6','OUTRO_ID',[]);
      AddIndex('IPGRC7','MOV_ID',[]);
      IndexDefs.Update;
      exit;
     end;

     if UpperCase(TableName) = 'MOV_APRO.DBF' then
     begin
      IndexDefs.Clear;
      AddIndex('IAPRO1','DTOS(DATA) + DOC',[ixExpression]);
      AddIndex('IAPRO6','OUTRO_ID',[]);
      AddIndex('IAPRO7','MOV_ID',[]);
      IndexDefs.Update;
      exit;
     end;



     if UpperCase(TableName) = 'BANCOS.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('IBAN1','NBANCO',[]);
       AddIndex('IBAN2','CONTAB',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'PLACON.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('IPLA1','NUMCONTA',[]);
       AddIndex('IPLA2','DESC2',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'GERPLANO.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('IPLANOGER1','SETOR',[]);
       AddIndex('IPLANOGER2','SETOR+CENTRO',[ixExpression]);
       AddIndex('IPLANOGER3','SETOR+CENTRO+NUMMOD',[ixExpression]);
       AddIndex('IPLANOGER4','SETOR+CENTRO+NUMMOD+CODSER',[ixExpression]);

       IndexDefs.Update;
       exit;
     end;

     if UpperCase(TableName) = 'HISTOR.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('IHIS1','COD',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'LNKCONTA.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('LCTA1','SETOR+CENTRO',[IxExpression]);
       AddIndex('LCTA2','CONTA',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'RELAC.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('ntx61','DEBITO',[]);
       AddIndex('ntx62','CREDITO',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'CADCUSTO.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('ntxCUS','COD',[]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'PFECHA.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('IFEC1','PROD+SAFRA+CONT+GLEBA',[IxExpression]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'RECPARC.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('RPR1','SUBS(DTOS(DATA),1,6)',[IxExpression]);
       AddIndex('RPR2','DOC+SUBS(DTOS(DATA),1,6)',[IxExpression]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'PARCFIS.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('PF1','SUBS(DTOS(DATA),1,6)',[IxExpression]);
       IndexDefs.Update;
       exit;
     end;
     if UpperCase(TableName) = 'RECIBO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IR1','DTOS(DATA)+FAZMOV+TRAB',[ixExpression]);
       AddIndex('IR2','DTOS(DATA)+TRAB',[ixExpression]);
       AddIndex('IR3','DTOS(DATA)+TIPOMOV+SETOR+TRAB',[ixExpression]);
       AddIndex('IR4','OK+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       AddIndex('IR5','FAZMOV+BL+NUM_MOD+CODSER+DTOS(DATA)',[ixExpression]);
       AddIndex('IR6','TRAB+DTOS(DATA)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'AVULSO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IAV1','CODCAD',[]);
       AddIndex('IAV2','NOMECAD',[]);
       AddIndex('IAV3','SUBS(GLECAD,1,2)+CODCAD',[ixExpression]);
       AddIndex('IAV4','SUBS(GLECAD,1,2)+NOMECAD',[ixExpression]);
       AddIndex('IAV5','GLECAD',[]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'AREAJUST.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IAREJ1','SUBS(DTOS(DATA),1,6)+TRAB',[ixExpression]);
       AddIndex('IAREJ2','TRAB+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'LINKCON.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ILINK1','NUMCONTA',[]);
       AddIndex('ILINK2','SETOR+CENTRO+NUM_MOD+CODSER',[ixExpression]);
       AddIndex('ILINK3','SETOR+NUM_MOD+CODSER+STR(ICODSER,6)+CENTRO+NUMCONTA',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'CLTDECIM.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IDECIMO1','COD+SUBS(DTOS(DATA),1,6)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'AUXFIN.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IAUXF1','MESTRE',[]);
        AddIndex('IAUXF2','DETALHE',[]);
        IndexDefs.Update;
       exit;
       end;
     if UpperCase(TableName) = 'NEGOCIO.DBF' then
     begin
       IndexDefs.Clear;
       AddIndex('INEG1','COD',[]);
       IndexDefs.Update;
       exit;
     end;
    if UpperCase(TableName) = 'LIDER.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ILID1','STR(NEGOCIO,2)+SETOR+GLEBA',[ixExpression]);
       AddIndex('ILID2','STR(COD,4)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'SETORES.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISET1','COD',[]);
       AddIndex('ISET2','DESC',[]);
       AddIndex('ISET3','STR(NEGOCIO,2)+COD',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'QUADRAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IQUA1','QUA',[]);
       AddIndex('IQUA2','GLEBA+QUA',[ixExpression]);
       AddIndex('IQUA3','QUA+DTOS(INICIO)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'GLEBAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IGLE1','COD',[]);
       AddIndex('IGLE2','SETOR+COD',[ixExpression]);
       AddIndex('IGLE3','COD+DTOS(INICIO)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;


    if UpperCase(TableName) = 'AREAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IARE1','QUA',[]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'RAIN_SET.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IRAN1','SETOR',[]);
       IndexDefs.Update;
       exit;
       end;



    if UpperCase(TableName) = 'PLANTIO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPLA1','QUA+CULTURA+VARIEDADE',[ixExpression]);
       AddIndex('IPLA2','CULTURA+VARIEDADE',[ixExpression]);
       AddIndex('IPLA3','QUA+CULTURA+VARIEDADE+DTOS(DATA_PLANT)+CAVALO+DTOS(DCAVALO)',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;
    if UpperCase(TableName) = 'CULTURA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICUL1','COD',[]);
       AddIndex('ICUL2','DESC',[]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'VARIED.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IVAR1','CULTURA+COD',[ixExpression]);
       AddIndex('IVAR2','CULTURA+DESC',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

   if UpperCase(TableName) = 'CAVALO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICAV1','CULTURA+COD',[ixExpression]);
       AddIndex('ICAV2','CULTURA+DESC',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;

   if UpperCase(TableName) = 'PARCEIRO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPAR1','COD',[]);
       AddIndex('IPAR2','NOME',[]);
       IndexDefs.Update;
       exit;
       end;

   if UpperCase(TableName) = 'FAMILIA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IFAM1','COD',[]);
       IndexDefs.Update;
       exit;
       end;
   if UpperCase(TableName) = 'CONTRATO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICON1','NCONTRA',[ixExpression]);
       AddIndex('ICON2','COD+NCONTRA',[ixExpression]);
       AddIndex('ICON3','GLEBA',[]);
       IndexDefs.Update;
       exit;
       end;


    if UpperCase(TableName) = 'PRGAREA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPRG1','COD+NCONTRA+GLEBA',[ixExpression]);
       AddIndex('IPRG2','GLEBA+PROD',[ixExpression]);
       IndexDefs.Update;
       exit;
       end;


    if UpperCase(TableName) = 'LIVRO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('LV11','COD+STR(NORDEM,2)+TIPO',[ixExpression]);
       AddIndex('LV12','COD',[]);
       AddIndex('LV13','DESC',[]);
       IndexDefs.Update;
       exit;
       end;

    if UpperCase(TableName) = 'CODFISC.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('CF11','COD',[]);
       IndexDefs.Update;
       exit;
       end;

end;

except
  ShowMessage('Problema de indexação na Tabela '+otable.TableName);
  raise;
end;

end;

{procedure CrieInd
exDBEscritor(oTable:TTable);
begin
end;
procedure CrieIndexDBEstoque(oTable:TTable);
begin
end;


procedure CrieIndexDBCampo(oTable:TTable);
begin
  with oTable do
  begin
    IndexName := '';
    if UpperCase(TableName) = 'SETORES.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ISET1','COD',[]);
       AddIndex('ISET2','DESC',[]);

       exit;
       end;

    if UpperCase(TableName) = 'QUADRAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IQUA1','QUA',[]);
       AddIndex('IQUA2','GLEBA+QUA',[ixExpression]);
       AddIndex('IQUA3','QUA+DTOS(INICIO)',[ixExpression]);
       exit;
       end;
    if UpperCase(TableName) = 'GLEBAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IGLE1','COD',[]);
       AddIndex('IGLE2','SETOR+COD',[ixExpression]);
       AddIndex('IGLE3','COD+DTOS(INICIO)',[ixExpression]);
       exit;
       end;


    if UpperCase(TableName) = 'AREAS.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IARE1','QUA',[]);
       exit;
       end;



    if UpperCase(TableName) = 'PLANTIO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPLA1','QUA+CULTURA+VARIEDADE',[ixExpression]);
       AddIndex('IPLA2','CULTURA+VARIEDADE',[ixExpression]);
       AddIndex('IPLA3','QUA+CULTURA+VARIEDADE+DTOS(DATA_PLANT)+CAVALO+DTOS(DCAVALO)',[ixExpression]);
       exit;
       end;
    if UpperCase(TableName) = 'CULTURA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICUL1','COD',[]);
       AddIndex('ICUL2','DESC',[]);
       exit;
       end;
   if UpperCase(TableName) = 'VARIED.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IVAR1','CULTURA+COD',[ixExpression]);
       AddIndex('IVAR2','CULTURA+DESC',[ixExpression]);
       exit;
       end;

   if UpperCase(TableName) = 'CAVALO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICAV1','CULTURA+COD',[ixExpression]);
       AddIndex('ICAV2','CULTURA+DESC',[ixExpression]);
       exit;
       end;

   if UpperCase(TableName) = 'PARCEIRO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPAR1','COD',[]);
       AddIndex('IPAR2','NOME',[]);
       exit;
       end;

   if UpperCase(TableName) = 'FAMILIA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IFAM1','COD',[]);
       exit;
       end;
   if UpperCase(TableName) = 'CONTRATO.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('ICON1','NCONTRA',[ixExpression]);
       AddIndex('ICON2','COD+NCONTRA',[ixExpression]);
       AddIndex('ICON3','GLEBA',[]);
       exit;
       end;


    if UpperCase(TableName) = 'PRGAREA.DBF' then
       begin
       IndexDefs.Clear;
       AddIndex('IPRG1','COD+NCONTRA+GLEBA',[ixExpression]);
       AddIndex('IPRG2','GLEBA+PROD',[ixExpression]);
       exit;
       end;
  end;
end;
 }
Function EsvazieTabela(gDataBase:TDAtabase;oTable:TTable):Boolean;
var
statusTable : boolean;
begin
result := true;
statusTable := oTable.Active;
with oTable do begin
 try
  if Active = true then  Active := false;
  Exclusive := true;
  Active := true;
  EmptyTable;
  Active := False;
  Exclusive := false;
 except
  Exclusive := false;
  Active := statusTable;
  result := false;
  ShowMessage('Falha ao Esvaziar Tabela '+TableName)
 end;
 Active := statusTable;

end;


end;

Function ManejeObsSEFIP(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'DATA_SAI' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('OBSSEFIP.CDX');


     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('OBSSEFIP.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'DATA_SAI' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then

  with FieldDefs do begin
    Clear;
     with addFieldDef do begin
        Name := 'ID';
        DataType := ftSmallInt;
     end;


    with addFieldDef do begin
        Name := 'COD';
       DataType := ftString;
       size := 4;
    end;

    with addFieldDef do begin
        Name := 'DATA';
        DataType := ftDAte;

    end;
    with addFieldDef do begin
        Name := 'TPSEFIP';
       DataType := ftString;
       size := 2;
    end;
    with addFieldDef do begin
        Name := 'ENTSAISEFIP';
       DataType := ftString;
       size := 2;
     end;
    with addFieldDef do begin
        Name := 'OBS';
       DataType := ftString;
       size := 60;
     end;
    with addFieldDef do begin
        Name := 'DATA_SAI';
       DataType := ftDate;
     end;

    with addFieldDef do begin
        Name := 'NUM_PREV';
       DataType := ftInteger;
     end;


  END;


  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.FieldByName('ID').asInteger := ident;
    inc(ident,1);
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;

Function ManejeContrato(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;
// verifica de campo casas existe ,para retirar este campo(memo) da tabela
// só atua se campo indesejado existir
tret := false;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'CASAS' then
  begin
     tret := true;

  end;
end;
if not tret  then
begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CONTRATO.CDX');


     exit;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CONTRATO.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  
  with FieldDefs do begin
    Clear;
     with addFieldDef do begin
        Name := 'ID';
        DataType := ftSmallInt;
     end;

    with addFieldDef do begin
        Name := 'DATA';
        DataType := ftDAte;

    end;
    with addFieldDef do begin
        Name := 'NCONTRA';
       DataType := ftString;
       size := 4;
    end;
    with addFieldDef do begin
        Name := 'COD';
       DataType := ftString;
       size := 4;
     end;
    with addFieldDef do begin
        Name := 'GLEBA';
       DataType := ftString;
       size := 4;
     end;
    with addFieldDef do begin
        Name := 'INICIO';
       DataType := ftDate;
     end;
    with addFieldDef do begin
        Name := 'FIM';
       DataType := ftDate;
     end;
    with addFieldDef do begin
        Name := 'TIPO';
       DataType := ftString;
       size := 1;
     end;
    with addFieldDef do begin
        Name := 'AREA';
       DataType := ftFloat;
     end;


  END;


  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       if (UPPERCASE(FieldDefs.Items[i].name) = 'CASAS')  then
          continue;
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.FieldByName('ID').asInteger := ident;
    inc(ident,1);
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;





Function ManejeVendas(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'CERTIF' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('VENDAS.CDX');


     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('VENDAS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'CERTIF' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then

  with FieldDefs do begin
    Clear;
    with AddFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;
    end;
    with AddFieldDef do begin
        Name := 'SAFRA';
        DataType := ftString;
        Size := 4;
    end;
     with AddFieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 4;
    end;
     with AddFieldDef do begin
        Name := 'CONT';
        DataType := ftString;
        Size := 3;
    end;
    with AddFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
    end;
     with AddFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'PRECO';
        DataType := ftFloat;
    end;

     with AddFieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 15;
    end;

    with AddFieldDef do begin
        Name := 'FIRMA';
        DataType := ftString;
        Size := 8;
    end;

    with AddFieldDef do begin
        Name := 'MOV_ID';
        DataType := ftSmallInt;
    end;
    with AddFieldDef do begin
        Name := 'OUTRO_ID';
        DataType := ftSmallInt;
    end;
     with AddFieldDef do begin
        Name := 'MUDA_INT';
        DataType := ftBoolean;
    end;

    with AddFieldDef do begin
        Name := 'PROD_TP';
        DataType := ftSmallInt;
    end;
     with AddFieldDef do begin
        Name := 'CERTIF';
        DataType := ftSmallInt;
    end;
  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  //ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.FieldByName('PROD_TP').asInteger := 0;
   // inc(ident,1);
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;

Function ManejeServic(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'NINDICE' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));


     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'NINIDICE' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then

  with FieldDefs do begin
    Clear;
       with AddFieldDef do begin
        Name := 'COD';
        DataType := ftString;
        Size := 4;
    end;
     with AddFieldDef do begin
        Name := 'DESC';
        DataType := ftString;
        Size := 25;
    end;
     with AddFieldDef do begin
        Name := 'UNID';
        DataType := ftString;
        Size := 15;
    end;
    with AddFieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
    with AddFieldDef do begin
        Name := 'INDICE';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'APAGADO';
        DataType := ftString;
        Size := 1;
    end;
    with AddFieldDef do begin
        Name := 'NINDICE';
        DataType := ftSmallint;

    end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;




Function ManejeProduto(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if (uppercase(oTable.FieldDefs.Items[i].Name) = 'NCONTRA') then
  begin
     if (oTable.FieldDefs.Items[i].size = 4) then
     begin
        NovaTab.Destroy;
        if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));


        exit;
     end;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
   if (uppercase(FieldDefs.Items[i].Name) = 'NCONTRA') and
       (oTable.FieldDefs.Items[i].size = 4)  then
   begin
       tret := true;
       break;
    end;
  end;
  if not tret then

  with FieldDefs do begin
    Clear;

    { dmTrabProdutoSETOR: TStringField;
    dmTrabProdutoGLEBA: TStringField;
    dmTrabProdutoQUA: TStringField;
    dmTrabProdutoSAFRA: TStringField;
    dmTrabProdutoLOTE: TStringField;
    dmTrabProdutoPROD: TStringField;
    dmTrabProdutoTIPO: TStringField;
    dmTrabProdutoDATAE: TDateField;
    dmTrabProdutoNQUANT: TFloatField;
    dmTrabProdutoQUANT: TFloatField;
    dmTrabProdutoQUANT_FR: TFloatField;
    dmTrabProdutoQUANT_PA: TFloatField;
    dmTrabProdutoQUANT_RI: TFloatField;
    dmTrabProdutoVQUANT_FR: TFloatField;
    dmTrabProdutoVQUANT_PA: TFloatField;
    dmTrabProdutoVLR_FR: TFloatField;
    dmTrabProdutoVLR_PA: TFloatField;
    dmTrabProdutoDATAP: TDateField;
    dmTrabProdutoQUANT_PA_RI: TFloatField;

}
   with AddFieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with AddFieldDef do begin
        Name := 'GLEBA';
        DataType := ftString;
        Size := 4;
    end;
    with AddFieldDef do begin
        Name := 'QUA';
        DataType := ftString;
        Size := 3;
    end;
    with AddFieldDef do begin
        Name := 'SAFRA';
        DataType := ftString;
        Size := 4;
    end;

    with AddFieldDef do begin
        Name := 'LOTE';
        DataType := ftString;
        Size := 3;
    end;
    with AddFieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;
    with AddFieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
    with AddFieldDef do begin
        Name := 'DATAE';
        DataType := ftdate;
    end;
    with AddFieldDef do begin
        Name := 'NQUANT';
        DataType := ftFloat;
    end;
     with AddFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'QUANT_RI';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'VQUANT_FR';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'VQUANT_PA';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'VLR_FR';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'DATAP';
        DataType := ftdate;
    end;
    with AddFieldDef do begin
        Name := 'CODPARC';
        DataType := ftString;
        Size := 4;
    end;
    with AddFieldDef do begin
        Name := 'NCONTRA';
        DataType := ftString;
        Size := 4;
    end;



  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;

Function ManejeFecha(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if (uppercase(oTable.FieldDefs.Items[i].Name) = 'NCONTRA') and
      (oTable.FieldDefs.Items[i].size = 4) then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));


     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if (uppercase(FieldDefs.Items[i].Name) = 'NCONTRA') and
       (oTable.FieldDefs.Items[i].size = 4)  then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then

  with FieldDefs do begin
    Clear;
   with AddFieldDef do begin
        Name := 'DATA';
        DataType := ftdate;
    end;
    with AddFieldDef do begin
        Name := 'SAFRA';
        DataType := ftString;
        Size := 4;
    end;

    with AddFieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;
    with AddFieldDef do begin
        Name := 'CONT';
        DataType := ftString;
        Size := 3;
    end;

    with AddFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
    end;
     with AddFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 15;
    end;
     with AddFieldDef do begin
        Name := 'PRECO';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'FIRMA';
        DataType := ftString;
        Size := 8;
    end;
    with AddFieldDef do begin
        Name := 'GLEBA';
        DataType := ftString;
        Size := 4;
    end;
    with AddFieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with AddFieldDef do begin
        Name := 'CODPARC';
        DataType := ftString;
        Size := 4;
    end;
    with AddFieldDef do begin
        Name := 'NCONTRA';
        DataType := ftString;
        Size := 4;
    end;



  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;


{var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
old_store : boolean;
begin
// Verifica se existe algum campo SMALLINT

result := false;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   storeDefs := true;
   if not VerifiqueIndex(gDataBase,otable) then
   begin
      exit;
   end;
   active := true;
   result := true;
   for i := 0 to FieldDefs.Count -1 do
     if (Uppercase(FieldDefs.Items[i].Name) = 'NINDICE')  then
     begin
        result := false;
        break;
     end;
end;

novatab.Active := false;
novatab.Destroy;
if not result then
begin
   result := true;
   exit;
end;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   close;
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.Clear;
   with FieldDefs do
   begin
    Clear;
   with AddFieldDef do begin
        Name := 'COD';
        DataType := ftString;
        Size := 4;
    end;
     with AddFieldDef do begin
        Name := 'DESC';
        DataType := ftString;
        Size := 25;
    end;
     with AddFieldDef do begin
        Name := 'UNID';
        DataType := ftString;
        Size := 15;
    end;
    with AddFieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
    with AddFieldDef do begin
        Name := 'INDICE';
        DataType := ftFloat;
    end;
    with AddFieldDef do begin
        Name := 'APAGADO';
        DataType := ftString;
        Size := 1;
    end;
    with AddFieldDef do begin
        Name := 'NINDICE';
        DataType := ftFloat;
    end;

   end;


//   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.assign(oTable.IndexDefs);
   active := true;
   storedefs := true;
   active := false;

end;

otable.active := false;
otable.StoreDefs := old_store;

if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end
else
begin

  oTable.IndexFiles.Clear;
  DeleteFile(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));
  RemoveCDXByte(gDataBase.Directory,otable.TableName);
end;


tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType    := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'Y'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'Y'+TabRenomeada.TableName+' Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'Y'+TabRenomeada.TableName);
end;
result := true;
TabRenomeada.RenameTable('Y'+oTable.TableName);

try
   Novatab.CreateTable;
   NovaTab.Active := true;
   with TabRenomeada do
   begin
    //  TableName    := 'Y'+NovaTab.TableName;
      active := true;
      first;
      while not eof do
      begin
        NovaTab.append;
        for i := 0 to FieldDefs.Count - 1 do
        begin
          NovaTab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
        end;
        if not FieldByName('INDICE').isnull then
           novatab.FieldByName('NINDICE').asFloat := FieldByName('INDICE').value;
        NovaTab.post;
        next;
      end;
      active := false;
   end;

except
  ShowMessage('Processo Interrompido');
  result := false;
end;


with tabRenomeada do
begin
  active := false;
  destroy;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  IndexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));
  FieldDefs.Update;
end;

with Novatab do
begin
  active := false;
  destroy;
end;}



Function ManejeSmallInttoFloat(gdatabase:TDAtabase;oTable:TTable):Boolean;

var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
old_store : boolean;
begin
// Verifica se existe algum campo SMALLINT

result := false;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   storeDefs := true;
   if not VerifiqueIndex(gDataBase,otable) then
   begin
      exit;
   end;
   active := true;
   for i := 0 to FieldDefs.Count -1 do
     if (FieldDefs.Items[i].DataType = ftSmallInt) then
     begin
        result := true;
        break;
     end;
end;

novatab.Active := false;
novatab.Destroy;
if not result then
begin
   result := true;
   exit;
end;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   close;
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.Clear;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.assign(oTable.IndexDefs);
   active := true;
   storedefs := true;
   active := false;

end;

otable.active := false;
otable.StoreDefs := old_store;

if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end
else
begin

  oTable.IndexFiles.Clear;
  DeleteFile(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));
  RemoveCDXByte(gDataBase.Directory,otable.TableName);
end;


tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType    := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'Y'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'Y'+TabRenomeada.TableName+' Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'Y'+TabRenomeada.TableName);
end;
result := true;
TabRenomeada.RenameTable('Y'+oTable.TableName);

try
   Novatab.CreateTable;
   NovaTab.Active := true;
   with TabRenomeada do
   begin
    //  TableName    := 'Y'+NovaTab.TableName;
      active := true;
      first;
      while not eof do
      begin
        NovaTab.append;
        for i := 0 to FieldDefs.Count - 1 do
        begin
          NovaTab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
        end;
        NovaTab.post;
        next;
      end;
      active := false;
   end;

except
  ShowMessage('Processo Interrompido');
  result := false;
end;


with tabRenomeada do
begin
  active := false;
  destroy;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  IndexFiles.Add(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX'));
  FieldDefs.Update;
end;

with Novatab do
begin
  active := false;
  destroy;
end;
end;

Function VerifiqueTabelaAnalise(DBDataBase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
old_store : boolean;
begin
// Verifica se existe algum campo SMALLINT

result := false;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   storeDefs := true;
   {if not VerifiqueIndex(gDataBase,otable) then
   begin
      exit;
   end;}
   active := true;
   for i := 0 to FieldDefs.Count -1 do
     if (FieldDefs.Items[i].Name = 'FE') then
     begin
        result := true;
        break;
     end;
end;

novatab.Active := false;
novatab.Destroy;
if not result then
begin
   result := true;
   exit;
end;
//old_store := otable.StoreDefs;
//otable.StoreDefs := true;
//otable.active := true;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   close;
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.Clear;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.assign(oTable.IndexDefs);
   active := true;
   storedefs := true;
   active := false;
   //IndexDefs.Assign(oTable.IndexDefs);
end;

otable.active := false;
otable.StoreDefs := old_store;

if not FileExists(ChangeFileExt((DBdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(DBdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end
else
begin

  oTable.IndexFiles.Clear;
  DeleteFile(ChangeFileExt((DBdatabase.Directory+oTable.TableName),'.CDX'));
  RemoveCDXByte(DBDataBase.Directory,otable.TableName);
end;


tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType    := ttFoxPro;
end;


if FileExists(DBDataBase.Directory + 'Y'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'Y'+TabRenomeada.TableName+' Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(DBDataBase.Directory +'Y'+TabRenomeada.TableName);
end;
result := true;
TabRenomeada.RenameTable('Y'+oTable.TableName);

try
   Novatab.CreateTable;
   NovaTab.Active := true;
   with TabRenomeada do
   begin
    //  TableName    := 'Y'+NovaTab.TableName;
      active := true;
      first;
      while not eof do
      begin
        NovaTab.append;
        for i := 0 to FieldDefs.Count - 1 do
        begin
          NovaTab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
        end;
        NovaTab.post;
        next;
      end;
      active := false;
   end;

except
  ShowMessage('Processo Interrompido');
  result := false;
end;


with tabRenomeada do
begin
  active := false;
  destroy;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  IndexFiles.Add(ChangeFileExt((DBdatabase.Directory+oTable.TableName),'.CDX'));
  FieldDefs.Update;
end;

with Novatab do
begin
  active := false;
  destroy;
end;
end;




function PodeMudar(otable:TDataSet):boolean;
{procedure fDbiOpenLockList(Tbl: TTable; var LockList: TStringList);

var
  TmpCursor: hdbicur;
  Lock: LOCKDesc;
  rslt: dbiResult;
begin
  Check(DbiOpenLockList(Tbl.handle, False, True, TmpCursor));
  Check(DbiSetToBegin(TmpCursor));
  LockList.Clear;
  repeat
    rslt:= DbiGetNextRecord(TmpCursor, dbiNOLOCK, @Lock, nil);
    if (rslt <> DBIERR_EOF) then begin
      LockList.Add('Lock Type: ' + IntToStr(Lock.iType));
      LockList.Add('User Name: ' + StrPas(Lock.szUserName));
      LockList.Add('Net Session: ' + IntToStr (Lock.iNetSession));

      LockList.Add('Session: ' + IntToStr (Lock.iSession));
      LockList.Add('Record Number: ' + IntToStr (Lock.iRecNum));
    end;
  until (rslt <> DBIERR_NONE);
  Check(DbiCloseCursor(TmpCursor));
end;}
function fDbiIsTableLocked(Tbl: TTable; Lock: DBILockType): Word;
var
  NumLocks: Word;
begin
  Check(DbiIsTableLocked(Tbl.Handle, Lock, NumLocks));
  Result:= NumLocks;
end;



begin
 result := true;
 try
   (otable as TTable).LockTable(ltWriteLock);
   (otable as TTable).UnLockTable(ltWriteLock);
 except
    result := false;
 end;

end;

procedure SalveAlteracoes(oTable : TDataSet);
begin
 DBISaveChanges((oTable as Ttable).Handle);
end;


Function ManejeMovEst(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
tcod : string;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'NUMERO' then
  begin
    NovaTab.Destroy;
    if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('MOVEST.CDX');
    exit;

  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);
//RemoveMDXByte(gDataBase.Directory,otable.TableName);

if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('MOVEST.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'NUMERO' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then


  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;
     end;
     with addFieldDef do begin
       Name := 'COD';
       DataType := ftString;
       Size := 4;
     end;
     with addFieldDef do begin
       Name := 'TIPO';
       DataType := ftString;
       Size := 1;
     end;
     with addFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'PUNIT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'DEPOSITO';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'FORN';
        DataType := ftString;
        Size := 25;
      end;
      with addFieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'GLEBA';
        DataType := ftString;
        Size := 4;
      end;
      with addFieldDef do begin
        Name := 'QUADRA';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 15;
      end;
      with addFieldDef do begin
        Name := 'DATAC';
        DataType := ftDate;
      end;
      with addFieldDef do begin
        Name := 'TIPO2';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'CODSER';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'TIPO_CAT';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'CENTRO';
        DataType := ftString;
        Size := 8;
      end;
      with addFieldDef do begin
        Name := 'OBS';
        DataType := ftString;
        Size := 25;
      end;
      with addFieldDef do begin
        Name := 'MOV_ID';
        DataType := ftSmallINT;
      end;
      with addFieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'vlr_FR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'MUDA_INT';
        DataType := ftBoolean;
      end;
      with addFieldDef do begin
        Name := 'NUMERO';
        DataType := ftFloat;
      end;
  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    try
       tcod := '';
      try
         tcod := FieldByName('COD').asString+' '+FieldByName('DATA').asString+' '+FieldByName('DATAC').asString;
      except
         showmessage('erro codigo:'+tcod);
         next;
         continue;
      end;

      for i := 0 to FieldDefs.Count - 1 do
      begin
        novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
      end;
      novatab.FieldByName('NUMERO').value := ident;
      INC(ident,1);
      novatab.post;
    except
      showmessage('erro codigo:'+tcod);

    end;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;







Function ManejeCtaCentro(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'ICODSER' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CTACENTR.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CTACENTR.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'ICODSER' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then


  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;
     end;
     with addFieldDef do begin
       Name := 'DOC';
       DataType := ftString;
       Size := 8;
     end;
     with addFieldDef do begin
       Name := 'SETOR';
       DataType := ftString;
       Size := 2;
     end;
     with addFieldDef do begin
       Name := 'GLEBA';
       DataType := ftString;
       Size := 4;
     end;

     with addFieldDef do begin
       Name := 'NUM_MOD';
       DataType := ftString;
       Size := 3;
     end;
     with addFieldDef do begin
       Name := 'CODSER';
       DataType := ftString;
       Size := 3;
     end;

     with addFieldDef do begin
        Name := 'PERC';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'TIPOMOV';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
      end;

      with addFieldDef do begin
        Name := 'CODMAT';
        DataType := ftString;
        Size := 4;
      end;
      with addFieldDef do begin
        Name := 'MOV_ID';
        DataType := ftInteger;
      end;
      with addFieldDef do begin
        Name := 'QUADRA';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'DBCR';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'HISTORICO';
        DataType := ftString;
        Size := 70;
      end;
      with addFieldDef do begin
        Name := 'ICODSER';
        DataType := ftFloat;
        precision := 0;
      end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    if FieldByName('TIPOMOV').asString <> '' then
       novatab.FieldByName('ICODSER').asInteger := strtoint(FieldByName('TIPOMOV').asString);

    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;


function ManejeGeralTrocaFloat_Int(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
cindexname :string;
begin
result := true;
tret := otable.StoreDefs;
otable.active := false;

if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
cindexname := otable.IndexName;
otable.IndexName := '';

if otable.StoreDefs = false then
   otable.StoreDefs := true;

otable.Active := true;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
otable.Active := false;
otable.StoreDefs := tret;
//oTable.indexFiles.Add(ChangeFileExt(otable.TableName,'.CDX'));
otable.IndexName := cindexname;

if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'MUDA_INT' then
  begin
    otable.Active := false;
    otable.StoreDefs := tret;

    NovaTab.Destroy;
    // retornar
    if oTable.IndexFiles.Count < 1 then
      oTable.indexFiles.Add(ChangeFileExt(otable.TableName,'.CDX'));
    exit;

  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);

             // retornar
if oTable.IndexFiles.Count < 1 then
  oTable.indexFiles.Add(ChangeFileExt(otable.TableName,'.CDX'));

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
      if (POS('_ID',FieldDefs[i].Name) = 0) then Continue;
      if FieldDefs[i].DataType = ftFloat then
         FieldDefs[i].DataType := ftSmallInt;
  end;
  with FieldDefs.AddFieldDef do begin
        Name := 'MUDA_INT';
        DataType := ftBoolean;
  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;


Function ManejeAreas(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'SETOR' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('AREAS.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('AREAS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'SETOR' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'QUA';
        DataType := ftString;
        Size := 3;

     end;
     with addFieldDef do begin
        Name := 'HA';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'AIR';
        DataType := ftFloat;
     end;
      with addFieldDef do begin
        Name := 'CENT';
        DataType := ftFloat;
     end;
      with addFieldDef do begin
        Name := 'ACEIRO';
        DataType := ftFloat;
     end;

    with addFieldDef do begin
        Name := 'ESTRADA';
        DataType := ftFloat;
     end;
       with addFieldDef do begin
        Name := 'REAL';
        DataType := ftstring;
        Size := 1;
     end;



     with addFieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;

     end;


  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
 // ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;

    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;







Function ManejeCLTCAD(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'AGENCIA1' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CLTCAD.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CLTCAD.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'AGENCIA1' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
        Name := 'CODCAD';
        DataType := ftString;
        Size := 4;

     end;
     with addFieldDef do begin
       Name := 'NOMECAD';
       DataType := ftString;
       Size := 40;
     end;
     with addFieldDef do begin
       Name := 'GLECAD';
       DataType := ftString;
       Size := 4;
     end;
     with addFieldDef do begin
       Name := 'SETOR';
       DataType := ftString;
       Size := 2;
     end;
     with addFieldDef do begin
       Name := 'SEXO';
       DataType := ftString;
       Size := 1;
     end;
     with addFieldDef do begin
       Name := 'NASC';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'COD_ADMI';
       DataType := ftString;
       Size := 2;
     end;
     with addFieldDef do begin
       Name := 'CARTTRAB';
       DataType := ftString;
       Size := 11;
     end;
     with addFieldDef do begin
       Name := 'SERIE';
       DataType := ftString;
       Size := 8;
     end;
     with addFieldDef do begin
       Name := 'CARTIDENT';
       DataType := ftString;
       Size := 15;
     end;
     with addFieldDef do begin
       Name := 'ADMI';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'DEMI';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'PRAZO';
       DataType := ftDate;
    end;
    with addFieldDef do begin
        Name := 'SALBASE';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
       Name := 'OPCAO';
       DataType := ftDate;
    end;
     with addFieldDef do begin
       Name := 'AVULSO';
       DataType := ftString;
       Size := 1;
     end;
      with addFieldDef do begin
       Name := 'DEPEND';
       DataType := ftSmallint;
       size := 0;
       Precision := 0;
     end;
      with addFieldDef do begin
       Name := 'INSCPIS';
       DataType := ftString;
       Size := 11;
     end;
     with addFieldDef do begin
       Name := 'CTA_FGTS';
       DataType := ftString;
       Size := 11;
     end;
     with addFieldDef do begin
       Name := 'ULT_ATUAL';
       DataType := ftDate;
     end;

      with addFieldDef do begin
        Name := 'CBO';
        DataType := ftFloat;
        Precision := 0;
        Size := 0;
      end;
      with addFieldDef do begin
        Name := 'CATEGORIA';
        DataType := ftString;
        Size := 30;
      end;
      with addFieldDef do begin
        Name := 'VLRFGTS';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
       Name := 'DTAFGTS';
       DataType := ftDate;
     end;

      with addFieldDef do begin
        Name := 'MENSALISTA';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'TIPODEMI';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'AVISO';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'SALRESC';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'BANCO1';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'CONTA1';
        DataType := ftString;
        Size := 10;
      end;
      with addFieldDef do begin
        Name := 'AGENCIA1';
        DataType := ftString;
        Size := 8;
      end;
      with addFieldDef do begin
        Name := 'BCOAGCC';
        DataType := ftString;
        Size := 21;
      end;
      with addFieldDef do begin
        Name := 'BANCO_OK';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'CPF';
        DataType := ftString;
        Size := 11;
      end;
     with addFieldDef do begin
        Name := 'NUMERO';
        DataType := ftinteger;
      end;
    ///
       with addFieldDef do begin
        Name := 'MAE';
        DataType := ftString;
        Size := 40;
      end;
       with addFieldDef do begin
        Name := 'PAI';
        DataType := ftString;
        Size := 40;
      end;
      with addFieldDef do begin
        Name := 'CONJUGE';
        DataType := ftString;
        Size := 40;
      end;
       with addFieldDef do begin
       Name := 'EMICID';
       DataType := ftDate;
    end;
       with addFieldDef do begin
       Name := 'EMICTRAB';
       DataType := ftDate;
    end;
       with addFieldDef do begin
       Name := 'EMIPIS';
       DataType := ftDate;
    end;
     with addFieldDef do begin
        Name := 'ESTCIVIL';
        DataType := ftstring;
        size := 1;
      end;
     with addFieldDef do begin
        Name := 'COR';
        DataType := ftstring;
        size := 1;
     end;
     with addFieldDef do begin
        Name := 'NCIDADE';
        DataType := ftstring;
        size := 25;
     end;
     with addFieldDef do begin
        Name := 'NUF';
        DataType := ftstring;
        size := 2;
     end;
     with addFieldDef do begin
        Name := 'TITELEITOR';
        DataType := ftstring;
        size := 12;
     end;
     with addFieldDef do begin
        Name := 'RESERV';
        DataType := ftstring;
        size := 8;
     end;
     with addFieldDef do begin
        Name := 'RESERV_CAT';
        DataType := ftstring;
        size := 2;
     end;
     with addFieldDef do begin
        Name := 'TPSANGUE';
        DataType := ftstring;
        size := 10;
     end;
    with addFieldDef do begin
        Name := 'END_RUA';
        DataType := ftstring;
        size := 50;
     end;
     with addFieldDef do begin
        Name := 'END_CID';
        DataType := ftstring;
        size := 25;
     end;

     with addFieldDef do begin
        Name := 'END_UF';
        DataType := ftstring;
        size := 2;
     end;
     with addFieldDef do begin
        Name := 'END_CEP';
        DataType := ftstring;
        size := 10;
     end;
     with addFieldDef do begin
        Name := 'DEFIC';
        DataType := ftstring;
        size := 1;
     end;
    with addFieldDef do begin
        Name := 'TPDEFIC';
        DataType := ftstring;
        size := 1;
     end;
     with addFieldDef do begin
        Name := 'APRENDIZ';
        DataType := ftstring;
        size := 1;
     end;
     with addFieldDef do begin
        Name := 'TPMOV';
        DataType := ftstring;
        size := 2;
     end;
      with addFieldDef do begin
       Name := 'IRDEPEND';
       DataType := ftSmallint;
       size := 0;
       Precision := 0;
     end;
     with addFieldDef do begin
        Name := 'DTAAVISO';
        DataType := ftDate;
      end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       if (FieldDefs.Items[i].name = 'BANCO1') then
       begin
           novatab.FieldByName(FieldDefs.Items[i].name).value := '001'

       end
       else if (FieldDefs.Items[i].name = 'BANCO2') then
       begin
          novatab.FieldByName('AGENCIA1').value := '0846X';
       end
       else if (FieldDefs.Items[i].name = 'CONTA2') then
       begin
          novatab.FieldByName('BCOAGCC').value := '';
       end
       else
          novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;



// functionou bem acrescentar 1 campo novo numa tabela já definida 27/04/2009
Function ManejeCLTFOLHA(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin

result := true;

for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'GRATIF' then
  begin
     exit;
  end;
end;
//oTable.active := false;





oTable.FieldDefs.Update;

novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
//oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'GRATIF' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CLTFOLHA.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CLTFOLHA.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  FieldDefs.Clear;
end;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  novatab.FieldDefs.AddFieldDef;
  novatab.FieldDefs[i] := oTable.FieldDefs[i];//Items[i].Name) = 'IRFONTE' then
end;

with novatab do
begin
    with FieldDefs.addFieldDef do begin
       Name := 'GRATIF';
       DataType := ftFloat;
    end;

end;

with novatab do
begin
  IndexDefs.Clear;
  createTable;
  active := true;
end;

with TabRenomeada do
begin
  active := true;
  first;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;

{Function ManejeCLTPONTO(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
nreg : integer;
begin
result := true;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;

oTable.FieldDefs.Update;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
//oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'NOTURNO' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CLTPONTO.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CLTPONTO.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  FieldDefs.Clear;
end;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  novatab.FieldDefs.AddFieldDef;
  novatab.FieldDefs[i] := oTable.FieldDefs[i];
end;

with novatab do
begin
    with FieldDefs.addFieldDef do begin
       Name := 'NOTURNO';
       DataType := ftString;
       Size := 1;
    end;
end;

with novatab do
begin
  IndexDefs.Clear;
  createTable;
  active := true;
end;

with TabRenomeada do
begin
  active := true;
  first;
  nreg := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
   // novatab.FieldByName('NREG').AsInteger := nreg;
   // nreg := nreg + 1;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;
 }

Function ManejeCLTPONTO(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
nreg : integer;
begin
result := true;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;

oTable.FieldDefs.Update;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
//oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'NREG' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('CLTPONTO.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('CLTPONTO.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  FieldDefs.Clear;
end;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  novatab.FieldDefs.AddFieldDef;
  novatab.FieldDefs[i] := oTable.FieldDefs[i];
end;

with novatab do
begin
    with FieldDefs.addFieldDef do begin
       Name := 'NREG';
       DataType := ftinteger;
    end;
end;

with novatab do
begin
  IndexDefs.Clear;
  createTable;
  active := true;
end;

with TabRenomeada do
begin
  active := true;
  first;
  nreg := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.FieldByName('NREG').AsInteger := nreg;
    nreg := nreg + 1;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;
end;




{function DefinaCamposFolhaOld(oTable):boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;

begin
result := true;
oTable.FieldDefs.Update;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := 'FOLHAOLD.DBF';
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := 'FOLHAOLD.DBF';
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+'FOLHAOLD.DBF');

with novatab do
begin
  FieldDefs.Clear;
end;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  novatab.FieldDefs.AddFieldDef;
  novatab.FieldDefs[i] := oTable.FieldDefs[i];//Items[i].Name) = 'IRFONTE' then
end;


with novatab do
begin
  IndexDefs.Clear;
  createTable;
  active := true;
end;

with otable do
begin
  active := true;
  first;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;
end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;

end;

}

Function ManejeFERIAS(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'FALTAS' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('FERIAS.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('FERIAS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'FALTAS' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'DATA';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'TIPO';
       DataType := ftString;
       Size := 1;
     end;

    with addFieldDef do begin
        Name := 'COD';
        DataType := ftString;
        Size := 4;

     end;

     with addFieldDef do begin
       Name := 'AQUIS_INI';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'AQUIS_FIM';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'GOZO_INI';
       DataType := ftDate;
    end;
    with addFieldDef do begin
       Name := 'GOZO_FIM';
       DataType := ftDate;
    end;

    with addFieldDef do begin
        Name := 'SALBASE';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'MEDIA';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'DIASABONO';
        DataType := ftSmallInt;
     end;
     with addFieldDef do begin
        Name := 'VLR';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'TERCVLR';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'VLRABONO';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'INSS';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'SALFAM';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'EDUC';
        DataType := ftFloat;
     end;
      with addFieldDef do begin
        Name := 'TERC';
        DataType := ftFloat;
     end;
      with addFieldDef do begin
        Name := 'FGTS';
        DataType := ftFloat;
     end;
     with addFieldDef do begin  // novo Imposto de Renda na Fonte
        Name := 'IRF';
        DataType := ftFloat;
     end;
     with addFieldDef do begin  // novo Imposto de Renda na Fonte
        Name := 'FALTAS';
        DataType := ftSmallInt;
     end;
     with addFieldDef do begin  // novo Imposto de Renda na Fonte
        Name := 'DIASFE';
        DataType := ftSmallInt;
     end;
      with addFieldDef do begin
        Name := 'SALCONT';
        DataType := ftFloat;
     end;
     with addFieldDef do begin
        Name := 'VLRLIQ';
        DataType := ftFloat;
     end;



  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;

end;


{
    FField[0] := CreateField(self,oTable,'COD') as TStringField;
     FField[0].OnSetText := tblFeriasNomeSetText;
     FField[0].OnGetText := tblFeriasNomeGetText;

     FField[2] := CreateCalcField(self,oTable,'cCentro',TStringField,4);

     FField[1] := CreateField(self,oTable,'DATA') as TDateField;

     FField[2] := CreateField(self,oTable,'VLR') as TFloatField;
     FField[2] := CreateField(self,oTable,'TERCVLR') as TFloatField;
     FField[2] := CreateField(self,oTable,'VLRABONO') as TFloatField;
     FField[2] := CreateField(self,oTable,'SALFAM') as TFloatField;
     FField[2] := CreateField(self,oTable,'INSS') as TFloatField;
     FField[2] := CreateField(self,oTable,'TERC') as TFloatField;
     FField[2] := CreateField(self,oTable,'EDUC') as TFloatField;
     FField[2] := CreateField(self,oTable,'FGTS') as TFloatField;



     FField[2] := CreateField(self,oTable,'SALBASE') as TFloatField;
     TFloatField(FField[2]).EditFormat := '#,###,##0.00';
     TFloatField(FField[2]).DisplayFormat := '#,###,##0.00';
     FField[2] := CreateField(self,oTable,'MEDIA') as TFloatField;
     TFloatField(FField[2]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[2]).DisplayFormat := '#,###,##0.00';

     FField[1] := CreateField(self,oTable,'TIPO') as TStringField;
     FField[1].OnSetText := tblFeriasTipoSetText;
     FField[1].OnGetText := tblFeriasTipoGetText;

     FField[2] := CreateCalcField(self,oTable,'cVLR',TFloatField,12);
     TFloatField(FField[2]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[2]).DisplayFormat := '#,###,##0.00';
     FField[2] := CreateCalcField(self,oTable,'cTERCVLR',TFloatField,12);
     TFloatField(FField[2]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[2]).DisplayFormat := '#,###,##0.00';
     FField[2] := CreateCalcField(self,oTable,'cVLRABONO',TFloatField,12);
     TFloatField(FField[2]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[2]).DisplayFormat := '#,###,##0.00';

     FField[3] := CreateField(self,oTable,'DIASABONO') as TFloatField;
     TFloatField(FField[3]).EditFormat    := '#0';
     TFloatField(FField[3]).DisplayFormat := '#0';

     FField[1]         := CreateCalcField(Self,oTable,'SalContrib',TFloatField,12);
     FField[1].Calculated := true;
     TFloatField(FField[1]).EditFormat := '#,###,##0.00';
     TFloatField(FField[1]).DisplayFormat := '#,###,##0.00';
     FField[1] := CreateField(self,oTable,'AQUIS_FIM') as TDateField;
     FField[1].EditMask := '99/99/9999;1; ';
   //  TdateField(FField[1]).DisplayFormat := '99/99/9999;1; ';
     FField[1] := CreateField(self,oTable,'AQUIS_INI') as TDateField;
     FField[1].EditMask := '99/99/9999;1; ';
     // TdateField(FField[1]).DisplayFormat := '99/99/9999;1; ';
     FField[1] := CreateField(self,oTable,'GOZO_FIM') as TDateField;
     FField[1].EditMask := '99/99/9999;1; ';
     // TdateField(FField[1]).DisplayFormat := '99/99/9999;1; ';
     FField[1] := CreateField(self,oTable,'GOZO_INI') as TDateField;
     FField[1].EditMask := '99/99/9999;1; ';
     // TdateField(FField[1]).DisplayFormat := '99/99/9999;1; ';

     FField[1] := CreateCalcField(self,oTable,'cSalFam',TFloatField,12);
     TFloatField(FField[1]).EditFormat    := '###,##0.00';
     TFloatField(FField[1]).DisplayFormat := '###,##0.00';

     FField[1] := CreateCalcField(self,oTable,'cInss',TFloatField,12);
     TFloatField(FField[1]).EditFormat    := '###,##0.00';
     TFloatField(FField[1]).DisplayFormat := '###,##0.00';

     FField[1] := CreateCalcField(self,oTable,'cLiquido',TFloatField,12);
     TFloatField(FField[1]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[1]).DisplayFormat := '#,###,##0.00';

     FField[1] := CreateCalcField(self,oTable,'cFGTS',TFloatField,12);
     TFloatField(FField[1]).EditFormat    := '#,###,##0.00';
     TFloatField(FField[1]).DisplayFormat := '#,###,##0.00';

}




Function ManejeTabAssoc(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'VLRMIN_I' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('TABASSOC.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('TABASSOC.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'VLRMIN_I' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;
    with addFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;

     end;
     with addFieldDef do begin
       Name := 'IC';
       DataType := ftFloat;
     end;
    with addFieldDef do begin
       Name := 'CARNE';
       DataType := ftFloat;
     end;

    with addFieldDef do begin
        Name := 'TXADM';
        DataType := ftFloat;
     end;

      with addFieldDef do begin
        Name := 'FUNDO';
        DataType := ftFloat;
      end;

     with addFieldDef do begin
        Name := 'INSS_REMP';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'INSS_EMP';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'IRFONTE';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'COFINS';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'PIS';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'VLRMIN_I';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'TXMIN_I';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'VLRMAX_I';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'TXMAX_I';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
        Name := 'TX_I';
        DataType := ftFloat;
      end;






  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
       novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;



end;


Function ManejeTipoMov(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'GRUPO' then
  begin
     NovaTab.Destroy;
     exit;
  end;
end;
oTable.active := false;
//RemoveCDXByte(gDataBase.Directory,otable.TableName);


//if oTable.IndexFiles.Count < 1 then
 //  oTable.indexFiles.Add('ITENSFIS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'GRUPO' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then


  with FieldDefs do begin
    Clear;
     with addFieldDef do begin
        Name := 'TPMOV';
        DataType := ftInteger;

      end;

     with addFieldDef do begin
       Name := 'DESCRICAO';
       DataType := ftString;
       Size := 25;
     end;

      with addFieldDef do begin
        Name := 'GRUPO';
        DataType := ftInteger;
      end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;



//
Function ManejeLancPrg(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if (uppercase(oTable.FieldDefs.Items[i].Name) = 'CODSER') and (oTable.FieldDefs.Items[i].size = 4) then
  begin
     NovaTab.Destroy;
     exit;
  end;
end;
oTable.active := false;
//RemoveCDXByte(gDataBase.Directory,otable.TableName);


//if oTable.IndexFiles.Count < 1 then
 //  oTable.indexFiles.Add('ITENSFIS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if (uppercase(FieldDefs.Items[i].Name) = 'CODSER') and (oTable.FieldDefs.Items[i].size = 4) then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;


  {  with addfieldDef do begin
        Name := 'NUM';
        DataType := ftString;
        Size := 10;
    end;}
    with addfieldDef do begin
        Name := 'DBCR';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'DATA';
        DataType := ftDate;
      end;
    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'GLEBA';
        DataType := ftString;
        Size := 4;
     end;
     with addfieldDef do begin
        Name := 'QUA';
        DataType := ftString;
        Size := 4;
     end;
     with addfieldDef do begin
        Name := 'ARQ';
        DataType := ftInteger;
     end;
    with addfieldDef do begin
        Name := 'CHAVE';
        DataType := ftString;
        Size := 5;
    end;
    with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 3;
    end;


    with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
        with addfieldDef do begin
       Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;

    with addfieldDef do begin
       Name := 'CODSER';
       DataType := ftString;
       Size := 4;
    end;
    with addfieldDef do begin
        Name := 'UNID';
        DataType := ftString;
        Size := 10;
    end;

    with addfieldDef do begin
        Name := 'ICODSER';
        DataType := ftInteger;
        Precision := 0;
      end;

    with addfieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
//        Precision := 0;
      end;

      with addfieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
  //      Precision := 0;
      end;
      with addfieldDef do begin
        Name := 'PUNIT';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_PA';
        DataType := ftFloat;
      end;


  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        if not FieldByName(FieldDefs.Items[i].name).Isnull then
        begin
          if FieldDefs.Items[i].name = 'CODSER' then
          begin
            // if FieldByName('ARQ').asinteger = 50 then
                novatab.FieldByName('CODSER').asstring := ' '+FieldByName(FieldDefs.Items[i].name).asstring
          end
          else
             novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
        end;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;



Function ManejePrecoPrg(gdatabase:TDAtabase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if (uppercase(oTable.FieldDefs.Items[i].Name) = 'ICODSER')  then
  begin
     NovaTab.Destroy;
     exit;
  end;
end;
oTable.active := false;
//RemoveCDXByte(gDataBase.Directory,otable.TableName);


//if oTable.IndexFiles.Count < 1 then
 //  oTable.indexFiles.Add('ITENSFIS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if (uppercase(FieldDefs.Items[i].Name) = 'ICODSER')  then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then
  with FieldDefs do begin
    Clear;


  {  with addfieldDef do begin
        Name := 'NUM';
        DataType := ftString;
        Size := 10;
    end;}
    with addfieldDef do begin
        Name := 'DBCR';
        DataType := ftString;
        Size := 1;
    end;
    with addfieldDef do begin
        Name := 'DATA';
        DataType := ftDate;
      end;
    with addfieldDef do begin
        Name := 'SETOR';
        DataType := ftString;
        Size := 2;
    end;
    with addfieldDef do begin
        Name := 'GLEBA';
        DataType := ftString;
        Size := 4;
     end;
     with addfieldDef do begin
        Name := 'QUA';
        DataType := ftString;
        Size := 4;
     end;
     with addfieldDef do begin
        Name := 'ARQ';
        DataType := ftInteger;
     end;
    with addfieldDef do begin
        Name := 'CHAVE';
        DataType := ftString;
        Size := 5;
    end;
    with addfieldDef do begin
        Name := 'NUM_MOD';
        DataType := ftString;
        Size := 3;
    end;


    with addfieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
    end;
     with addfieldDef do begin
       Name := 'PROD';
        DataType := ftString;
        Size := 3;
    end;
    with addfieldDef do begin
       Name := 'NUM';
        DataType := ftString;
        Size := 3;
    end;


    with addfieldDef do begin
       Name := 'CODSER';
       DataType := ftString;
       Size := 4;
    end;
    with addfieldDef do begin
        Name := 'UNID';
        DataType := ftString;
        Size := 10;
    end;

    with addfieldDef do begin
        Name := 'ICODSER';
        DataType := ftInteger;
        Precision := 0;
      end;

 {   with addfieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
//        Precision := 0;
      end;

      with addfieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
  //      Precision := 0;
      end; }
      with addfieldDef do begin
        Name := 'PUNIT';
        DataType := ftFloat;
      end;

    {  with addfieldDef do begin
        Name := 'QUANT_FR';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_FR';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'QUANT_PA';
        DataType := ftFloat;
      end;

      with addfieldDef do begin
        Name := 'VLR_PA';
        DataType := ftFloat;
      end;
      with addfieldDef do begin
        Name := 'BASERAT_PA';
        DataType := ftFloat;
      end;}


  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        if not FieldByName(FieldDefs.Items[i].name).Isnull then
        begin
           novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
        end;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;





Function ManejeNFISCAL(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'CERTIF' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('INFIS1.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('INFIS1.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'CERTIF' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then


  with FieldDefs do begin
    Clear;
     with addFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;
     end;
      with addFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'VUNIT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'SERIENF';
        DataType := ftString;
        Size := 4;
      end;
      with addFieldDef do begin
        Name := 'DOC_FISC';
        DataType := ftString;
        Size := 15;
      end;
      with addFieldDef do begin
        Name := 'DOC';
        DataType := ftString;
        Size := 6;
      end;
      with addFieldDef do begin
        Name := 'EMISSOR';
        DataType := ftString;
        Size := 8;
      end;

      with addFieldDef do begin
        Name := 'BASECALC';
        DataType := ftFloat;
      end;

      with addFieldDef do begin
        Name := 'ISENTO';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'OUTROS';
        DataType := ftFloat;
      end;
     with addFieldDef do begin
      Name := 'DATA_EMI';
      DataType := ftDate;
     end;
     with addFieldDef do begin
        Name := 'ICMS';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'ESTAB';
        DataType := ftString;
        Size := 2;
      end;
      with addFieldDef do begin
        Name := 'CODIGOF';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'TIPO';
        DataType := ftString;
        Size := 1;
      end;
      with addFieldDef do begin
        Name := 'NORDEM';
        DataType := ftString;
        Size := 2;
      end;
       with addFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'PROD';
        DataType := ftString;
        Size := 3;
      end;
      with addFieldDef do begin
        Name := 'CONT';
        DataType := ftString;
        Size := 7;
      end;
      with addFieldDef do begin
       Name := 'E_ORIG';
       DataType := ftString;
       Size := 8;
     end;

     with addFieldDef do begin
       Name := 'FORN_CLI';
       DataType := ftString;
       Size := 8;
     end;

     with addFieldDef do begin
       Name := 'TP_ORDEM';
       DataType := ftBoolean;
     end;
     with addFieldDef do begin
       Name := 'TP_EMISSOR';
       DataType := ftString;
       Size := 1;
     end;


      with addFieldDef do begin
        Name := 'MOV_ID';
        DataType := ftInteger;
      end;

      with addFieldDef do begin
        Name := 'PROD_TP';
        DataType := ftSmallInt;
      end;
      with addFieldDef do begin
        Name := 'CERTIF';
        DataType := ftSmallInt;
      end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;




Function ManejeITENSFIS(gdatabase:TDataBase;oTable:TTable):Boolean;
var
novatab, Tabrenomeada : TTable;
i : integer;
ident : integer;
tret : boolean;
begin
result := true;
novatab := TTable.Create(oTable.Owner);
with novatab do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
   FieldDefs.assign(oTable.FieldDefs);
   IndexDefs.Assign(oTable.IndexDefs);
end;
if not FileExists(ChangeFileExt((gdatabase.Directory+oTable.TableName),'.CDX')) then
begin
   RemoveCDXByte(gdatabase.Directory,oTable.TableName);
   oTable.IndexFiles.Clear;
end;
oTable.FieldDefs.Update;


for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'CERTIF' then
  begin
     NovaTab.Destroy;
     if oTable.IndexFiles.Count < 1 then
          oTable.indexFiles.Add('ITENSFIS.CDX');
     exit;
  end;
end;
oTable.active := false;
RemoveCDXByte(gDataBase.Directory,otable.TableName);


if oTable.IndexFiles.Count < 1 then
   oTable.indexFiles.Add('ITENSFIS.CDX');

tabRenomeada := TTable.Create(oTable.Owner);
with tabRenomeada do
begin
   databasename := otable.Databasename;
   TableName    := oTable.TableName;
   TableType := ttFoxPro;
end;


if FileExists(gDataBase.Directory + 'R'+TabRenomeada.TableName) then
begin
  if MessageDlg('Tabela '+ 'R'+TabRenomeada.TableName+'Renomeada já Existe. Deleta a Tabela?',mtConfirmation,[mbYes,mbNo],0) = mrNo then
  begin
     result := false;
     novaTab.Destroy;
     TabRenomeada.Destroy;
     exit;
  end;
  DeleteFile(gDataBase.Directory +'R'+TabRenomeada.TableName);
end;

TabRenomeada.RenameTable('R'+oTable.TableName);

with novatab do
begin
  active := false;
  tret := false;
  for i := 0 to (FieldDefs.Count -1) do
  begin
    if uppercase(FieldDefs.Items[i].Name) = 'CERTIF' then
    begin
       tret := true;
       break;
    end;
  end;
  if not tret then


  with FieldDefs do begin
    Clear;
     with addFieldDef do begin
       Name := 'E_ORIG';
       DataType := ftString;
       Size := 8;
     end;

     with addFieldDef do begin
       Name := 'EMISSOR';
       DataType := ftString;
       Size := 8;
     end;
     with addFieldDef do begin
       Name := 'DOC';
       DataType := ftString;
       Size := 6;
     end;


     with addFieldDef do begin
       Name := 'CODIGOF';
       DataType := ftString;
       Size := 3;
     end;
      with addFieldDef do begin
        Name := 'QUANT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'VUNIT';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'VALOR';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
       Name := 'PROD';
       DataType := ftString;
       Size := 3;
     end;
     with addFieldDef do begin
       Name := 'FORN_CLI';
       DataType := ftString;
       Size := 8;
     end;


     with addFieldDef do begin
       Name := 'CONT';
       DataType := ftString;
       Size := 7;
     end;
      with addFieldDef do begin
        Name := 'BASECALC';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'ISENTO';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'OUTROS';
        DataType := ftFloat;
      end;
      with addFieldDef do begin
        Name := 'ICMS';
        DataType := ftFloat;
      end;


     with addFieldDef do begin
      Name := 'DATA';
      DataType := ftDate;
     end;
     with addFieldDef do begin
      Name := 'DATA_EMI';
      DataType := ftDate;
     end;


     with addFieldDef do begin
       Name := 'TIPO';
       DataType := ftString;
       Size := 1;
     end;
     with addFieldDef do begin
       Name := 'TP_EMISSOR';
       DataType := ftString;
       Size := 1;
     end;

     with addFieldDef do begin
       Name := 'DOC_FISC';
       DataType := ftString;
       Size := 8;
     end;


      with addFieldDef do begin
        Name := 'OUTRO_ID';
        DataType := ftInteger;
      end;

      with addFieldDef do begin
        Name := 'PROD_TP';
        DataType := ftSmallInt;
      end;
      with addFieldDef do begin
        Name := 'CERTIF';
        DataType := ftSmallInt;
      end;

  end;

  IndexDefs.Clear;
  createTable;
  active := true;
  //RemoveCDXByte(gDataBase.Directory,TableName);

end;

with TabRenomeada do
begin
  active := true;
  first;
//  ident := 1;
  while not eof do
  begin
    novatab.append;
    for i := 0 to FieldDefs.Count - 1 do
    begin
        novatab.FieldByName(FieldDefs.Items[i].name).value := FieldByName(FieldDefs.Items[i].name).value;
    end;
    novatab.post;
    next;
  end;
  active := false;
end;

with oTable do
begin
  FieldDefs.clear;
  Indexdefs.Clear;
  FieldDefs.assign(novaTab.FieldDefs);
  IndexDefs.Assign(novaTab.IndexDefs);
  FieldDefs.Update;

end;

with novatab do
begin
  active := false;
  destroy;
end;

with tabRenomeada do
begin
  active := false;
  destroy;
end;


end;









{
Function ManejeNFiscal(gdatabase:TDataBase;oTable:TTable):Boolean;
var
 conta : Integer;
begin
  conta := 0;
  with oTable do begin
     indexname := 'INFIS4';
     active := true;
     first;
     while not eof do
     begin
       if ((FieldbyName('MOV_ID').asInteger <> 0) or
         (not FieldbyName('MOV_ID').isnull)) and
          (FieldbyName('MOV_ID').asInteger > Conta) then
       begin
          conta := FieldbyName('MOV_ID').asInteger;
       end;
       next;
     end;
     active := false;
     indexname := 'INFIS1';
     active := true;
     first;
     while not eof do
     begin
        if (FieldbyName('MOV_ID').asInteger = 0) or FieldbyName('MOV_ID').isnull then
        begin
           INC(COnta,1);
           edit;
           FieldbyName('MOV_ID').asInteger := Conta;
           post;
        end;
        next;
     end;
     active := false;
  end;
end;

}


Function CompacteItensFis(gdatabase:TDataBase;oTable:TTable):Boolean;
begin
 with oTable do
 begin
    if active = true then active := false;
    exclusive := true;
    open;
    DBIPAckTable(DBHandle,Handle,nil,nil,true);
    Close;
    RemoveCDXByte(gdatabase.Directory,oTable.TableName);
    CrieIndexDbTrabalho(oTable);
    if active = true then active := false;
  //  indexName := '';
    active := true;
  end;
end;

function DefinaCamposUsuario(oTable:TTable):Boolean;
begin
  result := false;
  with oTable.FieldDefs do begin
    Clear;
    with addFieldDef do begin
       Name := 'ID_USUARIO';
       DataType := ftInteger;

    end;
    with addfieldDef do begin
        Name := 'NOME';
        DataType := ftString;
        Size := 60;
    end;
    with addfieldDef do begin
        Name := 'INSC_RECEITA';
        DataType := ftString;
        Size := 15;
    end;
    with addfieldDef do begin
        Name := 'ENDERECO';
        DataType := ftString;
        Size := 65;
    end;

  end;
  with oTable do
  if not exists then
  begin
   try
      CreateTable

   except
      ShowMessage('Erro ao Criar Tabela:'+Tablename);
      exit;
   end;
  end;
  result := true;
end;

Function BeforePostGereMax_Id(odataset:TDataSet):Boolean;
begin
   result := true;
   if not(oDataset.State = dsInsert) then exit;
   try
   with oDataset do
   begin
      if not assigned(OnNewRecord)  then
      begin

        if (Fields.FindField('ID') <> nil) then
          FieldbyName('ID').AsInteger := GereMax_Id(oDataSet) + 1
        else
        if (Fields.Count = 0) then
           FieldbyName('ID').AsInteger := GereMax_Id(oDataSet) + 1;
     end;
    end;
    except
    raise;
    end;
end;




Function GereMax_Id(odataset:TDataSet):integer;
var
oquery : TQuery;
nometabela : string;
databasename : string;
numero : integer;
begin
   try

      if (odataset is TCustomADODataSet) then
      begin
          result := ADOGereMax_Id(odataset);
          exit;
      end;
      if (odataset is TTable) then
      begin
          nometabela := (odataset as TTable).TableName;
          databasename := (odataset as TTable).databasename;
      end
      else
      if (odataset is TQuery) then
      begin
         // tem que fazer um recorte para descobrir o nome da tabela
          databasename := (odataset as TQuery).databasename;
         nometabela := (odataset as TQuery).Text;
         result := 0;

      end;
      oquery := Tquery.Create(odataset.Owner);
      oquery.DatabaseName := databasename;
      oquery.SQL.Clear();
      oquery.SQL.Add('SELECT MAX(id) as nreg from '+nometabela);
      oQuery.Active := true;
      numero := 0;
      oQuery.First;
      if (not oquery.Eof) then
         numero := oquery.FieldbyName('nreg').asInteger;
       oQuery.Active := false;
       oQuery.Close;
       Oquery.Destroy();
       result := numero;

   except
      ShowMessage('Erro ao REtorna Max(id):'+nometabela);
      result :=  0;
   end;
end;







{Function ManejeCltCAD(gDataBase:TDAtabase;oTable:TTable):Boolean;
var
i : integer;
begin
result := false;
for i := 0 to oTable.FieldDefs.Count -1 do
begin
  if uppercase(oTable.FieldDefs.Items[i].Name) = 'VLRFGTS' then
      result := true

end;
if not result then
begin
    ShowMessage('Altere Tabela CLTCAD.DBF');
    ShowMessage('Acrescente Campos:VLRFGTS(N,12,2),AVISO(C,1) e DTAFGTS(D)');
end;
end;}

end.
