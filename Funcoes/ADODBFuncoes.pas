unit ADODBFuncoes;

interface
uses
  Windows,  Messages, Classes, SysUtils, Graphics, Controls,
   Dialogs, DBCtrls, DB,    ExtCtrls,  Mask ,ADODB, ADOInt,variants; //, FileCtrl;

Function ADOGereMax_Id(odataset:TDataSet):integer;overload;
Function ADOGereMax_Id(conexao:TAdoCOnnection; tablename,fieldname:string):integer;overload;


function PegTableName(SQL:TStrings):string;overload;
function PegTableName(stext:string):string;overload;

//rotinas gerais de alteração , inserção e exclusao  foxpro
{procedure InicializeTodosFields(otabela : TCustomADODataSet);
function ConstruaInclusao(const otabela : TCustomADODataSet;tablename:string):string;
function ConstruaAlteracao(const otabela : TCustomADODataSet;tablename,campopesquisa:string):string;
function ConstruaDelete(const otabela : TCustomADODataSet;tablename,campopesquisa:string):string;
 }
implementation




Function ADOGereMax_Id(conexao:TAdoCOnnection; tablename,fieldname:string):integer;overload;
var
oquery : TADOquery;
begin
   try
      oquery := TADOquery.Create(conexao.Owner);

      oquery.Connection := conexao;
      oquery.SQL.Clear();
      oquery.SQL.Add('SELECT MAX('+fieldname+') as nreg from '+tablename);
      oQuery.Active := true;
      result := 0;
      oQuery.First;
      if (not oquery.Eof) then
         result := oquery.FieldbyName('nreg').asInteger;
       oQuery.Active := false;
       oQuery.Close;
       Oquery.Destroy();
    except
       ShowMessage('Erro ao Retornar Max('+fieldname+') :'+tablename);
       raise;
    end;
end;

Function ADOGereMax_Id(odataset:TDataSet):integer;
var
oquery : TADOQuery;
nometabela : string;
//databasename : string;
numero : integer;
begin
   try
      oquery := TADOquery.Create(odataset.Owner);
      oquery.Connection := (odataset as TCustomADODataSet).Connection;
      nometabela :='';
      if (odataset is TADOTable) then
          nometabela := (odataset as TADOTable).TableName
      else
      begin
        if (odataset is TADOQuery) then
            nometabela := PegTableName((odataset as TADOQuery).SQL)

         else
          if (odataset is TADODataSet) then
            nometabela := PegTableName((odataset as TADODataSet).CommandText);
      end;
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
      raise;
   end;
end;
// pega o nome da table de uma query..
function PegTableName(SQL:TStrings):string;
var
stext : string;
i : integer;
begin
  result := '';
  stext := '';
  for i :=0 to SQL.Count-1   do
  begin
     stext := stext + SQL[i];
  end;

  i := Pos(' FROM ',upperCase(stext));
  if (i = 0 ) then exit;
  stext := copy(stext,i+6,Length(stext)-(i+6));
  for i :=1 to Length(stext)   do
  begin
     if (result = '') and (copy(stext,i,1) = ' ') then continue;
     if (copy(stext,i,1) = ' ') or (copy(stext,i,1) = ',') then
        break;
     result := result + copy(stext,i,1);
  end;
end;

function PegTableName(stext : string):string;
var

i : integer;
begin
  result := '';

  i := Pos(' FROM ',upperCase(stext));
  if (i = 0 ) then exit;
  stext := copy(stext,i+6,Length(stext)-(i+6));
  for i :=1 to Length(stext)   do
  begin
     if (result = '') and (copy(stext,i,1) = ' ') then continue;
     if (copy(stext,i,1) = ' ') or (copy(stext,i,1) = ',') then
        break;
     result := result + copy(stext,i,1);
  end;
end;





end.
