unit fPrevisaoRelatorio;


interface
uses
  Windows,  Messages, Classes, SysUtils, Graphics, Controls, StdCtrls, Forms,
  ExtCtrls, funcoes, DB, ADODB, Grids, Dialogs,funcoes_server,DBTABLES;

type
TPrevisaoRelat = class(TWinControl)
  //  ListAprop : TStrings;
    TableProv : TTable;
  private
    //
  public

    // periodo do relatorio
    Data0Fin,Data1Fin,Data2Fin : TDate;
    TipoRelatorio : Integer;

    constructor Create(AOwner: TComponent);override;
    destructor Destroy; override;
//    function Execute:boolean;
    function  AbreRelatorio:Boolean;

    Function  PrepareCompleto:Boolean;  // trabalha como o CrieTabProvisoria para o relatorio gerencial completo


    Function CrieTabPrevisao:boolean;  // para o relatorio gerencial

end;

//function PesqeGrave(oTable : TTable; tsetor,tcentro,tnum,tcodser,tprod,ent_sai:
  //      string; ttipomov : integer; tvalor,TQUANT,tpunit,
    //      tvalor_pa,   tquant_pa,tpunit_pa:double):Boolean;



implementation


constructor TPrevisaoRelat.Create(AOwner: TComponent);
begin
 inherited Create(AOwner);
 TableProv := TTable.Create(self);
end;


destructor TPrevisaoRelat.Destroy;
var
i,j : integer;
begin
 TableProv.Active := false;
 TableProv.Destroy;
 inherited Destroy;
end;

function TPrevisaoRelat.AbreRelatorio:boolean;
begin
  if not CrieTabPrevisao then exit;
  try
     PrepareCompleto
  except
     result := false;
     ShowMessage('Problemas no Relatorio Previsao');
     exit;
  end;
  result := true;

end;


Function TPrevisaoRelat.CrieTabPrevisao:boolean;
begin
result := false;
 with  TableProv  do
 begin
   close;
   active := false;
   DataBaseName := 'DBESCRITOR';
   TABLEName := 'PREVREL.DBF';
   TableType := ttFoxPro;
   close;
   active := false;
   if exists then
     DeleteTable;

   with FieldDefs do begin
    Clear;
     Add( 'DATA',ftDate,0,false);
     Add( 'DBCR',ftstring,1,false);
     Add( 'NEGOCIO',ftSmallInt,0,false);
     Add( 'SETOR',ftstring,3,false);
     Add( 'CENTRO',ftString,4,false);
     Add( 'NUM_MOD',ftstring,3,false);
     Add( 'CODSER',ftString,3,false);
     Add( 'ICODSER',ftiNTEGER,0,false);  // insumo, m.o.

     Add( 'PROD',ftString,3,false);  // coorresponde à CULT no modelo.dbf
     Add( 'NATUREZA',ftString,13,false);  // Invest, custeio,man.in



     Add( 'QUANT',ftFloat,0,false);
     Add( 'VALOR',ftFloat,0,false);
     Add( 'PUNIT',ftFloat,0,false);

     Add( 'QUANT_PA',ftFloat,0,false);
     Add( 'VALOR_PA',ftFloat,0,false);
     Add( 'PUNIT_PA',ftFloat,0,false);


     Add( 'ENCARGOS',ftFloat,0,false);
     Add( 'CULT',ftString,3,false);  // coorresponde à PROD no modelo.dbf
     Add( 'AREA',ftFloat,0,false);

   end;

   with IndexDefs do begin
    Clear;
    Add('IPREREL1','setor+centro+num_mod+codser',[ixExpression]);
    Add('IPREOREL2','setor+centro+prod',[ixExpression]);


   end;

   if exists then
     DeleteTable;
   try

     CreateTable
   except
     ShowMessage('Erro ao Criar Tabela'+TableName);
     exit;
   end;
   active := true;

 end;
 result := true;
end;



function TPrevisaoRelat.PrepareCompleto:boolean; // Gerencial

function PesqeGrave(oTable : TTable; tsetor,tcentro,tnum,tcodser,tprod,ent_sai:
        string; ttipomov : integer; tvalor,TQUANT,tpunit,
          tvalor_pa,   tquant_pa,tpunit_pa:double):Boolean;
var
tconta : string;
begin
result := true;
if (tvalor = 0) and (tquant = 0) and (tvalor_pa = 0) and (tquant_pa = 0) then exit;

with oTable do
begin
       Append;

       FieldbyName('QUANT').asCurrency := 0;
       FieldbyName('VALOR').asCurrency := 0;
       FieldbyName('PUNIT').asCurrency := 0;
       FieldbyName('QUANT_PA').asCurrency := 0;
       FieldbyName('VALOR_PA').asCurrency := 0;
       FieldbyName('PUNIT_PA').asCurrency := 0;

       FieldbyName('SETOR').asString := tSetor;
       FieldbyName('CENTRO').asString := tCentro;
       FieldbyName('NUM_MOD').asString := tNum;
       FieldbyName('CODSER').asString := tCodser;
       FieldbyName('ICODSER').asInteger := tTipomov;
       FieldbyName('ORIGEM').asInteger := 9;
       FieldbyName('PROD').asString := tprod;
       FieldbyName('DBCR').asString := ent_sai;
       FieldbyName('QUANT').asCurrency := tquant;
       FieldbyName('VALOR').asCurrency := tvalor;
       FieldbyName('PUNIT').asCurrency := tpunit;
      { FieldbyName('QUANT_FR').asCurrency := tquant_fr;
       FieldbyName('VALOR_FR').asCurrency := tvalor_fr;
       FieldbyName('PUNIT_FR').asCurrency := tPunit_fr;}

       FieldbyName('QUANT_PA').asCurrency := tquant_pa;
       FieldbyName('VALOR_PA').asCurrency := tvalor_pa;
       FieldbyName('PUNIT_PA').asCurrency := tPunit_pa;



      // FieldbyName('area').asfLOAT:= totarea;

    post;
end;


end;


function AltereeGrave(oTable : TTable; tsetor,tcentro,tproduto:
        string; ttipomov: integer; valor,TQUANT,totarea :double):Boolean;
begin
result := true;
if valor = 0 then exit;

{with oTable do
begin
    setkey;
    FieldbyName('SETOR').asString := tsetor;
    FieldbyName('CENTRO').asString := tcentro;
    FieldbyName('PROD').asString := tproduto;
    if GotoKey then
    begin
       edit;
       post;
    end
    else
    begin
       append;
       FieldbyName('SETOR').asString := tSetor;
       FieldbyName('CENTRO').asString := tCentro;
       FieldbyName('ICODSER').asInteger := tTipomov;

       FieldbyName('PROD').asString := tproduto;
       post;
    end

end;}


end;






var

ano,mes,dia : word;
i,j,z : integer;
ind1,ind2,ind3 : integer;
ponto :Tpoint;
//ObjFinAprop : TObjFin_Aprop;
tconta , ent_sai : String;
//objReg : TObjREg;
{RegCentro : TRegCentro;
RegEstoque : TRegEstoque;
RegMovFin : TRegMovFin;
ObjSint : TObjSint;}
QrGeral,QrInsGeral : TQuery;
QrAreas : TQuery;

totprod, totparceria, totarea : double;

tchave,tcodser, tsetor, tcentro, tarq, tnum, tliteral : string;
colunas,linhas,ttipomov: integer;
velhoCursor : TCursor;

tquant1,tvalor1, tvlrcalc1, tpreco1, tvalorcalc : double;
tquant_pa ,  tValor_pa ,  tpreco_pa : double;


begin

result := false;

with TableProv do
begin
 if active = false then
    active := true;
 indexName := 'IPREREL1';
 indexdefs.Update;
end;
result := true;
//oQuery := TAdoDataSet.Create(self);
QrGeral    := TQuery.Create(self);
QrInsGeral := TQuery.Create(self);

with tableProv do
begin
   if active = true then active := false;
   active := true;
end;






// periodos

velhoCursor := Screen.Cursor;
Screen.Cursor := crHourGlass;



with QrGeral do
begin
 Close;
 params.clear;
 Params.CreateParam(ftDate,'PDATA1',ptunKnown);
 Params.CreateParam(ftDate,'PDATA2',ptunKnown);
 Params.CreateParam(ftInteger,'PARQUIVO',ptunKnown);


 With SQL do
 begin
    Clear;
    Add('SELECT NUM_MOD,CHAVE,ARQ,Data,Setor,Gleba, SUM(QUANT) as QrQuant, SUM(VALOR) as QrValor FROM LAncPrg ');
    Add(' where ');
    Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
    Add(' group by Arq,Num_mod,Chave,Data,setor,gleba');
    Add(' order by Arq,Num_mod,Chave,Data');

 end;
// prepare;

ParambyName('PDATA1').asDate := DAta1Fin;
ParambyName('PDATA2').asDate := DAta2Fin;
ParambyName('PARQUIVO').asInteger  := 50;
open;
first;

end;



with QrInsGeral do
begin
 Close;
 params.clear;
 Params.CreateParam(ftDate,'PDATA1',ptunKnown);
 Params.CreateParam(ftDate,'PDATA2',ptunKnown);
 Params.CreateParam(ftInteger,'PARQUIVO',ptunKnown);
 {if tprod <> '' then
    Params.CreateParam(ftString,'PPROD',ptunKnown);
 if tsetor <> '' then
    Params.CreateParam(ftString,'PSETOR',ptunKnown);
 if tcentro <> '' then
    Params.CreateParam(ftString,'PCENTRO',ptunKnown);}


 With SQL do
 begin
    Clear;
    Add('SELECT arq,NUM_MOD,CHAVE, CodSer,Data,setor,gleba, SUM(QUANT) as QrQuant, SUM(VALOR) as QrValor FROM LAncPrg ');
    Add(' where ');
    Add(' ( ARQ = :PARQUIVO) and ');
  {  if tprod <> '' then
       Add(' ( PROD = :PPROD) and ');
    if tsetor <> '' then
       Add(' ( SETOR = :PSETOR) and ');
    if tcentro <> '' then
       Add(' ( GLEBA = :PCENTRO) and ');}

    Add(' ( DATA BETWEEN :PDATA1 and :PDATA2)');
    Add(' group by Arq,Num_mod,Chave,Codser,Data,setor,gleba');
    Add(' order by Arq,Num_mod,Chave,Codser,Data');

 end;
// prepare;

ParambyName('PDATA1').asDate := DAta1Fin;
ParambyName('PDATA2').asDate := DAta2Fin;

ParambyName('PARQUIVO').asInteger  := 50;
{if tsetor <> '' then
   ParambyName('PSETOR').AsString := tsetor;
if tprod <> '' then
   ParambyName('PPROD').AsString := tprod;
if tcentro <> '' then
   ParambyName('PCENTRO').AsString := tcentro;}

open;
first;

end;


tarq := '';
tchave := '';
tnum := '';
while not(QrGeral.Eof) do
begin
   if QrGeral.FieldbyName('ARQ').isNull then
   begin
      QrGeral.Next;
      continue;
   end;
   if tarq <> QrGeral.FieldbyName('ARQ').AsString then
   begin
      tarq := QrGeral.FieldbyName('ARQ').AsString;
      tchave := '';
      tnum := '';
      if tarq = '10' then
      begin
         if tchave <> QrGeral.FieldbyName('CHAVE').AsString then
         begin
            tchave := QrGeral.FieldbyName('CHAVE').AsString;
            tliteral := ' - '+ProdutoDesc(QrGeral.FieldByName('CHAVE').asString);
         end;
      end
   end
   else
   begin
      if tNUM <> QrGeral.FieldbyName('NUM_MOD').AsString then
      begin
         tnum := QrGeral.FieldbyName('NUM_MOD').AsString;
         tliteral := '   '+ ModeloDesc(QrGeral.FieldByName('NUM_MOD').asString);
         continue;
      end;
      tchave := QrGeral.FieldbyName('CHAVE').AsString;
      tliteral := '   - '+ServicoDesc(QrGeral.FieldByName('CHAVE').asString);
   end;

   while (not QrGeral.eof) and (tchave = QrGeral.FieldbyName('CHAVE').asString) and
               (tNUM = QrGeral.FieldbyName('NUM_MOD').AsString) and  (tarq = QrGeral.FieldbyName('ARQ').AsString) do
   begin
     tquant_pa := 0;
     tValor_pa := 0;
     tpreco_pa := 0;
     tquant1 := QrGeral.FieldByName('QrQuant').asFloat;
     tvalor1  := QrGeral.FieldByName('QrValor').asFloat;
     if (tvalor1 = 0) then
     begin
        tpreco1  := PrecoItemsPrg(tnum,tarq,tchave,'',QrGeral.FieldbyName('DATA').AsDateTime,
             QrGeral.FieldbyName('SETOR').AsString,  QrGeral.FieldbyName('GLEBA').AsString);
        tvalor1 := (tquant1 * tpreco1);
     end
     else
     begin
        if (tquant1 <> 0) then tpreco1 := tvalor1/tquant1;
     end;
     if tarq = '22' then
     begin
        ttipomov := 1;
        ent_sai := 'D';
     end
     else if tarq = '10' then
     begin
        ttipomov := 8;
        ent_sai := 'C';

     end;
     PesqeGrave(TableProv,QrGeral.FieldbyName('SETOR').AsString,  QrGeral.FieldbyName('GLEBA').AsString,QrGeral.FieldbyName('NUM_MOD').AsString,
        QrGeral.FieldbyName('CHAVE').AsString,QrGeral.FieldbyName('PROD').AsString,ent_sai ,
         ttipomov,tvalor1,tquant1,tpreco1,tvalor_pa,tquant_pa,tPreco_pa );

     QrGeral.Next;
   end;

   if tarq <> '10' then
   begin
   while (not QrInsGeral.eof) and (( QrInsGeral.FieldbyName('NUM_MOD').asString+QrInsGeral.FieldbyName('CHAVE').asString)
                             < (tnum+tchave) )   do   QrInsGeral.Next;
      tcodser := '';
      while (not QrInsGeral.eof) and ((QrInsGeral.FieldbyName('NUM_MOD').asString+QrInsGeral.FieldbyName('CHAVE').asString)
                         = (tnum+tchave) )   do
      begin
          if (tcodser <> QrInsGeral.FieldbyName('CODSER').asString) then
          begin
              tcodser := QrInsGeral.FieldbyName('CODSER').asString;
              while (not QrInsGeral.eof) and ((QrInsGeral.FieldbyName('NUM_MOD').asString+QrInsGeral.FieldbyName('CHAVE').asString
                      +QrInsGeral.FieldbyName('CODSER').asString)
                          = (tnum+tchave+tcodser) )   do
              begin
                 tquant1 := QrInsGeral.FieldByName('QrQuant').asFloat;
                 tvalor1 := QrInsGeral.FieldByName('QrValor').asFloat;

                 if (tvalor1 = 0) then
                 begin
                     tpreco1 := PrecoItemsPrg(tnum,
                            QrInsGeral.FieldbyName('ARQ').AsString,tchave,
                            QrInsGeral.FieldbyName('CODSER').AsString,
                            QrInsGEral.FieldbyName('DATA').AsDateTime,
                             QrInsGeral.FieldbyName('SETOR').AsString,
                             QrInsGeral.FieldbyName('GLEBA').AsString);

                     tvalor1 := (tquant1 * tpreco1);
                 end
                 else
                 begin
                     if (tquant1 <> 0) then tpreco1 := tvalor1/tquant1;
                 end;
                 ttipomov := 1;
                 ent_sai := 'D';
                 PesqeGrave(TableProv,QrInsGeral.FieldbyName('SETOR').AsString,  QrInsGeral.FieldbyName('GLEBA').AsString,QrInsGeral.FieldbyName('NUM_MOD').AsString,
                  QrInsGeral.FieldbyName('CHAVE').AsString,QrInsGeral.FieldbyName('PROD').AsString,ent_sai ,
                   ttipomov,tvalor1,tquant1,tpreco1,tvalor_pa,tquant_pa,tPreco_pa );

                 QrInsGeral.Next;
              end;
          end;
      end;
   end;


end;






 // Insumos do Estoque (tipo = 2)

// Grupo INSUMOS
{
 Fertilizantes 11
 Inseticidas 12
 Insumos/Mat  2
 Ração    13
 Combustível 15
 Mat.Divs  10

  // Insumos Lancados Diretos (tipo = 3)
}

// Grupo SERVICOS DE TERCEIROS
{
 Servicos 1
 Viagem   8
 Frete    9

  // (tipo = 4)
}

// Grupo MAQ e EQUIPAMENTOS
{
 Maq e eQuipamento 14
 Peças de Reposição

  // (tipo = 5)
}



with tableProv do
begin
   if active = true then active := false;
   active := true;
   indexName := 'IPREVREL1';
   IndexDefs.Update;
   if active = true then active := false;
   active := true;


end;

qRgERAL.Active := false;
qRInsgERAL.Active := false;
QrGeral.Destroy;
QrInsGeral.Destroy;

end;








end.
